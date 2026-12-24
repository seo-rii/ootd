//! Workbooks of Excel 97 to 2003 ([MS-XLS]).
//!
//! Such a file is a compound file with a stream of records. The records are the forerunners of
//! those in an `.xlsb` file, so this module translates them into the parts of such a package, and
//! the rest of the crate goes on from there.

mod art;
mod build;
mod cells;
mod charts;
mod colors;
mod crypt;
mod differences;
mod drawn;
mod embedded;
mod filters;
mod forms;
mod formula;
mod globals;
mod hyperlinks;
mod kind;
mod links;
mod notes;
mod objects;
mod page;
mod pictures;
mod pivots;
mod properties;
mod rules;
mod shapes;
mod sheet;
mod sizes;
mod stream;
mod strings;
mod styles;
mod vml;

use crate::Converted;
use crate::records::damaged;
use crate::xlsb::Report;
use build::Package;
use crypt::Encryption;
use drawn::Art;
use embedded::Companions;
use globals::{Globals, ListedKind, ListedSheet};
use office_common::{OmError, OmErrorCode, OmResult};
use office_opc::{CompoundFile, CompoundItem, write_compound_file};
use pivots::Caches;
use properties::add_properties;
use sheet::Context;
use stream::{Substream, record_at, substream, too_old};
use strings::SharedTexts;
use styles::Styles;

/// The version of the records of Excel 97 and all later versions.
const VERSION: u16 = 0x0600;

const MICROSOFT_RELATIONSHIPS: &str = "http://schemas.microsoft.com/office/2006/relationships";

/// A workbook of Excel 97 to 2003.
#[derive(Debug)]
pub struct OldWorkbook {
    /// The records of the workbook and its sheets.
    stream: Vec<u8>,
    encryption: Option<Encryption>,
    /// The project with the macros, as the XML format has it.
    macros: Option<Vec<u8>>,
    /// Data of other applications, and what it is.
    custom: Vec<[Vec<u8>; 2]>,
    /// The data of embedded objects and controls.
    companions: Companions,
    /// The data of pivot tables.
    caches: pivots::Streams,
    /// What the file says about the workbook as a document.
    properties: [Option<Vec<u8>>; 2],
    /// What stands beside the workbook and cannot be read or taken over.
    left_out: Vec<String>,
}

/// Whether records begin the way that those of a workbook do in any version of Excel.
fn begins_workbook(stream: &[u8]) -> bool {
    let start = stream.first_chunk::<4>();
    start.is_some_and(|[kind, version, size, more]| {
        *kind == 0x09 && matches!(version, 0 | 2 | 4 | 8) && (4..=16).contains(size) && *more == 0
    })
}

/// The names of the stream. Excel 95 used the second one, and some other programs still do.
const STREAMS: [&str; 2] = ["Workbook", "Book"];

impl OldWorkbook {
    /// Reads a file, if it is a compound file with a workbook. Older versions of Excel wrote the
    /// records alone.
    pub fn read(bytes: &[u8]) -> OmResult<Option<Self>> {
        if !CompoundFile::has_signature(bytes) {
            return if begins_workbook(bytes) {
                Self::from_stream(bytes.to_vec()).map(Some)
            } else {
                Ok(None)
            };
        }
        let file = CompoundFile::parse(bytes)?;
        for name in STREAMS {
            let Some(stream) = file.stream(name)? else {
                continue;
            };
            if !begins_workbook(&stream) {
                return Err(damaged("it does not begin where it should"));
            }
            let mut workbook = Self::from_stream(stream)?;
            workbook.read_companions(&file);
            return Ok(Some(workbook));
        }
        Ok(None)
    }

    fn from_stream(stream: Vec<u8>) -> OmResult<Self> {
        let (kind, data, _) = record_at(&stream, 0)?;
        let version = data.get(..2).map(|version| [version[0], version[1]]);
        if kind != kind::BOF || version.map(u16::from_le_bytes) != Some(VERSION) {
            return Err(too_old());
        }
        Ok(Self {
            encryption: Encryption::of(&stream)?,
            stream,
            macros: None,
            custom: Vec::new(),
            companions: Companions::default(),
            caches: pivots::Streams::new(),
            properties: [None, None],
            left_out: Vec::new(),
        })
    }

    /// Reads what stands beside the workbook. It can be opened without that.
    fn read_companions(&mut self, file: &CompoundFile<'_>) {
        let macros = file.storage(&["_VBA_PROJECT_CUR"]);
        match macros.and_then(|items| items.map(write_compound_file).transpose()) {
            Ok(macros) => self.macros = macros,
            Err(_) => self.left_out.push("macros that are damaged".to_string()),
        }
        // They vouch for the file as it is, and not for a translation.
        let mut storages = file.storage_names().into_iter();
        if storages.any(|name| name.eq_ignore_ascii_case("_xmlsignatures"))
            || !matches!(file.stream("_signatures"), Ok(None))
        {
            self.left_out.push("the digital signatures".to_string());
        }
        for (name, properties) in ["\u{5}SummaryInformation", "\u{5}DocumentSummaryInformation"]
            .into_iter()
            .zip(&mut self.properties)
        {
            match file.stream(name) {
                Ok(stream) => *properties = stream,
                Err(_) => {
                    let what = "properties of the document";
                    self.left_out.push(what.to_string());
                }
            }
        }
        if let Ok(Some(items)) = file.storage(&["MsoDataStore"]) {
            for (_, item) in items.items {
                let CompoundItem::Storage(item) = item else {
                    continue;
                };
                let stream = |name: &str| {
                    let mut item = item.items.iter();
                    let stream = item.find(|(other, _)| other.eq_ignore_ascii_case(name));
                    match stream {
                        Some((_, CompoundItem::Stream(stream))) => stream.clone(),
                        _ => Vec::new(),
                    }
                };
                self.custom.push([stream("Item"), stream("Properties")]);
            }
        }
        // A stream that is missing is noticed where the workbook speaks of it.
        if let Ok(Some(items)) = file.storage(&["_SX_DB_CUR"]) {
            for (name, item) in items.items {
                if let (Some(number), CompoundItem::Stream(stream)) =
                    (pivots::stream_number(&name), item)
                {
                    self.caches.insert(number, stream);
                }
            }
        }
        let (companions, is_damaged) = Companions::read(file);
        self.companions = companions;
        if is_damaged {
            let what = "objects of other applications whose data are missing";
            self.left_out.push(what.to_string());
        }
        if matches!(file.stream("Revision Log"), Ok(Some(_)) | Err(_)) {
            self.left_out.push("the history of changes".to_string());
        }
    }

    pub fn is_encrypted(&self) -> bool {
        self.encryption.is_some()
    }

    /// Makes an encrypted workbook readable, and says whether the password is the right one.
    pub fn decrypt(&mut self, password: &str) -> OmResult<bool> {
        let Some(encryption) = &self.encryption else {
            return Ok(true);
        };
        let Some(stream) = encryption.decrypt(&self.stream, password)? else {
            return Ok(false);
        };
        for stream in self.caches.values_mut() {
            // One that is damaged stays as it is, and is noticed later.
            if let Ok(Some(readable)) = encryption.decrypt(stream, password) {
                *stream = readable;
            }
        }
        self.stream = stream;
        self.encryption = None;
        Ok(true)
    }

    /// Translates the workbook into the XML format.
    pub fn convert(&self) -> OmResult<Converted> {
        if self.is_encrypted() {
            return Err(OmError::new(
                OmErrorCode::PasswordRequired,
                "the workbook is encrypted and needs a password",
            ));
        }
        let mut report = Report::default();
        for what in &self.left_out {
            report.leave_out(what.as_str());
        }
        let package = self.package(&mut report)?;
        let mut converted = crate::xlsb::convert(&package)?;
        let mut left_out = report.left_out;
        converted.left_out.retain(|what| !left_out.contains(what));
        left_out.append(&mut converted.left_out);
        converted.left_out = left_out;
        Ok(converted)
    }

    /// Puts the parts of the workbook together.
    fn package(&self, report: &mut Report) -> OmResult<office_opc::OpcPackage> {
        let workbook = substream(&self.stream, 0)?;
        let globals = Globals::read(&workbook.records, report)?;
        let mut styles = Styles::read(&workbook.records, report)?;
        let texts = SharedTexts::read(&workbook.records);
        let scope = globals.scope();
        let references = globals.references();
        let mut art = Art::new(&workbook);

        let mut package = Package::default();
        let main = package.add(
            "xl/workbook.bin".to_string(),
            "application/vnd.ms-excel.sheet.binary.macroEnabled.main",
            Vec::new(),
        );
        package.relate_root("officeDocument", main);
        let mut caches = Caches::write(
            &workbook.records,
            &self.caches,
            &globals,
            &mut package,
            main,
            report,
        );
        let mut calculation = None;
        let mut relationships = Vec::new();
        for (old_number, sheet) in globals.sheets.iter().enumerate() {
            let Some(number) = sheet.number else {
                continue;
            };
            let stream = substream(&self.stream, sheet.place)?;
            if stream.version != VERSION {
                return Err(too_old());
            }
            let target = Target::of(sheet, &stream);
            let name = format!("xl/{}/sheet{}.bin", target.folder, number + 1);
            let part = package.add(name, target.content_type, Vec::new());
            relationships.push(package.relate(main, &target.relationship, part));
            let mut context = Context {
                globals: &globals,
                scope: &scope,
                references: &references,
                art: &mut art,
                companions: &self.companions,
                styles: &mut styles,
                caches: &mut caches,
                text_count: texts.count(),
                package: &mut package,
                part,
                old_number,
                number,
                name: &sheet.name,
                report,
            };
            let records = if sheet.kind == ListedKind::Chart {
                charts::sheet::sheet(&stream, &mut context)?
            } else {
                let (records, says) = sheet::sheet(&stream, &mut context)?;
                calculation.get_or_insert(says);
                records
            };
            package.set_bytes(part, records.into_bytes());
        }

        let calculation = calculation.unwrap_or_default();
        let links = globals.links.write(&mut package, main, |first, last| {
            globals.new_sheets(first, last)
        });
        let records = globals.write(&relationships, links, caches.records, &calculation, report);
        package.set_bytes(main, records.into_bytes());
        if let Some(theme) = styles.theme() {
            let part = package.add(
                "xl/theme/theme1.xml".to_string(),
                "application/vnd.openxmlformats-officedocument.theme+xml",
                theme,
            );
            package.relate(main, "theme", part);
        }
        let part = package.add(
            "xl/styles.bin".to_string(),
            "application/vnd.ms-excel.styles",
            styles.part(),
        );
        package.relate(main, "styles", part);
        if texts.count() > 0 {
            let part = package.add(
                "xl/sharedStrings.bin".to_string(),
                "application/vnd.ms-excel.sharedStrings",
                texts.part(&styles),
            );
            package.relate(main, "sharedStrings", part);
        }
        self.add_companions(&mut package, main, report);
        package.finish()
    }

    /// Adds what stood beside the workbook.
    fn add_companions(&self, package: &mut Package, main: usize, report: &mut Report) {
        if let Some(macros) = &self.macros {
            let part = package.add(
                "xl/vbaProject.bin".to_string(),
                "application/vnd.ms-office.vbaProject",
                macros.clone(),
            );
            package.relate(main, &format!("{MICROSOFT_RELATIONSHIPS}/vbaProject"), part);
        }
        for (index, [item, properties]) in self.custom.iter().enumerate() {
            let number = index + 1;
            let name = format!("customXml/item{number}.xml");
            let part = package.add(name, "application/xml", item.clone());
            package.relate(main, "customXml", part);
            let properties = package.add(
                format!("customXml/itemProps{number}.xml"),
                "application/vnd.openxmlformats-officedocument.customXmlProperties+xml",
                properties.clone(),
            );
            package.relate(part, "customXmlProps", properties);
        }
        add_properties(&self.properties, package, report);
    }
}

/// What a sheet becomes: the folder and the content type of its part, and how the workbook
/// refers to it.
struct Target {
    folder: &'static str,
    content_type: &'static str,
    relationship: String,
}

impl Target {
    fn of(sheet: &ListedSheet, stream: &Substream<'_>) -> Self {
        let has = |kind: u16| stream.records.iter().any(|record| record.kind == kind);
        let mut records = stream.records.iter();
        let flags = records.find(|record| record.kind == kind::WS_BOOL);
        let flags = flags.and_then(|record| record.pieces().u16().ok());
        let (folder, content_type, relationship) = match sheet.kind {
            ListedKind::Macros if has(kind::INTL) => (
                "macrosheets",
                "application/vnd.ms-excel.intlmacrosheet",
                format!("{MICROSOFT_RELATIONSHIPS}/xlIntlMacrosheet"),
            ),
            ListedKind::Macros => (
                "macrosheets",
                "application/vnd.ms-excel.macrosheet",
                format!("{MICROSOFT_RELATIONSHIPS}/xlMacrosheet"),
            ),
            ListedKind::Cells if flags.is_some_and(|flags| flags & 1 << 4 != 0) => (
                "dialogsheets",
                "application/vnd.ms-excel.dialogsheet",
                "dialogsheet".to_string(),
            ),
            ListedKind::Chart => (
                "chartsheets",
                "application/vnd.ms-excel.chartsheet",
                "chartsheet".to_string(),
            ),
            _ => (
                "worksheets",
                "application/vnd.ms-excel.worksheet",
                "worksheet".to_string(),
            ),
        };
        Self {
            folder,
            content_type,
            relationship,
        }
    }
}
