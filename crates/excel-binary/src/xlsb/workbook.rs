//! `workbook.bin`: the sheets, names, and settings of a workbook.

use super::passwords::PasswordHash;
use super::{Report, children, kind, records_of};
use crate::formula::{Book, DefinedName, Place, References, SheetSpan, Tokens, formula_text};
use crate::records::{Record, Values, damaged};
use crate::xml::{MAIN, RELATIONSHIPS, Xml, number, xstring};
use office_common::OmResult;
use std::collections::BTreeSet;

/// A sheet as the workbook lists it.
#[derive(Debug, Clone)]
pub(super) struct ListedSheet {
    pub name: String,
    pub relationship: String,
    id: u32,
    state: u32,
}

/// A name with its formula, which can be written once all references are known.
#[derive(Debug, Clone)]
struct Name<'a> {
    text: String,
    sheet: Option<usize>,
    flags: u32,
    shortcut: u8,
    formula: Option<Tokens<'a>>,
    comment: Option<String>,
    menu: Option<String>,
    description: Option<String>,
}

/// Where a workbook that this one refers to is described.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) enum Link {
    Itself,
    Placeholders(Vec<String>),
    Relationship(String),
}

#[derive(Debug)]
pub(super) struct Workbook<'a> {
    records: Vec<Record<'a>>,
    pub sheets: Vec<ListedSheet>,
    names: Vec<Name<'a>>,
    pub links: Vec<Link>,
    pub spans: Vec<SheetSpan>,
    /// The numbers and the relationships of the caches of pivot tables.
    pub caches: Vec<(u32, String)>,
    /// Whether days are counted from 1904.
    pub is_1904: bool,
}

fn sheet(values: Values<'_>) -> OmResult<ListedSheet> {
    // Excel 2007 wrote one more number before it was released.
    listed_sheet(values, 0).or_else(|error| listed_sheet(values, 4).map_err(|_| error))
}

fn listed_sheet(mut values: Values<'_>, unknown: usize) -> OmResult<ListedSheet> {
    let state = values.u32()?;
    values.skip(unknown)?;
    let id = values.u32()?;
    let relationship = values.optional_text()?.unwrap_or_default();
    let name = values.text()?;
    Ok(ListedSheet {
        name,
        relationship,
        id,
        state,
    })
}

/// Gives sheets a number of their own that have none.
fn number_sheets(sheets: &mut [ListedSheet]) {
    let mut used = BTreeSet::from([0]);
    let mut without = Vec::new();
    for (index, sheet) in sheets.iter().enumerate() {
        if !used.insert(sheet.id) {
            without.push(index);
        }
    }
    let mut free = (1..).filter(|id| !used.contains(id));
    for index in without {
        sheets[index].id = free.next().expect("there are more numbers than sheets");
    }
}

const MACRO: u32 = 1 << 3;
const BUILT_IN: u32 = 1 << 5;
const FUTURE_FUNCTION: u32 = 1 << 17;

fn name<'a>(values: &mut Values<'a>) -> OmResult<Name<'a>> {
    let flags = values.u32()?;
    let shortcut = values.u8()?;
    let sheet = values.u32()?;
    let mut text = values.text()?;
    let is_prefixed = text
        .get(..6)
        .is_some_and(|start| start.eq_ignore_ascii_case("_xlnm."));
    if flags & BUILT_IN != 0 && !is_prefixed {
        text.insert_str(0, "_xlnm.");
    }
    let formula = Tokens::read(values)?;
    let comment = values.optional_text()?;
    let mut name = Name {
        text,
        sheet: (sheet != u32::MAX).then_some(sheet as usize),
        flags,
        shortcut,
        formula: (!formula.tokens.is_empty()).then_some(formula),
        comment,
        menu: None,
        description: None,
    };
    if flags & MACRO != 0 {
        values.optional_text()?;
        name.menu = values.optional_text()?;
        name.description = values.optional_text()?;
    }
    Ok(name)
}

impl<'a> Workbook<'a> {
    pub fn read(part: &'a [u8], report: &mut Report) -> OmResult<Self> {
        let mut workbook = Self {
            records: records_of(part)?,
            sheets: Vec::new(),
            names: Vec::new(),
            links: Vec::new(),
            spans: Vec::new(),
            caches: Vec::new(),
            is_1904: false,
        };
        for record in &workbook.records {
            let mut values = record.values();
            match record.kind {
                kind::BUNDLE_SH => workbook.sheets.push(sheet(values)?),
                // Some programs write the record without anything in it.
                kind::WB_PROP => {
                    workbook.is_1904 = record.data.first().is_some_and(|flags| flags & 1 != 0);
                }
                kind::BEGIN_PIVOT_CACHE_ID => {
                    workbook.caches.push((values.u32()?, values.text()?));
                }
                kind::SUP_SELF => workbook.links.push(Link::Itself),
                kind::SUP_SAME | kind::SUP_ADDIN => {
                    workbook.links.push(Link::Placeholders(Vec::new()));
                }
                kind::SUP_BOOK_SRC => {
                    let relationship = values.optional_text()?.unwrap_or_default();
                    workbook.links.push(Link::Relationship(relationship));
                }
                kind::PLACEHOLDER_NAME => {
                    if let Some(Link::Placeholders(names)) = workbook.links.last_mut() {
                        names.push(values.text()?);
                    }
                }
                kind::EXTERN_SHEET => {
                    for _ in 0..values.count(12)? {
                        workbook.spans.push(SheetSpan {
                            book: values.u32()? as usize,
                            first: values.i32()?,
                            last: values.i32()?,
                        });
                    }
                }
                // Formulas count names, so one that cannot be read keeps its place.
                kind::NAME => workbook.names.push(name(&mut values).unwrap_or_else(|_| {
                    report.leave_out("a name that is damaged");
                    Name {
                        text: "#NAME?".to_string(),
                        sheet: None,
                        flags: FUTURE_FUNCTION,
                        shortcut: 0,
                        formula: None,
                        comment: None,
                        menu: None,
                        description: None,
                    }
                })),
                _ => {}
            }
        }
        if workbook.sheets.is_empty() {
            return Err(damaged("it has no sheets"));
        }
        number_sheets(&mut workbook.sheets);
        let is_missing = |name: &Name<'_>| {
            let sheet = name.sheet;
            sheet.is_some_and(|sheet| sheet >= workbook.sheets.len())
        };
        if workbook.names.iter().any(is_missing) {
            return Err(damaged("a name belongs to a sheet that does not exist"));
        }
        Ok(workbook)
    }

    /// What formulas can refer to, apart from tables.
    pub fn references(&self, books: Vec<Book>) -> References {
        let names = self.names.iter().map(|name| DefinedName {
            text: name.text.clone(),
            sheet: name.sheet,
        });
        References {
            sheets: self.sheets.iter().map(|sheet| sheet.name.clone()).collect(),
            books,
            spans: self.spans.clone(),
            names: names.collect(),
            tables: Default::default(),
        }
    }

    /// Writes the workbook. `caches` are the relationships to the caches that it still has.
    pub fn write(
        &self,
        references: &References,
        caches: &BTreeSet<String>,
        report: &mut Report,
    ) -> OmResult<Vec<u8>> {
        let mut xml = Xml::new();
        xml.start("workbook").attribute("xmlns", MAIN);
        xml.attribute("xmlns:r", RELATIONSHIPS);
        let mut position = 0;
        let mut password = None;
        let mut has_names = false;
        let mut extensions = Xml::piece();
        while let Some(record) = self.records.get(position) {
            position += 1;
            let values = record.values();
            match record.kind {
                kind::BEGIN_BOOK | kind::END_BOOK => {}
                kind::FILE_VERSION => {
                    report.attempt(&mut xml, "the version of Excel", |xml| {
                        file_version(xml, values)
                    });
                }
                kind::FILE_SHARING_ISO | kind::BOOK_PROTECTION_ISO => password = Some(record),
                kind::FILE_SHARING => {
                    let password = password.take();
                    report.attempt(&mut xml, "the protection against changes", |xml| {
                        file_sharing(xml, values, password)
                    });
                }
                kind::WB_PROP => {
                    report.attempt(&mut xml, "settings of the workbook", |xml| {
                        properties(xml, values)
                    });
                }
                kind::BOOK_PROTECTION => {
                    let password = password.take();
                    report.attempt(&mut xml, "the protection of the workbook", |xml| {
                        protection(xml, values, password)
                    });
                }
                kind::BEGIN_BOOK_VIEWS => {
                    let inner = children(&self.records, &mut position, kind::END_BOOK_VIEWS);
                    report.attempt(&mut xml, "the window of the workbook", |xml| {
                        xml.start("bookViews");
                        for record in inner {
                            if record.kind == kind::BOOK_VIEW {
                                view(xml, record.values())?;
                            }
                        }
                        xml.end();
                        Ok(())
                    });
                }
                kind::BEGIN_BUNDLE_SHS => {
                    children(&self.records, &mut position, kind::END_BUNDLE_SHS);
                    self.write_sheets(&mut xml);
                }
                kind::BEGIN_EXTERNALS => {
                    children(&self.records, &mut position, kind::END_EXTERNALS);
                    self.write_links(&mut xml);
                }
                kind::NAME => {
                    if !std::mem::replace(&mut has_names, true) {
                        self.write_names(&mut xml, references, report);
                    }
                }
                kind::CALC_PROP => {
                    report.attempt(&mut xml, "settings of the calculation", |xml| {
                        calculation(xml, values)
                    });
                }
                kind::OLE_SIZE => {
                    report.attempt(&mut xml, "the size of an embedded workbook", |xml| {
                        let range = record.values().range()?;
                        xml.start("oleSize").attribute("ref", range).end();
                        Ok(())
                    });
                }
                kind::FILE_RECOVER => {
                    if record.data.first().is_some_and(|flags| flags & 1 != 0) {
                        xml.start("fileRecoveryPr").attribute("autoRecover", 0);
                        xml.end();
                    }
                }
                kind::FRT_BEGIN => {
                    let inner = children(&self.records, &mut position, kind::FRT_END);
                    later_records(&mut extensions, inner, report);
                }
                kind::BEGIN_PIVOT_CACHE_IDS => {
                    children(&self.records, &mut position, kind::END_PIVOT_CACHE_IDS);
                    let mut list = Xml::piece();
                    for (number, id) in &self.caches {
                        if caches.contains(id) {
                            list.start("pivotCache").attribute("cacheId", number);
                            list.attribute("r:id", id).end();
                        }
                    }
                    if !list.is_empty() {
                        xml.start("pivotCaches").insert(list).end();
                    }
                }
                kind::USER_BOOK_VIEW => {
                    report.leave_out("the views that users saved");
                }
                kind::WEB_OPT => report.leave_out("how the workbook becomes a web page"),
                // Whether smart tags are shown, which Excel no longer knows, and where the file
                // was when it was saved.
                kind::WB_FACTOID | kind::ABS_PATH15 => {}
                other => report.leave_out_kind("the workbook", other),
            }
        }
        if !extensions.is_empty() {
            xml.start("extLst").insert(extensions).end();
        }
        xml.end();
        Ok(xml.into_bytes())
    }

    fn write_sheets(&self, xml: &mut Xml) {
        xml.start("sheets");
        for sheet in &self.sheets {
            xml.start("sheet").attribute("name", xstring(&sheet.name));
            xml.attribute("sheetId", sheet.id);
            match sheet.state {
                1 => xml.attribute("state", "hidden"),
                2 => xml.attribute("state", "veryHidden"),
                _ => xml,
            };
            xml.attribute("r:id", &sheet.relationship).end();
        }
        xml.end();
    }

    fn write_links(&self, xml: &mut Xml) {
        let mut list = Xml::piece();
        for link in &self.links {
            if let Link::Relationship(id) = link {
                list.start("externalReference").attribute("r:id", id).end();
            }
        }
        if !list.is_empty() {
            xml.start("externalReferences").insert(list).end();
        }
    }

    fn write_names(&self, xml: &mut Xml, references: &References, report: &mut Report) {
        let mut list = Xml::piece();
        for name in &self.names {
            // Functions of later versions of Excel, and names that only formulas know.
            let formula = name.formula.filter(|_| name.flags & FUTURE_FUNCTION == 0);
            let Some(formula) = formula else { continue };
            let text = match formula_text(formula, references, Place::default()) {
                Ok(text) => text,
                Err(why) => {
                    report.leave_out(format!("the name {}: {}", name.text, why.0));
                    continue;
                }
            };
            let has = |bit: u32| name.flags >> bit & 1 != 0;
            list.start("definedName");
            list.attribute("name", xstring(&name.text));
            for (attribute, text) in [
                ("comment", &name.comment),
                ("customMenu", &name.menu),
                ("description", &name.description),
            ] {
                let text = text.as_ref().filter(|text| !text.is_empty());
                list.optional(attribute, text.map(|text| xstring(text)));
            }
            list.optional("localSheetId", name.sheet);
            list.flag("hidden", has(0), false);
            list.flag("function", has(1), false);
            list.flag("vbProcedure", has(2), false);
            list.flag("xlm", has(3), false);
            if has(3) && name.flags >> 6 & 0x1FF != 0 {
                list.attribute("functionGroupId", name.flags >> 6 & 0x1FF);
            }
            if name.shortcut != 0 {
                list.attribute("shortcutKey", char::from(name.shortcut));
            }
            list.flag("publishToServer", has(15), false);
            list.flag("workbookParameter", has(16), false);
            list.text(&text).end();
        }
        if !list.is_empty() {
            xml.start("definedNames").insert(list).end();
        }
    }
}

fn file_version(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let bytes = values.take(16)?;
    xml.start("fileVersion");
    for name in ["appName", "lastEdited", "lowestEdited", "rupBuild"] {
        let text = values.text()?;
        if !text.is_empty() {
            xml.attribute(name, xstring(&text));
        }
    }
    if bytes.iter().any(|byte| *byte != 0) {
        // The first three groups are numbers, whose bytes stand the other way round.
        let order = [3, 2, 1, 0, 5, 4, 7, 6, 8, 9, 10, 11, 12, 13, 14, 15];
        let digits = order.map(|index: usize| format!("{:02X}", bytes[index]));
        let digits = digits.concat();
        let groups = [
            &digits[..8],
            &digits[8..12],
            &digits[12..16],
            &digits[16..20],
            &digits[20..],
        ];
        xml.attribute("codeName", format!("{{{}}}", groups.join("-")));
    }
    xml.end();
    Ok(())
}

fn file_sharing(
    xml: &mut Xml,
    mut values: Values<'_>,
    password: Option<&Record<'_>>,
) -> OmResult<()> {
    let is_recommended = values.u16()? != 0;
    let verifier = values.u16()?;
    let user = values.optional_text()?;
    if !is_recommended && verifier == 0 && password.is_none() {
        return Ok(());
    }
    xml.start("fileSharing");
    xml.flag("readOnlyRecommended", is_recommended, false);
    xml.optional("userName", user.map(|user| xstring(&user)));
    if let Some(record) = password {
        let mut values = record.values();
        let spins = values.u32()?;
        values.skip(2)?;
        values.optional_text()?;
        PasswordHash::read(&mut values)?.write(xml, "", spins);
    } else if verifier != 0 {
        xml.attribute("reservationPassword", format!("{verifier:04X}"));
    }
    xml.end();
    Ok(())
}

fn properties(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let flags = values.u32()?;
    // The first number says when dates start, which must not get lost.
    let theme = values.u32().unwrap_or(0);
    let name = values.text().unwrap_or_default();
    let has = |bit: u32| flags >> bit & 1 != 0;
    xml.start("workbookPr");
    xml.flag("date1904", has(0), false);
    match flags >> 13 & 3 {
        1 => xml.attribute("showObjects", "placeholders"),
        2 => xml.attribute("showObjects", "none"),
        _ => xml,
    };
    xml.flag("showBorderUnselectedTables", !has(2), true);
    xml.flag("filterPrivacy", has(3), false);
    xml.flag("promptedSolutions", has(4), false);
    xml.flag("showInkAnnotation", has(5), true);
    xml.flag("backupFile", has(6), false);
    xml.flag("saveExternalLinkValues", !has(7), true);
    match flags >> 8 & 3 {
        1 => xml.attribute("updateLinks", "never"),
        2 => xml.attribute("updateLinks", "always"),
        _ => xml,
    };
    if !name.is_empty() {
        xml.attribute("codeName", xstring(&name));
    }
    xml.flag("hidePivotFieldList", has(10), false);
    xml.flag("showPivotChartFilter", has(15), false);
    xml.flag("publishItems", has(11), false);
    xml.flag("checkCompatibility", has(12), false);
    xml.flag("autoCompressPictures", has(16), true);
    xml.flag("refreshAllConnections", has(18), false);
    if theme != 0 {
        xml.attribute("defaultThemeVersion", theme);
    }
    xml.end();
    Ok(())
}

fn protection(
    xml: &mut Xml,
    mut values: Values<'_>,
    password: Option<&Record<'_>>,
) -> OmResult<()> {
    let (book, revisions) = (values.u16()?, values.u16()?);
    let flags = values.u16()?;
    if flags & 7 == 0 {
        return Ok(());
    }
    xml.start("workbookProtection");
    if let Some(record) = password {
        let mut values = record.values();
        let (book_spins, revision_spins) = (values.u32()?, values.u32()?);
        values.skip(2)?;
        PasswordHash::read(&mut values)?.write(xml, "workbook", book_spins);
        PasswordHash::read(&mut values)?.write(xml, "revisions", revision_spins);
    } else {
        for (name, verifier) in [("workbookPassword", book), ("revisionsPassword", revisions)] {
            if verifier != 0 {
                xml.attribute(name, format!("{verifier:04X}"));
            }
        }
    }
    xml.flag("lockStructure", flags & 1 != 0, false);
    xml.flag("lockWindows", flags & 2 != 0, false);
    xml.flag("lockRevision", flags & 4 != 0, false).end();
    Ok(())
}

fn view(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let (x, y) = (values.i32()?, values.i32()?);
    let (width, height) = (values.u32()?, values.u32()?);
    let (ratio, first, active) = (values.u32()?, values.u32()?, values.u32()?);
    let flags = values.u8()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    xml.start("workbookView");
    if has(1) {
        xml.attribute("visibility", "veryHidden");
    } else if has(0) {
        xml.attribute("visibility", "hidden");
    }
    xml.flag("minimized", has(2), false);
    xml.flag("showHorizontalScroll", has(3), true);
    xml.flag("showVerticalScroll", has(4), true);
    xml.flag("showSheetTabs", has(5), true);
    xml.attribute("xWindow", x).attribute("yWindow", y);
    xml.attribute("windowWidth", width);
    xml.attribute("windowHeight", height);
    if ratio != 600 {
        xml.attribute("tabRatio", ratio);
    }
    for (name, sheet) in [("firstSheet", first), ("activeTab", active)] {
        if sheet != 0 {
            xml.attribute(name, sheet);
        }
    }
    xml.flag("autoFilterDateGrouping", has(6), true).end();
    Ok(())
}

/// Writes what only versions after Excel 2007 know about a workbook.
fn later_records(xml: &mut Xml, records: &[Record<'_>], report: &mut Report) {
    const X15: &str = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
    const FEATURES: &str = "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures";
    const COMPATIBILITY: &str =
        "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion";
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        match record.kind {
            kind::WORK_BOOK_PR15 => {
                let tracks = record.data.first().is_some_and(|flags| flags & 1 != 0);
                xml.start("ext");
                xml.attribute("uri", "{140A7094-0E35-4892-8432-C4D2E57EDEB5}");
                xml.start("x15:workbookPr").attribute("xmlns:x15", X15);
                xml.attribute("chartTrackingRefBase", u8::from(tracks));
                xml.end().end();
            }
            kind::BEGIN_CALC_FEATURES => {
                let end = kind::END_CALC_FEATURES;
                let mut list = Xml::piece();
                for record in children(records, &mut position, end) {
                    let mut values = record.values();
                    let name = values.skip(4).and_then(|()| values.text());
                    if let Ok(name) = name {
                        list.start("xcalcf:feature");
                        list.attribute("name", xstring(&name)).end();
                    }
                }
                if !list.is_empty() {
                    xml.start("ext");
                    xml.attribute("uri", "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}");
                    xml.start("xcalcf:calcFeatures");
                    xml.attribute("xmlns:xcalcf", FEATURES);
                    xml.insert(list).end().end();
                }
            }
            kind::WORKBOOK_COMPATIBILITY_VERSION => {
                let mut values = record.values();
                let versions = values
                    .skip(4)
                    .and_then(|()| Ok((values.u32()?, values.u32()?)));
                if let Ok((warns_below, version)) = versions {
                    xml.start("ext");
                    xml.attribute("uri", "{D14903EA-33C4-47F7-8F05-3474C54BE107}");
                    xml.start("xlwcv:version")
                        .attribute("xmlns:xlwcv", COMPATIBILITY);
                    xml.attribute("setVersion", version);
                    if warns_below != 0 {
                        xml.attribute("warnBelowVersion", warns_below);
                    }
                    xml.end().end();
                }
            }
            other => report.leave_out_kind("the workbook", other),
        }
    }
}

fn calculation(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let id = values.u32()?;
    let mode = values.u32()?;
    let iterations = values.u32()?;
    let change = values.f64()?;
    let threads = values.i32()?;
    // Early files have the first half of the flags only.
    let flags = u16::from(values.u8()?) | u16::from(values.u8().unwrap_or(0)) << 8;
    let has = |bit: u32| flags >> bit & 1 != 0;
    xml.start("calcPr").attribute("calcId", id);
    match mode {
        0 => xml.attribute("calcMode", "manual"),
        2 => xml.attribute("calcMode", "autoNoTable"),
        _ => xml,
    };
    xml.flag("fullCalcOnLoad", has(0), false);
    if !has(1) {
        xml.attribute("refMode", "R1C1");
    }
    xml.flag("iterate", has(2), false);
    if iterations != 100 {
        xml.attribute("iterateCount", iterations);
    }
    if change != 0.001 {
        xml.attribute("iterateDelta", number(change));
    }
    xml.flag("fullPrecision", has(3), true);
    xml.flag("calcCompleted", !has(4), true);
    xml.flag("calcOnSave", has(5), true);
    xml.flag("concurrentCalc", has(6), true);
    if has(7) && threads > 0 {
        xml.attribute("concurrentManualCount", threads);
    }
    xml.flag("forceFullCalc", has(8), false).end();
    Ok(())
}
