//! The first part of the stream: the sheets, names, and settings of the workbook.

use super::build::{Bytes, Records};
use super::formula::{Place, Scope, Widened, widen};
use super::links::Links;
use super::stream::{Biff, Pieces};
use super::{Report, kind};
use crate::formula::{DefinedName, References, has_plain_name};
use crate::records::{Range, damaged};
use crate::xlsb::kind as new;
use office_common::OmResult;
use std::collections::BTreeSet;

/// A sheet as the workbook lists it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct ListedSheet {
    pub name: String,
    /// Where it begins in the stream.
    pub place: usize,
    pub kind: ListedKind,
    state: u8,
    /// Its number in the new workbook, which has no sheets for the modules of Excel 95.
    pub number: Option<usize>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum ListedKind {
    Cells,
    Macros,
    Chart,
    Module,
}

struct Name {
    text: String,
    /// The number of its sheet in the old workbook.
    sheet: Option<usize>,
    flags: u16,
    shortcut: u8,
    tokens: Vec<u8>,
    extra: Vec<u8>,
    comment: Option<String>,
}

/// The names that Excel has itself, by their numbers.
pub(super) const OWN_NAMES: [&str; 14] = [
    "Consolidate_Area",
    "Auto_Open",
    "Auto_Close",
    "Extract",
    "Database",
    "Criteria",
    "Print_Area",
    "Print_Titles",
    "Recorder",
    "Data_Form",
    "Auto_Activate",
    "Auto_Deactivate",
    "Sheet_Title",
    "_FilterDatabase",
];

const IS_BUILT_IN: u16 = 1 << 5;
const MAX_SHEET_NAME: usize = 31;
const IS_MACRO: u16 = 1 << 3;

#[derive(Default)]
pub(super) struct Globals {
    pub sheets: Vec<ListedSheet>,
    names: Vec<Name>,
    pub links: Links,
    /// What the workbook says of itself, in the order of its new parts.
    settings: Settings,
}

#[derive(Default)]
struct Settings {
    sharing: Option<Bytes>,
    is_1904: bool,
    book: u16,
    extended: u32,
    /// Whether ink, and then the filters of pivot charts, are shown, and what is published.
    more: [u8; 2],
    checks_compatibility: bool,
    refreshes: bool,
    objects: u16,
    code_name: String,
    is_protected: [bool; 3],
    verifiers: [u16; 2],
    windows: Vec<Bytes>,
    engine: u32,
    is_precise: bool,
    is_forced: bool,
    threads: [u32; 3],
    size: Option<Range>,
}

/// How the sheets say that formulas are calculated. They all say the same.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct Calculation {
    pub mode: u16,
    pub iterations: u16,
    pub change: f64,
    pub iterates: bool,
    pub has_letters: bool,
    pub saves_calculated: bool,
    pub is_uncalculated: bool,
}

impl Default for Calculation {
    fn default() -> Self {
        Self {
            mode: 1,
            iterations: 100,
            change: 0.001,
            iterates: false,
            has_letters: true,
            saves_calculated: true,
            is_uncalculated: false,
        }
    }
}

fn listed_sheet(mut values: Pieces<'_>) -> OmResult<ListedSheet> {
    let place = values.u32()? as usize;
    let (state, kind) = (values.u8()? & 3, values.u8()?);
    Ok(ListedSheet {
        name: values.short_text()?,
        place,
        kind: match kind {
            1 => ListedKind::Macros,
            2 => ListedKind::Chart,
            6 => ListedKind::Module,
            _ => ListedKind::Cells,
        },
        state,
        number: None,
    })
}

impl Name {
    fn read(mut values: Pieces<'_>) -> OmResult<Self> {
        let flags = values.u16()?;
        let shortcut = values.u8()?;
        let length = usize::from(values.u8()?);
        let size = usize::from(values.u16()?);
        values.skip(2)?;
        let sheet = usize::from(values.u16()?);
        values.skip(4)?;
        let mut text = values.text_of(length)?;
        if flags & IS_BUILT_IN != 0 {
            let number = text.chars().next().map_or(0, u32::from) as usize;
            if let Some(name) = OWN_NAMES.get(number).filter(|_| length == 1) {
                text = (*name).to_string();
            }
        }
        Ok(Self {
            text,
            sheet: sheet.checked_sub(1),
            flags,
            shortcut,
            tokens: values.take(size)?.to_vec(),
            extra: values.rest().to_vec(),
            comment: None,
        })
    }

    /// One that keeps its place, because formulas count names.
    fn unknown() -> Self {
        Self {
            text: "#NAME?".to_string(),
            sheet: None,
            flags: 1,
            shortcut: 0,
            tokens: Vec::new(),
            extra: Vec::new(),
            comment: None,
        }
    }
}

impl Globals {
    /// Whether days are counted from the first one of 1904.
    pub fn is_1904(&self) -> bool {
        self.settings.is_1904
    }

    pub fn read(records: &[Biff<'_>], report: &mut Report) -> OmResult<Self> {
        let mut globals = Self {
            links: Links::read(records, report)?,
            ..Self::default()
        };
        globals.settings.is_precise = true;
        for record in records {
            let mut values = record.pieces();
            match record.kind {
                kind::BOUND_SHEET8 => globals.sheets.push(listed_sheet(values)?),
                kind::LBL => globals.names.push(Name::read(values).unwrap_or_else(|_| {
                    report.leave_out("a name that is damaged");
                    Name::unknown()
                })),
                kind::NAME_CMT => {
                    values.skip(12)?;
                    let lengths = (values.u16()?, values.u16()?);
                    values.text_of(usize::from(lengths.0))?;
                    let comment = values.text_of(usize::from(lengths.1))?;
                    if let Some(name) = globals.names.last_mut() {
                        name.comment = Some(comment);
                    }
                }
                _ => {
                    // Settings that are damaged are those that Excel has anyway.
                    if globals.settings.read(record.kind, values).is_err() {
                        report.leave_out("a setting of the workbook that is damaged");
                    }
                }
            }
        }
        let mut number = 0;
        for sheet in &mut globals.sheets {
            if sheet.kind == ListedKind::Module {
                report.leave_out("modules of Excel 95");
                continue;
            }
            sheet.number = Some(number);
            number += 1;
        }
        if number == 0 {
            return Err(damaged("it has no sheets"));
        }
        globals.shorten_names(report);
        Ok(globals)
    }

    /// Shortens the names of sheets that are longer than Excel lets them be. Other programs write
    /// such names, and formulas do not say them.
    fn shorten_names(&mut self, report: &mut Report) {
        for index in 0..self.sheets.len() {
            let name = &self.sheets[index].name;
            if name.encode_utf16().count() <= MAX_SHEET_NAME {
                continue;
            }
            report.leave_out(format!("the end of the long sheet name {name}"));
            let mut shortened = (1..).map(|number| {
                let end = if number == 1 {
                    String::new()
                } else {
                    format!(" ({number})")
                };
                let mut start = name.clone();
                while start.encode_utf16().count() + end.len() > MAX_SHEET_NAME {
                    start.pop();
                }
                start + &end
            });
            let is_free = |name: &String| {
                let name = name.to_lowercase();
                let mut sheets = self.sheets.iter();
                sheets.all(|sheet| sheet.name.to_lowercase() != name)
            };
            if let Some(name) = shortened.find(is_free) {
                self.sheets[index].name = name;
            }
        }
    }

    pub fn window_count(&self) -> usize {
        self.settings.windows.len()
    }

    /// What formulas need to know.
    pub fn scope(&self) -> Scope {
        Scope {
            own_spans: self.links.own_spans(),
        }
    }

    /// What the text of a formula says about the workbook.
    pub fn references(&self) -> References {
        let (books, spans) = (self.links).references(|first, last| self.new_sheets(first, last));
        let sheets = self.sheets.iter().filter(|sheet| sheet.number.is_some());
        let names = self.names.iter().map(|name| DefinedName {
            text: self.new_name(name).0,
            sheet: name.sheet.and_then(|sheet| self.sheets.get(sheet)?.number),
        });
        References {
            sheets: sheets.map(|sheet| sheet.name.clone()).collect(),
            books,
            spans,
            names: names.collect(),
            ..References::default()
        }
    }

    /// What a name is called now, and whether it only stood for a function that was not known.
    fn new_name(&self, name: &Name) -> (String, bool) {
        let (text, is_function) = match name.text.strip_prefix("_xlfn.") {
            // Excel 2003 did not know these functions, but every later version does.
            Some(function) if has_plain_name(function) => (function, true),
            _ => (name.text.as_str(), name.text.starts_with("_xlfn.")),
        };
        let free = self.name_that_is_no_cell(text);
        (free.unwrap_or_else(|| text.to_string()), is_function)
    }

    /// What a name of the old workbook is called now.
    pub fn renamed(&self, text: &str) -> String {
        let mut names = self.names.iter();
        let name = names.find(|name| name.text.eq_ignore_ascii_case(text));
        name.map_or_else(|| text.to_string(), |name| self.new_name(name).0)
    }

    /// The numbers of the first and the last sheet from one to another that are still there.
    pub fn new_sheets(&self, first: i16, last: i16) -> Option<(i32, i32)> {
        let (first, last) = (usize::try_from(first).ok()?, usize::try_from(last).ok()?);
        let between = self.sheets.get(first.min(last)..=first.max(last))?;
        let mut numbers = between.iter().filter_map(|sheet| sheet.number);
        let start = numbers.next()?;
        let end = numbers.next_back().unwrap_or(start);
        let [start, end] = [start, end].map(|number| i32::try_from(number).ok());
        Some((start?, end?))
    }

    /// The cells of a sheet that a filter hides or shows. Only a hidden name says which they are.
    pub fn filtered_range(&self, sheet: usize) -> Option<Range> {
        let name = self.names.iter().find(|name| {
            name.sheet == Some(sheet)
                && name.flags & IS_BUILT_IN != 0
                && name.text == "_FilterDatabase"
        })?;
        let mut tokens = Pieces::new(&name.tokens);
        let kind = tokens.u8().ok()? & 0x1F;
        // The name belongs to the sheet, so it does not matter which one it names again.
        tokens.skip(2).ok()?;
        let mut row = || tokens.u16().ok().map(u32::from);
        match kind {
            0x1A => {
                let (row, column) = (row()?, row()? & 0x3FFF);
                Range::try_new(row, row, column, column)
            }
            0x1B => {
                let rows = (row()?, row()?);
                let columns = (row()? & 0x3FFF, row()? & 0x3FFF);
                Range::try_new(rows.0, rows.1, columns.0, columns.1)
            }
            _ => None,
        }
    }

    /// The records of the workbook part. `sheets` are the relationships of its sheets, and
    /// `links` and `caches` are what [`Links::write`] and those of pivot tables gave.
    pub fn write(
        &self,
        sheets: &[String],
        links: Records,
        caches: Records,
        calculation: &Calculation,
        report: &mut Report,
    ) -> Records {
        let settings = &self.settings;
        let mut out = Records::default();
        out.mark(new::BEGIN_BOOK);
        if let Some(sharing) = &settings.sharing {
            out.add(new::FILE_SHARING, sharing);
        }
        out.add(new::WB_PROP, &settings.properties());
        let [structure, windows, revisions] = settings.is_protected;
        if structure || windows || revisions {
            let [book, changes] = settings.verifiers;
            let flags = u16::from(structure) | u16::from(windows) << 1 | u16::from(revisions) << 2;
            let data = Bytes::default().u16(book).u16(changes).u16(flags);
            out.add(new::BOOK_PROTECTION, &data);
        }
        if !settings.windows.is_empty() {
            out.mark(new::BEGIN_BOOK_VIEWS);
            for window in &settings.windows {
                out.add(new::BOOK_VIEW, &self.window(window));
            }
            out.mark(new::END_BOOK_VIEWS);
        }
        out.mark(new::BEGIN_BUNDLE_SHS);
        let kept = self.sheets.iter().filter(|sheet| sheet.number.is_some());
        for (sheet, id) in kept.zip(sheets) {
            let number = sheet.number.map_or(0, |number| number + 1);
            let data = Bytes::default().u32(sheet.state).count(number);
            out.add(new::BUNDLE_SH, &data.text(id).text(&sheet.name));
        }
        out.mark(new::END_BUNDLE_SHS).append(links);
        self.write_names(&mut out, report);
        out.add(new::CALC_PROP, &settings.calculation(calculation));
        if let Some(size) = settings.size {
            out.add(new::OLE_SIZE, &Bytes::default().range(size));
        }
        out.append(caches);
        if settings.extended & 1 != 0 {
            out.add(new::FILE_RECOVER, &Bytes::default().u32(1_u32));
        }
        out.mark(new::END_BOOK);
        out
    }

    /// The numbers of sheets in a window are those of the old workbook.
    fn window(&self, window: &Bytes) -> Bytes {
        let mut data = window.0.clone();
        for place in [20, 24] {
            let old = u16::from_le_bytes([data[place], data[place + 1]]);
            let before = self.sheets.iter().take(usize::from(old));
            let before = before.filter(|sheet| sheet.number.is_some()).count();
            let all = self.sheets.iter().filter(|sheet| sheet.number.is_some());
            let number = before.min(all.count() - 1);
            let number = u16::try_from(number).unwrap_or(0);
            data[place..place + 2].copy_from_slice(&number.to_le_bytes());
        }
        Bytes(data)
    }

    /// Another name for one that is a cell of the larger sheets of later versions, such as `TAX2010`.
    /// Excel puts `_` before such a name.
    fn name_that_is_no_cell(&self, name: &str) -> Option<String> {
        if !is_cell_of_a_large_sheet(name) {
            return None;
        }
        let mut free = format!("_{name}");
        while (self.names.iter()).any(|other| other.text.eq_ignore_ascii_case(&free)) {
            free.insert(0, '_');
        }
        Some(free)
    }

    fn write_names(&self, out: &mut Records, report: &mut Report) {
        let scope = self.scope();
        let mut known = BTreeSet::new();
        for name in &self.names {
            let (text, is_function) = self.new_name(name);
            let sheet = name.sheet.map(|sheet| {
                let sheet = self.sheets.get(sheet);
                sheet.and_then(|sheet| sheet.number)
            });
            let mut formula = Ok(Widened::default());
            if !is_function && !name.tokens.is_empty() {
                formula = widen(&name.tokens, &name.extra, Place::Name, &scope);
            }
            if let Err(why) = &formula {
                report.leave_out(format!("the name {}: {}", name.text, why.0));
            }
            let is_second = !is_function
                && !name.tokens.is_empty()
                && !known.insert((sheet, text.to_lowercase()));
            if is_second {
                report.leave_out(format!("a second name {}", name.text));
            }
            if sheet == Some(None) {
                report.leave_out(format!("the name {} of a sheet that is gone", name.text));
            }
            // Formulas count the names, so each keeps its place.
            let is_placeholder =
                is_function || is_second || sheet == Some(None) || formula.is_err();
            let formula = formula.unwrap_or_default();
            let flags = u32::from(name.flags & 0x0FFF)
                | u32::from(name.flags >> 13 & 3) << 15
                | u32::from(is_placeholder) << 17;
            let sheet = sheet
                .flatten()
                .map_or(u32::MAX, |sheet| u32::try_from(sheet).unwrap_or(u32::MAX));
            let data = Bytes::default().u32(flags).u8(name.shortcut).u32(sheet);
            let data = data.text(&text).formula(&formula);
            let mut data = data.optional_text(name.comment.as_deref());
            if name.flags & IS_MACRO != 0 {
                data = data.optional_text(None).optional_text(None);
                data = data.optional_text(None);
            }
            out.add(new::NAME, &data);
        }
    }
}

impl Settings {
    fn read(&mut self, kind: u16, mut values: Pieces<'_>) -> OmResult<()> {
        match kind {
            kind::FILE_SHARING => {
                let is_recommended = values.u16()?;
                let verifier = values.u16()?;
                let user = if verifier == 0 {
                    String::new()
                } else {
                    values.text()?
                };
                if is_recommended != 0 || verifier != 0 {
                    let data = Bytes::default().u16(is_recommended).u16(verifier);
                    self.sharing = Some(data.text(&user));
                }
            }
            kind::DATE1904 => self.is_1904 = values.u16()? != 0,
            kind::BOOK_BOOL => self.book = values.u16()?,
            kind::BACKUP => self.book |= (values.u16()? & 1) << 15,
            kind::BOOK_EXT => {
                values.skip(16)?;
                self.extended = values.u32()?;
                for flags in &mut self.more {
                    *flags = values.u8().unwrap_or(*flags);
                }
            }
            kind::COMPAT12 => {
                values.skip(12)?;
                self.checks_compatibility = values.u32()? == 0;
            }
            kind::REFRESH_ALL => self.refreshes = values.u16()? != 0,
            kind::HIDE_OBJ => self.objects = values.u16()?,
            kind::CODE_NAME => self.code_name = values.text()?,
            kind::PROTECT => self.is_protected[0] = values.u16()? != 0,
            kind::WIN_PROTECT => self.is_protected[1] = values.u16()? != 0,
            kind::PROT4_REV => self.is_protected[2] = values.u16()? != 0,
            kind::PASSWORD => self.verifiers[0] = values.u16()?,
            kind::PROT4_REV_PASS => self.verifiers[1] = values.u16()?,
            kind::WINDOW1 => {
                let mut data = Bytes::default();
                for _ in 0..4 {
                    let value = values.u16()?.to_le_bytes();
                    data = data.i32(i32::from(i16::from_le_bytes(value)));
                }
                let flags = values.u16()?;
                let (active, first) = (values.u16()?, values.u16()?);
                values.skip(2)?;
                let ratio = values.u16()?;
                let flags = flags & 1
                    | (flags >> 2 & 1) << 1
                    | (flags >> 1 & 1) << 2
                    | flags & 0x38
                    | (!flags >> 6 & 1) << 6;
                let data = data.u32(ratio).u32(first).u32(active);
                self.windows.push(data.u8(flags.to_le_bytes()[0]));
            }
            kind::RECALC_ID => {
                values.skip(4)?;
                self.engine = values.u32()?;
            }
            kind::CALC_PRECISION => self.is_precise = values.u16()? != 0,
            kind::FORCE_FULL_CALCULATION => {
                values.skip(12)?;
                self.is_forced = values.u32()? != 0;
            }
            kind::MTR_SETTINGS => {
                values.skip(12)?;
                self.threads = [values.u32()?, values.u32()?, values.u32()?];
            }
            kind::OLE_OBJECT_SIZE => {
                values.skip(2)?;
                let rows = (values.u16()?.into(), values.u16()?.into());
                let columns = (values.u8()?.into(), values.u8()?.into());
                self.size = Range::try_new(rows.0, rows.1, columns.0, columns.1);
            }
            _ => {}
        }
        Ok(())
    }

    fn properties(&self) -> Bytes {
        let has = |flags: u32, bit: u32| flags >> bit & 1;
        let (book, extended) = (u32::from(self.book), self.extended);
        let [ink, published] = self.more.map(u32::from);
        // Ink is shown unless the workbook is of a version that can say otherwise.
        let ink = if extended == 0 && self.more == [0; 2] {
            1
        } else {
            has(ink, 1)
        };
        let flags = u32::from(self.is_1904)
            | has(book, 8) << 2
            | has(extended, 2) << 3
            | ink << 5
            | has(book, 15) << 6
            | has(book, 0) << 7
            | (book >> 5 & 3) << 8
            | has(extended, 1) << 10
            | has(published, 1) << 11
            | u32::from(self.checks_compatibility) << 12
            | u32::from(self.objects & 3) << 13
            | has(published, 2) << 15
            | 1 << 16
            | u32::from(self.refreshes) << 18;
        let data = Bytes::default().u32(flags).u32(0_u32);
        data.text(&self.code_name)
    }

    fn calculation(&self, calculation: &Calculation) -> Bytes {
        let mode = match calculation.mode {
            0 => 0_u32,
            1 => 1,
            _ => 2,
        };
        let [has_threads, is_count_set, count] = self.threads;
        let flags = u16::from(calculation.has_letters) << 1
            | u16::from(calculation.iterates) << 2
            | u16::from(self.is_precise) << 3
            | u16::from(calculation.is_uncalculated) << 4
            | u16::from(calculation.saves_calculated) << 5
            | u16::from(has_threads != 0 || self.threads == [0; 3]) << 6
            | u16::from(is_count_set != 0) << 7
            | u16::from(self.is_forced) << 8;
        let data = Bytes::default().u32(self.engine).u32(mode);
        let data = data.u32(calculation.iterations).f64(calculation.change);
        data.u32(count).u16(flags)
    }
}

fn is_cell_of_a_large_sheet(name: &str) -> bool {
    let letters = name.bytes().take_while(u8::is_ascii_alphabetic).count();
    let (column, row) = name.split_at(letters);
    if !(1..=3).contains(&letters) || !row.bytes().all(|digit| digit.is_ascii_digit()) {
        return false;
    }
    let column = column.bytes().fold(0, |number, letter| {
        number * 26 + u32::from(letter.to_ascii_uppercase() - b'A') + 1
    });
    column <= 16_384
        && row
            .parse()
            .is_ok_and(|row: u32| (1..=1_048_576).contains(&row))
}
