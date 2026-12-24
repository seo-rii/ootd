//! Other workbooks that formulas read, programs that send data, and functions of add-ins.

use super::build::{Bytes, Package, Records};
use super::stream::{Biff, Pieces};
use super::{Report, kind};
use crate::formula::{Book, DefinedName, SheetSpan};
use crate::records::damaged;
use crate::xlsb::kind as new;
use office_common::OmResult;

const CONTENT_TYPE: &str = "application/vnd.ms-excel.externalLink";
/// Paths that depend on where Excel is.
const EXCEL_PATHS: &str =
    "http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath";

/// A value that a link remembers, or one of an array ([MS-XLS] 2.5.198.103).
#[derive(Debug, Clone, PartialEq)]
enum Remembered {
    Nothing,
    Number(f64),
    Text(String),
    Truth(u8),
    Error(u8),
}

impl Remembered {
    fn read(values: &mut Pieces<'_>) -> OmResult<Self> {
        let kind = values.u8()?;
        if kind == 2 {
            return Ok(Self::Text(values.text()?));
        }
        let mut value = Pieces::new(values.take(8)?);
        Ok(match kind {
            0 => Self::Nothing,
            1 => Self::Number(value.f64()?),
            4 => Self::Truth(value.u8()?),
            0x10 => Self::Error(value.u8()?),
            _ => return Err(damaged("a link remembers an unknown value")),
        })
    }

    /// Adds the value after what stands before it, as one of five kinds of records.
    fn write(&self, out: &mut Records, before: Bytes, kinds: [u16; 5]) {
        let [nothing, number, text, truth, error] = kinds;
        match self {
            Self::Nothing => out.add(nothing, &before),
            Self::Number(value) => out.add(number, &before.f64(*value)),
            Self::Text(value) => out.add(text, &before.text(value)),
            Self::Truth(value) => out.add(truth, &before.u8(*value)),
            Self::Error(value) => out.add(error, &before.u8(*value)),
        };
    }
}

/// Where a link leads.
#[derive(Debug, Clone, PartialEq, Eq)]
enum Source {
    Itself,
    AddIns,
    /// To the sheet of the formula, or to nothing any more.
    Nowhere,
    Workbook {
        path: String,
        sheets: Vec<String>,
    },
    Program {
        program: String,
        topic: String,
    },
}

struct Item {
    flags: u16,
    name: String,
    /// The sheet that a name of another workbook belongs to, counted from one.
    sheet: u32,
    formula: Vec<u8>,
    /// The number of columns, and the values row by row.
    sent: Option<(u32, Vec<Remembered>)>,
}

/// The cells of a sheet that a link remembers.
struct Cells {
    sheet: u16,
    has_failed: bool,
    rows: Vec<(u16, u8, Vec<Remembered>)>,
}

struct Link {
    source: Source,
    items: Vec<Item>,
    cells: Vec<Cells>,
}

/// Which sheets of which link a reference names.
#[derive(Debug, Clone, Copy)]
struct Span {
    link: usize,
    first: i16,
    last: i16,
}

#[derive(Default)]
pub(super) struct Links {
    links: Vec<Link>,
    spans: Vec<Span>,
}

impl Source {
    fn read(mut values: Pieces<'_>) -> OmResult<Self> {
        let (sheets, length) = (values.u16()?, values.u16()?);
        match length {
            0x0401 => return Ok(Self::Itself),
            0x3A01 => return Ok(Self::AddIns),
            _ => {}
        }
        let path = values.text_of(usize::from(length))?;
        if matches!(path.as_str(), "" | "\0" | " ") {
            return Ok(Self::Nowhere);
        }
        // A character that cannot be in a path stands between a program and its topic.
        if !path.starts_with('\u{1}')
            && sheets <= 1
            && let Some((program, topic)) = path.split_once('\u{3}')
        {
            return Ok(Self::Program {
                program: program.to_string(),
                topic: topic.to_string(),
            });
        }
        let sheets = (0..sheets)
            .map(|_| values.text())
            .collect::<OmResult<_>>()?;
        Ok(Self::Workbook { path, sheets })
    }
}

impl Item {
    fn read(mut values: Pieces<'_>, source: &Source) -> OmResult<Self> {
        let mut item = Self {
            flags: values.u16()?,
            name: String::new(),
            sheet: 0,
            formula: Vec::new(),
            sent: None,
        };
        match source {
            Source::Program { .. } => {
                values.skip(4)?;
                item.name = values.short_text()?;
                if !values.is_empty() {
                    let columns = u32::from(values.u8()?) + 1;
                    let rows = u32::from(values.u16()?) + 1;
                    let mut sent = Vec::new();
                    for _ in 0..columns * rows {
                        sent.push(Remembered::read(&mut values)?);
                    }
                    item.sent = Some((columns, sent));
                }
            }
            Source::Workbook { .. } => {
                item.sheet = u32::from(values.u16()?);
                values.skip(2)?;
                item.name = values.short_text()?;
                let size = usize::from(values.u16()?);
                item.formula = values.take(size)?.to_vec();
            }
            _ => {
                values.skip(4)?;
                item.name = values.short_text()?;
            }
        }
        Ok(item)
    }

    fn has(&self, bit: u16) -> bool {
        self.flags >> bit & 1 != 0
    }

    fn write(&self, out: &mut Records) {
        out.add(new::SUP_NAME_START, &Bytes::default().text(&self.name));
        if !self.formula.is_empty() {
            let formula = Bytes::default().count(self.formula.len());
            out.add(new::SUP_NAME_FMLA, &formula.bytes(&self.formula));
        }
        if let Some((columns, sent)) = &self.sent {
            let rows = u32::try_from(sent.len()).unwrap_or(u32::MAX) / columns;
            let size = Bytes::default().u32(rows).u32(*columns);
            out.add(new::SUP_NAME_VALUE_START, &size);
            for value in sent {
                let kinds = [
                    new::SUP_NAME_NIL,
                    new::SUP_NAME_NUM,
                    new::SUP_NAME_ST,
                    new::SUP_NAME_BOOL,
                    new::SUP_NAME_ERR,
                ];
                value.write(out, Bytes::default(), kinds);
            }
            out.mark(new::SUP_NAME_VALUE_END);
        }
        let flags = self.flags & 0x0F | u16::from(self.has(15)) << 5;
        let bits = Bytes::default().u16(flags).u32(self.sheet);
        out.add(new::SUP_NAME_BITS, &bits).mark(new::SUP_NAME_END);
    }
}

impl Link {
    /// The part that describes where the link leads, unless it leads nowhere.
    fn part(&self, id: &str) -> Vec<u8> {
        let mut out = Records::default();
        let begin = match &self.source {
            Source::Program { program, topic } if self.is_object() => {
                let _ = topic;
                Bytes::default().u16(2).text(id).text(program)
            }
            Source::Program { program, topic } => Bytes::default().u16(1).text(program).text(topic),
            _ => Bytes::default().u16(0).text(id).text(""),
        };
        out.add(new::BEGIN_SUP_BOOK, &begin);
        if let Source::Workbook { sheets, .. } = &self.source {
            let names = Bytes::default().count(sheets.len());
            let names = sheets.iter().fold(names, |names, name| names.text(name));
            out.add(new::SUP_TABS, &names);
        }
        for item in &self.items {
            item.write(&mut out);
        }
        for cells in &self.cells {
            let start = Bytes::default().u32(cells.sheet);
            let start = start.u8(u8::from(cells.has_failed));
            out.add(new::EXTERN_TABLE_START, &start);
            for (row, first, values) in &cells.rows {
                out.add(new::EXTERN_ROW_HDR, &Bytes::default().u32(*row));
                for (column, value) in (u32::from(*first)..).zip(values) {
                    let kinds = [
                        new::EXTERN_CELL_BLANK,
                        new::EXTERN_CELL_REAL,
                        new::EXTERN_CELL_STRING,
                        new::EXTERN_CELL_BOOL,
                        new::EXTERN_CELL_ERROR,
                    ];
                    value.write(&mut out, Bytes::default().u32(column), kinds);
                }
            }
            out.mark(new::EXTERN_TABLE_END);
        }
        out.mark(new::END_SUP_BOOK);
        out.into_bytes()
    }

    /// Whether a program shows an object here and does not only send values.
    fn is_object(&self) -> bool {
        self.items.iter().any(|item| item.has(4))
    }
}

/// The kind of relationship that a path needs, and the path as an address.
pub(super) fn address_of(path: &str) -> (String, String) {
    let usual = "externalLinkPath".to_string();
    let Some(encoded) = path.strip_prefix('\u{1}') else {
        return (usual, escaped(&plain(path, '/')));
    };
    let mut rest = encoded.chars();
    match rest.next() {
        Some('\u{1}') => {
            let path = match rest.next() {
                Some('@') => format!(r"\\{}", plain(rest.as_str(), '\\')),
                Some(volume) => format!(r"{volume}:\{}", plain(rest.as_str(), '\\')),
                None => String::new(),
            };
            (usual, format!("file:///{}", escaped(&path)))
        }
        Some('\u{2}') => {
            let path = plain(rest.as_str(), '/');
            (usual, format!("/{}", escaped(&path)))
        }
        Some('\u{5}') => {
            // The length of what follows.
            rest.next();
            let path = plain(rest.as_str(), '/').replace('\\', "/");
            // Such addresses can be escaped already.
            (usual, escaped(&path).replace("%25", "%"))
        }
        Some(place @ ('\u{6}' | '\u{7}' | '\u{8}')) => {
            let place = match place {
                '\u{6}' => "xlStartup",
                '\u{7}' => "xlAlternateStartup",
                _ => "xlLibrary",
            };
            let path = plain(rest.as_str(), '/');
            (format!("{EXCEL_PATHS}/{place}"), escaped(&path))
        }
        _ => (usual, escaped(&plain(encoded, '/'))),
    }
}

/// The folders and the file, without the brackets around it and a sheet after them.
fn plain(path: &str, separator: char) -> String {
    let mut plain = String::new();
    for character in path.chars() {
        match character {
            '\u{3}' => plain.push(separator),
            '\u{4}' => {
                plain.push_str("..");
                plain.push(separator);
            }
            '[' => {}
            ']' => break,
            other => plain.push(other),
        }
    }
    plain
}

/// The text without what cannot stand in an address.
pub(super) fn escaped(text: &str) -> String {
    let mut escaped = String::new();
    for character in text.chars() {
        match character {
            ' ' | '#' | '%' | '"' | '<' | '>' | '^' | '`' | '{' | '|' | '}' | '\0'..='\u{1F}' => {
                escaped += &format!("%{:02X}", u32::from(character));
            }
            other => escaped.push(other),
        }
    }
    escaped
}

/// Reads records in order, for each belongs to the link before it.
impl Links {
    pub fn read(records: &[Biff<'_>], report: &mut Report) -> OmResult<Self> {
        let mut links = Self::default();
        for record in records {
            let mut values = record.pieces();
            match record.kind {
                kind::SUP_BOOK => links.links.push(Link {
                    source: Source::read(values).unwrap_or_else(|_| {
                        report.leave_out("a link that is damaged");
                        Source::Nowhere
                    }),
                    items: Vec::new(),
                    cells: Vec::new(),
                }),
                kind::EXTERN_NAME => {
                    if let Some(link) = links.links.last_mut() {
                        let item = Item::read(values, &link.source);
                        // Formulas count them, so each keeps its place.
                        link.items.push(item.unwrap_or_else(|_| Item {
                            flags: 0,
                            name: "#NAME?".to_string(),
                            sheet: 0,
                            formula: Vec::new(),
                            sent: None,
                        }));
                    }
                }
                kind::XCT => {
                    let count = values.u16()?;
                    // Files of Excel 97 can leave out which sheet it is.
                    let sheet = values.u16().unwrap_or(0);
                    if let Some(link) = links.links.last_mut() {
                        link.cells.push(Cells {
                            sheet,
                            has_failed: count >> 15 != 0,
                            rows: Vec::new(),
                        });
                    }
                }
                kind::CRN => {
                    let cells = links.links.last_mut();
                    let Some(cells) = cells.and_then(|link| link.cells.last_mut()) else {
                        continue;
                    };
                    let (last, first) = (values.u8()?, values.u8()?);
                    let row = values.u16()?;
                    let mut remembered = Vec::new();
                    for _ in first..=last {
                        // What is cut off is not remembered.
                        let Ok(value) = Remembered::read(&mut values) else {
                            break;
                        };
                        remembered.push(value);
                    }
                    cells.rows.push((row, first, remembered));
                }
                kind::EXTERN_SHEET => {
                    let count = values.u16()?;
                    for _ in 0..count {
                        let link = usize::from(values.u16()?);
                        let sheets = [values.u16()?, values.u16()?];
                        let [first, last] =
                            sheets.map(|sheet| i16::from_le_bytes(sheet.to_le_bytes()));
                        links.spans.push(Span { link, first, last });
                    }
                }
                _ => {}
            }
        }
        for link in &mut links.links {
            // The rows of a sheet must be in order.
            for cells in &mut link.cells {
                cells.rows.sort_by_key(|(row, first, _)| (*row, *first));
            }
        }
        Ok(links)
    }

    /// For each reference to other sheets, whether they are of this workbook.
    pub fn own_spans(&self) -> Vec<bool> {
        let is_own = |span: &Span| {
            let link = self.links.get(span.link);
            link.is_some_and(|link| link.source == Source::Itself)
        };
        self.spans.iter().map(is_own).collect()
    }

    /// What the text of a formula says about them.
    pub fn references(
        &self,
        sheet: impl Fn(i16, i16) -> Option<(i32, i32)>,
    ) -> (Vec<Book>, Vec<SheetSpan>) {
        let mut number = 0;
        let mut books = Vec::new();
        for link in &self.links {
            let names = link.items.iter().map(|item| item.name.clone());
            books.push(match &link.source {
                Source::Itself => Book::Itself,
                Source::AddIns | Source::Nowhere => Book::Placeholders(names.collect()),
                source => {
                    number += 1;
                    let sheets = match source {
                        Source::Workbook { sheets, .. } => sheets.clone(),
                        _ => Vec::new(),
                    };
                    let names = link.items.iter().map(|item| DefinedName {
                        text: item.name.clone(),
                        sheet: (item.sheet as usize).checked_sub(1),
                    });
                    Book::Other {
                        number,
                        sheets,
                        names: names.collect(),
                    }
                }
            });
        }
        let spans = self.spans.iter().map(|span| {
            let (first, last) = self.new_span(span, &sheet);
            SheetSpan {
                book: span.link,
                first,
                last,
            }
        });
        (books, spans.collect())
    }

    /// What a formula with only one name of a program links to: the kind of the object, and
    /// whether it is always up to date.
    pub fn linked_object(&self, tokens: &[u8]) -> Option<(&str, bool)> {
        let mut values = Pieces::new(tokens);
        let kind = values.u8().ok()?;
        if kind & 0x1F != 0x19 || kind < 0x20 {
            return None;
        }
        let span = self.spans.get(usize::from(values.u16().ok()?))?;
        let item = usize::from(values.u16().ok()?).checked_sub(1)?;
        let link = self.links.get(span.link)?;
        let Source::Program { program, .. } = &link.source else {
            return None;
        };
        Some((program, link.items.get(item)?.has(1)))
    }

    /// The new numbers of the sheets that a reference names.
    fn new_span(&self, span: &Span, sheet: impl Fn(i16, i16) -> Option<(i32, i32)>) -> (i32, i32) {
        let link = self.links.get(span.link);
        let is_own = link.is_some_and(|link| link.source == Source::Itself);
        if is_own && span.first >= 0 {
            sheet(span.first, span.last).unwrap_or((-1, -1))
        } else {
            (span.first.into(), span.last.into())
        }
    }

    /// Adds the parts of the links and gives what the workbook says about them. `sheet` gives
    /// the new number of a sheet, or the one of the next sheet in a direction that is still there.
    pub fn write(
        &self,
        package: &mut Package,
        workbook: usize,
        sheet: impl Fn(i16, i16) -> Option<(i32, i32)>,
    ) -> Records {
        let mut out = Records::default();
        if self.links.is_empty() {
            return out;
        }
        out.mark(new::BEGIN_EXTERNALS);
        let mut number = 0;
        for link in &self.links {
            let (relationship, address) = match &link.source {
                Source::Itself => {
                    out.mark(new::SUP_SELF);
                    continue;
                }
                Source::AddIns | Source::Nowhere => {
                    out.mark(new::SUP_ADDIN);
                    for item in &link.items {
                        let name = Bytes::default().text(&item.name);
                        out.add(new::PLACEHOLDER_NAME, &name);
                    }
                    continue;
                }
                Source::Workbook { path, .. } => address_of(path),
                Source::Program { topic, .. } => {
                    let (_, address) = address_of(topic);
                    ("oleObject".to_string(), address)
                }
            };
            number += 1;
            let name = format!("xl/externalLinks/externalLink{number}.bin");
            let part = package.add(name, CONTENT_TYPE, Vec::new());
            let is_file = matches!(link.source, Source::Workbook { .. }) || link.is_object();
            let id = if is_file {
                package.relate_out(part, &relationship, &address)
            } else {
                String::new()
            };
            package.set_bytes(part, link.part(&id));
            let id = package.relate(workbook, "externalLink", part);
            out.add(new::SUP_BOOK_SRC, &Bytes::default().text(&id));
        }
        let spans = Bytes::default().count(self.spans.len());
        let spans = self.spans.iter().fold(spans, |spans, span| {
            let (first, last) = self.new_span(span, &sheet);
            spans.count(span.link).i32(first).i32(last)
        });
        out.add(new::EXTERN_SHEET, &spans).mark(new::END_EXTERNALS);
        out
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn paths_become_addresses() {
        for (path, address) in [
            ("Book 1.xls", "Book%201.xls"),
            ("\u{1}[Book.xls]Sheet1", "Book.xls"),
            ("\u{1}\u{4}a\u{3}Book.xls", "../a/Book.xls"),
            ("\u{1}\u{1}Ca\u{3}[Book.xls]S", r"file:///C:\a\Book.xls"),
            (
                "\u{1}\u{1}@server\u{3}share\u{3}b.xls",
                r"file:///\\server\share\b.xls",
            ),
            ("\u{1}\u{2}a\u{3}b.xls", "/a/b.xls"),
            (
                "\u{1}\u{5}\u{18}http://a.example/b%20c\\d e",
                "http://a.example/b%20c/d%20e",
            ),
        ] {
            let (kind, text) = address_of(path);
            assert_eq!(
                (kind.as_str(), text.as_str()),
                ("externalLinkPath", address)
            );
        }
        let (kind, text) = address_of("\u{1}\u{8}SOLVER\u{3}SOLVER.XLA");
        assert!(kind.ends_with("/xlExternalLinkPath/xlLibrary"));
        assert_eq!(text, "SOLVER/SOLVER.XLA");
    }
}
