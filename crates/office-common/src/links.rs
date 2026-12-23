//! Rewriting formulas when what they refer to is in another workbook afterwards.
//!
//! Files give every other workbook that they refer to a number: `[1]Data!A1` is a cell of the
//! first one, and `[1]!Total` a name. `[0]` is the workbook itself.

use crate::moves::{
    is_same_sheet, sheet_name_needs_quotes, sheet_qualifier_text, span_qualifier_text,
};
use crate::retarget::{Endpoint, Item, Qualifier, Reference, rewrite_references};
use crate::{ExcelLimits, FormulaReader, Rect, is_formula_name_char, is_formula_name_start};
use std::borrow::Cow;
use std::convert::Infallible;

/// Where a worksheet of a workbook is after some of them went into another one.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SheetPlace {
    pub name: String,
    /// The name that it has where it is now.
    pub new_name: String,
    /// Whether the formulas that are rewritten find it in the other workbook.
    pub is_elsewhere: bool,
}

/// What parts formulas from worksheets that they refer to.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Departure {
    /// The worksheets in their order before.
    pub sheets: Vec<SheetPlace>,
    /// The number that the other workbook has for the formulas.
    pub book: u32,
    /// Whether the other workbook has all worksheets, under the old names, and not only those
    /// that are elsewhere.
    pub other_has_all: bool,
}

/// What a formula reads in the other workbook.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ReadElsewhere {
    Cells(Rect),
    Name(String),
    /// A place that is no more, as `Data!#REF!` says.
    LostPlace,
}

/// The workbook that a number in a formula stands for.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum LinkedBook {
    Number(u32),
    /// The one that the formula is in.
    Itself,
}

/// What a 3D reference becomes.
enum Span {
    Stays,
    Here(String, String),
    Elsewhere(String, String),
}

/// The sheet of another workbook as it stands before a reference: `[1]Data!` or `'[1]My Data'!`.
fn external_qualifier_text(book: u32, first: &str, last: &str) -> String {
    let plain = if is_same_sheet(first, last) {
        sheet_qualifier_text(first)
    } else {
        span_qualifier_text(first, last)
    };
    match plain.strip_prefix('\'') {
        Some(rest) => format!("'[{book}]{rest}"),
        None => format!("[{book}]{plain}"),
    }
}

impl Departure {
    fn place(&self, name: &str) -> Option<usize> {
        let mut sheets = self.sheets.iter();
        sheets.position(|sheet| is_same_sheet(&sheet.name, name))
    }

    fn span(&self, first: &str, last: &str) -> Span {
        let (Some(from), Some(to)) = (self.place(first), self.place(last)) else {
            return Span::Stays;
        };
        let inside = &self.sheets[from.min(to)..=from.max(to)];
        let ends = |name: fn(&SheetPlace) -> &String| {
            (
                name(&self.sheets[from]).clone(),
                name(&self.sheets[to]).clone(),
            )
        };
        if inside.iter().all(|sheet| !sheet.is_elsewhere) {
            let (first, last) = ends(|sheet| &sheet.new_name);
            Span::Here(first, last)
        } else if self.other_has_all {
            let (first, last) = ends(|sheet| &sheet.name);
            Span::Elsewhere(first, last)
        } else if inside.iter().all(|sheet| sheet.is_elsewhere) {
            let (first, last) = ends(|sheet| &sheet.new_name);
            Span::Elsewhere(first, last)
        } else {
            Span::Stays
        }
    }

    /// Rewrites a formula. What it says about worksheets that are elsewhere gets the number of
    /// the other workbook, and the other worksheets have their new names.
    pub fn rewrite<'f>(&self, formula: &'f str) -> Cow<'f, str> {
        if !formula.contains('!') {
            return Cow::Borrowed(formula);
        }
        let result = rewrite_references::<Infallible>(formula, |found| {
            if found.is_external {
                return Ok(None);
            }
            let qualifier = match &found.qualifier {
                Some(Qualifier::Sheet(name)) => {
                    let Some(place) = self.place(name).map(|place| &self.sheets[place]) else {
                        return Ok(None);
                    };
                    let new_name = &place.new_name;
                    if place.is_elsewhere {
                        external_qualifier_text(self.book, new_name, new_name)
                    } else {
                        sheet_qualifier_text(new_name)
                    }
                }
                Some(Qualifier::Span(first, last)) => match self.span(first, last) {
                    Span::Stays => return Ok(None),
                    Span::Here(first, last) => span_qualifier_text(&first, &last),
                    Span::Elsewhere(first, last) => {
                        external_qualifier_text(self.book, &first, &last)
                    }
                },
                None => return Ok(None),
            };
            Ok(Some(format!("{qualifier}{}", found.item_text)))
        });
        match result {
            Ok(text) if text != formula => Cow::Owned(text),
            _ => Cow::Borrowed(formula),
        }
    }

    /// What a formula reads that is elsewhere, as the number of a worksheet in `sheets` and what
    /// is read there.
    pub fn read_elsewhere(
        &self,
        formula: &str,
        reader: FormulaReader,
    ) -> Vec<(usize, ReadElsewhere)> {
        let mut read = Vec::new();
        if !formula.contains('!') {
            return read;
        }
        // The last cell of a range can name its sheet again: `Data!B9:Data!M9`. This is the
        // first one with the place where it ends.
        let mut start = None::<(usize, Rect)>;
        let place_of = |part: &str| part.as_ptr() as usize - formula.as_ptr() as usize;
        let Ok(_) = rewrite_references::<Infallible>(formula, |found| {
            let sheets = match &found.qualifier {
                _ if found.is_external => return Ok(None),
                Some(Qualifier::Sheet(name)) => {
                    let place = self.place(name);
                    let place = place.filter(|place| self.sheets[*place].is_elsewhere);
                    place.map_or(0..0, |place| place..place + 1)
                }
                Some(Qualifier::Span(first, last)) => {
                    match (self.span(first, last), self.place(first), self.place(last)) {
                        (Span::Elsewhere(..), Some(from), Some(to)) => {
                            from.min(to)..from.max(to) + 1
                        }
                        _ => 0..0,
                    }
                }
                None => 0..0,
            };
            let item = match found.item {
                Item::Reference(reference) => {
                    let mut cells = reference.cells_for(reader);
                    let from = place_of(found.qualifier_text);
                    if let Some((end, first)) = start
                        && formula[end..].starts_with(':')
                        && end + 1 == from
                    {
                        cells = first.bounding(&cells);
                    }
                    start = Some((place_of(found.item_text) + found.item_text.len(), cells));
                    ReadElsewhere::Cells(cells)
                }
                Item::Name("") => ReadElsewhere::LostPlace,
                Item::Name(name) => ReadElsewhere::Name(name.to_string()),
            };
            read.extend(sheets.map(|sheet| (sheet, item.clone())));
            Ok(None)
        });
        read
    }
}

impl Reference {
    /// All cells that the reference means to somebody.
    pub(crate) fn cells_for(&self, reader: FormulaReader) -> Rect {
        let span = |first: Endpoint, last: Endpoint, max: u32, more: u32| {
            let (low, high) = (first.value.min(last.value), first.value.max(last.value));
            let is_relative = !(first.absolute && last.absolute);
            match reader {
                FormulaReader::Anyone if is_relative => (1, max),
                FormulaReader::Cells { .. } if is_relative => {
                    (low, high.saturating_add(more).min(max))
                }
                _ => (low, high),
            }
        };
        let (more_rows, more_columns) = match reader {
            FormulaReader::Cells { rows, columns } => (rows, columns),
            FormulaReader::Cell | FormulaReader::Anyone => (0, 0),
        };
        let rows = |first, last| span(first, last, ExcelLimits::MAX_ROW_INDEX, more_rows);
        let columns = |first, last| span(first, last, ExcelLimits::MAX_COLUMN_INDEX, more_columns);
        let ((row_first, row_last), (col_first, col_last)) = match *self {
            Self::Cells { first, last } => {
                let last = last.unwrap_or(first);
                (rows(first.1, last.1), columns(first.0, last.0))
            }
            Self::Rows(first, last) => (rows(first, last), (1, ExcelLimits::MAX_COLUMN_INDEX)),
            Self::Columns(first, last) => ((1, ExcelLimits::MAX_ROW_INDEX), columns(first, last)),
        };
        Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        }
    }
}

/// The number at the start of a text like `[12]Data`, and what comes after it.
fn book_number(text: &str) -> Option<(u32, &str)> {
    let (number, rest) = text.strip_prefix('[')?.split_once(']')?;
    let is_number = number.bytes().all(|byte| byte.is_ascii_digit());
    Some((number.parse().ok().filter(|_| is_number)?, rest))
}

/// The parts of a formula that no reference is in: the end of a text in quotes at `start`, where
/// two of them are one that belongs to it.
fn quoted_end(formula: &str, start: usize, quote: char) -> usize {
    let mut rest = formula[start + 1..].char_indices().peekable();
    while let Some((offset, ch)) = rest.next() {
        if ch == quote && rest.next_if(|(_, next)| *next == quote).is_none() {
            return start + 1 + offset + ch.len_utf8();
        }
    }
    formula.len()
}

/// The end of a structured reference at `start`, in which `'` stands before a bracket that is
/// part of a name.
fn bracket_end(formula: &str, start: usize) -> usize {
    let mut depth = 0_usize;
    let mut is_escaped = false;
    for (offset, ch) in formula[start..].char_indices() {
        match ch {
            _ if is_escaped => is_escaped = false,
            '\'' => is_escaped = true,
            '[' => depth += 1,
            ']' if depth <= 1 => return start + offset + 1,
            ']' => depth -= 1,
            _ => {}
        }
    }
    formula.len()
}

/// Gives the workbooks that a formula refers to other numbers. `book` returns the new one, or
/// none where the old one stays. The number of the workbook itself stays.
pub fn renumber_books<'f>(
    formula: &'f str,
    mut book: impl FnMut(u32) -> Option<LinkedBook>,
) -> Cow<'f, str> {
    let mut output = String::new();
    let mut copied = 0;
    let mut index = 0;
    let mut previous = None::<char>;
    let mut new_book = |number: u32| (number != 0).then(|| book(number)).flatten();
    while let Some(ch) = formula[index..].chars().next() {
        let mut edit = None;
        let end = match ch {
            '"' => quoted_end(formula, index, '"'),
            '\'' => {
                let end = quoted_end(formula, index, '\'');
                let inner = &formula[index + 1..end.max(index + 2) - 1];
                if let Some((number, sheet)) = book_number(inner)
                    && let Some(new) = new_book(number)
                {
                    edit = Some(match new {
                        LinkedBook::Number(number) => format!("'[{number}]{sheet}'"),
                        LinkedBook::Itself => {
                            let name = sheet.replace("''", "'");
                            let needs_quotes = name.contains(':') || sheet_name_needs_quotes(&name);
                            let quote = if needs_quotes { "'" } else { "" };
                            format!("{quote}{sheet}{quote}")
                        }
                    });
                }
                end
            }
            '[' => {
                let is_first = previous.is_none_or(|ch| !(is_formula_name_char(ch) || ch == '$'));
                let found = book_number(&formula[index..]).filter(|(_, rest)| {
                    is_first && rest.starts_with(|ch| ch == '!' || is_formula_name_char(ch))
                });
                match found {
                    Some((number, rest)) => {
                        let mut end = formula.len() - rest.len();
                        if let Some(new) = new_book(number) {
                            edit = Some(match new {
                                LinkedBook::Number(number) => format!("[{number}]"),
                                LinkedBook::Itself => {
                                    // A name of the workbook has nothing before it at home.
                                    end += usize::from(rest.starts_with('!'));
                                    String::new()
                                }
                            });
                        }
                        end
                    }
                    None => bracket_end(formula, index),
                }
            }
            _ => index + ch.len_utf8(),
        };
        if let Some(edit) = edit {
            output.push_str(&formula[copied..index]);
            output.push_str(&edit);
            copied = end;
        }
        previous = formula[..end].chars().next_back();
        index = end;
    }
    if copied == 0 {
        return Cow::Borrowed(formula);
    }
    output.push_str(&formula[copied..]);
    Cow::Owned(output)
}

/// The target of a relationship without its codes for characters, such as `%20` for a space.
pub fn decoded_link_target(target: &str) -> String {
    let bytes = target.as_bytes();
    let mut output = Vec::with_capacity(bytes.len());
    let mut index = 0;
    while let Some(&byte) = bytes.get(index) {
        let digits = (byte == b'%')
            .then(|| bytes.get(index + 1..index + 3))
            .flatten();
        let code = digits
            .and_then(|digits| std::str::from_utf8(digits).ok())
            .and_then(|digits| u8::from_str_radix(digits, 16).ok());
        output.push(code.unwrap_or(byte));
        index += if code.is_some() { 3 } else { 1 };
    }
    String::from_utf8_lossy(&output).into_owned()
}

/// The words of a formula that can be names: those of cells, tables, and functions, but no text
/// and no sheets.
pub fn words_of_formula(formula: &str) -> Vec<&str> {
    let mut words = Vec::new();
    let mut index = 0;
    while let Some(ch) = formula[index..].chars().next() {
        index = match ch {
            '"' | '\'' => quoted_end(formula, index, ch),
            '[' => bracket_end(formula, index),
            _ if is_formula_name_start(ch) || ch == '$' || ch.is_ascii_digit() => {
                let rest = &formula[index..];
                let length = rest[ch.len_utf8()..]
                    .find(|ch| !is_formula_name_char(ch))
                    .map_or(rest.len(), |length| length + ch.len_utf8());
                if is_formula_name_start(ch) && !rest[length..].starts_with('!') {
                    words.push(&rest[..length]);
                }
                index + length
            }
            _ => index + ch.len_utf8(),
        };
    }
    words
}

#[cfg(test)]
mod tests {
    use super::*;

    fn departure(other_has_all: bool) -> Departure {
        let sheets = [
            ("Plan", "Plan (2)", false),
            ("Data", "Data", false),
            ("My Lists", "My Lists", true),
            ("Rates", "Rates", true),
        ];
        Departure {
            sheets: sheets
                .into_iter()
                .map(|(name, new_name, is_elsewhere)| SheetPlace {
                    name: name.to_string(),
                    new_name: new_name.to_string(),
                    is_elsewhere,
                })
                .collect(),
            book: 3,
            other_has_all,
        }
    }

    #[test]
    fn sheets_that_are_elsewhere_get_the_number_of_their_workbook() {
        for (formula, expected) in [
            ("A1+Total", "A1+Total"),
            ("Plan!A1+data!B2", "'Plan (2)'!A1+Data!B2"),
            ("rates!$A:$B", "[3]Rates!$A:$B"),
            ("'My Lists'!A1:B2*2", "'[3]My Lists'!A1:B2*2"),
            ("Rates!Local+Rates!#REF!", "[3]Rates!Local+[3]Rates!#REF!"),
            ("SUM(Plan:Data!A1)", "SUM('Plan (2):Data'!A1)"),
            ("SUM(Data:Rates!A1)", "SUM([3]Data:Rates!A1)"),
            ("SUM('Rates:My Lists'!A1)", "SUM('[3]Rates:My Lists'!A1)"),
            (
                "[1]Rates!A1+'[1]My Lists'!A1",
                "[1]Rates!A1+'[1]My Lists'!A1",
            ),
            ("\"Rates!A1\"&Other!A1", "\"Rates!A1\"&Other!A1"),
        ] {
            assert_eq!(departure(true).rewrite(formula), expected, "{formula}");
        }
        // The rest of a 3D reference stays where some of it goes, and is made shorter later.
        assert_eq!(
            departure(false).rewrite("SUM(Data:Rates!A1)"),
            "SUM(Data:Rates!A1)"
        );
    }

    #[test]
    fn what_a_formula_reads_elsewhere_has_the_cells_of_all_readers() {
        let cells = |row_first, row_last, col_first, col_last| {
            ReadElsewhere::Cells(Rect {
                row_first,
                row_last,
                col_first,
                col_last,
            })
        };
        let all = departure(true);
        let formula = "Rates!B2+Plan!A1+SUM('My Lists:Rates'!$C$3:D4)+Rates!Local";
        assert_eq!(
            all.read_elsewhere(formula, FormulaReader::Cell),
            [
                (3, cells(2, 2, 2, 2)),
                (2, cells(3, 4, 3, 4)),
                (3, cells(3, 4, 3, 4)),
                (3, ReadElsewhere::Name("Local".to_string())),
            ]
        );
        let reader = FormulaReader::Cells {
            rows: 5,
            columns: 1,
        };
        assert_eq!(
            all.read_elsewhere("Rates!B$2+Rates!$C$3", reader),
            [(3, cells(2, 2, 2, 3)), (3, cells(3, 3, 3, 3))]
        );
        assert_eq!(
            all.read_elsewhere("Rates!B$2", FormulaReader::Anyone),
            [(3, cells(2, 2, 1, 16_384))]
        );
        // The last cell of a range can have its sheet too.
        assert_eq!(
            all.read_elsewhere("SUM(Rates!B9:Rates!D7)-Rates!A1", FormulaReader::Cell),
            [
                (3, cells(9, 9, 2, 2)),
                (3, cells(7, 9, 2, 4)),
                (3, cells(1, 1, 1, 1)),
            ]
        );
    }

    #[test]
    fn workbooks_get_other_numbers() {
        let book = |number| match number {
            1 => Some(LinkedBook::Number(12)),
            2 => Some(LinkedBook::Itself),
            _ => None,
        };
        for (formula, expected) in [
            ("[1]Rates!A1+[3]Rates!A1", "[12]Rates!A1+[3]Rates!A1"),
            ("'[1]My Lists'!A1&\"[1]\"", "'[12]My Lists'!A1&\"[1]\""),
            ("[1]!Total+[0]!Total", "[12]!Total+[0]!Total"),
            ("SUM([1]!Sales[Total])", "SUM([12]!Sales[Total])"),
            ("[2]Rates!A1+[2]!Total", "Rates!A1+Total"),
            ("'[2]My Lists'!A1+'[2]Rates'!A1", "'My Lists'!A1+Rates!A1"),
            ("'[2]Jan:Mar'!A1", "'Jan:Mar'!A1"),
            ("Sales[1]+Sales[[1]:[2]]+[1]", "Sales[1]+Sales[[1]:[2]]+[1]"),
            ("Sales['[1]]", "Sales['[1]]"),
        ] {
            assert_eq!(renumber_books(formula, book), expected, "{formula}");
        }
    }

    #[test]
    fn link_targets_are_decoded() {
        for (target, expected) in [
            ("a%20b/%EA%B0%80.xlsx", "a b/가.xlsx"),
            ("100%.xlsx", "100%.xlsx"),
            ("5%2", "5%2"),
        ] {
            assert_eq!(decoded_link_target(target), expected);
        }
    }

    #[test]
    fn words_leave_out_texts_sheets_and_columns() {
        assert_eq!(
            words_of_formula("SUM(Rate,'My Sheet'!Local,Data!A1:$B$2)&\"No\"+Sales[Total]*1.5E3"),
            ["SUM", "Rate", "Local", "A1", "Sales"]
        );
    }
}
