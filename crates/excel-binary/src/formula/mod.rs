//! Formulas: from the tokens of the binary formats ([MS-XLSB] 2.2.2) to text.
//!
//! The tokens stand in the order in which a stack machine evaluates them. The same machine puts
//! the text together: operands are pushed, operators and functions take theirs and push the
//! result. Parentheses and spaces have tokens of their own, so the text is what the user typed.

mod functions;
#[cfg(test)]
mod tests;

use crate::records::{COLUMNS, ROWS, Values, column_letters};
use crate::xml::number;
pub(crate) use functions::has_plain_name;
use functions::{command, function};
use office_common::{sheet_name_needs_quotes, sheet_qualifier_text};
use std::collections::BTreeMap;

/// Formulas have at most this many bytes. More is damage, and could take long to convert.
const MAX_TOKEN_BYTES: usize = 16_384;

/// A name that formulas can use.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct DefinedName {
    pub text: String,
    /// The sheet it belongs to, if it is not a name of the whole workbook.
    pub sheet: Option<usize>,
}

/// A workbook that formulas refer to.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum Book {
    Itself,
    /// Functions of add-ins, and names that nothing defines.
    Placeholders(Vec<String>),
    Other {
        /// Its number, which stands in brackets.
        number: usize,
        sheets: Vec<String>,
        names: Vec<DefinedName>,
    },
}

/// The sheets that a reference to another sheet names.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct SheetSpan {
    pub book: usize,
    /// -2 stands for the whole workbook and -1 for a sheet that is gone.
    pub first: i32,
    pub last: i32,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct TableNames {
    pub name: String,
    pub columns: Vec<String>,
}

/// Everything that formulas can refer to.
#[derive(Debug, Default)]
pub(crate) struct References {
    pub sheets: Vec<String>,
    pub books: Vec<Book>,
    pub spans: Vec<SheetSpan>,
    pub names: Vec<DefinedName>,
    /// The tables of the workbook by their numbers.
    pub tables: BTreeMap<u32, TableNames>,
}

/// Where a formula stands. References that are stored as distances count from here.
#[derive(Debug, Clone, Copy, Default)]
pub(crate) struct Place {
    pub sheet: Option<usize>,
    pub row: u32,
    pub column: u32,
    /// Whether it is the formula of a rule, where references to other sheets are distances too.
    pub is_rule: bool,
}

/// The tokens of a formula, and the values that did not fit into them.
#[derive(Debug, Clone, Copy)]
pub(crate) struct Tokens<'a> {
    pub tokens: &'a [u8],
    pub extra: &'a [u8],
}

impl<'a> Tokens<'a> {
    /// Tokens and extra values, each after their length.
    pub fn read(values: &mut Values<'a>) -> office_common::OmResult<Self> {
        let tokens_size = values.count(1)?;
        let tokens = values.take(tokens_size)?;
        let extra_size = values.count(1)?;
        let extra = values.take(extra_size)?;
        Ok(Self { tokens, extra })
    }

    /// The cell that holds the shared or array formula which this formula stands for.
    pub fn shared_with(&self) -> Option<(u32, u32)> {
        let mut tokens = Values::new(self.tokens);
        (tokens.u8().ok()? == 0x01)
            .then(|| Some((tokens.u32().ok()?, Values::new(self.extra).u32().ok()?)))?
    }
}

/// Why a formula has no text.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct NoText(pub String);

impl From<office_common::OmError> for NoText {
    fn from(error: office_common::OmError) -> Self {
        Self(error.message)
    }
}

fn no_text<T>(why: impl Into<String>) -> Result<T, NoText> {
    Err(NoText(why.into()))
}

pub(crate) fn error_text(code: u8) -> Option<&'static str> {
    Some(match code {
        0x00 => "#NULL!",
        0x07 => "#DIV/0!",
        0x0F => "#VALUE!",
        0x17 => "#REF!",
        0x1D => "#NAME?",
        0x24 => "#NUM!",
        0x2A => "#N/A",
        0x2B => "#GETTING_DATA",
        _ => return None,
    })
}

/// The text of a formula, without the equal sign.
pub(crate) fn formula_text(
    formula: Tokens<'_>,
    references: &References,
    place: Place,
) -> Result<String, NoText> {
    text_with_names(formula, references, place, &[])
}

/// The text of a formula of a pivot cache, which refers to nothing but fields and items. `names`
/// are what it calls them.
pub(crate) fn pivot_formula_text(formula: Tokens<'_>, names: &[String]) -> Result<String, NoText> {
    text_with_names(formula, &References::default(), Place::default(), names)
}

/// How formulas of pivot caches write the name of a field or an item.
pub(crate) fn field_name(name: &str) -> String {
    let name = sheet_qualifier_text(name);
    name.strip_suffix('!').unwrap_or(&name).to_string()
}

fn text_with_names(
    formula: Tokens<'_>,
    references: &References,
    place: Place,
    pivot_names: &[String],
) -> Result<String, NoText> {
    if formula.tokens.len() > MAX_TOKEN_BYTES {
        return no_text("it is too long");
    }
    let mut writer = Writer {
        tokens: Values::new(formula.tokens),
        extra: Values::new(formula.extra),
        references,
        place,
        pivot_names,
        stack: Vec::new(),
        space: Spaces::default(),
    };
    while !writer.tokens.is_empty() {
        writer.token()?;
    }
    match writer.stack.pop() {
        Some(text) if writer.stack.is_empty() => Ok(text),
        _ => no_text("its tokens do not fit together"),
    }
}

/// Spaces and line breaks that were read but not written yet.
#[derive(Debug, Default)]
struct Spaces {
    before: String,
    before_open: String,
    before_close: String,
}

struct Writer<'a> {
    tokens: Values<'a>,
    extra: Values<'a>,
    references: &'a References,
    place: Place,
    pivot_names: &'a [String],
    stack: Vec<String>,
    space: Spaces,
}

/// A corner of a reference.
#[derive(Debug, Clone, Copy)]
struct Corner {
    row: u32,
    column: u32,
    is_row_relative: bool,
    is_column_relative: bool,
}

impl Corner {
    fn row_text(&self) -> String {
        let dollar = if self.is_row_relative { "" } else { "$" };
        format!("{dollar}{}", self.row + 1)
    }

    fn column_text(&self) -> String {
        let dollar = if self.is_column_relative { "" } else { "$" };
        format!("{dollar}{}", column_letters(self.column))
    }
}

fn area_text(first: Corner, last: Corner) -> String {
    if (first.column, last.column) == (0, COLUMNS - 1) {
        format!("{}:{}", first.row_text(), last.row_text())
    } else if (first.row, last.row) == (0, ROWS - 1) {
        format!("{}:{}", first.column_text(), last.column_text())
    } else {
        let corner = |corner: Corner| corner.column_text() + &corner.row_text();
        format!("{}:{}", corner(first), corner(last))
    }
}

pub(crate) fn quoted(text: &str) -> String {
    format!("\"{}\"", text.replace('"', "\"\""))
}

/// The name of a table's column as it stands in brackets.
fn column_specifier(name: &str) -> String {
    let mut text = "[".to_string();
    for character in name.chars() {
        if matches!(character, '[' | ']' | '#' | '\'') {
            text.push('\'');
        }
        text.push(character);
    }
    text.push(']');
    text
}

/// What follows the name of a table: `[Price]`, `[[#Headers],[Price]:[Tax]]`.
fn table_specifier(rows: u8, columns: Option<(&str, &str)>) -> Option<String> {
    let rows: &[&str] = match rows {
        0x00 => &[],
        0x01 => &["[#All]"],
        0x02 => &["[#Headers]"],
        0x04 => &["[#Data]"],
        0x06 => &["[#Headers]", "[#Data]"],
        0x08 => &["[#Totals]"],
        0x0C => &["[#Data]", "[#Totals]"],
        0x10 => &["[#This Row]"],
        _ => return None,
    };
    let mut parts = rows.iter().map(ToString::to_string).collect::<Vec<_>>();
    if let Some((first, last)) = columns {
        let first = column_specifier(first);
        parts.push(if first == column_specifier(last) {
            first
        } else {
            format!("{first}:{}", column_specifier(last))
        });
    }
    Some(match parts.as_slice() {
        [] => "[]".to_string(),
        [part] if !part.contains("]:[") => part.clone(),
        parts => format!("[{}]", parts.join(",")),
    })
}

impl Writer<'_> {
    fn push(&mut self, text: &str) {
        let mut operand = std::mem::take(&mut self.space.before);
        operand.push_str(text);
        self.stack.push(operand);
    }

    fn pop(&mut self) -> Result<String, NoText> {
        self.stack
            .pop()
            .map_or_else(|| no_text("its tokens do not fit together"), Ok)
    }

    fn binary(&mut self, operator: &str) -> Result<(), NoText> {
        let right = self.pop()?;
        let mut text = self.pop()?;
        text.push_str(&std::mem::take(&mut self.space.before));
        text.push_str(operator);
        text.push_str(&right);
        self.stack.push(text);
        Ok(())
    }

    fn call(&mut self, name: &str, arguments: usize) -> Result<(), NoText> {
        let Some(first) = self.stack.len().checked_sub(arguments) else {
            return no_text("its tokens do not fit together");
        };
        let arguments = self.stack.split_off(first).join(",");
        let close = std::mem::take(&mut self.space.before_close);
        self.push(&format!("{name}({arguments}{close})"));
        Ok(())
    }

    fn token(&mut self) -> Result<(), NoText> {
        let token = self.tokens.u8()?;
        // Tokens of operands come in three classes. For their text the class makes no difference.
        let kind = if token >= 0x20 {
            token & 0x1F | 0x20
        } else {
            token
        };
        match kind {
            0x03 => self.binary("+"),
            0x04 => self.binary("-"),
            0x05 => self.binary("*"),
            0x06 => self.binary("/"),
            0x07 => self.binary("^"),
            0x08 => self.binary("&"),
            0x09 => self.binary("<"),
            0x0A => self.binary("<="),
            0x0B => self.binary("="),
            0x0C => self.binary(">="),
            0x0D => self.binary(">"),
            0x0E => self.binary("<>"),
            0x0F => self.binary(" "),
            0x10 => self.binary(","),
            0x11 => self.binary(":"),
            0x12 | 0x13 => {
                let operand = self.pop()?;
                let sign = if kind == 0x12 { '+' } else { '-' };
                self.push(&format!("{sign}{operand}"));
                Ok(())
            }
            0x14 => {
                let mut text = self.pop()?;
                text.push_str(&std::mem::take(&mut self.space.before));
                text.push('%');
                self.stack.push(text);
                Ok(())
            }
            0x15 => {
                let inner = self.pop()?;
                let open = std::mem::take(&mut self.space.before_open);
                let close = std::mem::take(&mut self.space.before_close);
                self.push(&format!("{open}({inner}{close})"));
                Ok(())
            }
            0x16 => {
                self.push("");
                Ok(())
            }
            0x17 => {
                let length = self.tokens.u16()?;
                let text = self.tokens.characters(usize::from(length))?;
                self.push(&quoted(&text));
                Ok(())
            }
            0x18 => match self.tokens.u8()? {
                0x19 => self.table(),
                0x1D => {
                    let name = self.tokens.u32()? as usize;
                    let Some(name) = self.pivot_names.get(name) else {
                        return no_text("it refers to a field that does not exist");
                    };
                    self.push(name);
                    Ok(())
                }
                other => no_text(format!("it has the token 18 {other:02X}")),
            },
            0x19 => self.attribute(),
            0x1C => {
                let error = self.error()?;
                self.push(error);
                Ok(())
            }
            0x1D => {
                let value = self.tokens.u8()? != 0;
                self.push(if value { "TRUE" } else { "FALSE" });
                Ok(())
            }
            0x1E => {
                let value = self.tokens.u16()?;
                self.push(&value.to_string());
                Ok(())
            }
            0x1F => {
                let value = self.tokens.f64()?;
                self.push(&number(value));
                Ok(())
            }
            0x20 => {
                self.tokens.skip(14)?;
                let array = self.array()?;
                self.push(&array);
                Ok(())
            }
            0x21 => {
                let number = self.tokens.u16()?;
                match function(number) {
                    Some((name, Some(arguments))) => self.call(name, arguments),
                    _ => no_text(format!("it has the unknown function {number}")),
                }
            }
            0x22 => self.function_with_count(),
            0x23 => {
                let index = self.tokens.u32()?;
                let name = self.name(index)?;
                self.push(&name);
                Ok(())
            }
            0x24 | 0x2C => {
                let corner = self.corner(kind == 0x2C)?;
                self.push(&(corner.column_text() + &corner.row_text()));
                Ok(())
            }
            0x25 | 0x2D => {
                let area = self.area(kind == 0x2D)?;
                self.push(&area);
                Ok(())
            }
            // The areas that an expression gives are stored before it. The expression follows.
            0x26 => {
                self.tokens.skip(6)?;
                let areas = self.extra.count(16)?;
                self.extra.skip(areas * 16)?;
                Ok(())
            }
            0x27 | 0x28 => Ok(self.tokens.skip(6)?),
            0x29 => Ok(self.tokens.skip(2)?),
            0x2A => {
                self.tokens.skip(6)?;
                self.push("#REF!");
                Ok(())
            }
            0x2B => {
                self.tokens.skip(12)?;
                self.push("#REF!");
                Ok(())
            }
            0x39 => {
                let span = self.tokens.u16()?;
                let index = self.tokens.u32()?;
                let name = self.name_of_book(span, index)?;
                self.push(&name);
                Ok(())
            }
            0x3A..=0x3D => {
                let span = self.tokens.u16()?;
                let sheets = self.sheets(span)?;
                // Formulas of names have distances here, and stand nowhere: they count from A1.
                let is_distance = self.place.is_rule || self.place.sheet.is_none();
                let reference = match kind {
                    0x3A => {
                        let corner = self.corner(is_distance)?;
                        corner.column_text() + &corner.row_text()
                    }
                    0x3B => self.area(is_distance)?,
                    _ => {
                        self.tokens.skip(if kind == 0x3C { 6 } else { 12 })?;
                        "#REF!".to_string()
                    }
                };
                self.push(&(sheets + &reference));
                Ok(())
            }
            other => no_text(format!("it has the token {other:02X}")),
        }
    }

    fn error(&mut self) -> Result<&'static str, NoText> {
        let code = self.tokens.u8()?;
        error_text(code).map_or_else(|| no_text(format!("it has the unknown error {code}")), Ok)
    }

    /// How a formula is evaluated or spaced. Only spaces show in its text.
    fn attribute(&mut self) -> Result<(), NoText> {
        match self.tokens.u8()? {
            0x04 => {
                let choices = usize::from(self.tokens.u16()?);
                Ok(self.tokens.skip((choices + 1) * 2)?)
            }
            0x10 => {
                self.tokens.skip(2)?;
                self.call("SUM", 1)
            }
            0x40 | 0x41 => {
                let kind = self.tokens.u8()?;
                let count = usize::from(self.tokens.u8()?);
                let (spaces, character) = match kind {
                    0 | 6 => (&mut self.space.before, " "),
                    1 => (&mut self.space.before, "\n"),
                    2 => (&mut self.space.before_open, " "),
                    3 => (&mut self.space.before_open, "\n"),
                    4 => (&mut self.space.before_close, " "),
                    5 => (&mut self.space.before_close, "\n"),
                    _ => return Ok(()),
                };
                spaces.push_str(&character.repeat(count));
                Ok(())
            }
            0x01 | 0x02 | 0x08 | 0x20 | 0x21 | 0x80 => Ok(self.tokens.skip(2)?),
            other => no_text(format!("it has the token 19 {other:02X}")),
        }
    }

    fn function_with_count(&mut self) -> Result<(), NoText> {
        let arguments = usize::from(self.tokens.u8()?);
        let number = self.tokens.u16()?;
        if number & 0x8000 != 0 {
            let number = number & 0x7FFF;
            return match command(number) {
                Some(name) => self.call(name, arguments),
                None => no_text(format!("it has the unknown command {number}")),
            };
        }
        // The function is a name: it belongs to the workbook, to an add-in, or to a later Excel.
        if number == 255 {
            let name = self.stack.len().checked_sub(arguments);
            let Some(name) = name.filter(|_| arguments > 0) else {
                return no_text("its tokens do not fit together");
            };
            let name = self.stack.remove(name);
            return self.call(&name, arguments - 1);
        }
        match function(number) {
            Some((name, _)) => self.call(name, arguments),
            None => no_text(format!("it has the unknown function {number}")),
        }
    }

    fn corner(&mut self, is_distance: bool) -> Result<Corner, NoText> {
        let row = self.tokens.u32()?;
        let column = self.tokens.u16()?;
        self.corner_from(row, column, is_distance)
    }

    fn corner_from(&self, row: u32, flags: u16, is_distance: bool) -> Result<Corner, NoText> {
        let is_column_relative = flags & 0x4000 != 0;
        let is_row_relative = flags & 0x8000 != 0;
        let mut row = row;
        let mut column = u32::from(flags & 0x3FFF);
        // References that lead over an edge of the worksheet go on at the opposite edge.
        if is_distance && is_row_relative {
            row = row.wrapping_add(self.place.row) % ROWS;
        }
        if is_distance && is_column_relative {
            column = (column + self.place.column) % COLUMNS;
        }
        if row >= ROWS {
            return no_text("it refers to a cell outside the worksheet");
        }
        Ok(Corner {
            row,
            column,
            is_row_relative,
            is_column_relative,
        })
    }

    fn area(&mut self, is_distance: bool) -> Result<String, NoText> {
        let (first_row, last_row) = (self.tokens.u32()?, self.tokens.u32()?);
        let (first_column, last_column) = (self.tokens.u16()?, self.tokens.u16()?);
        let first = self.corner_from(first_row, first_column, is_distance)?;
        let last = self.corner_from(last_row, last_column, is_distance)?;
        Ok(area_text(first, last))
    }

    /// An array of constants.
    fn array(&mut self) -> Result<String, NoText> {
        let (rows, columns) = (self.extra.u32()?, self.extra.u32()?);
        // Each constant has two bytes or more.
        let count = u64::from(rows) * u64::from(columns);
        if count == 0 || count > self.extra.rest().len() as u64 / 2 {
            return no_text("it has an array that is damaged");
        }
        let mut text = "{".to_string();
        for row in 0..rows {
            for column in 0..columns {
                if column > 0 {
                    text.push(',');
                } else if row > 0 {
                    text.push(';');
                }
                match self.extra.u8()? {
                    0x00 => text.push_str(&number(self.extra.f64()?)),
                    0x01 => {
                        let length = usize::from(self.extra.u16()?);
                        text.push_str(&quoted(&self.extra.characters(length)?));
                    }
                    0x02 => {
                        let value = self.extra.u8()? != 0;
                        text.push_str(if value { "TRUE" } else { "FALSE" });
                    }
                    0x04 => {
                        let code = self.extra.u8()?;
                        self.extra.skip(3)?;
                        match error_text(code) {
                            Some(error) => text.push_str(error),
                            None => return no_text(format!("it has the unknown error {code}")),
                        }
                    }
                    other => return no_text(format!("it has an unknown constant {other}")),
                }
            }
        }
        text.push('}');
        Ok(text)
    }

    fn name(&self, index: u32) -> Result<String, NoText> {
        let names = &self.references.names;
        let index = (index as usize).checked_sub(1);
        let Some(name) = index.and_then(|index| names.get(index)) else {
            return no_text("it uses a name that does not exist");
        };
        let is_hidden_by_other = |here: usize| {
            names.iter().any(|other| {
                other.sheet == Some(here) && other.text.eq_ignore_ascii_case(&name.text)
            })
        };
        Ok(match (name.sheet, self.place.sheet) {
            (Some(sheet), here) if here != Some(sheet) => self.sheet_name(sheet)? + &name.text,
            (None, Some(here)) if is_hidden_by_other(here) => format!("[0]!{}", name.text),
            _ => name.text.clone(),
        })
    }

    fn sheet_name(&self, sheet: usize) -> Result<String, NoText> {
        match self.references.sheets.get(sheet) {
            Some(name) => Ok(sheet_qualifier_text(name)),
            None => no_text("it refers to a sheet that does not exist"),
        }
    }

    fn span(&self, index: u16) -> Result<(SheetSpan, &Book), NoText> {
        let span = self.references.spans.get(usize::from(index));
        let book = span.and_then(|span| self.references.books.get(span.book));
        match (span, book) {
            (Some(span), Some(book)) => Ok((*span, book)),
            _ => no_text("it refers to a workbook that does not exist"),
        }
    }

    /// The sheets before a reference: `Sheet1!`, `'Jan:Mar 2024'!`, `[2]Sheet1!`.
    fn sheets(&self, index: u16) -> Result<String, NoText> {
        if index == u16::MAX {
            return Ok("#REF!".to_string());
        }
        let (span, book) = self.span(index)?;
        let (sheets, book) = match book {
            Book::Itself => (&self.references.sheets, String::new()),
            Book::Other { number, sheets, .. } => (sheets, format!("[{number}]")),
            Book::Placeholders(_) => return no_text("it refers to a sheet of an add-in"),
        };
        if span.first == -2 {
            return Ok(if book.is_empty() { book } else { book + "!" });
        }
        let (Ok(first), Ok(last)) = (usize::try_from(span.first), usize::try_from(span.last))
        else {
            return Ok(book + "#REF!");
        };
        let (Some(first), Some(last)) = (sheets.get(first), sheets.get(last)) else {
            return no_text("it refers to a sheet that does not exist");
        };
        let needs_quotes = sheet_name_needs_quotes(first) || sheet_name_needs_quotes(last);
        let mut names = book + first;
        if first != last {
            names.push(':');
            names.push_str(last);
        }
        Ok(if needs_quotes {
            format!("'{}'!", names.replace('\'', "''"))
        } else {
            names + "!"
        })
    }

    /// A name that another workbook or an add-in defines.
    fn name_of_book(&self, span: u16, index: u32) -> Result<String, NoText> {
        let (_, book) = self.span(span)?;
        let index = (index as usize).checked_sub(1);
        let name = index.and_then(|index| match book {
            Book::Placeholders(names) => names.get(index).cloned(),
            Book::Itself => None,
            Book::Other {
                number,
                sheets,
                names,
            } => {
                let name = names.get(index)?;
                Some(match name.sheet.and_then(|sheet| sheets.get(sheet)) {
                    Some(sheet) if sheet_name_needs_quotes(sheet) => {
                        let sheet = sheet.replace('\'', "''");
                        format!("'[{number}]{sheet}'!{}", name.text)
                    }
                    Some(sheet) => format!("[{number}]{sheet}!{}", name.text),
                    None => format!("[{number}]!{}", name.text),
                })
            }
        });
        name.map_or_else(|| no_text("it uses a name that does not exist"), Ok)
    }

    /// A reference to a table or some of its columns.
    fn table(&mut self) -> Result<(), NoText> {
        let span = self.tokens.u16()?;
        let flags = self.tokens.u16()?;
        let table = self.tokens.u32()?;
        let columns = (self.tokens.u16()?, self.tokens.u16()?);
        let (is_invalid, is_elsewhere) = (flags & 0x1000 != 0, flags & 0x2000 != 0);
        if is_invalid {
            self.push("#REF!");
            return Ok(());
        }
        let text = if is_elsewhere {
            self.table_of_book(span)?
        } else {
            let Some(table) = self.references.tables.get(&table) else {
                return no_text("it refers to a table that does not exist");
            };
            let column = |index: u16| table.columns.get(usize::from(index)).map(String::as_str);
            let columns = match flags & 0x3 {
                0 => None,
                1 => column(columns.0).map(|column| (column, column)),
                _ => column(columns.0).zip(column(columns.1)),
            };
            if columns.is_none() && flags & 0x3 != 0 {
                return no_text("it refers to a column that does not exist");
            }
            let rows = u8::try_from(flags >> 2 & 0x1F).expect("five bits");
            table_specifier(rows, columns).map(|rest| table.name.clone() + &rest)
        };
        match text {
            Some(text) => {
                self.push(&text);
                Ok(())
            }
            None => no_text("it refers to unknown rows of a table"),
        }
    }

    fn table_of_book(&mut self, span: u16) -> Result<Option<String>, NoText> {
        let has_columns = self.extra.u8()? != 0;
        let rows = u8::try_from(self.extra.u16()? & 0x1F).expect("five bits");
        let length = usize::from(self.extra.u16()?);
        let table = self.extra.characters(length)?;
        let columns = if has_columns {
            self.extra.skip(2)?;
            let count = self.extra.u8()?;
            let mut column = || -> Result<String, NoText> {
                self.extra.skip(3)?;
                let length = usize::from(self.extra.u16()?);
                Ok(self.extra.characters(length)?)
            };
            let first = column()?;
            let last = if count == 2 { column()? } else { first.clone() };
            Some((first, last))
        } else {
            None
        };
        let columns = columns.as_ref();
        let columns = columns.map(|(first, last)| (first.as_str(), last.as_str()));
        let (_, Book::Other { number, .. }) = self.span(span)? else {
            return no_text("it refers to a table of an add-in");
        };
        Ok(table_specifier(rows, columns).map(|rest| format!("[{number}]!{table}{rest}")))
    }
}

/// A corner of a reference that is not stored as a distance.
pub(crate) fn corner_text(row: u32, flags: u16) -> String {
    let corner = Corner {
        row,
        column: u32::from(flags & 0x3FFF),
        is_row_relative: flags & 0x8000 != 0,
        is_column_relative: flags & 0x4000 != 0,
    };
    corner.column_text() + &corner.row_text()
}
