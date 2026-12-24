//! Structured references: `Table1[Column]`, `[@Column]`, `Table1[[#Headers],[First]:[Last]]`.
//!
//! This finds them in the text of a formula and tells which cells they name. It also rewrites them
//! when a table gets another name, its columns change, or it stops being a table.

use std::borrow::Cow;
use std::collections::BTreeMap;
use std::ops::Range;

use office_common::{Rect, column_letters};

use super::{Table, WorksheetData};

/// Where the parts of a table are.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableArea {
    pub range: Rect,
    pub header_row: bool,
    pub totals_row: bool,
}

impl TableArea {
    /// The first and last data row. A table without data rows has none.
    pub fn data_rows(self) -> Option<(u32, u32)> {
        let first = self.range.row_first + u32::from(self.header_row);
        let last = self
            .range
            .row_last
            .checked_sub(u32::from(self.totals_row))?;
        (first <= last).then_some((first, last))
    }
}

/// A column name in a structured reference and where it is in the formula.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ReferencedColumn {
    pub name: String,
    span: Range<usize>,
    /// Whether the name has brackets of its own, which some names need after `@`.
    is_bracketed: bool,
}

/// The `#Item` and column parts of one structured reference.
#[derive(Debug, Default, Clone, PartialEq, Eq)]
pub struct TableSpecifier {
    pub all: bool,
    pub data: bool,
    pub headers: bool,
    pub totals: bool,
    pub this_row: bool,
    pub columns: Option<(ReferencedColumn, ReferencedColumn)>,
}

/// One structured reference in a formula.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct StructuredReference<'t> {
    pub span: Range<usize>,
    /// The table's name. It is empty for the table that the formula's own cell is in.
    pub table: &'t str,
    pub specifier: TableSpecifier,
}

/// The form in which table and column names compare: without case, and with a line break equal
/// however the table part or the formula spells it.
pub fn table_text_key(text: &str) -> String {
    let mut key = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(ch) = rest.chars().next() {
        // SpreadsheetML spells control characters in attribute values `_xHHHH_`.
        if ch == '_'
            && let Some(code) = rest
                .get(1..7)
                .filter(|escape| escape.starts_with(['x', 'X']) && escape.ends_with('_'))
                .and_then(|escape| u32::from_str_radix(&escape[1..5], 16).ok())
                .and_then(char::from_u32)
        {
            if code != '\r' {
                key.push(code);
            }
            rest = &rest[7..];
            continue;
        }
        if ch != '\r' {
            key.extend(ch.to_lowercase());
        }
        rest = &rest[ch.len_utf8()..];
    }
    key
}

/// The end of the bracketed text that starts at `start`, where `'` escapes the next character.
fn bracket_end(text: &str, start: usize) -> Option<usize> {
    let mut depth = 0usize;
    let mut escaped = false;
    for (offset, ch) in text[start..].char_indices() {
        if escaped {
            escaped = false;
            continue;
        }
        match ch {
            '\'' => escaped = true,
            '[' => depth += 1,
            ']' => {
                depth -= 1;
                if depth == 0 {
                    return Some(start + offset + 1);
                }
            }
            _ => {}
        }
    }
    None
}

fn unescape_column_name(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    let mut chars = text.chars();
    while let Some(ch) = chars.next() {
        match ch {
            '\'' => output.extend(chars.next()),
            ch => output.push(ch),
        }
    }
    output
}

fn escape_column_name(name: &str) -> String {
    let mut output = String::with_capacity(name.len());
    for ch in name.chars() {
        if matches!(ch, '[' | ']' | '#' | '\'' | '@') {
            output.push('\'');
        }
        output.push(ch);
    }
    output
}

/// A reference to a column of a table, as Excel writes it: `Table1[Unit price]`.
pub fn table_column_reference(table: &str, column: &str) -> String {
    format!("{table}[{}]", escape_column_name(column))
}

const BLANKS: [char; 4] = [' ', '\n', '\r', '\t'];

/// The span without the blanks around it.
fn trimmed(text: &str, span: Range<usize>) -> Range<usize> {
    let part = &text[span.clone()];
    let start = span.start + (part.len() - part.trim_start_matches(BLANKS).len());
    let end = span.end - (part.len() - part.trim_end_matches(BLANKS).len());
    start..end.max(start)
}

impl TableSpecifier {
    /// Reads the text at `inner`, which is between the outer brackets of a structured reference.
    fn parse(text: &str, inner: Range<usize>) -> Option<Self> {
        let mut specifier = Self::default();
        let mut rest = trimmed(text, inner.clone());
        if text[rest.clone()].starts_with('@') {
            specifier.this_row = true;
            rest = trimmed(text, rest.start + 1..rest.end);
            if rest.is_empty() {
                return Some(specifier);
            }
        }
        if !text[rest.clone()].starts_with('[') {
            if rest.is_empty() {
                specifier.data = true;
            } else if !specifier.apply_item(&text[rest.clone()]) {
                // A lone column name keeps its own spaces: `Table1[ Price]`.
                let span = if specifier.this_row { rest } else { inner };
                let column = ReferencedColumn {
                    name: unescape_column_name(&text[span.clone()]),
                    is_bracketed: !specifier.this_row,
                    span,
                };
                specifier.columns = Some((column.clone(), column));
            }
            return Some(specifier);
        }
        loop {
            let end = bracket_end(text, rest.start).filter(|end| *end <= rest.end)?;
            let part = rest.start + 1..end - 1;
            rest = trimmed(text, end..rest.end);
            if !specifier.apply_item(text[part.clone()].trim()) {
                if specifier.columns.is_some() {
                    return None;
                }
                let column = |span: Range<usize>| ReferencedColumn {
                    name: unescape_column_name(&text[span.clone()]),
                    is_bracketed: true,
                    span,
                };
                let first = column(part);
                let mut last = first.clone();
                if text[rest.clone()].starts_with(':') {
                    rest = trimmed(text, rest.start + 1..rest.end);
                    if !text[rest.clone()].starts_with('[') {
                        return None;
                    }
                    let end = bracket_end(text, rest.start).filter(|end| *end <= rest.end)?;
                    last = column(rest.start + 1..end - 1);
                    rest = trimmed(text, end..rest.end);
                }
                specifier.columns = Some((first, last));
            }
            if rest.is_empty() {
                return Some(specifier);
            }
            // The list separator is `,` in files and may be `;` in locale-specific text.
            if !text[rest.clone()].starts_with([',', ';']) {
                return None;
            }
            rest = trimmed(text, rest.start + 1..rest.end);
        }
    }

    fn apply_item(&mut self, text: &str) -> bool {
        let Some(item) = text.strip_prefix('#') else {
            return false;
        };
        match item.trim().to_ascii_lowercase().as_str() {
            "all" => self.all = true,
            "data" => self.data = true,
            "headers" => self.headers = true,
            "totals" => self.totals = true,
            "this row" => self.this_row = true,
            _ => return false,
        }
        true
    }

    /// The cells that the specifier names, or the error that it reads as. `column` finds a column
    /// by its name, counted from zero, and `row` is the row of the formula when its cell is on the
    /// table's worksheet.
    pub fn resolve(
        &self,
        area: TableArea,
        column: impl Fn(&str) -> Option<usize>,
        row: Option<u32>,
    ) -> Result<Rect, &'static str> {
        const REF: &str = "#REF!";
        let range = area.range;
        let (col_first, col_last) = match &self.columns {
            None => (range.col_first, range.col_last),
            Some((first, last)) => {
                let column = |referenced: &ReferencedColumn| {
                    column(&referenced.name)
                        .and_then(|index| u32::try_from(index).ok())
                        .map(|index| range.col_first + index)
                        .filter(|col| *col <= range.col_last)
                        .ok_or(REF)
                };
                let (first, last) = (column(first)?, column(last)?);
                (first.min(last), first.max(last))
            }
        };
        let data = area.data_rows().ok_or(REF)?;
        let (row_first, row_last) = if self.this_row {
            let row = row
                .filter(|row| (data.0..=data.1).contains(row))
                .ok_or("#VALUE!")?;
            (row, row)
        } else if self.all {
            (range.row_first, range.row_last)
        } else {
            let has_data = self.data || !(self.headers || self.totals);
            let mut rows = Vec::new();
            if self.headers && area.header_row {
                rows.push((range.row_first, range.row_first));
            }
            if has_data {
                rows.push(data);
            }
            if self.totals && area.totals_row {
                rows.push((range.row_last, range.row_last));
            }
            (rows.first().ok_or(REF)?.0, rows.last().ok_or(REF)?.1)
        };
        Ok(Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        })
    }
}

fn is_table_name_start(ch: char) -> bool {
    ch.is_alphabetic() || matches!(ch, '_' | '\\')
}

fn is_table_name_char(ch: char) -> bool {
    ch.is_alphanumeric() || matches!(ch, '_' | '\\' | '.')
}

/// The end of the name that starts at `start`.
fn name_end(text: &str, start: usize) -> usize {
    text[start..]
        .find(|ch| !is_table_name_char(ch))
        .map_or(text.len(), |length| start + length)
}

/// The structured references of a formula, in order. A name without brackets is one when
/// `is_table` knows it; it names the data rows of the table.
pub fn structured_references<'t>(
    text: &'t str,
    is_table: impl Fn(&str) -> bool,
) -> Vec<StructuredReference<'t>> {
    references_to_tables(text, is_table, false)
}

/// [`structured_references`], with those to tables of other workbooks (`[1]!Table1[Column]`) if
/// `and_elsewhere` says so. Their spans start at the name of the table.
fn references_to_tables<'t>(
    text: &'t str,
    is_table: impl Fn(&str) -> bool,
    and_elsewhere: bool,
) -> Vec<StructuredReference<'t>> {
    let mut found = Vec::new();
    let mut index = 0usize;
    let mut previous = None::<char>;
    while let Some(ch) = text[index..].chars().next() {
        if matches!(ch, '"' | '\'') {
            index += 1;
            while let Some(inner) = text[index..].chars().next() {
                index += inner.len_utf8();
                if inner == ch {
                    if text[index..].starts_with(ch) {
                        index += 1;
                    } else {
                        break;
                    }
                }
            }
            previous = Some(ch);
            continue;
        }
        let at_boundary = previous.is_none_or(|previous| {
            !is_table_name_char(previous)
                && !matches!(previous, '$' | '#')
                && (previous != '!' || and_elsewhere)
        });
        let is_name = is_table_name_start(ch);
        if ch != '[' && !(is_name && at_boundary) {
            previous = Some(ch);
            index += ch.len_utf8();
            continue;
        }
        let start = index;
        let name = &text[start..if is_name {
            name_end(text, start)
        } else {
            start
        }];
        let bracket = start + name.len();
        if !text[bracket..].starts_with('[') {
            let rest = text[bracket..].trim_start();
            if !rest.starts_with(['(', '!', '[']) && is_table(name) {
                found.push(StructuredReference {
                    span: start..bracket,
                    table: name,
                    specifier: TableSpecifier::default(),
                });
            }
            index = bracket;
        } else {
            let end = bracket_end(text, bracket).unwrap_or(text.len());
            // `[Book.xlsx]Sheet1!A1` and `[1]!Name` are external references.
            let is_external = name.is_empty()
                && text[end..].starts_with(|ch| matches!(ch, '!' | '\'') || is_table_name_char(ch));
            if at_boundary
                && !is_external
                && let Some(specifier) = bracket_end(text, bracket)
                    .and_then(|end| TableSpecifier::parse(text, bracket + 1..end - 1))
            {
                found.push(StructuredReference {
                    span: start..end,
                    table: name,
                    specifier,
                });
            }
            index = end;
        }
        previous = text[..index].chars().next_back();
    }
    found
}

/// A formula with its references to the own row of a table as files store them, with `[#This Row]`
/// instead of `@` and with the name of the table. Where such a reference leaves its table out,
/// `own_table` is its name. Others may leave it out in files, too: Excel 2007 stores them so.
pub fn file_structured_references<'t>(text: &'t str, own_table: &str) -> Cow<'t, str> {
    if !text.contains('@') {
        return Cow::Borrowed(text);
    }
    let mut output = String::with_capacity(text.len());
    let mut copied = 0usize;
    for StructuredReference {
        span,
        table,
        specifier,
    } in references_to_tables(text, |_| false, true)
    {
        let inner = &text[span.start + table.len() + 1..span.end - 1];
        if !inner.trim_start().starts_with('@') {
            continue;
        }
        output.push_str(&text[copied..span.start]);
        output.push_str(if table.is_empty() { own_table } else { table });
        copied = span.end;
        match specifier.columns {
            None => output.push_str("[#This Row]"),
            Some((first, last)) => {
                output.push_str("[[#This Row],[");
                output.push_str(&text[first.span.clone()]);
                if first != last {
                    output.push_str("]:[");
                    output.push_str(&text[last.span]);
                }
                output.push_str("]]");
            }
        }
    }
    if copied == 0 {
        return Cow::Borrowed(text);
    }
    output.push_str(&text[copied..]);
    Cow::Owned(output)
}

/// A formula whose structured references all name their table. `own_table` is the one that those
/// without a name mean.
fn with_own_table<'t>(text: &'t str, own_table: &str) -> Cow<'t, str> {
    let mut output = String::new();
    let mut copied = 0;
    for reference in structured_references(text, |_| false) {
        if reference.table.is_empty() {
            output.push_str(&text[copied..reference.span.start]);
            output.push_str(own_table);
            copied = reference.span.start;
        }
    }
    if output.is_empty() {
        return Cow::Borrowed(text);
    }
    output.push_str(&text[copied..]);
    Cow::Owned(output)
}

impl WorksheetData {
    /// The formula of the cell `from` for a cell outside of its table, if it leaves the name of
    /// the table out. `to` is the cell when it is on this worksheet.
    pub fn formula_out_of_table(
        &self,
        text: &str,
        from: (u32, u32),
        to: Option<(u32, u32)>,
    ) -> Option<String> {
        if !text.contains('[') {
            return None;
        }
        let mut tables = self.structural_owners.tables.iter();
        let table = tables.find(|table| table.range.contains(from.0, from.1))?;
        if to.is_some_and(|(row, column)| table.range.contains(row, column)) {
            return None;
        }
        match with_own_table(text, &table.name) {
            Cow::Owned(text) => Some(text),
            Cow::Borrowed(_) => None,
        }
    }
}

/// What becomes of a table that structured references name.
pub(crate) enum TableChange<'a> {
    /// The table has another name.
    Renamed(&'a str),
    /// The columns with these keys have another name, or none when they are gone.
    Columns(BTreeMap<String, Option<&'a str>>),
    /// The cells are no table any more. References to them are on the sheet of this name.
    Unlisted(&'a str),
    Deleted,
}

impl TableChange<'_> {
    /// A formula with another name for the table that it calls `name`.
    pub(crate) fn renamed<'t>(text: &'t str, name: &str, new_name: &str) -> Cow<'t, str> {
        let nowhere = Rect {
            row_first: 1,
            row_last: 1,
            col_first: 1,
            col_last: 1,
        };
        let table = Table::new(0, name.to_string(), nowhere, Vec::new());
        TableChange::Renamed(new_name).rewrite(text, &table, None)
    }

    /// A formula after the change to `table`. `cell` is where the formula is when that is on the
    /// table's worksheet.
    pub(crate) fn rewrite<'t>(
        &self,
        text: &'t str,
        table: &Table,
        cell: Option<(u32, u32)>,
    ) -> Cow<'t, str> {
        let key = table_text_key(&table.name);
        // Most formulas have neither brackets nor the table's name.
        if !text.contains('[') && !table_text_key(text).contains(&key) {
            return Cow::Borrowed(text);
        }
        let is_table = |name: &str| table_text_key(name) == key;
        let is_inside = cell.is_some_and(|(row, col)| table.range.contains(row, col));
        let mut edits = Vec::<(Range<usize>, String)>::new();
        for reference in structured_references(text, is_table) {
            let applies = if reference.table.is_empty() {
                is_inside
            } else {
                is_table(reference.table)
            };
            if !applies {
                continue;
            }
            match self {
                Self::Renamed(name) => {
                    if !reference.table.is_empty() {
                        let start = reference.span.start;
                        edits.push((start..start + reference.table.len(), (*name).to_string()));
                    }
                }
                Self::Columns(changes) => {
                    edits.extend(column_edits(&reference.specifier, table, changes));
                }
                Self::Unlisted(sheet_name) => {
                    let area = plain_reference(&reference.specifier, table, cell);
                    edits.push((
                        reference.span,
                        format!("'{}'!{area}", sheet_name.replace('\'', "''")),
                    ));
                }
                Self::Deleted => edits.push((reference.span, "#REF!".to_string())),
            }
        }
        if edits.is_empty() {
            return Cow::Borrowed(text);
        }
        let mut output = String::with_capacity(text.len());
        let mut copied = 0usize;
        for (span, replacement) in edits {
            output.push_str(&text[copied..span.start]);
            output.push_str(&replacement);
            copied = span.end;
        }
        output.push_str(&text[copied..]);
        Cow::Owned(output)
    }
}

/// The new column names of one reference.
fn column_edits(
    specifier: &TableSpecifier,
    table: &Table,
    changes: &BTreeMap<String, Option<&str>>,
) -> Vec<(Range<usize>, String)> {
    let Some((first, last)) = &specifier.columns else {
        return Vec::new();
    };
    let change_of = |name: &str| changes.get(&table_text_key(name)).copied();
    // A column that is still there under this name, searched from a column that is gone to the
    // other end of the reference.
    let survivor = |from: &ReferencedColumn, to: &ReferencedColumn| -> Option<String> {
        let (from, to) = (
            table.column_index(&from.name)?,
            table.column_index(&to.name)?,
        );
        let name_of = |index: usize| {
            let name = table.columns.get(index)?.name.as_str();
            change_of(name).unwrap_or(Some(name)).map(str::to_string)
        };
        if from <= to {
            (from..=to).find_map(name_of)
        } else {
            (to..=from).rev().find_map(name_of)
        }
    };
    let text_of = |column: &ReferencedColumn, name: Option<String>| {
        let Some(name) = name else {
            return "#REF!".to_string();
        };
        let escaped = escape_column_name(&name);
        let is_plain = name.chars().all(|ch| ch.is_alphanumeric() || ch == '_');
        if column.is_bracketed || is_plain {
            escaped
        } else {
            format!("[{escaped}]")
        }
    };
    let mut edits = Vec::new();
    for (column, other) in [(first, last), (last, first)] {
        let new_name = match change_of(&column.name) {
            None => continue,
            Some(Some(name)) => Some(name.to_string()),
            Some(None) => survivor(column, other),
        };
        edits.push((column.span.clone(), text_of(column, new_name)));
        if first == last {
            break;
        }
    }
    edits
}

/// The A1 reference to the cells of a structured one. A reference to the formula's own row keeps
/// its row relative.
fn plain_reference(specifier: &TableSpecifier, table: &Table, cell: Option<(u32, u32)>) -> String {
    let rect = specifier.resolve(
        table.area(),
        |name| table.column_index(name),
        cell.map(|(row, _)| row),
    );
    let rect = match rect {
        Ok(rect) => rect,
        Err(error) => return error.to_string(),
    };
    let row_marker = if specifier.this_row { "" } else { "$" };
    let corner = |row: u32, col: u32| format!("${}{row_marker}{row}", column_letters(col));
    let first = corner(rect.row_first, rect.col_first);
    if (rect.row_first, rect.col_first) == (rect.row_last, rect.col_last) {
        first
    } else {
        format!("{first}:{}", corner(rect.row_last, rect.col_last))
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn files_store_the_table_and_the_row_of_a_reference() {
        for (typed, stored) in [
            ("[@Price]*2", "Sales[[#This Row],[Price]]*2"),
            ("Sales[@]", "Sales[#This Row]"),
            ("Other[@[a b]]", "Other[[#This Row],[a b]]"),
            (
                "SUM([@[a]:[b]],[@it'@s])",
                "SUM(Sales[[#This Row],[a]:[b]],Sales[[#This Row],[it'@s]])",
            ),
            ("SUM([Price],[[#All],[x]])", "SUM([Price],[[#All],[x]])"),
            ("[1]Data!A1&\"[@x]\"", "[1]Data!A1&\"[@x]\""),
        ] {
            assert_eq!(super::file_structured_references(typed, "Sales"), stored);
        }
    }

    use super::*;
    use crate::TableColumn;

    fn table() -> Table {
        let range = Rect {
            row_first: 2,
            row_last: 6,
            col_first: 2,
            col_last: 5,
        };
        let columns = ["Region", "Unit price", "a]b", "Net"]
            .into_iter()
            .zip(1..)
            .map(|(name, id)| TableColumn::new(id, name))
            .collect();
        Table {
            totals_row: true,
            ..Table::new(1, "Sales", range, columns)
        }
    }

    fn rewrite(change: &TableChange<'_>, text: &str) -> String {
        change.rewrite(text, &table(), Some((4, 5))).into_owned()
    }

    #[test]
    fn formulas_that_leave_their_table_name_it() {
        for (text, named) in [
            ("[@Net]*2", "Sales[@Net]*2"),
            (
                "SUM([Net])+[@[Unit price]]",
                "SUM(Sales[Net])+Sales[@[Unit price]]",
            ),
            ("Sales[@Net]+Other[Net]", "Sales[@Net]+Other[Net]"),
            ("\"[@Net]\"&[1]Data!A1", "\"[@Net]\"&[1]Data!A1"),
        ] {
            assert_eq!(with_own_table(text, "Sales"), named);
        }
    }

    #[test]
    fn a_new_table_name_replaces_only_the_name() {
        let change = TableChange::Renamed("Orders");
        for (before, after) in [
            (
                "SUM(sales[Net])/Sales[[#Totals],[Net]]",
                "SUM(Orders[Net])/Orders[[#Totals],[Net]]",
            ),
            ("ROWS(Sales)+[@Net]", "ROWS(Orders)+[@Net]"),
            (
                "Sales!A1+MySales[Net]&\"Sales[Net]\"",
                "Sales!A1+MySales[Net]&\"Sales[Net]\"",
            ),
            (
                "[1]!Sales[Net]+Sales(1)+Other[Sales]",
                "[1]!Sales[Net]+Sales(1)+Other[Sales]",
            ),
        ] {
            assert_eq!(rewrite(&change, before), after);
        }
    }

    #[test]
    fn new_column_names_are_escaped_and_bracketed_as_needed() {
        let change = TableChange::Columns(BTreeMap::from([
            ("net".to_string(), Some("Net [€]")),
            ("unit price".to_string(), Some("Price")),
        ]));
        for (before, after) in [
            ("[@Net]*2", "[@[Net '[€']]]*2"),
            ("Sales[Net]", "Sales[Net '[€']]"),
            ("Sales[@[Unit price]]", "Sales[@[Price]]"),
            (
                "Sales[[#This Row],[Unit price]:[Net]]",
                "Sales[[#This Row],[Price]:[Net '[€']]]",
            ),
            ("Other[Net]", "Other[Net]"),
        ] {
            assert_eq!(rewrite(&change, before), after);
        }
        // `[Net]` in a cell outside the table is not about it.
        assert_eq!(change.rewrite("[Net]", &table(), Some((9, 9))), "[Net]");
    }

    #[test]
    fn columns_that_are_gone_leave_an_error_or_the_rest_of_their_range() {
        let change = TableChange::Columns(BTreeMap::from([
            ("region".to_string(), None),
            ("net".to_string(), None),
        ]));
        for (before, after) in [
            ("SUM(Sales[Net])", "SUM(Sales[#REF!])"),
            ("Sales[[#This Row],[Net]]", "Sales[[#This Row],[#REF!]]"),
            ("Sales[[Region]:[Net]]", "Sales[[Unit price]:[a']b]]"),
            ("Sales[[Net]:[Region]]", "Sales[[a']b]:[Unit price]]"),
            ("Sales[Unit price]", "Sales[Unit price]"),
        ] {
            assert_eq!(rewrite(&change, before), after);
        }
    }

    #[test]
    fn references_to_a_table_that_is_none_any_more_name_its_cells() {
        let change = TableChange::Unlisted("It's");
        for (before, after) in [
            ("SUM(Sales[Net])", "SUM('It''s'!$E$3:$E$5)"),
            ("[@[Unit price]]*2", "'It''s'!$C4*2"),
            ("Sales[#All]", "'It''s'!$B$2:$E$6"),
            ("Sales[[#Headers],[Net]]", "'It''s'!$E$2"),
        ] {
            assert_eq!(rewrite(&change, before), after);
        }
        assert_eq!(
            rewrite(&TableChange::Deleted, "SUM(Sales[Net])"),
            "SUM(#REF!)"
        );
    }
}
