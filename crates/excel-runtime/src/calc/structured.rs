//! Structured references: `Table1[Column]`, `[@Column]`, `Table1[[#Headers],[First]:[Last]]`.
//!
//! A formula's structured references are rewritten into the A1 references they name before the
//! formula is parsed, so every grammar and every reference-taking function reads them alike.

use super::*;
use std::borrow::Cow;

/// The tables of a workbook, read once per calculation cycle.
#[derive(Debug, Default)]
pub(super) struct TableIndex {
    tables: Vec<TableEntry>,
}

#[derive(Debug)]
struct TableEntry {
    sheet_id: SheetId,
    sheet_name: String,
    name: String,
    range: Rect,
    header_row: bool,
    totals_row: bool,
    filtered: bool,
    columns: Vec<String>,
}

/// Table and column names compare without case, and a column header's line breaks compare equal
/// however the table part or the formula spells them.
fn table_text_key(text: &str) -> String {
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

impl TableIndex {
    pub(super) fn new(state: &WorkbookState) -> Self {
        let mut tables = Vec::new();
        for (sheet_id, worksheet) in state.worksheet_data() {
            for owner in &worksheet.structural_owners.table_owners {
                let Some(sheet) = state
                    .worksheets()
                    .iter()
                    .find(|sheet| sheet.id == *sheet_id)
                else {
                    continue;
                };
                tables.push(TableEntry {
                    sheet_id: *sheet_id,
                    sheet_name: sheet.name.clone(),
                    name: table_text_key(&owner.name),
                    range: owner.range,
                    header_row: owner.header_row,
                    totals_row: owner.totals_row,
                    filtered: owner.filtered,
                    columns: owner
                        .column_names
                        .iter()
                        .map(|name| table_text_key(name))
                        .collect(),
                });
            }
        }
        Self { tables }
    }

    /// Whether an active table filter covers a row.
    pub(super) fn row_is_filtered(&self, sheet_id: SheetId, row: u32) -> bool {
        self.tables.iter().any(|table| {
            table.filtered
                && table.sheet_id == sheet_id
                && row >= table.range.row_first + u32::from(table.header_row)
                && row + u32::from(table.totals_row) <= table.range.row_last
        })
    }

    fn named(&self, name: &str) -> Option<&TableEntry> {
        let name = table_text_key(name);
        self.tables.iter().find(|table| table.name == name)
    }

    /// The table a cell is in, which `[Column]` without a table name refers to.
    fn containing(&self, sheet_id: SheetId, position: Option<(u32, u32)>) -> Option<&TableEntry> {
        let (row, col) = position?;
        self.tables.iter().find(|table| {
            table.sheet_id == sheet_id
                && (table.range.row_first..=table.range.row_last).contains(&row)
                && (table.range.col_first..=table.range.col_last).contains(&col)
        })
    }
}

/// The `#Item` and column parts of one structured reference.
#[derive(Debug, Default, PartialEq, Eq)]
struct TableSpecifier {
    all: bool,
    data: bool,
    headers: bool,
    totals: bool,
    this_row: bool,
    columns: Option<(String, String)>,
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

impl TableSpecifier {
    /// Reads the text between a structured reference's outer brackets.
    fn parse(inner: &str) -> Option<Self> {
        let mut specifier = Self::default();
        let mut text = inner.trim_matches([' ', '\n', '\r', '\t']);
        if let Some(rest) = text.strip_prefix('@') {
            specifier.this_row = true;
            text = rest.trim_start();
            if text.is_empty() {
                return Some(specifier);
            }
        }
        if !text.starts_with('[') {
            if text.is_empty() {
                specifier.data = true;
            } else if !specifier.apply_item(text) {
                // A lone column name keeps its own spaces: `Table1[ Price]`.
                let name = if specifier.this_row { text } else { inner };
                let name = unescape_column_name(name);
                specifier.columns = Some((name.clone(), name));
            }
            return Some(specifier);
        }
        loop {
            let end = bracket_end(text, 0)?;
            let part = &text[1..end - 1];
            text = text[end..].trim_start();
            if !specifier.apply_item(part.trim()) {
                if specifier.columns.is_some() {
                    return None;
                }
                let first = unescape_column_name(part);
                let mut last = first.clone();
                if let Some(rest) = text.strip_prefix(':') {
                    let rest = rest.trim_start();
                    if !rest.starts_with('[') {
                        return None;
                    }
                    let end = bracket_end(rest, 0)?;
                    last = unescape_column_name(&rest[1..end - 1]);
                    text = rest[end..].trim_start();
                }
                specifier.columns = Some((first, last));
            }
            if text.is_empty() {
                return Some(specifier);
            }
            // The list separator is `,` in files and may be `;` in locale-specific text.
            text = text.strip_prefix([',', ';'])?.trim_start();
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

    /// The cells the specifier names in `table`.
    fn resolve(
        &self,
        table: &TableEntry,
        sheet_id: SheetId,
        position: Option<(u32, u32)>,
    ) -> Result<Rect, &'static str> {
        const REF: &str = "#REF!";
        let range = table.range;
        let (col_first, col_last) = match &self.columns {
            None => (range.col_first, range.col_last),
            Some((first, last)) => {
                let column = |name: &str| {
                    let key = table_text_key(name);
                    table
                        .columns
                        .iter()
                        .position(|column| *column == key)
                        .and_then(|index| u32::try_from(index).ok())
                        .map(|index| range.col_first + index)
                        .filter(|col| *col <= range.col_last)
                        .ok_or(REF)
                };
                let (first, last) = (column(first)?, column(last)?);
                (first.min(last), first.max(last))
            }
        };
        let data_first = range.row_first + u32::from(table.header_row);
        let data_last = range
            .row_last
            .checked_sub(u32::from(table.totals_row))
            .filter(|last| *last >= data_first)
            .ok_or(REF)?;
        let (row_first, row_last) = if self.this_row {
            let row = position
                .filter(|(row, _)| {
                    table.sheet_id == sheet_id && (data_first..=data_last).contains(row)
                })
                .ok_or("#VALUE!")?
                .0;
            (row, row)
        } else if self.all {
            (range.row_first, range.row_last)
        } else {
            let data = self.data || !(self.headers || self.totals);
            let mut rows = Vec::new();
            if self.headers {
                rows.extend(
                    table
                        .header_row
                        .then_some((range.row_first, range.row_first)),
                );
            }
            if data {
                rows.push((data_first, data_last));
            }
            if self.totals {
                rows.extend(table.totals_row.then_some((range.row_last, range.row_last)));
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

/// One structured reference found in a formula: its end and the cells, or the error it reads as.
struct FoundReference<'a> {
    end: usize,
    table: &'a TableEntry,
    rect: Result<Rect, &'static str>,
}

/// Reads the structured reference that starts at `start`, if there is one.
fn structured_reference_at<'a>(
    text: &str,
    start: usize,
    tables: &'a TableIndex,
    sheet_id: SheetId,
    position: Option<(u32, u32)>,
) -> Option<FoundReference<'a>> {
    let name_end = start
        + text[start..]
            .find(|ch| !is_table_name_char(ch))
            .unwrap_or(text.len() - start);
    let name = &text[start..name_end];
    if !text[name_end..].starts_with('[') {
        // A table name alone names the table's data rows.
        if name.is_empty() || text[name_end..].trim_start().starts_with(['(', '!', '[']) {
            return None;
        }
        let table = tables.named(name)?;
        return Some(FoundReference {
            end: name_end,
            table,
            rect: TableSpecifier::default().resolve(table, sheet_id, position),
        });
    }
    let end = bracket_end(text, name_end)?;
    // `[Book.xlsx]Sheet1!A1` and `[1]!Name` are external references.
    if name.is_empty()
        && text[end..].starts_with(|ch: char| ch == '!' || is_table_name_char(ch) || ch == '\'')
    {
        return None;
    }
    let table = if name.is_empty() {
        tables.containing(sheet_id, position)?
    } else {
        tables.named(name)?
    };
    let specifier = TableSpecifier::parse(&text[name_end + 1..end - 1])?;
    Some(FoundReference {
        end,
        table,
        rect: specifier.resolve(table, sheet_id, position),
    })
}

fn push_reference(output: &mut String, table: &TableEntry, rect: Rect, sheet_id: SheetId) {
    if table.sheet_id != sheet_id {
        output.push('\'');
        output.push_str(&table.sheet_name.replace('\'', "''"));
        output.push_str("'!");
    }
    output.push_str(&format_cell_address(
        rect.row_first,
        rect.col_first,
        true,
        true,
    ));
    if (rect.row_first, rect.col_first) != (rect.row_last, rect.col_last) {
        output.push(':');
        output.push_str(&format_cell_address(
            rect.row_last,
            rect.col_last,
            true,
            true,
        ));
    }
}

/// Rewrites the structured references of a formula on `sheet_id` into A1 references.
pub(super) fn resolve_structured_references<'t>(
    text: &'t str,
    tables: &TableIndex,
    sheet_id: SheetId,
    position: Option<(u32, u32)>,
) -> Cow<'t, str> {
    if tables.tables.is_empty() {
        return Cow::Borrowed(text);
    }
    let mut output = String::new();
    let mut copied = 0usize;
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
            !is_table_name_char(previous) && !matches!(previous, '!' | '$' | '#')
        });
        if (ch == '[' || is_table_name_start(ch)) && at_boundary {
            if let Some(found) = structured_reference_at(text, index, tables, sheet_id, position) {
                output.push_str(&text[copied..index]);
                index = found.end;
                let mut rect = found.rect;
                // `Table1[[#Headers],[x]]:Table1[[#This Row],[x]]` spans both references.
                while let (Ok(first), Some(rest)) = (rect, text[index..].strip_prefix(':')) {
                    let next = text.len() - rest.len();
                    let Some(last) =
                        structured_reference_at(text, next, tables, sheet_id, position)
                    else {
                        break;
                    };
                    index = last.end;
                    rect = last.rect.and_then(|last_rect| {
                        if last.table.sheet_id != found.table.sheet_id {
                            return Err("#REF!");
                        }
                        Ok(Rect {
                            row_first: first.row_first.min(last_rect.row_first),
                            row_last: first.row_last.max(last_rect.row_last),
                            col_first: first.col_first.min(last_rect.col_first),
                            col_last: first.col_last.max(last_rect.col_last),
                        })
                    });
                }
                match rect {
                    Ok(rect) => push_reference(&mut output, found.table, rect, sheet_id),
                    Err(error) => output.push_str(error),
                }
                copied = index;
                previous = Some(']');
                continue;
            }
            // Step over the whole name or bracketed text, so that nothing inside it matches.
            let end = if ch == '[' {
                bracket_end(text, index).unwrap_or(text.len())
            } else {
                index
                    + text[index..]
                        .find(|ch| !is_table_name_char(ch))
                        .unwrap_or(text.len() - index)
            };
            previous = text[..end].chars().next_back();
            index = end;
            continue;
        }
        previous = Some(ch);
        index += ch.len_utf8();
    }
    if copied == 0 && output.is_empty() {
        return Cow::Borrowed(text);
    }
    output.push_str(&text[copied..]);
    Cow::Owned(output)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn index() -> TableIndex {
        let table =
            |sheet: u64, name: &str, range: Rect, totals_row: bool, columns: &[&str]| TableEntry {
                sheet_id: SheetId(sheet),
                sheet_name: format!("Sheet {sheet}"),
                name: table_text_key(name),
                range,
                header_row: true,
                totals_row,
                filtered: false,
                columns: columns.iter().map(|name| table_text_key(name)).collect(),
            };
        TableIndex {
            tables: vec![
                table(
                    1,
                    "Sales",
                    Rect {
                        row_first: 2,
                        row_last: 6,
                        col_first: 2,
                        col_last: 5,
                    },
                    true,
                    &["Region", "Unit Price", "a]b", "Line_x000a_Break"],
                ),
                table(
                    2,
                    "Other",
                    Rect {
                        row_first: 1,
                        row_last: 3,
                        col_first: 1,
                        col_last: 2,
                    },
                    false,
                    &["Key", "Value"],
                ),
            ],
        }
    }

    #[test]
    fn structured_references_become_the_cells_they_name() {
        let index = index();
        let cases = [
            ("SUM(Sales[Unit Price])", "SUM($C$3:$C$5)"),
            ("SUM(sales[UNIT PRICE])", "SUM($C$3:$C$5)"),
            ("ROWS(Sales)", "ROWS($B$3:$E$5)"),
            ("Sales[]", "$B$3:$E$5"),
            ("Sales[#All]", "$B$2:$E$6"),
            ("Sales[[#All],[Region]]", "$B$2:$B$6"),
            ("Sales[[#Headers],[Region]]", "$B$2"),
            ("Sales[[#Totals],[Unit Price]]", "$C$6"),
            ("Sales[[#Headers],[#Data],[Region]]", "$B$2:$B$5"),
            ("Sales[[#Data],[#Totals],[Region]]", "$B$3:$B$6"),
            ("Sales[[Region]:[a']b]]", "$B$3:$D$5"),
            ("Sales[[#This Row],[Unit Price]]*2", "$C$4*2"),
            ("Sales[@[Unit Price]]", "$C$4"),
            ("Sales[@Region]&\"Sales[Region]\"", "$B$4&\"Sales[Region]\""),
            ("[@Region]", "$B$4"),
            ("[Unit Price]", "$C$3:$C$5"),
            ("Sales[@]", "$B$4:$E$4"),
            ("Sales[a']b]", "$D$3:$D$5"),
            ("Sales[Line\nBreak]", "$E$3:$E$5"),
            (
                "SUM(Sales[[#Headers],[Region]]:Sales[[#This Row],[Region]])",
                "SUM($B$2:$B$4)",
            ),
            ("SUM(Sales[[#Headers],[Region]]:B4)", "SUM($B$2:B4)"),
            ("SUM( Sales[ [#All], [Region] ] )", "SUM( $B$2:$B$6 )"),
            ("Other[Value]", "'Sheet 2'!$B$2:$B$3"),
            ("Sales[Missing]", "#REF!"),
            ("Other[[#Totals],[Key]]", "#REF!"),
            ("Other[@Key]", "#VALUE!"),
        ];
        for (formula, expected) in cases {
            assert_eq!(
                resolve_structured_references(formula, &index, SheetId(1), Some((4, 3))),
                expected,
                "{formula}"
            );
        }
    }

    #[test]
    fn text_that_only_looks_like_a_structured_reference_is_kept() {
        let index = index();
        for formula in [
            "[1]Sheet1!A1+Sales!A1",
            "[1]!Sales[Region]",
            "'Sales'!A1",
            "\"Sales\"",
            "Sales(1)",
            "MySales+Sales.x+Sales2",
            "Unknown[Region]",
        ] {
            assert_eq!(
                resolve_structured_references(formula, &index, SheetId(1), Some((9, 9))),
                formula,
                "{formula}"
            );
        }
    }
}
