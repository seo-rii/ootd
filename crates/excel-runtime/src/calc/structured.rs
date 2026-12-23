//! Structured references: `Table1[Column]`, `[@Column]`, `Table1[[#Headers],[First]:[Last]]`.
//!
//! A formula's structured references are rewritten into the A1 references they name before the
//! formula is parsed, so every grammar and every reference-taking function reads them alike.

use super::*;
use excel_model::{StructuredReference, TableArea, structured_references, table_text_key};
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
    area: TableArea,
    filtered: bool,
    columns: Vec<String>,
}

impl TableIndex {
    pub(super) fn new(state: &WorkbookState) -> Self {
        let tables = state.tables().filter_map(|(sheet_id, table)| {
            let sheet = state
                .worksheets()
                .iter()
                .find(|sheet| sheet.id == sheet_id)?;
            Some(TableEntry {
                sheet_id,
                sheet_name: sheet.name.clone(),
                name: table_text_key(&table.name),
                area: table.area(),
                filtered: table.is_filtered(),
                columns: table
                    .columns
                    .iter()
                    .map(|column| table_text_key(&column.name))
                    .collect(),
            })
        });
        Self {
            tables: tables.collect(),
        }
    }

    /// Whether an active table filter covers a row.
    pub(super) fn row_is_filtered(&self, sheet_id: SheetId, row: u32) -> bool {
        self.tables.iter().any(|table| {
            table.filtered
                && table.sheet_id == sheet_id
                && table
                    .area
                    .data_rows()
                    .is_some_and(|(first, last)| (first..=last).contains(&row))
        })
    }

    fn named(&self, name: &str) -> Option<&TableEntry> {
        let name = table_text_key(name);
        self.tables.iter().find(|table| table.name == name)
    }

    /// The table a cell is in, which `[Column]` without a table name refers to.
    fn containing(&self, sheet_id: SheetId, position: Option<(u32, u32)>) -> Option<&TableEntry> {
        let (row, col) = position?;
        self.tables
            .iter()
            .find(|table| table.sheet_id == sheet_id && table.area.range.contains(row, col))
    }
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
    let resolve = |reference: &StructuredReference<'_>| {
        let table = if reference.table.is_empty() {
            tables.containing(sheet_id, position)?
        } else {
            tables.named(reference.table)?
        };
        let column = |name: &str| {
            let key = table_text_key(name);
            table.columns.iter().position(|column| *column == key)
        };
        let row = position
            .filter(|_| table.sheet_id == sheet_id)
            .map(|(row, _)| row);
        Some((table, reference.specifier.resolve(table.area, column, row)))
    };
    let references = structured_references(text, |name| tables.named(name).is_some());
    let mut references = references.iter().peekable();
    let mut output = String::new();
    let mut copied = 0usize;
    while let Some(reference) = references.next() {
        let Some((table, mut rect)) = resolve(reference) else {
            continue;
        };
        output.push_str(&text[copied..reference.span.start]);
        copied = reference.span.end;
        // `Table1[[#Headers],[x]]:Table1[[#This Row],[x]]` spans both references.
        while let (Ok(first), Some(next)) = (rect, references.peek()) {
            if text.get(copied..next.span.start) != Some(":") {
                break;
            }
            let Some((last_table, last)) = resolve(next) else {
                break;
            };
            copied = next.span.end;
            references.next();
            rect = last.and_then(|last| {
                if last_table.sheet_id != table.sheet_id {
                    return Err("#REF!");
                }
                Ok(Rect {
                    row_first: first.row_first.min(last.row_first),
                    row_last: first.row_last.max(last.row_last),
                    col_first: first.col_first.min(last.col_first),
                    col_last: first.col_last.max(last.col_last),
                })
            });
        }
        match rect {
            Ok(rect) => push_reference(&mut output, table, rect, sheet_id),
            Err(error) => output.push_str(error),
        }
    }
    if copied == 0 {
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
                area: TableArea {
                    range,
                    header_row: true,
                    totals_row,
                },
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
