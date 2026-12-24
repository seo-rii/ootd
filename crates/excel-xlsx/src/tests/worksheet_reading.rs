use super::*;
use crate::worksheet::ParsedWorksheetCells;

const SPREADSHEET_NAMESPACE: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

fn read(columns: &str, rows: &str) -> office_common::OmResult<ParsedWorksheetCells> {
    let xml = format!(
        r#"<worksheet xmlns="{SPREADSHEET_NAMESPACE}">{columns}<sheetData>{rows}</sheetData></worksheet>"#
    );
    parse_worksheet_cells(
        xml.as_bytes(),
        &[],
        SPREADSHEET_NAMESPACE,
        "xl/worksheets/sheet1.xml",
    )
}

fn message(rows: &str) -> String {
    read("", rows).expect_err(rows).message
}

#[test]
fn cells_in_any_order_are_read_and_come_once() {
    let parsed = read(
        "",
        r#"<row r="2"><c r="C2"><v>3</v></c><c r="A2"><v>1</v></c><c r="B2"/></row><row r="1"><c r="B1"><v>7</v></c></row>"#,
    )
    .unwrap();
    let values = parsed
        .cells
        .iter()
        .map(|(&key, cell)| (key, cell.value.clone()));
    assert_eq!(
        values.collect::<Vec<_>>(),
        [
            ((1, 2), CellValue::Number(7.0)),
            ((2, 1), CellValue::Number(1.0)),
            ((2, 3), CellValue::Number(3.0)),
        ]
    );

    for rows in [
        // The first one was in order, and the first one was not.
        r#"<row r="1"><c r="A1"/><c r="C1"/><c r="A1"/></row>"#,
        r#"<row r="1"><c r="C1"/><c r="A1"/><c r="A1"/></row>"#,
        r#"<row r="2"><c r="C2"/></row><row r="1"><c r="C1"/><c r="C1"/></row>"#,
    ] {
        let message = message(rows);
        assert!(
            message.contains("duplicate worksheet cell coordinate"),
            "{message}"
        );
    }
}

#[test]
fn empty_cells_have_the_style_of_their_row_or_column_taken_from_them() {
    let parsed = read(
        r#"<cols><col min="2" max="3" width="9" style="4"/></cols>"#,
        r#"<row r="1"><c r="A1"/><c r="B1"/><c r="D1"/></row><row r="2" s="5" customFormat="1"><c r="A2"/></row>"#,
    )
    .unwrap();
    // Only where the row or the column has a style does a cell without one say something.
    let styles = parsed.cells.iter().map(|(&key, cell)| (key, cell.style_id));
    assert_eq!(
        styles.collect::<Vec<_>>(),
        [((1, 2), Some(StyleId(0))), ((2, 1), Some(StyleId(0)))]
    );
}

#[test]
fn array_formulas_that_share_cells_are_refused() {
    let array = |cell: &str, range: &str| {
        format!(r#"<c r="{cell}"><f t="array" ref="{range}">1</f><v>1</v></c>"#)
    };
    let row = |first: &str, second: &str| format!(r#"<row r="1">{first}{second}</row>"#);
    let apart = row(&array("A1", "A1:B3"), &array("C1", "C1:C3"));
    assert_eq!(read("", &apart).unwrap().formula_groups.len(), 2);
    let message = message(&row(&array("A1", "A1:B3"), &array("B1", "B1:B1")));
    assert!(message.contains("overlapping formula group"), "{message}");
}

#[test]
fn rows_and_the_elements_around_them_are_read_with_the_cells() {
    let xml = format!(
        r#"<worksheet xmlns="{SPREADSHEET_NAMESPACE}"><sheetFormatPr defaultRowHeight="20" zeroHeight="1"/><cols><col min="1" max="2" width="12.5" customWidth="1"/></cols><sheetData><row r="1" ht="30" customHeight="1"><c r="A1"><v>1</v></c></row><row r="2" hidden="1"/><row r="3"><c r="A3"><v>1</v></c><extLst><ext uri="x"><y/></ext></extLst></row><row r="4"><c r="A4"><v>1</v></c></row></sheetData><mergeCells><mergeCell ref="A1:B1"/></mergeCells></worksheet>"#
    );
    let parsed = parse_worksheet_cells(
        xml.as_bytes(),
        &[],
        SPREADSHEET_NAMESPACE,
        "xl/worksheets/sheet1.xml",
    )
    .unwrap();
    let owners = &parsed.structural_owners;
    assert_eq!(owners.sheet_format.row_height, Some(20.0));
    assert_eq!(owners.row_layouts[&1].height, Some(30.0));
    assert!(owners.row_layouts[&2].hidden);
    // A row that says nothing about itself differs from the hidden rest of the sheet.
    assert!(!owners.row_layouts[&4].hidden);
    let rows = owners
        .row_metadata_ranges
        .iter()
        .map(|range| range.row_first);
    assert_eq!(rows.collect::<Vec<_>>(), [1, 2, 3]);
    assert_eq!(owners.column_layouts[0].1.width, Some(12.5));
    assert_eq!(
        owners.merged_ranges,
        [Rect {
            row_first: 1,
            row_last: 1,
            col_first: 1,
            col_last: 2
        }]
    );
}
