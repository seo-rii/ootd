use super::*;
use office_common::{StructuralAxis, StructuralShift};

const SPREADSHEET_NAMESPACE: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

/// The rows after `change`, and the dimension.
fn saved(rows: &str, change: impl FnOnce(&mut WorksheetData)) -> (String, String) {
    let xml = format!(
        r#"<worksheet xmlns="{SPREADSHEET_NAMESPACE}"><dimension ref="A1"/><sheetData>{rows}</sheetData></worksheet>"#
    );
    let part = "xl/worksheets/sheet1.xml";
    let parsed = parse_worksheet_cells(xml.as_bytes(), &[], SPREADSHEET_NAMESPACE, part).unwrap();
    let mut data = WorksheetData {
        cells: parsed.cells,
        formula_groups: parsed.formula_groups,
        source_xml: xml.into_bytes().into(),
        ..WorksheetData::default()
    };
    change(&mut data);
    let saved = rewrite_worksheet_xml(&data, None, SPREADSHEET_NAMESPACE).unwrap();
    let saved = String::from_utf8(saved).unwrap();
    parse_worksheet_cells(saved.as_bytes(), &[], SPREADSHEET_NAMESPACE, part).unwrap();
    let between = |start: &str, end: &str| {
        let rest = saved.split_once(start).unwrap().1;
        rest.split_once(end).unwrap().0.to_owned()
    };
    (
        between("<sheetData>", "</sheetData>"),
        between("<dimension ref=\"", "\""),
    )
}

fn put(key: (u32, u32), value: CellValue) -> impl FnOnce(&mut WorksheetData) {
    move |data| {
        let cell = CellData {
            value,
            formula: None,
            style_id: None,
        };
        data.cells.insert(key, cell);
        data.dirty_cells.insert(key);
    }
}

fn rows_shift(insert: bool, first: u32, count: u32, band: Option<(u32, u32)>) -> StructuralShift {
    StructuralShift {
        axis: StructuralAxis::Rows,
        first,
        count,
        insert,
        band,
        until: None,
        grows_from: None,
    }
}

/// Moves the cells as an edit does.
fn shift(data: &mut WorksheetData, shift: StructuralShift) {
    let cells = std::mem::take(&mut data.cells);
    for (key, cell) in cells {
        if let Some(place) = shift.shift_cell(key) {
            data.cells.insert(place, cell);
            if place != key {
                data.dirty_cells.insert(place);
            }
        }
        if shift.shift_cell(key) != Some(key) {
            data.dirty_cells.insert(key);
        }
    }
    data.structural_shifts.push(shift);
}

#[test]
fn only_the_changed_cell_of_a_changed_row_is_written_anew() {
    let rows = r#"<row r="1" spans="1:3" x="a&amp;'b"> <c r="A1" ph="1" ><v>1.50</v></c>
 <c r="C1"  s='7'/><extLst><ext uri="x"/></extLst></row><row  r="2"><c r="A2" t="n"><v>2.0</v></c></row>"#;
    let (cells, dimension) = saved(rows, put((1, 2), CellValue::Text(" a&b".to_owned())));
    assert_eq!(
        cells,
        r#"<row r="1" spans="1:3" x="a&amp;&apos;b"> <c r="A1" ph="1" ><v>1.50</v></c><c r="B1" t="inlineStr"><is><t xml:space="preserve"> a&amp;b</t></is></c>
 <c r="C1"  s='7'/><extLst><ext uri="x"/></extLst></row><row  r="2"><c r="A2" t="n"><v>2.0</v></c></row>"#
    );
    assert_eq!(dimension, "A1:C2");
}

#[test]
fn a_value_goes_where_the_old_one_was() {
    let rows = r#"<row r="1"><c r="A1" t="inlineStr" vm="3"><is><t>old</t></is><extLst/></c><c r="B1"><f>1</f><v>1</v><extLst/></c></row>"#;
    let (cells, _) = saved(rows, |data| {
        put((1, 1), CellValue::Number(5.0))(data);
        put((1, 2), CellValue::Bool(true))(data);
    });
    assert_eq!(
        cells,
        r#"<row r="1"><c r="A1" vm="3"><v>5</v><extLst/></c><c r="B1" t="b"><v>1</v><extLst/></c></row>"#
    );
}

#[test]
fn new_cells_and_rows_come_in_order_and_with_the_prefix_of_the_part() {
    let xml = format!(
        r#"<x:worksheet xmlns:x="{SPREADSHEET_NAMESPACE}"><x:sheetData><x:row r="2"><x:c r="B2"><x:v>1</x:v></x:c></x:row></x:sheetData></x:worksheet>"#
    );
    let mut data = WorksheetData {
        source_xml: xml.into_bytes().into(),
        ..WorksheetData::default()
    };
    for (key, value) in [((1, 1), 1.0), ((2, 1), 2.0), ((2, 2), 3.0), ((2, 3), 4.0)] {
        put(key, CellValue::Number(value))(&mut data);
    }
    let saved = rewrite_worksheet_xml(&data, None, SPREADSHEET_NAMESPACE).unwrap();
    assert_eq!(
        String::from_utf8(saved).unwrap(),
        format!(
            r#"<x:worksheet xmlns:x="{SPREADSHEET_NAMESPACE}"><x:dimension ref="A1:C2"/><x:sheetData><x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c></x:row><x:row r="2"><x:c r="A2"><x:v>2</x:v></x:c><x:c r="B2"><x:v>3</x:v></x:c><x:c r="C2"><x:v>4</x:v></x:c></x:row></x:sheetData></x:worksheet>"#
        )
    );
}

#[test]
fn what_a_row_has_besides_its_cells_moves_with_it() {
    let rows = r#"<row r="1"><c r="A1"><v>1</v></c></row><row r="2" ht="30"><c r="A2"><v>2</v></c><extLst><ext uri="two"/></extLst></row><row r="3" ht="40"><c r="A3"><v>3</v></c><extLst><ext uri="three"/></extLst></row>"#;
    let (inserted, _) = saved(rows, |data| shift(data, rows_shift(true, 2, 1, None)));
    assert_eq!(
        inserted,
        rows.replace("\"3\"", "\"4\"")
            .replace("\"A3\"", "\"A4\"")
            .replace("\"2\"", "\"3\"")
            .replace("\"A2\"", "\"A3\"")
    );
    let (deleted, dimension) = saved(rows, |data| shift(data, rows_shift(false, 2, 1, None)));
    assert_eq!(
        deleted,
        r#"<row r="1"><c r="A1"><v>1</v></c></row><row r="2" ht="40"><c r="A2"><v>3</v></c><extLst><ext uri="three"/></extLst></row>"#
    );
    assert_eq!(dimension, "A1:A2");
}

#[test]
fn cells_that_leave_their_row_leave_what_it_says_about_itself() {
    let rows = r#"<row r="1" spans="1:2"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row><row r="2" spans="1:2" ht="30"><c r="A2"><v>3</v></c><c r="B2" t="str"><v>x</v></c></row><row r="3" spans="1:2"/>"#;
    let (cells, dimension) = saved(rows, |data| {
        shift(data, rows_shift(true, 2, 2, Some((2, 2))));
    });
    assert_eq!(
        cells,
        r#"<row r="1" spans="1:2"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row><row r="2" ht="30"><c r="A2"><v>3</v></c></row><row r="4"><c r="B4" t="inlineStr"><is><t>x</t></is></c></row>"#
    );
    assert_eq!(dimension, "A1:B4");
}

#[test]
fn rows_out_of_order_and_empty_rows_keep_what_they_say() {
    let rows =
        r#"<row r="3"><c r="B3"/><c r="A3"><v>1</v></c></row><row r="1" ht="9"/><row r="2"/>"#;
    let (cells, dimension) = saved(rows, |_| {});
    assert_eq!(
        cells,
        r#"<row r="1" ht="9"/><row r="3"><c r="B3"/><c r="A3"><v>1</v></c></row>"#
    );
    assert_eq!(dimension, "A3:B3");
}
