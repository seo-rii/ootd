//! References and names of worksheets that are deleted, copied, and moved.

use super::moved_references::{book_of, formulas, package_of, part_text, relationships};
use super::structural_edits::{Book, MAIN, assert_contains};
use super::*;

const DRAWING_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
const CONTROL_TYPE: &str = "application/vnd.ms-excel.controlproperties+xml";
const TABLE_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";

fn t(text: &str) -> OmValue {
    OmValue::Text(text.to_string())
}

fn table(id: u32, name: &str) -> String {
    format!(
        r#"<table xmlns="{MAIN}" id="{id}" name="{name}" displayName="{name}" ref="A1:B3"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Total"><calculatedColumnFormula>{name}[[#This Row],[Item]]*Data!$A$2</calculatedColumnFormula></tableColumn></tableColumns></table>"#
    )
}

const TABLE_CELLS: &str = r#"<row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c><c r="B1" t="inlineStr"><is><t>Total</t></is></c></row><row r="2"><c r="A2"><v>3</v></c></row><row r="3"><c r="A3"><v>4</v></c></row>"#;

impl Book {
    fn delete_sheet(&mut self, name: &str) {
        let application = self.runtime.root_application();
        let quiet = OmValue::Bool(false);
        self.runtime
            .dispatch_set(application, "DisplayAlerts", quiet, &[])
            .expect("DisplayAlerts");
        let sheet = self.worksheet(name);
        let deleted = self.runtime.dispatch_invoke(sheet, "Delete", &[]);
        assert_eq!(deleted.expect("delete worksheet"), OmValue::Bool(true));
    }

    /// The names of the workbook in its file.
    fn saved_names(&self) -> Vec<String> {
        let workbook = part_text(&self.save(), "xl/workbook.xml");
        let names = workbook.split("<definedName ").skip(1);
        names
            .map(|name| {
                name.split("</definedName>")
                    .next()
                    .unwrap_or(name)
                    .to_string()
            })
            .collect()
    }
}

#[test]
fn references_to_a_deleted_worksheet_are_errors() {
    let content = formulas(
        "A",
        &[
            "Data!A1*2",
            "SUM(Data!A1:B2,Sheet1!B1)",
            "SUM(Sheet1:Data!B1)",
            "Data!Local+Whole+1",
            "INDIRECT(\"Data!A1\")",
            "'data'!A:A 'data'!1:1",
        ],
    );
    let names = r#"<definedName name="Local" localSheetId="1">Data!$A$1</definedName><definedName name="Whole">Data!$A$1:$B$2</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Sheet1!$A$1</definedName>"#;
    let mut book = book_of(&content, "<sheetData/>", names);
    book.delete_sheet("Data");
    let expected = [
        "=#REF!*2",
        "=SUM(#REF!,Sheet1!B1)",
        "=SUM(Sheet1!B1)",
        "=#REF!+Whole+1",
        "=INDIRECT(\"Data!A1\")",
        "=#REF! #REF!",
    ];
    assert_eq!(book.column("Sheet1", "A", 6), expected);
    assert_eq!(
        book.saved_names(),
        [
            r##"name="Whole">#REF!"##,
            r#"name="_xlnm.Print_Area" localSheetId="0">Sheet1!$A$1"#
        ]
    );

    let mut book = Book::open(book.save().to_bytes().expect("bytes"));
    assert_eq!(book.column("Sheet1", "A", 6), expected);
    book.calculate();
    for address in ["A1", "A2", "A4", "A5"] {
        let error = book.value(address);
        assert!(matches!(error, OmValue::Error(_)), "{address}: {error:?}");
    }
}

#[test]
fn a_deleted_worksheet_at_the_end_of_a_range_of_worksheets_gives_its_place_to_the_next() {
    let content = formulas("A", &["SUM(Data:Last!B1)", "SUM(Sheet1:Last!B1)"]);
    let mut book = book_of(&content, "<sheetData/>", "");
    let after = OmValue::Object(book.worksheet("Data"));
    let sheets = book
        .runtime
        .dispatch_get(book.workbook.0, "Worksheets", &[]);
    let sheets = expect_object_handle(sheets.expect("Worksheets"));
    for name in ["Middle", "Last"] {
        let after = match name {
            "Middle" => after.clone(),
            _ => OmValue::Object(book.worksheet("Middle")),
        };
        let added = book
            .runtime
            .dispatch_invoke(sheets, "Add", &[OmValue::Missing, after]);
        let added = expect_object_handle(added.expect("add worksheet"));
        book.runtime
            .dispatch_set(added, "Name", t(name), &[])
            .expect("Name");
    }
    book.delete_sheet("Data");
    assert_eq!(
        book.column("Sheet1", "A", 2),
        ["=SUM(Middle:Last!B1)", "=SUM(Sheet1:Last!B1)"]
    );
    book.delete_sheet("Last");
    assert_eq!(
        book.column("Sheet1", "A", 2),
        ["=SUM(Middle!B1)", "=SUM(Sheet1:Middle!B1)"]
    );
    book.delete_sheet("Middle");
    assert_eq!(
        book.column("Sheet1", "A", 2),
        ["=SUM(#REF!)", "=SUM(Sheet1!B1)"]
    );
    book.save();
}

#[test]
fn rules_tables_and_preserved_parts_lose_a_deleted_worksheet() {
    let sheet = format!(
        r#"<sheetData>{TABLE_CELLS}</sheetData><conditionalFormatting sqref="D1"><cfRule type="expression" priority="1"><formula>Data!$A$1&gt;1</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="E1"><formula1>Data!$A$1:$A$3</formula1></dataValidation></dataValidations><drawing r:id="rId2"/><tableParts count="1"><tablePart r:id="rId1"/></tableParts>"#
    );
    let drawing = r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/><xdr:sp macro="" textlink="Data!$A$2"><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"#;
    let office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let rels = relationships("table", "../tables/table1.xml").replace(
        "</Relationships>",
        &format!(
            r#"<Relationship Id="rId2" Type="{office}/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId3" Type="{office}/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/></Relationships>"#
        ),
    );
    let control = r#"<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="CheckBox" fmlaLink="Data!$A$2"/>"#;
    let table = table(1, "Table1");
    let package = package_of(
        &sheet,
        "<sheetData/>",
        "",
        &[
            ("xl/worksheets/_rels/sheet1.xml.rels", "", &rels),
            ("xl/tables/table1.xml", TABLE_TYPE, &table),
            ("xl/drawings/drawing1.xml", DRAWING_TYPE, drawing),
            ("xl/ctrlProps/ctrlProp1.xml", CONTROL_TYPE, control),
        ],
    );
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    book.delete_sheet("Data");
    let package = book.save();
    assert_contains(
        &part_text(&package, "xl/worksheets/sheet1.xml"),
        &[
            "<formula>#REF!&gt;1</formula>",
            "<formula1>#REF!</formula1>",
        ],
        &["Data!"],
    );
    for (part, expected) in [
        ("xl/tables/table1.xml", "*#REF!</calculatedColumnFormula>"),
        ("xl/drawings/drawing1.xml", r##"textlink="#REF!""##),
        ("xl/ctrlProps/ctrlProp1.xml", r##"fmlaLink="#REF!""##),
    ] {
        assert_contains(&part_text(&package, part), &[expected], &["Data!"]);
    }
}

#[test]
fn references_to_the_table_of_a_deleted_worksheet_are_errors() {
    let first = formulas(
        "A",
        &["SUM(Table1[Item])", "Table1[[#Headers],[Item]]&amp;\"x\""],
    );
    let second = format!(
        r#"<sheetData>{TABLE_CELLS}</sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts>"#
    );
    let rels = relationships("table", "../tables/table1.xml");
    let table = table(1, "Table1");
    let package = package_of(
        &first,
        &second,
        r#"<definedName name="Items">Table1[Item]</definedName>"#,
        &[
            ("xl/worksheets/_rels/sheet2.xml.rels", "", &rels),
            ("xl/tables/table1.xml", TABLE_TYPE, &table),
        ],
    );
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    book.delete_sheet("Data");
    assert_eq!(
        book.column("Sheet1", "A", 2),
        ["=SUM(#REF!)", "=#REF!&\"x\""]
    );
    assert_eq!(book.refers_to("Items"), "=#REF!");
    let package = book.save();
    let parts = package.parts().iter().map(|part| part.name.as_str());
    let left = parts.filter(|name| name.contains("tables") || name.contains("sheet2"));
    assert_eq!(left.collect::<Vec<_>>(), Vec::<&str>::new());
    let types = part_text(&package, "[Content_Types].xml");
    assert_contains(&types, &[], &["table1", "sheet2"]);
}

#[test]
fn a_new_worksheet_with_the_name_of_a_deleted_one_is_another() {
    let mut book = book_of(&formulas("A", &["Data!A1"]), "<sheetData/>", "");
    book.delete_sheet("Data");
    let sheets = book
        .runtime
        .dispatch_get(book.workbook.0, "Worksheets", &[]);
    let sheets = expect_object_handle(sheets.expect("Worksheets"));
    let added = book.runtime.dispatch_invoke(sheets, "Add", &[]);
    let added = expect_object_handle(added.expect("add worksheet"));
    book.runtime
        .dispatch_set(added, "Name", t("Data"), &[])
        .expect("Name");
    book.set_formula_of("Sheet1", "B1", "=Data!A1");
    book.rename("Data", "Other");
    assert_eq!(book.formula("Sheet1", "A1"), "=#REF!");
    assert_eq!(book.formula("Sheet1", "B1"), "=Other!A1");
}

#[test]
fn a_chart_loses_a_deleted_worksheet() {
    let mut book = Book::open(synthetic_workbook_with_embedded_chart_bytes());
    let sheet = book.worksheet("Sheet1");
    book.runtime
        .dispatch_invoke(sheet, "Copy", &[OmValue::Object(sheet)])
        .expect("copy worksheet");
    book.delete_sheet("Sheet1");
    let package = book.save();
    let charts = package
        .parts()
        .iter()
        .filter(|part| part.name.contains("/charts/chart"));
    let charts = charts.map(|part| part.name.clone()).collect::<Vec<_>>();
    assert_eq!(charts, ["xl/charts/chart1.xml"]);
    let chart = part_text(&package, &charts[0]);
    assert_contains(&chart, &["<c:f>#REF!</c:f>"], &["Sheet1!"]);
}

impl Book {
    fn set_formula_of(&mut self, sheet: &str, address: &str, formula: &str) {
        let cell = self.cells(sheet, address);
        self.runtime
            .dispatch_set(cell, "Formula", t(formula), &[])
            .expect("Formula");
    }
}

#[test]
fn names_of_worksheets_stay_theirs_when_the_order_changes() {
    let names = r#"<definedName name="First" localSheetId="0">1</definedName><definedName name="Second" localSheetId="1">2</definedName>"#;
    let mut book = book_of("<sheetData/>", "<sheetData/>", names);
    let (first, second) = (
        r#"name="First" localSheetId="1">1"#,
        r#"name="Second" localSheetId="0">2"#,
    );
    let sheet = OmValue::Object(book.worksheet("Sheet1"));
    let data = book.worksheet("Data");
    book.runtime
        .dispatch_invoke(data, "Move", &[sheet])
        .expect("move worksheet");
    assert_eq!(book.saved_names(), [first, second]);
    let sheets = book
        .runtime
        .dispatch_get(book.workbook.0, "Worksheets", &[]);
    let sheets = expect_object_handle(sheets.expect("Worksheets"));
    book.runtime
        .dispatch_invoke(sheets, "Add", &[OmValue::Object(data)])
        .expect("add worksheet");
    assert_eq!(
        book.saved_names(),
        [
            first.replace("\"1\"", "\"2\""),
            second.replace("\"0\"", "\"1\"")
        ]
    );
    book.delete_sheet("Data");
    assert_eq!(book.saved_names(), [first]);
}
