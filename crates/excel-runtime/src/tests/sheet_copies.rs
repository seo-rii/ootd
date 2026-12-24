//! References and names of worksheets that are deleted, copied, and moved.

use super::moved_references::{book_of, formulas, package_of, part_text, relationships};
use super::structural_edits::{Book, MAIN, assert_contains};
use super::*;

const DRAWING_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
const CONTROL_TYPE: &str = "application/vnd.ms-excel.controlproperties+xml";
const CHART: &str = "xl/charts/chart1.xml";
const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SHEET_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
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
    pub(super) fn delete_sheet(&mut self, name: &str) {
        let application = self.runtime.root_application();
        let quiet = OmValue::Bool(false);
        self.runtime
            .dispatch_set(application, "DisplayAlerts", quiet, &[])
            .expect("DisplayAlerts");
        let sheet = self.worksheet(name);
        let deleted = self.runtime.dispatch_invoke(sheet, "Delete", &[]);
        assert_eq!(deleted.expect("delete worksheet"), OmValue::Bool(true));
    }

    pub(super) fn copy_sheet(&mut self, name: &str, before: &str) {
        let before = OmValue::Object(self.worksheet(before));
        let sheet = self.worksheet(name);
        self.runtime
            .dispatch_invoke(sheet, "Copy", &[before])
            .expect("copy worksheet");
    }

    fn sheet_names(&mut self) -> Vec<String> {
        let state = &self
            .runtime
            .runtime_workbook(self.workbook)
            .expect("workbook");
        let sheets = state.loaded.state.worksheets().iter();
        sheets.map(|sheet| sheet.name.clone()).collect()
    }

    fn sorted_names(&self) -> Vec<String> {
        let mut names = self.saved_names();
        names.sort();
        names
    }

    fn insert_row(&mut self, sheet: &str) {
        let row = self.cells(sheet, "A1:XFD1");
        self.runtime
            .dispatch_invoke(row, "Insert", &[])
            .expect("insert row");
    }

    pub(super) fn reopen(&self) -> Self {
        Self::open(self.save().to_bytes().expect("bytes"))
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
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_with_embedded_chart_bytes())
        .expect("chart package");
    let chart = part_text(&package, CHART).replace("Sheet1!", "Data!");
    let workbook = part_text(&package, "xl/workbook.xml").replace(
        "</sheets>",
        r#"<sheet name="Data" sheetId="2" r:id="rId20"/></sheets>"#,
    );
    let rels = part_text(&package, "xl/_rels/workbook.xml.rels").replace(
        "</Relationships>",
        &format!(
            r#"<Relationship Id="rId20" Type="{OFFICE}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#
        ),
    );
    for (part, content) in [
        (CHART, chart),
        ("xl/workbook.xml", workbook),
        ("xl/_rels/workbook.xml.rels", rels),
    ] {
        let replaced = package.replace_part_bytes(part, content.into_bytes());
        replaced.expect("replace part");
    }
    package
        .add_part(OpcPart {
            name: "xl/worksheets/sheet2.xml".to_string(),
            content_type: None,
            compression: Default::default(),
            bytes: format!(r#"<worksheet xmlns="{MAIN}"><sheetData/></worksheet>"#)
                .into_bytes()
                .into(),
        })
        .expect("add worksheet");
    let types = part_text(&package, "[Content_Types].xml").replace(
        "</Types>",
        &format!(
            r#"<Override PartName="/xl/worksheets/sheet2.xml" ContentType="{SHEET_TYPE}"/></Types>"#
        ),
    );
    package
        .replace_part_bytes("[Content_Types].xml", types.into_bytes())
        .expect("content types");
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    book.delete_sheet("Data");
    let chart = part_text(&book.save(), CHART);
    assert_contains(&chart, &["<c:f>#REF!</c:f>"], &["Data!"]);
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

#[test]
fn a_copy_refers_to_itself_where_the_worksheet_did() {
    let content = formulas(
        "A",
        &[
            "Sheet1!B1*2",
            "SUM(sheet1!B1:B2,Data!A1)",
            "SUM(Sheet1:Data!B1)",
            "Local+Whole+Other",
            "INDIRECT(\"Sheet1!A1\")",
            "B1",
        ],
    );
    let names = r#"<definedName name="Local" localSheetId="0">Sheet1!$B$1</definedName><definedName name="Other">Data!$A$1</definedName><definedName name="Whole">Sheet1!$A$1:$B$2</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Sheet1!$A$1:$B$6</definedName>"#;
    let data = formulas("A", &["Sheet1!A1+Whole"]);
    let mut book = book_of(&content, &data, names);
    book.copy_sheet("Sheet1", "Data");
    let expected = [
        "='Sheet1 (2)'!B1*2",
        "=SUM('Sheet1 (2)'!B1:B2,Data!A1)",
        "=SUM(Sheet1:Data!B1)",
        "=Local+Whole+Other",
        "=INDIRECT(\"Sheet1!A1\")",
        "=B1",
    ];
    let mut reopened = book.reopen();
    for book in [&mut book, &mut reopened] {
        assert_eq!(book.sheet_names(), ["Sheet1", "Sheet1 (2)", "Data"]);
        assert_eq!(book.column("Sheet1 (2)", "A", 6), expected);
        assert_eq!(book.formula("Sheet1", "A1"), "=Sheet1!B1*2");
        assert_eq!(book.formula("Data", "A1"), "=Sheet1!A1+Whole");
        assert_eq!(
            book.sorted_names(),
            [
                r#"name="Local" localSheetId="0">Sheet1!$B$1"#,
                r#"name="Local" localSheetId="1">'Sheet1 (2)'!$B$1"#,
                r#"name="Other">Data!$A$1"#,
                r#"name="Whole" localSheetId="1">'Sheet1 (2)'!$A$1:$B$2"#,
                r#"name="Whole">Sheet1!$A$1:$B$2"#,
                r#"name="_xlnm.Print_Area" localSheetId="0">Sheet1!$A$1:$B$6"#,
                r#"name="_xlnm.Print_Area" localSheetId="1">'Sheet1 (2)'!$A$1:$B$6"#,
            ]
        );
    }

    // A copy of the copy counts on.
    book.copy_sheet("Sheet1 (2)", "Sheet1");
    assert_eq!(
        book.sheet_names(),
        ["Sheet1 (3)", "Sheet1", "Sheet1 (2)", "Data"]
    );
    assert_eq!(book.formula("Sheet1 (3)", "A1"), "='Sheet1 (3)'!B1*2");
}

#[test]
fn worksheets_that_are_copied_together_refer_to_each_other() {
    let first = formulas("A", &["Data!B1+Rate", "Sheet1!B1", "SUM(Sheet1:Data!C1)"]);
    let second = formulas("A", &["Sheet1!B1", "Data!$B$1"]);
    let names = r#"<definedName name="Rate">Data!$C$1</definedName>"#;
    let mut book = book_of(&first, &second, names);
    let before = OmValue::Object(book.worksheet("Sheet1"));
    let sheets = book
        .runtime
        .dispatch_get(book.workbook.0, "Worksheets", &[]);
    let sheets = expect_object_handle(sheets.expect("Worksheets"));
    book.runtime
        .dispatch_invoke(sheets, "Copy", &[before])
        .expect("copy worksheets");
    let mut reopened = book.reopen();
    for book in [&mut book, &mut reopened] {
        assert_eq!(
            book.sheet_names(),
            ["Sheet1 (2)", "Data (2)", "Sheet1", "Data"]
        );
        assert_eq!(
            book.column("Sheet1 (2)", "A", 3),
            [
                "='Data (2)'!B1+Rate",
                "='Sheet1 (2)'!B1",
                "=SUM(Sheet1:Data!C1)"
            ]
        );
        assert_eq!(
            book.column("Data (2)", "A", 2),
            ["='Sheet1 (2)'!B1", "='Data (2)'!$B$1"]
        );
        assert_eq!(book.column("Data", "A", 2), ["=Sheet1!B1", "=Data!$B$1"]);
        assert_eq!(
            book.sorted_names(),
            [
                r#"name="Rate" localSheetId="1">'Data (2)'!$C$1"#,
                r#"name="Rate">Data!$C$1"#
            ]
        );
    }
}

#[test]
fn a_copied_table_is_one_of_its_own() {
    let sheet = format!(
        r#"<sheetData>{TABLE_CELLS}<row r="5"><c r="A5"><f>SUM(Sales[Item])+Sheet1!A2</f></c></row></sheetData><conditionalFormatting sqref="D1"><cfRule type="expression" priority="1"><formula>Sheet1!$A$1&gt;1</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="E1"><formula1>Sheet1!$A$1:$A$3</formula1></dataValidation></dataValidations><tableParts count="1"><tablePart r:id="rId1"/></tableParts>"#
    );
    let data = formulas("A", &["SUM(Sales[Item])", "Items"]);
    let names = r#"<definedName name="Items">Sales[Item]</definedName>"#;
    let package = package_of(
        &sheet,
        &data,
        names,
        &[
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                "",
                &relationships("table", "../tables/table1.xml"),
            ),
            ("xl/tables/table1.xml", TABLE_TYPE, &table(4, "Sales")),
        ],
    );
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    book.copy_sheet("Sheet1", "Sheet1");
    let copy = "Sheet1 (2)";
    let mut reopened = book.reopen();
    for book in [&mut book, &mut reopened] {
        assert_eq!(
            book.formula(copy, "A5"),
            "=SUM(Sales5[Item])+'Sheet1 (2)'!A2"
        );
        assert_eq!(book.formula("Sheet1", "A5"), "=SUM(Sales[Item])+Sheet1!A2");
        assert_eq!(book.formula("Data", "A1"), "=SUM(Sales[Item])");
        assert_eq!(
            book.sorted_names(),
            [
                r#"name="Items" localSheetId="0">Sales5[Item]"#,
                r#"name="Items">Sales[Item]"#
            ]
        );
    }
    let package = book.save();
    assert_contains(
        &part_text(&package, "xl/tables/table1.xml"),
        &[
            r#"id="4""#,
            r#"name="Sales""#,
            "Sales[[#This Row],[Item]]*Data!$A$2",
        ],
        &["Sales5"],
    );
    assert_contains(
        &part_text(&package, "xl/tables/table2.xml"),
        &[
            r#"id="5""#,
            r#"name="Sales5""#,
            r#"displayName="Sales5""#,
            "Sales5[[#This Row],[Item]]*Data!$A$2",
        ],
        &[r#""Sales""#],
    );
    assert_contains(
        &part_text(&package, "xl/worksheets/sheet3.xml"),
        &[
            "<formula>'Sheet1 (2)'!$A$1&gt;1</formula>",
            "<formula1>'Sheet1 (2)'!$A$1:$A$3</formula1>",
        ],
        &["Sheet1!"],
    );
    // The tables go their own ways from here.
    let book = &mut reopened;
    book.insert_row(copy);
    assert_eq!(
        book.formula(copy, "A6"),
        "=SUM(Sales5[Item])+'Sheet1 (2)'!A3"
    );
    let package = book.save();
    for (part, range) in [("table1", "A1:B3"), ("table2", "A2:B4")] {
        let table = part_text(&package, &format!("xl/tables/{part}.xml"));
        assert_contains(&table, &[&format!(r#" ref="{range}""#)], &[]);
    }
}

#[test]
fn preserved_parts_of_a_copy_follow_only_what_happens_to_it() {
    let control = |cell: &str| {
        format!(
            r#"<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="CheckBox" fmlaLink="{cell}"/>"#
        )
    };
    let drawing = r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/><xdr:sp macro="" textlink="Sheet1!$A$2"><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"#;
    let rels = relationships("ctrlProp", "../ctrlProps/ctrlProp1.xml").replace(
        "</Relationships>",
        &format!(
            r#"<Relationship Id="rId2" Type="{OFFICE}/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId3" Type="{OFFICE}/printerSettings" Target="../printerSettings/printerSettings1.bin"/><Relationship Id="rId4" Type="{OFFICE}/hyperlink" Target="https://example.com/a?b" TargetMode="External"/></Relationships>"#
        ),
    );
    let package = package_of(
        r#"<sheetPr codeName="Sheet1"/><sheetData/><hyperlinks><hyperlink ref="A1" r:id="rId4"/></hyperlinks><pageSetup orientation="landscape" r:id="rId3"/><drawing r:id="rId2"/>"#,
        "<sheetData/>",
        "",
        &[
            ("xl/worksheets/_rels/sheet1.xml.rels", "", &rels),
            (
                "xl/ctrlProps/ctrlProp1.xml",
                CONTROL_TYPE,
                &control("Sheet1!$A$2"),
            ),
            ("xl/drawings/drawing1.xml", DRAWING_TYPE, drawing),
            (
                "xl/printerSettings/printerSettings1.bin",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings",
                "printer",
            ),
        ],
    );
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    book.insert_row("Sheet1");
    book.rename("Sheet1", "Plan");
    book.copy_sheet("Plan", "Data");
    book.insert_row("Plan (2)");
    book.insert_row("Plan (2)");
    book.insert_row("Plan");
    book.rename("Plan (2)", "Next");
    let mut package = book.save();
    for _ in 0..2 {
        for (part, content) in [
            ("ctrlProps/ctrlProp1", "\"Plan!$A$4\""),
            ("ctrlProps/ctrlProp2", "\"Next!$A$5\""),
            ("drawings/drawing1", "\"Plan!$A$4\""),
            ("drawings/drawing2", "\"Next!$A$5\""),
        ] {
            let text = part_text(&package, &format!("xl/{part}.xml"));
            assert_contains(&text, &[content], &["Sheet1"]);
        }
        package = book.save();
    }
    assert_contains(
        &part_text(&package, "xl/worksheets/_rels/sheet3.xml.rels"),
        &[
            r#"Target="../ctrlProps/ctrlProp2.xml""#,
            r#"Target="../drawings/drawing2.xml""#,
            r#"Target="../printerSettings/printerSettings2.bin""#,
            r#"Target="https://example.com/a?b" TargetMode="External""#,
        ],
        &["ctrlProp1", "drawing1", "printerSettings1"],
    );
    // Macros know the worksheet by its code name, which the copy cannot have as well.
    let copied = part_text(&package, "xl/worksheets/sheet3.xml");
    assert_contains(&copied, &[r#"ref="A4""#], &["codeName"]);
    let types = part_text(&package, "[Content_Types].xml");
    assert_contains(&types, &["/xl/ctrlProps/ctrlProp2.xml"], &[]);
}

#[test]
fn a_copied_chart_looks_the_same_and_shows_the_copy() {
    let mut book = Book::open(synthetic_workbook_with_embedded_chart_bytes());
    let before = part_text(&book.save(), CHART);
    assert!(before.contains("Sheet1!"), "{before}");
    book.copy_sheet("Sheet1", "Sheet1");
    let package = book.save();
    assert_eq!(part_text(&package, CHART), before);
    assert_eq!(
        part_text(&package, "xl/charts/chart2.xml"),
        before.replace("Sheet1!", "'Sheet1 (2)'!")
    );
    let state = &book
        .runtime
        .runtime_workbook(book.workbook)
        .expect("workbook");
    let state = &state.loaded.state;
    assert_eq!((state.charts.len(), state.drawings.len()), (2, 2));
    // Both sheets can be changed and copied again.
    book.insert_row("Sheet1 (2)");
    book.copy_sheet("Sheet1 (2)", "Sheet1");
    let package = book.reopen().save();
    let chart = part_text(&package, "xl/charts/chart3.xml");
    assert_contains(&chart, &["'Sheet1 (3)'!"], &["Sheet1!", "(2)"]);
}

#[test]
fn unusual_packages_can_have_their_worksheets_copied_and_deleted() {
    let shape = |name: &str| {
        format!(
            r#"<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="{name}"><a:hlinkClick xmlns:r="{OFFICE}" r:id="rId1"/></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>"#
        )
    };
    // Two shapes have the same number, and their link leads to a place and not to a part.
    let drawing = format!(
        r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{}{}</xdr:wsDr>"#,
        shape("One"),
        shape("Two")
    );
    let rels = relationships("drawing", "../drawings/drawing1.xml");
    let link = relationships("hyperlink", "#Data!A1");
    let mut package = package_of(
        r#"<sheetData/><drawing r:id="rId1"/>"#,
        "<sheetData/>",
        "",
        &[
            ("xl/worksheets/_rels/sheet1.xml.rels", "", &rels),
            ("xl/drawings/drawing1.xml", DRAWING_TYPE, &drawing),
            ("xl/drawings/_rels/drawing1.xml.rels", "", &link),
        ],
    );
    // The workbook has another name, and relationship parts have no content type.
    for (part, other) in [
        ("xl/workbook.xml", "xl/book.xml"),
        ("xl/_rels/workbook.xml.rels", "xl/_rels/book.xml.rels"),
    ] {
        let mut renamed = package.part(part).expect("part").clone();
        renamed.name = other.to_string();
        assert!(package.remove_part(part));
        package.add_part(renamed).expect("add part");
    }
    for part in ["[Content_Types].xml", "_rels/.rels"] {
        let text = part_text(&package, part)
            .replace("xl/workbook.xml", "xl/book.xml")
            .replace(r#"Extension="rels""#, r#"Extension="other""#);
        package
            .replace_part_bytes(part, text.into_bytes())
            .expect("replace part");
    }

    let mut book = Book::open(package.to_bytes().expect("bytes"));
    book.copy_sheet("Sheet1", "Data");
    let sheets = expect_object_handle(
        book.runtime
            .dispatch_get(book.workbook.0, "Worksheets", &[])
            .expect("Worksheets"),
    );
    book.runtime
        .dispatch_invoke(sheets, "Add", &[])
        .expect("add worksheet");
    let mut book = book.reopen();
    assert_eq!(
        book.sheet_names(),
        ["Sheet1", "Sheet2", "Sheet1 (2)", "Data"]
    );
    let copied = book.save();
    assert_eq!(part_text(&copied, "xl/drawings/drawing2.xml"), drawing);
    let link = part_text(&copied, "xl/drawings/_rels/drawing2.xml.rels");
    assert_contains(&link, &[r##"Target="#Data!A1""##], &[]);
    for sheet in ["Sheet1 (2)", "Sheet2"] {
        book.delete_sheet(sheet);
    }
    let package = book.reopen().save();
    // Two worksheets, a drawing, and two relationship parts went.
    assert_eq!(package.parts().len(), copied.parts().len() - 5);
    assert!(!part_text(&package, "[Content_Types].xml").contains("drawing2"));
}
