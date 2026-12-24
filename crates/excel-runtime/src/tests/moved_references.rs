//! References that follow a renamed worksheet and cells that are cut and pasted.

use super::structural_edits::{self, Book, MAIN, assert_contains};
use super::*;

const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// The text of a part, with plain apostrophes in its attributes.
pub(super) fn part_text(package: &OpcPackage, part: &str) -> String {
    structural_edits::part_text(package, part).replace("&apos;", "'")
}

fn t(text: &str) -> OmValue {
    OmValue::Text(text.to_string())
}

/// A package with the worksheets Sheet1 and Data, the defined names, and further parts.
pub(super) fn package_of(
    first: &str,
    second: &str,
    names: &str,
    parts: &[(&str, &str, &str)],
) -> OpcPackage {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    let worksheet = |content: &str| {
        format!(r#"<worksheet xmlns="{MAIN}" xmlns:r="{OFFICE}">{content}</worksheet>"#)
    };
    let sheet_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
    let second = worksheet(second);
    let parts = [("xl/worksheets/sheet2.xml", sheet_type, second.as_str())]
        .into_iter()
        .chain(parts.iter().copied());
    let mut content_types = part_text(&package, "[Content_Types].xml");
    for (name, content_type, content) in parts {
        if !content_type.is_empty() {
            content_types = content_types.replace(
                "</Types>",
                &format!(r#"<Override PartName="/{name}" ContentType="{content_type}"/></Types>"#),
            );
        }
        package
            .add_part(OpcPart {
                name: name.to_string(),
                content_type: None,
                compression: Default::default(),
                bytes: content.as_bytes().to_vec().into(),
            })
            .expect("add part");
    }
    let mut replace = |part: &str, content: String| {
        package
            .replace_part_bytes(part, content.into_bytes())
            .expect("replace part");
    };
    replace("[Content_Types].xml", content_types);
    replace("xl/worksheets/sheet1.xml", worksheet(first));
    replace(
        "xl/workbook.xml",
        format!(
            r#"<workbook xmlns="{MAIN}" xmlns:r="{OFFICE}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="Data" sheetId="2" r:id="rId20"/></sheets><definedNames>{names}</definedNames></workbook>"#
        ),
    );
    let rels = part_text(&package, "xl/_rels/workbook.xml.rels").replace(
        "</Relationships>",
        &format!(
            r#"<Relationship Id="rId20" Type="{OFFICE}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#
        ),
    );
    package
        .replace_part_bytes("xl/_rels/workbook.xml.rels", rels.into_bytes())
        .expect("replace relationships");
    package
}

pub(super) fn book_of(first: &str, second: &str, names: &str) -> Book {
    let package = package_of(first, second, names, &[]);
    Book::open(package.to_bytes().expect("bytes"))
}

pub(super) fn relationships(kind: &str, target: &str) -> String {
    format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{OFFICE}/{kind}" Target="{target}"/></Relationships>"#
    )
}

/// Worksheet content with these formulas in cells, one to a row in the given column.
pub(super) fn formulas(column: &str, formulas: &[&str]) -> String {
    let rows = formulas
        .iter()
        .enumerate()
        .map(|(index, formula)| {
            let row = index + 1;
            format!(r#"<row r="{row}"><c r="{column}{row}"><f>{formula}</f></c></row>"#)
        })
        .collect::<String>();
    format!("<sheetData>{rows}</sheetData>")
}

impl Book {
    pub(super) fn worksheet(&mut self, name: &str) -> ObjectHandle {
        let sheets = self
            .runtime
            .dispatch_get(self.workbook.0, "Worksheets", &[t(name)])
            .expect("worksheet");
        expect_object_handle(sheets)
    }

    pub(super) fn cells(&mut self, sheet: &str, address: &str) -> ObjectHandle {
        let sheet = self.worksheet(sheet);
        expect_object_handle(
            self.runtime
                .dispatch_invoke(sheet, "Range", &[t(address)])
                .expect("range"),
        )
    }

    pub(super) fn formula(&mut self, sheet: &str, address: &str) -> String {
        let cell = self.cells(sheet, address);
        let formula = self.runtime.dispatch_get(cell, "Formula", &[]);
        expect_text(formula.expect("Formula"))
    }

    /// The formulas of the cells of one column from the first row on.
    pub(super) fn column(&mut self, sheet: &str, column: &str, count: usize) -> Vec<String> {
        (1..=count)
            .map(|row| self.formula(sheet, &format!("{column}{row}")))
            .collect()
    }

    pub(super) fn rename(&mut self, sheet: &str, name: &str) {
        let sheet = self.worksheet(sheet);
        self.runtime
            .dispatch_set(sheet, "Name", t(name), &[])
            .expect("rename worksheet");
    }

    pub(super) fn refers_to(&mut self, name: &str) -> String {
        let names = self.runtime.dispatch_get(self.workbook.0, "Names", &[]);
        let names = expect_object_handle(names.expect("Names"));
        let name = self.runtime.dispatch_invoke(names, "Item", &[t(name)]);
        let name = expect_object_handle(name.expect("name"));
        let text = self.runtime.dispatch_get(name, "RefersTo", &[]);
        expect_text(text.expect("RefersTo"))
    }

    pub(super) fn calculate(&mut self) {
        self.runtime
            .calculate_workbook_with_report(self.workbook)
            .expect("calculate");
    }
}

#[test]
fn formulas_follow_a_renamed_worksheet() {
    let content = formulas(
        "A",
        &[
            "Data!B2*2",
            "SUM(data!$B$1:$B$3,Sheet1!C1)",
            "SUM(Sheet1:Data!B2)",
            r#""Data!B2"&amp;Data!B2"#,
            "[1]Data!B2+MyData!B2",
        ],
    );
    let mut book = book_of(&content, "<sheetData/>", "");
    book.rename("Data", "Q1 Data");
    assert_eq!(
        book.column("Sheet1", "A", 5),
        [
            "='Q1 Data'!B2*2",
            "=SUM('Q1 Data'!$B$1:$B$3,Sheet1!C1)",
            "=SUM('Sheet1:Q1 Data'!B2)",
            r#"="Data!B2"&'Q1 Data'!B2"#,
            "=[1]Data!B2+MyData!B2",
        ]
    );
    book.rename("Q1 Data", "Bob's");
    assert_eq!(book.formula("Sheet1", "A1"), "='Bob''s'!B2*2");
    book.rename("Bob's", "Plain");
    assert_eq!(book.formula("Sheet1", "A1"), "=Plain!B2*2");
    assert_contains(
        &book.saved_sheet(),
        &["<f>Plain!B2*2</f>", "<f>SUM(Plain!$B$1:$B$3,Sheet1!C1)</f>"],
        &["Q1", "Bob"],
    );
}

#[test]
fn a_renamed_worksheet_still_calculates() {
    let data = r#"<sheetData><row r="1"><c r="A1"><v>21</v></c></row></sheetData>"#;
    let mut book = book_of(&formulas("A", &["Data!A1*2"]), data, "");
    book.rename("Data", "Other");
    book.calculate();
    assert_eq!(book.value("A1"), OmValue::Number(42.0));
    let cell = book.cells("Other", "A1");
    book.runtime
        .dispatch_set(cell, "Value2", OmValue::Number(4.0), &[])
        .expect("Value2");
    book.calculate();
    assert_eq!(book.value("A1"), OmValue::Number(8.0));
}

#[test]
fn shared_and_array_formulas_follow_a_renamed_worksheet() {
    let sheet = r#"<sheetData><row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">Data!B1+1</f></c><c r="C1"><f t="array" ref="C1:D1">Data!A1:B1*2</f></c><c r="D1"/></row><row r="2"><c r="A2"><f t="shared" si="0"/></c></row><row r="3"><c r="A3"><f t="shared" si="0"/></c></row></sheetData>"#;
    let mut book = book_of(sheet, "<sheetData/>", "");
    book.rename("Data", "Other");
    assert_eq!(
        book.column("Sheet1", "A", 3),
        ["=Other!B1+1", "=Other!B2+1", "=Other!B3+1"]
    );
    assert_contains(
        &book.saved_sheet(),
        &[
            r#"<f t="shared" ref="A1:A3" si="0">Other!B1+1</f>"#,
            r#"<f t="shared" si="0"/>"#,
            r#"<f t="array" ref="C1:D1">Other!A1:B1*2</f>"#,
        ],
        &["Data!"],
    );
}

#[test]
fn names_and_rules_follow_a_renamed_worksheet() {
    let sheet = r#"<sheetData/><conditionalFormatting sqref="A1:A9"><cfRule type="expression" priority="1"><formula>Data!$B1&gt;1</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="B1:B9"><cfRule type="colorScale" priority="2"><colorScale><cfvo type="formula" val="Data!$C$1"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="C1:C9"><formula1>Data!$A$1:$A$5</formula1></dataValidation></dataValidations>"#;
    let names = r#"<definedName name="List">Data!$A$1:$A$5</definedName><definedName name="Rate">Data!$B$1*2+Sheet1!$A$1</definedName><definedName name="_xlnm.Print_Area" localSheetId="1">Data!$A$1:$C$9</definedName>"#;
    let mut book = book_of(sheet, "<sheetData/>", names);
    book.rename("Data", "Q1 Data");
    assert_eq!(book.refers_to("List"), "='Q1 Data'!$A$1:$A$5");
    assert_eq!(book.refers_to("Rate"), "='Q1 Data'!$B$1*2+Sheet1!$A$1");
    let package = book.save();
    assert_contains(
        &part_text(&package, "xl/worksheets/sheet1.xml"),
        &[
            "<formula>'Q1 Data'!$B1&gt;1</formula>",
            r#"val="'Q1 Data'!$C$1""#,
            "<formula1>'Q1 Data'!$A$1:$A$5</formula1>",
        ],
        &["Data!$A$1:$A$5</formula1></dataValidation><dataValidation"],
    );
    assert_contains(
        &part_text(&package, "xl/workbook.xml"),
        &[
            ">'Q1 Data'!$A$1:$C$9<",
            r#"<sheet name="Q1 Data" sheetId="2""#,
        ],
        &[">Data!"],
    );
}

#[test]
fn table_formulas_follow_a_renamed_worksheet() {
    let sheet = r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>A</t></is></c><c r="B1" t="inlineStr"><is><t>B</t></is></c></row><row r="2"><c r="A2"><v>1</v></c><c r="B2"><f>Data!$A$1</f></c></row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts>"#;
    let table = format!(
        r#"<table xmlns="{MAIN}" id="1" name="Table1" displayName="Table1" ref="A1:B2"><autoFilter ref="A1:B2"/><tableColumns count="2"><tableColumn id="1" name="A"/><tableColumn id="2" name="B"><calculatedColumnFormula>Data!$A$1</calculatedColumnFormula></tableColumn></tableColumns></table>"#
    );
    let package = package_of(
        sheet,
        "<sheetData/>",
        "",
        &[
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                "",
                &relationships("table", "../tables/table1.xml"),
            ),
            (
                "xl/tables/table1.xml",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
                &table,
            ),
        ],
    );
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    book.rename("Data", "Other");
    assert_contains(
        &part_text(&book.save(), "xl/tables/table1.xml"),
        &["<calculatedColumnFormula>Other!$A$1</calculatedColumnFormula>"],
        &["Data!"],
    );
}

/// References that no command reads: a sparkline, a control, a text box, and a pivot cache.
pub(super) fn book_with_preserved_parts() -> Book {
    let sheet = r#"<sheetData/><drawing r:id="rId1"/><extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Data!A2:C2</xm:f><xm:sqref>E9</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>"#;
    let drawing = r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/><xdr:sp macro="" textlink="Data!$A$2"><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"#;
    let pivot = format!(
        r#"<pivotCacheDefinition xmlns="{MAIN}"><cacheSource type="worksheet"><worksheetSource ref="A1:C3" sheet="Data"/></cacheSource><cacheFields count="0"/></pivotCacheDefinition>"#
    );
    let control = r#"<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="CheckBox" fmlaLink="Data!$A$2"/>"#;
    let data = r#"<sheetData/><hyperlinks><hyperlink ref="H9" location="Data!A2"/></hyperlinks>"#;
    let package = package_of(
        sheet,
        data,
        "",
        &[
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                "",
                &relationships("drawing", "../drawings/drawing1.xml"),
            ),
            (
                "xl/drawings/drawing1.xml",
                "application/vnd.openxmlformats-officedocument.drawing+xml",
                drawing,
            ),
            (
                "xl/pivotCache/pivotCacheDefinition1.xml",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml",
                &pivot,
            ),
            (
                "xl/worksheets/_rels/sheet2.xml.rels",
                "",
                &relationships("ctrlProp", "../ctrlProps/ctrlProp1.xml"),
            ),
            (
                "xl/ctrlProps/ctrlProp1.xml",
                "application/vnd.ms-excel.controlproperties+xml",
                control,
            ),
        ],
    );
    Book::open(package.to_bytes().expect("bytes"))
}

#[test]
fn query_parameters_follow_their_cell() {
    let connections = format!(
        r#"<connections xmlns="{MAIN}"><connection id="1" name="Query" type="1" refreshedVersion="3"><dbPr connection="DSN=x" command="SELECT ?"/><parameters count="2"><parameter name="p" parameterType="cell" cell="Data!$A$2"/><parameter name="q" parameterType="prompt" prompt="Data!A2"/></parameters></connection></connections>"#
    );
    let connections_type =
        "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml";
    let parts = [("xl/connections.xml", connections_type, connections.as_str())];
    let package = package_of("<sheetData/>", "<sheetData/>", "", &parts);
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    let row = book.cells("Data", "A1:XFD1");
    book.runtime
        .dispatch_invoke(row, "Insert", &[])
        .expect("insert row");
    book.rename("Data", "Q1 Data");
    book.cut(("Q1 Data", "A3"), ("Q1 Data", "B7"));
    assert_eq!(
        part_text(&book.save(), "xl/connections.xml"),
        connections.replace("Data!$A$2", "'Q1 Data'!$B$7")
    );
}

#[test]
fn data_tables_take_their_input_from_the_moved_cell() {
    let sheet = r#"<sheetData><row r="1"><c r="A1"><v>5</v></c></row><row r="3"><c r="C3"><f>A1*10</f><v>50</v></c></row><row r="4"><c r="B4"><v>1</v></c><c r="C4"><f t="dataTable" ref="C4:C5" dt2D="0" dtr="0" r1="A1"/><v>10</v></c></row><row r="5"><c r="B5"><v>2</v></c><c r="C5"><v>20</v></c></row></sheetData>"#;
    let mut book = book_of(sheet, "<sheetData/>", "");
    book.cut(("Sheet1", "A1"), ("Sheet1", "E1"));
    assert_contains(
        &book.saved_sheet(),
        &["<f>E1*10</f>", r#"dtr="0" r1="E1"/>"#],
        &[],
    );
    let column = book.cells("Sheet1", "D1:D1048576");
    book.runtime
        .dispatch_invoke(column, "Insert", &[])
        .expect("insert column");
    assert_contains(
        &book.saved_sheet(),
        &["<f>F1*10</f>", r#"dtr="0" r1="F1"/>"#],
        &[],
    );

    // Its input cannot be on another worksheet. Nothing changes when that is refused.
    let input = book.cells("Sheet1", "F1");
    let target = book.cells("Data", "B2");
    let error = book
        .runtime
        .dispatch_invoke(input, "Cut", &[OmValue::Object(target)])
        .expect_err("cut to another worksheet");
    assert_eq!(error.code, OmErrorCode::Unsupported);
    assert_eq!(book.formula("Sheet1", "C3"), "=F1*10");

    // An input that is pasted over, or deleted, is marked as Excel marks it.
    let mut pasted_over = book_of(sheet, "<sheetData/>", "");
    pasted_over.cut(("Sheet1", "B5"), ("Sheet1", "A1"));
    let marked = ["<f>#REF!*10</f>", r#"dtr="0" r1="A1" del1="1"/>"#];
    assert_contains(&pasted_over.saved_sheet(), &marked, &[]);
    let column = pasted_over.cells("Sheet1", "D1:D1048576");
    pasted_over
        .runtime
        .dispatch_invoke(column, "Insert", &[])
        .expect("insert column");
    assert_contains(&pasted_over.saved_sheet(), &marked, &[]);

    let mut deleted = book_of(sheet, "<sheetData/>", "");
    deleted.cut(("Sheet1", "A1"), ("Sheet1", "E1"));
    let column = deleted.cells("Sheet1", "E1:E1048576");
    deleted
        .runtime
        .dispatch_invoke(column, "Delete", &[])
        .expect("delete column");
    assert_contains(&deleted.saved_sheet(), &marked, &[]);
}

#[test]
fn data_tables_move_and_go_as_a_whole() {
    let sheet = r#"<sheetData><row r="1"><c r="A1"><v>5</v></c></row><row r="3"><c r="C3"><f>A1*10</f><v>50</v></c></row><row r="4"><c r="B4"><v>1</v></c><c r="C4"><f t="dataTable" ref="C4:C5" dt2D="0" dtr="0" r1="A1" ca="1"/><v>10</v></c></row><row r="5"><c r="B5"><v>2</v></c><c r="C5"><v>20</v></c></row></sheetData>"#;
    let mut book = book_of(sheet, "<sheetData/>", "");
    let edit = |book: &mut Book, address: &str, member: &str| {
        let cells = book.cells("Sheet1", address);
        book.runtime.dispatch_invoke(cells, member, &[])
    };
    edit(&mut book, "A2:XFD3", "Insert").expect("rows above the table");
    edit(&mut book, "B1:B1048576", "Insert").expect("a column before the table");
    let table =
        r#"<c r="D6"><f t="dataTable" ref="D6:D7" dt2D="0" dtr="0" r1="A1" ca="1"/><v>10</v></c>"#;
    assert_contains(&book.saved_sheet(), &[table, "<f>A1*10</f>"], &[]);
    for (address, member) in [
        ("A7:XFD7", "Insert"),
        ("A7:XFD7", "Delete"),
        ("D6", "Insert"),
    ] {
        let refused = edit(&mut book, address, member).map(|_| ());
        // Cells shift down for the last one, and the table with them.
        assert_eq!(refused.is_ok(), address == "D6", "{address} {member}");
    }
    let mut book = Book::open(book.save().to_bytes().expect("bytes"));
    assert_contains(&book.saved_sheet(), &[r#"ref="D7:D8""#], &["D6:D7"]);
    edit(&mut book, "A1:XFD2", "Delete").expect("rows with the input cell");
    assert_contains(
        &book.saved_sheet(),
        &[r#"ref="D5:D6" dt2D="0" dtr="0" r1="A1" ca="1" del1="1"/>"#],
        &[],
    );
    edit(&mut book, "D1:D1048576", "Delete").expect("the column of the table");
    assert_contains(&book.saved_sheet(), &["<v>1</v>"], &["dataTable"]);
}

#[test]
fn references_to_cells_that_are_gone_survive_a_save() {
    let names = r#"<definedNames><definedName name="Gone">Data!#REF!</definedName></definedNames>"#;
    let content = formulas("A", &["Data!A1+Data!B1", "SUM(Data!A1:Data!A3)"]);
    let mut book = book_of(&content, "<sheetData/>", names);
    book.rename("Data", "Q1 Data");
    book.cut(("Sheet1", "D1"), ("Q1 Data", "A1"));
    let formula = "='Q1 Data'!#REF!+'Q1 Data'!B1";
    assert_eq!(book.formula("Sheet1", "A1"), formula);
    let mut book = Book::open(book.save().to_bytes().expect("bytes"));
    assert_eq!(book.formula("Sheet1", "A1"), formula);
    let saved = book.save();
    assert_contains(
        &part_text(&saved, "xl/workbook.xml"),
        &["'Q1 Data'!#REF!</definedName>"],
        &["ANCHORARRAY"],
    );
}

#[test]
fn a_worksheet_whose_name_has_other_signs_is_read_and_renamed() {
    let mut package = package_of(&formulas("A", &["シート・1!A1*2"]), "<sheetData/>", "", &[]);
    let workbook = part_text(&package, "xl/workbook.xml").replace("\"Data\"", "\"シート・1\"");
    package
        .replace_part_bytes("xl/workbook.xml", workbook.into_bytes())
        .expect("replace workbook");
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    let cell = book.cells("シート・1", "A1");
    book.runtime
        .dispatch_set(cell, "Value2", OmValue::Number(4.0), &[])
        .expect("Value2");
    book.calculate();
    assert_eq!(book.value("A1"), OmValue::Number(8.0));
    book.rename("シート・1", "Data");
    assert_eq!(book.formula("Sheet1", "A1"), "=Data!A1*2");
}

fn assert_preserved_parts(package: &OpcPackage, expected: [&str; 4]) {
    let parts = [
        "xl/worksheets/sheet1.xml",
        "xl/drawings/drawing1.xml",
        "xl/pivotCache/pivotCacheDefinition1.xml",
        "xl/ctrlProps/ctrlProp1.xml",
    ];
    for (part, expected) in parts.iter().zip(expected) {
        assert_contains(&part_text(package, part), &[expected], &[]);
    }
}

#[test]
fn references_in_preserved_parts_follow_a_renamed_worksheet() {
    let mut book = book_with_preserved_parts();
    book.rename("Data", "Q1 Data");
    let package = book.save();
    assert_preserved_parts(
        &package,
        [
            "<xm:f>'Q1 Data'!A2:C2</xm:f>",
            r#"textlink="'Q1 Data'!$A$2""#,
            r#"<worksheetSource ref="A1:C3" sheet="Q1 Data"/>"#,
            r#"fmlaLink="'Q1 Data'!$A$2""#,
        ],
    );
    // Excel leaves the place that a hyperlink goes to.
    assert_contains(
        &part_text(&package, "xl/worksheets/sheet2.xml"),
        &[r#"location="Data!A2""#],
        &[],
    );
}

#[test]
fn renames_and_shifts_apply_to_preserved_parts_in_their_order() {
    let mut book = book_with_preserved_parts();
    book.rename("Data", "Middle");
    let row = book.cells("Middle", "A1:XFD1");
    book.runtime
        .dispatch_invoke(row, "Insert", &[])
        .expect("insert row");
    // The old name now belongs to another worksheet, which nothing refers to.
    book.rename("Sheet1", "Data");
    book.rename("Middle", "End");
    assert_preserved_parts(
        &book.save(),
        [
            "<xm:f>End!A3:C3</xm:f>",
            r#"textlink="End!$A$3""#,
            r#"<worksheetSource ref="A2:C4" sheet="End"/>"#,
            r#"fmlaLink="End!$A$3""#,
        ],
    );
}

#[test]
fn a_loaded_chart_follows_a_renamed_worksheet() {
    let mut book = Book::open(synthetic_workbook_with_embedded_chart_bytes());
    let before = part_text(&book.save(), "xl/charts/chart1.xml");
    assert!(before.contains("Sheet1!"), "{before}");
    book.rename("Sheet1", "Q1 Data");
    let package = book.save();
    assert_eq!(
        part_text(&package, "xl/charts/chart1.xml"),
        before.replace("Sheet1!", "'Q1 Data'!")
    );
}

impl Book {
    pub(super) fn cut(&mut self, from: (&str, &str), to: (&str, &str)) {
        self.try_cut(from, to).expect("cut");
    }

    pub(super) fn try_cut(
        &mut self,
        from: (&str, &str),
        to: (&str, &str),
    ) -> office_common::OmResult<()> {
        let (source, target) = (self.cells(from.0, from.1), self.cells(to.0, to.1));
        let arguments = [OmValue::Object(target)];
        self.runtime
            .dispatch_invoke(source, "Cut", &arguments)
            .map(|_| ())
    }

    pub(super) fn paste_special(&mut self, (sheet, address): (&str, &str), arguments: &[OmValue]) {
        let target = self.cells(sheet, address);
        self.runtime
            .dispatch_invoke(target, "PasteSpecial", arguments)
            .expect("PasteSpecial");
    }

    pub(super) fn arm(&mut self, method: &str, (sheet, address): (&str, &str)) {
        let source = self.cells(sheet, address);
        self.runtime
            .dispatch_invoke(source, method, &[])
            .expect("arm the clipboard");
    }
}

#[test]
fn formulas_follow_cells_that_are_cut() {
    let content = formulas(
        "H",
        &[
            "A1*2",
            "$B$2+A2",
            "SUM(A1:B2)",
            "SUM(A1:A9)",
            "C5+Data!A1",
            "Sheet1!A1",
            r#"INDIRECT("A1")"#,
        ],
    );
    let mut book = book_of(&content, &formulas("A", &["Sheet1!A1+A1"]), "");
    book.cut(("Sheet1", "A1:B2"), ("Sheet1", "D11"));
    assert_eq!(
        book.column("Sheet1", "H", 7),
        [
            "=D11*2",
            "=$E$12+D12",
            "=SUM(D11:E12)",
            // Only the end of the range was cut, and pasted beside it.
            "=SUM(A1:A9)",
            "=C5+Data!A1",
            "=Sheet1!D11",
            r#"=INDIRECT("A1")"#,
        ]
    );
    assert_eq!(book.formula("Data", "A1"), "=Sheet1!D11+A1");
    let saved = book.saved_sheet();
    assert_contains(&saved, &["<f>D11*2</f>", "<f>$E$12+D12</f>"], &["A1*2"]);
}

#[test]
fn cells_that_are_cut_keep_reading_what_they_read() {
    let sheet = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>5</v></c><c r="C1"><f>A1+B1</f></c><c r="D1"><f>C1*$A$1</f></c></row></sheetData>"#;
    let mut book = book_of(sheet, "<sheetData/>", "");
    book.cut(("Sheet1", "B1:D1"), ("Sheet1", "B5"));
    assert_eq!(book.formula("Sheet1", "C5"), "=A1+B5");
    assert_eq!(book.formula("Sheet1", "D5"), "=C5*$A$1");
    book.calculate();
    assert_eq!(book.value("D5"), OmValue::Number(6.0));

    // On another worksheet, what stays gets the name of its own one.
    book.cut(("Sheet1", "B5:D5"), ("Data", "F7"));
    assert_eq!(book.formula("Data", "G7"), "=Sheet1!A1+F7");
    assert_eq!(book.formula("Data", "H7"), "=G7*Sheet1!$A$1");
    book.cut(("Sheet1", "A1"), ("Data", "A1"));
    assert_eq!(book.formula("Data", "G7"), "=Data!A1+F7");
    book.calculate();
    let cell = book.cells("Data", "H7");
    let value = book.runtime.dispatch_get(cell, "Value2", &[]);
    assert_eq!(value.expect("Value2"), OmValue::Number(6.0));
}

#[test]
fn ranges_follow_the_ends_that_are_cut_along_them() {
    let content = formulas(
        "H",
        &["SUM(A2:A5)", "SUM(A2:A5)+A7", "SUM(A:A)", "SUM(2:5)"],
    );
    let mut book = book_of(&content, "<sheetData/>", "");
    book.cut(("Sheet1", "A5"), ("Sheet1", "A7"));
    assert_eq!(
        book.column("Sheet1", "H", 4),
        ["=SUM(A2:A7)", "=SUM(A2:A7)+#REF!", "=SUM(A:A)", "=SUM(2:5)"]
    );
    book.cut(("Sheet1", "A7"), ("Sheet1", "A4"));
    assert_eq!(book.formula("Sheet1", "H1"), "=SUM(A2:A4)");
}

#[test]
fn formulas_lose_the_cells_that_are_pasted_over() {
    let content = formulas("H", &["B1+1", "SUM(B1:B2)", "A1+B1"]);
    let mut book = book_of(&content, "<sheetData/>", "");
    book.cut(("Sheet1", "A1"), ("Sheet1", "B1"));
    assert_eq!(
        book.column("Sheet1", "H", 3),
        // The cell came inside the range, which stays.
        ["=#REF!+1", "=SUM(B1:B2)", "=B1+#REF!"]
    );
    // A copy takes nothing away.
    let mut book = book_of(&content, "<sheetData/>", "");
    let (source, target) = (book.cells("Sheet1", "A1"), book.cells("Sheet1", "B1"));
    book.runtime
        .dispatch_invoke(source, "Copy", &[OmValue::Object(target)])
        .expect("copy");
    assert_eq!(book.formula("Sheet1", "H1"), "=B1+1");
}

#[test]
fn shared_formulas_follow_cells_that_are_cut() {
    let sheet = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1+1</f></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/></c></row><row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/></c></row></sheetData>"#;
    let mut book = book_of(sheet, "<sheetData/>", "");
    book.cut(("Sheet1", "A2"), ("Sheet1", "D9"));
    assert_eq!(book.column("Sheet1", "B", 3), ["=A1+1", "=D9+1", "=A3+1"]);
    book.calculate();
    assert_eq!(book.value("B2"), OmValue::Number(3.0));
    assert_contains(
        &book.saved_sheet(),
        &["<f>A1+1</f>", "<f>D9+1</f>", "<f>A3+1</f>"],
        &["shared"],
    );
    // One that nothing in the cut concerns stays shared.
    let mut book = book_of(sheet, "<sheetData/>", "");
    book.cut(("Sheet1", "E2"), ("Sheet1", "D9"));
    assert_contains(&book.saved_sheet(), &[r#"<f t="shared" si="0"/>"#], &[]);
}

#[test]
fn names_and_rules_follow_cells_that_are_cut() {
    let sheet = r#"<sheetData/><conditionalFormatting sqref="C1:C3"><cfRule type="expression" priority="1"><formula>$A1&gt;$E$9</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="C1:C9"><formula1>$A$1:$A$3</formula1></dataValidation></dataValidations>"#;
    let names = r#"<definedName name="_xlnm.Print_Area" localSheetId="0">Sheet1!$A$1:$A$3</definedName><definedName name="Cells">Sheet1!$A$1:$A$3</definedName><definedName name="Left">Sheet1!A1</definedName>"#;
    let mut book = book_of(sheet, "<sheetData/>", names);
    book.cut(("Sheet1", "A1:A3"), ("Sheet1", "D11"));
    assert_eq!(book.refers_to("Cells"), "=Sheet1!$D$11:$D$13");
    // A relative name says how far to look, whatever is there.
    assert_eq!(book.refers_to("Left"), "=Sheet1!A1");
    let package = book.save();
    assert_contains(
        &part_text(&package, "xl/worksheets/sheet1.xml"),
        &[
            "<formula>$D11&gt;$E$9</formula>",
            "<formula1>$D$11:$D$13</formula1>",
        ],
        &[],
    );
    assert_contains(
        &part_text(&package, "xl/workbook.xml"),
        &["Sheet1!$D$11:$D$13</definedName><definedName name=\"Cells\""],
        &[],
    );
    // The printed area cannot go to another worksheet.
    book.cut(("Sheet1", "D11:D13"), ("Data", "A1"));
    assert_eq!(book.refers_to("Cells"), "=Data!$A$1:$A$3");
    assert_contains(
        &part_text(&book.save(), "xl/workbook.xml"),
        &["Sheet1!$D$11:$D$13", "Data!$A$1:$A$3"],
        &[],
    );
}

#[test]
fn rules_that_are_cut_follow_what_is_cut_with_them() {
    let sheet = r#"<sheetData/><conditionalFormatting sqref="A1:A9"><cfRule type="expression" priority="1"><formula>$A$1&gt;$F$1</formula></cfRule></conditionalFormatting>"#;
    let mut book = book_of(sheet, "<sheetData/>", "");
    book.cut(("Sheet1", "A1:A2"), ("Sheet1", "C5"));
    // The rest of the rule reads the same cell, which is elsewhere now.
    let saved = book.saved_sheet();
    assert_contains(&saved, &["<formula>$C$5&gt;$F$1</formula>"], &["$A$1"]);
    book.cut(("Sheet1", "C5:C6"), ("Data", "B2"));
    let package = book.save();
    assert_contains(
        &part_text(&package, "xl/worksheets/sheet2.xml"),
        &["$B$2&gt;Sheet1!$F$1</"],
        &[],
    );
    assert_contains(
        &part_text(&package, "xl/worksheets/sheet1.xml"),
        &["Data!$B$2&gt;$F$1</"],
        &["$C$5"],
    );
}

#[test]
fn references_in_preserved_parts_follow_cells_that_are_cut() {
    let mut book = book_with_preserved_parts();
    book.cut(("Data", "A1:C3"), ("Data", "D11"));
    book.rename("Data", "Other");
    book.cut(("Other", "D11:F13"), ("Sheet1", "A21"));
    assert_preserved_parts(
        &book.save(),
        [
            "<xm:f>Sheet1!A22:C22</xm:f>",
            r#"textlink="Sheet1!$A$22""#,
            r#"<worksheetSource ref="A21:C23" sheet="Sheet1"/>"#,
            r#"fmlaLink="Sheet1!$A$22""#,
        ],
    );
}

#[test]
fn a_loaded_chart_follows_cells_that_are_cut() {
    let mut book = Book::open(synthetic_workbook_with_embedded_chart_bytes());
    let before = part_text(&book.save(), "xl/charts/chart1.xml");
    book.cut(("Sheet1", "A1:C9"), ("Sheet1", "K21"));
    let after = part_text(&book.save(), "xl/charts/chart1.xml");
    let moved = [("$A$", "$K$"), ("$B$", "$L$"), ("$C$", "$M$")]
        .into_iter()
        .fold(before.clone(), |text, (from, to)| text.replace(from, to));
    let moved = (1..=9).rev().fold(moved, |text, row| {
        ["K", "L", "M"].into_iter().fold(text, |text, column| {
            [":", "<"].into_iter().fold(text, |text, end| {
                text.replace(
                    &format!("${column}${row}{end}"),
                    &format!("${column}${}{end}", row + 20),
                )
            })
        })
    });
    assert_ne!(before, after);
    assert_eq!(after, moved);
}

#[test]
fn tables_and_their_formulas_follow_cells_that_are_cut() {
    let sheet = r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>A</t></is></c><c r="B1" t="inlineStr"><is><t>B</t></is></c></row><row r="2"><c r="A2"><v>1</v></c><c r="B2"><f>A2+$E$1+Table1[[#This Row],[A]]</f></c></row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts>"#;
    let table = format!(
        r#"<table xmlns="{MAIN}" id="1" name="Table1" displayName="Table1" ref="A1:B2"><autoFilter ref="A1:B2"/><tableColumns count="2"><tableColumn id="1" name="A"/><tableColumn id="2" name="B"><calculatedColumnFormula>A2+$E$1+Table1[[#This Row],[A]]</calculatedColumnFormula></tableColumn></tableColumns></table>"#
    );
    let rels = relationships("table", "../tables/table1.xml");
    let table_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
    let package = package_of(
        sheet,
        "<sheetData/>",
        "",
        &[
            ("xl/worksheets/_rels/sheet1.xml.rels", "", &rels),
            ("xl/tables/table1.xml", table_type, &table),
        ],
    );
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    book.cut(("Sheet1", "E1"), ("Sheet1", "F9"));
    book.cut(("Sheet1", "A1:B2"), ("Sheet1", "C5"));
    assert_eq!(
        book.formula("Sheet1", "D6"),
        "=C6+$F$9+Table1[[#This Row],[A]]"
    );
    assert_contains(
        &part_text(&book.save(), "xl/tables/table1.xml"),
        &[
            r#"ref="C5:D6""#,
            "<calculatedColumnFormula>C6+$F$9+Table1[[#This Row],[A]]</calculatedColumnFormula>",
        ],
        &[],
    );
}

#[test]
fn a_pasted_cut_follows_only_when_it_is_pasted_whole() {
    let content = formulas("H", &["A1*2"]);
    let paste_all_except_borders = OmValue::Number(7.0);
    let paste_values = OmValue::Number(-4163.0);
    for (paste, expected) in [
        (vec![], "=C3*2"),
        (vec![paste_all_except_borders], "=C3*2"),
        // Excel offers no other paste after a cut.
        (vec![paste_values], "=A1*2"),
    ] {
        let mut book = book_of(&content, "<sheetData/>", "");
        book.arm("Cut", ("Sheet1", "A1"));
        book.paste_special(("Sheet1", "C3"), &paste);
        assert_eq!(book.formula("Sheet1", "H1"), expected, "{paste:?}");
    }
}

#[test]
fn transposed_formulas_read_the_transposed_cells() {
    let sheet = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><f>A1+B1</f></c></row><row r="2"><c r="C2"><f>SUM($A$1:B2)+$A2+Data!B2</f></c></row></sheetData><conditionalFormatting sqref="C1:C2"><cfRule type="expression" priority="1"><formula>B1&gt;$A$1</formula></cfRule></conditionalFormatting>"#;
    let mut book = book_of(sheet, "<sheetData/>", "");
    book.arm("Copy", ("Sheet1", "A1:C2"));
    let missing = || OmValue::Missing;
    book.paste_special(
        ("Sheet1", "E5"),
        &[missing(), missing(), missing(), OmValue::Bool(true)],
    );
    assert_eq!(book.formula("Sheet1", "E7"), "=E5+E6");
    book.calculate();
    assert_eq!(book.value("E7"), OmValue::Number(3.0));
    assert_contains(&book.saved_sheet(), &["<formula>E6&gt;$A$1</formula>"], &[]);
    // The copied cells stay as they are.
    assert_eq!(book.formula("Sheet1", "C1"), "=A1+B1");
}

#[test]
fn a_cut_to_another_workbook_leaves_no_wrong_reference() {
    let content = r#"<sheetData><row r="1"><c r="A1"><v>4</v></c><c r="B1"><f>A1*$A$1</f></c><c r="C1"><f>B1+1</f></c></row></sheetData>"#;
    let mut book = book_of(content, "<sheetData/>", "");
    let other = book
        .runtime
        .open_workbook(OpenWorkbookSpec {
            bytes: package_of(&formulas("H", &["C3+1", "A1"]), "<sheetData/>", "", &[])
                .to_bytes()
                .expect("bytes"),
            format_hint: None,
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .expect("other workbook");
    let first = book.workbook;
    let cut = |book: &mut Book, address: &str| {
        book.workbook = other;
        let target = book.cells("Sheet1", "C3");
        book.workbook = first;
        let source = book.cells("Sheet1", address);
        book.runtime
            .dispatch_invoke(source, "Cut", &[OmValue::Object(target)])
    };
    // C1 would have to refer to the other workbook, and so would B1 alone.
    for address in ["A1:B1", "B1"] {
        let error = cut(&mut book, address).expect_err(address);
        assert_eq!(error.code, OmErrorCode::Unsupported, "{address}");
        assert_eq!(book.formula("Sheet1", "B1"), "=A1*$A$1");
        assert_eq!(book.formula("Sheet1", "C1"), "=B1+1");
    }
    cut(&mut book, "A1:C1").expect("cut everything");
    assert_eq!(book.value("B1"), OmValue::Empty);
    book.workbook = other;
    assert_eq!(book.formula("Sheet1", "D3"), "=C3*$C$3");
    assert_eq!(book.formula("Sheet1", "E3"), "=D3+1");
    assert_eq!(book.column("Sheet1", "H", 2), ["=#REF!+1", "=A1"]);
}

#[test]
fn formulas_in_r1c1_notation_follow_as_well() {
    let mut book = book_of("<sheetData/>", "<sheetData/>", "");
    let mut set = |address: &str, formula: &str| {
        let cell = book.cells("Sheet1", address);
        book.runtime
            .dispatch_set(cell, "FormulaR1C1", t(formula), &[])
            .expect("FormulaR1C1");
    };
    set("C3", "=R[-1]C[-1]+Data!R1C1+Data!RC[1]+Data!C2");
    set("C4", "=R3C3*2");
    assert_eq!(
        book.formula("Sheet1", "C3"),
        "=B2+Data!$A$1+Data!D3+Data!$B:$B"
    );
    book.rename("Data", "Q1 Data");
    let renamed = "=B2+'Q1 Data'!$A$1+'Q1 Data'!D3+'Q1 Data'!$B:$B";
    assert_eq!(book.formula("Sheet1", "C3"), renamed);
    book.cut(("Sheet1", "C3"), ("Sheet1", "F9"));
    assert_eq!(book.formula("Sheet1", "F9"), renamed);
    assert_eq!(book.formula("Sheet1", "C4"), "=$F$9*2");
    book.cut(("Sheet1", "B2"), ("Sheet1", "F8"));
    assert_eq!(
        book.formula("Sheet1", "F9"),
        "=F8+'Q1 Data'!$A$1+'Q1 Data'!D3+'Q1 Data'!$B:$B"
    );
    book.arm("Copy", ("Sheet1", "F8:F9"));
    let missing = || OmValue::Missing;
    book.paste_special(
        ("Sheet1", "J5"),
        &[missing(), missing(), missing(), OmValue::Bool(true)],
    );
    // The cell above is the one to the left now, and D3 was six up and two to the left.
    assert_eq!(
        book.formula("Sheet1", "K5"),
        "=J5+'Q1 Data'!$A$1+'Q1 Data'!E3+'Q1 Data'!$B:$B"
    );
}

#[test]
fn whole_columns_that_are_cut_take_their_references_along() {
    let content = formulas(
        "H",
        &["SUM(A:A)+A1", "SUM($A$1:$A$9)", "SUM(A:B)", "SUM(1:3)"],
    );
    let mut book = book_of(&content, "<sheetData/>", "");
    book.cut(("Sheet1", "A1:A1048576"), ("Sheet1", "C1:C1048576"));
    assert_eq!(
        book.column("Sheet1", "H", 4),
        ["=SUM(C:C)+C1", "=SUM($C$1:$C$9)", "=SUM(A:B)", "=SUM(1:3)"]
    );
    // The first of two columns went past the second one, and the reference to both stayed.
}

#[test]
fn references_over_several_worksheets_stay_when_one_gets_a_row() {
    let numbers = |first: u32| {
        let rows = (1..=4).map(|row| {
            let value = first * row;
            format!(r#"<row r="{row}"><c r="A{row}"><v>{value}</v></c></row>"#)
        });
        format!("<sheetData>{}</sheetData>", rows.collect::<String>())
    };
    let mut book = book_of(&numbers(1), &numbers(10), "");
    for (address, formula) in [
        ("C1", "=SUM(Sheet1:Data!A2:A3)"),
        ("C2", "=SUM(Data!A2:A3)"),
        ("C3", "=C1+1"),
    ] {
        let cell = book.cells("Sheet1", address);
        let written = book.runtime.dispatch_set(cell, "Formula", t(formula), &[]);
        written.expect("Formula");
    }
    let results = |book: &mut Book| {
        book.calculate();
        let values = ["C1", "C2", "C3"].map(|address| book.value(address));
        values.map(|value| match value {
            OmValue::Number(value) => value,
            other => panic!("{other:?}"),
        })
    };
    assert_eq!(results(&mut book), [55.0, 50.0, 56.0]);

    let row = book.cells("Data", "A2:XFD2");
    let inserted = book.runtime.dispatch_invoke(row, "Insert", &[]);
    inserted.expect("insert row");
    assert_eq!(book.formula("Sheet1", "C1"), "=SUM(Sheet1:Data!A2:A3)");
    assert_eq!(book.formula("Sheet1", "C2"), "=SUM(Data!A3:A4)");
    assert_eq!(results(&mut book), [25.0, 50.0, 26.0]);

    let rows = book.cells("Data", "A1:XFD2");
    let deleted = book.runtime.dispatch_invoke(rows, "Delete", &[]);
    deleted.expect("delete rows");
    assert_eq!(book.formula("Sheet1", "C1"), "=SUM(Sheet1:Data!A2:A3)");
    assert_eq!(results(&mut book), [75.0, 50.0, 76.0]);
}

#[test]
fn relative_names_keep_their_distance_when_cells_move() {
    let numbers = (1..=6).map(|row| {
        format!(
            r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c><c r="B{row}"><v>{}</v></c></row>"#,
            10 * row
        )
    });
    let numbers = format!("<sheetData>{}</sheetData>", numbers.collect::<String>());
    let names = r#"<definedName name="Above">Sheet1!A1048576</definedName><definedName name="Left">Sheet1!XFD1:XFD2</definedName><definedName name="InFirst">Sheet1!$A1</definedName><definedName name="FromTop">Sheet1!A$1:A1048576</definedName>"#;
    let mut book = book_of(&numbers, "<sheetData/>", names);
    for (address, formula) in [
        ("B7", "=SUM(B1:Above)"),
        ("C2", "=SUM(Left)"),
        ("D3", "=InFirst"),
        ("A7", "=SUM(FromTop)"),
    ] {
        let cell = book.cells("Sheet1", address);
        let written = book.runtime.dispatch_set(cell, "Formula", t(formula), &[]);
        written.expect("Formula");
    }
    // The cell above the total is part of the sum, also one that is inserted there.
    for (edited, member) in [("A7:XFD7", "Insert"), ("A5:XFD5", "Delete")] {
        let rows = book.cells("Sheet1", edited);
        let done = book.runtime.dispatch_invoke(rows, member, &[]);
        done.expect(member);
    }
    let cell = book.cells("Sheet1", "B6");
    let written = book
        .runtime
        .dispatch_set(cell, "Value2", OmValue::Number(1000.0), &[]);
    written.expect("Value2");
    // The absolute column goes along with its cells.
    let column = book.cells("Sheet1", "A1:A1048576");
    let inserted = book.runtime.dispatch_invoke(column, "Insert", &[]);
    inserted.expect("insert column");
    let saved = part_text(&book.save(), "xl/workbook.xml");
    let expected = names.replace("$A1<", "$B1<");
    assert!(saved.contains(&expected), "{saved}");
    book.calculate();
    for (address, expected) in [("C7", 1160.0), ("D2", 50.0), ("E3", 3.0), ("B7", 16.0)] {
        assert_eq!(book.value(address), OmValue::Number(expected), "{address}");
    }

    // A row above the first one would move only one end of `FromTop`.
    let row = book.cells("Sheet1", "A1:XFD1");
    let refused = book.runtime.dispatch_invoke(row, "Insert", &[]);
    assert_eq!(
        refused.expect_err("half a name").code,
        OmErrorCode::Unsupported
    );
    assert!(part_text(&book.save(), "xl/workbook.xml").contains(&expected));
}

#[test]
fn relative_print_titles_refuse_to_move() {
    let names =
        r#"<definedName name="_xlnm.Print_Titles" localSheetId="0">Sheet1!2:3</definedName>"#;
    let mut book = book_of("<sheetData/>", "<sheetData/>", names);
    for (row, is_done) in [("A4:XFD4", true), ("A2:XFD2", false)] {
        let row = book.cells("Sheet1", row);
        let inserted = book.runtime.dispatch_invoke(row, "Insert", &[]);
        assert_eq!(inserted.is_ok(), is_done);
    }
}
