//! `ListObjects` from the object model to the saved file and back.

use super::real_file_shapes::{OFFICE, add, edit, open, save, text};
use super::*;

pub(super) const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const TABLE: &str = "xl/tables/table1.xml";

/// An open workbook with one sheet, whose rows are given as cells that are numbers or text.
pub(super) struct Book {
    pub(super) runtime: ExcelRuntime,
    pub(super) workbook: WorkbookHandle,
    pub(super) sheet: ObjectHandle,
}

pub(super) fn n(value: f64) -> OmValue {
    OmValue::Number(value)
}

pub(super) fn t(value: &str) -> OmValue {
    OmValue::Text(value.to_string())
}

impl Book {
    pub(super) fn new(rows: &[&str]) -> Self {
        let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
        edit(&mut package, "xl/worksheets/sheet1.xml", |_| {
            format!(r#"<worksheet xmlns="{MAIN}"><sheetData/></worksheet>"#)
        });
        let (runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
        let mut book = Self {
            runtime,
            workbook,
            sheet,
        };
        for (row, cells) in rows.iter().enumerate() {
            for (col, cell) in cells.split('|').enumerate() {
                if cell.is_empty() {
                    continue;
                }
                let value = cell.parse::<f64>().map_or_else(|_| t(cell), n);
                let address = format!("{}{}", char::from(b'A' + col as u8), row + 1);
                book.set_value(&address, value);
            }
        }
        book
    }

    pub(super) fn range(&mut self, address: &str) -> ObjectHandle {
        expect_object_handle(
            self.runtime
                .dispatch_invoke(self.sheet, "Range", &[t(address)])
                .expect("Range"),
        )
    }

    pub(super) fn set_value(&mut self, address: &str, value: OmValue) {
        let range = self.range(address);
        self.runtime
            .dispatch_set(range, "Value", value, &[])
            .expect(address);
    }

    pub(super) fn set_formula(&mut self, address: &str, formula: &str) {
        let range = self.range(address);
        self.runtime
            .dispatch_set(range, "Formula", t(formula), &[])
            .expect(address);
    }

    pub(super) fn value(&mut self, address: &str) -> OmValue {
        let range = self.range(address);
        self.runtime
            .dispatch_get(range, "Value", &[])
            .expect(address)
    }

    pub(super) fn formula(&mut self, address: &str) -> String {
        let range = self.range(address);
        expect_text(
            self.runtime
                .dispatch_get(range, "Formula", &[])
                .expect(address),
        )
    }

    pub(super) fn get(&mut self, object: ObjectHandle, member: &str) -> OmValue {
        self.runtime
            .dispatch_get(object, member, &[])
            .unwrap_or_else(|error| panic!("{member}: {error:?}"))
    }

    pub(super) fn set(&mut self, object: ObjectHandle, member: &str, value: OmValue) {
        self.runtime
            .dispatch_set(object, member, value, &[])
            .unwrap_or_else(|error| panic!("{member}: {error:?}"));
    }

    pub(super) fn call(&mut self, object: ObjectHandle, member: &str, args: &[OmValue]) -> OmValue {
        self.runtime
            .dispatch_invoke(object, member, args)
            .unwrap_or_else(|error| panic!("{member}: {error:?}"))
    }

    pub(super) fn object(&mut self, object: ObjectHandle, member: &str) -> ObjectHandle {
        expect_object_handle(self.get(object, member))
    }

    pub(super) fn item(
        &mut self,
        object: ObjectHandle,
        member: &str,
        index: OmValue,
    ) -> ObjectHandle {
        expect_object_handle(self.call(object, member, &[index]))
    }

    /// The address of a range that a member gives, without its dollar signs.
    pub(super) fn address(&mut self, object: ObjectHandle, member: &str) -> String {
        match self.get(object, member) {
            OmValue::Empty => String::new(),
            range => {
                let address = self.get(expect_object_handle(range), "Address");
                expect_text(address).replace('$', "")
            }
        }
    }

    /// `ListObjects.Add(xlSrcRange, Range(address), , headers)`.
    pub(super) fn add_table(&mut self, address: &str, headers: f64) -> ObjectHandle {
        let tables = self.object(self.sheet, "ListObjects");
        let source = self.range(address);
        expect_object_handle(self.call(
            tables,
            "Add",
            &[
                n(1.0),
                OmValue::Object(source),
                OmValue::Missing,
                n(headers),
            ],
        ))
    }

    pub(super) fn calculate(&mut self) {
        self.runtime
            .dispatch_invoke(self.runtime.root_application(), "Calculate", &[])
            .expect("Calculate");
    }

    /// Saves the workbook and opens what was saved.
    pub(super) fn reopened(&self) -> (OpcPackage, Self) {
        let package = save(&self.runtime, self.workbook);
        let (runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
        (
            package,
            Self {
                runtime,
                workbook,
                sheet,
            },
        )
    }
}

#[test]
fn a_new_table_is_saved_as_a_part_of_its_own() {
    let mut book = Book::new(&["Item|Price|Count", "Tea|3|2", "Milk|2|5"]);
    let table = book.add_table("A1:C3", 0.0);
    assert_eq!(book.get(table, "Name"), t("Table1"));
    assert_eq!(book.address(table, "Range"), "A1:C3");
    assert_eq!(book.address(table, "DataBodyRange"), "A2:C3");
    assert_eq!(book.address(table, "TotalsRowRange"), "");
    assert_eq!(book.get(table, "TableStyle"), t("TableStyleMedium2"));

    let (package, mut again) = book.reopened();
    let xml = text(&package, TABLE);
    assert!(
        xml.ends_with(&format!(
            r#"<table xmlns="{MAIN}" id="1" name="Table1" displayName="Table1" ref="A1:C3" totalsRowShown="0"><autoFilter ref="A1:C3"/><tableColumns count="3"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Price"/><tableColumn id="3" name="Count"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>"#
        )),
        "{xml}"
    );
    let sheet = text(&package, "xl/worksheets/sheet1.xml");
    assert!(
        sheet.contains(r#"<tableParts xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" count="1"><tablePart r:id="rId1"/></tableParts></worksheet>"#),
        "{sheet}"
    );
    assert!(
        text(&package, "xl/worksheets/_rels/sheet1.xml.rels")
            .contains(r#"Target="../tables/table1.xml""#)
    );

    let tables = again.object(again.sheet, "ListObjects");
    assert_eq!(again.get(tables, "Count"), n(1.0));
    let table = again.item(again.sheet, "ListObjects", t("table1"));
    let column = again.item(table, "ListColumns", t("Price"));
    assert_eq!(again.get(column, "Index"), n(2.0));
    assert_eq!(again.address(column, "DataBodyRange"), "B2:B3");
}

#[test]
fn calculated_columns_and_totals_follow_the_rows() {
    let mut book = Book::new(&["Item|Price|Count", "Tea|3|2", "Milk|2|5", "", "Note"]);
    let table = book.add_table("A1:C3", 1.0);
    let columns = book.object(table, "ListColumns");
    let sum = expect_object_handle(book.call(columns, "Add", &[]));
    book.set(sum, "Name", t("Sum"));
    book.set_formula("D2:D3", "=[@Price]*[@Count]");
    book.calculate();
    book.set(table, "ShowTotals", OmValue::Bool(true));
    assert_eq!(book.address(table, "TotalsRowRange"), "A4:D4");
    assert_eq!(book.get(sum, "TotalsCalculation"), n(1.0));
    book.calculate();
    assert_eq!(book.value("D4"), n(16.0));

    // The totals row and the note below move down for the new row.
    let rows = book.object(table, "ListRows");
    let row = expect_object_handle(book.call(rows, "Add", &[]));
    assert_eq!(book.address(row, "Range"), "A4:D4");
    assert_eq!(book.formula("D4"), "=[@Price]*[@Count]");
    assert_eq!(book.value("A6"), t("Note"));
    book.set_value("B4", n(10.0));
    book.set_value("C4", n(1.0));
    book.calculate();
    assert_eq!(book.value("D5"), n(26.0));

    let (package, mut again) = book.reopened();
    let xml = text(&package, TABLE);
    for expected in [
        r#"ref="A1:D5""#,
        r#"totalsRowCount="1""#,
        r#"<autoFilter ref="A1:D4"/>"#,
        r#"<tableColumn id="1" name="Item" totalsRowLabel="Total"/>"#,
        r#"<tableColumn id="4" name="Sum" totalsRowFunction="sum"><calculatedColumnFormula>Table1[[#This Row],[Price]]*Table1[[#This Row],[Count]]</calculatedColumnFormula></tableColumn>"#,
    ] {
        assert!(xml.contains(expected), "missing {expected} in {xml}");
    }
    let sheet = text(&package, "xl/worksheets/sheet1.xml");
    assert!(
        sheet.contains("<f>Table1[[#This Row],[Price]]*Table1[[#This Row],[Count]]</f>"),
        "{sheet}"
    );
    again.calculate();
    assert_eq!(again.value("D5"), n(26.0));
}

#[test]
fn a_renamed_table_and_column_are_renamed_in_formulas_and_the_file() {
    let mut book = Book::new(&["Item|Price", "Tea|3", "Milk|2"]);
    let table = book.add_table("A1", 1.0);
    assert_eq!(book.address(table, "Range"), "A1:B3");
    book.set_formula("E1", "=SUM(Table1[Price])");
    let (_, mut book) = book.reopened();

    let table = book.item(book.sheet, "ListObjects", n(1.0));
    book.set(table, "Name", t("Goods"));
    let column = book.item(table, "ListColumns", n(2.0));
    book.set(column, "Name", t("Unit #1"));
    assert_eq!(book.formula("E1"), "=SUM(Goods[Unit '#1])");
    assert_eq!(book.value("B1"), t("Unit #1"));
    // A header cell names its column too.
    book.set_value("A1", t("Name\nof it"));
    let first = book.item(table, "ListColumns", n(1.0));
    assert_eq!(book.get(first, "Name"), t("Name\nof it"));

    let (package, mut again) = book.reopened();
    let xml = text(&package, TABLE);
    for expected in [
        r#"name="Goods" displayName="Goods""#,
        r#"<tableColumn id="1" name="Name_x000a_of it"/>"#,
        r#"<tableColumn id="2" name="Unit #1"/>"#,
    ] {
        assert!(xml.contains(expected), "missing {expected} in {xml}");
    }
    again.calculate();
    assert_eq!(again.value("E1"), n(5.0));
}

#[test]
fn removed_tables_take_their_parts_along() {
    let mut book = Book::new(&["Item|Price||Key", "Tea|3||1", "Milk|2||2"]);
    book.add_table("A1:B3", 1.0);
    let second = book.add_table("D1:D3", 1.0);
    assert_eq!(book.get(second, "Name"), t("Table2"));
    book.set_formula("F1", "=SUM(Table1[Price])+ROWS(Table2)");
    let (package, mut book) = book.reopened();
    assert!(package.contains("xl/tables/table2.xml"));

    let first = book.item(book.sheet, "ListObjects", t("Table1"));
    book.call(first, "Unlist", &[]);
    assert_eq!(book.formula("F1"), "=SUM('Sheet1'!$B$2:$B$3)+ROWS(Table2)");
    let second = book.item(book.sheet, "ListObjects", t("Table2"));
    book.call(second, "Delete", &[]);
    assert_eq!(book.value("D2"), OmValue::Empty);
    assert_eq!(book.value("A2"), t("Tea"));

    let (package, _) = book.reopened();
    for part in [TABLE, "xl/tables/table2.xml"] {
        assert!(!package.contains(part), "{part}");
    }
    assert!(!text(&package, "[Content_Types].xml").contains("/xl/tables/"));
    assert!(!text(&package, "xl/worksheets/sheet1.xml").contains("tablePart"));
    assert!(!text(&package, "xl/worksheets/_rels/sheet1.xml.rels").contains("tables/"));
}

#[test]
fn rows_and_columns_can_be_removed_and_the_table_resized() {
    let mut book = Book::new(&["A|B|C", "1|2|3", "4|5|6", "7|8|9", "10|11|12"]);
    let table = book.add_table("A1:B3", 1.0);
    let target = book.range("A1:C5");
    book.call(table, "Resize", &[OmValue::Object(target)]);
    assert_eq!(book.address(table, "DataBodyRange"), "A2:C5");
    let row = book.item(table, "ListRows", n(2.0));
    book.call(row, "Delete", &[]);
    assert_eq!(book.address(table, "Range"), "A1:C4");
    assert_eq!(book.value("A3"), n(7.0));
    let column = book.item(table, "ListColumns", t("B"));
    book.call(column, "Delete", &[]);
    assert_eq!(book.address(table, "Range"), "A1:B4");
    assert_eq!(book.value("B1"), t("C"));
    for _ in 0..3 {
        let row = book.item(table, "ListRows", n(1.0));
        book.call(row, "Delete", &[]);
    }
    assert_eq!(book.address(table, "DataBodyRange"), "");
    assert_eq!(book.address(table, "InsertRowRange"), "A2:B2");

    let (package, mut again) = book.reopened();
    assert!(text(&package, TABLE).contains(r#"insertRow="1""#));
    let table = again.item(again.sheet, "ListObjects", n(1.0));
    let rows = again.object(table, "ListRows");
    assert_eq!(again.get(rows, "Count"), n(0.0));
    again.call(rows, "Add", &[]);
    assert_eq!(again.address(table, "DataBodyRange"), "A2:B2");
    let (package, _) = again.reopened();
    assert!(!text(&package, TABLE).contains("insertRow"));
}

#[test]
fn a_range_knows_its_table() {
    let mut book = Book::new(&["A|B", "1|2"]);
    let table = book.add_table("A1:B2", 1.0);
    let cell = book.range("B2:D9");
    let found = book.object(cell, "ListObject");
    assert_eq!(book.get(found, "Name"), t("Table1"));
    let cell = book.range("C2");
    assert_eq!(book.get(cell, "ListObject"), OmValue::Empty);
    book.set(table, "ShowHeaders", OmValue::Bool(false));
    assert_eq!(book.address(table, "Range"), "A2:B2");
    assert_eq!(book.get(table, "ShowAutoFilter"), OmValue::Bool(false));
    let (package, _) = book.reopened();
    assert!(text(&package, TABLE).contains(r#"headerRowCount="0""#));
}

#[test]
fn what_excel_refuses_is_refused_and_changes_nothing() {
    let mut book = Book::new(&["A|B", "1|2", "3|4"]);
    let table = book.add_table("A1:B3", 1.0);
    let tables = book.object(book.sheet, "ListObjects");
    let overlapping = book.range("B2:C4");
    let outside = book.range("D1:E3");
    let before = text(&save(&book.runtime, book.workbook), TABLE);
    for (object, member, args) in [
        (
            tables,
            "Add",
            vec![
                n(1.0),
                OmValue::Object(overlapping),
                OmValue::Missing,
                n(1.0),
            ],
        ),
        (tables, "Add", vec![n(0.0)]),
        (tables, "Item", vec![n(2.0)]),
        (table, "Resize", vec![OmValue::Object(outside)]),
        (table, "ListRows", vec![n(3.0)]),
        (table, "ListColumns", vec![t("Missing")]),
    ] {
        assert!(
            book.runtime.dispatch_invoke(object, member, &args).is_err(),
            "{member} {args:?}"
        );
    }
    for (member, value) in [
        ("Name", t("A1")),
        ("Name", t("not a name")),
        ("TableStyle", t("NoSuchStyle")),
        ("SourceType", n(1.0)),
    ] {
        assert!(
            book.runtime
                .dispatch_set(table, member, value.clone(), &[])
                .is_err(),
            "{member} {value:?}"
        );
    }
    let cell = book.range("A1");
    assert!(
        book.runtime
            .dispatch_set(cell, "Formula", t("=1+1"), &[])
            .is_err(),
        "a header cell holds no formula"
    );
    assert_eq!(text(&save(&book.runtime, book.workbook), TABLE), before);
}

#[test]
fn a_table_that_is_cut_whole_moves_with_its_cells() {
    let mut book = Book::new(&["A|B", "1|2", "3|4"]);
    book.add_table("A1:B3", 1.0);
    book.set_formula("H1", "=SUM(Table1[B])");
    let (_, mut book) = book.reopened();
    let source = book.range("A1:B3");
    let target = book.range("D5");
    book.call(source, "Cut", &[OmValue::Object(target)]);
    let table = book.item(book.sheet, "ListObjects", n(1.0));
    assert_eq!(book.address(table, "Range"), "D5:E7");
    assert_eq!(book.value("A1"), OmValue::Empty);
    book.calculate();
    assert_eq!(book.value("H1"), n(6.0));

    // To another worksheet, where it gets a part of its own.
    let sheets = book
        .runtime
        .dispatch_get(book.workbook.0, "Worksheets", &[])
        .map(expect_object_handle)
        .expect("Worksheets");
    let other = expect_object_handle(book.call(sheets, "Add", &[]));
    book.set(other, "Name", t("Other"));
    let source = book.range("C4:E7");
    let target = expect_object_handle(book.call(other, "Range", &[t("A1")]));
    book.call(source, "Cut", &[OmValue::Object(target)]);
    let tables = book.object(book.sheet, "ListObjects");
    assert_eq!(book.get(tables, "Count"), n(0.0));
    let table = book.item(other, "ListObjects", t("Table1"));
    assert_eq!(book.address(table, "Range"), "B2:C4");
    let (_, mut again) = book.reopened();
    let sheets = again
        .runtime
        .dispatch_get(again.workbook.0, "Worksheets", &[])
        .map(expect_object_handle)
        .expect("Worksheets");
    let other = again.item(sheets, "Item", t("Other"));
    let table = again.item(other, "ListObjects", t("Table1"));
    assert_eq!(again.address(table, "DataBodyRange"), "B3:C4");
}

#[test]
fn pivot_caches_follow_their_source_table() {
    let mut book = Book::new(&["A|B", "1|2", "3|4"]);
    book.add_table("A1:B3", 1.0);
    let mut package = save(&book.runtime, book.workbook);
    let cache = "xl/pivotCache/pivotCacheDefinition1.xml";
    add(
        &mut package,
        cache,
        Some(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml",
        ),
        &format!(
            r#"<pivotCacheDefinition xmlns="{MAIN}"><cacheSource type="worksheet"><worksheetSource name="Table1"/></cacheSource><cacheFields count="0"/></pivotCacheDefinition>"#
        ),
    );
    edit(&mut package, "xl/_rels/workbook.xml.rels", |rels| {
        rels.replace(
            "</Relationships>",
            &format!(
                r#"<Relationship Id="rIdPivot" Type="{OFFICE}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>"#
            ),
        )
    });
    edit(&mut package, "xl/workbook.xml", |workbook| {
        workbook.replace(
            "</workbook>",
            &format!(
                r#"<pivotCaches><pivotCache xmlns:r="{OFFICE}" cacheId="1" r:id="rIdPivot"/></pivotCaches></workbook>"#
            ),
        )
    });
    let (runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    let mut book = Book {
        runtime,
        workbook,
        sheet,
    };
    let table = book.item(book.sheet, "ListObjects", n(1.0));
    book.set(table, "Name", t("First"));
    book.set(table, "Name", t("Second"));
    let (package, _) = book.reopened();
    assert!(text(&package, cache).contains(r#"<worksheetSource name="Second"/>"#));

    book.call(table, "Unlist", &[]);
    let row = book.range("A1:XFD1");
    book.call(row, "Insert", &[]);
    let (package, _) = book.reopened();
    let xml = text(&package, cache);
    assert!(
        xml.contains(r#"<worksheetSource ref="A2:B4" sheet="Sheet1"/>"#),
        "{xml}"
    );
}

#[test]
fn a_worksheet_with_relationships_of_its_own_can_get_a_table() {
    let book = Book::new(&["A|B", "1|2"]);
    let mut package = save(&book.runtime, book.workbook);
    edit(&mut package, "xl/worksheets/sheet1.xml", |sheet| {
        sheet.replace(
            "</sheetData>",
            &format!(
                r#"</sheetData><hyperlinks><hyperlink xmlns:r="{OFFICE}" ref="D1" r:id="rId1"/></hyperlinks><pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/>"#
            ),
        )
    });
    add(
        &mut package,
        "xl/worksheets/_rels/sheet1.xml.rels",
        None,
        &format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{OFFICE}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>"#
        ),
    );
    let (runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    let mut book = Book {
        runtime,
        workbook,
        sheet,
    };
    book.add_table("A1:B2", 1.0);
    let (package, mut again) = book.reopened();
    let rels = text(&package, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(
        rels.contains("https://example.com/") && rels.contains("tables/table1.xml"),
        "{rels}"
    );
    let tables = again.object(again.sheet, "ListObjects");
    assert_eq!(again.get(tables, "Count"), n(1.0));
}

#[test]
fn a_package_that_declares_each_relationship_part_can_get_a_table() {
    const RELATIONSHIPS: &str = "application/vnd.openxmlformats-package.relationships+xml";
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    let mut overrides = String::new();
    for part in package.parts() {
        if part.name.ends_with(".rels") {
            overrides += &format!(
                r#"<Override PartName="/{}" ContentType="{RELATIONSHIPS}"/>"#,
                part.name
            );
        }
    }
    edit(&mut package, "[Content_Types].xml", |types| {
        let default = format!(r#"<Default Extension="rels" ContentType="{RELATIONSHIPS}"/>"#);
        assert!(types.contains(&default), "{types}");
        types
            .replace(&default, "")
            .replace("</Types>", &format!("{overrides}</Types>"))
    });
    let (runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    let mut book = Book {
        runtime,
        workbook,
        sheet,
    };
    let (package, _) = book.reopened();
    assert!(!text(&package, "[Content_Types].xml").contains(r#"Extension="rels""#));
    book.add_table("H1:I3", 1.0);
    let (package, mut again) = book.reopened();
    assert!(text(&package, "[Content_Types].xml").contains(r#"Extension="rels""#));
    let tables = again.object(again.sheet, "ListObjects");
    assert_eq!(again.get(tables, "Count"), n(1.0));
}
