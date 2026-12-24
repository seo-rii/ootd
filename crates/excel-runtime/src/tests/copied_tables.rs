//! Tables whose cells are all copied, or cut to another workbook.

use super::linked_books::{DATA, LINK, Pair, TABLE_TYPE, assert_has, plain_target};
use super::moved_references::{package_of, part_text, relationships};
use super::structural_edits::{Book, MAIN};
use super::*;

const NEW_TABLE: &str = "xl/tables/table2.xml";

/// `Items` in `A1:B4` has a calculated column that reads the worksheet `Data`, and totals.
/// `D2:D3` reads the table from beside it.
fn items() -> OpcPackage {
    let content = r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Price</t></is></c><c r="B1" t="inlineStr"><is><t>Share</t></is></c></row><row r="2"><c r="A2"><v>4</v></c><c r="B2"><f>Items[[#This Row],[Price]]/SUM(Items[Price])*Data!A1</f></c><c r="D2"><f>SUM(Items[Price])</f></c></row><row r="3"><c r="A3"><v>6</v></c><c r="B3"><f>Items[[#This Row],[Price]]/SUM(Items[Price])*Data!A2</f></c><c r="D3"><f>ROWS(Items)</f></c></row><row r="4"><c r="A4"><f>SUBTOTAL(109,Items[Price])</f></c></row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts>"#;
    let table = format!(
        r#"<table xmlns="{MAIN}" id="1" name="Items" displayName="Items" ref="A1:B4" totalsRowCount="1"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Price" totalsRowFunction="sum"/><tableColumn id="2" name="Share"><calculatedColumnFormula>Items[[#This Row],[Price]]/SUM(Items[Price])*Data!A1</calculatedColumnFormula></tableColumn></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>"#
    );
    let rels = relationships("table", "../tables/table1.xml");
    let parts = [
        ("xl/worksheets/_rels/sheet1.xml.rels", "", rels.as_str()),
        ("xl/tables/table1.xml", TABLE_TYPE, table.as_str()),
    ];
    package_of(content, DATA, "", &parts)
}

/// Tables here are in the columns `A` to `Z`.
fn a1_of(range: Rect) -> String {
    let column = |col: u32| char::from(b'A' + u8::try_from(col - 1).expect("column"));
    let (first, last) = (column(range.col_first), column(range.col_last));
    format!("{first}{}:{last}{}", range.row_first, range.row_last)
}

impl Book {
    fn send(&mut self, method: &str, from: &str, to: &str) {
        let to = OmValue::Object(self.cells("Sheet1", to));
        let from = self.cells("Sheet1", from);
        let sent = self.runtime.dispatch_invoke(from, method, &[to]);
        sent.expect(method);
    }

    fn paste_as(&mut self, from: &str, to: &str, arguments: &[OmValue]) {
        self.arm("Copy", ("Sheet1", from));
        self.paste_special(("Sheet1", to), arguments);
    }

    /// The names and cells of the tables of a worksheet.
    fn tables(&self, sheet: usize) -> Vec<(String, String)> {
        let state = self.runtime.workbook_state(self.workbook).expect("state");
        let sheet = state.worksheets()[sheet].id;
        let data = state.worksheet_data_for_sheet(sheet).expect("worksheet");
        let tables = data.structural_owners.tables.iter();
        tables
            .map(|table| (table.name.clone(), a1_of(table.range)))
            .collect()
    }
}

fn named(tables: &[(&str, &str)]) -> Vec<(String, String)> {
    let tables = tables.iter();
    tables
        .map(|(name, range)| (name.to_string(), range.to_string()))
        .collect()
}

#[test]
fn a_copy_of_all_cells_of_a_table_is_a_table() {
    let mut book = Book::open(items().to_bytes().expect("bytes"));
    book.send("Copy", "A1:D4", "F11");
    let both = named(&[("Items", "A1:B4"), ("Items2", "F11:G14")]);
    assert_eq!(book.tables(0), both);
    assert_eq!(
        book.formula("Sheet1", "G12"),
        "=Items2[[#This Row],[Price]]/SUM(Items2[Price])*Data!F11"
    );
    assert_eq!(
        book.formula("Sheet1", "F14"),
        "=SUBTOTAL(109,Items2[Price])"
    );
    // What is beside the table still reads the one that it read before.
    assert_eq!(book.formula("Sheet1", "I12"), "=SUM(Items[Price])");
    assert_eq!(
        book.formula("Sheet1", "B2"),
        "=Items[[#This Row],[Price]]/SUM(Items[Price])*Data!A1"
    );
    let saved = book.save();
    let table = part_text(&saved, NEW_TABLE);
    for expected in [
        r#"id="2""#,
        r#"displayName="Items2""#,
        r#"ref="F11:G14""#,
        r#"<autoFilter ref="F11:G13"/>"#,
        r#"name="Price" totalsRowFunction="sum""#,
        "<calculatedColumnFormula>Items2[[#This Row],[Price]]/SUM(Items2[Price])*Data!F11</calculatedColumnFormula>",
        r#"name="TableStyleMedium2""#,
    ] {
        assert_has(&table, expected);
    }
    let sheet = part_text(&saved, "xl/worksheets/sheet1.xml");
    assert_has(&sheet, r#"<tableParts count="2">"#);

    let mut book = Book::open(saved.to_bytes().expect("bytes"));
    assert_eq!(book.tables(0), both);
    // A copy of the copy, and one on another worksheet.
    book.send("Copy", "F11:G14", "K1");
    let to = OmValue::Object(book.cells("Data", "F1"));
    let from = book.cells("Sheet1", "A1:B4");
    let copy = book.runtime.dispatch_invoke(from, "Copy", &[to]);
    copy.expect("Copy");
    assert_eq!(book.tables(0)[2], named(&[("Items23", "K1:L4")])[0]);
    assert_eq!(book.tables(1), named(&[("Items4", "F1:G4")]));
}

#[test]
fn other_copies_are_plain_cells() {
    let mut book = Book::open(items().to_bytes().expect("bytes"));
    book.send("Copy", "A2:B4", "F1");
    book.send("Copy", "A1:A4", "F11");
    book.send("Copy", "A1:B4", "A21:D24");
    let all = OmValue::Number(-4104.0);
    let missing = OmValue::Missing;
    book.paste_as("A1:B4", "K1", &[OmValue::Number(-4163.0)]);
    book.paste_as("A1:B4", "K11", &[OmValue::Number(-4123.0)]);
    book.paste_as(
        "A1:B4",
        "K21",
        &[all, missing.clone(), missing, OmValue::Bool(true)],
    );
    // Over the table itself there is no room for another one.
    book.send("Copy", "A1:B4", "A1");
    assert_eq!(book.tables(0), named(&[("Items", "A1:B4")]));
    assert_eq!(book.formula("Sheet1", "K14"), "=SUBTOTAL(109,Items[Price])");

    // A row that a filter hides does not come along, and so the rest is no table.
    let table = book.cells("Sheet1", "A1");
    let filter = book.runtime.dispatch_invoke(
        table,
        "AutoFilter",
        &[OmValue::Number(1.0), OmValue::Text("4".to_string())],
    );
    filter.expect("AutoFilter");
    book.send("Copy", "A1:B4", "F31");
    assert_eq!(book.tables(0).len(), 1);
    assert_eq!(book.value_at("Sheet1", "F32"), OmValue::Number(4.0));
}

#[test]
fn a_table_goes_to_another_workbook_with_a_copy() {
    let mut pair = Pair::new(&items(), "/a/One.xlsx", &plain_target(), "/a/Sum.xlsx");
    pair.transfer("Copy", "A1:D4", "A1").expect("copy");
    pair.transfer("Copy", "A1:B4", "F11").expect("copy");
    let book = pair.target();
    assert_eq!(
        book.tables(0),
        named(&[("Items", "A1:B4"), ("Items2", "F11:G14")])
    );
    assert_eq!(
        book.formula("Sheet1", "B2"),
        "=Items[[#This Row],[Price]]/SUM(Items[Price])*[1]Data!A1"
    );
    assert_eq!(book.formula("Sheet1", "D2"), "=SUM([1]!Items[Price])");
    assert_eq!(
        book.formula("Sheet1", "F14"),
        "=SUBTOTAL(109,Items2[Price])"
    );
    let saved = book.save();
    assert_has(
        &part_text(&saved, NEW_TABLE),
        "<calculatedColumnFormula>Items2[[#This Row],[Price]]/SUM(Items2[Price])*[1]Data!F11</calculatedColumnFormula>",
    );
    let mut book = Book::open(saved.to_bytes().expect("bytes"));
    book.calculate();
    assert_eq!(book.value("B2"), OmValue::Number(0.4 * 5.0));
    assert_eq!(book.value("F14"), OmValue::Number(10.0));
}

#[test]
fn a_table_is_cut_to_another_workbook() {
    let mut pair = Pair::new(&items(), "/a/One.xlsx", &items(), "/a/Sum.xlsx");
    pair.transfer("Cut", "A1:B4", "F1").expect("cut the table");
    let book = pair.target();
    assert_eq!(
        book.tables(0),
        named(&[("Items", "A1:B4"), ("Items2", "F1:G4")])
    );
    assert_eq!(
        book.formula("Sheet1", "G3"),
        "=Items2[[#This Row],[Price]]/SUM(Items2[Price])*[1]Data!A2"
    );
    book.calculate();
    assert_eq!(book.value_at("Sheet1", "F4"), OmValue::Number(10.0));
    let table = part_text(&book.save(), NEW_TABLE);
    assert_has(&table, "SUM(Items2[Price])*[1]Data!A1</calculated");

    let book = pair.source();
    assert_eq!(book.tables(0), []);
    assert_eq!(book.formula("Sheet1", "D2"), "=SUM([1]!Items2[Price])");
    assert_eq!(book.formula("Sheet1", "D3"), "=ROWS([1]!Items2)");
    let saved = book.save();
    assert!(!saved.contains("xl/tables/table1.xml"));
    assert_has(&part_text(&saved, LINK), r#"<sheetName val="Sheet1"/>"#);
}
