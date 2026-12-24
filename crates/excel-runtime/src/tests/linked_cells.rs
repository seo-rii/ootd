//! Cells that go into another workbook without their worksheet, and what then refers from one
//! workbook to the other.

use super::linked_books::{
    DATA, LINK, Pair, TABLE_TYPE, assert_has, link, plain_target, t, with_links,
};
use super::moved_references::{formulas, package_of, part_text, relationships};
use super::structural_edits::{Book, MAIN};
use super::*;

const PASTE_FORMULAS: f64 = -4123.0;
const PASTE_VALUES: f64 = -4163.0;
const NAMES: &str = r#"<definedName name="Local" localSheetId="1">Data!$A$2</definedName><definedName name="Own" localSheetId="0">Sheet1!$H$1</definedName><definedName name="Rate">Data!$B$1</definedName><definedName name="Unused">Data!$C$1</definedName>"#;

impl Pair {
    /// Copies or cuts cells of the first worksheet to those of the other workbook.
    pub(super) fn transfer(
        &mut self,
        method: &str,
        from: &str,
        to: &str,
    ) -> office_common::OmResult<OmValue> {
        let to = OmValue::Object(self.target().cells("Sheet1", to));
        let from = self.source().cells("Sheet1", from);
        self.book.runtime.dispatch_invoke(from, method, &[to])
    }

    fn copy(&mut self, from: &str, to: &str) {
        self.transfer("Copy", from, to).expect("copy the cells");
    }

    fn paste(&mut self, kind: f64, from: &str, to: &str) {
        let from = self.source().cells("Sheet1", from);
        let runtime = &mut self.book.runtime;
        runtime.dispatch_invoke(from, "Copy", &[]).expect("Copy");
        let to = self.target().cells("Sheet1", to);
        self.book
            .runtime
            .dispatch_invoke(to, "PasteSpecial", &[OmValue::Number(kind)])
            .expect("PasteSpecial");
    }
}

fn numbers(values: &[f64]) -> Vec<OmValue> {
    values.iter().copied().map(OmValue::Number).collect()
}

/// The last lines of formulas are `H1`, which is 3.
fn sheet_with(lines: &[&str]) -> String {
    let content = formulas("A", lines);
    content.replacen("</row>", r#"<c r="H1"><v>3</v></c></row>"#, 1)
}

#[test]
fn copied_formulas_refer_to_what_stays_behind() {
    let content = sheet_with(&[
        "Data!A1*2",
        "SUM(Data!$A$1:$B$2,Sheet1!$H$1)+$H$1",
        "Data!Local+1",
        "Rate+Own",
        "SUM(Sheet1:Data!B1)",
        "H1&amp;\"Data!A1\"",
    ]);
    let source = package_of(&content, DATA, NAMES, &[]);
    let mut pair = Pair::new(
        &source,
        "/books/Plan One.xlsx",
        &plain_target(),
        "/Books/Sum.xlsx",
    );
    pair.copy("A1:A6", "B1");
    let expected = [
        "=[1]Data!B1*2",
        "=SUM([1]Data!$A$1:$B$2,[1]Sheet1!$H$1)+$H$1",
        "=[1]Data!Local+1",
        "=Rate+[1]Sheet1!Own",
        "=SUM([1]Sheet1:Data!C1)",
        "=I1&\"Data!A1\"",
    ];
    let book = pair.target();
    assert_eq!(book.column("Sheet1", "B", 6), expected);
    let saved = book.save();
    assert_has(
        &part_text(&saved, LINK),
        r#"<sheetNames><sheetName val="Sheet1"/><sheetName val="Data"/></sheetNames><definedNames><definedName name="Own" refersTo="=Sheet1!$H$1" sheetId="0"/><definedName name="Local" refersTo="=Data!$A$2" sheetId="1"/></definedNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="H1"><v>3</v></cell></row></sheetData><sheetData sheetId="1"><row r="1"><cell r="A1"><v>5</v></cell><cell r="B1"><v>0.5</v></cell><cell r="C1"><v>99</v></cell></row>"#,
    );
    let rels = part_text(&saved, "xl/externalLinks/_rels/externalLink1.xml.rels");
    assert_has(&rels, r#"Target="Plan%20One.xlsx" TargetMode="External""#);
    let workbook = part_text(&saved, "xl/workbook.xml");
    assert_has(
        &workbook,
        r#"<definedNames><definedName name="Rate">[1]Data!$B$1</definedName></definedNames>"#,
    );

    let mut book = Book::open(saved.to_bytes().expect("bytes"));
    assert_eq!(book.column("Sheet1", "B", 6), expected);
    book.calculate();
    let values = book.values_down("Sheet1", "B", 4);
    assert_eq!(values, numbers(&[1.0, 15.5, 8.0, 3.5]));

    // The other workbook did not change.
    assert!(!pair.source().save().contains(LINK));
}

#[test]
fn a_link_is_only_made_for_formulas_that_need_it() {
    let source = package_of(&sheet_with(&["Data!A1", "H1"]), DATA, NAMES, &[]);
    let mut pair = Pair::new(&source, "/a/One.xlsx", &plain_target(), "/a/Sum.xlsx");
    pair.copy("A2", "A2");
    pair.paste(PASTE_VALUES, "A1:A2", "C1");
    assert!(!pair.target().save().contains(LINK));

    // `Rate` of the other workbook counts there.
    pair.paste(PASTE_FORMULAS, "A1:A2", "C1:D4");
    let book = pair.target();
    assert_eq!(
        book.column("Sheet1", "D", 4),
        ["=[1]Data!D1", "=K1", "=[1]Data!D3", "=K3"]
    );
    let saved = book.save();
    assert!(!saved.contains("xl/externalLinks/externalLink2.xml"));
    assert_has(
        &part_text(&saved, LINK),
        r#"<row r="1"><cell r="C1"><v>99</v></cell></row></sheetData>"#,
    );
}

#[test]
fn links_and_names_of_the_other_workbook_are_used_again() {
    let content = sheet_with(&["[1]Old!A1+Data!A1", "[2]Data!A1+[2]Gone!A1", "Rate"]);
    let two_sheets =
        link("Data", "A1", 1).replace("</sheetNames>", r#"<sheetName val="Gone"/></sheetNames>"#);
    let source = with_links(
        package_of(&content, DATA, NAMES, &[]),
        &[
            ("Old.xlsx", link("Old", "A1", 11)),
            ("../out/Sum.xlsx", two_sheets),
        ],
    );
    let names = r#"<definedName name="rate">Data!$A$2</definedName>"#;
    let target = with_links(
        package_of("<sheetData/>", DATA, names, &[]),
        &[("/in/One.xlsx", link("Data", "C9", 4))],
    );
    let mut pair = Pair::new(&source, "/in/One.xlsx", &target, "/out/Sum.xlsx");
    pair.copy("A1:A3", "A1");
    let book = pair.target();
    assert_eq!(
        book.column("Sheet1", "A", 3),
        ["=[2]Old!A1+[1]Data!A1", "=Data!A1+#REF!", "=Rate"]
    );
    assert_eq!(book.refers_to("Rate"), "=Data!$A$2");
    let saved = book.save();
    let rels = part_text(&saved, "xl/externalLinks/_rels/externalLink2.xml.rels");
    assert_has(&rels, r#"Target="/in/Old.xlsx" TargetMode="External""#);
    assert!(!saved.contains("xl/externalLinks/externalLink3.xml"));
    let mut book = Book::open(saved.to_bytes().expect("bytes"));
    book.calculate();
    assert_eq!(book.value_at("Sheet1", "A1"), OmValue::Number(16.0));
    assert_eq!(book.value_at("Sheet1", "A3"), OmValue::Number(7.0));
}

#[test]
fn array_formulas_are_linked_as_a_whole() {
    let content = r#"<sheetData><row r="1"><c r="A1"><f t="array" ref="A1:A2">Data!A1:A2*Rate</f><v>2.5</v></c><c r="C1"><f t="array" ref="C1">SUM(Data!A1:A2*2)</f><v>24</v></c></row><row r="2"><c r="A2"><v>3.5</v></c></row></sheetData>"#;
    let source = package_of(content, DATA, NAMES, &[]);
    let mut pair = Pair::new(&source, "/a/One.xlsx", &plain_target(), "/a/Sum.xlsx");
    pair.copy("A1:C2", "D5");
    let book = pair.target();
    book.calculate();
    let saved = book.save();
    let sheet = part_text(&saved, "xl/worksheets/sheet1.xml");
    assert_has(&sheet, r#"<f t="array" ref="D5:D6">[1]Data!D5:D6*Rate</f>"#);
    assert_has(&sheet, r#"<f t="array" ref="F5">SUM([1]Data!D5:D6*2)</f>"#);

    pair.transfer("Cut", "A1:C2", "H1").expect("cut the arrays");
    let book = pair.target();
    book.calculate();
    assert_eq!(book.values_down("Sheet1", "H", 2), numbers(&[2.5, 3.5]));
    assert_eq!(book.value_at("Sheet1", "J1"), OmValue::Number(24.0));
}

fn with_table(content: &str) -> OpcPackage {
    let table = format!(
        r#"<table xmlns="{MAIN}" id="1" name="Items" displayName="Items" ref="A1:B3"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Price"/><tableColumn id="2" name="Twice"/></tableColumns></table>"#
    );
    let rels = relationships("table", "../tables/table1.xml");
    let parts = [
        ("xl/worksheets/_rels/sheet1.xml.rels", "", rels.as_str()),
        ("xl/tables/table1.xml", TABLE_TYPE, table.as_str()),
    ];
    package_of(content, "<sheetData/>", "", &parts)
}

const TABLE: &str = r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Price</t></is></c><c r="B1" t="inlineStr"><is><t>Twice</t></is></c></row><row r="2"><c r="A2"><v>7</v></c><c r="B2"><f>Items[[#This Row],[Price]]*2</f></c></row><row r="3"><c r="A3"><v>8</v></c><c r="B3"><f>Items[[#This Row],[Price]]*2</f></c></row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts>"#;

#[test]
fn formulas_that_leave_their_table_name_it() {
    let mut pair = Pair::new(
        &with_table(TABLE),
        "/a/One.xlsx",
        &plain_target(),
        "/a/Sum.xlsx",
    );
    let cell = pair.source().cells("Sheet1", "B2");
    let runtime = &mut pair.book.runtime;
    let set = runtime.dispatch_set(cell, "Formula", t("=[@Price]*2+SUM([Price])"), &[]);
    set.expect("Formula");
    pair.copy("B2:B3", "D2");
    let book = pair.target();
    assert_eq!(
        book.formula("Sheet1", "D2"),
        "=[1]!Items[@Price]*2+SUM([1]!Items[Price])"
    );
    let saved = book.save();
    assert_has(
        &part_text(&saved, "xl/worksheets/sheet1.xml"),
        "<f>[1]!Items[[#This Row],[Price]]*2+SUM([1]!Items[Price])</f>",
    );

    // It is the same in one workbook, but not in the table itself.
    let named = "=Items[@Price]*2+SUM(Items[Price])";
    let book = pair.source();
    let call = |book: &mut Book, method: &str, from: &str, to: &str| {
        let to = OmValue::Object(book.cells("Sheet1", to));
        let from = book.cells("Sheet1", from);
        let result = book.runtime.dispatch_invoke(from, method, &[to]);
        result.expect(method);
    };
    call(book, "Copy", "B2", "F9");
    assert_eq!(book.formula("Sheet1", "F9"), named);
    call(book, "Copy", "B2", "B3");
    assert_eq!(book.formula("Sheet1", "B3"), "=[@Price]*2+SUM([Price])");
    let cells = book.cells("Sheet1", "B2:C2");
    let filled = book.runtime.dispatch_invoke(cells, "FillRight", &[]);
    filled.expect("FillRight");
    assert_eq!(book.formula("Sheet1", "C2"), named);
    call(book, "Cut", "B2", "G9");
    assert_eq!(book.formula("Sheet1", "G9"), named);
    assert_has(
        &part_text(&book.save(), "xl/worksheets/sheet1.xml"),
        "<f>Items[[#This Row],[Price]]*2+SUM(Items[Price])</f>",
    );
}

#[test]
fn copied_rules_look_at_the_workbook_that_they_come_from() {
    let content = r#"<sheetData><row r="1"><c r="A1"><v>5</v></c></row></sheetData><conditionalFormatting sqref="A1:A2"><cfRule type="expression" priority="1"><formula>A1=Data!$A$1</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="A1:A2"><formula1>Data!$A$1:$A$2</formula1></dataValidation></dataValidations>"#;
    let source = package_of(content, DATA, "", &[]);
    let mut pair = Pair::new(&source, "/a/One.xlsx", &plain_target(), "/a/Sum.xlsx");
    pair.copy("A1:A2", "C1");
    let saved = pair.target().save();
    let sheet = part_text(&saved, "xl/worksheets/sheet1.xml");
    assert_has(&sheet, "<xm:f>C1=[1]Data!$A$1</xm:f>");
    assert_has(&sheet, "<formula1>[1]Data!$A$1:$A$2</formula1>");
    assert_has(
        &part_text(&saved, LINK),
        r#"<row r="1"><cell r="A1"><v>5</v></cell></row><row r="2"><cell r="A2"><v>7</v></cell></row>"#,
    );
    let mut book = Book::open(saved.to_bytes().expect("bytes"));
    for (cell, meets) in [("C1", true), ("C2", false)] {
        let range = book.cells("Sheet1", cell);
        if !meets {
            let set = book
                .runtime
                .dispatch_set(range, "Value", OmValue::Number(6.0), &[]);
            set.expect("Value");
        }
        let validation = book.runtime.dispatch_get(range, "Validation", &[]);
        let validation = expect_object_handle(validation.expect("Validation"));
        let value = book.runtime.dispatch_get(validation, "Value", &[]);
        assert_eq!(value.expect("Value"), OmValue::Bool(meets), "{cell}");
    }
}

#[test]
fn a_refused_copy_leaves_no_link() {
    let source = package_of(&sheet_with(&["Data!A1+Rate"]), DATA, NAMES, &[]);
    let target = package_of(
        r#"<sheetData><row r="1"><c r="A1"><f t="array" ref="A1:A2">ROW(A1:A2)</f><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row></sheetData>"#,
        "<sheetData/>",
        "",
        &[],
    );
    let mut pair = Pair::new(&source, "/a/One.xlsx", &target, "/a/Sum.xlsx");
    let error = pair
        .transfer("Copy", "A1", "A1")
        .expect_err("a part of an array");
    assert_eq!(error.code, OmErrorCode::InvalidState);
    let saved = pair.target().save();
    assert!(!saved.contains(LINK));
    assert!(!part_text(&saved, "xl/workbook.xml").contains("Rate"));
}

#[test]
fn cells_that_are_cut_and_those_that_stay_refer_to_each_other() {
    // `A1:B2` goes. What stays reads it, and it reads what stays.
    let content = r#"<sheetData><row r="1"><c r="A1"><v>4</v></c><c r="B1"><f>A1*$A$1+C1+Rate+Moved</f></c><c r="C1"><v>10</v></c><c r="D1"><f>B1+1</f></c></row><row r="2"><c r="A2"><f>Sheet1!A1+Data!A1</f></c><c r="D2"><f>SUM(A1:A2)+SUM(A1:A9)</f></c></row></sheetData><conditionalFormatting sqref="D1"><cfRule type="expression" priority="1"><formula>$A$1=4</formula></cfRule></conditionalFormatting>"#;
    let names = r#"<definedName name="Moved">Sheet1!$A$1</definedName><definedName name="Rate">Data!$B$1</definedName>"#;
    let source = package_of(content, DATA, names, &[]);
    let target = package_of(&formulas("H", &["C3+1", "A1"]), "<sheetData/>", "", &[]);
    let mut pair = Pair::new(&source, "/a/One.xlsx", &target, "/a/Sum.xlsx");
    pair.source().calculate();
    let before = pair.source().values_down("Sheet1", "D", 2);
    assert_eq!(before, numbers(&[31.5, 26.0]));
    pair.transfer("Cut", "A1:B2", "C3").expect("cut the cells");

    let book = pair.target();
    assert_eq!(
        book.formula("Sheet1", "D3"),
        "=C3*$C$3+[1]Sheet1!C1+Rate+Moved"
    );
    assert_eq!(book.formula("Sheet1", "C4"), "=Sheet1!C3+[1]Data!A1");
    assert_eq!(book.refers_to("Moved"), "=Sheet1!$C$3");
    assert_eq!(book.refers_to("Rate"), "=[1]Data!$B$1");
    assert_eq!(book.column("Sheet1", "H", 2), ["=#REF!+1", "=A1"]);
    book.calculate();
    assert_eq!(book.value_at("Sheet1", "D3"), OmValue::Number(30.5));
    assert_eq!(book.value_at("Sheet1", "C4"), OmValue::Number(9.0));

    let book = pair.source();
    assert_eq!(book.value_at("Sheet1", "A1"), OmValue::Empty);
    assert_eq!(
        book.column("Sheet1", "D", 2),
        ["=[1]Sheet1!D3+1", "=SUM([1]Sheet1!C3:C4)+SUM(A1:A9)"]
    );
    assert_eq!(book.refers_to("Moved"), "=[1]Sheet1!$C$3");
    book.calculate();
    let saved = book.save();
    let sheet = part_text(&saved, "xl/worksheets/sheet1.xml");
    assert_has(&sheet, "<xm:f>[1]Sheet1!$C$3=4</xm:f>");
    let after = book.values_down("Sheet1", "D", 2);
    assert_eq!(after, numbers(&[31.5, 13.0]));
    let rels = part_text(&saved, "xl/externalLinks/_rels/externalLink1.xml.rels");
    assert_has(&rels, r#"Target="Sum.xlsx""#);
    assert!(!part_text(&saved, LINK).contains('*'));
    assert!(!part_text(&pair.target().save(), LINK).contains('*'));
}
