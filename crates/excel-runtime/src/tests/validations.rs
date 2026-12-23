//! `Range.Validation` from the object model to the saved file and back.

use super::real_file_shapes::{edit, open, save, text};
use super::tables::{Book, MAIN, n, t};
use super::*;

const SHEET: &str = "xl/worksheets/sheet1.xml";
const MISSING: OmValue = OmValue::Missing;

/// `XlDVType`.
const WHOLE: f64 = 1.0;
const DECIMAL: f64 = 2.0;
const LIST: f64 = 3.0;
const DATE: f64 = 4.0;
const TEXT_LENGTH: f64 = 6.0;
const CUSTOM: f64 = 7.0;

/// `XlFormatConditionOperator`.
const BETWEEN: f64 = 1.0;
const NOT_BETWEEN: f64 = 2.0;
const NOT_EQUAL: f64 = 4.0;
const GREATER: f64 = 5.0;
const LESS_OR_EQUAL: f64 = 8.0;

/// A workbook whose first worksheet has this after its opening tag.
pub(super) fn book_of(content: &str) -> Book {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    edit(&mut package, SHEET, |_| {
        format!(r#"<worksheet xmlns="{MAIN}">{content}</worksheet>"#)
    });
    let (runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    Book {
        runtime,
        workbook,
        sheet,
    }
}

impl Book {
    fn validation(&mut self, address: &str) -> ObjectHandle {
        let range = self.range(address);
        self.object(range, "Validation")
    }

    fn validate(&mut self, address: &str, args: &[OmValue]) {
        let validation = self.validation(address);
        assert_eq!(self.call(validation, "Add", args), OmValue::Empty);
    }

    fn validation_error(&mut self, address: &str, member: &str, args: &[OmValue]) -> OmErrorCode {
        let validation = self.validation(address);
        self.runtime
            .dispatch_invoke(validation, member, args)
            .expect_err(address)
            .code
    }

    /// `Validation.Formula1`, or nothing where the cells have no shared validation.
    fn rule(&mut self, address: &str) -> String {
        let validation = self.validation(address);
        self.runtime
            .dispatch_get(validation, "Formula1", &[])
            .map_or(String::new(), expect_text)
    }

    fn accepts(&mut self, address: &str) -> bool {
        let validation = self.validation(address);
        expect_bool(self.get(validation, "Value"))
    }

    pub(super) fn select(&mut self, address: &str) {
        let range = self.range(address);
        self.call(range, "Select", &[]);
    }

    pub(super) fn sheet_xml(&self) -> String {
        text(&save(&self.runtime, self.workbook), SHEET)
    }
}

#[test]
fn a_new_validation_is_saved_and_read_back() {
    let mut book = Book::new(&["5"]);
    book.validate("A1:A3,C1", &[n(WHOLE), n(2.0), n(BETWEEN), t("1"), n(10.0)]);
    let validation = book.validation("A2:A3");
    for (member, value) in [
        ("InputTitle", t("Count")),
        ("InputMessage", t("From 1 to 10 & <no> \"more\"")),
        ("ErrorTitle", t("Wrong")),
        ("ErrorMessage", t("Two\nlines")),
        ("IgnoreBlank", OmValue::Bool(false)),
        ("IMEMode", n(10.0)),
    ] {
        book.set(validation, member, value);
    }
    book.validate("B1", &[n(LIST), MISSING, MISSING, t("a,\"b\",c")]);
    let list = book.validation("B1");
    book.set(list, "InCellDropdown", OmValue::Bool(false));
    book.set(list, "ShowInput", OmValue::Bool(false));
    book.set(list, "ShowError", OmValue::Bool(false));

    let (package, mut again) = book.reopened();
    let xml = text(&package, SHEET);
    assert!(
        xml.ends_with(concat!(
            r#"</sheetData><dataValidations count="3">"#,
            r#"<dataValidation type="whole" errorStyle="warning" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="A1 C1"><formula1>1</formula1><formula2>10</formula2></dataValidation>"#,
            r#"<dataValidation type="whole" errorStyle="warning" imeMode="halfHangul" showInputMessage="1" showErrorMessage="1" errorTitle="Wrong" error="Two_x000a_lines" promptTitle="Count" prompt="From 1 to 10 &amp; &lt;no&gt; &quot;more&quot;" sqref="A2:A3"><formula1>1</formula1><formula2>10</formula2></dataValidation>"#,
            r#"<dataValidation type="list" allowBlank="1" showDropDown="1" sqref="B1"><formula1>"a,""b"",c"</formula1></dataValidation>"#,
            r#"</dataValidations></worksheet>"#
        )),
        "{xml}"
    );

    let validation = again.validation("A2");
    for (member, value) in [
        ("Type", n(WHOLE)),
        ("AlertStyle", n(2.0)),
        ("Operator", n(BETWEEN)),
        ("Formula1", t("1")),
        ("Formula2", t("10")),
        ("InputTitle", t("Count")),
        ("InputMessage", t("From 1 to 10 & <no> \"more\"")),
        ("ErrorTitle", t("Wrong")),
        ("ErrorMessage", t("Two\nlines")),
        ("IgnoreBlank", OmValue::Bool(false)),
        ("InCellDropdown", OmValue::Bool(true)),
        ("ShowInput", OmValue::Bool(true)),
        ("ShowError", OmValue::Bool(true)),
        ("IMEMode", n(10.0)),
    ] {
        assert_eq!(again.get(validation, member), value, "{member}");
    }
    assert_eq!(again.address(validation, "Parent"), "A2");
    assert_eq!(again.rule("B1"), "a,\"b\",c");
    let list = again.validation("B1");
    assert_eq!(again.get(list, "InCellDropdown"), OmValue::Bool(false));
}

#[test]
fn relative_references_start_from_the_active_cell() {
    let mut book = Book::new(&["1|2"]);
    book.select("B2");
    book.validate("C4:C6", &[n(CUSTOM), MISSING, MISSING, t("=A2>$A$1")]);
    // Two columns to the left of the cell and in its row.
    assert!(
        book.sheet_xml()
            .contains(r#"sqref="C4:C6"><formula1>B4&gt;$A$1</formula1>"#),
        "{}",
        book.sheet_xml()
    );
    assert_eq!(book.rule("C4:C6"), "=A2>$A$1");
    book.select("C5");
    assert_eq!(book.rule("C6"), "=B5>$A$1");

    let validation = book.validation("C5");
    book.call(
        validation,
        "Modify",
        &[MISSING, MISSING, MISSING, t("=D5=\"(it's [ok])\"")],
    );
    let xml = book.sheet_xml();
    for expected in [
        r#"sqref="C4 C6"><formula1>B4&gt;$A$1</formula1>"#,
        r#"sqref="C5"><formula1>D5="(it's [ok])"</formula1>"#,
    ] {
        assert!(xml.contains(expected), "missing {expected} in {xml}");
    }
}

#[test]
fn parts_of_a_validated_range_are_changed_and_deleted() {
    let mut book = book_of(
        r#"<sheetData/><dataValidations count="1" disablePrompts="1"><dataValidation type="decimal" operator="greaterThan" showErrorMessage="1" sqref="B2:B9" xr:uid="{1}" xmlns:xr="r"><formula1>$A2</formula1></dataValidation></dataValidations>"#,
    );
    let part = book.validation("B4:B5");
    book.call(part, "Delete", &[]);
    let xml = book.sheet_xml();
    assert!(
        xml.contains(r#"<dataValidations count="1" disablePrompts="1"><dataValidation type="decimal" operator="greaterThan" showErrorMessage="1" sqref="B2:B3 B6:B9" xr:uid="{1}" xmlns:xr="r"><formula1>$A2</formula1></dataValidation>"#),
        "{xml}"
    );
    assert_eq!(book.rule("B4"), "");
    assert_eq!(book.rule("B3:B4"), "");

    let part = book.validation("B8:B9");
    book.call(
        part,
        "Modify",
        &[MISSING, n(3.0), n(NOT_BETWEEN), MISSING, t("=$A8*2")],
    );
    // From A1, which is the active cell, the first cell of the range is seven rows down.
    let xml = book.sheet_xml();
    for expected in [
        r#"sqref="B2:B3 B6:B7" xr:uid"#,
        r#"<dataValidation type="decimal" errorStyle="information" operator="notBetween" showErrorMessage="1" sqref="B8:B9"><formula1>$A8</formula1><formula2>$A15*2</formula2></dataValidation></dataValidations>"#,
    ] {
        assert!(xml.contains(expected), "missing {expected} in {xml}");
    }

    // Without a second operand and as another kind.
    let part = book.validation("B8:B9");
    book.call(part, "Modify", &[MISSING, MISSING, n(GREATER)]);
    assert_eq!(book.get(part, "Formula2"), t(""));
    book.call(part, "Modify", &[n(0.0)]);
    assert_eq!(book.get(part, "Formula1"), t(""));
    assert_eq!(book.get(part, "Type"), n(0.0));

    let all = book.validation("A:C");
    book.call(all, "Delete", &[]);
    let xml = book.sheet_xml();
    assert!(!xml.contains("dataValidation"), "{xml}");
}

#[test]
fn arguments_that_do_not_make_a_validation_are_refused() {
    let mut book = Book::new(&["1"]);
    book.validate("B2:B3", &[n(0.0)]);
    let before = book.sheet_xml();
    let long = "x".repeat(256);
    for args in [
        &[MISSING][..],
        &[n(8.0)],
        &[n(WHOLE), n(4.0), n(GREATER), t("1")],
        &[n(WHOLE), MISSING, n(9.0), t("1")],
        &[n(WHOLE), MISSING, n(GREATER)],
        &[n(WHOLE), MISSING, n(BETWEEN), t("1")],
        &[n(WHOLE), MISSING, n(GREATER), t("one")],
        &[n(LIST)],
        &[n(LIST), MISSING, MISSING, t(&long)],
        &[n(LIST), MISSING, MISSING, t("=Table1[Name]")],
        &[n(LIST), MISSING, MISSING, t("={1,2}")],
        &[n(CUSTOM), MISSING, MISSING, t("=(A1")],
        &[n(CUSTOM), MISSING, MISSING, t("=")],
        &[n(CUSTOM), MISSING, MISSING, t("A1>0")],
        &[n(0.0), MISSING, MISSING, MISSING, MISSING, MISSING],
    ] {
        assert_eq!(
            book.validation_error("A1", "Add", args),
            OmErrorCode::InvalidArgument,
            "{args:?}"
        );
    }
    // Some cells have a validation already, and others have none to modify.
    assert_eq!(
        book.validation_error("A3:B3", "Add", &[n(0.0)]),
        OmErrorCode::InvalidState
    );
    assert_eq!(
        book.validation_error("A3:B3", "Modify", &[n(0.0)]),
        OmErrorCode::InvalidState
    );
    let none = book.validation("A3");
    for member in ["Type", "Formula1", "InputTitle"] {
        let error = book.runtime.dispatch_get(none, member, &[]);
        assert_eq!(
            error.expect_err(member).code,
            OmErrorCode::InvalidState,
            "{member}"
        );
    }
    let some = book.validation("B2");
    for (member, value) in [
        ("InputTitle", t(&"x".repeat(33))),
        ("ErrorMessage", t(&long)),
        ("IMEMode", n(11.0)),
    ] {
        let error = book.runtime.dispatch_set(some, member, value, &[]);
        assert_eq!(
            error.expect_err(member).code,
            OmErrorCode::InvalidArgument,
            "{member}"
        );
    }
    assert_eq!(book.sheet_xml(), before);
}

#[test]
fn value_tells_whether_a_cell_meets_its_validation() {
    let mut book = Book::new(&["5|Tea|5.5||x", "11|tea|-1|=1/0|TRUE", "|Milk"]);
    assert!(book.accepts("A1"), "a cell without a validation");
    let ruled = |book: &mut Book, address: &str, args: &[OmValue]| {
        book.validate(address, args);
        let accepts = book.accepts(address);
        let validation = book.validation(address);
        book.call(validation, "Delete", &[]);
        accepts
    };
    for (address, args, expected) in [
        (
            "A1",
            vec![n(WHOLE), MISSING, n(BETWEEN), t("1"), t("10")],
            true,
        ),
        (
            "A2",
            vec![n(WHOLE), MISSING, n(BETWEEN), t("1"), t("10")],
            false,
        ),
        (
            "A2",
            vec![n(WHOLE), MISSING, n(NOT_BETWEEN), t("1"), t("10")],
            true,
        ),
        (
            "A1",
            vec![n(WHOLE), MISSING, n(NOT_EQUAL), t("=$A$1")],
            false,
        ),
        ("C1", vec![n(WHOLE), MISSING, n(GREATER), t("1")], false),
        ("C1", vec![n(DECIMAL), MISSING, n(GREATER), t("1")], true),
        ("B1", vec![n(DECIMAL), MISSING, n(GREATER), t("1")], false),
        (
            "C1",
            vec![n(DATE), MISSING, n(GREATER), t("1/2/1900")],
            true,
        ),
        (
            "C1",
            vec![n(DATE), MISSING, n(GREATER), t("1/8/1900")],
            false,
        ),
        (
            "B3",
            vec![n(TEXT_LENGTH), MISSING, n(LESS_OR_EQUAL), t("4")],
            true,
        ),
        (
            "B3",
            vec![n(TEXT_LENGTH), MISSING, n(LESS_OR_EQUAL), t("3")],
            false,
        ),
        // Typed lists go by the spelling, and lists in cells do not.
        ("B1", vec![n(LIST), MISSING, MISSING, t("Tea, Milk")], true),
        ("B2", vec![n(LIST), MISSING, MISSING, t("Tea, Milk")], false),
        ("A1", vec![n(LIST), MISSING, MISSING, t("4,5,6")], true),
        ("A2", vec![n(LIST), MISSING, MISSING, t("4,5,6")], false),
        ("B2", vec![n(LIST), MISSING, MISSING, t("=$B$1")], true),
        ("A1", vec![n(LIST), MISSING, MISSING, t("=$A$1:$A$2")], true),
        (
            "B3",
            vec![n(LIST), MISSING, MISSING, t("=$A$1:$B$2")],
            false,
        ),
        ("D1", vec![n(LIST), MISSING, MISSING, t("a,b")], false),
        ("A1", vec![n(CUSTOM), MISSING, MISSING, t("=A1<6")], true),
        ("A1", vec![n(CUSTOM), MISSING, MISSING, t("=A1>6")], false),
        ("A1", vec![n(CUSTOM), MISSING, MISSING, t("=1/0")], false),
        (
            "A1",
            vec![n(CUSTOM), MISSING, MISSING, t("=ISTEXT(B1)")],
            true,
        ),
        // An empty cell is ignored.
        ("D1", vec![n(WHOLE), MISSING, n(GREATER), t("1")], true),
    ] {
        assert_eq!(
            ruled(&mut book, address, &args),
            expected,
            "{address} {args:?}"
        );
    }

    // An empty cell that is not ignored counts as 0.
    for (first, expected) in [("0", true), ("1", false)] {
        book.validate("D1:D2", &[n(WHOLE), MISSING, n(BETWEEN), t(first), t("9")]);
        let validation = book.validation("D1:D2");
        book.set(validation, "IgnoreBlank", OmValue::Bool(false));
        assert_eq!(book.accepts("D1:D2"), expected, "{first}");
        book.call(validation, "Delete", &[]);
    }
    // The formula of a later cell of the range moves along.
    book.select("C1");
    book.validate("C1:C2", &[n(CUSTOM), MISSING, MISSING, t("=A1>10")]);
    assert!(!book.accepts("C1:C2"));
    assert!(book.accepts("C2"));
}

#[test]
fn copies_bring_their_validations_and_cuts_move_them() {
    let sheet = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><dataValidations count="2"><dataValidation type="whole" operator="greaterThan" sqref="A1:A2"><formula1>$C1</formula1></dataValidation><dataValidation type="list" sqref="E1:F9"><formula1>"x,y"</formula1></dataValidation></dataValidations>"#;
    let rules = |book: &mut Book, cells: &[&str]| {
        cells
            .iter()
            .map(|cell| book.rule(cell))
            .collect::<Vec<_>>()
            .join(" ")
    };
    // The third row of the source has no validation, and the copy takes off the one there.
    let mut book = book_of(sheet);
    book.set_value("Z1", n(0.0));
    let (source, target) = (book.range("A1:A3"), book.range("E5"));
    book.call(source, "Copy", &[OmValue::Object(target)]);
    book.select("E5");
    assert_eq!(
        rules(&mut book, &["E4", "E5", "E6", "E7", "E8", "F6"]),
        "x,y =$C5 =$C5  x,y x,y"
    );
    let xml = book.sheet_xml();
    assert!(
        xml.contains(r#"sqref="A1:A2 E5:E6"><formula1>$C1<"#),
        "{xml}"
    );

    for (paste, expected) in [
        (-4104.0, "=$C5"), // xlPasteAll
        (6.0, "=$C5"),     // xlPasteValidation
        (7.0, "=$C5"),     // xlPasteAllExceptBorders
        (-4122.0, "x,y"),  // xlPasteFormats
        (-4163.0, "x,y"),  // xlPasteValues
        (-4123.0, "x,y"),  // xlPasteFormulas
    ] {
        let mut book = book_of(sheet);
        book.set_value("E5", n(7.0));
        let (source, target) = (book.range("A1"), book.range("E5"));
        book.call(source, "Copy", &[]);
        book.call(target, "PasteSpecial", &[n(paste)]);
        book.select("E5");
        assert_eq!(book.rule("E5"), expected, "{paste}");
        let kept = matches!(paste as i32, 6 | -4122);
        assert_eq!(book.value("E5"), n(if kept { 7.0 } else { 1.0 }), "{paste}");
    }

    // Blank cells that are skipped leave the validation there, and turned cells keep their own.
    let mut book = book_of(sheet);
    let (source, target) = (book.range("A1:A2"), book.range("E5"));
    book.call(source, "Copy", &[]);
    book.call(
        target,
        "PasteSpecial",
        &[n(-4104.0), MISSING, OmValue::Bool(true)],
    );
    assert_eq!(rules(&mut book, &["E5", "E6"]), "=$C1 x,y");
    let source = book.range("A1:A3");
    let target = book.range("E7");
    book.call(source, "Copy", &[]);
    book.call(
        target,
        "PasteSpecial",
        &[n(-4104.0), MISSING, MISSING, OmValue::Bool(true)],
    );
    assert_eq!(
        rules(&mut book, &["E7", "F7", "G7", "E8"]),
        "=$C1 =$C1  x,y"
    );

    let mut book = book_of(sheet);
    let (source, target) = (book.range("E1:E3"), book.range("A2"));
    book.call(source, "Cut", &[OmValue::Object(target)]);
    assert_eq!(
        rules(&mut book, &["A1", "A2:A4", "E1:E3", "E4", "F1"]),
        "=$C1 x,y  x,y x,y"
    );

    let mut book = book_of(sheet);
    let filled = book.range("A2:C4");
    book.call(filled, "FillDown", &[]);
    let filled = book.range("D1:F1");
    book.call(filled, "FillRight", &[]);
    let filled = book.range("E8:E9");
    book.call(filled, "FillUp", &[]);
    assert_eq!(
        rules(&mut book, &["A1:A4", "A5", "D1:F1", "E2:F9"]),
        "=$C1   x,y"
    );

    let cleared = book.range("A2,F2:F3");
    book.call(cleared, "ClearContents", &[]);
    book.call(cleared, "ClearFormats", &[]);
    assert_eq!(rules(&mut book, &["A2", "F2:F3"]), "=$C1 x,y");
    book.call(cleared, "Clear", &[]);
    assert_eq!(
        rules(&mut book, &["A1", "A2", "F2:F3", "A3"]),
        "=$C1   =$C1"
    );
}

#[test]
fn a_validation_that_names_a_worksheet_stays_in_its_workbook() {
    let sheet = r#"<sheetData/><dataValidations count="2"><dataValidation type="list" sqref="A1"><formula1>Sheet1!$C$1:$C$3</formula1></dataValidation><dataValidation type="list" sqref="A2"><formula1>$C$1:$C$3</formula1></dataValidation></dataValidations>"#;
    let mut book = book_of(sheet);
    let other = book
        .runtime
        .open_workbook(OpenWorkbookSpec {
            bytes: synthetic_workbook_bytes(),
            format_hint: Some(FileFormat::Xlsx),
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .expect("other workbook");
    let first = |book: &mut Book| {
        expect_object_handle(
            book.runtime
                .dispatch_get(other.0, "Worksheets", &[n(1.0)])
                .expect("worksheet"),
        )
    };
    let target = first(&mut book);
    let target = expect_object_handle(
        book.runtime
            .dispatch_invoke(target, "Range", &[t("H20")])
            .expect("range"),
    );
    let source = book.range("A1");
    let error = book
        .runtime
        .dispatch_invoke(source, "Copy", &[OmValue::Object(target)])
        .expect_err("a rule about another worksheet");
    assert_eq!(error.code, OmErrorCode::Unsupported);
    let source = book.range("A2");
    book.call(source, "Copy", &[OmValue::Object(target)]);
    let validation = book.object(target, "Validation");
    assert_eq!(book.get(validation, "Formula1"), t("=$C$1:$C$3"));
}

#[test]
fn validations_in_extensions_and_alternatives_are_edited_in_place() {
    let sheet = r#"<sheetData/><dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="A1:A9"><mc:AlternateContent xmlns:x12ac="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x12ac"><x12ac:list>"a,b",c</x12ac:list></mc:Choice><mc:Fallback><formula1>"a,b,c"</formula1></mc:Fallback></mc:AlternateContent></dataValidation></dataValidations><extLst><ext uri="{other}"><a xmlns="b"/></ext><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1" xr:uid="{2}" xmlns:xr="r"><x14:formula1><xm:f>Sheet1!$H$1:$H$2</xm:f></x14:formula1><xm:sqref>B1:B9</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#;
    let mut book = book_of(sheet);
    assert_eq!(book.rule("A1:A9"), "a,b,c");
    assert_eq!(book.rule("B1:B9"), "=Sheet1!$H$1:$H$2");
    let part = book.validation("A1:B1");
    book.call(part, "Delete", &[]);
    let xml = book.sheet_xml();
    for expected in [
        r#"sqref="A2:A9"><mc:AlternateContent"#,
        r#"<x12ac:list>"a,b",c</x12ac:list>"#,
        r#"xr:uid="{2}" xmlns:xr="r"><x14:formula1><xm:f>Sheet1!$H$1:$H$2</xm:f></x14:formula1><xm:sqref>B2:B9</xm:sqref>"#,
    ] {
        assert!(xml.contains(expected), "missing {expected} in {xml}");
    }

    let part = book.validation("B5");
    book.set(part, "InputTitle", t("Pick"));
    let part = book.validation("A5");
    book.set(part, "InputTitle", t("Pick"));
    let (package, mut again) = book.reopened();
    let xml = text(&package, SHEET);
    for expected in [
        r#"<dataValidations count="2">"#,
        r#"sqref="A2:A4 A6:A9"><mc:Alt"#,
        r#"promptTitle="Pick" sqref="A5"><formula1>"a,b,c"</formula1>"#,
        r#"<ext uri="{other}"><a xmlns="b"/></ext>"#,
        r#"<x14:dataValidations count="2""#,
        r#"<xm:sqref>B2:B4 B6:B9</xm:sqref>"#,
        r#"promptTitle="Pick"><x14:formula1><xm:f>Sheet1!$H$1:$H$2</xm:f></x14:formula1><xm:sqref>B5</xm:sqref>"#,
    ] {
        assert!(xml.contains(expected), "missing {expected} in {xml}");
    }
    assert_eq!(again.rule("B5"), "=Sheet1!$H$1:$H$2");

    let all = again.validation("A:B");
    again.call(all, "Delete", &[]);
    let xml = again.sheet_xml();
    assert!(
        xml.ends_with(r#"<extLst><ext uri="{other}"><a xmlns="b"/></ext></extLst></worksheet>"#),
        "{xml}"
    );
}
