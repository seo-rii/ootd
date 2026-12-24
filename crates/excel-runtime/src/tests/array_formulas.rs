//! `Ctrl+Shift+Enter` arrays, dynamic arrays, and data tables whose cells are copied, moved,
//! filled, sorted, and replaced, and the members of `Range` about them.

use super::real_file_shapes::text;
use super::tables::{Book, n, t};
use super::*;
use crate::{XL_PASTE_ALL, XL_PASTE_FORMATS, XL_PASTE_FORMULAS, XL_PASTE_VALUES};

const SHEET: &str = "xl/worksheets/sheet1.xml";

impl Book {
    fn enter_array(&mut self, address: &str, formula: &str) {
        let range = self.range(address);
        self.set(range, "FormulaArray", t(formula));
    }

    fn spill(&mut self, address: &str, formula: &str) {
        let range = self.range(address);
        self.set(range, "Formula2", t(formula));
    }

    fn array_member(&mut self, address: &str, member: &str) -> OmValue {
        let range = self.range(address);
        self.get(range, member)
    }

    fn array_address(&mut self, address: &str, member: &str) -> String {
        let range = self.range(address);
        self.address(range, member)
    }

    fn array_refusal(
        &mut self,
        address: &str,
        member: &str,
        value: Option<OmValue>,
    ) -> office_common::OmError {
        let range = self.range(address);
        let refused = match value {
            Some(value) => self.runtime.dispatch_set(range, member, value, &[]),
            None => self.runtime.dispatch_get(range, member, &[]).map(|_| ()),
        };
        refused.expect_err(member)
    }
}

/// Numbers in A1:B3, `{=A1:B2*10}` in D1:E2, `{=SUM(A1:B1*A1:B1)}` in G1, and a formula in D5 that
/// spills to E6.
fn book() -> Book {
    let mut book = Book::new(&["1|2", "3|4", "5|6"]);
    book.enter_array("D1:E2", "=A1:B2*10");
    book.enter_array("G1", "=SUM(A1:B1*A1:B1)");
    book.spill("D5", "=A1:B2*100");
    book.calculate();
    assert_eq!(book.values("D1:E2"), "10|20/30|40");
    assert_eq!(book.values("D5:E6"), "100|200/300|400");
    assert_eq!(book.value("G1"), n(5.0));
    book
}

impl Book {
    fn values(&mut self, address: &str) -> String {
        let range = self.range(address);
        let shown = |value: &OmValue| match value {
            OmValue::Text(text) => text.clone(),
            OmValue::Number(number) => number.to_string(),
            OmValue::Empty => String::new(),
            other => format!("{other:?}"),
        };
        match self.get(range, "Value") {
            OmValue::Array(array) => {
                let rows = array.values.chunks(array.cols);
                let rows = rows.map(|row| row.iter().map(shown).collect::<Vec<_>>().join("|"));
                rows.collect::<Vec<_>>().join("/")
            }
            value => shown(&value),
        }
    }
}

#[test]
fn an_array_formula_is_entered_and_read() {
    let mut book = book();
    // Every cell of an array has its formula.
    assert_eq!(
        book.grid("D1:E2"),
        "=A1:B2*10|=A1:B2*10/=A1:B2*10|=A1:B2*10"
    );
    assert_eq!(
        book.array_member("D1:E2", "HasFormula"),
        OmValue::Bool(true)
    );
    assert_eq!(book.array_member("E2", "FormulaArray"), t("=A1:B2*10"));
    assert_eq!(book.array_member("D1:E2", "FormulaArray"), t("=A1:B2*10"));
    assert_eq!(
        book.array_member("G1", "FormulaArray"),
        t("=SUM(A1:B1*A1:B1)")
    );
    for address in ["A1", "D1:F2", "F1:G1"] {
        assert_eq!(book.array_member(address, "FormulaArray"), OmValue::Null);
    }

    for (address, has) in [
        ("D1", OmValue::Bool(true)),
        ("D1:E2", OmValue::Bool(true)),
        ("G1", OmValue::Bool(true)),
        ("A1:B3", OmValue::Bool(false)),
        ("D1:D3", OmValue::Null),
    ] {
        assert_eq!(book.array_member(address, "HasArray"), has, "{address}");
    }
    for address in ["D1", "E2", "D2:E3"] {
        assert_eq!(book.array_address(address, "CurrentArray"), "D1:E2");
    }
    assert_eq!(book.array_address("G1", "CurrentArray"), "G1");
    let error = book.array_refusal("A1", "CurrentArray", None);
    assert_eq!(error.code, OmErrorCode::InvalidState);

    let (package, mut again) = book.reopened();
    let xml = text(&package, SHEET);
    assert!(
        xml.contains(r#"<f t="array" ref="D1:E2">A1:B2*10</f>"#),
        "{xml}"
    );
    assert!(
        xml.contains(r#"<f t="array" ref="G1">SUM(A1:B1*A1:B1)</f>"#),
        "{xml}"
    );
    assert_eq!(again.array_address("E1", "CurrentArray"), "D1:E2");
    assert_eq!(again.values("D1:E2"), "10|20/30|40");
}

#[test]
fn an_array_formula_is_given_in_either_style() {
    let mut book = Book::new(&["1|2", "3|4"]);
    book.enter_array("D1:E2", "=R1C1:R2C2*RC[-2]");
    assert_eq!(book.array_member("D1", "FormulaArray"), t("=$A$1:$B$2*B1"));
    // Text and names that look like references of the other style are left alone.
    book.enter_array("G1", r#"=SUM(A1:B2)&"R1C1""#);
    assert_eq!(
        book.array_member("G1", "FormulaArray"),
        t(r#"=SUM(A1:B2)&"R1C1""#)
    );

    // The new formula takes the place of the old one, and values that of both.
    book.enter_array("D1:E2", "=A1:B2+1");
    book.calculate();
    assert_eq!(book.values("D1:E2"), "2|3/4|5");
    book.set_value("D1:E2", n(7.0));
    assert_eq!(book.array_member("D1:E2", "HasArray"), OmValue::Bool(false));
    assert_eq!(book.values("D1:E2"), "7|7/7|7");
    // An ordinary formula in the cell of an array is no array.
    book.set_formula("G1", "=SUM(A1:B2)");
    assert_eq!(book.array_member("G1", "HasArray"), OmValue::Bool(false));

    let long = format!("=SUM({})", vec!["A1"; 90].join(","));
    let error = book.array_refusal("G1", "FormulaArray", Some(t(&long)));
    assert_eq!(error.code, OmErrorCode::InvalidArgument);
    let error = book.array_refusal("G1", "FormulaArray", Some(n(4.0)));
    assert_eq!(error.code, OmErrorCode::Unsupported);
    let error = book.array_refusal("G1", "HasArray", Some(OmValue::Bool(true)));
    assert_eq!(error.code, OmErrorCode::Unsupported);
}

#[test]
fn an_array_over_several_cells_needs_cells_of_its_own() {
    let mut book = Book::new(&["Name|Value", "a|1", "b|2"]);
    let merged = book.range("D1:E1");
    book.call(merged, "Merge", &[]);
    let error = book.array_refusal("D1", "FormulaArray", Some(t("=SUM(B2:B3)")));
    assert!(error.message.contains("merged"), "{error:?}");
    book.add_table("A1:B3", 1.0);
    let error = book.array_refusal("B2:B3", "FormulaArray", Some(t("=ROW(B2:B3)")));
    assert!(error.message.contains("table"), "{error:?}");
    book.enter_array("B2", "=SUM(LEN(A2:A3))");
    book.calculate();
    assert_eq!(book.value("B2"), n(2.0));
}

#[test]
fn a_part_of_an_array_does_not_change() {
    let mut book = book();
    for (address, member, value) in [
        ("D1", "Value", n(1.0)),
        ("E2:F2", "Formula", t("=1")),
        ("D1:D2", "FormulaArray", t("=A1:A2")),
        ("E6", "Value", n(1.0)),
    ] {
        let error = book.array_refusal(address, member, Some(value));
        assert_eq!(error.code, OmErrorCode::InvalidState, "{address}");
    }
    for (address, member) in [("D2:E2", "ClearContents"), ("E1:F9", "Clear")] {
        let range = book.range(address);
        let refused = book.runtime.dispatch_invoke(range, member, &[]);
        assert_eq!(
            refused.expect_err(address).code,
            OmErrorCode::InvalidState,
            "{address}"
        );
    }
    assert_eq!(book.values("D1:E2"), "10|20/30|40");

    // `Range.CurrentArray.ClearContents` takes the whole array away.
    let cell = book.range("E2");
    let array = book.object(cell, "CurrentArray");
    book.call(array, "ClearContents", &[]);
    assert_eq!(book.values("D1:E2"), "|/|");
    assert_eq!(book.array_member("D1:E2", "HasArray"), OmValue::Bool(false));
    // The first cell of a dynamic array takes its results along.
    let anchor = book.range("D5");
    book.call(anchor, "ClearContents", &[]);
    assert_eq!(book.values("D5:E6"), "|/|");
    let all = book.object(book.sheet, "Cells");
    book.call(all, "Clear", &[]);
    assert_eq!(book.values("A1:G3"), ["||||||"; 3].join("/"));
}

#[test]
fn results_of_dynamic_arrays_tell_where_they_come_from() {
    let mut book = book();
    for (address, has) in [
        ("D5", OmValue::Bool(true)),
        ("E6", OmValue::Bool(true)),
        ("D5:E6", OmValue::Bool(true)),
        ("A1", OmValue::Bool(false)),
        ("D1:E2", OmValue::Bool(false)),
        ("D4:D5", OmValue::Null),
    ] {
        assert_eq!(book.array_member(address, "HasSpill"), has, "{address}");
    }
    assert_eq!(book.array_address("E6", "SpillParent"), "D5");
    assert_eq!(book.array_address("D5", "SpillParent"), "D5");
    assert_eq!(book.array_address("D5", "SpillingToRange"), "D5:E6");
    for (address, member) in [
        ("E6", "SpillingToRange"),
        ("A1", "SpillingToRange"),
        ("A1", "SpillParent"),
        ("D1", "SpillParent"),
    ] {
        let error = book.array_refusal(address, member, None);
        assert_eq!(error.code, OmErrorCode::InvalidState, "{address}");
    }
    for member in ["HasArray", "CurrentArray", "FormulaArray"] {
        let error = book.array_refusal("D5", member, None);
        assert_eq!(error.code, OmErrorCode::Unsupported, "{member}");
    }
    // The cells beside the formula have values.
    assert_eq!(book.grid("D5:E6"), "=A1:B2*100|200/300|400");
}

#[test]
fn a_copy_has_arrays_of_its_own() {
    let mut book = book();
    book.copy_to("D1:G6", "D11");
    assert_eq!(book.array_member("E12", "FormulaArray"), t("=A11:B12*10"));
    assert_eq!(
        book.array_member("G11", "FormulaArray"),
        t("=SUM(A11:B11*A11:B11)")
    );
    assert_eq!(book.array_address("E12", "CurrentArray"), "D11:E12");
    assert_eq!(book.array_address("E16", "SpillParent"), "D15");
    // What the copies show changes with the next calculation.
    assert_eq!(book.values("D11:E12"), "10|20/30|40");
    book.set_value("A11:B12", n(2.0));
    book.calculate();
    assert_eq!(book.values("D11:E12"), "20|20/20|20");
    assert_eq!(book.values("D15:E16"), "200|200/200|200");
    assert_eq!(book.value("G11"), n(8.0));
    assert_eq!(book.values("D1:E2"), "10|20/30|40");

    let (package, mut again) = book.reopened();
    let xml = text(&package, SHEET);
    assert!(
        xml.contains(r#"<f t="array" ref="D11:E12">A11:B12*10</f>"#),
        "{xml}"
    );
    assert_eq!(again.array_address("E12", "CurrentArray"), "D11:E12");
    assert_eq!(again.array_address("E16", "SpillParent"), "D15");

    // One cell with a formula fills several, each with an array formula of its own.
    book.copy_to("G1", "H1:H3");
    for (address, formula) in [("H1", "=SUM(B1:C1*B1:C1)"), ("H3", "=SUM(B3:C3*B3:C3)")] {
        assert_eq!(book.array_member(address, "FormulaArray"), t(formula));
        assert_eq!(book.array_address(address, "CurrentArray"), address);
    }
    book.calculate();
    assert_eq!(book.values("H1:H3"), "4/16/36");
}

#[test]
fn a_formula_without_all_of_its_results_spills_anew() {
    let mut book = book();
    book.set_value("I5:J6", n(9.0));
    book.copy_to("D5", "I5");
    // The cells beside the copy are in the way until something moves them.
    assert_eq!(book.values("I5:J6"), "100|9/9|9");
    let rest = book.range("I6:J6");
    book.call(rest, "ClearContents", &[]);
    let rest = book.range("J5");
    book.call(rest, "ClearContents", &[]);
    book.set_value("F1:G2", n(1.0));
    book.calculate();
    assert_eq!(book.values("I5:J6"), "100|100/100|100");
    assert_eq!(book.array_address("I5", "SpillingToRange"), "I5:J6");

    // With a part of its results, these are filled again, not copied.
    book.copy_to("D5:D6", "I15");
    assert_eq!(book.values("I15:J16"), "100|/|");
    assert_eq!(book.grid("I15"), "=F11:G12*100");
    // Results alone are values.
    book.copy_to("D6:E6", "I20");
    assert_eq!(book.grid("I20:J20"), "300|400");
    assert_eq!(
        book.array_member("I20:J20", "HasSpill"),
        OmValue::Bool(false)
    );
}

#[test]
fn values_and_formats_are_pasted_from_and_onto_arrays() {
    let mut book = book();
    // A part of an array has values, but no formula of its own.
    book.copy_mode("D2:E2");
    book.paste_as("I1", XL_PASTE_VALUES);
    assert_eq!(book.grid("I1:J1"), "30|40");
    let target = book.range("I2");
    for kind in [XL_PASTE_ALL, XL_PASTE_FORMULAS] {
        let refused = book
            .runtime
            .dispatch_invoke(target, "PasteSpecial", &[n(kind.into())]);
        let error = refused.expect_err("a part of an array");
        assert_eq!(error.code, OmErrorCode::Unsupported);
        assert!(error.message.contains("R1C4"), "{error:?}");
    }
    book.copy_mode("D5:E6");
    book.paste_as("I5", XL_PASTE_VALUES);
    assert_eq!(book.grid("I5:J6"), "100|200/300|400");
    assert_eq!(book.array_member("I5:J6", "HasSpill"), OmValue::Bool(false));

    // `Range.Value = Range.Value` leaves the results.
    let range = book.range("D5:E6");
    let values = book.get(range, "Value");
    book.set(range, "Value", values);
    assert_eq!(book.grid("D5:E6"), "100|200/300|400");
    assert_eq!(book.array_member("D5:E6", "HasSpill"), OmValue::Bool(false));

    // Formats go onto a part of an array, which stays what it is.
    let source = book.range("B3");
    let font = book.object(source, "Font");
    book.set(font, "Bold", OmValue::Bool(true));
    book.copy_mode("B3");
    book.paste_as("E2", XL_PASTE_FORMATS);
    assert_eq!(book.array_address("E2", "CurrentArray"), "D1:E2");
    let bold = |book: &mut Book, address: &str| {
        let range = book.range(address);
        let font = book.object(range, "Font");
        book.get(font, "Bold")
    };
    assert_eq!(bold(&mut book, "E2"), OmValue::Bool(true));
    assert_eq!(bold(&mut book, "D2"), OmValue::Bool(false));
    // Values do not.
    book.copy_mode("B3");
    let target = book.range("E2");
    let refused =
        book.runtime
            .dispatch_invoke(target, "PasteSpecial", &[n(XL_PASTE_VALUES.into())]);
    assert_eq!(refused.expect_err("values").code, OmErrorCode::InvalidState);
    // A copy over the whole array takes its place.
    book.copy_to("A1:B2", "D1");
    assert_eq!(book.grid("D1:E2"), "1|2/3|4");
    assert_eq!(book.array_member("D1:E2", "HasArray"), OmValue::Bool(false));
}

#[test]
fn a_cut_takes_whole_arrays_along() {
    let mut book = book();
    let move_to = |book: &mut Book, source: &str, target: &str| {
        let (source, target) = (book.range(source), book.range(target));
        book.runtime
            .dispatch_invoke(source, "Cut", &[OmValue::Object(target)])
    };
    move_to(&mut book, "D1:E2", "D11").expect("whole array");
    assert_eq!(book.values("D1:E2"), "|/|");
    assert_eq!(book.array_member("D11", "FormulaArray"), t("=A1:B2*10"));
    assert_eq!(book.array_address("E12", "CurrentArray"), "D11:E12");
    // Also onto a part of itself, and to another sheet.
    move_to(&mut book, "D11:E12", "E12").expect("overlap");
    assert_eq!(book.array_address("E12", "CurrentArray"), "E12:F13");
    assert_eq!(book.values("D11:F13"), "||/|10|20/|30|40");

    move_to(&mut book, "D5", "I5").expect("the formula");
    assert_eq!(book.values("D5:E6"), "|/|");
    assert_eq!(book.grid("I5"), "=A1:B2*100");
    book.calculate();
    assert_eq!(book.values("I5:J6"), "100|200/300|400");
    move_to(&mut book, "I5:J6", "I6").expect("the whole spill");
    assert_eq!(book.array_address("J7", "SpillParent"), "I6");
    book.calculate();
    assert_eq!(book.values("I5:J7"), "|/100|200/300|400");

    for address in ["E12:E13", "J7"] {
        let error = move_to(&mut book, address, "M1").expect_err(address);
        assert_eq!(error.code, OmErrorCode::InvalidState, "{address}");
    }
    let (_, mut again) = book.reopened();
    assert_eq!(again.array_address("F13", "CurrentArray"), "E12:F13");
    assert_eq!(again.array_address("J7", "SpillParent"), "I6");
}

#[test]
fn an_array_goes_to_another_workbook() {
    let mut book = book();
    let application = book.runtime.root_application();
    let workbooks = book.object(application, "Workbooks");
    let other = expect_object_handle(book.call(workbooks, "Add", &[]));
    let sheet = book.object(other, "ActiveSheet");
    let target = expect_object_handle(book.call(sheet, "Range", &[t("D1")]));
    let source = book.range("D1:E6");
    book.call(source, "Copy", &[OmValue::Object(target)]);
    let array = expect_object_handle(book.call(sheet, "Range", &[t("E2")]));
    assert_eq!(book.address(array, "CurrentArray"), "D1:E2");
    let result = expect_object_handle(book.call(sheet, "Range", &[t("E6")]));
    assert_eq!(book.address(result, "SpillParent"), "D5");
    assert_eq!(book.get(result, "Value"), n(400.0));
}

#[test]
fn formulas_of_one_cell_are_filled_replaced_and_sorted() {
    let mut book = Book::new(&["3|1", "1|1", "2|1"]);
    book.enter_array("D1", "=SUM(A1:B1*2)");
    book.spill("E1", "=SUM(A1:B1*3)");
    let range = book.range("D1:E3");
    book.call(range, "FillDown", &[]);
    book.calculate();
    assert_eq!(book.values("D1:E3"), "8|12/4|6/6|9");
    assert_eq!(book.array_address("D3", "CurrentArray"), "D3");
    assert_eq!(book.array_member("D3", "FormulaArray"), t("=SUM(A3:B3*2)"));

    // The text of an array formula changes, and it stays one.
    let range = book.range("D2:D3");
    book.call(range, "Replace", &[t("*2"), t("*20")]);
    assert_eq!(book.array_member("D2", "FormulaArray"), t("=SUM(A2:B2*20)"));
    book.calculate();
    assert_eq!(book.values("D1:D3"), "8/40/60");

    // Rows take their array formulas along when they are sorted.
    let range = book.range("A1:E3");
    let key = book.range("A1");
    book.call(range, "Sort", &[OmValue::Object(key), n(1.0)]);
    assert_eq!(book.grid("A1:A3"), "1/2/3");
    let formulas = ["=SUM(A1:B1*20)", "=SUM(A2:B2*20)", "=SUM(A3:B3*2)"];
    for (row, formula) in formulas.iter().enumerate() {
        let address = format!("D{}", row + 1);
        assert_eq!(book.array_member(&address, "FormulaArray"), t(formula));
    }
    book.calculate();
    assert_eq!(book.values("D1:E3"), "40|6/60|9/8|12");
    let (package, _) = book.reopened();
    let xml = text(&package, SHEET);
    assert!(
        xml.contains(r#"<f t="array" ref="D1">SUM(A1:B1*20)</f>"#),
        "{xml}"
    );

    // An array over several rows does not come apart.
    book.enter_array("G1:G2", "=A1:A2");
    let range = book.range("A1:G3");
    let refused = book
        .runtime
        .dispatch_invoke(range, "Sort", &[OmValue::Object(key), n(2.0)]);
    assert_eq!(refused.expect_err("array").code, OmErrorCode::InvalidState);
}

#[test]
fn a_filled_result_is_a_value() {
    let mut book = book();
    let down = book.range("D6:E8");
    book.call(down, "FillDown", &[]);
    assert_eq!(book.grid("D6:E8"), "300|400/300|400/300|400");
    let up = book.range("I5:I7");
    book.copy_to("D5", "I7");
    book.call(up, "FillUp", &[]);
    assert_eq!(book.grid("I5:I7"), "=F1:G2*100/=F2:G3*100/=F3:G4*100");
}
