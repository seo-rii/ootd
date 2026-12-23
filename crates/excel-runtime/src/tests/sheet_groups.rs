//! Several sheets at once: `Sheets(Array("Plan", "Data"))` and what is selected together.

use super::real_file_shapes::text;
use super::tables::{Book, n, t};
use super::windows::three_sheets;
use super::*;

const MISSING: OmValue = OmValue::Missing;

fn array(values: impl IntoIterator<Item = OmValue>) -> OmValue {
    let values = values.into_iter().collect::<Vec<_>>();
    OmValue::Array(OmArray::new(1, values.len(), values).expect("array"))
}

fn named(names: &[&str]) -> OmValue {
    array(names.iter().map(|name| t(name)))
}

impl Book {
    fn group(&mut self, names: &[&str]) -> ObjectHandle {
        let group = self
            .runtime
            .dispatch_get(self.workbook.0, "Sheets", &[named(names)]);
        expect_object_handle(group.expect("Sheets(Array(...))"))
    }

    /// The names of the sheets of a collection in its order.
    fn names_in(&mut self, sheets: ObjectHandle) -> Vec<String> {
        let count = expect_number(self.get(sheets, "Count")) as u32;
        let names = (1..=count).map(|index| {
            let sheet = self.item(sheets, "Item", n(index.into()));
            expect_text(self.get(sheet, "Name"))
        });
        names.collect()
    }

    fn all_sheets(&mut self) -> Vec<String> {
        let sheets = self.object(self.workbook.0, "Sheets");
        self.names_in(sheets)
    }

    fn selected_together(&mut self) -> Vec<String> {
        let window = self.window();
        let sheets = self.object(window, "SelectedSheets");
        self.names_in(sheets)
    }

    fn value_on(&mut self, sheet: &str, address: &str) -> OmValue {
        let sheet = self.sheet_named(sheet);
        let cell = expect_object_handle(self.call(sheet, "Range", &[t(address)]));
        self.get(cell, "Value")
    }

    fn show_active(&mut self) {
        let workbook = self.object(self.application(), "ActiveWorkbook");
        self.workbook = WorkbookHandle(workbook);
    }
}

#[test]
fn an_array_picks_several_sheets() {
    let mut book = three_sheets();
    let group = book.group(&["sheet3", "Sheet1"]);
    assert_eq!(book.names_in(group), ["Sheet3", "Sheet1"]);
    assert_eq!(book.get(group, "Parent"), OmValue::Object(book.workbook.0));
    // Numbers are places among all sheets, and a group has places of its own.
    let sheets = book.object(book.workbook.0, "Worksheets");
    let group = book.item(sheets, "Item", array([n(2.0), t("Sheet3")]));
    assert_eq!(book.names_in(group), ["Sheet2", "Sheet3"]);
    let second = book.item(group, "Item", n(1.0));
    assert_eq!(book.get(second, "Name"), t("Sheet2"));
    let error = book.runtime.dispatch_invoke(group, "Item", &[t("Sheet1")]);
    assert_eq!(error.expect_err("not in it").code, OmErrorCode::NotFound);

    for wrong in [named(&["Sheet1", "Nowhere"]), array([n(4.0)]), array([])] {
        let picked = book.runtime.dispatch_invoke(sheets, "Item", &[wrong]);
        picked.expect_err("no such sheets");
    }
    // A sheet that is deleted takes the group along.
    book.set(book.application(), "DisplayAlerts", OmValue::Bool(false));
    book.call(second, "Delete", &[]);
    let count = book.runtime.dispatch_get(group, "Count", &[]);
    assert_eq!(count.expect_err("gone").code, OmErrorCode::NotFound);
}

#[test]
fn sheets_are_selected_together() {
    let mut book = three_sheets();
    let group = book.group(&["Sheet3", "Sheet1"]);
    book.call(group, "Select", &[]);
    assert_eq!(book.active_sheet(), "Sheet3");
    assert_eq!(book.selected_together(), ["Sheet1", "Sheet3"]);

    // Another one of them comes to the front without the others leaving.
    book.call(book.sheet, "Activate", &[]);
    assert_eq!(book.active_sheet(), "Sheet1");
    assert_eq!(book.selected_together(), ["Sheet1", "Sheet3"]);
    let (package, mut again) = book.reopened();
    for (sheet, is_selected) in [(1, true), (2, false), (3, true)] {
        let xml = text(&package, &format!("xl/worksheets/sheet{sheet}.xml"));
        assert_eq!(xml.contains("tabSelected=\"1\""), is_selected, "{xml}");
    }
    assert_eq!(again.selected_together(), ["Sheet1", "Sheet3"]);

    // More can join, and one that is not among them stands alone.
    let second = book.sheet_named("Sheet2");
    book.call(second, "Select", &[OmValue::Bool(false)]);
    assert_eq!(book.active_sheet(), "Sheet1");
    assert_eq!(book.selected_together(), ["Sheet1", "Sheet2", "Sheet3"]);
    book.call(second, "Select", &[]);
    assert_eq!(book.active_sheet(), "Sheet2");
    assert_eq!(book.selected_together(), ["Sheet2"]);
    book.call(group, "Select", &[]);
    book.call(second, "Activate", &[]);
    assert_eq!(book.selected_together(), ["Sheet2"]);

    // One that is hidden cannot be selected, and then none is.
    let third = book.sheet_named("Sheet3");
    book.set(third, "Visible", OmValue::Bool(false));
    let selected = book.runtime.dispatch_invoke(group, "Select", &[]);
    selected.expect_err("a hidden sheet");
    assert_eq!(book.selected_together(), ["Sheet2"]);
}

#[test]
fn groups_are_copied_and_moved_in_the_order_of_the_workbook() {
    let mut book = three_sheets();
    book.set_formula("B1", "=Sheet3!A1+Sheet2!A1");
    let second = book.sheet_named("Sheet2");
    let group = book.group(&["Sheet3", "Sheet1"]);
    book.call(group, "Copy", &[MISSING, OmValue::Object(second)]);
    let expected = ["Sheet1", "Sheet2", "Sheet1 (2)", "Sheet3 (2)", "Sheet3"];
    assert_eq!(book.all_sheets(), expected);
    let copy = book.sheet_named("Sheet1 (2)");
    let cell = expect_object_handle(book.call(copy, "Range", &[t("B1")]));
    // What the sheets say about each other, their copies say about the copies.
    assert_eq!(book.get(cell, "Formula"), t("='Sheet3 (2)'!A1+Sheet2!A1"));

    let group = book.group(&["Sheet3", "Sheet1 (2)"]);
    book.call(group, "Move", &[OmValue::Object(book.sheet)]);
    let expected = ["Sheet1 (2)", "Sheet3", "Sheet1", "Sheet2", "Sheet3 (2)"];
    assert_eq!(book.all_sheets(), expected);

    // Without a place they go to a new workbook together.
    let source = book.workbook;
    let group = book.group(&["Sheet3", "Sheet1"]);
    book.call(group, "Move", &[]);
    assert_eq!(book.all_sheets(), ["Sheet1 (2)", "Sheet2", "Sheet3 (2)"]);
    book.show_active();
    assert_ne!(book.workbook, source);
    assert_eq!(book.all_sheets(), ["Sheet3", "Sheet1"]);
    let moved = book.sheet_named("Sheet1");
    let cell = expect_object_handle(book.call(moved, "Range", &[t("B1")]));
    let formula = expect_text(book.get(cell, "Formula"));
    assert!(formula.starts_with("=Sheet3!A1+[1]Sheet2!"), "{formula}");
}

#[test]
fn groups_are_hidden_and_deleted_at_once() {
    let mut book = three_sheets();
    let hidden = OmValue::Bool(false);
    let all = book.group(&["Sheet1", "Sheet2", "Sheet3"]);
    let refused = book
        .runtime
        .dispatch_set(all, "Visible", hidden.clone(), &[]);
    refused.expect_err("some sheet stays visible");
    assert_eq!(book.get(all, "Visible"), n(-1.0));
    let group = book.group(&["Sheet1", "Sheet2"]);
    book.set(group, "Visible", hidden);
    assert_eq!(book.get(group, "Visible"), n(0.0));
    assert_eq!(book.get(all, "Visible"), OmValue::Null);
    assert_eq!(book.active_sheet(), "Sheet3");
    book.set(group, "Visible", OmValue::Bool(true));

    book.set(book.application(), "DisplayAlerts", OmValue::Bool(false));
    let refused = book.runtime.dispatch_invoke(all, "Delete", &[]);
    refused.expect_err("some sheet stays");
    assert_eq!(book.all_sheets(), ["Sheet1", "Sheet2", "Sheet3"]);
    assert_eq!(book.call(group, "Delete", &[]), OmValue::Bool(true));
    assert_eq!(book.all_sheets(), ["Sheet3"]);
}

#[test]
fn a_range_fills_the_same_place_on_other_sheets() {
    const CONTENTS: f64 = 2.0;
    const FORMATS: f64 = -4122.0;
    let mut book = three_sheets();
    book.set_value("A1", n(7.0));
    book.set_formula("B1", "=A1*2");
    let source = book.range("A1:B1");
    book.set(source, "NumberFormat", t("0.00"));
    let format_on = |book: &mut Book, sheet: &str| {
        let sheet = book.sheet_named(sheet);
        let cell = expect_object_handle(book.call(sheet, "Range", &[t("B1")]));
        expect_text(book.get(cell, "NumberFormat"))
    };

    let group = book.group(&["Sheet1", "Sheet2"]);
    let place = OmValue::Object(source);
    book.call(group, "FillAcrossSheets", &[place.clone(), n(CONTENTS)]);
    assert_eq!(book.value_on("Sheet2", "A1"), n(7.0));
    assert_eq!(format_on(&mut book, "Sheet2"), "General");
    assert_eq!(book.value_on("Sheet3", "A1"), OmValue::Empty);

    let sheets = book.object(book.workbook.0, "Worksheets");
    book.call(sheets, "FillAcrossSheets", &[place.clone(), n(FORMATS)]);
    assert_eq!(format_on(&mut book, "Sheet2"), "0.00");
    assert_eq!(format_on(&mut book, "Sheet3"), "0.00");
    assert_eq!(book.value_on("Sheet3", "A1"), OmValue::Empty);

    book.call(sheets, "FillAcrossSheets", &[place.clone()]);
    let third = book.sheet_named("Sheet3");
    let cell = expect_object_handle(book.call(third, "Range", &[t("B1")]));
    assert_eq!(book.get(cell, "Formula"), t("=A1*2"));

    // The range is on one of the sheets.
    let others = book.group(&["Sheet2", "Sheet3"]);
    for (sheets, args) in [
        (others, vec![place.clone()]),
        (sheets, vec![place, n(5.0)]),
        (sheets, vec![t("A1")]),
        (sheets, Vec::new()),
    ] {
        let filled = book
            .runtime
            .dispatch_invoke(sheets, "FillAcrossSheets", &args);
        filled.expect_err("nothing to fill from");
    }
}
