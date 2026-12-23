//! `Range.Sort` and `Sort` objects from the object model to the saved file and back.

use super::real_file_shapes::text;
use super::tables::{Book, n, t};
use super::*;

const MISSING: OmValue = OmValue::Missing;
const SHEET: &str = "xl/worksheets/sheet1.xml";

impl Book {
    fn column(&mut self, col: char, first: u32, last: u32) -> Vec<OmValue> {
        (first..=last)
            .map(|row| self.value(&format!("{col}{row}")))
            .collect()
    }

    fn key(&mut self, address: &str) -> OmValue {
        OmValue::Object(self.range(address))
    }

    fn sort_error(&mut self, address: &str, args: &[OmValue]) -> OmErrorCode {
        let range = self.range(address);
        self.runtime
            .dispatch_invoke(range, "Sort", args)
            .expect_err(address)
            .code
    }
}

#[test]
fn values_of_all_kinds_have_their_order() {
    let mut book = Book::new(&["b", "10", "", "A", "2", "a-b", "ab", "_x", "1x"]);
    book.set_value("A10", OmValue::Bool(true));
    book.set_value("A11", OmValue::Bool(false));
    book.set_formula("A12", "=1/0");
    book.calculate();
    let range = book.range("A1:A12");
    let key = book.key("A1");
    book.call(range, "Sort", &[key.clone(), n(1.0)]);
    let ascending = [
        n(2.0),
        n(10.0),
        t("_x"),
        t("1x"),
        t("A"),
        t("ab"),
        t("a-b"),
        t("b"),
        OmValue::Bool(false),
        OmValue::Bool(true),
    ];
    assert_eq!(book.column('A', 1, 10), ascending);
    assert_eq!(book.formula("A11"), "=1/0");
    assert_eq!(book.value("A12"), OmValue::Empty);

    // Blank cells stay last.
    book.call(range, "Sort", &[key, n(2.0)]);
    let mut descending = ascending.to_vec();
    descending.reverse();
    assert_eq!(book.formula("A1"), "=1/0");
    assert_eq!(book.column('A', 2, 11), descending);
    assert_eq!(book.value("A12"), OmValue::Empty);
}

#[test]
fn formulas_and_formats_go_with_their_rows() {
    let mut book = Book::new(&["Name|Count|Twice|Rate", "b|1", "a|2", "c|3"]);
    for row in 2..=4 {
        book.set_formula(&format!("C{row}"), &format!("=B{row}*$F$1"));
        book.set_formula(&format!("D{row}"), &format!("=Sheet1!B{row}+B{row}"));
    }
    book.set_value("F1", n(2.0));
    let cell = book.range("A2");
    let font = book.object(cell, "Font");
    book.set(font, "Bold", OmValue::Bool(true));
    let range = book.range("A1:D4");
    let key = book.key("A1");
    let mut args = vec![key, n(1.0)];
    args.extend(vec![MISSING; 5]);
    args.push(n(1.0));
    book.call(range, "Sort", &args);
    assert_eq!(book.column('A', 1, 4), [t("Name"), t("a"), t("b"), t("c")]);
    assert_eq!(book.formula("C2"), "=B2*$F$1");
    assert_eq!(book.formula("C3"), "=B3*$F$1");
    // References with the name of a worksheet stay, which Excel does as well.
    assert_eq!(book.formula("D2"), "=Sheet1!B3+B2");
    assert_eq!(book.formula("D3"), "=Sheet1!B2+B3");
    let mut bold = |address: &str| {
        let cell = book.range(address);
        let font = book.object(cell, "Font");
        book.get(font, "Bold")
    };
    assert_eq!(bold("A2"), OmValue::Bool(false));
    assert_eq!(bold("A3"), OmValue::Bool(true));
    book.calculate();
    assert_eq!(book.column('C', 2, 4), [n(4.0), n(2.0), n(6.0)]);
}

#[test]
fn a_formula_is_saved_before_the_value_that_was_in_its_cell() {
    let book = Book::new(&["2", "1"]);
    let (_, mut book) = book.reopened();
    book.set_formula("A1", "=1+4");
    book.calculate();
    let (package, mut book) = book.reopened();
    let xml = text(&package, SHEET);
    assert!(xml.contains("<f>1+4</f><v>5</v>"), "{xml}");
    let range = book.range("A1:A2");
    book.call(range, "Sort", &[]);
    let (package, _) = book.reopened();
    let xml = text(&package, SHEET);
    assert!(xml.contains("<f>1+4</f><v>5</v>"), "{xml}");
    assert_eq!(xml.matches("<f>").count(), 1, "{xml}");
}

#[test]
fn hidden_rows_stay_where_they_are() {
    let mut book = Book::new(&["5", "4", "3", "2", "1"]);
    let hidden = book.range("2:2");
    book.set(hidden, "Hidden", OmValue::Bool(true));
    let range = book.range("A1:A5");
    book.call(range, "Sort", &[]);
    let expected = [n(1.0), n(4.0), n(2.0), n(3.0), n(5.0)];
    assert_eq!(book.column('A', 1, 5), expected);
}

#[test]
fn columns_can_be_sorted_from_left_to_right() {
    let mut book = Book::new(&["c|a|b", "1|2|3"]);
    let range = book.range("A1:C2");
    let mut args = vec![book.key("A1"), n(1.0)];
    args.extend(vec![MISSING; 8]);
    args.push(n(2.0));
    book.call(range, "Sort", &args);
    assert_eq!(book.value("A1"), t("a"));
    assert_eq!(book.value("A2"), n(2.0));
    assert_eq!(book.value("C1"), t("c"));
    assert_eq!(book.value("C2"), n(1.0));
}

#[test]
fn a_worksheet_sorts_with_an_object() {
    let mut book = Book::new(&[
        "Size|Count",
        "small|1",
        "large|2",
        "medium|3",
        "small|0",
        "other|9",
    ]);
    let sort = book.object(book.sheet, "Sort");
    let apply = |book: &mut Book| book.runtime.dispatch_invoke(sort, "Apply", &[]);
    assert_eq!(
        apply(&mut book).expect_err("no keys").code,
        OmErrorCode::InvalidState
    );
    let fields = book.object(sort, "SortFields");
    book.call(fields, "Clear", &[]);
    let key = book.key("A2:A6");
    let first = expect_object_handle(book.call(
        fields,
        "Add",
        &[key, n(0.0), n(1.0), t("small,medium,large")],
    ));
    let key = book.key("B2:B6");
    book.call(fields, "Add2", &[key, n(0.0), n(2.0)]);
    assert_eq!(book.get(fields, "Count"), n(2.0));
    assert_eq!(book.get(first, "Priority"), n(1.0));
    assert_eq!(
        apply(&mut book).expect_err("no range").code,
        OmErrorCode::InvalidState
    );
    let range = book.key("A1:B6");
    book.call(sort, "SetRange", &[range]);
    book.set(sort, "Header", n(1.0));
    book.set(sort, "MatchCase", OmValue::Bool(false));
    book.set(sort, "Orientation", n(1.0));
    apply(&mut book).expect("Apply");
    let sizes = ["small", "small", "medium", "large", "other"].map(t);
    assert_eq!(book.column('A', 2, 6), sizes);
    let counts = [1.0, 0.0, 3.0, 2.0, 9.0].map(n);
    assert_eq!(book.column('B', 2, 6), counts);

    let (package, mut again) = book.reopened();
    let xml = text(&package, SHEET);
    assert!(
        xml.contains(r#"<sortState ref="A2:B6"><sortCondition ref="A2:A6" customList="small,medium,large"/><sortCondition descending="1" ref="B2:B6"/></sortState>"#),
        "{xml}"
    );
    let sort = again.object(again.sheet, "Sort");
    assert_eq!(again.address(sort, "Rng"), "A2:B6");
    let field = again.item(sort, "SortFields", n(2.0));
    assert_eq!(again.address(field, "Key"), "B2:B6");
    assert_eq!(again.get(field, "Order"), n(2.0));
    again.call(field, "Delete", &[]);
    let fields = again.object(sort, "SortFields");
    assert_eq!(again.get(fields, "Count"), n(1.0));
    assert!(again.runtime.dispatch_get(field, "Order", &[]).is_err());
}

#[test]
fn filters_and_tables_sort_their_own_rows() {
    let mut book = Book::new(&["Name|Count", "b|1", "a|2", "c|3"]);
    let range = book.range("A1:B4");
    book.call(range, "AutoFilter", &[]);
    let filter = book.object(book.sheet, "AutoFilter");
    let sort = book.object(filter, "Sort");
    let fields = book.object(sort, "SortFields");
    let key = book.key("A1:A4");
    book.call(fields, "Add", &[key]);
    book.call(sort, "Apply", &[]);
    assert_eq!(book.column('A', 1, 4), [t("Name"), t("a"), t("b"), t("c")]);
    let (package, _) = book.reopened();
    let xml = text(&package, SHEET);
    assert!(
        xml.contains(r#"<autoFilter ref="A1:B4"><sortState ref="A2:B4"><sortCondition ref="A1:A4"/></sortState></autoFilter>"#),
        "{xml}"
    );

    let sheet = book.sheet;
    book.set(sheet, "AutoFilterMode", OmValue::Bool(false));
    let table = book.add_table("A1:B4", 1.0);
    book.set(table, "ShowTotals", OmValue::Bool(true));
    let sort = book.object(table, "Sort");
    let fields = book.object(sort, "SortFields");
    let key = book.key("B2:B4");
    book.call(fields, "Add", &[key, n(0.0), n(2.0)]);
    book.call(sort, "Apply", &[]);
    assert_eq!(book.column('B', 2, 4), [n(3.0), n(2.0), n(1.0)]);
    assert_eq!(book.value("A5"), t("Total"));
    let (package, _) = book.reopened();
    let xml = text(&package, "xl/tables/table1.xml");
    assert!(xml.contains(r#"<sortState ref="A2:B4">"#), "{xml}");

    // A range in a table leaves its headers and its totals alone.
    let range = book.range("A1:B5");
    let key = book.key("A1");
    book.call(range, "Sort", &[key, n(1.0)]);
    assert_eq!(
        book.column('A', 1, 5),
        [t("Name"), t("a"), t("b"), t("c"), t("Total")]
    );
}

#[test]
fn cells_that_cannot_move_are_not_sorted() {
    let mut book = Book::new(&["3|x", "2|y", "1|z", "", "Head", "1"]);
    let key = book.key("A1");
    let merged = book.range("B1:C1");
    book.call(merged, "Merge", &[]);
    assert_eq!(
        book.sort_error("A1:B3", std::slice::from_ref(&key)),
        OmErrorCode::Unsupported
    );
    // Lines that are merged alike can change places.
    for row in [2, 3] {
        let merged = book.range(&format!("B{row}:C{row}"));
        book.call(merged, "Merge", &[]);
    }
    let range = book.range("A1:B3");
    book.call(range, "Sort", std::slice::from_ref(&key));
    assert_eq!(book.column('B', 1, 3), [t("z"), t("y"), t("x")]);
    book.call(range, "Sort", &[key.clone(), n(2.0)]);
    book.add_table("A5:A6", 1.0);
    assert_eq!(book.sort_error("A1:A6", &[key]), OmErrorCode::Unsupported);
    assert_eq!(book.column('A', 1, 3), [n(3.0), n(2.0), n(1.0)]);
}
