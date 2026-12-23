//! `Range.SpecialCells`, and edits that leave alone the rows a filter hides.

use super::real_file_shapes::{edit, open, text};
use super::tables::{Book, MAIN, n, t};
use super::*;

const XL_CONSTANTS: f64 = 2.0;
const XL_BLANKS: f64 = 4.0;
const XL_LAST_CELL: f64 = 11.0;
const XL_VISIBLE: f64 = 12.0;
const XL_FORMULAS: f64 = -4123.0;
const XL_COMMENTS: f64 = -4144.0;
const XL_ALL_FORMAT_CONDITIONS: f64 = -4172.0;
const XL_SAME_FORMAT_CONDITIONS: f64 = -4173.0;
const XL_ALL_VALIDATION: f64 = -4174.0;
const XL_SAME_VALIDATION: f64 = -4175.0;

const NUMBERS: f64 = 1.0;
const TEXT: f64 = 2.0;
const LOGICAL: f64 = 4.0;
const ERRORS: f64 = 16.0;

impl Book {
    fn special(&mut self, address: &str, args: &[OmValue]) -> office_common::OmResult<OmValue> {
        let range = self.range(address);
        self.runtime.dispatch_invoke(range, "SpecialCells", args)
    }

    fn found(&mut self, address: &str, kind: f64) -> String {
        self.found_among(address, &[n(kind)])
    }

    fn found_among(&mut self, address: &str, args: &[OmValue]) -> String {
        let found = self.special(address, args).expect("SpecialCells");
        self.place(expect_object_handle(found))
    }

    fn found_none(&mut self, address: &str, args: &[OmValue]) {
        let error = self.special(address, args).expect_err(address);
        assert_eq!(error.code, OmErrorCode::NotFound, "{error:?}");
    }

    fn place(&mut self, range: ObjectHandle) -> String {
        let flags = [OmValue::Bool(false), OmValue::Bool(false)];
        let address = self.runtime.dispatch_get(range, "Address", &flags);
        expect_text(address.expect("Address"))
    }

    fn try_delete(&mut self, address: &str) -> office_common::OmResult<OmValue> {
        let range = self.range(address);
        self.runtime.dispatch_invoke(range, "Delete", &[])
    }

    fn delete(&mut self, address: &str) {
        self.try_delete(address).expect("Delete");
    }

    pub(super) fn only(&mut self, address: &str, field: f64, criterion: &str) {
        let range = self.range(address);
        self.call(range, "AutoFilter", &[n(field), t(criterion)]);
    }

    pub(super) fn hide(&mut self, address: &str) {
        let range = self.range(address);
        self.set(range, "Hidden", OmValue::Bool(true));
    }

    pub(super) fn hidden_rows(&mut self, last: u32) -> Vec<u32> {
        let rows = 1..=last;
        rows.filter(|row| {
            let range = self.range(&format!("{row}:{row}"));
            self.get(range, "Hidden") == OmValue::Bool(true)
        })
        .collect()
    }
}

/// Rows 3 and 5 are the ones that a filter for `North` hides.
fn places() -> Book {
    Book::new(&[
        "Item|Place|Price",
        "Apple|North|3",
        "Pear|South|10",
        "Plum|North|7",
        "Fig|East|2",
        "Kiwi|North|12",
    ])
}

fn northern() -> Book {
    let mut book = places();
    book.only("A1:C6", 2.0, "North");
    assert_eq!(book.hidden_rows(7), [3, 5]);
    book
}

#[test]
fn cells_are_found_by_what_they_hold() {
    let mut book = Book::new(&["1|x|", "2||3", "|TRUE|", "4|y|z"]);
    book.set_value("B3", OmValue::Bool(true));
    book.set_formula("C1", "=A1*2");
    book.set_formula("C3", "=B1");
    book.set_formula("A3", "=1/0");
    book.calculate();
    let filter = |kind: f64, values: f64| [n(kind), n(values)];

    assert_eq!(book.found("A1:C4", XL_CONSTANTS), "A1:B1,A2,C2,B3,A4:C4");
    assert_eq!(book.found("A1:C4", XL_FORMULAS), "C1,A3,C3");
    assert_eq!(book.found("A1:C4", XL_BLANKS), "B2");
    let constants = |values: f64| filter(XL_CONSTANTS, values);
    assert_eq!(
        book.found_among("A1:C4", &constants(NUMBERS)),
        "A1:A2,C2,A4"
    );
    assert_eq!(book.found_among("A1:C4", &constants(TEXT)), "B1,B4:C4");
    assert_eq!(book.found_among("A1:C4", &constants(LOGICAL)), "B3");
    assert_eq!(
        book.found_among("A1:C4", &constants(TEXT + LOGICAL)),
        "B1,B3,B4:C4"
    );
    book.found_none("A1:C4", &constants(ERRORS));
    let formulas = |values: f64| filter(XL_FORMULAS, values);
    assert_eq!(book.found_among("A1:C4", &formulas(ERRORS)), "A3");
    assert_eq!(book.found_among("A1:C4", &formulas(NUMBERS)), "C1");
    assert_eq!(book.found_among("A1:C4", &formulas(TEXT)), "C3");

    // Rows below each other that have the same cells are one area.
    assert_eq!(book.found("A1:A2", XL_CONSTANTS), "A1:A2");
    book.found_none("B1:B2", &[n(XL_FORMULAS)]);
    // Several areas are searched one after the other, and shared cells once.
    assert_eq!(book.found("C1:C4,A1:B2,B1:B4", XL_FORMULAS), "C1,C3");
}

#[test]
fn one_cell_stands_for_the_used_range() {
    let mut book = Book::new(&["1||", "||2"]);
    book.set_value("E4", n(3.0));
    assert_eq!(book.found("A1", XL_CONSTANTS), "A1,C2,E4");
    assert_eq!(book.found("Z99", XL_CONSTANTS), "A1,C2,E4");
    // Nothing beyond the last cell counts as blank.
    assert_eq!(book.found("A3:Z99", XL_BLANKS), "A3:E3,A4:D4");
    assert_eq!(book.found("B:B", XL_BLANKS), "B1:B4");
    book.found_none("F1:F9", &[n(XL_BLANKS)]);
    assert_eq!(book.found("B2", XL_LAST_CELL), "E4");
    assert_eq!(book.found("A1:B2", XL_LAST_CELL), "E4");
}

#[test]
fn the_used_range_starts_at_the_first_column_of_any_row() {
    let mut book = Book::new(&["", "||1", "|2", "3||4"]);
    let used = book.object(book.sheet, "UsedRange");
    assert_eq!(book.place(used), "A2:C4");
    assert_eq!(book.found("A2:C4", XL_BLANKS), "A2:B2,A3,C3,B4");
}

#[test]
fn array_results_are_no_constants() {
    let mut book = Book::new(&["1|", "2|", "3|"]);
    let range = book.range("B1");
    book.set(range, "Formula2", t("=A1:A3*2"));
    book.calculate();
    assert_eq!(book.value("B3"), n(6.0));
    assert_eq!(book.found("A1:B3", XL_FORMULAS), "B1:B3");
    assert_eq!(book.found("A1:B3", XL_CONSTANTS), "A1:A3");
}

#[test]
fn visible_cells_are_those_of_shown_rows_and_columns() {
    let mut book = places();
    book.hide("3:4");
    book.hide("B:B");
    assert_eq!(book.found("A1:C6", XL_VISIBLE), "A1:A2,C1:C2,A5:A6,C5:C6");
    assert_eq!(book.found("A3:C5", XL_VISIBLE), "A5,C5");
    assert_eq!(
        book.found("A:A", XL_VISIBLE),
        "A1:A2,A5:A1048576",
        "cells beyond the last one are visible too"
    );
    book.found_none("A3:C4", &[n(XL_VISIBLE)]);
    assert_eq!(book.found("A1", XL_VISIBLE), "A1:A2,C1:C2,A5:A6,C5:C6");
}

#[test]
fn cells_with_rules_and_notes_are_found() {
    let mut book = places();
    for (address, limit) in [("C2:C4", 5.0), ("C5:C6", 6.0)] {
        let range = book.range(address);
        let validation = book.object(range, "Validation");
        book.call(validation, "Add", &[n(1.0), n(1.0), n(5.0), n(limit)]);
        let formats = book.object(range, "FormatConditions");
        book.call(formats, "Add", &[n(1.0), n(5.0), n(limit)]);
    }
    for address in ["B4", "A2", "B5"] {
        let range = book.range(address);
        book.call(range, "AddComment", &[t("look")]);
    }
    assert_eq!(book.found("A1:D9", XL_ALL_VALIDATION), "C2:C6");
    assert_eq!(book.found("A1:C3", XL_ALL_VALIDATION), "C2:C3");
    assert_eq!(book.found("C5", XL_SAME_VALIDATION), "C5:C6");
    assert_eq!(book.found("C2:C9", XL_SAME_VALIDATION), "C2:C4");
    book.found_none("A1:C9", &[n(XL_SAME_VALIDATION)]);
    book.found_none("A1:B9", &[n(XL_ALL_VALIDATION)]);
    assert_eq!(book.found("A1:D9", XL_ALL_FORMAT_CONDITIONS), "C2:C6");
    assert_eq!(book.found("C6", XL_SAME_FORMAT_CONDITIONS), "C5:C6");
    assert_eq!(book.found("A1:C9", XL_COMMENTS), "A2,B4:B5");
    book.found_none("C1:C9", &[n(XL_COMMENTS)]);
}

#[test]
fn wrong_arguments_of_special_cells_are_refused() {
    let mut book = places();
    for args in [
        vec![],
        vec![n(3.0)],
        vec![n(2.5)],
        vec![t("visible")],
        vec![n(XL_CONSTANTS), n(8.0)],
        vec![n(XL_CONSTANTS), n(0.0)],
        vec![n(XL_CONSTANTS), n(NUMBERS), n(1.0)],
    ] {
        let error = book.special("A1:C6", &args).expect_err("refused");
        assert_ne!(error.code, OmErrorCode::NotFound, "{args:?}: {error:?}");
    }
    // The second argument is for constants and formulas alone.
    assert_eq!(book.found_among("A1:C6", &[n(XL_VISIBLE), n(8.0)]), "A1:C6");
}

#[test]
fn what_is_found_can_be_changed_as_one_range() {
    let mut book = Book::new(&["1||3", "|5|", "7||9"]);
    let blanks = book.special("A1:C3", &[n(XL_BLANKS)]).expect("blanks");
    book.set(expect_object_handle(blanks), "Value", n(0.0));
    let numbers = book.found_among("A1:C3", &[n(XL_CONSTANTS), n(NUMBERS)]);
    assert_eq!(numbers, "A1:C3");
    assert_eq!(book.value("B1"), n(0.0));

    let mut book = Book::new(&["a|1", "|2", "|3", "b|4", "|5"]);
    let blanks = book.special("A1:A5", &[n(XL_BLANKS)]).expect("blanks");
    let rows = book.object(expect_object_handle(blanks), "EntireRow");
    book.call(rows, "Delete", &[]);
    let (_, mut book) = book.reopened();
    assert_eq!(book.value("A2"), t("b"));
    assert_eq!(book.value("B2"), n(4.0));
    assert_eq!(book.value("B3"), OmValue::Empty);
}

#[test]
fn areas_are_deleted_together() {
    let mut book = Book::new(&["1|a", "2|b", "3|c", "4|d", "5|e", "6|f"]);
    book.set_formula("D1", "=SUM(A1:A6)");
    book.set_formula("D6", "=A5");
    book.delete("5:5,2:3");
    assert_eq!(book.found("A1:B6", XL_CONSTANTS), "A1:B3");
    assert_eq!(book.value("A2"), n(4.0));
    assert_eq!(book.formula("D1"), "=SUM(A1:A3)");
    assert_eq!(book.formula("D3"), "=#REF!");

    let mut book = Book::new(&["1|2|3|4|5"]);
    book.delete("D:E,A:B");
    assert_eq!(book.value("A1"), n(3.0));
    assert_eq!(book.found("A1", XL_CONSTANTS), "A1");

    // Cells move up, or to the left where that is asked for.
    let mut book = Book::new(&["1|2|3", "4|5|6", "7|8|9"]);
    let range = book.range("A1,B2:C2");
    book.call(range, "Delete", &[n(crate::XL_SHIFT_TO_LEFT.into())]);
    assert_eq!(book.value("A1"), n(2.0));
    assert_eq!(book.found("A1", XL_CONSTANTS), "A1:B1,A2,A3:C3");
    book.delete("C1:C2,A2");
    assert_eq!(book.value("C1"), n(9.0));
    assert_eq!(book.value("A2"), n(7.0));
}

#[test]
fn areas_that_overlap_or_cannot_go_are_refused_as_a_whole() {
    let mut book = Book::new(&["1|2", "|", "3|4"]);
    for address in ["A1:A2,A2:A3", "2:2,A1:A3", "A:A,2:2"] {
        let error = book.try_delete(address).expect_err(address);
        assert_eq!(error.code, OmErrorCode::InvalidArgument, "{error:?}");
    }
    // Both blanks are in the second row, so the row is there twice.
    let blanks = book.special("A1:B3", &[n(XL_BLANKS)]).expect("blanks");
    let rows = book.object(expect_object_handle(blanks), "EntireRow");
    book.call(rows, "Delete", &[]);
    assert_eq!(book.value("A2"), n(3.0));

    let mut book = Book::new(&["a|b", "1|2", "3|4", "5|6"]);
    book.add_table("A1:B4", 1.0);
    // The second area would cut the table in two.
    assert!(book.try_delete("6:6,A2").is_err());
    assert!(book.try_delete("A2,6:6").is_err());
    assert_eq!(book.value("A2"), n(1.0));
}

#[test]
fn a_filter_keeps_hidden_rows_out_of_copies() {
    let mut book = northern();
    let (source, target) = (book.range("A1:C6"), book.range("E1"));
    book.call(source, "Copy", &[OmValue::Object(target)]);
    assert_eq!(book.found("E1:G9", XL_CONSTANTS), "E1:G4");
    assert_eq!(book.value("E3"), t("Plum"));
    assert_eq!(book.value("G4"), n(12.0));

    // Hidden by hand, rows are copied.
    let mut book = places();
    book.hide("3:3");
    let (source, target) = (book.range("A1:C6"), book.range("E1"));
    book.call(source, "Copy", &[OmValue::Object(target)]);
    assert_eq!(book.found("E1:G9", XL_CONSTANTS), "E1:G6");

    // A row that the filter hides is copied when it is all there is.
    let mut book = northern();
    let (source, target) = (book.range("A3:C3"), book.range("E1"));
    book.call(source, "Copy", &[OmValue::Object(target)]);
    assert_eq!(book.value("E1"), t("Pear"));
}

#[test]
fn copied_formulas_follow_the_rows_that_are_left() {
    let mut book = places();
    for row in 2..=6 {
        book.set_formula(&format!("D{row}"), &format!("=C{row}*$C$2"));
    }
    book.only("A1:D6", 2.0, "North");
    let source = book.range("A1:D6");
    book.call(source, "Copy", &[]);
    let target = book.range("A10");
    book.call(target, "PasteSpecial", &[]);
    assert_eq!(book.formula("D11"), "=C11*$C$2");
    assert_eq!(book.formula("D12"), "=C12*$C$2");
    assert_eq!(book.formula("D13"), "=C13*$C$2");
    assert_eq!(book.value("D14"), OmValue::Empty);
    let target = book.range("F10");
    let transposed = [
        n(-4163.0),
        n(-4142.0),
        OmValue::Bool(false),
        OmValue::Bool(true),
    ];
    book.call(target, "PasteSpecial", &transposed);
    assert_eq!(book.found("F10:L20", XL_CONSTANTS), "F10:I12");
    assert_eq!(book.value("H11"), t("North"));
}

#[test]
fn a_filter_keeps_hidden_rows_from_being_deleted() {
    let mut book = northern();
    book.delete("2:6");
    assert_eq!(book.value("A2"), t("Pear"));
    assert_eq!(book.value("A3"), t("Fig"));
    assert_eq!(book.value("A4"), OmValue::Empty);
    assert_eq!(book.hidden_rows(7), [2, 3]);
    let sheet = book.sheet;
    book.set(sheet, "AutoFilterMode", OmValue::Bool(false));
    assert_eq!(book.hidden_rows(7), [0; 0]);

    // The hidden rows can go when they alone are meant.
    let mut book = northern();
    book.delete("3:3,5:5");
    assert_eq!(book.hidden_rows(7), [0; 0]);
    assert_eq!(book.value("A3"), t("Plum"));
    assert_eq!(book.value("A4"), t("Kiwi"));

    // Columns go with all of their rows.
    let mut book = northern();
    book.delete("A:A");
    assert_eq!(book.value("B3"), n(10.0));
}

#[test]
fn hidden_rows_of_a_table_move_with_its_data() {
    let mut book = places();
    book.set_value("E5", t("beside"));
    let table = book.add_table("A1:C6", 1.0);
    book.only("A1:C6", 2.0, "North");
    assert_eq!(book.hidden_rows(7), [3, 5]);
    let body = book.object(table, "DataBodyRange");
    let visible = book.call(body, "SpecialCells", &[n(XL_VISIBLE)]);
    assert_eq!(
        book.place(expect_object_handle(visible)),
        "A2:C2,A4:C4,A6:C6"
    );

    let first = book.item(table, "ListRows", n(1.0));
    book.call(first, "Delete", &[]);
    assert_eq!(book.value("A2"), t("Pear"));
    assert_eq!(book.hidden_rows(7), [2, 4]);
    // The cells beside a table stay.
    assert_eq!(book.value("E5"), t("beside"));

    book.delete("A2:C5");
    assert_eq!(book.value("A2"), t("Pear"));
    assert_eq!(book.value("A3"), t("Fig"));
    assert_eq!(book.address(table, "Range"), "A1:C3");
    assert_eq!(book.hidden_rows(7), [2, 3]);

    let above = book.range("A1:C1");
    book.call(above, "Insert", &[n(-4121.0)]);
    assert_eq!(book.address(table, "Range"), "A2:C4");
    assert_eq!(book.hidden_rows(7), [3, 4]);
    let (package, mut book) = book.reopened();
    assert_eq!(book.hidden_rows(7), [3, 4]);
    let sheet = package.part("xl/worksheets/sheet1.xml").expect("sheet");
    let xml = String::from_utf8_lossy(&sheet.bytes).into_owned();
    assert!(xml.contains(MAIN), "{xml}");

    // A filtered table that loses its columns shows all of its rows again.
    book.delete("A:C");
    assert_eq!(book.hidden_rows(7), [0; 0]);
}

#[test]
fn a_filter_keeps_hidden_rows_out_of_fills() {
    let mut book = northern();
    book.set_formula("D2", "=C2+1");
    let range = book.range("D2:D6");
    book.call(range, "FillDown", &[]);
    assert_eq!(book.found("D2:D6", XL_FORMULAS), "D2,D4,D6");
    assert_eq!(book.formula("D6"), "=C6+1");
    book.set_value("E6", n(1.0));
    let range = book.range("E2:E6");
    book.call(range, "FillUp", &[]);
    assert_eq!(book.found("E2:E6", XL_CONSTANTS), "E2,E4,E6");
    let range = book.range("C2:G6");
    book.call(range, "FillRight", &[]);
    assert_eq!(book.found("G1:G6", XL_CONSTANTS), "G2,G4,G6");
}

/// A list with everything that has to follow its rows: shared and other formulas, a name, merged
/// cells, rules, notes, links, row heights and styles, and formulas on another sheet.
fn busy_list() -> Book {
    let mut book = Book::new(&[
        "Item|Place|Price|",
        "Apple|North|3|a",
        "Pear|South|10|b",
        "Plum|North|7|c",
        "Fig|East|2|d",
        "Kiwi|North|12|e",
        "Lime|South|1|f",
        "Date|North|9|g",
        "Nut|East|4|h",
    ]);
    for row in 2..=9 {
        book.set_formula(&format!("E{row}"), &format!("=C{row}*2+$C$4"));
        book.set_formula(&format!("F{row}"), &format!("=SUM(C$2:C{row})"));
    }
    book.set_formula("H1", "=SUM(C2:C9)+C3+COUNTA(4:8)");
    let sheets = book.object(book.workbook.0, "Worksheets");
    let after = [OmValue::Missing, OmValue::Object(book.sheet)];
    let other = expect_object_handle(book.call(sheets, "Add", &after));
    let cells = book.item(other, "Range", t("A1:A3"));
    book.set(cells, "Formula", t("=Sheet1!C5+SUM(Sheet1!C3:C$8)"));
    let names = book.object(book.workbook.0, "Names");
    book.call(names, "Add", &[t("Prices"), t("=Sheet1!$C$2:$C$9")]);
    for (address, height) in [("4:4", 30.0), ("7:7", 40.0), ("9:9", 50.0)] {
        let rows = book.range(address);
        book.set(rows, "RowHeight", n(height));
        let font = book.object(rows, "Font");
        book.set(font, "Bold", OmValue::Bool(true));
    }
    let merged = book.range("J4:K8");
    book.call(merged, "Merge", &[]);
    let range = book.range("C2:C9");
    let validation = book.object(range, "Validation");
    book.call(validation, "Add", &[n(1.0), n(1.0), n(5.0), t("=C1")]);
    let formats = book.object(range, "FormatConditions");
    book.call(formats, "Add", &[n(2.0), OmValue::Missing, t("=$C2>$C$6")]);
    for address in ["A5", "A8"] {
        let range = book.range(address);
        book.call(range, "AddComment", &[t(address)]);
        let links = book.object(book.sheet, "Hyperlinks");
        let to = [OmValue::Object(range), t("https://example.com/")];
        book.call(links, "Add", &to);
    }
    let (_, mut book) = book.reopened();
    let sheets = book.object(book.workbook.0, "Worksheets");
    book.sheet = book.item(sheets, "Item", t("Sheet1"));
    book
}

#[test]
fn rows_deleted_together_leave_what_one_after_the_other_would() {
    for (filter, areas) in [
        (None, vec!["3:3", "5:6", "8:8"]),
        (None, vec!["2:3", "5:5", "7:9"]),
        (Some("A1:F9"), vec!["3:3", "5:5", "7:7", "9:9"]),
        // The headers go, and with them the filter.
        (Some("A1:F9"), vec!["1:1", "4:4", "8:8"]),
        (None, vec!["A3:F3", "A5:F6", "A8:F8"]),
        (None, vec!["C3", "C5:C6"]),
    ] {
        let prepared = || {
            let mut book = busy_list();
            if let Some(address) = filter {
                book.only(address, 2.0, "North");
                assert_eq!(book.hidden_rows(12), [3, 5, 7, 9]);
            }
            book
        };
        let mut together = prepared();
        together.delete(&areas.join(","));
        let mut one_by_one = prepared();
        for address in areas.iter().rev() {
            one_by_one.delete(address);
        }
        assert_eq!(
            together.hidden_rows(12),
            one_by_one.hidden_rows(12),
            "{areas:?}"
        );
        let parts = |book: &Book| {
            let (package, _) = book.reopened();
            let parts = package.parts().iter();
            parts
                .map(|part| {
                    let text = String::from_utf8_lossy(&part.bytes).into_owned();
                    (part.name.clone(), text)
                })
                .collect::<std::collections::BTreeMap<_, _>>()
        };
        let (together, one_by_one) = (parts(&together), parts(&one_by_one));
        assert!(together.keys().eq(one_by_one.keys()));
        for (uri, text) in &together {
            assert_eq!(text, &one_by_one[uri], "{uri} {areas:?}");
        }
    }
}

/// Eight rows from the second on with the same cells and different heights.
fn equal_rows(cell: impl Fn(u32) -> String) -> Vec<u8> {
    let rows = (2..=9).map(|row| {
        let (height, cell) = (10 * row, cell(row));
        format!(r#"<row r="{row}" ht="{height}" customHeight="1">{cell}</row>"#)
    });
    let rows = rows.collect::<String>();
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    edit(&mut package, "xl/worksheets/sheet1.xml", |_| {
        format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData></worksheet>"#)
    });
    package.to_bytes().expect("bytes")
}

/// Deletes rows of `equal_rows`, all at once and one after another, and saves.
fn without_rows(bytes: &[u8]) -> [(OpcPackage, Book); 2] {
    [vec!["5:5", "2:2"], vec!["2:2,5:5"]].map(|deletions| {
        let (runtime, workbook, sheet) = open(bytes.to_vec());
        let mut book = Book {
            runtime,
            workbook,
            sheet,
        };
        for rows in deletions {
            book.delete(rows);
        }
        book.reopened()
    })
}

#[test]
fn a_row_that_comes_to_the_place_of_an_equal_one_keeps_its_height() {
    let filled = equal_rows(|row| format!(r#"<c r="A{row}"><v>1</v></c>"#));
    let empty = equal_rows(|_| String::new());
    for (_, mut book) in [filled, empty].iter().flat_map(|bytes| without_rows(bytes)) {
        for (row, height) in (2..).zip([30.0, 40.0, 60.0, 70.0, 80.0, 90.0]) {
            let cell = book.range(&format!("A{row}"));
            assert_eq!(book.get(cell, "RowHeight"), n(height), "row {row}");
        }
    }
}

#[test]
fn a_formula_that_comes_to_the_place_of_an_equal_one_is_shared_no_more() {
    let bytes = equal_rows(|row| {
        let formula = match row {
            2 => "<f>SUM(1,2)</f>",
            3 => r#"<f t="shared" ref="A3:A9" si="0">SUM(1,2)</f>"#,
            _ => r#"<f t="shared" si="0"/>"#,
        };
        format!(r#"<c r="A{row}">{formula}<v>3</v></c>"#)
    });
    for (package, mut book) in without_rows(&bytes) {
        let xml = text(&package, "xl/worksheets/sheet1.xml");
        assert!(!xml.contains("shared"), "{xml}");
        for row in 2..=7 {
            let cell = book.range(&format!("A{row}"));
            assert_eq!(book.get(cell, "Formula"), t("=SUM(1,2)"), "row {row}");
        }
    }
}
