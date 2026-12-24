//! Copies that fill a larger destination or several, copies of several areas, and widths.

use super::real_file_shapes::text;
use super::tables::{Book, n, t};
use super::*;
use crate::{
    XL_COPY, XL_PASTE_ALL, XL_PASTE_COLUMN_WIDTHS, XL_PASTE_FORMATS, XL_PASTE_FORMULAS,
    XL_PASTE_SPECIAL_OPERATION_ADD, XL_PASTE_VALUES,
};

const SHEET: &str = "xl/worksheets/sheet1.xml";

impl Book {
    /// What the cells of a range hold, row by row.
    pub(super) fn grid(&mut self, address: &str) -> String {
        let range = self.range(address);
        let shown = |value: &OmValue| match value {
            OmValue::Text(text) => text.clone(),
            OmValue::Number(number) => number.to_string(),
            OmValue::Empty => String::new(),
            other => panic!("{other:?}"),
        };
        match self.get(range, "Formula") {
            OmValue::Array(array) => {
                let rows = array.values.chunks(array.cols);
                let rows = rows.map(|row| row.iter().map(shown).collect::<Vec<_>>().join("|"));
                rows.collect::<Vec<_>>().join("/")
            }
            value => shown(&value),
        }
    }

    pub(super) fn copy_to(&mut self, source: &str, target: &str) {
        let (source, target) = (self.range(source), self.range(target));
        self.call(source, "Copy", &[OmValue::Object(target)]);
    }

    pub(super) fn try_copy(
        &mut self,
        member: &str,
        source: &str,
        target: &str,
    ) -> office_common::OmResult<OmValue> {
        let (source, target) = (self.range(source), self.range(target));
        self.runtime
            .dispatch_invoke(source, member, &[OmValue::Object(target)])
    }

    pub(super) fn copy_mode(&mut self, source: &str) {
        let source = self.range(source);
        self.call(source, "Copy", &[]);
    }

    pub(super) fn paste_as(&mut self, target: &str, kind: i32) {
        let target = self.range(target);
        self.call(target, "PasteSpecial", &[n(kind.into())]);
    }

    pub(super) fn width(&mut self, address: &str) -> f64 {
        let range = self.range(address);
        expect_number(self.get(range, "ColumnWidth"))
    }

    pub(super) fn set_width(&mut self, address: &str, width: f64) {
        let range = self.range(address);
        self.set(range, "ColumnWidth", n(width));
    }
}

#[test]
fn a_multiple_of_the_source_gets_it_several_times() {
    let mut book = Book::new(&["1|2", "3|"]);
    book.set_formula("B2", "=A2+$A$1");
    // One cell to a column, the most common of all.
    book.copy_to("B2", "D1:D3");
    assert_eq!(book.grid("D1:D3"), "=C1+$A$1/=C2+$A$1/=C3+$A$1");
    // A block, three times down and twice to the right
    book.copy_to("A1:B2", "F1:I6");
    assert_eq!(
        book.grid("F1:I6"),
        "1|2|1|2/3|=F2+$A$1|3|=H2+$A$1/1|2|1|2/3|=F4+$A$1|3|=H4+$A$1/1|2|1|2/3|=F6+$A$1|3|=H6+$A$1"
    );
    // One cell in one direction stands for the size of the source.
    book.copy_to("A1:B1", "K1:K3");
    assert_eq!(book.grid("K1:M3"), "1|2|/1|2|/1|2|");
    book.copy_to("A1:A2", "N1:P1");
    assert_eq!(book.grid("N1:P3"), "1|1|1/3|3|3/||");
    // Anything else gets it once.
    book.copy_to("A1:B2", "A10:B12");
    assert_eq!(book.grid("A10:C13"), "1|2|/3|=A11+$A$1|/||/||");
    book.copy_to("A1:B2", "D10:F11");
    assert_eq!(book.grid("D10:F11"), "1|2|/3|=D11+$A$1|");
}

#[test]
fn a_destination_may_cover_the_source() {
    let mut book = Book::new(&["1|2", "3|4"]);
    book.copy_to("A1:B2", "A1:D4");
    assert_eq!(book.grid("A1:D4"), "1|2|1|2/3|4|3|4/1|2|1|2/3|4|3|4");
    book.copy_to("A2:B2", "A1:B4");
    assert_eq!(book.grid("A1:B4"), "3|4/3|4/3|4/3|4");
}

#[test]
fn several_destinations_get_the_same() {
    let mut book = Book::new(&["1|2", "=x|"]);
    book.set_formula("B1", "=A1*2");
    book.copy_to("A1:B1", "D1,D3:E6,H2");
    assert_eq!(
        book.grid("D1:I6"),
        "1|=D1*2||||/||||1|=H2*2/1|=D3*2||||/1|=D4*2||||/1|=D5*2||||/1|=D6*2||||"
    );
    // All of them, or none: a part of a merged cell cannot be pasted over.
    let merged = book.range("K2:K3");
    book.call(merged, "Merge", &[]);
    let refused = book.try_copy("Copy", "A1:B1", "D9,J3:K3");
    assert_eq!(refused.expect_err("merged").code, OmErrorCode::InvalidState);
    assert_eq!(book.grid("D9:E9"), "|");
    // What is cut goes to one place.
    for target in ["D9,F9", "D9:E10"] {
        let refused = book.try_copy("Cut", "A1:B1", target);
        assert_eq!(
            refused.expect_err(target).code,
            OmErrorCode::InvalidArgument
        );
    }
    assert_eq!(book.grid("A1:B1"), "1|=A1*2");
}

#[test]
fn areas_with_the_same_rows_or_columns_come_together() {
    let mut book = Book::new(&["1|2|3|4", "5|6|7|8", "9|10|11|12", "13|14|15|16"]);
    book.set_formula("D4", "=A4+C$1");
    book.copy_to("A4:D4,A1:D2", "F1");
    assert_eq!(book.grid("F1:I3"), "1|2|3|4/5|6|7|8/13|14|15|=F3+H$1");
    book.copy_to("A1,C1:D1,A3,C3:D3", "F5:H8");
    assert_eq!(book.grid("F5:H8"), "1|3|4/9|11|12/1|3|4/9|11|12");
    // Turned over
    book.copy_mode("A1:B1,A3:B3");
    let target = book.range("K1");
    let arguments = [n(XL_PASTE_ALL.into()), n(-4142.0)];
    let arguments = arguments.into_iter().chain([true, true].map(OmValue::Bool));
    let arguments = arguments.collect::<Vec<_>>();
    book.call(target, "PasteSpecial", &arguments);
    assert_eq!(book.grid("K1:L3"), "1|9/2|10/|");

    for (source, target) in [
        ("A1,B2", "F20"),
        ("A1:B1,A2:A2", "F20"),
        ("A1:A2,A2:A3", "F20"),
        ("A1,A1", "F20"),
        ("A1,A3", "F20,H20"),
    ] {
        let refused = book.try_copy("Copy", source, target);
        assert_eq!(
            refused.expect_err(source).code,
            OmErrorCode::InvalidArgument
        );
    }
    let refused = book.try_copy("Cut", "A1,A3", "F20");
    assert_eq!(refused.expect_err("cut").code, OmErrorCode::InvalidArgument);
}

#[test]
fn formats_merges_and_notes_repeat() {
    let mut book = Book::new(&["Total|", "|1"]);
    let merged = book.range("A1:B1");
    book.call(merged, "Merge", &[]);
    let font = book.object(merged, "Font");
    book.set(font, "Bold", OmValue::Bool(true));
    let noted = book.range("B2");
    book.call(noted, "AddComment", &[t("checked")]);
    book.set(noted, "NumberFormat", t("0.00"));
    let list = book.object(noted, "Validation");
    book.call(list, "Add", &[n(3.0), n(1.0), n(1.0), t("1,2")]);

    book.copy_to("A1:B2", "D1:G4");
    let (package, mut again) = book.reopened();
    let xml = text(&package, SHEET);
    for merge in ["A1:B1", "D1:E1", "F1:G1", "D3:E3", "F3:G3"] {
        assert!(
            xml.contains(&format!("<mergeCell ref=\"{merge}\"/>")),
            "{merge}: {xml}"
        );
    }
    assert!(xml.contains("mergeCells count=\"5\""), "{xml}");
    let comments = again.object(again.sheet, "Comments");
    assert_eq!(again.get(comments, "Count"), n(5.0));
    for cell in ["B2", "E2", "G2", "E4", "G4"] {
        let range = again.range(cell);
        assert_eq!(again.get(range, "NumberFormat"), t("0.00"), "{cell}");
        let list = again.object(range, "Validation");
        assert_eq!(again.get(list, "Formula1"), t("1,2"), "{cell}");
    }
    let heading = again.range("F3");
    let font = again.object(heading, "Font");
    assert_eq!(again.get(font, "Bold"), OmValue::Bool(true));
}

#[test]
fn whole_rows_and_columns_repeat_with_their_sizes() {
    let mut book = Book::new(&["1|2|", "3|4|"]);
    let row = book.range("1:1");
    book.set(row, "RowHeight", n(30.0));
    let fill = book.object(row, "Interior");
    book.set(fill, "Color", n(255.0));
    book.copy_to("1:1", "4:6");
    assert_eq!(book.grid("A3:B7"), "|/1|2/1|2/1|2/|");
    for (address, height, color) in [("5:5", 30.0, n(255.0)), ("7:7", 15.0, n(16777215.0))] {
        let row = book.range(address);
        assert_eq!(book.get(row, "RowHeight"), n(height), "{address}");
        let fill = book.object(row, "Interior");
        assert_eq!(book.get(fill, "Color"), color, "{address}");
    }
    // A cell of the first column is enough, and rows with others between them come together.
    book.copy_to("2:2,4:4", "A9:A12");
    assert_eq!(book.grid("A9:B13"), "3|4/1|2/3|4/1|2/|");
    let rows = book.range("10:10");
    assert_eq!(book.get(rows, "RowHeight"), n(30.0));

    book.set_width("B:B", 20.0);
    book.copy_to("B:B", "D:E");
    assert_eq!(book.width("D:E"), 20.0);
    assert_eq!(book.grid("D1:F2"), "2|2|/4|4|");
    let (_, mut again) = book.reopened();
    assert_eq!(again.width("E1"), 20.0);
    assert_eq!(again.grid("D1:F2"), "2|2|/4|4|");

    // One row onto all rows is too much to do cell by cell.
    let many = vec!["1"; 20].join("|");
    let mut book = Book::new(&[&many]);
    let refused = book.try_copy("Copy", "1:1", "2:1000000");
    assert_eq!(refused.expect_err("large").code, OmErrorCode::Unsupported);
}

#[test]
fn what_is_copied_can_be_pasted_again() {
    let mut book = Book::new(&["1|2"]);
    book.set_formula("B1", "=A1*2");
    book.calculate();
    let cell = book.range("B1");
    book.set(cell, "NumberFormat", t("0.0"));
    book.set_width("B:B", 30.0);
    book.copy_mode("A1:B1");
    book.paste_as("D1", XL_PASTE_COLUMN_WIDTHS);
    book.paste_as("D1", XL_PASTE_VALUES);
    book.paste_as("D1", XL_PASTE_FORMATS);
    book.paste_as("D5:E6", XL_PASTE_FORMULAS);
    assert_eq!(book.grid("D1:E1"), "1|2");
    assert_eq!(book.grid("D5:E6"), "1|=D5*2/1|=D6*2");
    let cell = book.range("E1");
    assert_eq!(book.get(cell, "NumberFormat"), t("0.0"));
    assert_eq!((book.width("D1"), book.width("E1")), (8.43, 30.0));
    let application = book.runtime.root_application();
    assert_eq!(book.get(application, "CutCopyMode"), n(XL_COPY.into()));
    book.call(book.sheet, "Paste", &[OmValue::Object(cell)]);
    assert_eq!(book.grid("E1:F1"), "1|=E1*2");

    // A number is added to each cell of a larger range.
    book.set_value("H1", n(10.0));
    book.copy_mode("H1");
    let target = book.range("D5:D6");
    let operation = n(XL_PASTE_SPECIAL_OPERATION_ADD.into());
    book.call(
        target,
        "PasteSpecial",
        &[n(XL_PASTE_VALUES.into()), operation],
    );
    assert_eq!(book.grid("D5:D6"), "11/11");

    // What was cut is gone with the first paste.
    let source = book.range("H1");
    book.call(source, "Cut", &[]);
    let target = book.range("J1");
    book.call(target, "PasteSpecial", &[]);
    let again = book.runtime.dispatch_invoke(target, "PasteSpecial", &[]);
    assert_eq!(again.expect_err("cut").code, OmErrorCode::InvalidState);
}

#[test]
fn widths_are_pasted_alone() {
    let mut book = Book::new(&["1|2|3"]);
    book.set_width("A:A", 5.0);
    book.set_width("C:C", 25.0);
    let column = book.range("B:B");
    book.set(column, "Hidden", OmValue::Bool(true));
    for (address, width) in [("E:H", 40.0), ("J:O", 41.0)] {
        book.set_width(address, width);
    }
    let widths = |book: &mut Book, columns: &str| {
        let columns = columns
            .chars()
            .map(|column| book.width(&format!("{column}1")));
        columns.collect::<Vec<_>>()
    };
    book.copy_mode("A1:C3");
    book.paste_as("E1048576", XL_PASTE_COLUMN_WIDTHS);
    assert_eq!(widths(&mut book, "EFGH"), [5.0, 0.0, 25.0, 40.0]);
    book.paste_as("J1:O1", XL_PASTE_COLUMN_WIDTHS);
    assert_eq!(
        widths(&mut book, "JKLMNO"),
        [5.0, 0.0, 25.0, 5.0, 0.0, 25.0]
    );
    assert_eq!(book.grid("E1:H1"), "|||");
    // Columns of the usual width give it, too.
    book.copy_mode("P1,A1");
    book.paste_as("R1", XL_PASTE_COLUMN_WIDTHS);
    assert_eq!(widths(&mut book, "RS"), [5.0, 8.43]);
    book.copy_mode("P1");
    book.paste_as("G1", XL_PASTE_COLUMN_WIDTHS);
    assert_eq!(widths(&mut book, "G"), [8.43]);

    let target = book.range("A1");
    let turned = [
        n(XL_PASTE_COLUMN_WIDTHS.into()),
        OmValue::Missing,
        OmValue::Missing,
        OmValue::Bool(true),
    ];
    let refused = book
        .runtime
        .dispatch_invoke(target, "PasteSpecial", &turned);
    assert_eq!(refused.expect_err("turned").code, OmErrorCode::Unsupported);
    let source = book.range("A1");
    book.call(source, "Cut", &[]);
    let arguments = [n(XL_PASTE_COLUMN_WIDTHS.into())];
    let refused = book
        .runtime
        .dispatch_invoke(target, "PasteSpecial", &arguments);
    assert_eq!(refused.expect_err("cut").code, OmErrorCode::Unsupported);
}
