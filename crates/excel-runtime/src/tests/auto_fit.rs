//! `Range.AutoFit`, and the heights of rows that state none.

use super::real_file_shapes::{edit, open, text};
use super::tables::{Book, MAIN, n, t};
use super::*;

const SHEET: &str = "xl/worksheets/sheet1.xml";

impl Book {
    fn fit(&mut self, address: &str, member: &str) {
        let range = self.range(address);
        let sized = self.object(range, member);
        assert_eq!(self.call(sized, "AutoFit", &[]), OmValue::Bool(true));
    }

    fn fit_columns(&mut self, address: &str) {
        self.fit(address, "Columns");
    }

    fn fit_rows(&mut self, address: &str) {
        self.fit(address, "Rows");
    }

    fn row_height(&mut self, address: &str) -> OmValue {
        let range = self.range(address);
        self.get(range, "RowHeight")
    }

    fn format(&mut self, address: &str, member: &str, value: OmValue) {
        let range = self.range(address);
        self.set(range, member, value);
    }

    fn font(&mut self, address: &str, member: &str, value: OmValue) {
        let range = self.range(address);
        let font = self.object(range, "Font");
        self.set(font, member, value);
    }

    /// The XML of the first worksheet once it is saved.
    fn saved_sheet(&mut self) -> String {
        let (package, _) = self.reopened();
        text(&package, SHEET)
    }
}

/// `ColumnWidth` of a column of so many pixels in Calibri 11.
fn pixels(width: f64) -> f64 {
    ((width - 5.0) / 7.0 * 100.0).round() / 100.0
}

#[test]
fn a_column_gets_the_width_that_excel_gives_it() {
    let mut book = Book::new(&["Fax|World|1234567", "State"]);
    book.set_value("D1", OmValue::Bool(true));
    book.set_width("E:E", 30.0);
    book.fit_columns("A:E");
    // These are the widths in files that Excel fitted.
    assert_eq!(book.width("A:A"), pixels(39.0));
    assert_eq!(book.width("B:B"), pixels(45.0));
    assert_eq!(book.width("C:C"), pixels(56.0));
    assert_eq!(book.width("D:D"), pixels(38.0));
    // A column with nothing in it keeps its width.
    assert_eq!(book.width("E:E"), 30.0);

    let xml = book.saved_sheet();
    assert!(
        xml.contains(r#"<col min="1" max="1" width="5.5703125" bestFit="1" customWidth="1"/>"#),
        "{xml}"
    );
    let (_, mut book) = book.reopened();
    assert_eq!(book.width("A:A"), pixels(39.0));
    // A width that is chosen is fitted no more.
    book.set_width("A:A", 12.0);
    let xml = book.saved_sheet();
    assert!(
        xml.contains(r#"<col min="1" max="1" width="12.7109375" customWidth="1"/>"#),
        "{xml}"
    );
}

#[test]
fn the_columns_of_a_range_are_fitted_to_its_cells_alone() {
    let mut book = Book::new(&["A title that is much longer than the rest", "State", "Fax"]);
    book.fit_columns("A2:A3");
    assert_eq!(book.width("A:A"), pixels(39.0));
    // Entire columns are fitted to all of their cells.
    book.fit("A2:A3", "EntireColumn");
    let width = book.width("A:A");
    assert!(width > 30.0, "{width}");
}

#[test]
fn only_rows_or_columns_can_be_fitted() {
    let mut book = Book::new(&["State"]);
    for address in ["A1", "A1:B2"] {
        let range = book.range(address);
        let refused = book.runtime.dispatch_invoke(range, "AutoFit", &[]);
        assert_eq!(
            refused.expect_err(address).code,
            OmErrorCode::InvalidArgument
        );
    }
    let range = book.range("A:A");
    assert_eq!(book.call(range, "AutoFit", &[]), OmValue::Bool(true));
    assert_eq!(book.width("A:A"), pixels(39.0));
    let range = book.range("1:1");
    assert_eq!(book.call(range, "AutoFit", &[]), OmValue::Bool(true));
    // Every column and every row of a worksheet.
    let sheet = book.sheet;
    for member in ["Columns", "Rows"] {
        let all = book.object(sheet, member);
        assert_eq!(book.call(all, "AutoFit", &[]), OmValue::Bool(true));
    }
}

#[test]
fn formats_change_what_a_column_needs() {
    let mut book = Book::new(&["1234.5|Price|State|State|State"]);
    book.format("A1", "NumberFormat", t("#,##0.00"));
    book.font("B1", "Bold", OmValue::Bool(true));
    book.font("C1", "Size", n(22.0));
    book.format("D1", "IndentLevel", n(2.0));
    book.format("E1", "Orientation", n(90.0));
    book.fit_columns("A:E");
    // 1,234.50 has six digits, a comma, and a point.
    assert_eq!(book.width("A:A"), pixels(6.0 * 7.0 + 2.0 * 4.0 + 7.0));
    assert_eq!(book.width("B:B"), pixels(38.0));
    let large = book.width("C:C");
    assert!((9.0..10.5).contains(&large), "{large}");
    assert_eq!(book.width("D:D"), pixels(39.0 + 2.0 * 9.0));
    // Text that is turned up needs the height of a line.
    assert_eq!(book.width("E:E"), pixels(27.0));
}

#[test]
fn wrapped_text_keeps_its_lines_when_its_column_is_fitted() {
    let mut book =
        Book::new(&["Phone number with area code|first line\nsecond|first line\nsecond"]);
    book.format("A1:B1", "WrapText", OmValue::Bool(true));
    book.set_width("A:A", 14.0);
    book.set_width("B:B", 40.0);
    book.fit_columns("A:C");
    // "Phone number" and "with area code" are the lines, and the second is wider.
    let width = book.width("A:A");
    assert!((12.0..14.0).contains(&width), "{width}");
    let two_lines = book.width("B:B");
    assert!((7.5..9.0).contains(&two_lines), "{two_lines}");
    // Without wrapping, the text is one line.
    let one_line = book.width("C:C");
    assert!(one_line > 13.0, "{one_line}");
    assert_eq!(book.row_height("1:1"), n(30.0));

    book.fit_columns("A:C");
    assert_eq!(book.width("A:A"), width);
}

#[test]
fn merged_cells_and_filter_buttons_count_as_in_excel() {
    let mut book = Book::new(&[
        "A title over all the columns of the list",
        "",
        "State|World",
        "NY|1",
        "|2",
    ]);
    let title = book.range("A1:B1");
    book.call(title, "Merge", &[]);
    let below = book.range("B4:B5");
    book.call(below, "Merge", &[]);
    book.fit_columns("A:B");
    assert_eq!(book.width("A:A"), pixels(39.0));
    assert_eq!(book.width("B:B"), pixels(45.0));
    let list = book.range("A3:B5");
    book.call(list, "AutoFilter", &[]);
    book.fit_columns("A:B");
    assert_eq!(book.width("A:A"), pixels(39.0 + 16.0));
    assert_eq!(book.width("B:B"), pixels(45.0 + 16.0));
}

#[test]
fn hidden_columns_with_text_are_shown_and_the_text_of_hidden_rows_counts() {
    let mut book = Book::new(&["State|Fax", "World"]);
    book.hide("B:C");
    book.hide("2:2");
    book.fit_columns("A:C");
    assert_eq!(book.width("A:A"), pixels(45.0));
    assert_eq!(book.width("B:B"), pixels(28.0));
    assert_eq!(book.width("C:C"), 0.0);
}

#[test]
fn a_fitted_row_leaves_its_height_to_whoever_opens_the_file() {
    let mut book = Book::new(&["one\ntwo\nthree", "Fax"]);
    book.format("A1", "WrapText", OmValue::Bool(true));
    book.format("1:3", "RowHeight", n(99.0));
    book.hide("2:2");
    book.fit_rows("1:3");
    assert_eq!(book.row_height("1:1"), n(45.0));
    assert_eq!(book.row_height("2:2"), n(15.0));
    assert_eq!(book.row_height("3:3"), n(15.0));
    assert_eq!(book.row_height("2:4"), n(15.0));
    assert_eq!(book.row_height("1:4"), OmValue::Null);
    let xml = book.saved_sheet();
    assert!(
        !xml.contains("ht=") && !xml.contains("customHeight"),
        "{xml}"
    );
    let (_, mut book) = book.reopened();
    assert_eq!(book.row_height("1:1"), n(45.0));
}

#[test]
fn rows_are_as_high_as_their_largest_font_and_their_wrapped_text_need() {
    let mut book = Book::new(&[
        "State",
        "State",
        "a text that is too long for its column",
        "a text that is too long for its column",
        "",
        "State",
        "State",
    ]);
    book.font("B1", "Size", n(20.0));
    book.font("A2", "Size", n(8.0));
    book.format("A3:A4", "WrapText", OmValue::Bool(true));
    let merged = book.range("A4:B4");
    book.call(merged, "Merge", &[]);
    book.font("A6", "Size", n(24.0));
    let tall = book.range("A6:A7");
    book.call(tall, "Merge", &[]);
    // An empty cell has a font, too, and no row is lower than those with nothing in them.
    assert_eq!(book.row_height("1:1"), n(26.25));
    assert_eq!(book.row_height("2:2"), n(15.0));
    let OmValue::Number(wrapped) = book.row_height("3:3") else {
        panic!("one height");
    };
    assert!((60.0..=90.0).contains(&wrapped), "{wrapped}");
    // Text over several cells does not make their rows higher.
    assert_eq!(book.row_height("4:4"), n(15.0));
    assert_eq!(book.row_height("6:6"), n(15.0));
    // A wider column needs fewer lines.
    book.set_width("A:A", 60.0);
    assert_eq!(book.row_height("3:3"), n(15.0));

    // Rows that are fitted to some of their cells state their height.
    book.fit_rows("A1:A1");
    assert_eq!(book.row_height("1:1"), n(15.0));
    let xml = book.saved_sheet();
    assert!(
        xml.contains(r#"ht="15""#) && !xml.contains("customHeight"),
        "{xml}"
    );
    book.fit("A1:A1", "EntireRow");
    assert_eq!(book.row_height("1:1"), n(26.25));
}

#[test]
fn a_row_with_a_small_font_of_its_own_is_lower_than_the_others() {
    let mut book = Book::new(&["State", "State", "State"]);
    book.font("1:1", "Size", n(8.0));
    book.font("A2", "Size", n(8.0));
    assert_eq!(book.row_height("1:1"), n(11.25));
    assert_eq!(book.row_height("2:2"), n(15.0));
    let xml = book.saved_sheet();
    assert!(
        xml.contains(r#"ht="11.25""#) && !xml.contains("customHeight"),
        "{xml}"
    );
    book.format("1:3", "RowHeight", n(40.0));
    book.fit_rows("1:3");
    assert_eq!(book.row_height("1:1"), n(11.25));
    assert_eq!(book.row_height("2:2"), n(15.0));
    let (_, mut book) = book.reopened();
    assert_eq!(book.row_height("1:1"), n(11.25));
    book.font("1:1", "Size", n(20.0));
    assert_eq!(book.row_height("1:1"), n(26.25));
}

#[test]
fn a_fitted_row_follows_the_text_that_is_written_to_it() {
    let sheet = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetFormatPr defaultRowHeight="15"/><sheetData><row r="1" ht="60"><c r="A1"><v>1</v></c></row><row r="2" ht="60" customHeight="1"><c r="A2"><v>1</v></c></row></sheetData></worksheet>"#
    );
    let (mut package, _) = Book::new(&[]).reopened();
    edit(&mut package, SHEET, |_| sheet.clone());
    let (runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    let mut book = Book {
        runtime,
        workbook,
        sheet,
    };
    // Text in one line needs no other height, so what the file says stays.
    book.set_value("A1:A2", t("one line"));
    assert_eq!(book.row_height("1:1"), n(60.0));
    book.format("A2", "WrapText", OmValue::Bool(true));
    book.format("A1", "WrapText", OmValue::Bool(true));
    book.fit("A1:A1", "EntireRow");
    book.set_value("A1:A2", t("one\ntwo\nthree"));
    assert_eq!(book.row_height("1:1"), n(45.0));
    assert_eq!(book.row_height("2:2"), n(60.0));
}

#[test]
fn rows_that_a_filter_hides_stay_hidden() {
    let mut book = Book::new(&["State", "NY", "OH", "NY"]);
    book.format("1:4", "RowHeight", n(40.0));
    book.only("A1:A4", 1.0, "NY");
    book.fit_rows("1:4");
    assert_eq!(book.hidden_rows(4), [3]);
    assert_eq!(book.row_height("4:4"), n(15.0));
    let list = book.range("A1:A4");
    book.call(list, "AutoFilter", &[]);
    assert_eq!(book.row_height("3:3"), n(15.0));
}

#[test]
fn rows_of_a_worksheet_with_a_chosen_height_state_the_fitted_one() {
    let sheet = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetFormatPr defaultRowHeight="40" customHeight="1"/><cols><col min="1" max="1" width="30.7109375" bestFit="1" customWidth="1" outlineLevel="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#
    );
    let (mut package, _) = Book::new(&[]).reopened();
    edit(&mut package, SHEET, |_| sheet.clone());
    let (runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    let mut book = Book {
        runtime,
        workbook,
        sheet,
    };
    assert_eq!(book.row_height("1:1"), n(40.0));
    book.fit_rows("1:2");
    assert_eq!(book.row_height("1:1"), n(15.0));
    assert_eq!(book.row_height("2:2"), n(40.0));
    // What else the file says about a column stays.
    book.fit_columns("A:A");
    let xml = book.saved_sheet();
    assert!(
        xml.contains(
            r#"<col min="1" max="1" width="2" bestFit="1" customWidth="1" outlineLevel="1"/>"#
        ),
        "{xml}"
    );
}
