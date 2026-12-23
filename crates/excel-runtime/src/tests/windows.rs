//! The active sheet, the selection, and the window, from the file and into it.

use super::real_file_shapes::{edit, save, text};
use super::tables::{Book, n, t};
use super::validations::book_of;
use super::*;

const SHEET: &str = "xl/worksheets/sheet1.xml";
const WORKBOOK: &str = "xl/workbook.xml";
const OFF: OmValue = OmValue::Bool(false);
const ON: OmValue = OmValue::Bool(true);

impl Book {
    pub(super) fn application(&self) -> ObjectHandle {
        self.runtime.root_application()
    }

    pub(super) fn window(&mut self) -> ObjectHandle {
        self.object(self.application(), "ActiveWindow")
    }

    fn set_window(&mut self, member: &str, value: OmValue) {
        let window = self.window();
        self.set(window, member, value);
    }

    fn window_member(&mut self, member: &str) -> OmValue {
        let window = self.window();
        self.get(window, member)
    }

    fn selected(&mut self) -> String {
        self.address(self.application(), "Selection")
    }

    pub(super) fn active_sheet(&mut self) -> String {
        let sheet = self.object(self.application(), "ActiveSheet");
        expect_text(self.get(sheet, "Name"))
    }

    pub(super) fn sheet_named(&mut self, name: &str) -> ObjectHandle {
        let sheets = self.object(self.workbook.0, "Worksheets");
        self.item(sheets, "Item", t(name))
    }

    /// `rows,columns` before the split, and the first cell after it.
    fn panes(&mut self) -> String {
        let [rows, columns, top, left] = ["SplitRow", "SplitColumn", "ScrollRow", "ScrollColumn"]
            .map(|member| expect_number(self.window_member(member)));
        format!("{rows},{columns} {top},{left}")
    }

    fn view_xml(&self) -> String {
        let sheet = self.sheet_xml();
        let start = sheet.find("<sheetViews>").expect("views") + "<sheetViews>".len();
        sheet[start..sheet.find("</sheetViews>").expect("end of views")].to_string()
    }
}

/// Three sheets, of which the second is active with cells selected.
pub(super) fn three_sheets() -> Book {
    let mut book = Book::new(&["1"]);
    let sheets = book.object(book.workbook.0, "Worksheets");
    for _ in 0..2 {
        let last = expect_number(book.get(sheets, "Count"));
        let last = book.item(sheets, "Item", n(last));
        book.call(sheets, "Add", &[OmValue::Missing, OmValue::Object(last)]);
    }
    let second = book.sheet_named("Sheet2");
    book.call(second, "Activate", &[]);
    let range = expect_object_handle(book.call(second, "Range", &[t("B2:C3")]));
    book.call(range, "Select", &[]);
    book
}

fn view_tag(content: &str) -> String {
    format!("<sheetView {content} workbookViewId=\"0\">")
}

#[test]
fn a_file_opens_with_its_active_sheet_and_selection() {
    let (package, mut again) = three_sheets().reopened();
    let workbook = text(&package, WORKBOOK);
    assert!(workbook.contains("activeTab=\"1\""), "{workbook}");
    assert_eq!(again.active_sheet(), "Sheet2");
    assert_eq!(again.selected(), "B2:C3");
    assert_eq!(again.address(again.application(), "ActiveCell"), "B2");
    // Only one sheet is selected.
    let selected = (1..=3)
        .map(|sheet| text(&package, &format!("xl/worksheets/sheet{sheet}.xml")))
        .filter(|sheet| sheet.contains("tabSelected=\"1\""))
        .count();
    assert_eq!(selected, 1);

    // The active cell need not be the first of what is selected.
    let mut book = book_of(
        "<sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\"><selection activeCell=\"D5\" activeCellId=\"1\" sqref=\"A1 C4:D5\"/></sheetView></sheetViews><sheetData/>",
    );
    assert_eq!(book.selected(), "A1,C4:D5");
    assert_eq!(book.address(book.application(), "ActiveCell"), "D5");
}

#[test]
fn a_sheet_that_comes_back_has_its_selection_still() {
    let mut book = three_sheets();
    book.call(book.sheet, "Activate", &[]);
    assert_eq!(book.selected(), "A1");
    book.select("C7");
    let second = book.sheet_named("Sheet2");
    book.call(second, "Select", &[]);
    assert_eq!(book.selected(), "B2:C3");
    book.call(book.sheet, "Activate", &[]);
    assert_eq!(book.selected(), "C7");
}

#[test]
fn what_is_selected_is_no_change_to_save() {
    let mut book = Book::new(&["1"]);
    book.set(book.workbook.0, "Saved", ON);
    book.select("B5");
    book.set_window("ScrollRow", n(3.0));
    assert_eq!(book.get(book.workbook.0, "Saved"), ON);
    // It goes along when the workbook is saved for another reason or without one.
    assert_eq!(
        book.view_xml(),
        "<sheetView workbookViewId=\"0\" topLeftCell=\"A3\"><selection activeCell=\"B5\" sqref=\"B5\"/></sheetView>"
    );
    book.set_window("DisplayGridlines", OFF);
    assert_eq!(book.get(book.workbook.0, "Saved"), OFF);
}

#[test]
fn the_active_sheet_is_right_after_sheets_come_and_go() {
    let active_tab = |book: &Book| {
        let workbook = text(&save(&book.runtime, book.workbook), WORKBOOK);
        let after = workbook.split_once("activeTab=\"").map(|(_, after)| after);
        after.map_or(0, |after| after[..1].parse::<usize>().expect("tab"))
    };
    let mut book = three_sheets();
    // A move takes the place along.
    let first = book.sheet_named("Sheet1");
    let last = book.sheet_named("Sheet3");
    book.call(first, "Move", &[OmValue::Missing, OmValue::Object(last)]);
    assert_eq!(
        (book.active_sheet().as_str(), active_tab(&book)),
        ("Sheet2", 0)
    );

    // What comes after a sheet that is hidden or deleted is active next, or else what is last.
    let mut book = three_sheets();
    let second = book.sheet_named("Sheet2");
    book.set(second, "Visible", OFF);
    assert_eq!(
        (book.active_sheet().as_str(), active_tab(&book)),
        ("Sheet3", 2)
    );
    book.set(book.application(), "DisplayAlerts", OFF);
    let third = book.sheet_named("Sheet3");
    book.call(third, "Delete", &[]);
    assert_eq!(
        (book.active_sheet().as_str(), active_tab(&book)),
        ("Sheet1", 0)
    );

    // A copy is active, and the source is selected no more.
    let mut book = three_sheets();
    let second = book.sheet_named("Sheet2");
    book.call(second, "Copy", &[OmValue::Object(second)]);
    assert_eq!(
        (book.active_sheet().as_str(), active_tab(&book)),
        ("Sheet2 (2)", 1)
    );
    let package = save(&book.runtime, book.workbook);
    let selected = package
        .parts()
        .iter()
        .filter(|part| String::from_utf8_lossy(&part.bytes).contains("tabSelected=\"1\""));
    assert_eq!(selected.count(), 1);
}

#[test]
fn panes_freeze_at_the_active_cell() {
    for (cell, panes, xml) in [
        (
            "B3",
            "2,1 3,2",
            "<pane xSplit=\"1\" ySplit=\"2\" topLeftCell=\"B3\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"topRight\" activeCell=\"B1\" sqref=\"B1\"/><selection pane=\"bottomLeft\" activeCell=\"A3\" sqref=\"A3\"/><selection pane=\"bottomRight\" activeCell=\"B3\" sqref=\"B3\"/>",
        ),
        (
            "A2",
            "1,0 2,1",
            "<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\" activeCell=\"A2\" sqref=\"A2\"/>",
        ),
        (
            "C1",
            "0,2 1,3",
            "<pane xSplit=\"2\" topLeftCell=\"C1\" activePane=\"topRight\" state=\"frozen\"/><selection pane=\"topRight\" activeCell=\"C1\" sqref=\"C1\"/>",
        ),
    ] {
        let mut book = Book::new(&["1"]);
        book.select(cell);
        book.set_window("FreezePanes", ON);
        assert_eq!(book.panes(), panes, "{cell}");
        assert_eq!(
            book.view_xml(),
            format!("<sheetView workbookViewId=\"0\">{xml}</sheetView>")
        );
        let (_, mut again) = book.reopened();
        assert_eq!(again.window_member("FreezePanes"), ON);
        assert_eq!(again.window_member("Split"), OFF);
        assert_eq!(again.panes(), panes);
        assert_eq!(again.selected(), cell);
        again.set_window("FreezePanes", OFF);
        assert_eq!(again.panes(), "0,0 1,1");
        assert!(!again.view_xml().contains("pane"), "{}", again.view_xml());
    }
}

#[test]
fn panes_freeze_where_the_window_is_split() {
    let mut book = Book::new(&["1"]);
    book.set_window("SplitColumn", n(1.0));
    book.set_window("SplitRow", n(1.0));
    assert_eq!(book.window_member("Split"), ON);
    // A column is 64 pixels wide and a row 15 points high, and the headings come before them.
    assert!(
        book.view_xml()
            .contains("<pane xSplit=\"1350\" ySplit=\"600\" topLeftCell=\"B2\"/>"),
        "{}",
        book.view_xml()
    );
    book.set_window("FreezePanes", ON);
    assert_eq!(book.panes(), "1,1 2,2");
    let (_, mut again) = book.reopened();
    assert_eq!(again.panes(), "1,1 2,2");
    assert_eq!(again.window_member("Split"), ON);
    assert_eq!(
        {
            let window = again.window();
            again.refusal(window, "Split", OFF)
        },
        OmErrorCode::InvalidArgument
    );
    // Another count of rows moves what is frozen, and the split comes back in the end.
    again.set_window("SplitRow", n(3.0));
    assert_eq!(again.panes(), "3,1 4,2");
    again.set_window("FreezePanes", OFF);
    assert_eq!(again.window_member("FreezePanes"), OFF);
    assert_eq!(again.window_member("SplitRow"), n(3.0));
    assert!(
        again.view_xml().contains("ySplit=\"1200\""),
        "{}",
        again.view_xml()
    );
    again.set_window("Split", OFF);
    assert_eq!(again.panes(), "0,0 1,1");
}

#[test]
fn a_frozen_window_scrolls_behind_what_is_frozen() {
    let mut book = Book::new(&["1"]);
    book.select("A3");
    book.set_window("FreezePanes", ON);
    for (row, reported) in [(40.0, 40.0), (1.0, 3.0)] {
        book.set_window("ScrollRow", n(row));
        assert_eq!(book.window_member("ScrollRow"), n(reported));
    }
    let window = book.window();
    book.call(window, "SmallScroll", &[n(5.0), OmValue::Missing, n(2.0)]);
    assert_eq!(book.panes(), "2,0 8,3");
    assert!(book.view_xml().contains("topLeftCell=\"C8\""));

    // Rows that come in do not change how many are frozen, nor what is selected.
    let row = book.range("1:1");
    book.call(row, "Insert", &[]);
    assert_eq!(book.panes(), "2,0 8,3");
    assert_eq!(book.selected(), "A3");
}

#[test]
fn what_depends_on_a_screen_is_refused() {
    let mut book = Book::new(&["1"]);
    let window = book.window();
    for (cell, member) in [
        ("A1", "FreezePanes"),
        ("A500", "FreezePanes"),
        ("B2", "Split"),
    ] {
        book.select(cell);
        let code = book.refusal(window, member, ON);
        assert_eq!(code, OmErrorCode::Unsupported, "{cell} {member}");
    }
    assert_eq!(book.refusal(window, "Zoom", ON), OmErrorCode::Unsupported);
    for (member, value) in [
        ("Zoom", n(500.0)),
        ("View", n(4.0)),
        ("ScrollRow", n(0.0)),
        ("SplitColumn", n(-1.0)),
        ("TabRatio", n(2.0)),
    ] {
        let code = book.refusal(window, member, value);
        assert_eq!(code, OmErrorCode::InvalidArgument, "{member}");
    }
    // Scrolled there, the cell is in the window.
    book.set_window("ScrollRow", n(490.0));
    book.select("A500");
    book.set_window("FreezePanes", ON);
    assert_eq!(book.panes(), "10,0 500,1");
}

#[test]
fn a_window_shows_the_parts_that_it_is_told_to() {
    let mut book = Book::new(&["1"]);
    let settings = [
        ("DisplayGridlines", ON, OFF),
        ("DisplayHeadings", ON, OFF),
        ("DisplayZeros", ON, OFF),
        ("DisplayFormulas", OFF, ON),
        ("DisplayOutline", ON, OFF),
        ("DisplayRightToLeft", OFF, ON),
        ("DisplayWorkbookTabs", ON, OFF),
        ("DisplayHorizontalScrollBar", ON, OFF),
        ("DisplayVerticalScrollBar", ON, OFF),
        ("TabRatio", n(0.6), n(0.25)),
        ("Zoom", n(100.0), n(75.0)),
    ];
    for (member, old, new) in &settings {
        assert_eq!(book.window_member(member), *old, "{member}");
        book.set_window(member, new.clone());
    }
    let (package, mut again) = book.reopened();
    for (member, _, new) in &settings {
        assert_eq!(again.window_member(member), *new, "{member}");
    }
    let expected = view_tag(
        "showGridLines=\"0\" showRowColHeaders=\"0\" showZeros=\"0\" showFormulas=\"1\" showOutlineSymbols=\"0\" rightToLeft=\"1\" zoomScale=\"75\" zoomScaleNormal=\"75\"",
    );
    let sheet = text(&package, SHEET);
    for attribute in expected.split(' ').filter(|part| part.contains("=\"")) {
        assert!(
            sheet.contains(attribute.trim_end_matches('>')),
            "{attribute} {sheet}"
        );
    }
    assert!(
        text(&package, WORKBOOK).contains(
            "<workbookView showHorizontalScroll=\"0\" showVerticalScroll=\"0\" showSheetTabs=\"0\" tabRatio=\"250\"/>"
        ),
        "{}",
        text(&package, WORKBOOK)
    );

    // Each way to look at a sheet has a zoom of its own.
    again.set_window("View", n(2.0));
    assert_eq!(again.window_member("Zoom"), n(60.0));
    again.set_window("Zoom", n(90.0));
    again.set_window("View", n(1.0));
    assert_eq!(again.window_member("Zoom"), n(75.0));
    again.set_window("View", n(2.0));
    assert_eq!(again.window_member("Zoom"), n(90.0));
    again.set_window("View", n(1.0));
    again.select("B2");
    again.set_window("FreezePanes", ON);
    let window = again.window();
    assert_eq!(
        again.refusal(window, "View", n(3.0)),
        OmErrorCode::InvalidArgument
    );
}

#[test]
fn windows_go_by_their_captions() {
    let mut book = Book::new(&["1"]);
    let first = book.workbook;
    let caption = expect_text(book.window_member("Caption"));
    let workbooks = book.object(book.application(), "Workbooks");
    book.call(workbooks, "Add", &[]);
    let windows = book.object(book.application(), "Windows");
    assert_eq!(book.get(windows, "Count"), n(2.0));
    let active = book.item(windows, "Item", n(1.0));
    assert_ne!(book.get(active, "Caption"), t(&caption));
    let window = expect_object_handle(book.call(book.application(), "Windows", &[t(&caption)]));
    book.call(window, "Activate", &[]);
    assert_eq!(
        book.get(book.application(), "ActiveWorkbook"),
        OmValue::Object(first.0)
    );
    assert_eq!(book.get(window, "Index"), n(1.0));
    let own = book.object(first.0, "Windows");
    assert_eq!(book.get(own, "Count"), n(1.0));
    let missing = book
        .runtime
        .dispatch_invoke(windows, "Item", &[t("no such book")])
        .expect_err("missing window");
    assert_eq!(missing.code, OmErrorCode::NotFound);
}

#[test]
fn a_workbook_without_a_window_gets_one_when_it_needs_it() {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    edit(&mut package, WORKBOOK, |xml| {
        assert!(!xml.contains("bookViews"), "{xml}");
        xml
    });
    let mut book = Book::of(package.to_bytes().expect("bytes"));
    let before = text(&save(&book.runtime, book.workbook), WORKBOOK);
    assert!(!before.contains("bookViews"));
    book.select("B2");
    let after = text(&save(&book.runtime, book.workbook), WORKBOOK);
    assert_eq!(
        after,
        before.replace("<sheets>", "<bookViews><workbookView/></bookViews><sheets>")
    );
}
