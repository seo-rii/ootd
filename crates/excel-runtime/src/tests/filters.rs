//! `AutoFilter` from the object model to the saved file and back.

use super::real_file_shapes::text;
use super::tables::{Book, MAIN, n, t};
use super::*;

const SHEET: &str = "xl/worksheets/sheet1.xml";
const MISSING: OmValue = OmValue::Missing;

fn list(values: &[OmValue]) -> OmValue {
    OmValue::Array(office_common::OmArray::new(1, values.len(), values.to_vec()).expect("array"))
}

impl Book {
    fn filter(&mut self, address: &str, args: &[OmValue]) {
        let range = self.range(address);
        assert_eq!(
            self.call(range, "AutoFilter", args),
            OmValue::Bool(true),
            "{address}"
        );
    }

    fn refused(&mut self, address: &str, args: &[OmValue]) -> OmErrorCode {
        let range = self.range(address);
        self.runtime
            .dispatch_invoke(range, "AutoFilter", args)
            .expect_err(address)
            .code
    }

    /// The numbers of the visible ones among the first rows.
    fn shown(&mut self, last: u32) -> Vec<u32> {
        (1..=last)
            .filter(|row| {
                let range = self.range(&format!("{row}:{row}"));
                self.get(range, "Hidden") == OmValue::Bool(false)
            })
            .collect()
    }

    fn sheet_filter(&mut self) -> ObjectHandle {
        self.object(self.sheet, "AutoFilter")
    }
}

fn fruit() -> Book {
    Book::new(&[
        "Item|Price|Place",
        "Apple|3|North",
        "Pear|10|South",
        "Apple pie|7|North",
        "Plum|2|",
        "apple|12|East",
    ])
}

#[test]
fn a_filter_hides_rows_and_is_saved_with_its_name() {
    let mut book = fruit();
    let sheet = book.sheet;
    assert_eq!(book.get(sheet, "AutoFilterMode"), OmValue::Bool(false));
    assert_eq!(book.get(sheet, "AutoFilter"), OmValue::Empty);

    // One cell stands for the cells around it.
    book.filter("B3", &[n(1.0), t("Apple")]);
    assert_eq!(book.shown(6), [1, 2, 6]);
    let filter = book.sheet_filter();
    assert_eq!(book.address(filter, "Range"), "A1:C6");
    assert_eq!(book.get(filter, "FilterMode"), OmValue::Bool(true));
    assert_eq!(book.get(sheet, "FilterMode"), OmValue::Bool(true));

    // A second column narrows it down.
    book.filter("A1:C6", &[n(2.0), t(">5")]);
    assert_eq!(book.shown(6), [1, 6]);

    let (package, mut again) = book.reopened();
    let xml = text(&package, SHEET);
    for expected in [
        r#"<sheetPr filterMode="1"/>"#,
        r#"<autoFilter ref="A1:C6"><filterColumn colId="0"><filters><filter val="Apple"/></filters></filterColumn><filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="5"/></customFilters></filterColumn></autoFilter>"#,
    ] {
        assert!(xml.contains(expected), "{expected}\n{xml}");
    }
    assert!(
        text(&package, "xl/workbook.xml").contains("_xlnm._FilterDatabase"),
        "the filter has its name"
    );
    assert_eq!(again.shown(6), [1, 6]);

    // Without criteria, a column selects everything again.
    again.filter("A1", &[n(1.0)]);
    assert_eq!(again.shown(6), [1, 3, 4, 6]);
    let sheet = again.sheet;
    again.call(sheet, "ShowAllData", &[]);
    assert_eq!(again.shown(6), [1, 2, 3, 4, 5, 6]);
    assert_eq!(again.get(sheet, "AutoFilterMode"), OmValue::Bool(true));
    let error = again
        .runtime
        .dispatch_invoke(sheet, "ShowAllData", &[])
        .expect_err("nothing is filtered");
    assert_eq!(error.code, OmErrorCode::InvalidState);

    again.filter("A1", &[n(2.0), t("<5")]);
    again.set(sheet, "AutoFilterMode", OmValue::Bool(false));
    assert_eq!(again.shown(6), [1, 2, 3, 4, 5, 6]);
    let (package, _) = again.reopened();
    let xml = text(&package, SHEET);
    assert!(
        !xml.contains("autoFilter") && !xml.contains("filterMode"),
        "{xml}"
    );
}

#[test]
fn criteria_select_what_excel_selects() {
    let cases: [(&str, Vec<OmValue>, &[u32]); 17] = [
        ("equal text", vec![n(1.0), t("=apple")], &[1, 2, 6]),
        ("wildcards", vec![n(1.0), t("apple*")], &[1, 2, 4, 6]),
        ("other text", vec![n(1.0), t("<>*apple*")], &[1, 3, 5]),
        ("a number", vec![n(2.0), n(10.0)], &[1, 3]),
        ("blank", vec![n(3.0), t("=")], &[1, 5]),
        ("not blank", vec![n(3.0), t("<>")], &[1, 2, 3, 4, 6]),
        (
            "both",
            vec![n(2.0), t(">2"), n(1.0), t("<=10")],
            &[1, 2, 3, 4],
        ),
        (
            "either",
            vec![n(2.0), t("<3"), n(2.0), t(">=12")],
            &[1, 5, 6],
        ),
        (
            "one of two",
            vec![n(3.0), t("South"), n(2.0), t("East")],
            &[1, 3, 6],
        ),
        (
            "one of many",
            vec![
                n(1.0),
                list(&[t("Pear"), t("Plum"), t("Apple pie")]),
                n(7.0),
            ],
            &[1, 3, 4, 5],
        ),
        ("largest", vec![n(2.0), n(2.0), n(3.0)], &[1, 3, 6]),
        ("smallest", vec![n(2.0), n(1.0), n(4.0)], &[1, 5]),
        ("largest part", vec![n(2.0), n(40.0), n(5.0)], &[1, 3, 6]),
        (
            "smallest part",
            vec![n(2.0), n(60.0), n(6.0)],
            &[1, 2, 4, 5],
        ),
        (
            "above average",
            vec![n(2.0), n(33.0), n(11.0)],
            &[1, 3, 4, 6],
        ),
        ("below average", vec![n(2.0), n(34.0), n(11.0)], &[1, 2, 5]),
        ("text order", vec![n(1.0), t(">=pear")], &[1, 3, 5]),
    ];
    for (name, args, expected) in cases {
        let mut book = fruit();
        book.filter("A1:C6", &args);
        assert_eq!(book.shown(6), expected, "{name}");
        // What is saved selects the same rows when it is applied again.
        let (_, mut again) = book.reopened();
        let filter = again.sheet_filter();
        again.call(filter, "ApplyFilter", &[]);
        assert_eq!(again.shown(6), expected, "{name}, saved");
    }
}

#[test]
fn equality_is_about_what_cells_show_and_comparisons_about_values() {
    let mut book = Book::new(&["Amount", "1.234", "1.2", "5"]);
    let cells = book.range("A2:A4");
    book.set(cells, "NumberFormat", t("0.0"));
    book.filter("A1:A4", &[n(1.0), t("1.2")]);
    assert_eq!(book.shown(4), [1, 2, 3]);
    book.filter("A1:A4", &[n(1.0), t(">1.2")]);
    assert_eq!(book.shown(4), [1, 2, 4]);
}

#[test]
fn thousands_may_have_spaces_between_them() {
    let mut book = Book::new(&["Amount", "10000", "100"]);
    let cells = book.range("A2:A3");
    book.set(cells, "NumberFormat", t("#,##0.00"));
    book.filter("A1:A3", &[n(1.0), t("10\u{a0}000.00")]);
    assert_eq!(book.shown(3), [1, 2]);
}

#[test]
fn control_characters_in_criteria_survive_a_save() {
    let mut book = Book::new(&["Name", "x", "y"]);
    book.set_value("A2", t("a\u{1b}b\nc_x0041_"));
    book.filter("A1:A3", &[n(1.0), t("a\u{1b}b\nc_x0041_")]);
    let (package, mut again) = book.reopened();
    let xml = text(&package, SHEET);
    assert!(
        xml.contains(r#"<filter val="a_x001b_b_x000a_c_x005f_x0041_"/>"#),
        "{xml}"
    );
    let filter = again.sheet_filter();
    again.call(filter, "ApplyFilter", &[]);
    assert_eq!(again.shown(3), [1, 2]);
}

#[test]
fn dates_are_selected_by_their_parts() {
    // 15 January, 20 January, and 3 February 2024, and 15 January 2023.
    let mut book = Book::new(&["Day", "45306", "45311", "45325", "44941"]);
    let cells = book.range("A2:A5");
    book.set(cells, "NumberFormat", t("m/d/yyyy"));
    let args = [n(1.0), MISSING, n(7.0), list(&[n(1.0), t("1/1/2024")])];
    book.filter("A1:A5", &args);
    assert_eq!(book.shown(5), [1, 2, 3]);
    let (package, _) = book.reopened();
    let xml = text(&package, SHEET);
    assert!(
        xml.contains(r#"<dateGroupItem year="2024" month="1" dateTimeGrouping="month"/>"#),
        "{xml}"
    );

    let args = [
        n(1.0),
        MISSING,
        n(7.0),
        list(&[n(2.0), t("1/20/2024"), n(0.0), t("6/1/2023")]),
    ];
    book.filter("A1:A5", &args);
    assert_eq!(book.shown(5), [1, 3, 5]);
    book.filter("A1:A5", &[n(1.0), t(">=1/20/2024")]);
    assert_eq!(book.shown(5), [1, 3, 4]);
    // January of any year.
    book.filter("A1:A5", &[n(1.0), n(21.0), n(11.0)]);
    assert_eq!(book.shown(5), [1, 2, 3, 5]);
}

#[test]
fn filters_say_what_they_select() {
    let mut book = fruit();
    book.filter("A1:C6", &[n(1.0), t("Apple"), n(2.0), t("Pear")]);
    book.filter("A1:C6", &[n(2.0), n(3.0), n(3.0)]);
    let filter = book.sheet_filter();
    let filters = book.object(filter, "Filters");
    assert_eq!(book.get(filters, "Count"), n(3.0));
    let first = book.item(filters, "Item", n(1.0));
    assert_eq!(book.get(first, "On"), OmValue::Bool(true));
    assert_eq!(book.get(first, "Criteria1"), t("=Apple"));
    assert_eq!(book.get(first, "Operator"), n(2.0));
    assert_eq!(book.get(first, "Criteria2"), t("=Pear"));
    assert_eq!(book.get(first, "Count"), n(2.0));
    let second = book.item(filter, "Filters", n(2.0));
    assert_eq!(book.get(second, "Criteria1"), t(">=7"));
    assert_eq!(book.get(second, "Operator"), n(3.0));
    let third = book.item(filters, "Item", n(3.0));
    assert_eq!(book.get(third, "On"), OmValue::Bool(false));
    assert!(book.runtime.dispatch_get(third, "Criteria1", &[]).is_err());
    assert!(
        book.runtime
            .dispatch_invoke(filters, "Item", &[n(4.0)])
            .is_err()
    );

    let sheet = book.sheet;
    book.set(sheet, "AutoFilterMode", OmValue::Bool(false));
    let error = book
        .runtime
        .dispatch_get(first, "On", &[])
        .expect_err("the filter is gone");
    assert_eq!(error.code, OmErrorCode::NotFound);
}

#[test]
fn a_table_has_a_filter_of_its_own() {
    let mut book = fruit();
    let table = book.add_table("A1:C6", 1.0);
    book.filter("B2", &[n(3.0), t("North")]);
    assert_eq!(book.shown(6), [1, 2, 4]);
    let sheet = book.sheet;
    assert_eq!(book.get(sheet, "AutoFilterMode"), OmValue::Bool(false));
    let filter = book.object(table, "AutoFilter");
    assert_eq!(book.address(filter, "Range"), "A1:C6");

    let (package, mut again) = book.reopened();
    let xml = text(&package, "xl/tables/table1.xml");
    assert!(
        xml.contains(r#"<autoFilter ref="A1:C6"><filterColumn colId="2"><filters><filter val="North"/></filters></filterColumn></autoFilter>"#),
        "{xml}"
    );
    assert!(!text(&package, SHEET).contains("autoFilter"));
    assert_eq!(again.shown(6), [1, 2, 4]);

    book.set(table, "ShowAutoFilter", OmValue::Bool(false));
    assert_eq!(book.shown(6), [1, 2, 3, 4, 5, 6]);
    assert_eq!(book.get(table, "AutoFilter"), OmValue::Empty);
    book.set(table, "ShowAutoFilterDropDown", OmValue::Bool(false));
    let (package, _) = book.reopened();
    let xml = text(&package, "xl/tables/table1.xml");
    assert_eq!(xml.matches(r#"hiddenButton="1""#).count(), 3, "{xml}");
}

#[test]
fn a_filter_follows_rows_and_columns() {
    let mut book = fruit();
    book.filter("A1:C6", &[n(3.0), t("North")]);
    let row = book.range("1:1");
    book.call(row, "Insert", &[]);
    assert_eq!(book.shown(7), [1, 2, 3, 5]);
    let column = book.range("A:A");
    book.call(column, "Delete", &[]);
    let filter = book.sheet_filter();
    assert_eq!(book.address(filter, "Range"), "A2:B7");
    let place = book.item(filter, "Filters", n(2.0));
    assert_eq!(book.get(place, "Criteria1"), t("=North"));
    // A filter goes with the headers, and the hidden rows come back.
    let headers = book.range("2:2");
    book.call(headers, "Delete", &[]);
    let sheet = book.sheet;
    assert_eq!(book.get(sheet, "AutoFilterMode"), OmValue::Bool(false));
    assert_eq!(book.shown(6), [1, 2, 3, 4, 5, 6]);
    book.reopened();
}

#[test]
fn a_filter_is_undisturbed_by_what_is_refused() {
    let mut book = fruit();
    book.filter("A1:C6", &[n(3.0), t("North")]);
    let refusals = [
        ("A1:C6", vec![n(4.0), t("x")], OmErrorCode::InvalidArgument),
        ("A1:C6", vec![n(0.0), t("x")], OmErrorCode::InvalidArgument),
        ("A1:C6", vec![MISSING, t("x")], OmErrorCode::InvalidArgument),
        ("F1:G9", vec![n(1.0), t("x")], OmErrorCode::InvalidState),
        (
            "A1",
            vec![n(1.0), n(255.0), n(8.0)],
            OmErrorCode::Unsupported,
        ),
        (
            "A1",
            vec![n(2.0), n(501.0), n(3.0)],
            OmErrorCode::InvalidArgument,
        ),
        (
            "A1",
            vec![n(2.0), n(35.0), n(11.0)],
            OmErrorCode::InvalidArgument,
        ),
    ];
    let before = save_bytes(&book);
    for (address, args, code) in refusals {
        assert_eq!(book.refused(address, &args), code, "{address} {args:?}");
    }
    assert_eq!(save_bytes(&book), before);
    assert_eq!(book.shown(6), [1, 2, 4]);

    let mut empty = Book::new(&[""]);
    assert_eq!(empty.refused("A1", &[]), OmErrorCode::InvalidArgument);
}

fn save_bytes(book: &Book) -> Vec<u8> {
    super::real_file_shapes::save(&book.runtime, book.workbook)
        .to_bytes()
        .expect("bytes")
}

#[test]
fn rows_hidden_by_hand_stay_hidden_when_a_filter_without_criteria_comes_and_goes() {
    let mut book = fruit();
    let row = book.range("3:3");
    book.set(row, "Hidden", OmValue::Bool(true));
    book.filter("A1:C6", &[]);
    assert_eq!(book.shown(6), [1, 2, 4, 5, 6]);
    book.filter("A1:C6", &[]);
    assert_eq!(book.shown(6), [1, 2, 4, 5, 6]);
    let sheet = book.sheet;
    assert_eq!(book.get(sheet, "AutoFilterMode"), OmValue::Bool(false));
}

#[test]
fn a_filter_from_a_file_keeps_what_is_not_read() {
    let filter = r#"<autoFilter ref="A1:B3" xr:uid="{1}" xmlns:xr="urn:x"><filterColumn colId="0"><iconFilter iconSet="3Arrows" iconId="1"/></filterColumn></autoFilter>"#;
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    super::real_file_shapes::edit(&mut package, SHEET, |_| {
        format!(
            r#"<worksheet xmlns="{MAIN}"><sheetPr filterMode="1"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2" hidden="1"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row></sheetData>{filter}</worksheet>"#
        )
    });
    let (runtime, workbook, sheet) =
        super::real_file_shapes::open(package.to_bytes().expect("bytes"));
    let mut book = Book {
        runtime,
        workbook,
        sheet,
    };
    book.set_value("A1", n(5.0));
    let (package, _) = book.reopened();
    let xml = text(&package, SHEET);
    assert!(xml.contains(filter), "{xml}");
    // It cannot be applied together with new criteria, so nothing changes.
    assert_eq!(
        book.refused("A1:B3", &[n(2.0), t("x")]),
        OmErrorCode::Unsupported
    );
    assert_eq!(book.shown(3), [1, 3]);
    let filter = book.sheet_filter();
    book.call(filter, "ShowAllData", &[]);
    assert_eq!(book.shown(3), [1, 2, 3]);
}
