//! Filters and sort orders by color and by icon.

use super::real_file_shapes::{edit, open, text};
use super::tables::{Book, n, t};
use super::*;
use office_common::OmResult;

const SHEET: &str = "xl/worksheets/sheet1.xml";
const STYLES: &str = "xl/styles.xml";

const RED: f64 = 255.0;
const GREEN: f64 = 65_280.0;
const CELL_COLOR: f64 = 8.0;
const FONT_COLOR: f64 = 9.0;
const ICON: f64 = 10.0;
const NO_FILL: f64 = 12.0;
const NO_ICON: f64 = 14.0;

/// A list with headers and the numbers from 1 to 6 below them.
fn list() -> Book {
    Book::new(&["Number|Name", "1|a", "2|b", "3|c", "4|d", "5|e", "6|f"])
}

fn color(book: &mut Book, address: &str, part: &str, color: f64) {
    let range = book.range(address);
    let part = book.object(range, part);
    book.set(part, "Color", n(color));
}

fn filter(book: &mut Book, field: f64, criterion: OmValue, operator: f64) -> OmResult<OmValue> {
    let range = book.range("A1:B7");
    let args = [n(field), criterion, n(operator)];
    book.runtime.dispatch_invoke(range, "AutoFilter", &args)
}

fn hidden(book: &mut Book) -> Vec<u32> {
    let is_hidden = |row: &u32| {
        let range = book.range(&format!("{row}:{row}"));
        book.get(range, "Hidden") == OmValue::Bool(true)
    };
    (2..=7).filter(is_hidden).collect()
}

fn icon(book: &mut Book, set: f64, place: f64) -> OmValue {
    let workbook = book.workbook.0;
    let sets = book.object(workbook, "IconSets");
    let set = book.item(sets, "Item", n(set));
    OmValue::Object(book.item(set, "Item", n(place)))
}

/// The filter of a column.
fn column(book: &mut Book, field: f64) -> ObjectHandle {
    let filter = book.object(book.sheet, "AutoFilter");
    let columns = book.object(filter, "Filters");
    book.item(columns, "Item", n(field))
}

#[test]
fn a_filter_finds_the_fills_and_fonts_that_cells_have() {
    let mut book = list();
    color(&mut book, "A3", "Interior", RED);
    color(&mut book, "A5", "Interior", RED);
    color(&mut book, "A6", "Interior", GREEN);
    color(&mut book, "B4:B5", "Font", RED);

    filter(&mut book, 1.0, n(RED), CELL_COLOR).expect("by fill");
    assert_eq!(hidden(&mut book), [2, 4, 6, 7]);
    filter(&mut book, 2.0, n(RED), FONT_COLOR).expect("by font");
    assert_eq!(hidden(&mut book), [2, 3, 4, 6, 7]);

    let fill = column(&mut book, 1.0);
    assert_eq!(book.get(fill, "Operator"), n(CELL_COLOR));
    let interior = book.object(fill, "Criteria1");
    assert_eq!(book.get(interior, "Color"), n(RED));
    let font = column(&mut book, 2.0);
    assert_eq!(book.get(font, "Operator"), n(FONT_COLOR));
    assert_eq!(book.get(font, "Criteria1"), n(RED));

    let (package, mut reopened) = book.reopened();
    let sheet = text(&package, SHEET);
    assert!(
        sheet.contains(
            r#"<filterColumn colId="0"><colorFilter dxfId="0"/></filterColumn><filterColumn colId="1"><colorFilter dxfId="0" cellColor="0"/></filterColumn>"#
        ),
        "{sheet}"
    );
    let styles = text(&package, STYLES);
    assert!(
        styles.contains(
            r#"<dxfs count="1"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/><bgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs>"#
        ),
        "{styles}"
    );
    assert_eq!(hidden(&mut reopened), [2, 3, 4, 6, 7]);
    let filter = reopened.object(reopened.sheet, "AutoFilter");
    color(&mut reopened, "A5", "Interior", GREEN);
    reopened.call(filter, "ApplyFilter", &[]);
    assert_eq!(hidden(&mut reopened), [2, 3, 4, 5, 6, 7]);
    reopened.call(filter, "ShowAllData", &[]);
    assert_eq!(hidden(&mut reopened), [0; 0]);
}

#[test]
fn a_filter_finds_cells_without_a_fill_and_black_text() {
    let mut book = list();
    color(&mut book, "A3:A4", "Interior", RED);
    color(&mut book, "B2:B5", "Font", GREEN);
    let args = [n(1.0), OmValue::Missing, n(NO_FILL)];
    let range = book.range("A1:B7");
    book.call(range, "AutoFilter", &args);
    assert_eq!(hidden(&mut book), [3, 4]);
    // An automatic color is black.
    filter(&mut book, 2.0, n(0.0), FONT_COLOR).expect("by font");
    assert_eq!(hidden(&mut book), [2, 3, 4, 5]);

    let (package, mut reopened) = book.reopened();
    let styles = text(&package, STYLES);
    assert!(
        styles.contains(r#"<dxf><fill><patternFill patternType="none"/></fill></dxf>"#),
        "{styles}"
    );
    let first = column(&mut reopened, 1.0);
    assert_eq!(reopened.get(first, "Operator"), n(NO_FILL));
    let filter = reopened.object(reopened.sheet, "AutoFilter");
    reopened.call(filter, "ApplyFilter", &[]);
    assert_eq!(hidden(&mut reopened), [2, 3, 4, 5]);
}

#[test]
fn conditional_formats_and_parts_of_a_text_count() {
    let mut book = list();
    let range = book.range("A2:A7");
    let rules = book.object(range, "FormatConditions");
    let scale = expect_object_handle(book.call(rules, "AddColorScale", &[n(2.0)]));
    let points = book.object(scale, "ColorScaleCriteria");
    for (index, color) in [(1.0, RED), (2.0, GREEN)] {
        let point = book.item(points, "Item", n(index));
        let format = book.object(point, "FormatColor");
        book.set(format, "Color", n(color));
    }
    // The scale covers the fill of the cell.
    color(&mut book, "A5", "Interior", RED);
    filter(&mut book, 1.0, n(RED), CELL_COLOR).expect("by fill");
    assert_eq!(hidden(&mut book), [3, 4, 5, 6, 7]);

    let mut book = list();
    let range = book.range("B2:B7");
    let rules = book.object(range, "FormatConditions");
    // xlExpression, with a formula for the active cell
    let rule = book.call(rules, "Add", &[n(2.0), OmValue::Missing, t("=$A1>4")]);
    let font = book.object(expect_object_handle(rule), "Font");
    book.set(font, "Color", n(RED));
    let mut package = book.reopened().0;
    let rich = r#"<is><r><t>x</t></r><r><rPr><b/><color rgb="FFFF0000"/></rPr><t>y</t></r></is>"#;
    edit(&mut package, SHEET, |sheet| {
        let start = sheet.find(r#"<c r="B3""#).expect("cell");
        let end = start + sheet[start..].find("</c>").expect("end");
        format!(
            r#"{}<c r="B3" t="inlineStr">{rich}{}"#,
            &sheet[..start],
            &sheet[end..]
        )
    });
    let (runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    let mut book = Book {
        runtime,
        workbook,
        sheet,
    };
    filter(&mut book, 2.0, n(RED), FONT_COLOR).expect("by font");
    assert_eq!(hidden(&mut book), [2, 4, 5]);
    filter(&mut book, 2.0, n(0.0), FONT_COLOR).expect("by font");
    assert_eq!(hidden(&mut book), [6, 7]);
}

#[test]
fn a_color_goes_along_when_a_worksheet_is_copied_to_a_workbook_with_other_formats() {
    let mut book = list();
    color(&mut book, "A3", "Interior", RED);
    filter(&mut book, 1.0, n(RED), CELL_COLOR).expect("by fill");

    let bytes = list().reopened().0.to_bytes().expect("bytes");
    let options = OpenWorkbookSpec {
        bytes,
        format_hint: None,
        profile: ExcelProfile::Excel365,
        read_only: false,
    };
    let other = book.runtime.open_workbook(options).expect("open");
    let sheets = book.object(other.0, "Worksheets");
    let sheet = book.item(sheets, "Item", n(1.0));
    let range = expect_object_handle(book.call(sheet, "Range", &[t("B1:B7")]));
    // Its first format is about another color.
    let args = [n(1.0), n(GREEN), n(FONT_COLOR)];
    book.call(range, "AutoFilter", &args);
    book.call(book.sheet, "Copy", &[OmValue::Object(sheet)]);

    let copy = book.item(sheets, "Item", n(1.0));
    let filter = book.object(copy, "AutoFilter");
    let columns = book.object(filter, "Filters");
    let first = book.item(columns, "Item", n(1.0));
    let interior = book.object(first, "Criteria1");
    assert_eq!(book.get(interior, "Color"), n(RED));
}

/// Traffic lights for the numbers, whose steps are at 3 and 5.
fn with_icons(book: &mut Book) -> ObjectHandle {
    let range = book.range("A2:A7");
    let rules = book.object(range, "FormatConditions");
    let rule = expect_object_handle(book.call(rules, "AddIconSetCondition", &[]));
    let criteria = book.object(rule, "IconCriteria");
    for (index, value) in [(2.0, 3.0), (3.0, 5.0)] {
        let criterion = book.item(criteria, "Item", n(index));
        // xlConditionValueNumber
        book.set(criterion, "Type", n(0.0));
        book.set(criterion, "Value", n(value));
    }
    let last = book.item(criteria, "Item", n(3.0));
    // xlGreater
    book.set(last, "Operator", n(5.0));
    rule
}

#[test]
fn a_filter_finds_icons_and_cells_without_one() {
    let mut book = list();
    let rule = with_icons(&mut book);
    book.set_value("A3", t("text"));
    let yellow = icon(&mut book, 4.0, 2.0);
    filter(&mut book, 1.0, yellow, ICON).expect("by icon");
    assert_eq!(hidden(&mut book), [2, 3, 7]);
    let (package, mut reopened) = book.reopened();
    let sheet = text(&package, SHEET);
    assert!(
        sheet.contains(r#"<iconFilter iconSet="3TrafficLights1" iconId="1"/>"#),
        "{sheet}"
    );
    let first = column(&mut reopened, 1.0);
    assert_eq!(reopened.get(first, "Operator"), n(ICON));
    let found = reopened.object(first, "Criteria1");
    // xlIconYellowTrafficLight
    assert_eq!(reopened.get(found, "Index"), n(11.0));

    book.set(rule, "ReverseOrder", OmValue::Bool(true));
    let red = icon(&mut book, 4.0, 1.0);
    filter(&mut book, 1.0, red, ICON).expect("by icon");
    assert_eq!(hidden(&mut book), [2, 3, 4, 5, 6]);

    filter(&mut book, 1.0, OmValue::Missing, NO_ICON).expect("no icon");
    assert_eq!(hidden(&mut book), [2, 4, 5, 6, 7]);
    let first = column(&mut book, 1.0);
    assert_eq!(book.get(first, "Operator"), n(NO_ICON));
    let sheet = text(&book.reopened().0, SHEET);
    assert!(
        sheet.contains(r#"<iconFilter iconSet="3Arrows"/>"#),
        "{sheet}"
    );
}

#[test]
fn a_filter_finds_the_icons_of_excel_2010() {
    let mut book = list();
    let rule = with_icons(&mut book);
    let workbook = book.workbook.0;
    let sets = book.object(workbook, "IconSets");
    let stars = OmValue::Object(book.item(sets, "Item", n(18.0)));
    book.set(rule, "IconSet", stars);
    let half = icon(&mut book, 18.0, 2.0);
    filter(&mut book, 1.0, half, ICON).expect("by icon");
    assert_eq!(hidden(&mut book), [2, 3, 7]);
    let (package, mut reopened) = book.reopened();
    let sheet = text(&package, SHEET);
    assert!(
        sheet.contains(r#"<x14:iconFilter iconSet="3Stars" iconId="1"/></mc:Choice>"#),
        "{sheet}"
    );
    let filter = reopened.object(reopened.sheet, "AutoFilter");
    reopened.set_value("A2", n(4.0));
    reopened.call(filter, "ApplyFilter", &[]);
    assert_eq!(hidden(&mut reopened), [3, 7]);
}

/// A field that sorts the list, for a column with a key on `SortOn`.
fn field(book: &mut Book, key: &str, sort_on: f64, order: f64) -> ObjectHandle {
    let sort = book.object(book.sheet, "Sort");
    let range = OmValue::Object(book.range("A1:B7"));
    book.call(sort, "SetRange", &[range]);
    book.set(sort, "Header", n(1.0));
    let fields = book.object(sort, "SortFields");
    let key = OmValue::Object(book.range(key));
    expect_object_handle(book.call(fields, "Add", &[key, n(sort_on), n(order)]))
}

fn numbers(book: &mut Book) -> Vec<f64> {
    (2..=7)
        .map(|row| match book.value(&format!("A{row}")) {
            OmValue::Number(number) => number,
            value => panic!("{value:?}"),
        })
        .collect()
}

#[test]
fn colors_come_first_or_last_and_the_rest_keeps_its_order() {
    let mut book = list();
    color(&mut book, "A4", "Interior", RED);
    color(&mut book, "A6", "Interior", RED);
    color(&mut book, "B3", "Font", GREEN);
    // xlSortOnCellColor
    let first = field(&mut book, "A2:A7", 1.0, 1.0);
    let sought = book.object(first, "SortOnValue");
    book.set(sought, "Color", n(RED));
    assert_eq!(book.get(sought, "Color"), n(RED));
    // xlSortOnFontColor, xlDescending
    let second = field(&mut book, "B2:B7", 2.0, 2.0);
    let sought = book.object(second, "SortOnValue");
    book.set(sought, "Color", n(GREEN));
    let sort = book.object(book.sheet, "Sort");
    book.call(sort, "Apply", &[]);
    assert_eq!(numbers(&mut book), [3.0, 5.0, 1.0, 4.0, 6.0, 2.0]);

    let (package, mut reopened) = book.reopened();
    let sheet = text(&package, SHEET);
    assert!(
        sheet.contains(
            r#"<sortCondition sortBy="cellColor" ref="A2:A7" dxfId="0"/><sortCondition descending="1" sortBy="fontColor" ref="B2:B7" dxfId="1"/>"#
        ),
        "{sheet}"
    );
    let sort = reopened.object(reopened.sheet, "Sort");
    let fields = reopened.object(sort, "SortFields");
    let second = reopened.item(fields, "Item", n(2.0));
    assert_eq!(reopened.get(second, "SortOn"), n(2.0));
    let sought = reopened.object(second, "SortOnValue");
    assert_eq!(reopened.get(sought, "Color"), n(GREEN));
    reopened.call(sort, "Apply", &[]);
    assert_eq!(numbers(&mut reopened), [3.0, 5.0, 1.0, 4.0, 6.0, 2.0]);
}

#[test]
fn icons_and_cells_without_a_fill_can_come_first() {
    let mut book = list();
    with_icons(&mut book);
    // xlSortOnIcon
    let first = field(&mut book, "A2:A7", 3.0, 1.0);
    let green = icon(&mut book, 4.0, 3.0);
    book.call(first, "SetIcon", &[green]);
    let sort = book.object(book.sheet, "Sort");
    book.call(sort, "Apply", &[]);
    assert_eq!(numbers(&mut book), [6.0, 1.0, 2.0, 3.0, 4.0, 5.0]);
    let found = book.object(first, "SortOnValue");
    // xlIconGreenTrafficLight
    assert_eq!(book.get(found, "Index"), n(10.0));
    let sheet = text(&book.reopened().0, SHEET);
    assert!(
        sheet.contains(
            r#"<sortCondition sortBy="icon" ref="A2:A7" iconSet="3TrafficLights1" iconId="2"/>"#
        ),
        "{sheet}"
    );

    color(&mut book, "A2:A3", "Interior", RED);
    book.set(first, "SortOn", n(1.0));
    let sought = book.object(first, "SortOnValue");
    // xlNone
    book.set(sought, "ColorIndex", n(-4142.0));
    book.call(sort, "Apply", &[]);
    assert_eq!(numbers(&mut book), [2.0, 3.0, 4.0, 5.0, 6.0, 1.0]);
}

#[test]
fn what_cannot_be_looked_for_is_refused_and_changes_nothing() {
    let mut book = list();
    color(&mut book, "A3", "Interior", RED);
    let before = text(&book.reopened().0, STYLES);
    for (criterion, operator) in [
        (OmValue::Missing, CELL_COLOR),
        (n(-1.0), CELL_COLOR),
        (t("red"), FONT_COLOR),
        // xlFilterAutomaticFontColor
        (OmValue::Missing, 13.0),
        (n(1.0), ICON),
        (n(1.0), 15.0),
    ] {
        let result = filter(&mut book, 1.0, criterion.clone(), operator);
        assert!(result.is_err(), "{criterion:?} {operator}");
    }
    assert_eq!(book.get(book.sheet, "AutoFilterMode"), OmValue::Bool(false));

    let first = field(&mut book, "A2:A7", 1.0, 1.0);
    let sort = book.object(book.sheet, "Sort");
    let error = book.runtime.dispatch_invoke(sort, "Apply", &[]);
    assert!(error.expect_err("no color").message.contains("SortOnValue"));
    // xlSortOnValues
    book.set(first, "SortOn", n(0.0));
    let error = book.runtime.dispatch_get(first, "SortOnValue", &[]);
    assert!(error.is_err());
    assert_eq!(text(&book.reopened().0, STYLES), before);

    // A pattern is not a color, so the filter stays as it is.
    let mut package = book.reopened().0;
    edit(&mut package, STYLES, |styles| {
        let formats = r#"<dxfs count="1"><dxf><fill><patternFill patternType="gray125"><fgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs></styleSheet>"#;
        styles
            .replace(r#"<dxfs count="0"/>"#, "")
            .replace("</styleSheet>", formats)
    });
    edit(&mut package, SHEET, |sheet| {
        let filter = r#"</sheetData><autoFilter ref="A1:B7"><filterColumn colId="0"><colorFilter dxfId="0"/></filterColumn></autoFilter>"#;
        sheet.replace("</sheetData>", filter)
    });
    let (runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    let mut book = Book {
        runtime,
        workbook,
        sheet,
    };
    let filter = book.object(book.sheet, "AutoFilter");
    let result = book.runtime.dispatch_invoke(filter, "ApplyFilter", &[]);
    let error = result.expect_err("a pattern");
    assert!(error.message.contains("no single color"), "{error:?}");
    assert_eq!(hidden(&mut book), [0; 0]);
}
