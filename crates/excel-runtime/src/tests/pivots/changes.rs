//! Changing pivot tables: fields, items, filters, orders, and options.

use super::refresh::{crossed, products, with_part};
use super::*;

/// The numbers of `XlPivotFieldOrientation`.
pub(super) const HIDDEN: f64 = 0.0;
pub(super) const ROW: f64 = 1.0;
pub(super) const COLUMN: f64 = 2.0;
pub(super) const PAGE: f64 = 3.0;
pub(super) const DATA: f64 = 4.0;

pub(super) fn text(text: &str) -> OmValue {
    OmValue::Text(text.to_string())
}

pub(super) fn number(number: f64) -> OmValue {
    OmValue::Number(number)
}

pub(super) fn texts(texts: &[&str]) -> OmValue {
    let values = texts.iter().map(|own| text(own)).collect();
    OmValue::Array(OmArray::new(1, texts.len(), values).expect("an array"))
}

impl Book {
    pub(super) fn try_set(
        &mut self,
        of: ObjectHandle,
        member: &str,
        value: OmValue,
    ) -> OmResult<()> {
        self.runtime.dispatch_set(of, member, value, &[])
    }

    pub(super) fn set(&mut self, of: ObjectHandle, member: &str, value: OmValue) {
        let set = self.try_set(of, member, value);
        set.unwrap_or_else(|error| panic!("{member}: {error}"));
    }

    pub(super) fn invoke(&mut self, of: ObjectHandle, member: &str, args: &[OmValue]) -> OmValue {
        let value = self.runtime.dispatch_invoke(of, member, args);
        value.unwrap_or_else(|error| panic!("{member}: {error}"))
    }

    pub(super) fn message(&mut self, of: ObjectHandle, member: &str, args: &[OmValue]) -> String {
        let value = self.runtime.dispatch_invoke(of, member, args);
        value.expect_err("an error").message
    }

    /// The range of the pivot table and what is in it.
    pub(super) fn table(&mut self) -> String {
        let range = self.table_range();
        format!("{range}\n{}", self.shown(&range))
    }

    /// The range with the page fields and what is in it.
    pub(super) fn whole_table(&mut self) -> String {
        let table = self.pivot();
        let range = self.address(table, "TableRange2");
        format!("{range}\n{}", self.shown(&range))
    }

    pub(super) fn item(&mut self, field: &str, item: &str) -> ObjectHandle {
        let field = self.field("PivotFields", field);
        self.object(field, "PivotItems", &[text(item)])
    }

    /// The same workbook after it was saved and opened again.
    pub(super) fn reopened(&self) -> Book {
        Book::open(self.save().to_bytes().expect("bytes"))
    }

    /// Checks what the pivot table shows, now and after the workbook was saved and refreshed.
    #[track_caller]
    pub(super) fn assert_shows(&mut self, expected: &str) {
        assert_eq!(self.whole_table(), expected);
        let mut other = self.reopened();
        assert_eq!(other.whole_table(), expected, "after saving");
        other.refresh();
        assert_eq!(other.whole_table(), expected, "after a refresh");
    }
}

#[test]
fn a_field_comes_to_the_columns_and_goes_again() {
    let mut book = products().book();
    let region = book.field("PivotFields", "Region");
    book.set(region, "Orientation", number(COLUMN));
    let crossed = "A3:D8
Sum of Units|Column Labels||
Row Labels|North|South|Grand Total
Apple|16|7|23
Fig||17|17
Pear|5|11|16
Grand Total|21|35|56";
    book.assert_shows(crossed);
    assert_eq!(book.text(region, "Orientation"), "2");
    let table = book.pivot();
    assert_eq!(book.names(table, "ColumnFields"), ["Region"]);

    book.set(region, "Orientation", number(HIDDEN));
    let plain = "A3:B7
Row Labels|Sum of Units
Apple|23
Fig|17
Pear|16
Grand Total|56";
    book.assert_shows(plain);
    assert_eq!(book.shown("C3:D8"), "|\n|\n|\n|\n|\n|");
    assert_eq!(book.text(region, "Orientation"), "0");
}

#[test]
fn a_field_comes_inside_the_others_on_its_axis() {
    let mut book = products().book();
    let region = book.field("PivotFields", "Region");
    book.set(region, "Orientation", number(ROW));
    let inside = "A3:B12
Row Labels|Sum of Units
Apple|23
North|16
South|7
Fig|17
South|17
Pear|16
North|5
South|11
Grand Total|56";
    book.assert_shows(inside);
    assert_eq!(book.text(region, "Position"), "2");

    book.set(region, "Position", number(1.0));
    let outside = "A3:B11
Row Labels|Sum of Units
North|21
Apple|16
Pear|5
South|35
Apple|7
Fig|17
Pear|11
Grand Total|56";
    book.assert_shows(outside);
    assert_eq!(book.shown("A12:B12"), "|");
    let error = book.try_set(region, "Position", number(3.0));
    assert!(error.is_err(), "there are only two fields");
}

#[test]
fn page_fields_are_above_the_table() {
    let mut book = products().book();
    let region = book.field("PivotFields", "Region");
    book.set(region, "Orientation", number(PAGE));
    let pages = "A1:B7
Region|(All)
|
Row Labels|Sum of Units
Apple|23
Fig|17
Pear|16
Grand Total|56";
    book.assert_shows(pages);
    let price = book.field("PivotFields", "Price");
    book.set(price, "Orientation", number(PAGE));
    let pages = "A1:B8
Region|(All)
Price|(All)
|
Row Labels|Sum of Units
Apple|23
Fig|17
Pear|16
Grand Total|56";
    book.assert_shows(pages);

    book.set(region, "CurrentPage", text("north"));
    assert_eq!(
        book.whole_table(),
        "A1:B7
Region|North
Price|(All)
|
Row Labels|Sum of Units
Apple|16
Pear|5
Grand Total|21"
    );
    let page = book.object(region, "CurrentPage", &[]);
    assert_eq!(book.text(page, "Name"), "North");
    // One page that is shown becomes one item that is.
    book.set(region, "Orientation", number(ROW));
    book.set(price, "CurrentPage", number(2.0));
    assert_eq!(
        book.whole_table(),
        "A2:B7
Price|2
|
Row Labels|Sum of Units
Apple|16
North|16
Grand Total|16"
    );
    book.set(price, "CurrentPage", text("(All)"));
    let table = book.pivot();
    book.invoke(table, "ClearAllFilters", &[]);
    assert_eq!(book.table_range(), "A4:B13");
    let error = book.try_set(region, "CurrentPage", text("North"));
    assert!(error.is_err(), "the field is not a page field any more");
}

#[test]
fn several_pages_can_be_shown() {
    let mut book = products().book();
    let region = book.field("PivotFields", "Product");
    book.set(region, "Orientation", number(PAGE));
    let fig = book.item("Product", "Fig");
    book.set(fig, "Visible", OmValue::Bool(false));
    book.assert_shows(
        "A1:B4
Product|(Multiple Items)
|
Sum of Units|
39|",
    );
}

#[test]
fn items_are_hidden_but_not_the_last_one() {
    let mut book = crossed().book();
    let fig = book.item("Product", "Fig");
    book.set(fig, "Visible", OmValue::Bool(false));
    book.assert_shows(
        "A3:D7
Sum of Units|Column Labels||
Row Labels|North|South|Grand Total
Apple|16|7|23
Pear|5|11|16
Grand Total|21|18|39",
    );
    assert_eq!(book.text(fig, "Visible"), "false");
    let north = book.item("Region", "North");
    book.set(north, "Visible", OmValue::Bool(false));
    let south = book.item("Region", "South");
    let error = book.try_set(south, "Visible", OmValue::Bool(false));
    assert!(
        error
            .expect_err("an error")
            .message
            .contains("at least one")
    );

    let product = book.field("PivotFields", "Product");
    book.invoke(product, "ClearManualFilter", &[]);
    assert_eq!(book.text(fig, "Visible"), "true");
    book.set(north, "Visible", OmValue::Bool(true));
    assert_eq!(book.table_range(), "A3:D8");
}

#[test]
fn data_fields_come_and_go() {
    let mut book = products().book();
    let table = book.pivot();
    book.set(table, "ShowValuesRow", OmValue::Bool(false));
    let price = book.field("PivotFields", "Price");
    let args = [OmValue::Object(price), text("Mean price"), number(-4106.0)];
    let mean = expect_object_handle(book.invoke(table, "AddDataField", &args));
    assert_eq!(book.text(mean, "Name"), "Mean price");
    assert_eq!(book.text(mean, "Orientation"), "4");
    let both = "A3:C7
Row Labels|Sum of Units|Mean price
Apple|23|2
Fig|17|6
Pear|16|4
Grand Total|56|3.3333333333333335";
    book.assert_shows(both);
    let again = book.message(table, "AddDataField", &args);
    assert!(again.contains("mean price"), "{again}");

    book.set(mean, "Position", number(1.0));
    assert_eq!(
        book.shown("A3:C4"),
        "Row Labels|Mean price|Sum of Units\nApple|2|23"
    );
    // The object still is for the same field.
    assert_eq!(book.text(mean, "Position"), "1");
    book.set(mean, "Function", number(-4136.0));
    assert_eq!(book.shown("A3:B4"), "Row Labels|Mean price\nApple|2");
    book.set(mean, "Caption", text("Highest price"));
    assert_eq!(book.shown("B3"), "Highest price");
    let units = book.field("DataFields", "Sum of Units");
    book.set(units, "Orientation", number(HIDDEN));
    book.assert_shows(
        "A3:B7
Row Labels|Highest price
Apple|2
Fig|6
Pear|4
Grand Total|6",
    );
    // What was the data field is the field of the source now.
    assert_eq!(book.text(units, "Name"), "Units");
    book.set(units, "Orientation", number(DATA));
    assert_eq!(book.text(units, "Name"), "Sum of Units");
    let count = [OmValue::Object(price)];
    let sum = expect_object_handle(book.invoke(table, "AddDataField", &count));
    assert_eq!(book.text(sum, "Name"), "Sum of Price");
    let region = book.field("PivotFields", "Region");
    let count =
        expect_object_handle(book.invoke(table, "AddDataField", &[OmValue::Object(region)]));
    assert_eq!(book.text(count, "Name"), "Count of Region");
    assert_eq!(book.names(table, "DataFields").len(), 4);
}

#[test]
fn the_names_of_data_fields_have_a_place() {
    let mut shape = products();
    shape.data.push(("Prices", PRICE, ""));
    shape.columns = vec![VALUES];
    shape.options = r#"outline="1" outlineData="1""#;
    shape.location = ("A3:C7", 1, 1);
    let mut book = shape.book();
    let table = book.pivot();
    let values = book.object(table, "DataPivotField", &[]);
    book.set(values, "Orientation", number(ROW));
    let on_rows = "A3:B14
Row Labels|Total
Apple|
Sum of Units|23
Prices|6
Fig|
Sum of Units|17
Prices|6
Pear|
Sum of Units|16
Prices|8
Total Sum of Units|56
Total Prices|20";
    book.assert_shows(on_rows);
    book.set(values, "Position", number(1.0));
    assert_eq!(
        book.table(),
        "A3:B13
Row Labels|Total
Sum of Units|
Apple|23
Fig|17
Pear|16
Prices|
Apple|6
Fig|6
Pear|8
Total Sum of Units|56
Total Prices|20"
    );
    let xml = part_text(&book.save(), TABLE);
    assert_contains(&xml, &["dataOnRows=\"1\"", "dataPosition=\"0\""], &[]);
    book.set(values, "Orientation", number(HIDDEN));
    assert_eq!(
        book.table(),
        "A3:A7\nRow Labels\nApple\nFig\nPear\nGrand Total"
    );
}

#[test]
fn fields_are_sorted_by_labels_and_by_values() {
    let mut book = products().book();
    let product = book.field("PivotFields", "Product");
    book.invoke(product, "AutoSort", &[number(2.0), text("Product")]);
    assert_eq!(book.shown("A4:B6"), "Pear|16\nFig|17\nApple|23");
    assert_eq!(book.text(product, "AutoSortOrder"), "2");
    assert_eq!(book.text(product, "AutoSortField"), "Product");
    book.invoke(product, "AutoSort", &[number(2.0), text("Sum of Units")]);
    let by_values = "A3:B7
Row Labels|Sum of Units
Apple|23
Fig|17
Pear|16
Grand Total|56";
    book.assert_shows(by_values);
    assert_eq!(book.text(product, "AutoSortField"), "Sum of Units");
    book.invoke(product, "AutoSort", &[number(1.0), text("Sum of Units")]);
    assert_eq!(book.shown("A4:A6"), "Pear\nFig\nApple");
    // An order by hand starts with the one that is shown.
    let apple = book.item("Product", "Apple");
    book.set(apple, "Position", number(1.0));
    assert_eq!(book.shown("A4:A6"), "Apple\nPear\nFig");
    assert_eq!(book.text(product, "AutoSortOrder"), "-4135");
    assert_eq!(book.text(apple, "Position"), "1");
    let error = book.message(product, "AutoSort", &[number(1.0), text("Weight")]);
    assert!(error.contains("'Weight'"), "{error}");
}

#[test]
fn only_the_highest_items_are_shown() {
    let mut book = products().book();
    let product = book.field("PivotFields", "Product");
    let top = [
        number(-4105.0),
        number(-4160.0),
        number(2.0),
        text("Sum of Units"),
    ];
    book.invoke(product, "AutoShow", &top);
    book.assert_shows("A3:B6\nRow Labels|Sum of Units\nApple|23\nFig|17\nGrand Total|40");
    for (member, expected) in [
        ("AutoShowType", "-4105"),
        ("AutoShowRange", "-4160"),
        ("AutoShowCount", "2"),
        ("AutoShowField", "Sum of Units"),
    ] {
        assert_eq!(book.text(product, member), expected, "{member}");
    }
    let none = [
        number(-4135.0),
        number(-4160.0),
        number(2.0),
        text("Sum of Units"),
    ];
    book.invoke(product, "AutoShow", &none);
    assert_eq!(book.table_range(), "A3:B7");
}

#[test]
fn filters_are_objects() {
    let mut book = products().book();
    let table = book.pivot();
    book.set(table, "AllowMultipleFilters", OmValue::Bool(false));
    let product = book.field("PivotFields", "Product");
    let filters = book.object(product, "PivotFilters", &[]);
    // Captions that contain an "a".
    let args = [number(21.0), OmValue::Missing, text("p")];
    let contains = expect_object_handle(book.invoke(filters, "Add2", &args));
    book.assert_shows("A3:B6\nRow Labels|Sum of Units\nApple|23\nPear|16\nGrand Total|39");
    assert_eq!(book.text(contains, "FilterType"), "21");
    assert_eq!(book.text(contains, "Value1"), "p");
    assert_eq!(book.text(filters, "Count"), "1");
    let xml = part_text(&book.save(), TABLE);
    assert_contains(
        &xml,
        &[
            "type=\"captionContains\"",
            "stringValue1=\"p\"",
            "val=\"*p*\"",
        ],
        &[],
    );
    // A filter by values comes instead of one by labels.
    let units = book.field("DataFields", "Sum of Units");
    let args = [number(9.0), OmValue::Object(units), number(16.0)];
    let greater = expect_object_handle(book.invoke(filters, "Add", &args));
    book.assert_shows("A3:B6\nRow Labels|Sum of Units\nApple|23\nFig|17\nGrand Total|40");
    assert_eq!(book.text(greater, "FilterType"), "9");
    assert_eq!(book.text(greater, "Value1"), "16");
    let data = book.object(greater, "DataField", &[]);
    assert_eq!(book.text(data, "Name"), "Sum of Units");
    assert!(
        book.runtime
            .dispatch_get(contains, "FilterType", &[])
            .is_err()
    );
    let second = book.message(filters, "Add", &args);
    assert!(second.contains("already has a filter"), "{second}");

    book.set(table, "AllowMultipleFilters", OmValue::Bool(true));
    let args = [number(16.0), OmValue::Missing, text("Fig")];
    book.invoke(filters, "Add", &args);
    book.assert_shows("A3:B5\nRow Labels|Sum of Units\nApple|23\nGrand Total|23");
    assert_eq!(book.text(filters, "Count"), "2");
    book.invoke(greater, "Delete", &[]);
    assert_eq!(book.shown("A4:A6"), "Apple\nPear\nGrand Total");
    book.invoke(product, "ClearLabelFilters", &[]);
    assert_eq!(book.text(filters, "Count"), "0");
    assert_eq!(book.table_range(), "A3:B7");
}

#[test]
fn a_table_gets_all_its_fields_at_once() {
    let mut book = products().book();
    let table = book.pivot();
    let args = [
        texts(&["Region", "Product"]),
        OmValue::Missing,
        text("Price"),
    ];
    book.invoke(table, "AddFields", &args);
    let expected = "A1:B11
Price|(All)
|
Row Labels|Sum of Units
North|21
Apple|16
Pear|5
South|35
Apple|7
Fig|17
Pear|11
Grand Total|56";
    book.assert_shows(expected);
    let added = [
        OmValue::Missing,
        text("Price"),
        OmValue::Missing,
        OmValue::Bool(true),
    ];
    book.invoke(table, "AddFields", &added);
    assert_eq!(book.names(table, "RowFields"), ["Region", "Product"]);
    assert_eq!(book.names(table, "ColumnFields"), ["Price"]);
    assert!(book.names(table, "PageFields").is_empty());
    let error = book.message(table, "AddFields", &[text("Weight")]);
    assert!(error.contains("'Weight'"), "{error}");
}

#[test]
fn a_cleared_table_has_a_place_but_no_fields() {
    let mut book = crossed().book();
    let table = book.pivot();
    book.invoke(table, "ClearTable", &[]);
    assert_eq!(book.table_range(), "A3:C20");
    assert_eq!(book.shown("A3:D8"), "|||\n|||\n|||\n|||\n|||\n|||");
    let xml = part_text(&book.save(), TABLE);
    assert!(!xml.contains("<rowItems"), "{xml}");
    let mut book = book.reopened();
    let table = book.pivot();
    book.invoke(table, "AddFields", &[text("Product")]);
    assert_eq!(
        book.table(),
        "A3:A7\nRow Labels\nApple\nFig\nPear\nGrand Total"
    );
    let units = book.field("PivotFields", "Units");
    book.set(units, "Orientation", number(DATA));
    assert_eq!(book.shown("A3:B4"), "Row Labels|Sum of Units\nApple|23");
}

#[test]
fn a_report_has_one_of_three_forms() {
    let mut shape = Shape::new(SALES);
    shape.rows = vec![REGION, PRODUCT];
    shape.location = ("A3:B11", 1, 1);
    let mut book = shape.book();
    let table = book.pivot();
    book.invoke(table, "RowAxisLayout", &[number(1.0)]);
    let tabular = "A3:C11
Region|Product|Sum of Units
North|Apple|16
|Pear|5
North Total||21
South|Apple|7
|Fig|17
|Pear|11
South Total||35
Grand Total||56";
    book.assert_shows(tabular);
    book.invoke(table, "RepeatAllLabels", &[number(2.0)]);
    assert_eq!(book.shown("A5:B5"), "North|Pear");
    book.invoke(table, "RepeatAllLabels", &[number(1.0)]);
    book.invoke(table, "RowAxisLayout", &[number(2.0)]);
    let outline = "A3:C11
Region|Product|Sum of Units
North||21
|Apple|16
|Pear|5
South||35
|Apple|7
|Fig|17
|Pear|11
Grand Total||56";
    book.assert_shows(outline);
    book.invoke(table, "SubtotalLocation", &[number(2.0)]);
    assert_eq!(
        book.shown("A4:C7"),
        "North||\n|Apple|16\n|Pear|5\nNorth Total||21"
    );
    book.invoke(table, "SubtotalLocation", &[number(1.0)]);
    book.invoke(table, "RowAxisLayout", &[number(0.0)]);
    assert_eq!(book.table_range(), "A3:B11");
    let region = book.field("PivotFields", "Region");
    book.set(region, "LayoutForm", number(0.0));
    assert_eq!(book.text(region, "LayoutForm"), "0");
    assert_eq!(book.table_range(), "A3:C11");
}

#[test]
fn subtotals_have_functions() {
    let mut shape = Shape::new(SALES);
    shape.rows = vec![REGION, PRODUCT];
    shape.location = ("A3:B11", 1, 1);
    let mut book = shape.book();
    let region = book.field("PivotFields", "Region");
    let set = |book: &mut Book, index: f64, value: bool| {
        let args = [number(index)];
        let value = OmValue::Bool(value);
        let set = book.runtime.dispatch_set(region, "Subtotals", value, &args);
        set.expect("Subtotals");
    };
    set(&mut book, 1.0, false);
    assert_eq!(book.shown("A4:B5"), "North|\nApple|16");
    set(&mut book, 2.0, true);
    set(&mut book, 3.0, true);
    let functions = "A3:B15
Row Labels|Sum of Units
North|
Apple|16
Pear|5
North Sum|21
North Count|3
South|
Apple|7
Fig|17
Pear|11
South Sum|35
South Count|3
Grand Total|56";
    book.assert_shows(functions);
    set(&mut book, 1.0, true);
    assert_eq!(book.table_range(), "A3:B11");
    assert_eq!(book.shown("A4:B4"), "North|21");
}

#[test]
fn options_change_the_cells() {
    let mut book = crossed().book();
    let table = book.pivot();
    book.set(table, "NullString", text("none"));
    assert_eq!(book.shown("B6"), "none");
    book.set(table, "DisplayNullString", OmValue::Bool(false));
    assert_eq!(book.shown("B6"), "");
    book.set(table, "GrandTotalName", text("All"));
    book.set(table, "CompactLayoutRowHeader", text("Fruit"));
    book.set(table, "RowGrand", OmValue::Bool(false));
    book.assert_shows(
        "A3:C8
Sum of Units|Column Labels|
Fruit|North|South
Apple|16|7
Fig||17
Pear|5|11
All|21|35",
    );
    assert_eq!(book.shown("D3:D8"), "\n\n\n\n\n");
    book.set(table, "ColumnGrand", OmValue::Bool(false));
    assert_eq!(book.table_range(), "A3:C7");
    book.set(table, "DisplayFieldCaptions", OmValue::Bool(false));
    assert_eq!(book.shown("A3:C4"), "Sum of Units||\n|North|South");
    let error = book.try_set(table, "RefreshName", text("Someone"));
    assert!(error.is_err());
}

#[test]
fn options_without_cells_are_kept() {
    let mut book = products().book();
    let table = book.pivot();
    book.set(table, "Name", text("Fruit"));
    book.set(table, "TableStyle2", text("PivotStyleMedium2"));
    book.set(table, "ShowTableStyleRowStripes", OmValue::Bool(true));
    book.set(table, "HasAutoFormat", OmValue::Bool(false));
    let mut book = book.reopened();
    let table = book.pivot();
    for (member, expected) in [
        ("Name", "Fruit"),
        ("TableStyle2", "PivotStyleMedium2"),
        ("ShowTableStyleRowStripes", "true"),
        ("ShowTableStyleColumnStripes", "false"),
        ("HasAutoFormat", "false"),
    ] {
        assert_eq!(book.text(table, member), expected, "{member}");
    }
    assert!(book.try_set(table, "TableStyle2", text("Unknown")).is_err());
    let cache = expect_object_handle(book.invoke(table, "PivotCache", &[]));
    book.set(cache, "RefreshOnFileOpen", OmValue::Bool(true));
    book.set(cache, "MissingItemsLimit", number(0.0));
    let xml = part_text(&book.save(), CACHE);
    assert_contains(
        &xml,
        &["refreshOnLoad=\"1\"", "missingItemsLimit=\"0\""],
        &[],
    );
}

#[test]
fn items_get_names_and_close() {
    let mut shape = Shape::new(SALES);
    shape.rows = vec![REGION, PRODUCT];
    shape.location = ("A3:B11", 1, 1);
    let mut book = shape.book();
    let north = book.item("Region", "North");
    book.set(north, "ShowDetail", OmValue::Bool(false));
    book.set(north, "Caption", text("Up"));
    book.assert_shows(
        "A3:B9
Row Labels|Sum of Units
Up|21
South|35
Apple|7
Fig|17
Pear|11
Grand Total|56",
    );
    let south = book.item("Region", "South");
    assert!(book.try_set(south, "Caption", text("up")).is_err());
    book.set(north, "Caption", text("North"));
    assert_eq!(book.shown("A4"), "North");
    let region = book.field("PivotFields", "Region");
    book.set(region, "Caption", text("Area"));
    let area = book.field("PivotFields", "Area");
    assert_eq!(book.text(area, "SourceName"), "Region");
    assert!(book.try_set(area, "Caption", text("Product")).is_err());
}

#[test]
fn values_get_number_formats_and_calculations() {
    let mut book = products().book();
    let units = book.field("DataFields", "Sum of Units");
    book.set(units, "NumberFormat", text("#,##0.0"));
    let cell = book.cells_of(book.sheet, "B4");
    assert_eq!(book.text(cell, "NumberFormat"), "#,##0.0");
    assert_eq!(book.text(units, "NumberFormat"), "#,##0.0");
    let label = book.cells_of(book.sheet, "A4");
    assert_eq!(book.text(label, "NumberFormat"), "General");
    book.set(units, "NumberFormat", text("General"));
    assert_eq!(book.text(cell, "NumberFormat"), "General");
    // Shares of the total are shown as percents.
    book.set(units, "Calculation", number(8.0));
    assert_eq!(book.text(cell, "NumberFormat"), "0.00%");
    assert_eq!(book.shown("B7"), "1");
    book.set(units, "Calculation", number(-4143.0));
    assert_eq!(book.text(cell, "NumberFormat"), "General");
    assert_eq!(book.shown("B4"), "23");
    book.set(units, "Calculation", number(2.0));
    book.set(units, "BaseField", text("Product"));
    book.set(units, "BaseItem", text("Fig"));
    assert_eq!(book.shown("B4:B6"), "6\n\n-1");
}

#[test]
fn nothing_is_written_without_a_change() {
    let mut book = crossed().book();
    let before = book.save().to_bytes().expect("bytes");
    let table = book.pivot();
    book.set(table, "RowGrand", OmValue::Bool(true));
    book.set(table, "Name", text("Sales"));
    let region = book.field("PivotFields", "Region");
    book.set(region, "Orientation", number(COLUMN));
    let north = book.item("Region", "North");
    book.set(north, "Visible", OmValue::Bool(true));
    book.set(north, "Position", number(1.0));
    book.invoke(table, "ClearAllFilters", &[]);
    assert_eq!(book.save().to_bytes().expect("bytes"), before);
}

#[test]
fn cells_in_the_way_are_kept_unless_alerts_are_off() {
    let mut book = products().book();
    let sheet = book.sheet;
    let below = book.cells_of(sheet, "A9");
    book.set(below, "Value", text("Mine"));
    let region = book.field("PivotFields", "Region");
    let before = part_text(&book.save(), TABLE);
    let error = book.try_set(region, "Orientation", number(ROW));
    assert!(
        error
            .expect_err("an error")
            .message
            .contains("DisplayAlerts")
    );
    assert_eq!(part_text(&book.save(), TABLE), before);
    assert_eq!(book.table_range(), "A3:B7");
    assert_eq!(book.shown("A9"), "Mine");
    let application = book.runtime.root_application();
    book.set(application, "DisplayAlerts", OmValue::Bool(false));
    book.set(region, "Orientation", number(ROW));
    assert_eq!(book.table_range(), "A3:B12");
    assert_eq!(book.shown("A9"), "Pear");
}

#[test]
fn a_table_moves_down_for_page_fields_without_room() {
    let mut book = products().book();
    let above = book.cells_of(book.sheet, "1:2");
    book.call(above, "Delete").expect("Delete");
    assert_eq!(book.table_range(), "A1:B5");
    let region = book.field("PivotFields", "Region");
    book.set(region, "Orientation", number(PAGE));
    let pages = "A1:B7
Region|(All)
|
Row Labels|Sum of Units
Apple|23
Fig|17
Pear|16
Grand Total|56";
    book.assert_shows(pages);
    book.set(region, "Orientation", number(HIDDEN));
    assert_eq!(book.table_range(), "A3:B7");
    assert_eq!(book.shown("A1:B1"), "|");
}

#[test]
fn labels_get_indents_and_buttons() {
    let mut shape = products();
    shape.options = r#"outline="1" outlineData="1" indent="0""#;
    let mut book = shape.book();
    let region = book.field("PivotFields", "Region");
    book.set(region, "Orientation", number(ROW));
    let look = |book: &mut Book, address: &str| {
        let cell = book.cells_of(book.sheet, address);
        let alignment = book.text(cell, "HorizontalAlignment");
        format!("{alignment} {}", book.text(cell, "IndentLevel"))
    };
    // Apple was there before, North is new inside it.
    assert_eq!(look(&mut book, "A4"), "1 0");
    assert_eq!(look(&mut book, "A5"), "-4131 1");
    let table = book.pivot();
    book.set(table, "CompactRowIndent", number(3.0));
    assert_eq!(look(&mut book, "A5"), "-4131 3");
    book.invoke(table, "RowAxisLayout", &[number(1.0)]);
    assert_eq!(book.shown("A4:B5"), "Apple|North\n|South");
    assert_eq!(look(&mut book, "B4"), "1 0");
    let styles = part_text(&book.save(), "xl/styles.xml");
    assert_contains(&styles, &["pivotButton=\"1\""], &[]);
}

#[test]
fn charts_know_the_new_name_of_their_table() {
    let book = products().book();
    let mut package = book.save();
    let chart = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:pivotSource><c:name>[Book.xlsx]Sheet1!Sales</c:name><c:fmtId val="0"/></c:pivotSource></c:chartSpace>"#;
    let kind = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
    let part = OpcPart {
        name: "xl/charts/chart1.xml".to_string(),
        content_type: None,
        compression: Default::default(),
        bytes: chart.as_bytes().to_vec().into(),
    };
    package.add_part(part).expect("add a chart");
    let types = part_text(&package, "[Content_Types].xml").replace(
        "</Types>",
        &format!(r#"<Override PartName="/xl/charts/chart1.xml" ContentType="{kind}"/></Types>"#),
    );
    package
        .replace_part_bytes("[Content_Types].xml", types.into_bytes())
        .expect("replace types");
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    let table = book.pivot();
    book.set(table, "Name", text("Fruit & more"));
    let xml = part_text(&book.save(), "xl/charts/chart1.xml");
    assert_contains(
        &xml,
        &["<c:name>[Book.xlsx]Sheet1!Fruit &amp; more</c:name>"],
        &[],
    );
}

#[test]
fn a_table_without_records_keeps_its_options() {
    let book = products().book();
    let mut book = with_part(&book, CACHE, r#"r:id="rId1""#, r#"saveData="0""#);
    let table = book.pivot();
    book.set(table, "TableStyle2", text("PivotStyleDark1"));
    assert_eq!(book.text(table, "TableStyle2"), "PivotStyleDark1");
}

#[test]
fn records_that_the_file_has_left_out_are_not_taken_for_none() {
    let mut package = products().book().save();
    let none = format!(r#"<pivotCacheRecords xmlns="{MAIN}" count="0"/>"#);
    package
        .replace_part_bytes(RECORDS, none.into_bytes())
        .expect("replace part");
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    let before = book.whole_table();
    let region = book.field("PivotFields", "Region");
    let message = book
        .try_set(region, "Orientation", number(COLUMN))
        .expect_err("no records")
        .message;
    assert!(message.contains("does not keep the records"), "{message}");
    assert_eq!(book.whole_table(), before);
    book.refresh();
    book.set(region, "Orientation", number(COLUMN));
    assert_eq!(book.table_range(), "A3:D8");
}

#[test]
fn new_captions_are_in_the_language_of_the_table() {
    let mut package = products().book().save();
    let xml = part_text(&package, TABLE).replace("dataCaption=\"Values\"", "dataCaption=\"값\"");
    package
        .replace_part_bytes(TABLE, xml.into_bytes())
        .expect("replace part");
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    let region = book.field("PivotFields", "Region");
    book.set(region, "Orientation", number(COLUMN));
    // What the table had already stays, and what is new is Korean.
    assert_eq!(
        book.shown("A3:D4"),
        "Sum of Units|열 레이블||\nRow Labels|North|South|Grand Total"
    );
    book.set(region, "Orientation", number(PAGE));
    assert_eq!(book.shown("A1:B1"), "Region|(모두)");
    let price = book.field("PivotFields", "Price");
    book.set(price, "Orientation", number(DATA));
    assert_eq!(book.text(price, "Name"), "합계 : Price");

    // Older versions have another word there.
    let book = products().book();
    let mut book = with_part(
        &book,
        TABLE,
        r#"dataCaption="Values""#,
        r#"dataCaption="Daten""#,
    );
    let region = book.field("PivotFields", "Region");
    book.set(region, "Orientation", number(PAGE));
    assert_eq!(book.shown("A1:B1"), "Region|(Alle)");
}
