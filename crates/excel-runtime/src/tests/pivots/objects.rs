//! `PivotTable`, `PivotField`, `PivotItem`, and `PivotCache`.

use super::*;

/// Regions with their products on rows, two data fields on columns, and nothing on pages.
fn two_fields() -> Shape {
    let mut shape = Shape::new(SALES);
    shape.rows = vec![REGION, PRODUCT];
    shape.columns = vec![VALUES];
    shape.data = vec![
        (
            "Units sold",
            UNITS,
            r#"baseField="0" baseItem="0" numFmtId="3""#,
        ),
        (
            "Mean price",
            PRICE,
            r#"subtotal="average" showDataAs="percent" baseField="1" baseItem="1048828""#,
        ),
    ];
    shape.location = ("A3:C11", 1, 1);
    shape
}

/// Products on rows, regions on columns, and prices on a page.
fn crossed() -> Shape {
    let mut shape = Shape::new(SALES);
    shape.rows = vec![PRODUCT];
    shape.columns = vec![REGION];
    shape.pages = vec![(PRICE, None)];
    shape.location = ("A3:D8", 2, 1);
    shape
}

#[test]
fn a_pivot_table_tells_what_it_is() {
    let mut shape = two_fields();
    shape.options = r#"rowGrandTotals="1" colGrandTotals="0" missingCaption="-" grandTotalCaption="All" indent="2""#;
    let mut book = shape.book();
    let table = book.pivot();
    let texts = [
        ("Name", "Sales"),
        ("Value", "Sales"),
        ("ColumnGrand", "true"),
        ("RowGrand", "false"),
        ("NullString", "-"),
        ("DisplayNullString", "true"),
        ("DisplayErrorString", "false"),
        ("GrandTotalName", "All"),
        ("CompactRowIndent", "2"),
        ("CompactLayoutRowHeader", "Row Labels"),
        ("PageFieldOrder", "1"),
        ("PreserveFormatting", "true"),
        ("ManualUpdate", "false"),
        ("Version", "6"),
        ("CacheIndex", "1"),
        ("SourceData", "Data!R1C1:R7C4"),
        ("RefreshName", "Someone"),
        ("RefreshDate", "45292.5"),
    ];
    for (member, expected) in texts {
        assert_eq!(book.text(table, member), expected, "{member}");
    }
    let sheet = book.object(table, "Parent", &[]);
    assert_eq!(book.text(sheet, "Name"), "Sheet1");
    let tables = book.object(book.sheet, "PivotTables", &[]);
    assert_eq!(book.text(tables, "Count"), "1");
    let sales = [OmValue::Text("SALES".to_string())];
    let same = book.object(tables, "Item", &sales);
    assert_eq!(book.text(same, "Name"), "Sales");
    let missing = [OmValue::Text("Others".to_string())];
    let error = book.runtime.dispatch_get(tables, "Item", &missing);
    assert!(error.expect_err("no table").message.contains("'Others'"));
}

#[test]
fn a_cache_tells_where_its_data_is() {
    let mut book = two_fields().book();
    let table = book.pivot();
    let cache = book.object(table, "PivotCache", &[]);
    let texts = [
        ("Index", "1"),
        ("RecordCount", "6"),
        ("SourceType", "1"),
        ("SourceData", "Data!R1C1:R7C4"),
        ("RefreshName", "Someone"),
        ("MissingItemsLimit", "-1"),
        ("RefreshOnFileOpen", "false"),
        ("EnableRefresh", "true"),
        ("OLAP", "false"),
    ];
    for (member, expected) in texts {
        assert_eq!(book.text(cache, member), expected, "{member}");
    }
    let workbook = book.object(cache, "Parent", &[]);
    let caches = book.object(workbook, "PivotCaches", &[]);
    assert_eq!(book.text(caches, "Count"), "1");
    let same = book.object(caches, "Item", &[OmValue::Number(1.0)]);
    assert_eq!(book.text(same, "RecordCount"), "6");
}

/// The places follow the rows and columns that are inserted, before the workbook is saved.
#[test]
fn a_source_and_a_place_follow_inserted_rows() {
    let mut book = two_fields().book();
    book.edit("Rows", 1.0, "Insert").expect("insert a row");
    let table = book.pivot();
    assert_eq!(book.address(table, "TableRange1"), "A4:C12");
    assert_eq!(book.address(table, "DataBodyRange"), "B5:C12");
    let workbook = book.object(book.sheet, "Parent", &[]);
    let data = [OmValue::Text("Data".to_string())];
    let data = book.object(workbook, "Worksheets", &data);
    let columns = book.object(data, "Columns", &[OmValue::Number(1.0)]);
    let insert = book.runtime.dispatch_invoke(columns, "Insert", &[]);
    insert.expect("insert a column");
    assert_eq!(book.text(table, "SourceData"), "Data!R1C2:R7C5");
}

#[test]
fn the_areas_of_a_pivot_table_are_ranges() {
    let mut book = two_fields().book();
    let table = book.pivot();
    let ranges = [
        ("TableRange1", "A3:C11"),
        ("TableRange2", "A3:C11"),
        ("RowRange", "A3:A11"),
        ("ColumnRange", "B3:C3"),
        ("DataBodyRange", "B4:C11"),
        ("DataLabelRange", "B3"),
        ("PageRange", "PivotTable.PageRange has no cells"),
    ];
    for (member, expected) in ranges {
        assert_eq!(book.address(table, member), expected, "{member}");
    }
    let mut book = crossed().book();
    let table = book.pivot();
    let ranges = [
        ("TableRange1", "A3:D8"),
        ("TableRange2", "A1:D8"),
        ("RowRange", "A4:A8"),
        ("ColumnRange", "B3:D4"),
        ("DataBodyRange", "B5:D8"),
        ("DataLabelRange", "A3"),
        ("PageRange", "A1:B1"),
    ];
    for (member, expected) in ranges {
        assert_eq!(book.address(table, member), expected, "{member}");
    }
}

#[test]
fn the_collections_of_fields_have_those_of_their_kind() {
    let mut book = two_fields().book();
    let table = book.pivot();
    let collections: [(&str, &[&str]); 8] = [
        ("PivotFields", &["Region", "Product", "Units", "Price"]),
        ("RowFields", &["Region", "Product"]),
        ("ColumnFields", &["Values"]),
        ("PageFields", &[]),
        ("DataFields", &["Units sold", "Mean price"]),
        (
            "VisibleFields",
            &["Region", "Product", "Values", "Units sold", "Mean price"],
        ),
        ("HiddenFields", &[]),
        ("CalculatedFields", &[]),
    ];
    for (member, expected) in collections {
        assert_eq!(book.names(table, member), expected, "{member}");
    }
    let mut book = crossed().book();
    let table = book.pivot();
    assert_eq!(book.names(table, "PageFields"), ["Price"]);
    assert_eq!(book.names(table, "ColumnFields"), ["Region"]);
    let error = book
        .runtime
        .dispatch_get(table, "RowFields", &[OmValue::Number(2.0)]);
    assert!(
        error
            .expect_err("one field")
            .message
            .contains("out of range")
    );
}

#[test]
fn a_field_tells_how_it_is_shown() {
    let mut shape = two_fields();
    shape.fields = vec![(
        0,
        r#"sortType="descending" outline="0" subtotalTop="0" sumSubtotal="1" countASubtotal="1" defaultSubtotal="0" insertBlankRow="1""#,
    )];
    shape.location = ("A3:C15", 1, 1);
    let mut book = shape.book();
    let region = book.field("PivotFields", "region");
    let texts = [
        ("Name", "Region"),
        ("SourceName", "Region"),
        ("Orientation", "1"),
        ("Position", "1"),
        ("AutoSortOrder", "2"),
        ("AutoSortField", "Region"),
        ("LayoutForm", "0"),
        ("LayoutBlankLine", "true"),
        ("LayoutSubtotalLocation", "2"),
        ("ShowAllItems", "false"),
        ("AllItemsVisible", "true"),
        ("IsCalculated", "false"),
        ("DataType", "-4158"),
    ];
    for (member, expected) in texts {
        assert_eq!(book.text(region, member), expected, "{member}");
    }
    let OmValue::Array(subtotals) = book.get(region, "Subtotals") else {
        panic!("Subtotals is no array");
    };
    let mut expected = [false; 12];
    (expected[1], expected[2]) = (true, true);
    assert_eq!(subtotals.values, expected.map(OmValue::Bool));
    let sum = book
        .runtime
        .dispatch_get(region, "Subtotals", &[OmValue::Number(2.0)]);
    assert_eq!(sum, Ok(OmValue::Bool(true)));
    let product = book.field("RowFields", "Product");
    assert_eq!(book.text(product, "Position"), "2");
    assert_eq!(book.text(product, "LayoutForm"), "1");
    // The field of the source is on no axis, whatever its values are used for.
    let units = book.field("PivotFields", "Units");
    assert_eq!(book.text(units, "Orientation"), "0");
}

#[test]
fn a_data_field_tells_how_it_is_calculated() {
    let mut book = two_fields().book();
    let price = book.field("DataFields", "Mean price");
    let texts = [
        ("SourceName", "Price"),
        ("Orientation", "4"),
        ("Position", "2"),
        ("Function", "-4106"),
        ("Calculation", "3"),
        ("BaseField", "Product"),
        ("BaseItem", "(previous)"),
        ("NumberFormat", "General"),
    ];
    for (member, expected) in texts {
        assert_eq!(book.text(price, member), expected, "{member}");
    }
    // `PivotFields` finds data fields by their own names.
    let units = book.field("PivotFields", "units SOLD");
    assert_eq!(book.text(units, "Function"), "-4157");
    assert_eq!(book.text(units, "BaseItem"), "North");
    assert_eq!(book.text(units, "NumberFormat"), "#,##0");
    let values = book.field("PivotFields", "Values");
    assert_eq!(book.text(values, "Orientation"), "2");
    assert_eq!(
        book.names(values, "PivotItems"),
        ["Units sold", "Mean price"]
    );
}

#[test]
fn the_cells_of_fields_and_items_are_ranges() {
    let mut book = two_fields().book();
    let region = book.field("PivotFields", "Region");
    let product = book.field("PivotFields", "Product");
    let units = book.field("DataFields", "Units sold");
    assert_eq!(book.address(region, "LabelRange"), "A3");
    assert_eq!(book.address(region, "DataRange"), "A4,A7");
    assert_eq!(book.address(product, "DataRange"), "A5:A6,A8:A10");
    assert_eq!(book.address(units, "LabelRange"), "B3");
    assert_eq!(book.address(units, "DataRange"), "B4:B11");
    let item = |name: &str| [OmValue::Text(name.to_string())];
    let south = book.object(region, "PivotItems", &item("South"));
    assert_eq!(book.address(south, "LabelRange"), "A7");
    assert_eq!(book.address(south, "DataRange"), "B7:C10");
    let apple = book.object(product, "PivotItems", &item("apple"));
    assert_eq!(book.address(apple, "LabelRange"), "A5,A8");
    assert_eq!(book.address(apple, "DataRange"), "B5:C5,B8:C8");

    let mut book = crossed().book();
    let region = book.field("PivotFields", "Region");
    assert_eq!(book.address(region, "LabelRange"), "B3");
    assert_eq!(book.address(region, "DataRange"), "B4:C4");
    let south = book.object(region, "PivotItems", &item("South"));
    assert_eq!(book.address(south, "DataRange"), "C5:C7");
    let price = book.field("PageFields", "Price");
    assert_eq!(book.address(price, "LabelRange"), "A1");
    assert_eq!(book.address(price, "DataRange"), "B1");
}

#[test]
fn an_item_tells_whether_it_is_shown() {
    let mut shape = two_fields();
    shape.items = vec![(1, 1, r#"h="1" n="Figs""#), (0, 0, r#"sd="0""#)];
    shape.location = ("A3:C8", 1, 1);
    let mut book = shape.book();
    let product = book.field("PivotFields", "Product");
    assert_eq!(book.names(product, "PivotItems"), ["Apple", "Figs", "Pear"]);
    assert_eq!(book.names(product, "VisibleItems"), ["Apple", "Pear"]);
    assert_eq!(book.names(product, "HiddenItems"), ["Figs"]);
    assert_eq!(book.text(product, "AllItemsVisible"), "false");
    let fig = book.object(product, "PivotItems", &[OmValue::Text("Figs".to_string())]);
    let texts = [
        ("Caption", "Figs"),
        ("SourceName", "Fig"),
        ("Visible", "false"),
        ("Position", "2"),
        ("RecordCount", "1"),
        ("ShowDetail", "true"),
        ("IsCalculated", "false"),
    ];
    for (member, expected) in texts {
        assert_eq!(book.text(fig, member), expected, "{member}");
    }
    let region = book.field("PivotFields", "Region");
    let north = book.object(region, "PivotItems", &[OmValue::Number(1.0)]);
    assert_eq!(book.text(north, "ShowDetail"), "false");
}

#[test]
fn a_page_field_has_a_current_page() {
    let mut book = crossed().book();
    let price = book.field("PageFields", "Price");
    let page = book.object(price, "CurrentPage", &[]);
    assert_eq!(book.text(page, "Name"), "(All)");
    let mut shape = crossed();
    shape.pages = vec![(PRICE, Some(1))];
    shape.location = ("A3:C6", 2, 1);
    let mut book = shape.book();
    let price = book.field("PageFields", "Price");
    let page = book.object(price, "CurrentPage", &[]);
    assert_eq!(book.text(page, "Name"), "4");
    let region = book.field("PivotFields", "Region");
    let error = book.runtime.dispatch_get(region, "CurrentPage", &[]);
    assert!(
        error
            .expect_err("no page field")
            .message
            .contains("page fields")
    );
}

#[test]
fn a_cell_knows_its_pivot_table_field_and_item() {
    let mut book = crossed().book();
    let cells = [
        ("A1", "Price", None),
        ("B1", "Price", None),
        ("A3", "Sum of Units", None),
        ("B3", "Region", None),
        ("C4", "Region", Some("South")),
        ("A4", "Product", None),
        ("A6", "Product", Some("Fig")),
        ("C6", "Sum of Units", None),
        ("D8", "Sum of Units", None),
    ];
    for (address, field, item) in cells {
        let cell = [OmValue::Text(address.to_string())];
        let cell = book.runtime.dispatch_invoke(book.sheet, "Range", &cell);
        let cell = expect_object_handle(cell.expect("Range"));
        let table = book.object(cell, "PivotTable", &[]);
        assert_eq!(book.text(table, "Name"), "Sales", "{address}");
        let own = book.object(cell, "PivotField", &[]);
        assert_eq!(book.text(own, "Name"), field, "{address}");
        match (item, book.runtime.dispatch_get(cell, "PivotItem", &[])) {
            (Some(item), Ok(own)) => {
                assert_eq!(
                    book.text(expect_object_handle(own), "Name"),
                    item,
                    "{address}"
                );
            }
            (None, Err(_)) => {}
            (_, own) => panic!("{address} is of the item {own:?}"),
        }
    }
    let outside = [OmValue::Text("F9".to_string())];
    let outside = book.runtime.dispatch_invoke(book.sheet, "Range", &outside);
    let outside = expect_object_handle(outside.expect("Range"));
    let error = book.runtime.dispatch_get(outside, "PivotTable", &[]);
    assert!(
        error
            .expect_err("no table")
            .message
            .contains("no pivot table")
    );
}

#[test]
fn objects_of_a_deleted_worksheet_are_gone() {
    let mut book = two_fields().book();
    let table = book.pivot();
    book.runtime
        .dispatch_set(
            book.runtime.root_application(),
            "DisplayAlerts",
            OmValue::Bool(false),
            &[],
        )
        .expect("DisplayAlerts");
    let deleted = book.runtime.dispatch_invoke(book.sheet, "Delete", &[]);
    deleted.expect("Delete");
    assert!(book.runtime.dispatch_get(table, "Name", &[]).is_err());
}
