//! Making pivot tables, giving them other data, and taking them away.

use super::changes::{COLUMN, DATA, PAGE, ROW, number, text};
use super::refresh::products;
use super::*;

const SECOND_CACHE: &str = "xl/pivotCache/pivotCacheDefinition2.xml";
const SECOND_TABLE: &str = "xl/pivotTables/pivotTable2.xml";

const OF_PRODUCTS: &str = "Row Labels|Sum of Units
Apple|23
Fig|17
Pear|16
Grand Total|56";

/// A workbook with [`SALES`] on the worksheet Data and nothing on the first one.
fn sales() -> Book {
    let data = Shape::new(SALES).sheet();
    let package = package_of("<sheetData/>", &data, "", &[]);
    Book::open(package.to_bytes().expect("bytes"))
}

impl Book {
    fn caches(&mut self) -> ObjectHandle {
        let application = self.runtime.root_application();
        let workbook = self.object(application, "ActiveWorkbook", &[]);
        self.object(workbook, "PivotCaches", &[])
    }

    /// `PivotCaches.Create` for cells of the workbook.
    pub(super) fn new_cache(&mut self, source: OmValue) -> ObjectHandle {
        let caches = self.caches();
        expect_object_handle(self.invoke(caches, "Create", &[number(1.0), source]))
    }

    fn create(&mut self, cache: ObjectHandle, place: &str, name: &str) -> ObjectHandle {
        let arguments = [text(place), text(name)];
        expect_object_handle(self.invoke(cache, "CreatePivotTable", &arguments))
    }

    fn put_field(&mut self, table: ObjectHandle, name: &str, orientation: f64) {
        let field = self.object(table, "PivotFields", &[text(name)]);
        self.set(field, "Orientation", number(orientation));
    }

    /// Units by products from a source that a text names.
    fn table_of(&mut self, source: &str) -> ObjectHandle {
        let cache = self.new_cache(text(source));
        let table = self.create(cache, "Sheet1!R3C1", "Sold");
        self.put_field(table, "Product", ROW);
        self.put_field(table, "Units", DATA);
        table
    }

    fn count(&mut self, of: ObjectHandle) -> OmValue {
        self.get(of, "Count")
    }
}

#[test]
fn a_new_table_is_empty_and_takes_the_fields_of_its_source() {
    let mut book = sales();
    let data = book.sheet_named("Data");
    let source = OmValue::Object(book.cells_of(data, "A1:D7"));
    let cache = book.new_cache(source);
    // Nothing shows the cache yet, so the workbook does not have it.
    let caches = book.caches();
    assert_eq!(book.count(caches), number(0.0));
    assert_eq!(book.text(cache, "SourceData"), "Data!R1C1:R7C4");
    let error = book.message(cache, "Refresh", &[]);
    assert!(error.contains("needs a pivot table"), "{error}");

    let place = OmValue::Object(book.cells_of(book.sheet, "B5"));
    let table = expect_object_handle(book.invoke(cache, "CreatePivotTable", &[place]));
    assert_eq!(book.text(table, "Name"), "PivotTable1");
    assert_eq!(book.table_range(), "B5:D22");
    assert_eq!(
        book.names(table, "PivotFields"),
        ["Region", "Product", "Units", "Price"]
    );
    assert_eq!(book.count(caches), number(1.0));
    assert_eq!(book.text(cache, "Index"), "1");
    assert_eq!(book.text(cache, "RecordCount"), "6");

    book.put_field(table, "Product", ROW);
    book.put_field(table, "Region", COLUMN);
    book.put_field(table, "Units", DATA);
    let expected = "B5:E10
Sum of Units|Column Labels||
Row Labels|North|South|Grand Total
Apple|16|7|23
Fig||17|17
Pear|5|11|16
Grand Total|21|35|56";
    book.assert_shows(expected);
    let package = book.save();
    let workbook = part_text(&package, "xl/workbook.xml");
    assert_contains(&workbook, &["<pivotCaches><pivotCache cacheId="], &[]);
    let xml = part_text(&package, CACHE);
    let source = r#"<worksheetSource ref="A1:D7" sheet="Data"/>"#;
    assert_contains(&xml, &[source, r#"recordCount="6""#], &["invalid"]);
    let xml = part_text(&package, TABLE);
    assert_contains(
        &xml,
        &[
            r#"createdVersion="3""#,
            r#"<location ref="B5:E10" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/>"#,
            r#"<pivotField showAll="0" axis="axisRow">"#,
            r#"name="PivotStyleLight16""#,
        ],
        &["extLst"],
    );
}

#[test]
fn sources_are_named_in_both_notations_and_by_names() {
    let expected = format!("A3:B7\n{OF_PRODUCTS}");
    for (source, given) in [
        ("Data!R1C1:R7C4", "Data!R1C1:R7C4"),
        ("'Data'!$A$1:$D$7", "Data!R1C1:R7C4"),
        ("=data!A1:D7", "Data!R1C1:R7C4"),
    ] {
        let mut book = sales();
        let table = book.table_of(source);
        assert_eq!(book.text(table, "SourceData"), given, "{source}");
        book.assert_shows(&expected);
    }

    // Whole columns have a row more, without anything in it.
    let mut book = sales();
    let table = book.table_of("Data!C1:C4");
    assert_eq!(book.text(table, "SourceData"), "Data!R1C1:R1048576C4");
    let shown = book.shown("A3:B8");
    assert!(shown.starts_with("Row Labels|Count of Units"), "{shown}");
    assert!(shown.contains("(blank)|"), "{shown}");

    let mut book = sales();
    let names = book.object(book.runtime.root_application(), "Names", &[]);
    book.invoke(names, "Add", &[text("Sold"), text("=Data!$A$1:$D$4")]);
    let table = book.table_of("Sold");
    assert_eq!(book.text(table, "SourceData"), "Sold");
    assert_eq!(
        book.shown("A3:B6"),
        "Row Labels|Sum of Units\nApple|10\nPear|5\nGrand Total|15"
    );

    let mut book = sales();
    let sheet = book.sheet_named("Data");
    let tables = book.object(sheet, "ListObjects", &[]);
    let place = OmValue::Object(book.cells_of(sheet, "A1:D7"));
    let arguments = [number(1.0), place, OmValue::Missing, number(1.0)];
    book.invoke(tables, "Add", &arguments);
    let table = book.table_of("table1");
    assert_eq!(book.text(table, "SourceData"), "Table1");
    book.assert_shows(&expected);
}

#[test]
fn a_source_follows_edits_that_come_before_its_first_table() {
    let mut book = sales();
    let cache = book.new_cache(text("Data!A1:D7"));
    let data = book.sheet_named("Data");
    let row = book.cells_of(data, "1:1");
    book.invoke(row, "Insert", &[]);
    book.set(data, "Name", text("Sales 2024"));
    let table = book.create(cache, "Sheet1!A3", "Sold");
    assert_eq!(book.text(table, "SourceData"), "'Sales 2024'!R2C1:R8C4");
    // What happened before is not done again.
    book.put_field(table, "Product", ROW);
    book.put_field(table, "Units", DATA);
    book.assert_shows(&format!("A3:B7\n{OF_PRODUCTS}"));
}

#[test]
fn a_cache_can_have_several_tables() {
    let mut book = sales();
    let cache = book.new_cache(text("Data!A1:D7"));
    let first = book.create(cache, "Sheet1!A3", "First");
    book.put_field(first, "Product", ROW);
    let second = book.create(cache, "Sheet1!F3", "Second");
    let caches = book.caches();
    assert_eq!(book.count(caches), number(1.0));
    book.put_field(second, "Region", ROW);
    book.put_field(second, "Units", DATA);
    assert_eq!(
        book.shown("F3:G6"),
        "Row Labels|Sum of Units\nNorth|21\nSouth|35\nGrand Total|56"
    );
    // Both follow the data.
    book.put("B2", "Banana");
    book.refresh();
    assert_eq!(
        book.shown("A3:A8"),
        "Row Labels\nApple\nFig\nPear\nBanana\nGrand Total"
    );

    // A cache of its own has nothing to do with them.
    let other = book.new_cache(text("Data!A1:D3"));
    let tables = book.object(book.sheet, "PivotTables", &[]);
    let place = OmValue::Object(book.cells_of(book.sheet, "K3"));
    let arguments = [OmValue::Object(other), place, text("Third")];
    let third = expect_object_handle(book.invoke(tables, "Add", &arguments));
    assert_eq!(book.count(caches), number(2.0));
    assert_eq!(book.count(tables), number(3.0));
    assert_eq!(book.text(third, "CacheIndex"), "2");
    let mut other = book.reopened();
    let tables = other.object(other.sheet, "PivotTables", &[]);
    assert_eq!(other.count(tables), number(3.0));
}

#[test]
fn a_new_table_needs_a_free_place_and_a_good_source() {
    let mut book = products().book();
    let caches = book.caches();
    let cache = book.new_cache(text("Data!A1:D7"));
    let mut refused = |of, member: &str, arguments: &[OmValue], expected: &str| {
        let message = book.message(of, member, arguments);
        assert!(message.contains(expected), "{message}");
    };
    let create = "CreatePivotTable";
    refused(cache, create, &[text("Sheet1!B5")], "overlap another");
    refused(cache, create, &[text("Data!B5")], "not empty");
    refused(cache, create, &[text("Nowhere!B5")], "no worksheet");
    refused(cache, create, &[text("")], "must name a cell");
    refused(
        cache,
        create,
        &[text("Sheet1!F3"), text("sales")],
        "already has",
    );
    let database = number(1.0);
    refused(
        caches,
        "Create",
        &[number(2.0), text("Data!A1:D7")],
        "only make caches",
    );
    refused(
        caches,
        "Create",
        &[number(4.0), text("Data!A1:D7")],
        "SourceType",
    );
    refused(
        caches,
        "Create",
        std::slice::from_ref(&database),
        "requires a SourceData",
    );
    refused(
        caches,
        "Create",
        &[database.clone(), text("Unknown")],
        "names no cells",
    );
    let arguments = [database.clone(), text("Data!A1:D7"), number(-1.0)];
    refused(caches, "Create", &arguments, "no version");

    // A column without a name is only found when the data are read.
    let without_name = book.new_cache(text("Data!A1:E7"));
    let message = book.message(without_name, create, &[text("Sheet1!F3")]);
    assert!(message.contains("has no name"), "{message}");
    // Nothing is left of what was refused.
    let caches = book.caches();
    assert_eq!(book.count(caches), number(1.0));
    let package = book.save();
    assert!(!package.contains(SECOND_CACHE) && !package.contains(SECOND_TABLE));

    let application = book.runtime.root_application();
    book.set(application, "DisplayAlerts", OmValue::Bool(false));
    let table = book.create(cache, "Data!B5", "Over the data");
    assert_eq!(book.address(table, "TableRange1"), "B5:D22");
}

#[test]
fn versions_have_their_own_forms() {
    let mut book = sales();
    let caches = book.caches();
    let arguments = [number(1.0), text("Data!A1:D7"), number(1.0)];
    let cache = expect_object_handle(book.invoke(caches, "Create", &arguments));
    let table = book.create(cache, "Sheet1!A3", "Classic");
    assert_eq!(book.get(table, "InGridDropZones"), OmValue::Bool(true));
    book.put_field(table, "Product", ROW);
    book.put_field(table, "Units", DATA);
    let expected = "A3:B8
Sum of Units|
Product|Total
Apple|23
Fig|17
Pear|16
Grand Total|56";
    book.assert_shows(expected);
    let xml = part_text(&book.save(), TABLE);
    let absent = ["minRefreshableVersion", "PivotStyle"];
    assert_contains(&xml, &[r#"createdVersion="1""#], &absent);

    // The last versions keep the row with the word for the values away.
    let mut book = sales();
    let caches = book.caches();
    let arguments = [number(1.0), text("Data!A1:D7"), number(8.0)];
    let cache = expect_object_handle(book.invoke(caches, "Create", &arguments));
    let table = book.create(cache, "Sheet1!A3", "New");
    assert_eq!(book.get(table, "ShowValuesRow"), OmValue::Bool(false));
    assert_eq!(book.text(table, "Version"), "8");
    book.put_field(table, "Product", ROW);
    book.put_field(table, "Units", DATA);
    book.assert_shows(&format!("A3:B7\n{OF_PRODUCTS}"));
}

#[test]
fn a_new_cache_keeps_its_options() {
    let mut book = sales();
    let cache = book.new_cache(text("Data!A1:D7"));
    book.set(cache, "RefreshOnFileOpen", OmValue::Bool(true));
    book.set(cache, "MissingItemsLimit", number(0.0));
    book.create(cache, "Sheet1!A3", "Sold");
    assert_eq!(book.get(cache, "RefreshOnFileOpen"), OmValue::Bool(true));
    let xml = part_text(&book.save(), CACHE);
    let options = [r#"refreshOnLoad="1""#, r#"missingItemsLimit="0""#];
    assert_contains(&xml, &options, &[]);
}

#[test]
fn a_table_gets_another_cache() {
    let mut book = products().book();
    let table = book.pivot();
    let cache = book.new_cache(text("Data!A1:D4"));
    book.invoke(table, "ChangePivotCache", &[OmValue::Object(cache)]);
    let short = "A3:B6\nRow Labels|Sum of Units\nApple|10\nPear|5\nGrand Total|15";
    book.assert_shows(short);
    let caches = book.caches();
    assert_eq!(book.count(caches), number(1.0));
    // Its items are those of the new data alone.
    let product = book.field("PivotFields", "Product");
    assert_eq!(book.names(product, "PivotItems"), ["Apple", "Pear"]);

    // Another table takes the same cache, and a field that it does not have on an axis there.
    let whole = book.new_cache(text("Data!A1:D7"));
    let other = book.create(whole, "Sheet1!F3", "Other");
    book.put_field(other, "Region", ROW);
    book.put_field(other, "Units", DATA);
    assert_eq!(book.count(caches), number(2.0));
    book.set(other, "CacheIndex", number(1.0));
    assert_eq!(book.count(caches), number(1.0));
    let expected = "Row Labels|Sum of Units\nNorth|8\nSouth|7\nGrand Total|15";
    assert_eq!(book.shown("F3:G6"), expected);
    book.assert_shows(short);
    let mut reopened = book.reopened();
    assert_eq!(reopened.shown("F3:G6"), expected);
    reopened.refresh();
    assert_eq!(reopened.shown("F3:G6"), expected);
}

#[test]
fn a_copied_cache_has_an_identity_of_its_own() {
    let mut package = products().book().save();
    let xml = part_text(&package, CACHE);
    let old = [
        r#" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xr:uid="{11111111-1111-4111-8111-111111111111}""#,
        r#"<extLst><ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:pivotCacheDefinition pivotCacheId="7" supportAdvancedDrill="1"/></ext></extLst>"#,
    ];
    let xml = xml.replacen(
        "<pivotCacheDefinition",
        &format!("<pivotCacheDefinition{}", old[0]),
        1,
    );
    let end = "</pivotCacheDefinition>";
    let xml = xml.replace(end, &format!("{}{end}", old[1]));
    package
        .replace_part_bytes(CACHE, xml.into_bytes())
        .expect("replace the cache");
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    let table = book.pivot();
    let cache = book.new_cache(text("Data!A1:D4"));
    book.invoke(table, "ChangePivotCache", &[OmValue::Object(cache)]);
    let package = book.save();
    let caches = package.parts().iter();
    let caches = caches.filter(|part| part.name.contains("pivotCacheDefinition"));
    let caches = caches.filter(|part| !part.name.ends_with(".rels"));
    let caches = caches.collect::<Vec<_>>();
    let [cache] = caches[..] else {
        panic!("{} caches", caches.len());
    };
    let kept = r#"<x14:pivotCacheDefinition supportAdvancedDrill="1"/>"#;
    assert_contains(
        &part_text(&package, &cache.name),
        &[kept, r#"ref="A1:D4""#],
        &["xr:uid", "pivotCacheId"],
    );
}

#[test]
fn a_table_gets_other_data_without_the_others_of_its_cache() {
    let mut book = sales();
    let cache = book.new_cache(text("Data!A1:D7"));
    for (place, name) in [("Sheet1!A3", "First"), ("Sheet1!F3", "Second")] {
        let table = book.create(cache, place, name);
        book.put_field(table, "Product", ROW);
        book.put_field(table, "Units", DATA);
    }
    let table = book.pivot();
    book.set(table, "SourceData", text("Data!R1C1:R4C4"));
    assert_eq!(book.text(table, "SourceData"), "Data!R1C1:R4C4");
    let short = "Row Labels|Sum of Units\nApple|10\nPear|5\nGrand Total|15";
    assert_eq!(book.shown("A3:B6"), short);
    assert_eq!(book.shown("F3:G7"), OF_PRODUCTS);
    let caches = book.caches();
    assert_eq!(book.count(caches), number(2.0));
    let error = book
        .try_set(cache, "SourceData", text("Data!A1:E7"))
        .expect_err("a column has no name");
    assert!(error.message.contains("has no name"), "{error}");
    book.set(cache, "SourceData", text("Data!A1:D4"));
    assert_eq!(book.shown("F3:G6"), short);
    book.assert_shows(&format!("A3:B6\n{short}"));
}

#[test]
fn a_cache_without_the_fields_of_a_table_is_refused_by_its_index() {
    let mut book = products().book();
    book.put("B1", "Goods");
    let cache = book.new_cache(text("Data!A1:D7"));
    book.create(cache, "Sheet1!F3", "Other");
    let table = book.pivot();
    let error = book
        .try_set(table, "CacheIndex", number(2.0))
        .expect_err("a field is missing");
    assert!(error.message.contains("no field 'Product'"), "{error}");
    // As with a refresh, `ChangePivotCache` leaves such fields out.
    book.invoke(table, "ChangePivotCache", &[OmValue::Object(cache)]);
    assert_eq!(book.shown("A3:B4"), "Sum of Units|\n56|");
}

#[test]
fn a_table_goes_with_its_cells() {
    for member in ["Clear", "ClearContents", "Delete"] {
        let mut book = products().book();
        let table = book.pivot();
        let part = book.cells_of(book.sheet, "A5:B9");
        if member != "Delete" {
            let message = book.message(part, member, &[]);
            assert!(message.contains("a part of the pivot table"), "{message}");
        }
        let range = if member == "Delete" { "2:9" } else { "A3:B7" };
        let cells = book.cells_of(book.sheet, range);
        book.invoke(cells, member, &[]);
        assert_eq!(book.shown("A3:B7"), "|\n|\n|\n|\n|", "{member}");
        let error = book.runtime.dispatch_get(table, "Name", &[]);
        assert!(error.is_err(), "{member}: {error:?}");
        let caches = book.caches();
        assert_eq!(book.count(caches), number(0.0));
        let package = book.save();
        for part in [CACHE, RECORDS, TABLE] {
            assert!(!package.contains(part), "{member} left {part}");
        }
        let workbook = part_text(&package, "xl/workbook.xml");
        assert_contains(&workbook, &[], &["pivotCache"]);
    }
}

#[test]
fn a_page_field_is_a_part_of_its_table() {
    let mut book = sales();
    let table = book.table_of("Data!A1:D7");
    book.put_field(table, "Region", PAGE);
    assert_eq!(book.address(table, "TableRange2"), "A1:B7");
    let body = book.object(table, "TableRange1", &[]);
    let message = book.message(body, "Clear", &[]);
    assert!(message.contains("a part of the pivot table"), "{message}");
    let whole = book.object(table, "TableRange2", &[]);
    book.invoke(whole, "Clear", &[]);
    let tables = book.object(book.sheet, "PivotTables", &[]);
    assert_eq!(book.count(tables), number(0.0));
    assert_eq!(book.shown("A1:B4"), "|\n|\n|\n|");
}
