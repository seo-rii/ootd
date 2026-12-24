//! Slicers and timelines of pivot tables, and the objects for slicers.

use super::changes::{COLUMN, DATA, PAGE, ROW, number, text};
use super::refresh::with_part;
use super::*;

const LATER: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const TIMELINES: &str = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
const SLICER: &str = "xl/slicerCaches/slicerCache1.xml";
const SECOND: &str = "xl/slicerCaches/slicerCache2.xml";

/// The state of a slicer for pivot tables of the first worksheet, as Excel writes it.
fn slicer(source: &str, tables: &[&str], settings: &str, items: &str) -> String {
    let tables = tables
        .iter()
        .map(|name| format!(r#"<pivotTable tabId="1" name="{name}"/>"#));
    let tables = tables.collect::<String>();
    let count = items.matches("<i ").count();
    format!(
        r#"<slicerCacheDefinition xmlns="{LATER}" name="Slicer_{source}" sourceName="{source}"><pivotTables>{tables}</pivotTables><data><tabular pivotCacheId="7"{settings}><items count="{count}">{items}</items></tabular></data></slicerCacheDefinition>"#
    )
}

/// The state of a timeline that shows the numbers of a field from the filter of its table.
fn timeline(source: &str) -> String {
    format!(
        r#"<timelineCacheDefinition xmlns="{TIMELINES}" name="NativeTimeline_{source}" sourceName="{source}"><pivotTables><pivotTable tabId="1" name="Sales"/></pivotTables><state minimalRefreshVersion="6" lastRefreshVersion="6" pivotCacheId="9" filterType="dateBetween"><selection startDate="1900-01-05T00:00:00" endDate="1900-01-11T00:00:00"/><bounds startDate="1900-01-01T00:00:00" endDate="1901-01-01T00:00:00"/></state></timelineCacheDefinition>"#
    )
}

/// The same workbook with slicers and timelines, which the workbook has in the order of the list.
fn with_controls(book: &Book, controls: &[&str]) -> Book {
    let mut package = book.save();
    let (mut types, mut entries) = (String::new(), String::new());
    let (mut slicers, mut timelines) = (String::new(), String::new());
    for (place, xml) in controls.iter().enumerate() {
        // The parts have other numbers than their places.
        let file = controls.len() - place;
        let (folder, kind, list) = match xml.contains("<timelineCacheDefinition") {
            true => ("timelineCaches", "timelineCache", &mut timelines),
            false => ("slicerCaches", "slicerCache", &mut slicers),
        };
        let part = format!("xl/{folder}/{kind}{file}.xml");
        types += &format!(
            r#"<Override PartName="/{part}" ContentType="application/vnd.ms-excel.{kind}+xml"/>"#
        );
        entries += &format!(
            r#"<Relationship Id="rId{}" Type="http://schemas.microsoft.com/office/2007/relationships/{kind}" Target="{folder}/{kind}{file}.xml"/>"#,
            40 + file
        );
        *list += &match xml.contains("<timelineCacheDefinition") {
            true => format!(r#"<x15:timelineCacheRef r:id="rId{}"/>"#, 40 + file),
            false => format!(r#"<x14:slicerCache r:id="rId{}"/>"#, 40 + file),
        };
        let part = OpcPart {
            name: part,
            content_type: None,
            compression: Default::default(),
            bytes: xml.as_bytes().to_vec().into(),
        };
        package.add_part(part).expect("add a part");
    }
    let extension = |uri: &str, prefix: &str, space: &str, name: &str, list: &str| match list {
        "" => String::new(),
        _ => format!(
            r#"<ext uri="{uri}" xmlns:{prefix}="{space}"><{prefix}:{name}>{list}</{prefix}:{name}></ext>"#
        ),
    };
    let extensions = extension(
        "{BBE1A952-AA13-448e-AADC-164F8A28A991}",
        "x14",
        LATER,
        "slicerCaches",
        &slicers,
    ) + &extension(
        "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}",
        "x15",
        TIMELINES,
        "timelineCacheRefs",
        &timelines,
    );
    let changes = [
        ("[Content_Types].xml", "</Types>", types),
        ("xl/_rels/workbook.xml.rels", "</Relationships>", entries),
        (
            "xl/workbook.xml",
            "</workbook>",
            format!("<extLst>{extensions}</extLst>"),
        ),
    ];
    for (part, end, more) in changes {
        let xml = part_text(&package, part).replace(end, &format!("{more}{end}"));
        package
            .replace_part_bytes(part, xml.into_bytes())
            .expect("replace part");
    }
    Book::open(package.to_bytes().expect("bytes"))
}

/// Products on rows, with a field that is on no axis and shows only the North.
fn only_north() -> Shape {
    let mut shape = Shape::new(SALES);
    shape.rows = vec![PRODUCT];
    shape.listed = vec![REGION as usize];
    shape.items = vec![(REGION as usize, 1, r#"h="1""#)];
    shape
}

/// The items of a slicer in a saved workbook.
fn items_of(book: &Book, part: &str) -> String {
    let xml = part_text(&book.save(), part);
    let items = xml.split_once("<items").expect("items").1;
    let items = items.split_once("</items>").expect("the end").0;
    let items = items.split("<i ").skip(1);
    let items = items.map(|item| item.trim_end_matches("/>").replace('"', ""));
    items.collect::<Vec<_>>().join(", ")
}

impl Book {
    fn slicer(&mut self, name: &str) -> ObjectHandle {
        let application = self.runtime.root_application();
        let workbook = self.object(application, "ActiveWorkbook", &[]);
        self.object(workbook, "SlicerCaches", &[text(name)])
    }

    fn slicer_item(&mut self, slicer: &str, name: &str) -> ObjectHandle {
        let slicer = self.slicer(slicer);
        self.object(slicer, "SlicerItems", &[text(name)])
    }

    /// The items of a slicer that programs see: what is selected first, what has no data last.
    fn slicer_items(&mut self, slicer: &str) -> String {
        let slicer = self.slicer(slicer);
        let list = self.object(slicer, "SlicerItems", &[]);
        let OmValue::Number(count) = self.get(list, "Count") else {
            panic!("Count is no number");
        };
        let items = (1..=count as u32).map(|place| {
            let item = self.object(list, "Item", &[number(f64::from(place))]);
            let flag = |book: &mut Self, member: &str, text: &str| match book.get(item, member) {
                OmValue::Bool(true) => text.to_string(),
                _ => String::new(),
            };
            let selected = flag(self, "Selected", "+");
            let has_data = flag(self, "HasData", "!");
            selected + &self.text(item, "Name") + &has_data
        });
        items.collect::<Vec<_>>().join(" ")
    }
}

#[test]
fn a_slicer_filters_a_field_that_is_on_no_axis() {
    let book = only_north().book();
    let mut without = Book::open(book.save().to_bytes().expect("bytes"));
    without.refresh();
    // Without a slicer, a field that was taken off the table does not count.
    assert_eq!(
        without.shown("A3:B7"),
        "Row Labels|Sum of Units\nApple|23\nFig|17\nPear|16\nGrand Total|56"
    );

    let region = slicer("Region", &["Sales"], "", r#"<i x="0" s="1"/><i x="1"/>"#);
    let product = slicer(
        "Product",
        &["Sales"],
        "",
        r#"<i x="0" s="1"/><i x="2" s="1"/><i x="1" s="1"/>"#,
    );
    let mut book = with_controls(&book, &[&region, &product]);
    book.refresh();
    assert_eq!(
        book.shown("A3:B6"),
        "Row Labels|Sum of Units\nApple|16\nPear|5\nGrand Total|21"
    );
    // The own filter of a slicer leaves its items their data. That of another does not.
    assert_eq!(items_of(&book, SECOND), "x=0 s=1, x=1");
    assert_eq!(items_of(&book, SLICER), "x=0 s=1, x=1 s=1, x=2 s=1 nd=1");
}

#[test]
fn a_refresh_gives_slicers_the_new_items() {
    let region = slicer("Region", &["Sales"], "", r#"<i x="0" s="1"/><i x="1"/>"#);
    let settings = r#" sortOrder="descending" crossFilter="showItemsWithNoData""#;
    let items = r#"<i x="1" s="1"/><i x="2" s="1"/><i x="0" s="1"/>"#;
    let product = slicer("Product", &["Sales"], settings, items);
    let mut book = with_controls(&only_north().book(), &[&region, &product]);
    book.put("A4", "East");
    book.put("A5", "West");
    book.put("A7", "West");
    book.put("B2", "Lime");
    book.refresh();
    // New regions are hidden, as others are. The South has no records any more.
    assert_eq!(
        book.table(),
        "A3:B7\nRow Labels|Sum of Units\nApple|13\nPear|5\nLime|3\nGrand Total|21"
    );
    assert_eq!(
        book.slicer_items("Slicer_Region"),
        "East! +North! West! South"
    );
    assert_eq!(
        book.slicer_items("Slicer_Product"),
        "+Pear! +Lime! +Fig +Apple!"
    );
    let mut book = book.reopened();
    assert_eq!(
        book.slicer_items("Slicer_Region"),
        "East! +North! West! South"
    );

    // Without the only item that a field shows, it shows all.
    let cache = book.pivot();
    let cache = book.object(cache, "PivotCache", &[]);
    book.set(cache, "MissingItemsLimit", number(0.0));
    book.put("A2", "West");
    book.put("A3", "West");
    book.put("A6", "West");
    book.refresh();
    assert_eq!(book.slicer_items("Slicer_Region"), "+East! +West!");
    assert_eq!(
        book.slicer_items("Slicer_Product"),
        "+Pear! +Lime! +Fig! +Apple!"
    );

    // A slicer cannot be without its field.
    book.put("A1", "Area");
    let table = book.pivot();
    let message = book.message(table, "RefreshTable", &[]);
    assert!(message.contains("is for the field 'Region'"), "{message}");
}

#[test]
fn a_selection_is_for_all_pivot_tables_of_a_slicer() {
    let mut book = only_north().book();
    let table = book.pivot();
    let cache = book.object(table, "PivotCache", &[]);
    for (place, name, field, orientation) in [
        ("Sheet1!R3C5", "Pages", "Region", PAGE),
        ("Sheet1!R3C10", "Columns", "Region", COLUMN),
        ("Sheet1!R12C1", "Alone", "Region", ROW),
    ] {
        let arguments = [text(place), text(name)];
        let table = expect_object_handle(book.invoke(cache, "CreatePivotTable", &arguments));
        let field = book.object(table, "PivotFields", &[text(field)]);
        book.set(field, "Orientation", number(orientation));
        let units = book.object(table, "PivotFields", &[text("Units")]);
        book.set(units, "Orientation", number(DATA));
    }
    let first = slicer(
        "Region",
        &["Sales", "Pages"],
        "",
        r#"<i x="0" s="1"/><i x="1"/>"#,
    );
    let second = slicer(
        "Region",
        &["Pages", "Columns"],
        "",
        r#"<i x="0" s="1"/><i x="1"/>"#,
    )
    .replace("Slicer_Region", "Slicer_Region1");
    let mut book = with_controls(&book, &[&first, &second]);

    // The South is selected too, which changes nothing in the tables that show it already.
    let south = book.slicer_item("Slicer_Region", "south");
    book.set(south, "Selected", OmValue::Bool(true));
    assert_eq!(book.shown("A3:B7").lines().last(), Some("Grand Total|56"));
    let north = book.slicer_item("Slicer_Region", "North");
    book.set(north, "Selected", OmValue::Bool(false));
    assert_eq!(
        book.shown("A3:B7"),
        "Row Labels|Sum of Units\nApple|7\nFig|17\nPear|11\nGrand Total|35"
    );
    assert_eq!(book.shown("E1:F4"), "Region|South\n|\nSum of Units|\n35|");
    assert_eq!(
        book.shown("J4:L5"),
        "|South|Grand Total\nSum of Units|35|35"
    );
    let table = book.pivot();
    let cache = book.new_cache(text("Data!R1C1:R7C4"));
    let message = book.message(table, "ChangePivotCache", &[OmValue::Object(cache)]);
    assert!(
        message.contains("is also for other pivot tables"),
        "{message}"
    );
    // This one has no slicer.
    assert_eq!(
        book.shown("A12:B15"),
        "Row Labels|Sum of Units\nNorth|21\nSouth|35\nGrand Total|56"
    );
    for part in [SLICER, SECOND] {
        assert_eq!(items_of(&book, part), "x=0, x=1 s=1");
    }
    // The last one stays.
    let message = book
        .runtime
        .dispatch_set(south, "Selected", OmValue::Bool(false), &[]);
    let message = message.expect_err("an error").message;
    assert!(message.contains("at least one"), "{message}");

    // A filter of a pivot table is one of its slicers.
    let sheet = book.sheet;
    let columns = book.object(sheet, "PivotTables", &[text("Columns")]);
    book.invoke(columns, "ClearAllFilters", &[]);
    assert_eq!(book.slicer_items("Slicer_Region"), "+North! +South!");
    assert_eq!(book.shown("A3:B7").lines().last(), Some("Grand Total|56"));
    assert_eq!(book.shown("E1:F1"), "Region|(All)");
    let slicer = book.slicer("Slicer_Region1");
    assert_eq!(book.get(slicer, "FilterCleared"), OmValue::Bool(true));
    let south = book.slicer_item("Slicer_Region1", "South");
    book.set(south, "Selected", OmValue::Bool(false));
    assert_eq!(book.get(slicer, "FilterCleared"), OmValue::Bool(false));
    assert_eq!(book.shown("A3:B6").lines().last(), Some("Grand Total|21"));
    book.invoke(slicer, "ClearManualFilter", &[]);
    assert_eq!(book.shown("A3:B7").lines().last(), Some("Grand Total|56"));
    book.reopened();
}

#[test]
fn slicers_are_objects() {
    let region = slicer("Region", &["Sales"], "", r#"<i x="0" s="1"/><i x="1"/>"#);
    let items = r#"<i x="0" s="1"/><i x="1" s="1"/><i x="2" s="1" nd="1"/>"#;
    let product = slicer("Product", &["Sales"], "", items);
    let mut shape = only_north();
    shape.fields = vec![(UNITS, "")];
    let units = timeline("Price");
    let mut book = with_controls(&shape.book(), &[&region, &units, &product]);
    let application = book.runtime.root_application();
    let workbook = book.object(application, "ActiveWorkbook", &[]);
    // They come as the workbook lists them, timelines last.
    assert_eq!(
        book.names(workbook, "SlicerCaches"),
        ["Slicer_Region", "Slicer_Product", "NativeTimeline_Price"]
    );
    let line = book.slicer("NativeTimeline_Price");
    assert_eq!(book.text(line, "SlicerCacheType"), "2");
    let message = book.message(line, "SlicerItems", &[]);
    assert!(message.contains("not for timelines"), "{message}");

    let slicer = book.slicer("slicer_product");
    for (member, expected) in [
        ("Name", "Slicer_Product"),
        ("SourceName", "Product"),
        ("Index", "2"),
        ("List", "false"),
        ("OLAP", "false"),
        ("SlicerCacheType", "1"),
        ("SourceType", "1"),
        ("CrossFilterType", "2"),
        ("SortItems", "2"),
        ("SortUsingCustomLists", "true"),
        ("ShowAllItems", "true"),
        ("FilterCleared", "true"),
    ] {
        assert_eq!(book.text(slicer, member), expected, "{member}");
    }
    assert_eq!(book.names(slicer, "PivotTables"), ["Sales"]);
    assert_eq!(book.names(slicer, "SlicerItems"), ["Apple", "Pear", "Fig"]);
    let south = book.slicer("Slicer_Region");
    assert_eq!(book.names(south, "VisibleSlicerItems"), ["North"]);
    let fig = book.slicer_item("Slicer_Product", "Fig");
    for (member, expected) in [
        ("Caption", "Fig"),
        ("Value", "Fig"),
        ("SourceName", "Fig"),
        ("Selected", "true"),
        ("HasData", "false"),
    ] {
        assert_eq!(book.text(fig, member), expected, "{member}");
    }
    let message = book.message(slicer, "SlicerItems", &[text("Plum")]);
    assert_eq!(message, "the slicer has no item 'Plum'");

    book.set(slicer, "SortItems", number(3.0));
    assert_eq!(items_of(&book, SLICER), "x=1 s=1, x=0 s=1, x=2 s=1 nd=1");
    book.set(slicer, "CrossFilterType", number(3.0));
    book.set(slicer, "ShowAllItems", OmValue::Bool(false));
    assert_eq!(items_of(&book, SLICER), "x=1 s=1, x=2 s=1 nd=1, x=0 s=1");
    let settings = r#"<tabular pivotCacheId="7" sortOrder="descending" crossFilter="showItemsWithNoData" showMissing="0">"#;
    assert_contains(&part_text(&book.save(), SLICER), &[settings], &[]);
    book.set(slicer, "CrossFilterType", number(1.0));
    assert_eq!(items_of(&book, SLICER), "x=1 s=1, x=2 s=1, x=0 s=1");
    let error = book.runtime.dispatch_get(fig, "HasData", &[]);
    assert!(
        error
            .expect_err("an error")
            .message
            .contains("cross filtering")
    );
}

#[test]
fn slicers_and_timelines_know_renamed_tables() {
    let region = slicer(
        "Region",
        &["Other", "Sales"],
        "",
        r#"<i x="0" s="1"/><i x="1"/>"#,
    );
    let price = timeline("Price");
    let mut book = with_controls(&only_north().book(), &[&region, &price]);
    let table = book.pivot();
    book.set(table, "Name", text("Sold & more"));
    let package = book.save();
    let tables =
        r#"<pivotTable tabId="1" name="Other"/><pivotTable tabId="1" name="Sold &amp; more"/>"#;
    assert_contains(&part_text(&package, SECOND), &[tables], &["Sales"]);
    let xml = part_text(&package, "xl/timelineCaches/timelineCache1.xml");
    assert_contains(&xml, &[r#"name="Sold &amp; more""#], &["Sales"]);
    // The filter still counts, so the slicer is still that of the table.
    let mut book = book.reopened();
    let slicer = book.slicer("Slicer_Region");
    book.invoke(slicer, "ClearManualFilter", &[]);
    assert_eq!(book.shown("A3:B7").lines().last(), Some("Grand Total|56"));
}

#[test]
fn a_timeline_filters_records() {
    let mut shape = Shape::new(SALES);
    shape.rows = vec![PRODUCT];
    let conditions = r#"<customFilters and="1"><customFilter operator="greaterThanOrEqual" val="5"/><customFilter operator="lessThanOrEqual" val="11"/></customFilters>"#;
    shape.filters = format!(
        r#"<filters count="1"><filter fld="2" type="dateBetween" evalOrder="-1" id="3" name="Units"><autoFilter ref="A1"><filterColumn colId="0">{conditions}</filterColumn></autoFilter></filter></filters>"#
    );
    let book = shape.book();
    let mut without = Book::open(book.save().to_bytes().expect("bytes"));
    let form = |book: &mut Book| {
        let table = book.pivot();
        book.invoke(table, "RowAxisLayout", &[number(1.0)]);
    };
    form(&mut without);
    assert_eq!(
        without.shown("A3:B7").lines().last(),
        Some("Grand Total|56")
    );

    let units = timeline("Units");
    let items = r#"<i x="0" s="1"/><i x="2" s="1"/><i x="1" s="1"/>"#;
    let product = slicer("Product", &["Sales"], "", items);
    let mut book = with_controls(&book, &[&units, &product]);
    form(&mut book);
    assert_eq!(
        book.shown("A3:B6"),
        "Product|Sum of Units\nApple|7\nPear|16\nGrand Total|23"
    );
    assert_eq!(items_of(&book, SLICER), "x=0 s=1, x=1 s=1, x=2 s=1 nd=1");
    // It is for the units of each record, also when they are on an axis.
    let units = book.field("PivotFields", "Units");
    book.set(units, "Orientation", number(COLUMN));
    assert!(
        book.shown("A3:E7").contains("5|7|11"),
        "{}",
        book.shown("A3:E7")
    );

    // It has data of its own, which are not refreshed yet, and its state.
    let table = book.pivot();
    let message = book.message(table, "RefreshTable", &[]);
    assert!(message.contains("has a timeline"), "{message}");
    let message = book.message(table, "ClearAllFilters", &[]);
    assert!(message.contains("the filter of a timeline"), "{message}");
}

#[test]
fn a_filter_for_whole_days_takes_in_their_times() {
    let mut shape = Shape::new(&SALES.replace(",11,", ",11.5,"));
    shape.rows = vec![PRODUCT];
    let extension = r#"<extLst><ext uri="{0605FD5F-26C8-4aeb-8148-2DB25E43C511}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:pivotFilter useWholeDay="1"/></ext></extLst>"#;
    shape.filters = format!(
        r#"<filters count="1"><filter fld="2" type="dateBetween" evalOrder="-1" id="3"><autoFilter ref="A1"><filterColumn colId="0"><customFilters and="1"><customFilter operator="greaterThanOrEqual" val="5"/><customFilter operator="lessThanOrEqual" val="11"/></customFilters></filterColumn></autoFilter>{extension}</filter></filters>"#
    );
    let units = timeline("Units");
    let mut book = with_controls(&shape.book(), &[&units]);
    let table = book.pivot();
    book.invoke(table, "RowAxisLayout", &[number(1.0)]);
    assert_eq!(book.shown("A3:B6").lines().last(), Some("Grand Total|23.5"));
    let xml = part_text(&book.save(), TABLE);
    assert_contains(&xml, &[r#"useWholeDay="1""#], &[]);
}

#[test]
fn tables_with_slicers_stay_with_their_data() {
    let region = slicer("Region", &["Sales"], "", r#"<i x="0" s="1"/><i x="1"/>"#);
    let mut book = with_controls(&only_north().book(), &[&region]);
    let table = book.pivot();
    let sheet = book.sheet;
    let cells = book.cells_of(sheet, "A3:B7");
    let message = book.message(cells, "Clear", &[]);
    assert!(message.contains("has slicers"), "{message}");
    // Other cells for the cache that they have.
    book.set(table, "SourceData", text("Data!R1C1:R4C4"));
    assert_eq!(book.slicer_items("Slicer_Region"), "+North! South!");
    assert_eq!(book.shown("A3:B6").lines().last(), Some("Grand Total|8"));
    // Another cache for the pivot table and its slicer.
    let cache = book.new_cache(text("Data!R1C1:R7C4"));
    book.invoke(table, "ChangePivotCache", &[OmValue::Object(cache)]);
    assert_eq!(book.shown("A3:B6").lines().last(), Some("Grand Total|21"));
    assert_eq!(book.slicer_items("Slicer_Region"), "+North! South!");
    let number = r#"pivotCacheId="1""#;
    let package = book.save();
    assert_contains(&part_text(&package, SLICER), &[number], &[r#"Id="7""#]);
    let caches = package.parts().iter();
    let caches = caches.filter(|part| part.name.contains("pivotCacheDefinition"));
    let caches = caches.filter(|part| part.name.ends_with(".xml"));
    let caches = caches.map(|part| part.name.clone()).collect::<Vec<_>>();
    let second = "xl/pivotCache/pivotCacheDefinition2.xml";
    assert_eq!(caches, [second]);
    assert_contains(&part_text(&package, second), &[number], &[]);
    // Its fields can go, but not the items of the slicer.
    book.invoke(table, "ClearTable", &[]);
    assert_eq!(items_of(&book, SLICER), "x=0 s=1, x=1 s=1");

    // A slicer for a field that the pivot table has no items of has nothing to select.
    let price = slicer("Price", &["Sales"], "", r#"<i x="0" s="1"/>"#);
    let mut book = with_controls(&only_north().book(), &[&price]);
    let table = book.pivot();
    let message = book.message(table, "RefreshTable", &[]);
    assert!(
        message.contains("for the field 'Price', which has no items"),
        "{message}"
    );
}

#[test]
fn a_part_with_prefixes_keeps_them() {
    let region = slicer("Region", &["Sales"], "", r#"<i x="0" s="1"/><i x="1"/>"#);
    let region = region
        .replace("xmlns=", "xmlns:s=")
        .replace("</", "</s:")
        .replace("<s", "<s:s")
        .replace("<p", "<s:p")
        .replace("<d", "<s:d")
        .replace("<t", "<s:t")
        .replace("<i", "<s:i")
        .replace("</s:s:", "</s:");
    let mut book = with_controls(&only_north().book(), &[&region]);
    let slicer = book.slicer("Slicer_Region");
    book.invoke(slicer, "ClearManualFilter", &[]);
    let xml = part_text(&book.save(), SLICER);
    let items = r#"<s:items count="2"><s:i x="0" s="1"/><s:i x="1" s="1"/></s:items></s:tabular>"#;
    assert_contains(&xml, &[items], &[]);
}

#[test]
fn days_and_months_have_their_own_order() {
    let source = "Month,Units\nMar,1\nfeb,2\nJan,4\nApple,8\nMay,16";
    let mut shape = Shape::new(source);
    shape.rows = vec![0];
    shape.data = vec![("Sum of Units", 1, "")];
    shape.location = ("A3:B9", 1, 1);
    let mut book = shape.book();
    let month = book.field("PivotFields", "Month");
    book.invoke(month, "AutoSort", &[number(1.0), text("Month")]);
    let list = |book: &mut Book| book.names(month, "PivotItems").join(" ");
    assert_eq!(list(&mut book), "Jan feb Mar May Apple");
    book.invoke(month, "AutoSort", &[number(2.0), text("Month")]);
    assert_eq!(list(&mut book), "Apple May Mar feb Jan");
    let table = book.pivot();
    book.set(table, "SortUsingCustomLists", OmValue::Bool(false));
    book.invoke(month, "AutoSort", &[number(1.0), text("Month")]);
    assert_eq!(list(&mut book), "Apple feb Jan Mar May");

    // Those of other languages depend on the Excel that made the table.
    for (caption, expected) in [
        ("Values", "Jan feb 10월 1월 2월 Apple"),
        ("값", "Jan feb 1월 2월 10월 Apple"),
        ("Значения", "10월 1월 2월 Apple feb Jan"),
    ] {
        shape.source = "Month,Units\n10월,1\n2월,2\nJan,4\nApple,8\n1월,16\nfeb,32".to_string();
        shape.location = ("A3:B10", 1, 1);
        let old = r#"dataCaption="Values""#;
        let new = format!(r#"dataCaption="{caption}""#);
        let mut book = with_part(&shape.book(), TABLE, old, &new);
        let month = book.field("PivotFields", "Month");
        book.invoke(month, "AutoSort", &[number(1.0), text("Month")]);
        assert_eq!(
            book.names(month, "PivotItems").join(" "),
            expected,
            "{caption}"
        );
    }
}
