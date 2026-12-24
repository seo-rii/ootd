//! Refreshing pivot tables from their sources.

use super::*;

/// What is written into a cell.
pub(super) struct Entry(OmValue);

impl From<&str> for Entry {
    fn from(text: &str) -> Self {
        Self(OmValue::Text(text.to_string()))
    }
}

impl From<f64> for Entry {
    fn from(number: f64) -> Self {
        Self(OmValue::Number(number))
    }
}

impl Book {
    pub(super) fn sheet_named(&mut self, name: &str) -> ObjectHandle {
        let application = self.runtime.root_application();
        let sheets = self.object(application, "Worksheets", &[]);
        self.object(sheets, "Item", &[OmValue::Text(name.to_string())])
    }

    pub(super) fn cells_of(&mut self, sheet: ObjectHandle, address: &str) -> ObjectHandle {
        let address = [OmValue::Text(address.to_string())];
        let range = self.runtime.dispatch_invoke(sheet, "Range", &address);
        expect_object_handle(range.expect("Range"))
    }

    /// Writes into a cell of the worksheet with the source.
    pub(super) fn put(&mut self, address: &str, value: impl Into<Entry>) {
        let sheet = self.sheet_named("Data");
        let cell = self.cells_of(sheet, address);
        let set = self
            .runtime
            .dispatch_set(cell, "Value", value.into().0, &[]);
        set.unwrap_or_else(|error| panic!("{address}: {error}"));
    }

    /// Writes a record of [`SALES`] into a row of the source.
    fn put_record(&mut self, row: u32, texts: [&str; 2], numbers: [f64; 2]) {
        self.put(&format!("A{row}"), texts[0]);
        self.put(&format!("B{row}"), texts[1]);
        self.put(&format!("C{row}"), numbers[0]);
        self.put(&format!("D{row}"), numbers[1]);
    }

    /// Puts empty rows into the source from its third row on, which makes it longer.
    fn grow_source(&mut self, rows: u32) {
        let sheet = self.sheet_named("Data");
        let rows = self.cells_of(sheet, &format!("3:{}", rows + 2));
        self.call(rows, "Insert").expect("Insert");
    }

    pub(super) fn call(&mut self, of: ObjectHandle, member: &str) -> OmResult<OmValue> {
        self.runtime.dispatch_invoke(of, member, &[])
    }

    pub(super) fn refresh(&mut self) {
        let table = self.pivot();
        assert_eq!(self.call(table, "RefreshTable"), Ok(OmValue::Bool(true)));
    }

    /// The cells of a range of the first worksheet by lines, with bars between the columns.
    pub(super) fn shown(&mut self, range: &str) -> String {
        let cells = self.cells_of(self.sheet, range);
        let rows = match self.get(cells, "Value2") {
            OmValue::Array(array) => {
                let rows = array.values.chunks(array.cols);
                rows.map(<[_]>::to_vec).collect()
            }
            value => vec![vec![value]],
        };
        let line = |row: Vec<OmValue>| {
            let texts = row.into_iter().map(|value| match value {
                OmValue::Empty => String::new(),
                OmValue::Text(text) => text,
                OmValue::Number(number) => number.to_string(),
                other => format!("{other:?}"),
            });
            texts.collect::<Vec<_>>().join("|")
        };
        rows.into_iter().map(line).collect::<Vec<_>>().join("\n")
    }

    pub(super) fn table_range(&mut self) -> String {
        let table = self.pivot();
        self.address(table, "TableRange1")
    }
}

/// The same workbook with other text in one of its parts.
pub(super) fn with_part(book: &Book, part: &str, old: &str, new: &str) -> Book {
    let mut package = book.save();
    let xml = part_text(&package, part);
    assert!(xml.contains(old), "{part} has no {old}: {xml}");
    let xml = xml.replace(old, new).into_bytes();
    package.replace_part_bytes(part, xml).expect("replace part");
    Book::open(package.to_bytes().expect("bytes"))
}

/// Products on rows and regions on columns.
pub(super) fn crossed() -> Shape {
    let mut shape = Shape::new(SALES);
    shape.rows = vec![PRODUCT];
    shape.columns = vec![REGION];
    shape.location = ("A3:D8", 2, 1);
    shape
}

/// Products on rows.
pub(super) fn products() -> Shape {
    let mut shape = Shape::new(SALES);
    shape.rows = vec![PRODUCT];
    shape
}

#[test]
fn a_refresh_shows_what_the_source_has_now() {
    let mut book = crossed().book();
    let before = "Sum of Units|Column Labels||
Row Labels|North|South|Grand Total
Apple|16|7|23
Fig||17|17
Pear|5|11|16
Grand Total|21|35|56";
    assert_eq!(book.shown("A3:D8"), before);
    // Nothing has changed yet.
    book.refresh();
    assert_eq!(book.shown("A3:D8"), before);
    assert_eq!(book.table_range(), "A3:D8");

    book.grow_source(2);
    book.put_record(3, ["West", "Banana"], [100.0, 1.0]);
    book.put_record(4, ["North", "apple"], [1000.0, 1.0]);
    book.put("C2", 4.0);
    assert_eq!(book.shown("A3:D8"), before);
    book.refresh();
    // New items come last, and the case of texts makes no other items.
    let after = "Sum of Units|Column Labels|||
Row Labels|North|South|West|Grand Total
Apple|1017|7||1024
Fig||17||17
Pear|5|11||16
Banana|||100|100
Grand Total|1022|35|100|1157";
    assert_eq!(book.shown("A3:E9"), after);
    assert_eq!(book.table_range(), "A3:E9");
    let regions = book.field("PivotFields", "Region");
    assert_eq!(
        book.names(regions, "PivotItems"),
        ["North", "South", "West"]
    );

    let package = book.save();
    let cache = part_text(&package, CACHE);
    assert_contains(
        &cache,
        &[
            r#"recordCount="8""#,
            r#"ref="A1:D9""#,
            r#"<sharedItems count="3"><s v="North"/><s v="West"/><s v="South"/></sharedItems>"#,
            r#"minValue="4" maxValue="1000""#,
        ],
        &[r#"refreshedDate="45292.5""#],
    );
    assert_contains(
        &part_text(&package, RECORDS),
        &[
            r#"count="8""#,
            r#"<r><x v="1"/><x v="1"/><n v="100"/><n v="1"/></r>"#,
        ],
        &[],
    );
    assert_contains(
        &part_text(&package, TABLE),
        &[
            r#"ref="A3:E9""#,
            r#"<items count="4"><item x="0"/><item x="2"/><item x="1"/><item t="default"/></items>"#,
            r#"<rowItems count="5">"#,
            r#"<colItems count="4">"#,
        ],
        &[],
    );
    let mut again = Book::open(package.to_bytes().expect("bytes"));
    assert_eq!(again.shown("A3:E9"), after);
    again.refresh();
    assert_eq!(again.shown("A3:E9"), after);
}

#[test]
fn items_that_the_source_has_no_more_are_kept_without_being_shown() {
    let mut book = products().book();
    book.put("B7", "Kiwi");
    book.refresh();
    let shown = "Row Labels|Sum of Units
Apple|23
Pear|16
Kiwi|17
Grand Total|56";
    assert_eq!(book.shown("A3:B7"), shown);
    let package = book.save();
    assert_contains(
        &part_text(&package, CACHE),
        &[
            r#"<sharedItems count="4"><s v="Apple"/><s v="Pear"/><s v="Kiwi"/><s v="Fig" u="1"/></sharedItems>"#,
        ],
        &[],
    );
    assert_contains(
        &part_text(&package, TABLE),
        &[r#"<item x="0"/><item x="3" m="1"/><item x="1"/><item x="2"/>"#],
        &[],
    );
    // It has its place when it comes back.
    book.put("B7", "Fig");
    book.refresh();
    let shown = "Row Labels|Sum of Units
Apple|23
Fig|17
Pear|16
Grand Total|56";
    assert_eq!(book.shown("A3:B7"), shown);

    // A cache can say that it keeps none of them.
    let book = products().book();
    let keep = r#"refreshedBy="Someone""#;
    let none = r#"refreshedBy="Someone" missingItemsLimit="0""#;
    let mut book = with_part(&book, CACHE, keep, none);
    book.put("B7", "Kiwi");
    book.refresh();
    let cache = part_text(&book.save(), CACHE);
    assert_contains(&cache, &[r#"<s v="Kiwi"/>"#], &["Fig"]);
    let field = book.field("PivotFields", "Product");
    assert_eq!(book.names(field, "PivotItems"), ["Apple", "Pear", "Kiwi"]);
}

#[test]
fn new_items_come_where_the_field_puts_them() {
    let mut shape = products();
    shape.fields = vec![(PRODUCT as usize, r#"sortType="ascending""#)];
    let mut book = shape.book();
    book.put("B2", "Banana");
    book.refresh();
    let shown = "Row Labels|Sum of Units
Apple|20
Banana|3
Fig|17
Pear|16
Grand Total|56";
    assert_eq!(book.shown("A3:B8"), shown);

    // A field that hides some items hides new ones, unless it says otherwise.
    for (options, expected) in [
        ("", "Apple|20\nPear|16\nGrand Total|36"),
        (
            r#"includeNewItemsInFilter="1""#,
            "Apple|20\nPear|16\nBanana|3\nGrand Total|39",
        ),
    ] {
        let mut shape = products();
        shape.location = ("A3:B6", 1, 1);
        shape.fields = vec![(PRODUCT as usize, options)];
        shape.items = vec![(PRODUCT as usize, 1, r#"h="1""#)];
        let mut book = shape.book();
        book.put("B2", "Banana");
        book.refresh();
        let rows = expected.lines().count() + 3;
        assert_eq!(book.shown(&format!("A4:B{rows}")), expected);
    }
}

#[test]
fn fields_that_the_source_has_no_more_leave_the_table() {
    let mut shape = crossed();
    shape.data = vec![
        ("Sum of Units", UNITS, ""),
        ("Highest price", PRICE, r#"subtotal="max""#),
    ];
    shape.columns = vec![VALUES];
    shape.location = ("A3:C7", 1, 1);
    let mut book = shape.book();
    book.put("C1", "Pieces");
    book.refresh();
    let shown = "Row Labels|Highest price
Apple|2
Fig|6
Pear|4
Grand Total|6";
    assert_eq!(book.shown("A3:B7"), shown);
    assert_eq!(book.shown("C3:C7"), "\n\n\n\n");
    let table = book.pivot();
    assert_eq!(
        book.names(table, "PivotFields"),
        ["Region", "Product", "Pieces", "Price"]
    );
    book.put("B1", "Fruit");
    book.refresh();
    assert_eq!(book.shown("A3:B4"), "Highest price|\n6|");
    assert_contains(
        &part_text(&book.save(), TABLE),
        &[r#"ref="A3:A4""#],
        &["<rowFields", "<colFields"],
    );
}

#[test]
fn new_cells_look_like_those_beside_them() {
    let mut book = crossed().book();
    let format = |book: &mut Book, cells: &str, format: &str| {
        let cells = book.cells_of(book.sheet, cells);
        let format = OmValue::Text(format.to_string());
        let set = book
            .runtime
            .dispatch_set(cells, "NumberFormat", format, &[]);
        set.expect("NumberFormat");
    };
    format(&mut book, "B5:D7", "0.00");
    format(&mut book, "B8:D8", "0.000");
    format(&mut book, "C5", "0.0000");
    book.grow_source(1);
    book.put_record(3, ["West", "Banana"], [100.0, 1.0]);
    book.refresh();
    let mut look = |cell: &str| {
        let cell = book.cells_of(book.sheet, cell);
        book.text(cell, "NumberFormat")
    };
    // Banana is a new row, West is a new column, and the totals moved.
    for (cell, expected) in [
        ("B5", "0.00"),
        ("C5", "0.0000"),
        ("D5", "0.00"),
        ("B8", "0.00"),
        ("E8", "0.00"),
        ("B9", "0.000"),
        ("D9", "0.000"),
        ("E9", "0.000"),
        ("A8", "General"),
    ] {
        assert_eq!(look(cell), expected, "{cell}");
    }
}

#[test]
fn merged_labels_are_merged_anew() {
    let mut shape = Shape::new(SALES);
    shape.rows = vec![REGION, PRODUCT];
    shape.options = r#"mergeItem="1" compact="0" outline="0""#;
    let tabular = r#"compact="0" outline="0""#;
    shape.fields = vec![(REGION as usize, tabular), (PRODUCT as usize, tabular)];
    shape.location = ("A3:C11", 1, 2);
    let mut book = shape.book();
    book.grow_source(1);
    book.put_record(3, ["North", "Kiwi"], [100.0, 1.0]);
    book.refresh();
    let shown = "Region|Product|Sum of Units
North|Apple|16
|Pear|5
|Kiwi|100
North Total||121
South|Apple|7
|Fig|17
|Pear|11
South Total||35
Grand Total||156";
    assert_eq!(book.shown("A3:C12"), shown);
    let sheet = book.saved_sheet();
    let merges = ["A4:A6", "A7:B7", "A8:A10", "A11:B11", "A12:B12"];
    let merges = merges.map(|range| format!(r#"<mergeCell ref="{range}"/>"#));
    let expected = format!(r#"<mergeCells count="5">{}</mergeCells>"#, merges.concat());
    assert_contains(&sheet, &[&expected], &[]);
}

#[test]
fn conditional_formats_of_a_table_follow_it() {
    let rule = r#"<conditionalFormatting pivot="1" sqref="B5:C7"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>A$1</formula></cfRule></conditionalFormatting>"#;
    let book = crossed().book();
    let sheet = "xl/worksheets/sheet1.xml";
    let end = "</sheetData>";
    let mut book = with_part(&book, sheet, end, &format!("{end}{rule}"));
    book.refresh();
    assert_contains(&book.saved_sheet(), &[rule], &[]);
    book.grow_source(1);
    book.put_record(3, ["West", "Banana"], [100.0, 1.0]);
    book.refresh();
    // The totals of rows are in the column E now.
    let sheet = book.saved_sheet();
    assert_contains(&sheet, &[r#"sqref="B5:D8""#, "<formula>A$1</formula>"], &[]);
}

#[test]
fn cells_in_the_way_are_not_replaced_unasked() {
    let mut book = products().book();
    let cell = book.cells_of(book.sheet, "B8");
    let note = OmValue::Text("keep".to_string());
    let set = book.runtime.dispatch_set(cell, "Value", note, &[]);
    set.expect("Value");
    // The table covers no more cells than before.
    book.refresh();
    let records = part_text(&book.save(), RECORDS);
    book.grow_source(1);
    book.put_record(3, ["West", "Banana"], [100.0, 1.0]);
    let table = book.pivot();
    let error = book.call(table, "RefreshTable").expect_err("not empty");
    assert!(error.message.contains("DisplayAlerts"), "{error}");
    // Nothing has changed: neither the cells nor the cache.
    assert_eq!(book.shown("A6:B8"), "Pear|16\nGrand Total|56\n|keep");
    assert_eq!(part_text(&book.save(), RECORDS), records);

    let application = book.runtime.root_application();
    let quiet = book
        .runtime
        .dispatch_set(application, "DisplayAlerts", OmValue::Bool(false), &[]);
    quiet.expect("DisplayAlerts");
    book.refresh();
    assert_eq!(book.shown("A6:B8"), "Pear|16\nBanana|100\nGrand Total|156");
}

#[test]
fn a_table_covers_no_merged_cells_tables_or_other_pivot_tables() {
    let grown = |book: &mut Book| {
        book.grow_source(1);
        book.put_record(3, ["West", "Banana"], [100.0, 1.0]);
        let table = book.pivot();
        let error = book.call(table, "RefreshTable").expect_err("in the way");
        assert_eq!(book.table_range(), "A3:B7");
        error.message
    };
    let mut book = products().book();
    let cells = book.cells_of(book.sheet, "B8:B9");
    book.call(cells, "Merge").expect("Merge");
    assert!(grown(&mut book).contains("merged cells"));

    let mut book = products().book();
    let tables = book.object(book.sheet, "ListObjects", &[]);
    let place = OmValue::Object(book.cells_of(book.sheet, "B8:C10"));
    let added = book
        .runtime
        .dispatch_invoke(tables, "Add", &[OmValue::Number(1.0), place]);
    added.expect("ListObjects.Add");
    assert!(grown(&mut book).contains("overlap a table"));

    let other = |place: &str| {
        let mut package = products().book().save();
        let table = part_text(&package, TABLE);
        let table = table.replace("A3:B7", place).replace("Sales", "Second");
        let second = "xl/pivotTables/pivotTable2.xml";
        let relations = part_text(&package, "xl/pivotTables/_rels/pivotTable1.xml.rels");
        for (name, text) in [
            (second, table),
            ("xl/pivotTables/_rels/pivotTable2.xml.rels", relations),
        ] {
            let part = OpcPart {
                name: name.to_string(),
                content_type: None,
                compression: Default::default(),
                bytes: text.into_bytes().into(),
            };
            package.add_part(part).expect("add part");
        }
        let mut replace = |part: &str, old: &str, new: &str| {
            let xml = part_text(&package, part).replacen(old, new, 1);
            let replaced = package.replace_part_bytes(part, xml.into_bytes());
            replaced.expect("replace part");
        };
        let kind = format!(r#"ContentType="{SPREADSHEET}.pivotTable+xml"/>"#);
        replace(
            "[Content_Types].xml",
            "</Types>",
            &format!(r#"<Override PartName="/{second}" {kind}</Types>"#),
        );
        let relation = format!(
            r#"<Relationship Id="rId9" Type="{OFFICE}/pivotTable" Target="../pivotTables/pivotTable2.xml"/></Relationships>"#
        );
        let sheet = "xl/worksheets/_rels/sheet1.xml.rels";
        replace(sheet, "</Relationships>", &relation);
        Book::open(package.to_bytes().expect("bytes"))
    };
    // Both show the same cache, so that one refresh changes both.
    let mut book = other("A8:B12");
    assert!(grown(&mut book).contains("overlap another pivot table"));
    let mut book = other("D3:E7");
    book.put("B7", "Kiwi");
    book.refresh();
    let shown = "Row Labels|Sum of Units
Apple|23
Pear|16
Kiwi|17
Grand Total|56";
    assert_eq!(book.shown("A3:B7"), shown);
    assert_eq!(book.shown("D3:E7"), shown);
}

#[test]
fn sources_can_be_names_and_tables() {
    let place = r#"ref="A1:D7" sheet="Data""#;
    let book = products().book();
    let mut book = with_part(&book, CACHE, place, r#"name="Sold""#);
    let names = book.object(book.runtime.root_application(), "Names", &[]);
    let refers_to = OmValue::Text("=Data!$A$1:$D$4".to_string());
    let name = OmValue::Text("Sold".to_string());
    let added = book
        .runtime
        .dispatch_invoke(names, "Add", &[name, refers_to]);
    added.expect("Names.Add");
    book.refresh();
    assert_eq!(book.shown("A4:B7"), "Apple|10\nPear|5\nGrand Total|15\n|");

    let book = products().book();
    let mut book = with_part(&book, CACHE, place, r#"name="Table1""#);
    let table = book.pivot();
    let error = book.call(table, "RefreshTable").expect_err("no table yet");
    assert!(error.message.contains("Table1"), "{error}");
    let sheet = book.sheet_named("Data");
    let tables = book.object(sheet, "ListObjects", &[]);
    let place = OmValue::Object(book.cells_of(sheet, "A1:D5"));
    let yes = OmValue::Number(1.0);
    let arguments = [OmValue::Number(1.0), place, OmValue::Missing, yes];
    let added = book.runtime.dispatch_invoke(tables, "Add", &arguments);
    added.expect("ListObjects.Add");
    book.refresh();
    assert_eq!(book.shown("A4:B7"), "Apple|10\nPear|16\nGrand Total|26\n|");
}

#[test]
fn dates_and_groups_go_with_their_values() {
    // The prices in steps of two.
    let steps = |start: f64, end: f64, names: &[&str]| {
        let names = names.iter().map(|name| format!(r#"<s v="{name}"/>"#));
        let names = names.collect::<Vec<_>>();
        let count = names.len();
        format!(
            r#"<fieldGroup base="3"><rangePr startNum="{start}" endNum="{end}" groupInterval="2"/><groupItems count="{count}">{}</groupItems></fieldGroup>"#,
            names.concat()
        )
    };
    let mut shape = Shape::new(SALES);
    shape.rows = vec![PRICE as i64];
    let book = shape.book();
    let end = r#"<n v="6"/></sharedItems></cacheField>"#;
    let group = steps(2.0, 6.0, &["&lt;2", "2-4", "4-6", "&gt;6"]);
    let new = end.replace("</cacheField>", &format!("{group}</cacheField>"));
    let book = with_part(&book, CACHE, end, &new);
    let items = r#"<items count="4"><item  x="0"/><item  x="1"/><item  x="2"/>"#;
    let all = r#"<items count="5"><item x="0"/><item x="1"/><item x="2"/><item x="3"/>"#;
    let mut book = with_part(&book, TABLE, items, all);
    book.refresh();
    let shown = "2-4|23\n4-6|33\nGrand Total|56\n|\n|";
    assert_eq!(book.shown("A4:B8"), shown);
    book.put("D2", 9.0);
    book.refresh();
    let shown = "2-4|20\n4-6|16\n6-8|17\n8-10|3\nGrand Total|56";
    assert_eq!(book.shown("A4:B8"), shown);
    let names = ["&lt;2", "2-4", "4-6", "6-8", "8-10", "&gt;10"];
    assert_contains(
        &part_text(&book.save(), CACHE),
        &[&steps(2.0, 9.0, &names)],
        &[],
    );

    // Numbers with the format of a date are dates.
    let mut shape = Shape::new(SALES);
    shape.rows = vec![PRICE as i64];
    shape.location = ("A3:B7", 1, 1);
    let mut book = shape.book();
    let sheet = book.sheet_named("Data");
    let cells = book.cells_of(sheet, "D2:D7");
    let format = OmValue::Text("yyyy-mm-dd".to_string());
    let set = book
        .runtime
        .dispatch_set(cells, "NumberFormat", format, &[]);
    set.expect("NumberFormat");
    for row in 2..=7 {
        book.put(&format!("D{row}"), 45_292.0 + f64::from(row / 4));
    }
    book.refresh();
    assert_eq!(book.shown("A4:B7"), "45292|8\n45293|48\nGrand Total|56\n|");
    assert_contains(
        &part_text(&book.save(), CACHE),
        &[
            r#"containsDate="1""#,
            r#"minDate="2024-01-01T00:00:00" maxDate="2024-01-03T00:00:00""#,
            r#"<d v="2024-01-01T00:00:00"/><d v="2024-01-02T00:00:00"/>"#,
        ],
        &[],
    );
}

#[test]
fn formulas_see_the_refreshed_table() {
    let mut book = products().book();
    let cell = book.cells_of(book.sheet, "G1");
    let formula = r#"=GETPIVOTDATA("Units",A3,"Product","Fig")"#;
    let formula = OmValue::Text(formula.to_string());
    let set = book.runtime.dispatch_set(cell, "Formula", formula, &[]);
    set.expect("Formula");
    let calculate = |book: &mut Book| {
        let done = book.runtime.calculate_workbook_with_report(book.workbook);
        done.expect("calculate");
        book.value("G1")
    };
    assert_eq!(calculate(&mut book), OmValue::Number(17.0));
    book.put("C7", 18.0);
    assert_eq!(calculate(&mut book), OmValue::Number(17.0));
    book.refresh();
    assert_eq!(calculate(&mut book), OmValue::Number(18.0));
}

#[test]
fn all_caches_of_a_workbook_are_refreshed_at_once() {
    let refresh_all = |book: &mut Book| {
        let workbook = book.workbook.0;
        book.runtime.dispatch_invoke(workbook, "RefreshAll", &[])
    };
    let mut book = products().book();
    book.put("C7", 1000.0);
    assert_eq!(refresh_all(&mut book), Ok(OmValue::Empty));
    assert_eq!(book.shown("B7"), "1039");

    // A cache that is not to be refreshed stays as it is.
    let known = r#"refreshedBy="Someone""#;
    let fixed = r#"refreshedBy="Someone" enableRefresh="0""#;
    let mut book = with_part(&products().book(), CACHE, known, fixed);
    book.put("C7", 1000.0);
    assert_eq!(refresh_all(&mut book), Ok(OmValue::Empty));
    assert_eq!(book.shown("B7"), "56");

    // Data from elsewhere are not there.
    let own = r#"<cacheSource type="worksheet"><worksheetSource ref="A1:D7" sheet="Data"/></cacheSource>"#;
    let external = r#"<cacheSource type="external" connectionId="1"/>"#;
    let mut book = with_part(&products().book(), CACHE, own, external);
    let error = refresh_all(&mut book).expect_err("a database");
    assert_eq!(error.code, OmErrorCode::Unsupported);
    let table = book.pivot();
    let error = book.call(table, "RefreshTable").expect_err("a database");
    assert_eq!(error.code, OmErrorCode::Unsupported);
    assert_eq!(book.shown("B7"), "56");
}

#[test]
fn a_cache_refreshes_its_tables() {
    let mut book = products().book();
    book.put("C7", 1000.0);
    let table = book.pivot();
    let cache = book.call(table, "PivotCache").expect("PivotCache");
    let cache = expect_object_handle(cache);
    assert_eq!(book.call(cache, "Refresh"), Ok(OmValue::Empty));
    assert_eq!(book.shown("B7"), "1039");

    // A column without a name is no field.
    book.put("A1", "");
    let error = book.call(cache, "Refresh").expect_err("no name");
    assert!(error.message.contains("has no name"), "{error}");
    assert_eq!(book.shown("B7"), "1039");
}

#[test]
fn parts_keep_the_prefixes_of_their_elements() {
    let mut package = products().book().save();
    let cache = part_text(&package, CACHE);
    let cache = cache.replace('<', "<x:").replace("<x:/", "</x:");
    let cache = cache.replace("<x:?", "<?").replace("xmlns=", "xmlns:x=");
    let replaced = package.replace_part_bytes(CACHE, cache.into_bytes());
    replaced.expect("replace part");
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    book.put("C7", 1000.0);
    book.refresh();
    assert_eq!(book.shown("B7"), "1039");
    let package = book.save();
    let number = r#"<n v="1000"/>"#;
    assert_contains(&part_text(&package, RECORDS), &["<r>", number], &["x:"]);
    let cache = part_text(&package, CACHE);
    assert_contains(
        &cache,
        &["<x:cacheField ", r#"<x:s v="Fig"/>"#],
        &["<s ", "<cacheField "],
    );
}
