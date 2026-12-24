//! A pivot table and its cache in a workbook of Excel 97 to 2003, record by record.
//!
//! The cache has the fields `Item`, `Price`, and `Day` of the sheet `Data`. `Day` is grouped by
//! years, `Item2` puts the items into one group, and `Double` is calculated. The table is in the
//! sheet `Two words`: the sum and the share of the prices for each item, and one page for each
//! year.

use super::{assert_has, opened, part};
use crate::old_sample::{OldRecords, OldSample, long, text, words};
use excel_binary::OldWorkbook;
use office_opc::CompoundItem;

/// A text without its length.
fn plain(text: &str) -> Vec<u8> {
    [&[0], text.as_bytes()].concat()
}

fn length(text: &str) -> u16 {
    text.len().try_into().unwrap()
}

/// A record that a later version added: its class, its kind, and its data.
fn add_later(records: &mut OldRecords, class: u8, kind: u8, data: &[&[u8]]) {
    let start = [&words(&[0x0864, 0])[..], &[class, kind]].concat();
    records.add(0x0864, &[&start, &data.concat()]);
}

/// A text of such a record.
fn later_text(content: &str) -> Vec<u8> {
    [words(&[length(content), 0, 0]), text(content)].concat()
}

const EMPTY: [u8; 6] = [0; 6];

/// Cells of a sheet, or of a sheet in another workbook.
fn add_cells(records: &mut OldRecords, rows: [u16; 2], columns: [u8; 2], file: &str) {
    let end = if file.starts_with('\u{2}') {
        &[0][..]
    } else {
        &[]
    };
    let count = words(&[length(file)]);
    records.add(0x51, &[&words(&rows), &columns, &count, &plain(file), end]);
}

/// How the workbook lists the cache whose data stand in the first stream.
fn listed(kind: u16, source: &OldRecords) -> OldRecords {
    let mut records = OldRecords::default();
    records.add(0xD5, &[&words(&[1])]);
    records.add(0xE3, &[&words(&[kind])]);
    records.0.extend(&source.0);
    add_later(&mut records, 3, 0, &[&words(&[1, 0, 0])]);
    let date = 42_986.5_f64.to_le_bytes();
    let versions = [&long(u32::MAX)[..], &[4, 0], &date, &[0; 2]].concat();
    add_later(&mut records, 3, 2, &[&EMPTY, &versions]);
    add_later(&mut records, 3, 0x18, &[&[1], &[0; 5]]);
    add_later(&mut records, 3, 0xFF, &[&EMPTY]);
    records
}

fn add_field(records: &mut OldRecords, name: &str, numbers: [u16; 7]) {
    records.add(0xC7, &[&words(&numbers), &text(name)]);
    records.add(0x01BB, &[&words(&[0])]);
}

fn add_day(records: &mut OldRecords, day: u8) {
    records.add(0xCE, &[&words(&[2016, 1]), &[day, 0, 0, 0]]);
}

/// The data of the cache.
fn stream() -> OldRecords {
    let mut records = OldRecords::default();
    let who = "Somebody";
    let numbers = words(&[1, 0x21, 0, 3, 5, 3, 1, length(who)]);
    records.add(0xC6, &[&long(3), &numbers, &plain(who)]);
    let date = 42_986.5_f64.to_le_bytes();
    records.add(0x0122, &[&date, &long(0)]);

    // The items of the first field have groups in the last one.
    add_field(&mut records, "Item", [0x0489, 4, 0, 2, 0, 0, 2]);
    records.add(0xCD, &[&text("Pen")]);
    records.add(0xCD, &[&text("Ink")]);
    add_field(&mut records, "Price", [0x0560, 0, 0, 2, 0, 0, 0]);
    add_field(&mut records, "Day", [0x0911, 0, 0, 3, 3, 0, 2]);
    for group in ["<1/6/2016", "2016", ">1/9/2016"] {
        records.add(0xCD, &[&text(group)]);
    }
    records.add(0xD8, &[&words(&[7 << 2 | 3])]);
    add_day(&mut records, 6);
    add_day(&mut records, 9);
    records.add(0xCC, &[&words(&[1])]);
    add_day(&mut records, 6);
    add_day(&mut records, 8);
    // `Price*2`
    add_field(&mut records, "Double", [0x8000, 0, 0, 0, 0, 0, 0]);
    let tokens = [&[0x18, 0x1D][..], &long(0), &[0x1E, 2, 0, 0x05]].concat();
    records.add(0xF9, &[&words(&[10, 1]), &tokens]);
    records.add(0xF6, &[&words(&[0, 1, u16::MAX, 0])]);
    add_field(&mut records, "Item2", [0, 0, 0, 1, 1, 2, 0]);
    records.add(0xCD, &[&text("Group1")]);
    records.add(0xD9, &[&words(&[0, 0])]);

    // Places among the items, and the values of the other field.
    records.add(0xC8, &[&[0, 0]]);
    records.add(0xC9, &[&1.5_f64.to_le_bytes()]);
    records.add(0xC8, &[&[1, 1]]);
    records.add(0xC9, &[&4_f64.to_le_bytes()]);
    records.add(0xC8, &[&[0, 1]]);
    records.add(0xCF, &[]);
    records.add(0x0A, &[]);
    records
}

/// Items: their kind, how they are shown, their place in the cache, and their name.
type Items<'a> = &'a [(u16, u16, i16, &'a str)];

fn add_table_field(
    records: &mut OldRecords,
    axis: u16,
    items: Items<'_>,
    [flags, more, sort, format]: [u16; 4],
) {
    let count = items.len().try_into().unwrap();
    let subtotals = u16::from(count > 0);
    records.add(
        0xB1,
        &[&words(&[axis, subtotals, subtotals, count, u16::MAX])],
    );
    for (kind, flags, place, name) in items {
        let start = words(&[*kind, *flags, place.cast_unsigned()]);
        if name.is_empty() {
            records.add(0xB2, &[&start, &words(&[u16::MAX])]);
        } else {
            records.add(0xB2, &[&start, &words(&[length(name)]), &plain(name)]);
        }
    }
    let numbers = words(&[flags, more, sort, u16::MAX, format, u16::MAX]);
    records.add(0x0100, &[&numbers, &[0; 8]]);
}

/// A yellow fill.
const YELLOW: [u8; 10] = [0xFF, 0xFF, 0x3B, 0x20, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x06];

/// The records of a table up to those that Excel 2000 added.
fn table() -> OldRecords {
    let mut records = OldRecords::default();
    let place = [10, 14, 0, 2, 11, 12, 1];
    let counts = [0, 0, 2, u16::MAX, 5, 1, 1, 1, 2, 3, 2];
    let rest = words(&[0x020B, 1, 5, 4]);
    let names = [plain("Sales"), plain("Data")].concat();
    records.add(0xB0, &[&words(&place), &words(&counts), &rest, &names]);
    // Fields can go to all axes. The first one is sorted by the second value, from the largest.
    let first = [(0, 0, 0, "Pens"), (0, 0x02, 1, ""), (1, 0, -1, "")];
    add_table_field(&mut records, 1, &first, [0x121E, 0x0AE0, 1, 0]);
    let usual = [0x141E, 0x0A00, u16::MAX, 0];
    add_table_field(&mut records, 8, &[], [0x141E, 0x0A00, u16::MAX, 164]);
    let years = [0, 1, 2].map(|place| (0, 0, place, ""));
    let years = [&years[..], &[(1, 0, -1, "")]].concat();
    add_table_field(&mut records, 4, &years, usual);
    add_table_field(&mut records, 0, &[], [0x343E, 0x0A00, u16::MAX, 0]);
    add_table_field(&mut records, 0, &[], usual);
    records.add(0xB4, &[&words(&[0])]);
    records.add(0xB4, &[&words(&[0xFFFE])]);
    records.add(0xB6, &[&words(&[2, 1, 1])]);
    for (numbers, name) in [
        ([1, 0, 0, 0, 0, 164], "Sum of Price"),
        // As a part of the item before.
        ([1, 0, 2, 0, 0x7FFB, 10], "Share"),
    ] {
        records.add(
            0xC5,
            &[&words(&numbers), &words(&[length(name)]), &plain(name)],
        );
    }
    let rows = [[0, 0, 1, 0, 1], [0, 0, 1, 0, 0], [0, 13, 1, 0x0800, 0x5555]];
    records.add(0xB5, &[&words(&rows.concat())]);
    let columns = [[0, 0, 1, 0x1000, 0], [0, 0, 1, 0x1002, 1]];
    records.add(0xB5, &[&words(&columns.concat())]);
    let none = u16::MAX;
    let start = words(&[1, 1, none, none, 1, 1, 1]);
    let flags = words(&[0x0200, 0x0067, none, none, none]);
    records.add(0xF1, &[&start, &flags, &plain("?")]);
    // The selection is no use later.
    records.add(0xF7, &[&[0; 26]]);
    records.add(0xF0, &[&[0, 0xFF], &words(&[0x0030, 0, 0])]);
    // The caption of the second item is yellow.
    records.add(0xFB, &[&words(&[0xFFF1, 10])]);
    records.add(0xF0, &[&[0, 0xFF], &words(&[0x0410, 0, 1])]);
    records.add(0xF2, &[&words(&[0x0001, 0x0400, 1, 1])]);
    records.add(0xF5, &[&words(&[1])]);
    records.add(0xF4, &[&YELLOW]);
    records
}

/// What Excel 2000 and later versions added to the table.
fn additions() -> OldRecords {
    let mut records = OldRecords::default();
    let tag = [&words(&[0x0802, 0, 1, 1, 0, 0])[..], &[4, 1, 0x10, 0]].concat();
    records.add(0x0802, &[&tag, &text("Sales"), &[1, 0]]);
    let start = words(&[0x0810, 0, 0, 0, 0x22, 0, 1]);
    records.add(0x0810, &[&start, &text("All")]);
    add_later(&mut records, 0, 0, &[&later_text("Sales")]);
    add_later(&mut records, 0, 2, &[&[3, 0x41, 0, 0, 0, 0]]);
    // Compact, with captions, and three characters for each level.
    add_later(&mut records, 0, 0x19, &[&long(0x0300_001F), &[0; 2]]);
    add_later(&mut records, 0x17, 0, &[&later_text("Item")]);
    add_later(&mut records, 0x17, 0x19, &[&long(0x28), &[0; 2]]);
    let wide = |text: &str| words(&text.encode_utf16().collect::<Vec<_>>());
    let style = "PivotStyleLight16";
    let flags = words(&[0x33, length(style)]);
    add_later(&mut records, 0, 0x1E, &[&EMPTY, &flags, &wide(style)]);
    add_later(&mut records, 0, 0x21, &[&later_text("Things")]);
    add_later(&mut records, 0, 0xFF, &[&EMPTY]);
    records
}

/// How a field is sorted by the values of one item of another field.
fn sort() -> OldRecords {
    let mut records = OldRecords::default();
    add_later(&mut records, 0x17, 0, &[&later_text("Item")]);
    add_later(&mut records, 0x12, 0, &[&EMPTY]);
    add_later(&mut records, 0x0C, 0, &[&EMPTY]);
    let rule = [&long(0x10)[..], &words(&[2]), &[0; 4], &long(2)].concat();
    let rule = [&rule[..], &long(0), &long(u32::MAX)].concat();
    add_later(&mut records, 0x0C, 0x13, &[&EMPTY, &rule]);
    for (field, item) in [(u32::MAX - 1, 1), (2, 1)] {
        add_later(&mut records, 0x0D, 0, &[&EMPTY]);
        let filter = [&words(&[0, 1])[..], &long(0), &long(field), &long(1)].concat();
        add_later(&mut records, 0x0D, 0x14, &[&EMPTY, &filter]);
        add_later(&mut records, 0x0D, 0x15, &[&EMPTY, &words(&[item])]);
        add_later(&mut records, 0x0D, 0xFF, &[&EMPTY]);
    }
    add_later(&mut records, 0x0C, 0xFF, &[&EMPTY]);
    add_later(&mut records, 0x12, 0xFF, &[&EMPTY]);
    add_later(&mut records, 0x17, 0xFF, &[&EMPTY]);
    records
}

/// Adds records before the end of the second sheet.
fn add_to_sheet(sample: &mut OldSample, records: &[OldRecords]) {
    let sheet = &mut sample.sheets[1].0;
    let end = sheet.split_off(sheet.len() - 4);
    for part in records {
        sheet.extend(&part.0);
    }
    sheet.extend(end);
}

/// The workbook with the table and its cache, whose data come from some source.
fn from(kind: u16, source: &OldRecords, tables: &[OldRecords]) -> OldSample {
    let mut sample = OldSample::default();
    sample.globals.0.extend(listed(kind, source).0);
    add_to_sheet(&mut sample, tables);
    let streams = [("0001".to_string(), CompoundItem::Stream(stream().0))];
    let storage = CompoundItem::Storage(streams.to_vec().into());
    sample.companions.push(("_SX_DB_CUR".to_string(), storage));
    sample
}

fn workbook(tables: &[OldRecords]) -> OldSample {
    let mut source = OldRecords::default();
    add_cells(&mut source, [0, 3], [0, 2], "\u{2}Data");
    from(1, &source, tables)
}

const CACHE: &str = "xl/pivotCache/pivotCacheDefinition1.xml";
const RECORDS: &str = "xl/pivotCache/pivotCacheRecords1.xml";
const TABLE: &str = "xl/pivotTables/pivotTable1.xml";
const LEFT_OUT: &str = "pivot tables, whose cells stay as they are";

#[test]
fn a_cache_has_its_fields_and_records() {
    let converted = opened(&workbook(&[table(), additions()]).file());
    assert_eq!(converted.left_out, Vec::<String>::new());
    let xml = part(&converted, "xl/workbook.xml");
    assert_has(&xml, r#"<pivotCaches><pivotCache cacheId="1" r:id="#);
    let xml = part(&converted, CACHE);
    for piece in [
        r#"refreshedBy="Somebody" refreshedDate="42986.5""#,
        r#"<worksheetSource ref="A1:C4" sheet="Data"/>"#,
        r#"<s v="Pen"/><s v="Ink"/></sharedItems><fieldGroup par="4"/></cacheField>"#,
        r#"containsBlank="1" containsNumber="1" minValue="1.5" maxValue="4"/>"#,
        // The groups of days, and the days themselves.
        r#"minDate="2016-01-06T00:00:00" maxDate="2016-01-09T00:00:00" count="2">"#,
        r#"<fieldGroup base="2"><rangePr groupBy="years" startDate="2016-01-06T00:00:00""#,
        r#"<groupItems count="3"><s v="&lt;1/6/2016"/><s v="2016"/>"#,
        r#"<cacheField name="Double" numFmtId="0" formula="Price*2" databaseField="0"/>"#,
        r#"<fieldGroup base="0"><discretePr count="2"><x v="0"/><x v="0"/></discretePr>"#,
    ] {
        assert_has(&xml, piece);
    }
    let xml = part(&converted, RECORDS);
    for piece in [
        r#"count="3"><r><x v="0"/><n v="1.5"/><x v="0"/></r>"#,
        r#"<r><x v="0"/><m/><x v="1"/></r></pivotCacheRecords>"#,
    ] {
        assert_has(&xml, piece);
    }
}

#[test]
fn a_table_has_its_fields_lines_and_formats() {
    let converted = opened(&workbook(&[table(), additions()]).file());
    let xml = part(&converted, TABLE);
    for piece in [
        r#"name="Sales" cacheId="1""#,
        r#"grandTotalCaption="All" errorCaption="?" rowHeaderCaption="Things""#,
        r#"outline="1" outlineData="1" indent="3">"#,
        r#"<location ref="A11:C15" firstHeaderRow="1" firstDataRow="2" firstDataCol="1" "#,
        r#"<pivotField axis="axisRow" showAll="0" insertBlankRow="1" sortType="descending">"#,
        r#"<item n="Pens" x="0"/><item sd="0" x="1"/><item t="default"/></items>"#,
        // The second of the values, by which the field is sorted.
        r#"<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references count="1"><reference field="4294967294" count="1" selected="0"><x v="1"/>"#,
        r#"<pivotField dataField="1" numFmtId="164" compact="0" outline="0""#,
        r#"<pivotField axis="axisPage" compact="0""#,
        r#"<rowFields count="1"><field x="0"/></rowFields>"#,
        r#"<i><x v="1"/></i><i><x/></i><i t="grand"><x/></i></rowItems>"#,
        r#"<field x="-2"/></colFields>"#,
        r#"<i><x/></i><i i="1"><x v="1"/></i></colItems>"#,
        r#"<pageField fld="2" item="1" hier="0"/>"#,
        r#"<dataField name="Sum of Price" fld="1" baseField="0" baseItem="0" numFmtId="164"/>"#,
        r#"<dataField name="Share" fld="1" showDataAs="percent" baseField="0" baseItem="1048828" numFmtId="10"/>"#,
        r#"<formats count="1"><format dxfId="0"><pivotArea dataOnly="0" labelOnly="1""#,
        r#"<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1""#,
    ] {
        assert_has(&xml, piece);
    }
}

#[test]
fn a_field_is_sorted_by_the_values_of_an_item() {
    let converted = opened(&workbook(&[table(), sort()]).file());
    assert_eq!(converted.left_out, Vec::<String>::new());
    let xml = part(&converted, TABLE);
    let first = r#"<references count="2"><reference field="4294967294" count="1" selected="0"><x v="1"/></reference>"#;
    let second =
        r#"<reference field="2" count="1" selected="0"><x v="1"/></reference></references>"#;
    assert_has(&xml, &[first, second].concat());
}

#[test]
fn a_cache_names_where_its_data_come_from() {
    let source = |kind: u16, add: fn(&mut OldRecords)| {
        let mut source = OldRecords::default();
        add(&mut source);
        let converted = opened(&from(kind, &source, &[table()]).file());
        assert_eq!(converted.left_out, Vec::<String>::new());
        let rels = part(
            &converted,
            "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels",
        );
        (part(&converted, CACHE), rels)
    };
    // A name that became a cell has another one now.
    let (xml, _) = source(1, |records| {
        records.add(0x52, &[&text("TAX2010"), &[0; 2]]);
    });
    assert_has(&xml, r#"<worksheetSource name="_TAX2010"/>"#);
    let (xml, _) = source(1, |records| {
        let sheet = "\u{2}Two words";
        let place = [&words(&[length(sheet)])[..], &plain(sheet), &[0]].concat();
        records.add(0x01B5, &[&[13, 0, 0, 0], &place]);
    });
    let piece = r#"<worksheetSource name="_xlnm._FilterDatabase" sheet="Two words"/>"#;
    assert_has(&xml, piece);
    let (xml, rels) = source(1, |records| {
        add_cells(records, [0, 9], [0, 2], "\u{1}[Prices.xls]All");
    });
    assert_has(&xml, r#"<worksheetSource ref="A1:C10" sheet="All" r:id="#);
    assert_has(&rels, r#"Target="Prices.xls" TargetMode="External""#);
    let (xml, _) = source(4, |records| {
        records.add(0xD0, &[&words(&[2, 2, 1])]);
        add_cells(records, [0, 3], [0, 1], "\u{2}Data");
        // All rows of the columns, as Excel 95 had them.
        add_cells(records, [0, 0x3FFF], [3, 4], "\u{2}Data");
        records
            .add(0xD2, &[&words(&[0])])
            .add(0xD2, &[&words(&[1])]);
        records.add(0xD1, &[&words(&[2])]);
        records.add(0xCD, &[&text("North")]);
        records.add(0xCD, &[&text("South")]);
    });
    for piece in [
        r#"<cacheSource type="consolidation"><consolidation autoPage="0"><pages count="1">"#,
        r#"<pageItem name="North"/><pageItem name="South"/></page></pages>"#,
        r#"<rangeSet i1="0" ref="A1:B4" sheet="Data"/>"#,
        r#"<rangeSet i1="1" ref="D1:E1048576" sheet="Data"/>"#,
    ] {
        assert_has(&xml, piece);
    }
}

#[test]
fn a_table_without_its_data_is_left_out_and_reported() {
    let whole = workbook(&[table(), additions()]);
    let mut without_data = workbook(&[table(), additions()]);
    without_data.companions.clear();
    // The data of a database.
    let elsewhere = from(2, &OldRecords::default(), &[table(), additions()]);
    // A field is missing.
    let mut damaged = table();
    let mut starts = damaged.0.windows(4);
    let field = starts.position(|start| start == [0xB1, 0, 10, 0]);
    damaged.0[field.unwrap()] = 0xB2;
    let damaged = workbook(&[damaged]);
    let cells = part(&opened(&whole.file()), "xl/worksheets/sheet2.xml");
    for (sample, has_cache) in [(without_data, false), (elsewhere, false), (damaged, true)] {
        let converted = opened(&sample.file());
        assert_eq!(converted.left_out, [LEFT_OUT]);
        assert!(converted.package.part(TABLE).is_none());
        assert_eq!(converted.package.part(CACHE).is_some(), has_cache);
        let xml = part(&converted, "xl/workbook.xml");
        assert_eq!(xml.contains("<pivotCache "), has_cache);
        assert_eq!(part(&converted, "xl/worksheets/sheet2.xml"), cells);
    }
}

#[test]
fn an_encrypted_workbook_has_encrypted_caches() {
    let sample = workbook(&[table(), additions()]);
    let mut workbook = OldWorkbook::read(&sample.encrypted_file("Sesame!"))
        .unwrap()
        .unwrap();
    assert!(workbook.decrypt("Sesame!").unwrap());
    let converted = workbook.convert().unwrap();
    assert_eq!(converted.left_out, Vec::<String>::new());
    let plain = opened(&sample.file());
    assert_eq!(part(&converted, RECORDS), part(&plain, RECORDS));
}

#[test]
fn no_cut_or_changed_byte_of_a_pivot_table_makes_the_conversion_panic() {
    let convert = |sample: &OldSample| {
        if let Ok(Some(workbook)) = OldWorkbook::read(&sample.file()) {
            let _ = workbook.convert();
        }
    };
    let changed = |records: &OldRecords, change: &mut dyn FnMut(OldRecords)| {
        let bytes = &records.0;
        for position in 0..bytes.len() {
            if position % 5 == 0 {
                change(OldRecords(bytes[..position].to_vec()));
            }
            for value in [0x7F, 0xFF] {
                let mut bytes = bytes.clone();
                bytes[position] = value;
                change(OldRecords(bytes));
            }
        }
    };
    let whole = [table(), additions(), sort()];
    for index in 0..whole.len() {
        changed(&whole[index], &mut |records| {
            let mut tables = whole.clone();
            tables[index] = records;
            convert(&workbook(&tables));
        });
    }
    changed(&stream(), &mut |records| {
        let mut sample = workbook(&whole);
        let streams = [("0001".to_string(), CompoundItem::Stream(records.0))];
        sample.companions[0].1 = CompoundItem::Storage(streams.to_vec().into());
        convert(&sample);
    });
}
