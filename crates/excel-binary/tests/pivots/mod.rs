//! A pivot table and its cache in the binary format, record by record.

use super::{assert_has, part};
use crate::sample::{Records, numbers, sample, text, words};
use excel_binary::{Converted, convert};
use office_opc::{OpcPackage, OpcPart};

const NONE: u32 = u32::MAX;

/// Yes or no answers, by the numbers of those that are yes.
fn bits(set: &[usize], size: usize) -> Vec<u8> {
    let mut bytes = vec![0; size];
    for bit in set {
        bytes[bit / 8] |= 1 << (bit % 8);
    }
    bytes
}

/// Adds a record and one without data after it.
fn single(records: &mut Records, [kind, end]: [u16; 2], data: &[&[u8]]) {
    records.add(kind, data).add(end, &[]);
}

fn formula(tokens: &[u8]) -> Vec<u8> {
    let size = numbers(&[u32::try_from(tokens.len()).unwrap()]);
    [&size, tokens, &numbers(&[0])].concat()
}

/// The start of a field of the cache.
fn cache_field(flags: u16, format: u32, name: &str, rest: &[u8]) -> Vec<u8> {
    let start = [words(&[flags]), numbers(&[format]), words(&[0])].concat();
    [&start, &numbers(&[0, 0, 0]), &text(name)[..], rest].concat()
}

/// The fields `Item`, `Price`, `Day`, and `Double`, which is calculated.
fn cache(source: u32) -> Vec<u8> {
    let mut records = Records::default();
    let start = [&[6, 3, 6, 0x11][..], &numbers(&[NONE])].concat();
    let date = 45_000.5_f64.to_le_bytes();
    let rest = [&[3][..], &numbers(&[2]), &text("Somebody"), &text("rId1")].concat();
    records.add(179, &[&start, &date, &rest]);
    records.add(185, &[&numbers(&[source, 0])]);
    let sheet = [&[0, 0, 2][..], &text("Data")].concat();
    single(&mut records, [187, 188], &[&sheet, &numbers(&[0, 2, 0, 2])]);
    records.add(186, &[]);
    records.add(181, &[&numbers(&[4])]);

    records.add(183, &[&cache_field(4, 0, "Item", &[])]);
    records.add(189, &[&words(&[0x000B]), &numbers(&[4])]);
    records.add(24, &[&text("Pen")]);
    // An item that is no longer there, with another caption.
    records.add(31, &[&text("Ink"), &words(&[0x0005]), &text("Old ink")]);
    let run = [text("Cap"), text("Nib")].concat();
    records
        .add(191, &[&words(&[2]), &numbers(&[2]), &run])
        .add(192, &[]);
    records.add(190, &[]).add(184, &[]);

    records.add(183, &[&cache_field(4, 164, "Price", &[])]);
    let limits = [1.5_f64, 4.0].map(f64::to_le_bytes).concat();
    records.add(189, &[&words(&[0x0142]), &numbers(&[0]), &limits]);
    records.add(190, &[]).add(184, &[]);

    records.add(183, &[&cache_field(4, 14, "Day", &[])]);
    let limits = [45_000_f64, 45_002.0].map(f64::to_le_bytes).concat();
    records.add(189, &[&words(&[0x0104]), &numbers(&[0]), &limits]);
    records.add(190, &[]).add(184, &[]);

    // `Price*2+Item[Pen]`
    let place = |number: u32| [&[0x18, 0x1D][..], &numbers(&[number])].concat();
    let doubled = [&place(0)[..], &[0x1E, 2, 0, 0x05]].concat();
    let tokens = [doubled, place(1), vec![0x03]].concat();
    records.add(183, &[&cache_field(0x0100, 0, "Double", &formula(&tokens))]);
    records.add(253, &[&numbers(&[2])]);
    single(&mut records, [255, 256], &[&numbers(&[1]), &[0, 0]]);
    records.add(255, &[&numbers(&[NONE]), &[0, 0]]);
    records.add(257, &[&numbers(&[1])]);
    single(&mut records, [259, 260], &[&[0], &numbers(&[0, 0])]);
    records
        .add(258, &[])
        .add(256, &[])
        .add(254, &[])
        .add(184, &[]);
    records.add(182, &[]);
    // What a later version added.
    records.add(35, &[&numbers(&[1])]);
    records.add(1066, &[&[0, 0, 0, 0, 0], &numbers(&[7]), &[0; 4]]);
    records.add(1067, &[]).add(36, &[]);
    records.add(180, &[]);
    records.into_bytes()
}

fn cache_records() -> Vec<u8> {
    let mut records = Records::default();
    records.add(193, &[&numbers(&[2])]);
    let day = [&words(&[2023, 3])[..], &[15, 12, 30, 0]].concat();
    records.add(33, &[&numbers(&[0]), &1.5_f64.to_le_bytes(), &day]);
    records.add(34, &[]);
    records.add(26, &[&numbers(&[2])]);
    records.add(20, &[]);
    records.add(23, &[&[0x2A]]);
    records.add(194, &[]);
    records.into_bytes()
}

/// Items: their kind, how they are shown, and their place in the cache.
fn table_field(records: &mut Records, axis: u8, flags: &[usize], items: &[(u8, u16, u32)]) {
    let own = if items.is_empty() { 0 } else { 1 };
    // It is compact.
    let start = [&[axis, own, 0, 0x10][..], &numbers(&[0])].concat();
    let end = numbers(&[10, NONE]);
    records.add(285, &[&start, &bits(flags, 4), &end]);
    if !items.is_empty() {
        let count = u32::try_from(items.len()).unwrap();
        records.add(283, &[&numbers(&[count])]);
        for (kind, flags, place) in items {
            let item = [&[*kind][..], &words(&[*flags]), &numbers(&[*place])].concat();
            single(records, [282, 281], &[&item]);
        }
        records.add(284, &[]);
    }
}

/// The lines of an axis with one field: their kind and their item.
fn lines(records: &mut Records, [start, end]: [u16; 2], list: &[(u16, u32)]) {
    let count = u32::try_from(list.len()).unwrap();
    records.add(start, &[&numbers(&[count])]);
    for (kind, item) in list {
        records.add(297, &[&words(&[0, *kind]), &numbers(&[1, 0])]);
        single(records, [388, 389], &[&numbers(&[*item])]);
        records.add(298, &[]);
    }
    records.add(end, &[]);
}

/// An area: the headings of one item.
fn area(records: &mut Records, item: u32) {
    // Of the usual kind, only headings, and not in outline form.
    let rule = [&numbers(&[NONE])[..], &[1, 2, 0, 0]].concat();
    records.add(247, &[&rule]);
    records.add(249, &[&numbers(&[1])]);
    records.add(251, &[&numbers(&[0, 1]), &words(&[0])]);
    single(records, [382, 383], &[&numbers(&[item])]);
    records.add(252, &[]).add(250, &[]).add(248, &[]);
}

fn table() -> Vec<u8> {
    let mut records = Records::default();
    // What goes without saying, and no texts for errors and empty cells.
    let usual = [
        0, 6, 14, 28, 29, 30, 31, 34, 37, 38, 56, 57, 58, 59, 60, 62, 63,
    ];
    let flags = bits(&[&usual[..], &[16, 43, 53, 66]].concat(), 11);
    let versions = [2, 0, 6, 3];
    let cache = [&numbers(&[NONE])[..], &words(&[0, 0]), &numbers(&[0, 9])].concat();
    let texts = [text("Sales"), text("Values"), text("Things")].concat();
    records.add(280, &[&[6], &flags, &versions, &cache, &texts]);
    let place = [2, 5, 3, 4, 2, 3, 4, 0, 0];
    single(&mut records, [314, 313], &[&numbers(&place)]);
    records.add(287, &[&numbers(&[4])]);
    let usual = [0, 1, 2, 3, 4, 6, 8, 15, 18];
    // Sorted from the largest, by the second item of the values.
    let sorted = [&usual[..], &[12, 13]].concat();
    table_field(
        &mut records,
        1,
        &sorted,
        &[(0, 0, 0), (0, 0x0B, 1), (0, 0, 2), (1, 0, NONE)],
    );
    records.add(459, &[]);
    area(&mut records, 0);
    records.add(460, &[]).add(286, &[]);
    for axis in [8, 0, 0] {
        table_field(&mut records, axis, &usual, &[]);
        records.add(286, &[]);
    }
    records.add(288, &[]);
    single(&mut records, [309, 310], &[&numbers(&[1, 0])]);
    lines(&mut records, [299, 300], &[(0, 2), (0, 0), (13, 0)]);
    lines(&mut records, [301, 302], &[(0, 0)]);
    records.add(295, &[&numbers(&[1])]);
    let sum = [
        &numbers(&[1, 0, 0, 0, 0, 164])[..],
        &[1],
        &text("Sum of Price"),
    ]
    .concat();
    records.add(293, &[&sum]);
    // As a part of the row above.
    records.add(35, &[&numbers(&[1])]);
    records.add(1044, &[&numbers(&[0, 9])]).add(36, &[]);
    records.add(294, &[]).add(296, &[]);
    records.add(305, &[&numbers(&[1])]);
    records.add(303, &[&words(&[1]), &numbers(&[0])]);
    area(&mut records, 2);
    records.add(304, &[]).add(306, &[]);
    records.add(560, &[&numbers(&[1])]);
    records.add(558, &[&numbers(&[1, 1, 3])]);
    area(&mut records, 0);
    records.add(559, &[]).add(561, &[]);
    records.add(513, &[&words(&[0x32]), &text("PivotStyleMedium9")]);
    // Items that begin with P.
    records.add(599, &[&numbers(&[1])]);
    let numbers_of_filter = numbers(&[0, NONE, 6, 0, 1, NONE, NONE]);
    records.add(601, &[&numbers_of_filter, &words(&[4]), &text("P")]);
    records.add(161, &[&numbers(&[0, 0, 0, 0])]);
    records.add(163, &[&numbers(&[0]), &words(&[0])]);
    records.add(172, &[&numbers(&[1])]);
    records.add(174, &[&[6, 2], &[0; 8], &text("P*")]);
    records.add(173, &[]).add(164, &[]).add(162, &[]);
    records.add(602, &[]).add(600, &[]);
    records.add(315, &[]);
    records.into_bytes()
}

/// The sample with a pivot table in its second sheet.
fn package(definition: Vec<u8>, records: Vec<u8>, table: Vec<u8>) -> OpcPackage {
    const ROOT: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let relationship = |id: u32, kind: &str, target: &str| {
        format!(r#"<Relationship Id="rId{id}" Type="{ROOT}/{kind}" Target="{target}"/>"#)
    };
    let list = |inside: &str| {
        let start = "http://schemas.openxmlformats.org/package/2006/relationships";
        format!(r#"<Relationships xmlns="{start}">{inside}</Relationships>"#).into_bytes()
    };
    let cache = "pivotCache/pivotCacheDefinition1.bin";
    let added = [
        (
            "xl/pivotCache/pivotCacheDefinition1.bin",
            "pivotCacheDefinition",
            definition,
        ),
        (
            "xl/pivotCache/pivotCacheRecords1.bin",
            "pivotCacheRecords",
            records,
        ),
        ("xl/pivotTables/pivotTable1.bin", "pivotTable", table),
    ];
    let mut parts = sample().parts().to_vec();
    let mut types = String::new();
    let mut add = |name: &str, content_type: &str, bytes| {
        parts.push(OpcPart {
            name: name.to_string(),
            content_type: Some(content_type.to_string()),
            compression: Default::default(),
            bytes,
        });
    };
    for (name, kind, bytes) in added {
        let kind = format!("application/vnd.ms-excel.{kind}");
        types += &format!(r#"<Override PartName="/{name}" ContentType="{kind}"/>"#);
        add(name, &kind, bytes.into());
    }
    for (name, inside) in [
        (
            "xl/worksheets/_rels/sheet2.bin.rels",
            relationship(1, "pivotTable", "../pivotTables/pivotTable1.bin"),
        ),
        (
            "xl/pivotTables/_rels/pivotTable1.bin.rels",
            relationship(1, "pivotCacheDefinition", &format!("../{cache}")),
        ),
        (
            "xl/pivotCache/_rels/pivotCacheDefinition1.bin.rels",
            relationship(1, "pivotCacheRecords", "pivotCacheRecords1.bin"),
        ),
    ] {
        let kind = "application/vnd.openxmlformats-package.relationships+xml";
        add(name, kind, list(&inside).into());
    }
    let mut insert = |name: &str, end: &[u8], inside: &[u8]| {
        let mut parts = parts.iter_mut();
        let bytes = &mut parts.find(|part| part.name == name).unwrap().bytes;
        let place = bytes.len() - end.len();
        assert_eq!(&bytes[place..], end);
        bytes.splice(place..place, inside.iter().copied());
    };
    insert("[Content_Types].xml", b"</Types>", types.as_bytes());
    let link = relationship(9, "pivotCacheDefinition", cache);
    let rels = "xl/_rels/workbook.bin.rels";
    insert(rels, b"</Relationships>", link.as_bytes());
    // The last record of the workbook says that it ends.
    let mut listed = Records::default();
    listed.add(384, &[&numbers(&[1])]);
    single(&mut listed, [386, 387], &[&numbers(&[9]), &text("rId9")]);
    listed.add(385, &[]);
    insert("xl/workbook.bin", &[0x84, 0x01, 0], &listed.into_bytes());
    OpcPackage::try_new(parts).unwrap()
}

fn converted(definition: Vec<u8>, table: Vec<u8>) -> Converted {
    convert(&package(definition, cache_records(), table)).unwrap()
}

const CACHE: &str = "xl/pivotCache/pivotCacheDefinition1.xml";
const RECORDS: &str = "xl/pivotCache/pivotCacheRecords1.xml";
const TABLE: &str = "xl/pivotTables/pivotTable1.xml";

#[test]
fn a_cache_has_its_fields_and_records() {
    let converted = converted(cache(0), table());
    assert_eq!(converted.left_out, Vec::<String>::new());
    let xml = part(&converted, "xl/workbook.xml");
    assert_has(&xml, r#"<pivotCache cacheId="9" r:id="rId9"/>"#);
    let xml = part(&converted, CACHE);
    for piece in [
        r#"refreshedBy="Somebody" refreshedDate="45000.5" createdVersion="6""#,
        r#"<worksheetSource ref="A1:C3" sheet="Data"/>"#,
        r#"<s v="Pen"/><s v="Ink" u="1" c="Old ink"/><s v="Cap"/><s v="Nib"/></sharedItems>"#,
        r#"containsNumber="1" minValue="1.5" maxValue="4"/>"#,
        r#"containsDate="1" containsString="0" minDate="2023-03-15T00:00:00""#,
        r#"formula="Price*2+Item[Pen]" databaseField="0"/>"#,
        r#"<x14:pivotCacheDefinition pivotCacheId="7"/>"#,
    ] {
        assert_has(&xml, piece);
    }
    let xml = part(&converted, RECORDS);
    for piece in [
        r#"count="2"><r><x v="0"/><n v="1.5"/><d v="2023-03-15T12:30:00"/></r>"#,
        r##"<r><x v="2"/><m/><e v="#N/A"/></r></pivotCacheRecords>"##,
    ] {
        assert_has(&xml, piece);
    }
}

#[test]
fn a_table_has_its_fields_lines_formats_and_filters() {
    let xml = part(&converted(cache(0), table()), TABLE);
    for piece in [
        r#"name="Sales" cacheId="9""#,
        r#"dataCaption="Values" rowHeaderCaption="Things" updatedVersion="6""#,
        r#"<location ref="D3:E6" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"/>"#,
        r#"<pivotField axis="axisRow" showAll="0" sortType="descending"><items count="4">"#,
        r#"<item x="0"/><item h="1" sd="0" m="1" x="1"/><item x="2"/><item t="default"/>"#,
        r#"<autoSortScope><pivotArea dataOnly="0" labelOnly="1" outline="0" fieldPosition="0">"#,
        r#"<pivotField dataField="1" showAll="0" defaultSubtotal="0"/>"#,
        r#"<rowItems count="3"><i><x v="2"/></i><i><x/></i><i t="grand"><x/></i></rowItems>"#,
        r#"name="Sum of Price" fld="1" baseField="0" baseItem="0" numFmtId="164">"#,
        r#"<x14:dataField pivotShowAs="percentOfParentRow"/>"#,
        r#"<formats count="1"><format dxfId="0"><pivotArea dataOnly="0" labelOnly="1""#,
        r#"<conditionalFormat scope="data" type="all" priority="3"><pivotAreas count="1">"#,
        r#"<filter fld="0" type="captionBeginsWith" id="1" stringValue1="P"><autoFilter"#,
        r#"<customFilter val="P*"/>"#,
    ] {
        assert_has(&xml, piece);
    }
}

#[test]
fn a_table_whose_data_cannot_be_read_is_left_out_and_reported() {
    // A kind of source that there is not, and a table for another cache.
    let mut other = table();
    let place = 3 + 28;
    assert_eq!(other[place], 9);
    other[place] = 8;
    let cells = "xl/worksheets/sheet2.xml";
    let whole = part(&converted(cache(0), table()), cells);
    for (definition, table, has_cache) in [(cache(4), table(), false), (cache(0), other, true)] {
        let converted = converted(definition, table);
        let what = "pivot tables, whose cells stay as they are";
        assert_eq!(converted.left_out, [what]);
        assert!(converted.package.part(TABLE).is_none());
        assert_eq!(converted.package.part(CACHE).is_some(), has_cache);
        assert_eq!(converted.package.part(RECORDS).is_some(), has_cache);
        let xml = part(&converted, "xl/workbook.xml");
        assert_eq!(xml.contains("<pivotCache "), has_cache);
        assert_eq!(part(&converted, cells), whole);
    }
}

#[test]
fn no_cut_or_changed_byte_of_a_pivot_table_makes_the_conversion_panic() {
    let whole = [cache(0), cache_records(), table()];
    for index in 0..whole.len() {
        let bytes = &whole[index];
        let convert = |bytes: Vec<u8>| {
            let mut parts = whole.clone();
            parts[index] = bytes;
            let [definition, records, table] = parts;
            let _ = convert(&package(definition, records, table));
        };
        for position in 0..bytes.len() {
            convert(bytes[..position].to_vec());
            for value in [0x00, 0x7F, 0xFF] {
                let mut changed = bytes.clone();
                changed[position] = value;
                convert(changed);
            }
        }
    }
}
