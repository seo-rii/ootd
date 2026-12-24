//! Workbooks in the binary format, put together from records.

mod pivots;
mod sample;

use excel_binary::{Converted, convert, is_binary_workbook};
use office_opc::{OpcPackage, OpcPart};
use sample::{Records, numbers, sample, sample_with, text, words};

fn part(converted: &Converted, name: &str) -> String {
    let part = converted.package.part(name);
    let part = part.unwrap_or_else(|| panic!("{name} is missing"));
    String::from_utf8(part.bytes.to_vec()).unwrap()
}

#[track_caller]
fn assert_has(xml: &str, piece: &str) {
    assert!(xml.contains(piece), "{piece} is not in {xml}");
}

#[test]
fn binary_workbooks_become_packages_of_the_xml_format() {
    let package = sample();
    assert!(is_binary_workbook(&package));
    let converted = convert(&package).unwrap();
    assert_eq!(converted.left_out, Vec::<String>::new());
    assert!(!is_binary_workbook(&converted.package));

    // No part keeps the name of a binary one, and the package can be written and read.
    let bytes = converted.package.to_bytes().unwrap();
    let package = OpcPackage::from_bytes(&bytes).unwrap();
    let names = package.parts().iter().map(|part| part.name.as_str());
    assert_eq!(names.filter(|name| name.ends_with(".bin")).count(), 0);
    let workbook = package.part("xl/workbook.xml").unwrap();
    assert_eq!(
        workbook.content_type.as_deref(),
        Some("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")
    );
}

#[test]
fn the_workbook_has_its_sheets_names_and_settings() {
    let converted = convert(&sample()).unwrap();
    let xml = part(&converted, "xl/workbook.xml");
    assert_has(&xml, r#"<sheet name="Data" sheetId="1" r:id="rId1"/>"#);
    assert_has(
        &xml,
        r#"<sheet name="Two words" sheetId="2" state="hidden" r:id="rId2"/>"#,
    );
    assert_has(
        &xml,
        r#"<definedName name="Total" comment="All prices">Data!$B$5</definedName>"#,
    );
    assert_has(
        &xml,
        r#"<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$C$5</definedName>"#,
    );
    assert_has(&xml, r#"codeName="ThisWorkbook""#);
    assert_has(&xml, r#"calcId="191029""#);
}

#[test]
fn sheets_without_a_number_get_the_next_free_one() {
    let mut records = Records::default();
    records.add(131, &[]);
    records.add(143, &[]);
    for (number, name) in [(0, "First"), (1, "Second"), (1, "Third"), (3, "Fourth")] {
        records.add(156, &[&numbers(&[0, number]), &text("rId1"), &text(name)]);
    }
    records.add(144, &[]);
    records.add(132, &[]);
    let workbook = records.into_bytes();
    let converted = convert(&sample_with(&[("xl/workbook.bin", workbook)])).unwrap();
    let xml = part(&converted, "xl/workbook.xml");
    for sheet in [
        r#"name="First" sheetId="2""#,
        r#"name="Second" sheetId="1""#,
        r#"name="Third" sheetId="4""#,
        r#"name="Fourth" sheetId="3""#,
    ] {
        assert_has(&xml, sheet);
    }
}

#[test]
fn a_workbook_may_have_empty_settings() {
    let mut records = Records::default();
    records.add(131, &[]);
    records.add(153, &[]);
    records.add(143, &[]);
    records.add(156, &[&numbers(&[0, 1]), &text("rId1"), &text("Data")]);
    records.add(144, &[]);
    records.add(132, &[]);
    let workbook = records.into_bytes();
    let converted = convert(&sample_with(&[("xl/workbook.bin", workbook)])).unwrap();
    assert_has(&part(&converted, "xl/workbook.xml"), r#"name="Data""#);
    let left_out = &converted.left_out;
    assert!(
        left_out.iter().any(|what| what.contains("settings")),
        "{left_out:?}"
    );
}

#[test]
fn cells_have_their_values_formulas_and_formats() {
    let converted = convert(&sample()).unwrap();
    let xml = part(&converted, "xl/worksheets/sheet1.xml");
    assert_has(&xml, r#"<c r="A1" s="1" t="s"><v>0</v></c>"#);
    assert_has(&xml, r#"<c r="B2" s="2"><v>1.5</v></c>"#);
    assert_has(
        &xml,
        r#"<f t="shared" ref="C2:C3" si="0">B2*1.1</f><v>1.65</v>"#,
    );
    assert_has(
        &xml,
        r#"<c r="C3" s="2"><f t="shared" si="0"/><v>4.4</v></c>"#,
    );
    // A cell with a text of its own gets the next shared one.
    assert_has(&xml, r#"<c r="A3" t="s"><v>4</v></c>"#);
    assert_has(&xml, r#"<c r="B3" s="2"><v>4</v></c>"#);
    assert_has(&xml, r#"<c r="A5" t="b"><v>1</v></c>"#);
    assert_has(&xml, "<f>SUM(B2:B3)</f>");
    assert_has(&xml, "<f>'Two words'!$A$1+Total</f>");
    let texts = part(&converted, "xl/sharedStrings.xml");
    assert_has(&texts, "<si><t>Item</t></si>");
    assert_has(&texts, "<t>P</t></r>");
    assert_has(&texts, "<t>en</t></r></si><si><t>Ink</t></si>");
    let styles = part(&converted, "xl/styles.xml");
    assert_has(
        &styles,
        r#"<numFmt numFmtId="164" formatCode="0.00\ &quot;EUR&quot;"/>"#,
    );
    assert_has(&styles, r#"<bgColor rgb="FFFFFF00"/>"#);
}

#[test]
fn worksheets_have_their_views_rules_links_and_pages() {
    let converted = convert(&sample()).unwrap();
    let xml = part(&converted, "xl/worksheets/sheet1.xml");
    for piece in [
        r#"<tabColor rgb="FFFF0000"/>"#,
        r#"<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>"#,
        r#"<selection pane="bottomLeft" activeCell="B2" sqref="B2"/>"#,
        r#"<col min="1" max="1" width="20" customWidth="1"/>"#,
        r#"<mergeCells count="1"><mergeCell ref="A7:B7"/></mergeCells>"#,
        r#"<conditionalFormatting sqref="B2:B3"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>2</formula></cfRule></conditionalFormatting>"#,
        r#"<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" error="Not for sale" sqref="A2:A3"><formula1>"Pen,Ink"</formula1></dataValidation>"#,
        r#"<hyperlink ref="A5" r:id="rId3" tooltip="To the shop"/>"#,
        r#"<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>"#,
        r#"<pageSetup paperSize="9" orientation="landscape"/>"#,
        r#"<oddHeader>&amp;CPrices</oddHeader>"#,
        r#"<legacyDrawing r:id="rId2"/>"#,
        r#"<tableParts count="1"><tablePart r:id="rId4"/></tableParts>"#,
    ] {
        assert_has(&xml, piece);
    }
}

#[test]
fn tables_and_notes_belong_to_their_worksheet() {
    let converted = convert(&sample()).unwrap();
    let table = part(&converted, "xl/tables/table1.xml");
    assert_has(&table, r#"name="Prices" displayName="Prices" ref="A1:C3""#);
    assert_has(&table, r#"<autoFilter ref="A1:C3"/>"#);
    assert_has(&table, r#"<tableColumn id="3" name="With tax"/>"#);
    let second = part(&converted, "xl/worksheets/sheet2.xml");
    assert_has(&second, "<f>SUM(Prices[Price])</f><v>5.5</v>");
    let notes = part(&converted, "xl/comments1.xml");
    assert_has(&notes, "<author>Somebody</author>");
    assert_has(
        &notes,
        r#"<comment ref="B2" authorId="0"><text><t>Without tax</t></text></comment>"#,
    );
}

/// A sheet with one cell, whose formula has the given tokens.
fn sheet_with_formula(tokens: &[u8]) -> Vec<u8> {
    let mut records = Records::default();
    records.add(129, &[]).add(145, &[]);
    records.add(
        0,
        &[&numbers(&[0, 0]), &words(&[300]), &[0; 3], &numbers(&[0])],
    );
    let size = numbers(&[u32::try_from(tokens.len()).unwrap()]);
    let formula = [&size, tokens, &numbers(&[0])].concat();
    let value = 7_f64.to_le_bytes();
    records.add(9, &[&numbers(&[0, 0]), &value, &words(&[0]), &formula]);
    records.add(146, &[]).add(130, &[]);
    records.into_bytes()
}

#[test]
fn a_formula_that_cannot_be_written_leaves_its_value() {
    let sheet = sheet_with_formula(&[0x02]);
    let converted = convert(&sample_with(&[("xl/worksheets/sheet2.bin", sheet)])).unwrap();
    let xml = part(&converted, "xl/worksheets/sheet2.xml");
    assert_has(&xml, r#"<c r="A1"><v>7</v></c>"#);
    assert_eq!(
        converted.left_out,
        ["the formula of Two words!A1: it has the token 02"]
    );
}

#[test]
fn a_damaged_workbook_or_sheet_is_refused() {
    let whole = sample();
    let package = |name: &str, change: fn(&mut Vec<u8>)| {
        let mut bytes = whole.part(name).unwrap().bytes.clone();
        change(&mut bytes);
        sample_with(&[(name, bytes.to_vec())])
    };
    let cut = |bytes: &mut Vec<u8>| bytes.truncate(bytes.len() / 2 + 1);
    for name in [
        "xl/workbook.bin",
        "xl/worksheets/sheet1.bin",
        "xl/sharedStrings.bin",
    ] {
        let error = convert(&package(name, cut)).unwrap_err();
        assert!(
            error.message.contains("the binary workbook is damaged"),
            "{error:?}"
        );
    }
    let error = convert(&package("xl/workbook.bin", Vec::clear)).unwrap_err();
    assert!(error.message.contains("it has no sheets"), "{error:?}");
}

#[test]
fn a_damaged_table_or_note_is_left_out_and_reported() {
    let mut nothing = Records::default();
    nothing.add(635, &[&text("?")]);
    let nothing = nothing.into_bytes();
    let others = [
        ("xl/tables/table1.bin", nothing.clone()),
        ("xl/comments1.bin", nothing),
    ];
    let converted = convert(&sample_with(&others)).unwrap();
    assert!(converted.package.part("xl/tables/table1.xml").is_none());
    let xml = part(&converted, "xl/worksheets/sheet1.xml");
    assert!(!xml.contains("tablePart"));
    // The formula that names the table has only its value.
    let second = part(&converted, "xl/worksheets/sheet2.xml");
    assert_has(&second, r#"<c r="A1"><v>5.5</v></c>"#);
    assert_eq!(
        converted.left_out,
        [
            "the table xl/tables/table1.bin",
            "the formula of Two words!A1: it refers to a table that does not exist",
            "the part xl/comments1.bin",
        ]
    );
}

#[test]
fn no_cut_or_changed_byte_makes_the_conversion_panic() {
    let whole = sample();
    let names = whole
        .parts()
        .iter()
        .filter(|part| part.name.ends_with(".bin"));
    let names = names.map(|part| part.name.clone()).collect::<Vec<_>>();
    for name in names {
        let bytes = whole.part(&name).unwrap().bytes.clone();
        for position in 0..bytes.len() {
            let _ = convert(&sample_with(&[(&name, bytes[..position].to_vec())]));
            for value in [0x00, 0x7F, 0xFF] {
                let mut changed = bytes.clone();
                changed[position] = value;
                let _ = convert(&sample_with(&[(&name, changed.to_vec())]));
            }
        }
    }
}

#[test]
fn other_packages_are_not_binary_workbooks() {
    let package = OpcPackage::try_new(vec![OpcPart {
        name: "xl/workbook.xml".to_string(),
        content_type: Some("application/xml".to_string()),
        compression: Default::default(),
        bytes: b"<workbook/>".to_vec().into(),
    }]);
    let package = package.unwrap();
    assert!(!is_binary_workbook(&package));
    assert!(convert(&package).is_err());
}
