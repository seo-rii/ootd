//! Workbooks of Excel 97 to 2003, put together from records.

mod old_charts;
mod old_drawings;
mod old_pivots;
mod old_sample;

use excel_binary::{Converted, OldWorkbook};
use office_common::OmErrorCode;
use office_opc::{CompoundFile, CompoundItem, OpcPackage, write_compound_file};
use old_sample::{OldRecords, OldSample, formula, text, words};

fn opened(file: &[u8]) -> Converted {
    let workbook = OldWorkbook::read(file).unwrap().unwrap();
    workbook.convert().unwrap()
}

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
fn old_workbooks_become_packages_of_the_xml_format() {
    let converted = opened(&OldSample::default().file());
    assert_eq!(converted.left_out, Vec::<String>::new());
    let xml = part(&converted, "xl/workbook.xml");
    for piece in [
        r#"<sheet name="Data" sheetId="1" r:id="rId1"/>"#,
        r#"<sheet name="Two words" sheetId="2" state="hidden" r:id="rId2"/>"#,
        r#"<definedName name="Total">Data!$B$5</definedName>"#,
        r#"<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$C$5</definedName>"#,
        r#"<definedName name="_TAX2010">7</definedName>"#,
        r#"codeName="ThisWorkbook""#,
    ] {
        assert_has(&xml, piece);
    }
    let bytes = converted.package.to_bytes().unwrap();
    let package = OpcPackage::from_bytes(&bytes).unwrap();
    let workbook = package.part("xl/workbook.xml").unwrap();
    assert_eq!(
        workbook.content_type.as_deref(),
        Some("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")
    );
}

#[test]
fn cells_have_their_values_formulas_and_formats() {
    let converted = opened(&OldSample::default().file());
    let xml = part(&converted, "xl/worksheets/sheet1.xml");
    for piece in [
        r#"<c r="A1" s="1" t="s"><v>0</v></c>"#,
        r#"<c r="B2" s="2"><v>1.5</v></c>"#,
        r#"<f t="shared" ref="C2:C3" si="0">B2*1.1</f><v>1.65</v>"#,
        r#"<c r="C3" s="2"><f t="shared" si="0"/><v>4.4</v></c>"#,
        r#"<c r="A3" t="s"><v>6</v></c>"#,
        r#"<c r="B3" s="2"><v>4</v></c>"#,
        r#"<c r="A5" t="b"><v>1</v></c>"#,
        "<f>SUM(B2:B3)</f><v>5.5</v>",
        "<f>'Two words'!$A$1+Total</f><v>11</v>",
    ] {
        assert_has(&xml, piece);
    }
    let texts = part(&converted, "xl/sharedStrings.xml");
    assert_has(&texts, "<si><t>With tax</t></si><si><r><rPr><b/>");
    // This text goes on in another record.
    assert_has(&texts, "<t>P</t></r>");
    assert_has(&texts, "<t>en</t></r></si><si><t>Kind</t></si>");
    let styles = part(&converted, "xl/styles.xml");
    for piece in [
        r#"<numFmt numFmtId="164" formatCode="0.00\ &quot;EUR&quot;"/>"#,
        r#"<font><b/><sz val="10"/><color auto="1"/><name val="Arial"/><family val="2"/></font></fonts>"#,
        r#"<fill><patternFill patternType="solid"><fgColor indexed="13"/><bgColor indexed="65"/></patternFill></fill>"#,
        r#"<bottom style="thin"><color indexed="64"/></bottom>"#,
        r#"<xf numFmtId="0" fontId="4" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>"#,
        r#"<cellStyle name="Normal" xfId="0" builtinId="0"/>"#,
        r#"<dxf><fill><patternFill><bgColor indexed="13"/></patternFill></fill></dxf>"#,
    ] {
        assert_has(&styles, piece);
    }
}

#[test]
fn worksheets_have_their_views_rules_links_and_pages() {
    let converted = opened(&OldSample::default().file());
    let xml = part(&converted, "xl/worksheets/sheet1.xml");
    for piece in [
        r#"<sheetPr codeName="Sheet1"><tabColor indexed="10"/></sheetPr>"#,
        r#"<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>"#,
        r#"<selection pane="bottomLeft" activeCell="B2" sqref="B2"/>"#,
        r#"<col min="1" max="1" width="20" customWidth="1"/>"#,
        r#"<mergeCells count="1"><mergeCell ref="A7:B7"/></mergeCells>"#,
        // Excel 2003 showed only the first rule that fits, and what later versions add
        // comes before it.
        r#"<cfRule type="cellIs" dxfId="0" priority="3" stopIfTrue="1" operator="greaterThan"><formula>2</formula></cfRule>"#,
        r#"<cfRule type="dataBar" priority="2"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule>"#,
        r#"<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" error="Not for sale" sqref="A2:A3"><formula1>"Pen,Ink"</formula1></dataValidation>"#,
        r#"<hyperlink ref="A5" r:id="rId1" tooltip="To the shop"/>"#,
        r#"<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>"#,
        r#"<pageSetup paperSize="9" orientation="landscape"/>"#,
        r#"<oddHeader>&amp;CPrices</oddHeader>"#,
        r#"<legacyDrawing r:id="rId3"/>"#,
    ] {
        assert_has(&xml, piece);
    }
    let links = part(&converted, "xl/worksheets/_rels/sheet1.xml.rels");
    assert_has(
        &links,
        r#"Target="https://example.com/shop" TargetMode="External""#,
    );
    let notes = part(&converted, "xl/comments1.xml");
    assert_has(&notes, "<author>Somebody</author>");
    assert_has(&notes, r#"<comment ref="B2" authorId="0">"#);
    assert_has(&notes, "<t>Without tax</t>");
    let boxes = part(&converted, "xl/drawings/vmlDrawing1.vml");
    assert_has(&boxes, "<x:Anchor>2, 16, 0, 5, 4, 16, 3, 10</x:Anchor>");

    let second = part(&converted, "xl/worksheets/sheet2.xml");
    assert_has(&second, "<f>SUM(Data!$B$2:$B$3)</f><v>5.5</v>");
    assert_has(
        &second,
        r#"<autoFilter ref="A3:B5"><filterColumn colId="0"><customFilters><customFilter val="x"/><customFilter val="y*"/></customFilters></filterColumn></autoFilter>"#,
    );
}

/// The second sheet of a workbook where it has other records.
fn with_second_sheet(add: impl FnOnce(&mut OldRecords)) -> Converted {
    let mut sheet = OldRecords::default();
    sheet.add(0x0809, &[&words(&[0x0600, 0x10, 0, 0]), &[0; 8]]);
    add(&mut sheet);
    sheet.add(0x0A, &[]);
    let mut sample = OldSample::default();
    sample.sheets[1] = sheet;
    opened(&sample.file())
}

#[test]
fn a_formula_that_cannot_be_written_leaves_its_value() {
    let converted = with_second_sheet(|sheet| {
        formula(sheet, [0, 0, 15], 7.0, &[0x3F]);
        // The group of this one is not there, and that of the others is only for the first.
        formula(sheet, [1, 0, 15], 8.0, &[0x01, 9, 0, 9, 0]);
        for row in 2..4 {
            formula(sheet, [row, 0, 15], 9.0, &[0x01, 2, 0, 0, 0]);
            if row == 2 {
                let array = [&[0; 6][..], &words(&[3]), &[0x1E, 9, 0]].concat();
                sheet.add(0x0221, &[&words(&[2, 2]), &[0, 0], &array]);
            }
        }
    });
    let xml = part(&converted, "xl/worksheets/sheet2.xml");
    assert_has(&xml, r#"<c r="A1"><v>7</v></c>"#);
    assert_has(&xml, r#"<c r="A2"><v>8</v></c>"#);
    assert_has(&xml, r#"<f t="array" ref="A3">9</f>"#);
    assert_has(&xml, r#"<c r="A4"><v>9</v></c>"#);
    assert_eq!(
        converted.left_out,
        [
            "the formula of Two words!A1: it has the token 3F",
            "the formula of Two words!A2: the formula of its group is missing",
            "the formula of Two words!A4: the formula of its group is for other cells",
        ]
    );
}

#[test]
fn formulas_follow_a_name_that_became_a_cell() {
    let converted = with_second_sheet(|sheet| {
        // The fourth name of the sample, then the first.
        formula(sheet, [0, 0, 15], 7.0, &[0x23, 4, 0, 0, 0]);
        formula(sheet, [1, 0, 15], 8.0, &[0x23, 1, 0, 0, 0]);
    });
    let xml = part(&converted, "xl/worksheets/sheet2.xml");
    assert_has(&xml, r#"<c r="A1"><f>_TAX2010</f><v>7</v></c>"#);
    assert_has(&xml, r#"<c r="A2"><f>Total</f><v>8</v></c>"#);
    assert_eq!(converted.left_out, Vec::<String>::new());
}

#[test]
fn what_is_no_number_is_an_error() {
    let converted = with_second_sheet(|sheet| {
        let place = words(&[0, 0, 15]);
        sheet.add(0x0203, &[&place, &f64::NAN.to_le_bytes()]);
    });
    let xml = part(&converted, "xl/worksheets/sheet2.xml");
    assert_has(&xml, r#"<c r="A1" t="e"><v>#NUM!</v></c>"#);
    assert_eq!(converted.left_out, Vec::<String>::new());
}

#[test]
fn filters_of_later_versions_are_read() {
    let converted = with_second_sheet(|sheet| {
        sheet.add(0x9D, &[&words(&[2])]);
        let cells = words(&[2, 4, 0, 1]);
        let start = [&words(&[0x087E, 1])[..], &cells].concat();
        // The kind of the filter, and how many texts it has.
        let counts = [0, 0, 0, 3, 0].map(u32::to_le_bytes).concat();
        let rest = [&words(&[1])[..], &counts, &[0; 6], &[0xFF; 4], &[0; 16]].concat();
        let mut data = [start, rest].concat();
        for text in ["one", "two", "three"] {
            let size = u8::try_from(text.len()).unwrap();
            data.extend([&[6, 2][..], &[size, 1], &[0; 6], &[0], text.as_bytes()].concat());
        }
        sheet.add(0x087E, &[&data]);
    });
    let xml = part(&converted, "xl/worksheets/sheet2.xml");
    assert_has(
        &xml,
        r#"<autoFilter ref="A3:B5"><filterColumn colId="1"><filters><filter val="one"/><filter val="two"/><filter val="three"/></filters></filterColumn></autoFilter>"#,
    );
}

#[test]
fn one_damaged_record_does_not_cost_the_others() {
    let mut sample = OldSample::default();
    sample.globals.add(0x0293, &[&[0]]);
    let converted = with_second_sheet(|sheet| {
        // A merged range that is not there, and then a cell.
        sheet.add(0xE5, &[&words(&[1, 1])]);
        sheet.add(0x0204, &[&words(&[0, 0, 15]), &text("x")]);
        sheet.add(0xFD, &[&words(&[0, 1, 15]), &99_u32.to_le_bytes()]);
        sheet.add(0x0205, &[&words(&[0, 2, 15]), &[0x55, 1]]);
    });
    let xml = part(&converted, "xl/worksheets/sheet2.xml");
    assert_has(&xml, r#"<c r="A1" t="s"><v>7</v></c>"#);
    assert_has(&xml, r#"<c r="C1" t="e"><v>#N/A</v></c>"#);
    assert_eq!(
        converted.left_out,
        [
            "a damaged record of the kind 00E5 in Two words",
            "the cell Two words!B1 whose text is missing",
            "the cell Two words!C1 with an unknown error",
        ]
    );
    let converted = opened(&sample.file());
    assert_eq!(
        converted.left_out,
        ["a font, a format, or a style that is damaged"]
    );
}

/// Adds the colors of a format that Excel 2003 does not know, by the kind of the property. They only
/// count while the checksum of the formats is right.
fn add_colors(
    records: &mut OldRecords,
    format: u16,
    colors: &[(u16, [u8; 4])],
    checksum: Option<u32>,
) {
    let (count, right) = checksum_of_formats(&records.0);
    let checksum = checksum.unwrap_or(right).to_le_bytes();
    let start = |kind: u16| [&words(&[kind])[..], &[0; 12]].concat();
    records.add(0x087C, &[&start(0x087C), &words(&[count]), &checksum]);
    let head = words(&[format, 0, u16::try_from(colors.len()).unwrap()]);
    let color = |(kind, color): &(u16, [u8; 4])| {
        let start = words(&[*kind, 20, 2, 0]);
        [&start[..], color, &[0; 8]].concat()
    };
    let colors = colors.iter().flat_map(color).collect::<Vec<_>>();
    records.add(0x087D, &[&start(0x087D), &head, &colors]);
}

fn checksum_of_formats(records: &[u8]) -> (u16, u32) {
    let (mut place, mut count, mut checksum) = (0, 0, 0_u32);
    while let Some(start) = records.get(place..place + 4) {
        let size = usize::from(u16::from_le_bytes([start[2], start[3]]));
        if start[..2] == [0xE0, 0] {
            count += 1;
            for byte in &records[place + 4..place + 4 + size] {
                checksum ^= u32::from(*byte) << 24;
                for _ in 0..8 {
                    let is_set = checksum & 1 << 31 != 0;
                    checksum = checksum << 1 ^ if is_set { 0xAF } else { 0 };
                }
            }
        }
        place += 4 + size;
    }
    (count, checksum)
}

#[test]
fn colors_of_later_versions_count_while_the_formats_are_the_same() {
    // The fill of the bold cells and the line below them.
    let colors = [(4, [1, 2, 3, 0xFF]), (8, [4, 5, 6, 0xFF])];
    let styles = |checksum: Option<u32>| {
        let mut sample = OldSample::default();
        add_colors(&mut sample.globals, 16, &colors, checksum);
        part(&opened(&sample.file()), "xl/styles.xml")
    };
    let xml = styles(None);
    let fill = r#"<patternFill patternType="solid"><fgColor rgb="FF010203"/>"#;
    assert_has(&xml, fill);
    assert_has(
        &xml,
        r#"<bottom style="thin"><color rgb="FF040506"/></bottom>"#,
    );
    // The font of the first style is the first one.
    let mut sample = OldSample::default();
    let font = [(13, [7, 8, 9, 0xFF])];
    add_colors(&mut sample.globals, 0, &font, None);
    let xml = part(&opened(&sample.file()), "xl/styles.xml");
    assert_has(
        &xml,
        r#"<fonts count="6"><font><sz val="10"/><color rgb="FF070809"/>"#,
    );
    assert_has(
        &xml,
        r#"<cellStyleXfs count="15"><xf numFmtId="0" fontId="0""#,
    );
    // Another program changed the formats and did not know the colors.
    assert!(!styles(Some(5)).contains(fill));
}

#[test]
fn a_rule_for_the_first_values_is_read_from_its_template() {
    let converted = with_second_sheet(|sheet| {
        let cells = words(&[1, 8, 0, 0]);
        let group = [&words(&[1, 2])[..], &cells, &words(&[1]), &cells].concat();
        sheet.add(0x01B0, &[&group]);
        // It is always true for Excel 2003.
        sheet.add(
            0x01B1,
            &[&[2, 0][..], &words(&[3, 0]), &[0; 6], &[0x1E, 1, 0]],
        );
        // A fifth of the values, but the last ones.
        let rule = [&words(&[0])[..], &[0, 5], &words(&[4]), &[1, 0, 16, 2]].concat();
        let start = [&words(&[0x087B, 1])[..], &cells, &[0; 4], &words(&[1])].concat();
        sheet.add(0x087B, &[&start, &rule, &words(&[20]), &[0; 13]]);
    });
    assert_eq!(converted.left_out, Vec::<String>::new());
    let xml = part(&converted, "xl/worksheets/sheet2.xml");
    assert_has(
        &xml,
        r#"<cfRule type="top10" priority="4" percent="1" bottom="1" rank="20"/>"#,
    );
}

#[test]
fn macros_and_properties_come_along() {
    let mut sample = OldSample::default();
    let project = vec![("PROJECT".to_string(), CompoundItem::Stream(b"ID".to_vec()))];
    let macros = "_VBA_PROJECT_CUR".to_string();
    sample
        .companions
        .push((macros, CompoundItem::Storage(project.into())));
    // A set with a title.
    let mut summary = [&words(&[0xFFFE, 0, 0, 2])[..], &[0; 16], &[1, 0, 0, 0]].concat();
    summary.extend([
        0xE0, 0x85, 0x9F, 0xF2, 0xF9, 0x4F, 0x68, 0x10, 0xAB, 0x91, 0x08, 0x00, 0x2B, 0x27, 0xB3,
        0xD9,
    ]);
    for number in [48, 28, 1, 2, 16, 0x1E, 4] {
        summary.extend(u32::to_le_bytes(number));
    }
    summary.extend(b"Tax\0");
    let name = "\u{5}SummaryInformation".to_string();
    sample
        .companions
        .push((name, CompoundItem::Stream(summary)));

    let converted = opened(&sample.file());
    assert_eq!(converted.left_out, Vec::<String>::new());
    let core = part(&converted, "docProps/core.xml");
    assert_has(&core, "<dc:title>Tax</dc:title>");
    let workbook = converted.package.part("xl/workbook.xml").unwrap();
    let kind = workbook.content_type.as_deref().unwrap();
    assert!(kind.contains("macroEnabled"), "{kind}");
    let macros = converted.package.part("xl/vbaProject.bin").unwrap();
    let macros = CompoundFile::parse(&macros.bytes).unwrap();
    assert_eq!(macros.stream("PROJECT").unwrap().unwrap(), b"ID");
}

#[test]
fn signatures_are_listed_as_left_out() {
    let signature = CompoundItem::Stream(b"signature".to_vec());
    let storage = CompoundItem::Storage(vec![("1".to_string(), signature.clone())].into());
    for (name, item) in [("_signatures", signature), ("_xmlsignatures", storage)] {
        let mut sample = OldSample::default();
        sample.companions.push((name.to_string(), item));
        let converted = opened(&sample.file());
        assert_eq!(converted.left_out, ["the digital signatures"], "{name}");
    }
}

#[test]
fn an_encrypted_workbook_needs_its_password() {
    let sample = OldSample::default();
    let mut workbook = OldWorkbook::read(&sample.encrypted_file("Sesame!"))
        .unwrap()
        .unwrap();
    assert!(workbook.is_encrypted());
    let error = workbook.convert().unwrap_err();
    assert_eq!(error.code, OmErrorCode::PasswordRequired);
    assert!(!workbook.decrypt("sesame!").unwrap());
    assert!(workbook.decrypt("Sesame!").unwrap());
    assert!(!workbook.is_encrypted());
    let converted = workbook.convert().unwrap();
    let plain = opened(&sample.file());
    assert_eq!(converted.left_out, plain.left_out);
    for part in plain.package.parts() {
        let same = converted.package.part(&part.name).unwrap();
        assert!(same.bytes == part.bytes, "{}", part.name);
    }
}

#[test]
fn other_files_and_older_versions_are_told_apart() {
    assert!(OldWorkbook::read(b"PK").unwrap().is_none());
    let other = vec![("WordDocument".to_string(), CompoundItem::Stream(vec![0; 9]))];
    let other = write_compound_file(other).unwrap();
    assert!(OldWorkbook::read(&other).unwrap().is_none());
    let sample = OldSample::default();
    for version in [[0x09, 0x08, 16, 0, 0x00, 0x05], [0x09, 0x04, 6, 0, 0, 0]] {
        let mut stream = sample.stream(&OldRecords::default());
        stream[..6].copy_from_slice(&version);
        let error = OldWorkbook::read(&sample.file_with(stream)).unwrap_err();
        assert_eq!(error.code, OmErrorCode::Unsupported, "{error:?}");
        assert!(error.message.contains("Excel 95"), "{error:?}");
    }
    let stream = sample.stream(&OldRecords::default());
    let cut = sample.file_with(stream[..stream.len() - 10].to_vec());
    let error = OldWorkbook::read(&cut).unwrap().unwrap();
    assert_eq!(error.convert().unwrap_err().code, OmErrorCode::Parse);
}

#[test]
fn no_cut_or_changed_byte_makes_the_conversion_panic() {
    let sample = OldSample::default();
    let stream = sample.stream(&OldRecords::default());
    let convert = |stream: Vec<u8>| {
        let workbook = OldWorkbook::read(&sample.file_with(stream));
        if let Ok(Some(workbook)) = workbook {
            let _ = workbook.convert();
        }
    };
    for position in 0..stream.len() {
        if position % 5 == 0 {
            convert(stream[..position].to_vec());
        }
        for value in [0x7F, 0xFF] {
            let mut changed = stream.clone();
            changed[position] = value;
            convert(changed);
        }
    }
}
