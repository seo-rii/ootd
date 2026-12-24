//! Workbooks that spreadsheet applications open although they stray from the usual spelling.

use super::*;
use crate::worksheet::normalize_worksheet_cell_records;
use crate::{
    LoadedXlsxWorkbook, parse_comment_part_summary, parse_stylesheet_summary,
    parse_vml_drawing_part_summary,
};
use office_common::{OmArray, RangeRef};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

fn worksheet(sheet_data: &str) -> String {
    format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{sheet_data}</sheetData></worksheet>"#)
}

fn normalized(sheet_data: &str) -> String {
    let xml = worksheet(sheet_data);
    let xml = normalize_worksheet_cell_records(xml.as_bytes(), MAIN)
        .expect("normalize")
        .unwrap_or_else(|| xml.clone().into_bytes());
    let xml = String::from_utf8(xml).expect("utf8");
    xml.strip_prefix(&format!(r#"<worksheet xmlns="{MAIN}"><sheetData>"#))
        .and_then(|xml| xml.strip_suffix("</sheetData></worksheet>"))
        .expect("worksheet wrapper")
        .to_string()
}

#[test]
fn cell_records_take_their_canonical_spelling() {
    for (source, expected) in [
        // Coordinates continue from the previous row and cell.
        (
            r#"<row><c><v>1</v></c><c r="D1"><v>2</v></c><c><v>3</v></c></row><row/><row><c t="str"><v>x</v></c></row>"#,
            r#"<row r="1"><c r="A1"><v>1</v></c><c r="D1"><v>2</v></c><c r="E1"><v>3</v></c></row><row r="2"/><row r="3"><c r="A3" t="str"><v>x</v></c></row>"#,
        ),
        (
            r#"<row r="5" ht="20"><c s="1"/></row><row><c r="B9"/></row><row></row>"#,
            r#"<row r="5" ht="20"><c r="A5" s="1"/></row><row r="9"><c r="B9"/></row><row r="10"></row>"#,
        ),
        // Values.
        (
            r#"<row r="1"><c r="A1" s=""><v/></c><c r="B1" t="s"><v></v></c><c r="C1" t="str"><v></v></c></row>"#,
            r#"<row r="1"><c r="A1"></c><c r="B1" t="s"></c><c r="C1" t="str"><v></v></c></row>"#,
        ),
        (
            "<row r=\"1\"><c r=\"A1\" t=\"s\"><v> 0\n</v></c><c r=\"B1\" t=\"b\"><v>FALSE</v></c><c r=\"C1\" t=\"str\"><v> x </v></c></row>",
            r#"<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="b"><v>0</v></c><c r="C1" t="str"><v> x </v></c></row>"#,
        ),
        (
            r#"<row r="1"><c r="A1" t="inlineStr"><v>a&amp;b</v></c><c r="B1" t="inlineStr"><v>0</v><is><t>i</t></is></c></row>"#,
            r#"<row r="1"><c r="A1" t="str"><v>a&amp;b</v></c><c r="B1" t="inlineStr"><is><t>i</t></is></c></row>"#,
        ),
        (
            r#"<row r="1"><c r="A1" t="d"><v>12:00:00</v></c><c r="B1" t="d"><v>2024-01-02T03:04:05</v></c></row>"#,
            r#"<row r="1"><c r="A1" t="n"><v>0.5</v></c><c r="B1" t="d"><v>2024-01-02T03:04:05</v></c></row>"#,
        ),
        // Already canonical.
        (
            r#"<row r="1" x="a'b"><c r="A1" s="0"><f>B1</f><v>1</v></c></row>"#,
            r#"<row r="1" x="a'b"><c r="A1" s="0"><f>B1</f><v>1</v></c></row>"#,
        ),
    ] {
        assert_eq!(normalized(source), expected, "source: {source}");
    }
}

fn workbook_with_sheet_xml(sheet_xml: &str) -> Vec<u8> {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    package
        .replace_part_bytes("xl/worksheets/sheet1.xml", sheet_xml.as_bytes().to_vec())
        .expect("replace worksheet");
    package.to_bytes().expect("package bytes")
}

#[test]
fn implicit_coordinates_load_and_survive_saves() {
    let source =
        worksheet(r#"<row><c><v>1</v></c><c><v>2</v></c></row><row><c><v>3</v></c></row>"#);
    let codec = XlsxCodec;
    let mut loaded = codec
        .load(
            &workbook_with_sheet_xml(&source),
            CommonLoadOptions::default(),
        )
        .expect("load");
    let sheet_id = loaded.state.worksheets()[0].id;
    let number = |workbook: &crate::LoadedXlsxWorkbook, row, col| {
        workbook
            .state
            .worksheet_data_for_sheet(sheet_id)
            .expect("worksheet")
            .cells
            .get(&(row, col))
            .map(|cell| cell.value.clone())
    };
    assert_eq!(number(&loaded, 1, 2), Some(CellValue::Number(2.0)));
    assert_eq!(number(&loaded, 2, 1), Some(CellValue::Number(3.0)));

    // An unchanged save keeps the source spelling.
    let saved = codec
        .save(&loaded, CommonSaveOptions::default())
        .expect("save");
    let package = OpcPackage::from_bytes(&saved).expect("package");
    assert_eq!(
        package
            .part("xl/worksheets/sheet1.xml")
            .expect("part")
            .bytes,
        source.as_bytes()
    );

    loaded
        .state
        .set_range_values(
            &RangeRef::single_cell(WorkbookId(0), sheet_id, 1, 1),
            &OmArray::scalar(OmValue::Number(9.0)),
        )
        .expect("edit");
    let saved = codec
        .save(&loaded, CommonSaveOptions::default())
        .expect("save edited");
    let reopened = codec
        .load(&saved, CommonLoadOptions::default())
        .expect("reopen");
    for (row, col, value) in [(1, 1, 9.0), (1, 2, 2.0), (2, 1, 3.0)] {
        assert_eq!(number(&reopened, row, col), Some(CellValue::Number(value)));
    }
}

#[test]
fn empty_table_parts_are_no_tables() {
    for table_parts in ["<tableParts/>", r#"<tableParts count="0"></tableParts>"#] {
        let xml = format!(r#"<worksheet xmlns="{MAIN}"><sheetData/>{table_parts}</worksheet>"#);
        XlsxCodec
            .load(&workbook_with_sheet_xml(&xml), CommonLoadOptions::default())
            .expect(table_parts);
    }
}

#[test]
fn a_byte_order_mark_does_not_shift_edits() {
    let source = format!(
        "\u{feff}{}",
        worksheet(r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1</f><v>1</v></c></row>"#)
    );
    let codec = XlsxCodec;
    let mut loaded = codec
        .load(
            &workbook_with_sheet_xml(&source),
            CommonLoadOptions::default(),
        )
        .expect("load");
    let sheet_id = loaded.state.worksheets()[0].id;
    loaded
        .state
        .set_range_values(
            &RangeRef::single_cell(WorkbookId(0), sheet_id, 1, 1),
            &OmArray::scalar(OmValue::Number(7.0)),
        )
        .expect("edit");
    let saved = codec
        .save(&loaded, CommonSaveOptions::default())
        .expect("save");
    let reopened = codec
        .load(&saved, CommonLoadOptions::default())
        .expect("reopen");
    let cells = &reopened
        .state
        .worksheet_data_for_sheet(sheet_id)
        .expect("worksheet")
        .cells;
    assert_eq!(cells[&(1, 1)].value, CellValue::Number(7.0));
    assert_eq!(cells[&(1, 2)].value, CellValue::Number(1.0));
}

#[test]
fn a_prefixed_stylesheet_reads_like_an_unprefixed_one() {
    let summary = parse_stylesheet_summary(
        format!(
            r#"<x:styleSheet xmlns:x="{MAIN}"><x:numFmts count="1"><x:numFmt numFmtId="164" formatCode="0.0"/></x:numFmts><x:fonts count="1"><x:font><x:b/></x:font></x:fonts><x:fills count="1"><x:fill/></x:fills><x:borders count="1"><x:border/></x:borders><x:cellStyleXfs count="1"><x:xf numFmtId="0"/></x:cellStyleXfs><x:cellXfs count="2"><x:xf numFmtId="0" xfId="0"/><x:xf numFmtId="164" xfId="0"/></x:cellXfs></x:styleSheet>"#
        )
        .as_bytes(),
    )
    .expect("summary");
    assert_eq!(summary.inconsistencies, Vec::<String>::new());
    assert_eq!(summary.cell_xfs.len(), 2);
    assert_eq!(summary.cell_xfs[1].num_fmt_id, 164);
}

#[test]
fn a_sheet_record_without_a_part_keeps_its_place() {
    let codec = XlsxCodec;
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    let workbook_xml = String::from_utf8(package.part("xl/workbook.xml").unwrap().bytes.to_vec())
        .expect("utf8")
        .replace(
            "<sheets>",
            r#"<sheets><sheet name="Module1" sheetId="9" state="veryHidden" r:id=""/>"#,
        )
        .replace(
            "</sheets>",
            r#"</sheets><definedNames><definedName name="Local" localSheetId="1">Sheet1!$A$1</definedName></definedNames>"#,
        );
    package
        .replace_part_bytes("xl/workbook.xml", workbook_xml.into_bytes())
        .expect("replace workbook part");
    let mut loaded = codec
        .load(
            &package.to_bytes().expect("bytes"),
            CommonLoadOptions::default(),
        )
        .expect("load");
    assert_eq!(loaded.state.worksheets().len(), 1);
    let sheet_id = loaded.state.worksheets()[0].id;
    let name = loaded.state.defined_names.iter().next().expect("name");
    assert_eq!(name.scope, NameScope::Worksheet(sheet_id));

    // Rewriting the names counts the module sheet too.
    let id = name.id;
    loaded
        .state
        .defined_names_mut()
        .set_hidden_by_id(id, true)
        .expect("hide name");
    let saved = codec
        .save(&loaded, CommonSaveOptions::default())
        .expect("save");
    let saved = OpcPackage::from_bytes(&saved).expect("saved package");
    let workbook_xml =
        String::from_utf8(saved.part("xl/workbook.xml").unwrap().bytes.to_vec()).expect("utf8");
    assert!(workbook_xml.contains(r#"name="Module1""#), "{workbook_xml}");
    assert!(
        workbook_xml.contains(r#"localSheetId="1""#),
        "{workbook_xml}"
    );
}

/// The XML reader reports `&amp;` apart from the text around it, so every parser has to put the
/// text back together.
#[test]
fn defined_names_keep_their_escaped_characters() {
    let codec = XlsxCodec;
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    let workbook_xml = String::from_utf8(package.part("xl/workbook.xml").unwrap().bytes.to_vec())
        .expect("utf8")
        .replace(
            "</sheets>",
            r#"</sheets><definedNames><definedName name="Entered">IF(Sheet1!$A$1&gt;0,"a&amp;b",&quot;&#65;&quot;)</definedName><definedName name="Other">1</definedName></definedNames>"#,
        );
    package
        .replace_part_bytes("xl/workbook.xml", workbook_xml.into_bytes())
        .expect("replace workbook part");
    let load = |bytes: &[u8]| {
        codec
            .load(bytes, CommonLoadOptions::default())
            .expect("load")
    };
    let text = |loaded: &LoadedXlsxWorkbook| {
        loaded
            .state
            .defined_names
            .lookup_formula_name(None, "Entered")
            .expect("name")
            .refers_to
            .text
            .clone()
    };
    let mut loaded = load(&package.to_bytes().expect("bytes"));
    let expected = r#"IF(Sheet1!$A$1>0,"a&b","A")"#;
    assert_eq!(text(&loaded), expected);

    // Changing another name rewrites them all.
    let other = loaded
        .state
        .defined_names
        .lookup_formula_name(None, "Other")
        .expect("name")
        .id;
    loaded
        .state
        .defined_names_mut()
        .set_hidden_by_id(other, true)
        .expect("hide name");
    let saved = codec
        .save(&loaded, CommonSaveOptions::default())
        .expect("save");
    assert_eq!(text(&load(&saved)), expected);
}

#[test]
fn comment_and_vml_text_keeps_its_escaped_characters() {
    let comments = br#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Q&amp;A</author></authors><commentList><comment ref="A1" authorId="0"><text><r><t>1 &lt; 2 &amp;&#38; 3</t></r></text></comment></commentList></comments>"#;
    let summary = parse_comment_part_summary(comments).expect("comments");
    assert_eq!(summary.authors, ["Q&A"]);
    assert_eq!(summary.comments[0].text, "1 < 2 && 3");
    let vml = br#"<xml xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="s"><v:textbox>a&amp;b</v:textbox></v:shape></xml>"#;
    let summary = parse_vml_drawing_part_summary(vml).expect("vml");
    assert!(format!("{summary:?}").contains("a&amp;b"), "{summary:?}");
}
