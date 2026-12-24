//! Shapes found in real workbooks, from opening through editing, saving, and reopening.

use super::*;

pub(super) fn open(bytes: Vec<u8>) -> (ExcelRuntime, WorkbookHandle, ObjectHandle) {
    let mut runtime = ExcelRuntime::new();
    let workbook = runtime
        .open_workbook(OpenWorkbookSpec {
            bytes,
            format_hint: None,
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .expect("open workbook");
    let sheet = expect_object_handle(
        runtime
            .dispatch_get(runtime.root_application(), "ActiveSheet", &[])
            .expect("ActiveSheet"),
    );
    (runtime, workbook, sheet)
}

pub(super) fn save(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> OpcPackage {
    let bytes = runtime
        .save_workbook(
            workbook,
            SaveWorkbookSpec {
                format: runtime.workbook_model(workbook).expect("model").format,
                profile: ExcelProfile::Excel365,
                lossless: true,
            },
        )
        .expect("save workbook");
    open(bytes.clone());
    OpcPackage::from_bytes(&bytes).expect("saved package")
}

fn insert_row(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    row: f64,
) -> office_common::OmResult<OmValue> {
    let row = expect_object_handle(
        runtime
            .dispatch_get(sheet, "Rows", &[OmValue::Number(row)])
            .expect("Rows"),
    );
    runtime.dispatch_invoke(row, "Insert", &[])
}

fn assert_values(runtime: &mut ExcelRuntime, sheet: ObjectHandle, expected: &[(&str, OmValue)]) {
    let mut failures = Vec::new();
    for (address, expected) in expected {
        let cell = expect_object_handle(
            runtime
                .dispatch_invoke(sheet, "Range", &[OmValue::Text(address.to_string())])
                .expect("Range"),
        );
        let actual = runtime.dispatch_get(cell, "Value2", &[]).expect("Value2");
        if &actual != expected {
            failures.push(format!("{address}: expected {expected:?}, got {actual:?}"));
        }
    }
    assert!(failures.is_empty(), "{failures:#?}");
}

pub(super) fn text(package: &OpcPackage, part: &str) -> String {
    String::from_utf8(package.part(part).expect(part).bytes.to_vec()).expect("utf8")
}

pub(super) fn edit(package: &mut OpcPackage, part: &str, change: impl FnOnce(String) -> String) {
    let changed = change(text(package, part));
    package
        .replace_part_bytes(part, changed.into_bytes())
        .expect("replace part");
}

pub(super) fn add(package: &mut OpcPackage, name: &str, content_type: Option<&str>, xml: &str) {
    if let Some(content_type) = content_type {
        edit(package, "[Content_Types].xml", |types| {
            types.replace(
                "</Types>",
                &format!(r#"<Override PartName="/{name}" ContentType="{content_type}"/></Types>"#),
            )
        });
    }
    package
        .add_part(OpcPart {
            name: name.to_string(),
            content_type: content_type.map(str::to_string),
            compression: CompressionMethod::Stored,
            bytes: xml.as_bytes().to_vec().into(),
        })
        .expect("add part");
}

const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
pub(super) const OFFICE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

#[test]
fn shifted_hyperlinks_keep_their_text_and_relationships() {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    edit(&mut package, "xl/worksheets/sheet1.xml", |sheet| {
        sheet.replace(
            "</sheetData>",
            &format!(
                r#"</sheetData><hyperlinks xmlns:r="{OFFICE}"><hyperlink ref="A3" r:id="rId1" display="Q&amp;A" tooltip="a &lt; b"/><hyperlink ref="A4" r:id="rId2"/></hyperlinks>"#
            ),
        )
    });
    // The relationships part keeps its source spelling, and one target is a workbook location.
    let relationships = format!(
        r##"<?xml version="1.0"?><Relationships xmlns="{RELATIONSHIPS}"><Relationship Target="https://example.com/?a=1&amp;b=2" TargetMode="External" Type="{OFFICE}/hyperlink" Id="rId1"></Relationship><Relationship Target="#Sheet1!A1" Type="{OFFICE}/hyperlink" Id="rId2"/></Relationships>"##
    );
    add(
        &mut package,
        "xl/worksheets/_rels/sheet1.xml.rels",
        None,
        &relationships,
    );
    let (mut runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    insert_row(&mut runtime, sheet, 2.0).expect("insert row");
    let saved = save(&runtime, workbook);
    let sheet_xml = text(&saved, "xl/worksheets/sheet1.xml");
    assert!(sheet_xml.contains(r#"ref="A4""#), "{sheet_xml}");
    assert!(sheet_xml.contains(r#"display="Q&amp;A""#), "{sheet_xml}");
    assert!(sheet_xml.contains(r#"tooltip="a &lt; b""#), "{sheet_xml}");
    assert_eq!(
        text(&saved, "xl/worksheets/_rels/sheet1.xml.rels"),
        relationships
    );
}

#[test]
fn drawings_with_repeated_object_ids_save_after_a_row_insert() {
    let mut package =
        OpcPackage::from_bytes(&synthetic_workbook_with_embedded_chart_and_raw_shape_bytes())
            .expect("package");
    edit(&mut package, "xl/drawings/drawing1.xml", |drawing| {
        assert!(drawing.contains(r#"<xdr:cNvPr id="2""#), "{drawing}");
        drawing.replace(
            r#"<xdr:cNvPr id="3" name="Preserved Shape"/>"#,
            r#"<xdr:cNvPr id="2" name="Preserved Shape"/>"#,
        )
    });
    let (mut runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    let anchors = |xml: &str| {
        xml.split("<xdr:row>")
            .skip(1)
            .map(|rest| rest.split('<').next().unwrap_or("").to_string())
            .collect::<Vec<_>>()
    };
    let before = anchors(&text(&package, "xl/drawings/drawing1.xml"));
    insert_row(&mut runtime, sheet, 1.0).expect("insert row");
    let saved = save(&runtime, workbook);
    let after = anchors(&text(&saved, "xl/drawings/drawing1.xml"));
    let moved = before
        .iter()
        .map(|row| (row.parse::<u32>().expect("row") + 1).to_string())
        .collect::<Vec<_>>();
    assert_eq!(after, moved);
}

#[test]
fn an_international_macro_sheet_loads_as_a_macro_sheet() {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    edit(&mut package, "[Content_Types].xml", |types| {
        types.replace(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
            "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
        )
    });
    edit(&mut package, "xl/workbook.xml", |workbook| {
        workbook.replace(
            "</sheets>",
            r#"<sheet name="Macro1" sheetId="2" r:id="rId2"/></sheets>"#,
        )
    });
    edit(
        &mut package,
        "xl/_rels/workbook.xml.rels",
        |relationships| {
            relationships.replace(
            "</Relationships>",
            r#"<Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet" Target="macrosheets/intlsheet1.xml"/></Relationships>"#,
        )
        },
    );
    let macro_sheet = r#"<xm:macrosheet xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></xm:macrosheet>"#;
    add(
        &mut package,
        "xl/macrosheets/intlsheet1.xml",
        Some("application/vnd.ms-excel.intlmacrosheet+xml"),
        macro_sheet,
    );
    let (mut runtime, workbook, _) = open(package.to_bytes().expect("bytes"));
    let sheets = expect_object_handle(
        runtime
            .dispatch_get(workbook.0, "Sheets", &[])
            .expect("Sheets"),
    );
    assert_eq!(
        runtime.dispatch_get(sheets, "Count", &[]).expect("Count"),
        OmValue::Number(2.0)
    );
    let saved = save(&runtime, workbook);
    assert_eq!(text(&saved, "xl/macrosheets/intlsheet1.xml"), macro_sheet);
}

/// A Strict workbook with a drawing keeps it untouched, takes cell edits, and refuses the row
/// inserts that would have to move the drawing.
#[test]
fn a_strict_drawing_is_kept_without_being_decoded() {
    const STRICT: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    let strict = |xml: String| {
        xml.replace(OFFICE, STRICT).replace(
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
            "http://purl.oclc.org/ooxml/spreadsheetml/main",
        )
    };
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    for part in [
        "_rels/.rels",
        "xl/workbook.xml",
        "xl/_rels/workbook.xml.rels",
        "xl/sharedStrings.xml",
        "xl/worksheets/sheet1.xml",
    ] {
        edit(&mut package, part, strict);
    }
    edit(
        &mut package,
        "xl/_rels/workbook.xml.rels",
        |relationships| {
            relationships.replace(
            "</Relationships>",
            &format!(
                r#"<Relationship Id="rId2" Type="{STRICT}/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId3" Type="{STRICT}/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>"#
            ),
        )
        },
    );
    edit(&mut package, "[Content_Types].xml", |types| {
        types.replace(
            "<Default Extension=\"xml\"",
            "<Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/><Default Extension=\"xml\"",
        )
    });
    edit(&mut package, "xl/worksheets/sheet1.xml", |sheet| {
        sheet.replace(
            "</sheetData>",
            &format!(
                r#"</sheetData><drawing xmlns:r="{STRICT}" r:id="rId1"/><legacyDrawing xmlns:r="{STRICT}" r:id="rId2"/>"#
            ),
        )
    });
    add(
        &mut package,
        "xl/worksheets/_rels/sheet1.xml.rels",
        None,
        &format!(
            r#"<Relationships xmlns="{RELATIONSHIPS}"><Relationship Id="rId1" Type="{STRICT}/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId2" Type="{OFFICE}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>"#
        ),
    );
    edit(&mut package, "xl/workbook.xml", |workbook| {
        let sheet = format!(
            r#"<sheet xmlns:r="{STRICT}" name="Chart1" sheetId="9" r:id="rId3"/></sheets>"#
        );
        workbook.replace("</sheets>", &sheet)
    });
    add(
        &mut package,
        "xl/chartsheets/sheet1.xml",
        Some("application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"),
        &format!(
            r#"<chartsheet xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns:r="{STRICT}"><drawing r:id="rId1"/></chartsheet>"#
        ),
    );
    add(
        &mut package,
        "xl/chartsheets/_rels/sheet1.xml.rels",
        None,
        &format!(
            r#"<Relationships xmlns="{RELATIONSHIPS}"><Relationship Id="rId1" Type="{STRICT}/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#
        ),
    );
    let drawing =
        r#"<xdr:wsDr xmlns:xdr="http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing"/>"#;
    add(
        &mut package,
        "xl/drawings/drawing1.xml",
        Some("application/vnd.openxmlformats-officedocument.drawing+xml"),
        drawing,
    );
    package
        .add_part(OpcPart {
            name: "xl/drawings/vmlDrawing1.vml".to_string(),
            content_type: None,
            compression: CompressionMethod::Stored,
            bytes: b"<xml xmlns:v=\"urn:schemas-microsoft-com:vml\"><br></xml>"
                .to_vec()
                .into(),
        })
        .expect("add VML part");

    let (mut runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    let chart_sheet = runtime.dispatch_get(workbook.0, "Sheets", &[OmValue::Number(2.0)]);
    let error = chart_sheet.expect_err("its chart is not decoded");
    assert_eq!(error.code, OmErrorCode::Unsupported);
    let a1 = expect_object_handle(
        runtime
            .dispatch_invoke(sheet, "Range", &[OmValue::Text("A1".to_string())])
            .expect("Range"),
    );
    runtime
        .dispatch_set(a1, "Value2", OmValue::Number(7.0), &[])
        .expect("edit cell");
    let refused = insert_row(&mut runtime, sheet, 1.0).expect_err("undecoded drawing");
    assert_eq!(refused.code, OmErrorCode::Unsupported);
    let saved = save(&runtime, workbook);
    assert_eq!(text(&saved, "xl/drawings/drawing1.xml"), drawing);
    assert!(text(&saved, "xl/worksheets/sheet1.xml").contains("<v>7</v>"));
}

/// Structured references calculate from the table part, in the table and outside of it.
#[test]
fn structured_references_read_the_table() {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    edit(&mut package, "xl/worksheets/sheet1.xml", |_| {
        let row = |number: u32, cost: u32, count: u32| {
            format!(
                r#"<row r="{number}"><c r="A{number}"><v>{cost}</v></c><c r="B{number}"><v>{count}</v></c><c r="C{number}"><f>Items[[#This Row],[Unit cost]]*Items[[#This Row],[Count]]</f></c></row>"#
            )
        };
        format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="{OFFICE}"><sheetData><row r="1"><c r="A1" t="str"><v>Unit cost</v></c><c r="B1" t="str"><v>Count</v></c><c r="C1" t="str"><v>Total</v></c></row>{}{}<row r="4"><c r="C4"><f>SUBTOTAL(109,Items[Total])</f></c></row><row r="6"><c r="A6"><f>SUM(Items[Total])</f></c><c r="B6"><f>COUNTIF(Items[Count],"&gt;2")</f></c><c r="C6"><f>SUM(Items[[Unit cost]:[Count]])</f></c><c r="D6"><f>Items[[#Headers],[Count]]</f></c><c r="E6"><f>ROWS(Items[#All])</f></c><c r="F6"><f>SUM(Items[Missing])</f></c><c r="G6"><f>SUM(Nothing[Total])</f></c></row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>"#,
            row(2, 10, 2),
            row(3, 5, 3)
        )
    });
    add(
        &mut package,
        "xl/worksheets/_rels/sheet1.xml.rels",
        None,
        &format!(
            r#"<Relationships xmlns="{RELATIONSHIPS}"><Relationship Id="rId1" Type="{OFFICE}/table" Target="../tables/table1.xml"/></Relationships>"#
        ),
    );
    add(
        &mut package,
        "xl/tables/table1.xml",
        Some("application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"),
        r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Items" displayName="Items" ref="A1:C4" totalsRowCount="1"><tableColumns count="3"><tableColumn id="1" name="Unit cost"/><tableColumn id="2" name="Count"/><tableColumn id="3" name="Total"/></tableColumns></table>"#,
    );
    let (mut runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    let report = runtime
        .calculate_workbook_with_report(workbook)
        .expect("calculate");
    assert!(report.unsupported.is_empty(), "{report:?}");
    assert_values(
        &mut runtime,
        sheet,
        &[
            ("C2", OmValue::Number(20.0)),
            ("C3", OmValue::Number(15.0)),
            ("C4", OmValue::Number(35.0)),
            ("A6", OmValue::Number(35.0)),
            ("B6", OmValue::Number(1.0)),
            ("C6", OmValue::Number(20.0)),
            ("D6", OmValue::Text("Count".to_string())),
            ("E6", OmValue::Number(4.0)),
            ("F6", OmValue::from(CellValue::Error(CellError::Ref))),
            ("G6", OmValue::from(CellValue::Error(CellError::Name))),
        ],
    );
}

#[test]
fn names_may_use_any_letters_and_hold_escaped_text() {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    edit(&mut package, "xl/workbook.xml", |workbook| {
        workbook
            .replace("name=\"Sheet1\"", "name=\"매출\"")
            .replace(
                "</sheets>",
                r#"</sheets><definedNames><definedName name="Größe">매출!$A$1</definedName><definedName name="Is_Positive">IF(매출!$A$1&gt;0,&quot;a&amp;b&quot;,0)</definedName><definedName name="\단가?">매출!$A$2</definedName></definedNames>"#,
            )
    });
    edit(&mut package, "xl/worksheets/sheet1.xml", |_| {
        let formulas = [
            "GRÖßE*\\단가?",
            "Is_Positive",
            "SUM(매출!A1:A2)",
            "없는이름",
        ];
        let cells = formulas
            .iter()
            .enumerate()
            .map(|(index, formula)| {
                format!(
                    r#"<c r="{}3"><f>{formula}</f></c>"#,
                    (b'A' + index as u8) as char
                )
            })
            .collect::<String>();
        format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>4</v></c></row><row r="2"><c r="A2"><v>5</v></c></row><row r="3">{cells}</row></sheetData></worksheet>"#
        )
    });
    let (mut runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    runtime
        .calculate_workbook_with_report(workbook)
        .expect("calculate");
    assert_values(
        &mut runtime,
        sheet,
        &[
            ("A3", OmValue::Number(20.0)),
            ("B3", OmValue::Text("a&b".to_string())),
            ("C3", OmValue::Number(9.0)),
            ("D3", OmValue::from(CellValue::Error(CellError::Name))),
        ],
    );
}

/// A saved workbook holds what its cube or linked data type last answered. Without the provider that
/// stays, and dependents read it. Pivot tables are in the workbook, so their values are looked up.
#[test]
fn provider_functions_keep_the_values_the_file_was_saved_with() {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    edit(&mut package, "xl/worksheets/sheet1.xml", |_| {
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="str"><f>CUBEMEMBER("Sales","[Region].[North]")</f><v>North</v></c><c r="B1"><f>CUBEVALUE("Sales",A1)</f><v>12.5</v></c><c r="C1"><f>B1*2</f><v>0</v></c><c r="D1"><f>GETPIVOTDATA("Sum",$H$3)</f><v>7</v></c><c r="E1"><f>CUBEVALUE("Sales",A1)</f></c></row></sheetData></worksheet>"#.to_string()
    });
    let (mut runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    let report = runtime
        .calculate_workbook_with_report(workbook)
        .expect("calculate");
    assert_eq!(report.external.len(), 2, "{report:?}");
    assert!(report.unsupported.is_empty(), "{report:?}");
    assert_values(
        &mut runtime,
        sheet,
        &[
            ("A1", OmValue::Text("North".to_string())),
            ("B1", OmValue::Number(12.5)),
            ("C1", OmValue::Number(25.0)),
            ("D1", OmValue::from(CellValue::Error(CellError::Ref))),
            // Without a saved value there is nothing to keep.
            ("E1", OmValue::from(CellValue::Error(CellError::NA))),
        ],
    );
}

#[test]
fn subtotals_leave_out_hidden_and_filtered_rows() {
    let rows = |hidden: &str| {
        (1..=4)
            .map(|row| {
                let hidden = if row == 3 { hidden } else { "" };
                format!(r#"<row r="{row}"{hidden}><c r="A{row}"><v>{row}</v></c></row>"#)
            })
            .collect::<String>()
    };
    let formulas = r#"<row r="9"><c r="C9"><f>SUBTOTAL(9,A1:A4)</f><v>0</v></c><c r="D9"><f>SUBTOTAL(109,A1:A4)</f><v>0</v></c><c r="E9"><f>AGGREGATE(9,5,A1:A4)</f><v>0</v></c><c r="F9"><f>SUBTOTAL(103,A1:A4)</f><v>0</v></c></row>"#;
    let filter = r#"<autoFilter ref="A1:A4"><filterColumn colId="0"><filters><filter val="2"/></filters></filterColumn></autoFilter>"#;
    for (hidden, filter, expected) in [
        ("", "", [10.0, 10.0, 10.0, 4.0]),
        (r#" hidden="1""#, "", [10.0, 7.0, 7.0, 3.0]),
        (r#" hidden="1""#, filter, [7.0, 7.0, 7.0, 3.0]),
        // A filter button that filters nothing hides nothing.
        (
            r#" hidden="1""#,
            r#"<autoFilter ref="A1:A4"/>"#,
            [10.0, 7.0, 7.0, 3.0],
        ),
    ] {
        let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
        edit(&mut package, "xl/worksheets/sheet1.xml", |_| {
            format!(
                r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{}{formulas}</sheetData>{filter}</worksheet>"#,
                rows(hidden)
            )
        });
        let (mut runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
        runtime
            .calculate_workbook_with_report(workbook)
            .expect("calculate");
        let expected = ["C9", "D9", "E9", "F9"]
            .into_iter()
            .zip(expected.map(OmValue::Number))
            .collect::<Vec<_>>();
        assert_values(&mut runtime, sheet, &expected);
    }
}

#[test]
fn cell_text_keeps_characters_xml_cannot_hold_and_outer_spaces() {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    edit(&mut package, "xl/worksheets/sheet1.xml", |_| {
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>one_x000D_
two</t></is></c><c r="B1" t="str"><f>A1</f><v>one_x000D_
two</v></c></row></sheetData></worksheet>"#
            .to_string()
    });
    let (mut runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    let lines = OmValue::Text("one\r\ntwo".to_string());
    assert_values(
        &mut runtime,
        sheet,
        &[("A1", lines.clone()), ("B1", lines.clone())],
    );
    let written = [
        ("A2", "  padded "),
        ("A3", "a\r\nb\u{1}"),
        ("A4", "literal _x000D_"),
        ("A5", "plain"),
    ];
    for (address, value) in written {
        let cell = expect_object_handle(
            runtime
                .dispatch_invoke(sheet, "Range", &[OmValue::Text(address.to_string())])
                .expect("Range"),
        );
        runtime
            .dispatch_set(cell, "Value2", OmValue::Text(value.to_string()), &[])
            .expect("set text");
    }
    let saved = save(&runtime, workbook);
    let xml = text(&saved, "xl/worksheets/sheet1.xml");
    for expected in [
        r#"<t xml:space="preserve">  padded </t>"#,
        "a_x000D_\nb_x0001_",
        "literal _x005F_x000D_",
        "<t>plain</t>",
    ] {
        assert!(xml.contains(expected), "{expected} is not in {xml}");
    }
    let (mut reopened, _, sheet) = open(saved.to_bytes().expect("bytes"));
    let mut expected = written
        .map(|(address, value)| (address, OmValue::Text(value.to_string())))
        .to_vec();
    expected.extend([("A1", lines.clone()), ("B1", lines)]);
    assert_values(&mut reopened, sheet, &expected);
}

#[test]
fn a_hancom_office_stylesheet_is_read_through_its_fallbacks() {
    let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    // Hancom Office writes what its own extension changes twice, and its normal style has no name.
    let twice = |own: &str, plain: &str| {
        format!(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:hs="http://schemas.haansoft.com/office/spreadsheet/8.0" Requires="hs">{own}</mc:Choice><mc:Fallback>{plain}</mc:Fallback></mc:AlternateContent>"#
        )
    };
    let font = twice(
        r#"<x:font hs:extension="1"><x:name val="Batang"/><x:sz val="9"/><hs:ratio val="100"/></x:font>"#,
        r#"<x:font><x:name val="Batang"/><x:sz val="9"/></x:font>"#,
    );
    let format = r#"<x:xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0"/>"#;
    let styles = format!(
        r#"<x:styleSheet xmlns:x="{main}"><x:fonts count="2"><x:font><x:name val="Gulim"/><x:sz val="11"/></x:font>{font}</x:fonts><x:fills count="1"><x:fill><x:patternFill patternType="none"/></x:fill></x:fills><x:borders count="1"><x:border/></x:borders><x:cellStyleXfs count="1"><x:xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></x:cellStyleXfs><x:cellXfs count="2"><x:xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>{}</x:cellXfs><x:cellStyles count="1"><x:cellStyle xfId="0" builtinId="0"/></x:cellStyles></x:styleSheet>"#,
        twice(format, format),
    );
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    add(
        &mut package,
        "xl/styles.xml",
        Some("application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"),
        &styles,
    );
    edit(&mut package, "xl/_rels/workbook.xml.rels", |rels| {
        rels.replace(
            "</Relationships>",
            &format!(
                r#"<Relationship Id="rIdStyles" Type="{OFFICE}/styles" Target="styles.xml"/></Relationships>"#
            ),
        )
    });
    edit(&mut package, "xl/worksheets/sheet1.xml", |_| {
        format!(
            r#"<x:worksheet xmlns:x="{main}"><x:sheetData><x:row r="1"><x:c r="A1" s="1"><x:v>5</x:v></x:c></x:row></x:sheetData></x:worksheet>"#
        )
    });
    let (mut runtime, workbook, sheet) = open(package.to_bytes().expect("bytes"));
    insert_row(&mut runtime, sheet, 1.0).expect("insert row");
    assert_values(&mut runtime, sheet, &[("A2", OmValue::Number(5.0))]);
    let saved = save(&runtime, workbook);
    assert_eq!(text(&saved, "xl/styles.xml"), styles);
    assert!(text(&saved, "xl/worksheets/sheet1.xml").contains(r#"<x:c r="A2" s="1">"#));
}

#[test]
fn a_new_sheet_does_not_take_the_name_of_a_part_in_capitals() {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    let sheet = text(&package, "xl/worksheets/sheet1.xml");
    let worksheet = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
    let name = "xl/worksheets/Sheet2.xml";
    add(&mut package, name, Some(worksheet), &sheet);
    edit(&mut package, "xl/_rels/workbook.xml.rels", |xml| {
        let entry = format!(
            r#"<Relationship Id="rId20" Type="{OFFICE}/worksheet" Target="worksheets/Sheet2.xml"/>"#
        );
        xml.replace("</Relationships>", &format!("{entry}</Relationships>"))
    });
    edit(&mut package, "xl/workbook.xml", |xml| {
        let entry = r#"<sheet name="Second" sheetId="20" r:id="rId20"/>"#;
        xml.replace("</sheets>", &format!("{entry}</sheets>"))
    });
    let (mut runtime, workbook, _) = open(package.to_bytes().expect("bytes"));
    let before = runtime.worksheets(workbook).expect("sheets").len();
    let sheets = expect_object_handle(
        runtime
            .dispatch_get(workbook.0, "Sheets", &[])
            .expect("Sheets"),
    );
    runtime
        .dispatch_invoke(sheets, "Add", &[])
        .expect("a new sheet");
    assert_eq!(
        runtime.worksheets(workbook).expect("sheets").len(),
        before + 1
    );
    let saved = save(&runtime, workbook);
    assert!(saved.contains("xl/worksheets/sheet3.xml"));
}
