//! What cells show under their number formats, and the formats that rows and columns give.

use super::real_file_shapes::{OFFICE, add, edit, open, save, text};
use super::*;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

/// A workbook whose cell style number is the index of its number format in `formats`.
fn workbook(formats: &[u64], custom: &str, worksheet: &str) -> Vec<u8> {
    let xfs = formats
        .iter()
        .map(|format| {
            format!(r#"<xf numFmtId="{format}" fontId="0" fillId="0" borderId="0" xfId="0"/>"#)
        })
        .collect::<String>();
    let styles = format!(
        r#"<styleSheet xmlns="{MAIN}">{custom}<fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="{}">{xfs}</cellXfs></styleSheet>"#,
        formats.len(),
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
        format!(r#"<worksheet xmlns="{MAIN}">{worksheet}</worksheet>"#)
    });
    package.to_bytes().expect("bytes")
}

fn range(runtime: &mut ExcelRuntime, sheet: ObjectHandle, address: &str) -> ObjectHandle {
    expect_object_handle(
        runtime
            .dispatch_invoke(sheet, "Range", &[OmValue::Text(address.to_string())])
            .expect("Range"),
    )
}

fn assert_shown(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    member: &str,
    expected: &[(&str, &str)],
) {
    let mut failures = Vec::new();
    for (address, expected) in expected {
        let cell = range(runtime, sheet, address);
        let actual = runtime.dispatch_get(cell, member, &[]).expect(member);
        if actual != OmValue::Text(expected.to_string()) {
            failures.push(format!("{address}: expected {expected:?}, got {actual:?}"));
        }
    }
    assert!(failures.is_empty(), "{failures:#?}");
}

#[test]
fn range_text_shows_values_under_their_number_formats() {
    let custom = r#"<numFmts count="5"><numFmt numFmtId="164" formatCode="yyyy&quot;년&quot;\ m&quot;월&quot;\ d&quot;일&quot;"/><numFmt numFmtId="165" formatCode="[$₩-412]#,##0;[Red]\-[$₩-412]#,##0"/><numFmt numFmtId="166" formatCode=";;;"/><numFmt numFmtId="167" formatCode="0.0 &quot;kg"/><numFmt numFmtId="168" formatCode="&quot;No. &quot;@"/></numFmts>"#;
    let bytes = workbook(
        &[0, 14, 164, 165, 10, 49, 166, 43, 22, 167, 168, 31],
        custom,
        r#"<sheetData><row r="1"><c r="A1"><v>0.33333333333333331</v></c><c r="B1" s="1"><v>45292</v></c><c r="C1" s="2"><v>45292.75</v></c><c r="D1" s="3"><v>-1234567.8</v></c><c r="E1" s="4"><v>0.1234</v></c><c r="F1" s="5"><v>12</v></c><c r="G1" s="6"><v>7</v></c><c r="H1" s="7"><v>-1234.5</v></c><c r="I1" s="8"><v>45292.5</v></c><c r="J1" s="9"><v>3</v></c><c r="K1" s="10" t="inlineStr"><is><t>7a</t></is></c><c r="L1" s="11"><v>45292</v></c></row><row r="2"><c r="A2"><v>123456789012</v></c><c r="B2" s="1"><v>-1</v></c><c r="C2" s="2" t="b"><v>1</v></c><c r="D2" s="3" t="e"><v>#N/A</v></c><c r="E2" s="4" t="inlineStr"><is><t>text</t></is></c><c r="F2" s="1"/><c r="G2" s="6" t="inlineStr"><is><t>hidden</t></is></c></row></sheetData>"#,
    );
    let (mut runtime, _, sheet) = open(bytes);
    assert_shown(
        &mut runtime,
        sheet,
        "Text",
        &[
            ("A1", "0.333333333"),
            ("B1", "1/1/2024"),
            ("C1", "2024년 1월 1일"),
            ("D1", "-₩1,234,568"),
            ("E1", "12.34%"),
            ("F1", "12"),
            ("G1", ""),
            ("H1", " (1,234.50)"),
            ("I1", "1/1/2024 12:00"),
            ("K1", "No. 7a"),
            ("L1", "2024-01-01"),
            ("A2", "1.23457E+11"),
            ("B2", "########"),
            ("C2", "TRUE"),
            ("D2", "#N/A"),
            ("E2", "text"),
            ("F2", ""),
            ("G2", ""),
            ("Z9", ""),
        ],
    );
    assert_shown(
        &mut runtime,
        sheet,
        "NumberFormat",
        &[
            ("A1", "General"),
            ("B1:B2", "m/d/yyyy"),
            ("D1:D2", r"[$₩-412]#,##0;[Red]\-[$₩-412]#,##0"),
            ("E1", "0.00%"),
            ("Z9", "General"),
        ],
    );
    let mixed = range(&mut runtime, sheet, "A1:B1");
    for member in ["Text", "NumberFormat"] {
        assert_eq!(
            runtime.dispatch_get(mixed, member, &[]).expect(member),
            OmValue::Null
        );
    }

    let mut environment = runtime.environment().clone();
    environment.locale.date_order = crate::RuntimeDateOrder::YearMonthDay;
    runtime.set_environment(environment);
    assert_shown(
        &mut runtime,
        sheet,
        "Text",
        &[("B1", "2024-01-01"), ("I1", "2024-01-01 12:00")],
    );
}

#[test]
fn new_cells_take_the_format_of_their_row_or_column() {
    let bytes = workbook(
        &[0, 14, 10],
        "",
        r#"<cols><col min="2" max="3" width="12" style="1" customWidth="1"/></cols><sheetData><row r="1"><c r="B1"><v>1</v></c></row><row r="4" s="2" customFormat="1"/><row r="5" s="2"/></sheetData>"#,
    );
    let (mut runtime, workbook, sheet) = open(bytes);
    assert_shown(
        &mut runtime,
        sheet,
        "NumberFormat",
        &[
            ("A9", "General"),
            ("B1", "General"),
            ("B2:C3", "m/d/yyyy"),
            ("B4:D4", "0.00%"),
            ("D5", "General"),
        ],
    );
    for (address, member, value) in [
        ("C2", "Value2", OmValue::Number(45_292.0)),
        ("B3", "Formula", OmValue::Text("=C2+1".to_string())),
        ("C4", "Value2", OmValue::Number(0.5)),
        ("B1", "Value2", OmValue::Number(2.0)),
    ] {
        let cell = range(&mut runtime, sheet, address);
        runtime
            .dispatch_set(cell, member, value, &[])
            .expect(member);
    }
    let column = expect_object_handle(
        runtime
            .dispatch_get(sheet, "Columns", &[OmValue::Number(1.0)])
            .expect("Columns"),
    );
    runtime
        .dispatch_invoke(column, "Insert", &[])
        .expect("insert column");
    let row = expect_object_handle(
        runtime
            .dispatch_get(sheet, "Rows", &[OmValue::Number(2.0)])
            .expect("Rows"),
    );
    runtime
        .dispatch_invoke(row, "Insert", &[])
        .expect("insert row");
    runtime
        .dispatch_invoke(runtime.root_application(), "Calculate", &[])
        .expect("Calculate");
    let shown = [
        ("C1", "2"),
        ("D3", "1/1/2024"),
        ("C4", "1/2/2024"),
        ("D5", "50.00%"),
    ];
    let formats = [("C6:D9", "m/d/yyyy"), ("E5", "0.00%"), ("E9", "General")];
    assert_shown(&mut runtime, sheet, "Text", &shown);
    assert_shown(&mut runtime, sheet, "NumberFormat", &formats);

    let saved = save(&runtime, workbook);
    let xml = text(&saved, "xl/worksheets/sheet1.xml");
    assert!(xml.contains(r#"<c r="D3" s="1">"#), "{xml}");
    let (mut reopened, _, sheet) = open(saved.to_bytes().expect("bytes"));
    assert_shown(&mut reopened, sheet, "Text", &shown);
    assert_shown(&mut reopened, sheet, "NumberFormat", &formats);
}

#[test]
fn built_in_dates_follow_the_language_of_excel() {
    let row = [27, 31, 34, 14, 30]
        .iter()
        .enumerate()
        .map(|(index, _)| {
            let column = char::from(b'A' + index as u8);
            format!(r#"<c r="{column}1" s="{index}"><v>45292.75</v></c>"#)
        })
        .collect::<String>();
    let bytes = workbook(
        &[27, 31, 34, 14, 30],
        "",
        &format!(r#"<sheetData><row r="1">{row}</row></sheetData>"#),
    );
    let (mut runtime, _, sheet) = open(bytes);
    let mut show = |language, expected: [&str; 5]| {
        let mut environment = runtime.environment().clone();
        environment.locale.language = language;
        environment.locale.date_order = crate::RuntimeDateOrder::YearMonthDay;
        runtime.set_environment(environment);
        let expected = ["A1", "B1", "C1", "D1", "E1"]
            .into_iter()
            .zip(expected)
            .collect::<Vec<_>>();
        assert_shown(&mut runtime, sheet, "Text", &expected);
    };
    show(
        crate::RuntimeLanguage::Korean,
        [
            "2024年 01月 01日",
            "2024년 01월 01일",
            "2024-01-01",
            "2024-01-01",
            "01-01-24",
        ],
    );
    show(
        crate::RuntimeLanguage::Japanese,
        [
            "R6.1.1",
            "2024年1月1日",
            "2024年1月",
            "2024/01/01",
            "1/1/24",
        ],
    );
    show(
        crate::RuntimeLanguage::SimplifiedChinese,
        [
            "2024年1月",
            "2024年1月1日",
            "下午6时00分",
            "2024/1/1",
            "1-1-24",
        ],
    );
    show(
        crate::RuntimeLanguage::TraditionalChinese,
        [
            "113/1/1",
            "2024年1月1日",
            "下午06時00分",
            "2024/1/1",
            "1/1/24",
        ],
    );
}

#[test]
fn text_keeps_its_stored_value_where_no_source_says_what_excel_shows() {
    let bytes = workbook(
        &[0],
        "",
        r#"<sheetData><row r="1"><c r="A1"><v>45292</v></c><c r="B1" t="str"><f>TEXT(A1,"[$-411]mmm")</f><v>stored</v></c><c r="C1" t="str"><f>TEXT(A1,"[$-411]dddd")</f><v>stored</v></c></row></sheetData>"#,
    );
    let (mut runtime, _, sheet) = open(bytes);
    let application = runtime.root_application();
    runtime
        .dispatch_invoke(application, "CalculateFull", &[])
        .expect("CalculateFull");
    assert_shown(
        &mut runtime,
        sheet,
        "Text",
        &[("B1", "stored"), ("C1", "月曜日")],
    );
}
