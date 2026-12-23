//! Changes of the formats of cells, rows, and columns, read back from the same workbook and from
//! the file it saves.

use super::real_file_shapes::{OFFICE, add, edit, open, save, text};
use super::*;
use office_common::OmResult;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STYLES: &str = concat!(
    r#"<fonts count="2"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font><font><b/><sz val="14"/><name val="Arial"/></font></fonts>"#,
    r#"<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>"#,
    r#"<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right style="thick"><color rgb="FF0000FF"/></right><top/><bottom/><diagonal/></border></borders>"#,
    r#"<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>"#,
    r#"<cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>"#,
    r#"<xf numFmtId="14" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" quotePrefix="1"/>"#,
    r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>"#,
    r#"<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>"#
);

/// A workbook with the content of its one worksheet, and with styles 0 to 3 of `STYLES`.
fn workbook(worksheet: &str) -> Vec<u8> {
    let mut package = OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("package");
    add(
        &mut package,
        "xl/styles.xml",
        Some("application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"),
        &format!(r#"<styleSheet xmlns="{MAIN}">{STYLES}</styleSheet>"#),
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

/// Follows a path such as `B2:C3.Borders(9).Color` from a worksheet to the object of its last
/// member.
fn object<'a>(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    path: &'a str,
) -> (ObjectHandle, &'a str) {
    let mut steps = path.split('.');
    let address = steps.next().expect("address");
    let mut handle = expect_object_handle(
        runtime
            .dispatch_invoke(sheet, "Range", &[OmValue::Text(address.to_string())])
            .unwrap_or_else(|error| panic!("{path}: {error}")),
    );
    let mut steps = steps.peekable();
    while let Some(step) = steps.next() {
        if steps.peek().is_none() {
            return (handle, step);
        }
        let (member, args) = match step.split_once('(') {
            Some((member, index)) => {
                let index = index.trim_end_matches(')').parse().expect("index");
                (member, vec![OmValue::Number(index)])
            }
            None => (step, Vec::new()),
        };
        handle = expect_object_handle(
            runtime
                .dispatch_get(handle, member, &args)
                .unwrap_or_else(|error| panic!("{path}: {error}")),
        );
    }
    panic!("{path} names no member");
}

fn try_set(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    path: &str,
    value: OmValue,
) -> OmResult<()> {
    let (handle, member) = object(runtime, sheet, path);
    runtime.dispatch_set(handle, member, value, &[])
}

fn set(runtime: &mut ExcelRuntime, sheet: ObjectHandle, changes: &[(&str, OmValue)]) {
    for (path, value) in changes {
        try_set(runtime, sheet, path, value.clone())
            .unwrap_or_else(|error| panic!("{path}: {error}"));
    }
}

fn call(runtime: &mut ExcelRuntime, sheet: ObjectHandle, path: &str, args: &[OmValue]) -> OmValue {
    let (handle, member) = object(runtime, sheet, path);
    runtime
        .dispatch_invoke(handle, member, args)
        .unwrap_or_else(|error| panic!("{path}: {error}"))
}

fn assert_read(runtime: &mut ExcelRuntime, sheet: ObjectHandle, expected: &[(&str, OmValue)]) {
    let mut failures = Vec::new();
    for (path, expected) in expected {
        let (handle, member) = object(runtime, sheet, path);
        let actual = runtime
            .dispatch_get(handle, member, &[])
            .unwrap_or_else(|error| panic!("{path}: {error}"));
        if actual != *expected {
            failures.push(format!("{path}: expected {expected:?}, got {actual:?}"));
        }
    }
    assert!(failures.is_empty(), "{failures:#?}");
}

/// Checks what a workbook reads, then what the file that it saves reads.
fn assert_kept(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    sheet: ObjectHandle,
    expected: &[(&str, OmValue)],
) -> OpcPackage {
    assert_read(runtime, sheet, expected);
    let saved = save(runtime, workbook);
    let (mut reopened, _, sheet) = open(saved.to_bytes().expect("bytes"));
    assert_read(&mut reopened, sheet, expected);
    saved
}

fn n(value: impl Into<f64>) -> OmValue {
    OmValue::Number(value.into())
}

fn t(value: &str) -> OmValue {
    OmValue::Text(value.to_string())
}

const TRUE: OmValue = OmValue::Bool(true);
const FALSE: OmValue = OmValue::Bool(false);
const NULL: OmValue = OmValue::Null;
const NONE: i32 = -4142;
const AUTOMATIC: i32 = -4105;

#[test]
fn a_changed_format_reaches_the_file_and_leaves_other_cells_alone() {
    let (mut runtime, workbook, sheet) = open(workbook(
        r#"<sheetData><row r="1"><c r="A1" s="1"><v>45292</v></c><c r="B1" s="1"><v>45293</v></c><c r="C1"><v>3</v></c></row></sheetData>"#,
    ));
    assert_read(
        &mut runtime,
        sheet,
        &[
            ("A1.Font.Name", t("Arial")),
            ("A1.Font.Size", n(14)),
            ("A1.Font.Bold", TRUE),
            ("A1.Font.Color", n(0)),
            ("A1.Font.ColorIndex", n(AUTOMATIC)),
            ("C1.Font.ThemeColor", n(2)),
            ("A1:C1.Font.Bold", NULL),
            ("A1.Interior.Color", n(16_777_215)),
            ("A1.Interior.ColorIndex", n(NONE)),
            ("A1.Interior.Pattern", n(NONE)),
            ("A1.Locked", TRUE),
            ("A1.HorizontalAlignment", n(1)),
            ("A1.VerticalAlignment", n(-4107)),
            ("A1.Orientation", n(-4128)),
        ],
    );
    set(
        &mut runtime,
        sheet,
        &[
            ("A1.NumberFormat", t("yyyy-mm-dd")),
            ("A1.Font.Italic", TRUE),
            ("A1.Font.Underline", n(-4119)),
            ("A1.Font.Color", n(255)),
            ("A1.Interior.Color", n(65_535)),
            ("A1.HorizontalAlignment", n(-4108)),
            ("A1.VerticalAlignment", n(-4160)),
            ("A1.WrapText", TRUE),
            ("A1.Orientation", n(-45)),
            ("A1.Locked", FALSE),
            ("C1:D2.Font.Size", n(9.5)),
            ("C1:D2.Font.Name", t("맑은 고딕")),
            ("C1:D2.NumberFormat", t("0.00%")),
        ],
    );
    let expected = [
        ("A1.NumberFormat", t("yyyy-mm-dd")),
        ("A1.Text", t("2024-01-01")),
        ("A1.Font.Name", t("Arial")),
        ("A1.Font.FontStyle", t("Bold Italic")),
        ("A1.Font.Underline", n(-4119)),
        ("A1.Font.Color", n(255)),
        ("A1.Font.ColorIndex", n(3)),
        ("A1.Interior.Color", n(65_535)),
        ("A1.Interior.ColorIndex", n(6)),
        ("A1.Interior.Pattern", n(1)),
        ("A1.HorizontalAlignment", n(-4108)),
        ("A1.VerticalAlignment", n(-4160)),
        ("A1.WrapText", TRUE),
        ("A1.Orientation", n(-45)),
        ("A1.Locked", FALSE),
        ("B1.NumberFormat", t("m/d/yyyy")),
        ("B1.Font.Italic", FALSE),
        ("B1.Interior.Pattern", n(NONE)),
        ("B1.Locked", TRUE),
        ("C1:D2.Font.Size", n(9.5)),
        ("C1:D2.Font.Name", t("맑은 고딕")),
        ("C1.Text", t("300.00%")),
        ("D2.Font.Bold", FALSE),
        ("E1.Font.Size", n(11)),
    ];
    let saved = assert_kept(&mut runtime, workbook, sheet, &expected);
    let styles = text(&saved, "xl/styles.xml");
    // What the format does not name stays, and a format with a number of its own has no code.
    assert!(styles.contains(r#"quotePrefix="1""#), "{styles}");
    assert_eq!(styles.matches("<numFmt ").count(), 1, "{styles}");
    let source = STYLES
        .split(r#"<cellXfs count="4">"#)
        .nth(1)
        .and_then(|xfs| xfs.strip_suffix("</cellXfs>"))
        .expect("source formats");
    assert!(styles.contains(source), "{styles}");
}

#[test]
fn colors_and_patterns_follow_each_other() {
    let (mut runtime, workbook, sheet) = open(workbook("<sheetData/>"));
    set(
        &mut runtime,
        sheet,
        &[
            // A theme color with a tint, and a color that takes the tint away.
            ("A1.Interior.ThemeColor", n(5)),
            ("A1.Interior.TintAndShade", n(0.5)),
            ("A2.Interior.ThemeColor", n(5)),
            ("A2.Interior.TintAndShade", n(0.5)),
            ("A2.Interior.Color", n(255)),
            // A pattern keeps the color behind it.
            ("A3.Interior.Color", n(65_280)),
            ("A3.Interior.Pattern", n(-4125)),
            ("A3.Interior.PatternColor", n(16_711_680)),
            ("A4.Interior.ColorIndex", n(36)),
            ("A5.Interior.ColorIndex", n(3)),
            ("A5.Interior.ColorIndex", n(NONE)),
            ("A6.Interior.Pattern", n(1)),
            ("A7.Font.ColorIndex", n(5)),
            ("A8.Font.ThemeColor", n(1)),
            ("A9.Font.Color", n(1)),
            ("A9.Font.ColorIndex", n(AUTOMATIC)),
            ("A10.Font.Superscript", TRUE),
            ("A11.Font.Superscript", TRUE),
            ("A11.Font.Subscript", TRUE),
            ("A11.Font.Superscript", FALSE),
        ],
    );
    assert_kept(
        &mut runtime,
        workbook,
        sheet,
        &[
            ("A1.Interior.ThemeColor", n(5)),
            ("A1.Interior.TintAndShade", n(0.5)),
            ("A1.Interior.Pattern", n(1)),
            ("A2.Interior.ThemeColor", OmValue::Empty),
            ("A2.Interior.TintAndShade", n(0)),
            ("A2.Interior.Color", n(255)),
            ("A3.Interior.Color", n(65_280)),
            ("A3.Interior.Pattern", n(-4125)),
            ("A3.Interior.PatternColor", n(16_711_680)),
            ("A4.Interior.Color", n(10_092_543)),
            ("A4.Interior.ColorIndex", n(36)),
            ("A5.Interior.Pattern", n(NONE)),
            ("A6.Interior.Color", n(16_777_215)),
            ("A6.Interior.Pattern", n(1)),
            ("A6.Interior.ColorIndex", n(AUTOMATIC)),
            ("A7.Font.Color", n(16_711_680)),
            ("A8.Font.ThemeColor", n(1)),
            ("A9.Font.ColorIndex", n(AUTOMATIC)),
            ("A10.Font.Superscript", TRUE),
            ("A11.Font.Subscript", TRUE),
            ("A11.Font.Superscript", FALSE),
        ],
    );
}

#[test]
fn whole_rows_columns_and_sheets_store_no_cells() {
    let (mut runtime, workbook, sheet) = open(workbook(
        r#"<cols><col min="3" max="3" width="12.7109375" style="3" customWidth="1"/></cols><sheetData><row r="2" s="1" customFormat="1"><c r="A2" s="1"><v>1</v></c></row><row r="5"><c r="C5"><v>2</v></c></row></sheetData>"#,
    ));
    set(
        &mut runtime,
        sheet,
        &[
            ("A1:XFD1048576.Font.Name", t("Arial")),
            ("B:D.WrapText", TRUE),
            ("4:4.Interior.Color", n(255)),
        ],
    );
    let expected = [
        ("A1:XFD1048576.Font.Name", t("Arial")),
        ("A1:XFD1048576.WrapText", NULL),
        ("B:D.WrapText", TRUE),
        ("C5.WrapText", TRUE),
        ("C5.NumberFormat", t("General")),
        ("C7.NumberFormat", t("0.00%")),
        ("C2.NumberFormat", t("m/d/yyyy")),
        ("A2.Font.Size", n(14)),
        ("XFD4.Interior.Color", n(255)),
        ("C4.NumberFormat", t("0.00%")),
        ("C4.WrapText", TRUE),
        ("E5.WrapText", FALSE),
        ("A1:XFD1048576.Text", NULL),
    ];
    let saved = assert_kept(&mut runtime, workbook, sheet, &expected);
    let xml = text(&saved, "xl/worksheets/sheet1.xml");
    assert!(xml.matches("<c ").count() < 12, "{xml}");

    call(&mut runtime, sheet, "A1:XFD1048576.ClearFormats", &[]);
    let saved = assert_kept(
        &mut runtime,
        workbook,
        sheet,
        &[
            ("A1:XFD1048576.Font.Name", t("Calibri")),
            ("A1:XFD1048576.NumberFormat", t("General")),
            ("C5.Value2", n(2)),
        ],
    );
    let xml = text(&saved, "xl/worksheets/sheet1.xml");
    assert_eq!(xml.matches("<c ").count(), 2, "{xml}");
}

#[test]
fn borders_are_shared_with_the_next_cell() {
    let (mut runtime, workbook, sheet) = open(workbook(
        r#"<sheetData><row r="2"><c r="F2" s="2"/></row></sheetData>"#,
    ));
    set(
        &mut runtime,
        sheet,
        &[
            ("B2:C4.Borders.LineStyle", n(1)),
            ("B2:C4.Borders(9).Weight", n(-4138)),
            ("B2:C4.Borders(9).Color", n(255)),
            ("B2:C4.Borders(5).LineStyle", n(-4115)),
        ],
    );
    let grid = [
        ("B2:C4.Borders.LineStyle", n(1)),
        ("B2:C4.Borders.Weight", NULL),
        ("B2:C4.Borders(11).LineStyle", n(1)),
        ("B2:C4.Borders(12).Weight", n(2)),
        ("B2:C4.Borders(9).Weight", n(-4138)),
        ("B2:C4.Borders(9).Color", n(255)),
        ("B2:C4.Borders(6).LineStyle", n(NONE)),
        ("C3.Borders(5).LineStyle", n(-4115)),
        ("C3.Borders(7).LineStyle", n(1)),
        ("C3.Borders(4).Weight", n(2)),
        // The cells around the range show the lines at its edges.
        ("A3.Borders(10).LineStyle", n(1)),
        ("C5.Borders(8).Weight", n(-4138)),
        ("D3.Borders(7).LineStyle", n(1)),
        ("D3.Borders(10).LineStyle", n(NONE)),
        ("E9.Borders.LineStyle", n(NONE)),
        ("E9.Borders.ColorIndex", n(NONE)),
        ("E9.Borders(12).LineStyle", n(NONE)),
    ];
    let saved = assert_kept(&mut runtime, workbook, sheet, &grid);
    // A grid is one format, not one for each side of it.
    let styles = text(&saved, "xl/styles.xml");
    assert!(styles.contains(r#"<cellXfs count="9">"#), "{styles}");

    // The cell to the right of F2 changes the line that only F2 states, and then removes it.
    assert_read(
        &mut runtime,
        sheet,
        &[
            ("G2.Borders(7).Weight", n(4)),
            ("G2.Borders(7).Color", n(16_711_680)),
        ],
    );
    set(&mut runtime, sheet, &[("G2.Borders(7).Color", n(255))]);
    assert_kept(
        &mut runtime,
        workbook,
        sheet,
        &[
            ("F2.Borders(10).Weight", n(4)),
            ("F2.Borders(10).Color", n(255)),
            ("G2.Borders(7).Color", n(255)),
        ],
    );
    set(
        &mut runtime,
        sheet,
        &[
            ("F2.Borders(10).LineStyle", n(NONE)),
            ("B2:C4.Borders(5).LineStyle", n(NONE)),
            ("B2:C4.Borders.LineStyle", n(NONE)),
        ],
    );
    let saved = assert_kept(
        &mut runtime,
        workbook,
        sheet,
        &[
            ("A1:H9.Borders.LineStyle", n(NONE)),
            ("A1:H9.Borders(5).LineStyle", n(NONE)),
        ],
    );
    let xml = text(&saved, "xl/worksheets/sheet1.xml");
    assert!(xml.contains("<sheetData"), "{xml}");
}

#[test]
fn the_borders_of_a_whole_sheet_take_no_cells() {
    let (mut runtime, workbook, sheet) = open(workbook(
        r#"<sheetData><row r="2"><c r="B2" s="2"/></row></sheetData>"#,
    ));
    set(
        &mut runtime,
        sheet,
        &[
            ("A:XFD.Borders.LineStyle", n(1)),
            ("3:3.Borders(9).LineStyle", n(-4119)),
        ],
    );
    let saved = assert_kept(
        &mut runtime,
        workbook,
        sheet,
        &[
            ("A1:XFD2.Borders(12).LineStyle", n(1)),
            ("A5:C9.Borders.LineStyle", n(1)),
            ("Q3.Borders(9).LineStyle", n(-4119)),
            ("Q4.Borders(8).LineStyle", n(-4119)),
        ],
    );
    let xml = text(&saved, "xl/worksheets/sheet1.xml");
    assert!(xml.matches("<c ").count() < 20, "{xml}");
}

#[test]
fn sizes_and_hidden_rows_and_columns_survive_edits() {
    let (mut runtime, workbook, sheet) = open(workbook(
        r#"<sheetFormatPr defaultRowHeight="15"/><cols><col min="3" max="5" width="20.7109375" customWidth="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="3" ht="21" hidden="1"><c r="A3"><v>3</v></c></row><row r="4" ht="18.75"><c r="A4"><v>4</v></c></row></sheetData>"#,
    ));
    assert_read(
        &mut runtime,
        sheet,
        &[
            ("A1.RowHeight", n(15)),
            ("A3.RowHeight", n(0)),
            ("A4.RowHeight", n(18.75)),
            ("A1:A4.RowHeight", NULL),
            ("C:E.ColumnWidth", n(20)),
            ("A1.ColumnWidth", n(8.43)),
            ("B1:C1.ColumnWidth", NULL),
            ("3:3.Hidden", TRUE),
            ("2:4.Hidden", NULL),
            ("C:C.Hidden", FALSE),
        ],
    );
    set(
        &mut runtime,
        sheet,
        &[
            ("A6:B7.RowHeight", n(30.2)),
            ("D1.ColumnWidth", n(10)),
            ("E:F.EntireColumn.Hidden", TRUE),
            ("A3.EntireRow.Hidden", FALSE),
            ("8:8.Hidden", TRUE),
            // A row that fits its text is fitted again.
            ("A4.Font.Size", n(20)),
        ],
    );
    let expected = [
        ("6:7.RowHeight", n(30)),
        ("C1.ColumnWidth", n(20)),
        ("D1.ColumnWidth", n(10)),
        ("E1:F1.ColumnWidth", n(0)),
        ("G1.ColumnWidth", n(8.43)),
        ("E:F.Hidden", TRUE),
        ("3:3.Hidden", FALSE),
        ("A3.RowHeight", n(21)),
        ("8:8.Hidden", TRUE),
        ("9:9.Hidden", FALSE),
    ];
    let saved = assert_kept(&mut runtime, workbook, sheet, &expected);
    let xml = text(&saved, "xl/worksheets/sheet1.xml");
    assert!(xml.contains(r#"<row r="4"><c r="A4""#), "{xml}");
    assert!(
        xml.contains(r#"<col min="5" max="5" width="20.7109375" customWidth="1" hidden="1"/>"#),
        "{xml}"
    );

    call(&mut runtime, sheet, "2:2.Insert", &[]);
    call(&mut runtime, sheet, "C:C.Delete", &[]);
    assert_kept(
        &mut runtime,
        workbook,
        sheet,
        &[
            ("7:8.RowHeight", n(30)),
            ("9:9.Hidden", TRUE),
            ("8:8.Hidden", FALSE),
            ("C1.ColumnWidth", n(10)),
            ("D:E.Hidden", TRUE),
            ("F:F.Hidden", FALSE),
        ],
    );
    set(
        &mut runtime,
        sheet,
        &[
            ("A:XFD.EntireRow.Hidden", FALSE),
            ("A:XFD.EntireColumn.Hidden", FALSE),
            ("A:XFD.RowHeight", n(24)),
        ],
    );
    assert_kept(
        &mut runtime,
        workbook,
        sheet,
        &[
            ("A:XFD.EntireRow.Hidden", FALSE),
            ("A:XFD.EntireColumn.Hidden", FALSE),
            ("A:XFD.RowHeight", n(24)),
            ("D1.ColumnWidth", n(20)),
        ],
    );
}

#[test]
fn merged_cells_keep_the_first_value_and_their_edges() {
    let (mut runtime, workbook, sheet) = open(workbook(
        r#"<sheetData><row r="2"><c r="C2"><v>5</v></c></row><row r="3"><c r="B3" s="1"><v>6</v></c><c r="C3" s="2"/></row><row r="7"><c r="A7"><v>1</v></c><c r="B7"><v>2</v></c></row><row r="8"><c r="B8"><v>3</v></c></row></sheetData>"#,
    ));
    set(&mut runtime, sheet, &[("B2.Interior.Color", n(255))]);
    call(&mut runtime, sheet, "B2:C3.Merge", &[]);
    call(&mut runtime, sheet, "A7:B8.Merge", &[TRUE]);
    let expected = [
        ("B2.Value2", n(5)),
        ("C2.Value2", OmValue::Empty),
        ("B3.Value2", OmValue::Empty),
        ("B2:C3.MergeCells", TRUE),
        ("C3.MergeCells", TRUE),
        ("A1:B2.MergeCells", NULL),
        ("A1.MergeCells", FALSE),
        ("B2:C3.Interior.Color", n(255)),
        ("B2:C3.NumberFormat", t("General")),
        ("B2:C3.Borders(10).LineStyle", NULL),
        ("C3.Borders(10).Weight", n(4)),
        ("A7.Value2", n(1)),
        ("B7.Value2", OmValue::Empty),
        ("A8.Value2", n(3)),
        ("A7:B8.MergeCells", TRUE),
    ];
    let saved = assert_kept(&mut runtime, workbook, sheet, &expected);
    let xml = text(&saved, "xl/worksheets/sheet1.xml");
    assert!(
        xml.contains(
            r#"<mergeCells count="3"><mergeCell ref="B2:C3"/><mergeCell ref="A7:B7"/><mergeCell ref="A8:B8"/></mergeCells>"#
        ),
        "{xml}"
    );
    let (cell, member) = object(&mut runtime, sheet, "C3.MergeArea");
    let area = expect_object_handle(runtime.dispatch_get(cell, member, &[]).expect("MergeArea"));
    assert_eq!(
        runtime.dispatch_get(area, "Address", &[]).expect("Address"),
        t("$B$2:$C$3")
    );
    let error = try_set(&mut runtime, sheet, "C3:D3.MergeCells", TRUE).expect_err("cut merge");
    assert_eq!(error.code, OmErrorCode::InvalidState);

    call(&mut runtime, sheet, "1:1.Insert", &[]);
    call(&mut runtime, sheet, "C4.UnMerge", &[]);
    let saved = assert_kept(
        &mut runtime,
        workbook,
        sheet,
        &[
            ("B3:C4.MergeCells", FALSE),
            ("B4.Interior.Color", n(255)),
            ("A8:B8.MergeCells", TRUE),
        ],
    );
    call(&mut runtime, sheet, "A1:C20.ClearFormats", &[]);
    assert!(text(&saved, "xl/worksheets/sheet1.xml").contains("mergeCells"));
    let saved = save(&runtime, workbook);
    assert!(!text(&saved, "xl/worksheets/sheet1.xml").contains("mergeCell"));
}

#[test]
fn inserted_rows_and_columns_take_the_format_beside_them() {
    let source = r#"<cols><col min="2" max="2" width="20.7109375" style="3" customWidth="1"/></cols><sheetData><row r="1" s="1" customFormat="1" ht="30" customHeight="1"><c r="A1" s="1"><v>1</v></c><c r="B1" s="2"><v>2</v></c></row><row r="2"><c r="A2" s="3"><v>3</v></c><c r="B2"><v>4</v></c></row></sheetData>"#;
    let (mut runtime, handle, sheet) = open(workbook(source));
    call(&mut runtime, sheet, "2:3.Insert", &[]);
    call(&mut runtime, sheet, "C:C.Insert", &[]);
    assert_kept(
        &mut runtime,
        handle,
        sheet,
        &[
            ("2:3.RowHeight", n(30)),
            ("A2:A3.Font.Bold", TRUE),
            ("Z3.Font.Bold", TRUE),
            ("B3.Borders(10).Weight", n(4)),
            ("A4.NumberFormat", t("0.00%")),
            ("C1.ColumnWidth", n(20)),
            ("C9.NumberFormat", t("0.00%")),
            ("C2.Borders(10).Weight", n(4)),
            ("C4.NumberFormat", t("General")),
            ("D1.ColumnWidth", n(8.43)),
        ],
    );

    let (mut runtime, handle, sheet) = open(workbook(source));
    call(&mut runtime, sheet, "1:1.Insert", &[]);
    call(&mut runtime, sheet, "A3.Insert", &[n(-4121)]);
    assert_kept(
        &mut runtime,
        handle,
        sheet,
        &[
            ("A1.Font.Bold", FALSE),
            ("A1.RowHeight", n(15)),
            ("A3.Font.Bold", TRUE),
            ("A3.Value2", OmValue::Empty),
            ("A4.NumberFormat", t("0.00%")),
        ],
    );
}

#[test]
fn refused_formats_change_nothing() {
    let (mut runtime, workbook, sheet) = open(workbook(
        r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#,
    ));
    for (path, value, code) in [
        (
            "A1.NumberFormat",
            t("[Purple]0"),
            OmErrorCode::InvalidArgument,
        ),
        ("A1.NumberFormat", n(1), OmErrorCode::TypeMismatch),
        ("A1.Font.Size", n(410), OmErrorCode::InvalidArgument),
        ("A1.Font.Color", n(-1), OmErrorCode::InvalidArgument),
        ("A1.Font.ColorIndex", n(57), OmErrorCode::InvalidArgument),
        ("A1.Font.Shadow", TRUE, OmErrorCode::Unsupported),
        ("A1.Borders(9).Weight", n(3), OmErrorCode::InvalidArgument),
        ("A1.HorizontalAlignment", n(2), OmErrorCode::InvalidArgument),
        ("A1.Orientation", n(91), OmErrorCode::InvalidArgument),
        ("A1.RowHeight", n(410), OmErrorCode::InvalidArgument),
        ("A1.ColumnWidth", n(256), OmErrorCode::InvalidArgument),
        ("A1.Hidden", TRUE, OmErrorCode::InvalidArgument),
        ("A1:XFC1048575.WrapText", TRUE, OmErrorCode::Unsupported),
    ] {
        let error = try_set(&mut runtime, sheet, path, value).expect_err(path);
        assert_eq!(error.code, code, "{path}: {error}");
    }
    assert_eq!(
        runtime
            .dispatch_get(workbook.0, "Saved", &[])
            .expect("Saved"),
        TRUE
    );
}

/// Opens a second workbook next to the first and returns its worksheet.
fn open_second(runtime: &mut ExcelRuntime, bytes: Vec<u8>) -> (WorkbookHandle, ObjectHandle) {
    let workbook = runtime
        .open_workbook(OpenWorkbookSpec {
            bytes,
            format_hint: None,
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .expect("second workbook");
    let sheet = expect_object_handle(
        runtime
            .dispatch_get(runtime.root_application(), "ActiveSheet", &[])
            .expect("ActiveSheet"),
    );
    (workbook, sheet)
}

fn copy(runtime: &mut ExcelRuntime, from: (ObjectHandle, &str), to: (ObjectHandle, &str)) {
    let target = expect_object_handle(
        runtime
            .dispatch_invoke(to.0, "Range", &[t(to.1)])
            .expect("destination"),
    );
    call(runtime, from.0, from.1, &[OmValue::Object(target)]);
}

#[test]
fn formats_go_with_cells_to_another_workbook() {
    let (mut runtime, source_book, source) = open(workbook(
        r#"<cols><col min="3" max="3" width="20.7109375" style="3" customWidth="1"/></cols><sheetData><row r="1" ht="30" customHeight="1"><c r="A1" s="1"><v>45292</v></c><c r="B1" s="2"><v>2</v></c><c r="C1" s="3"><v>0.5</v></c></row><row r="2"><c r="A2"><v>7</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells>"#,
    ));
    set(
        &mut runtime,
        source,
        &[
            ("B2.Interior.ColorIndex", n(36)),
            ("A1.NumberFormat", t("yyyy-mm-dd")),
        ],
    );
    let (book, sheet) = open_second(&mut runtime, synthetic_workbook_bytes());
    set(&mut runtime, sheet, &[("F9.Interior.Color", n(255))]);
    copy(&mut runtime, (source, "A1:C3.Copy"), (sheet, "E7"));
    let copied = [
        ("E7.Text", t("2024-01-01")),
        ("E7.Font.Name", t("Arial")),
        ("E7.Font.Bold", TRUE),
        ("F7.Borders(10).Weight", n(4)),
        ("F7.Borders(10).Color", n(16_711_680)),
        ("G7.Text", t("50.00%")),
        // The column gives this cell its format, and the source has none for this one.
        ("G9.NumberFormat", t("0.00%")),
        ("F9.Interior.Pattern", n(NONE)),
        ("E8:F8.MergeCells", TRUE),
        ("F8.Interior.Color", n(10_092_543)),
        ("A1.Font.Bold", FALSE),
    ];
    assert_kept(&mut runtime, book, sheet, &copied);

    // Whole rows and columns bring their sizes, and no cells of their own.
    copy(&mut runtime, (source, "C:C.Copy"), (sheet, "J:J"));
    copy(&mut runtime, (source, "1:1.Copy"), (sheet, "20:20"));
    let saved = assert_kept(
        &mut runtime,
        book,
        sheet,
        &[
            ("J1.ColumnWidth", n(20)),
            ("J1:J19.NumberFormat", t("0.00%")),
            ("20:20.RowHeight", n(30)),
            ("A20.Text", t("2024-01-01")),
            ("J20.NumberFormat", t("General")),
            ("C20.NumberFormat", t("0.00%")),
            ("K20.NumberFormat", t("General")),
        ],
    );
    let xml = text(&saved, "xl/worksheets/sheet1.xml");
    assert!(xml.matches("<c ").count() < 40, "{xml}");
    assert_kept(
        &mut runtime,
        source_book,
        source,
        &[("A1.Text", t("2024-01-01")), ("A2:B2.MergeCells", TRUE)],
    );
}

#[test]
fn special_pastes_carry_only_what_they_name() {
    let (mut runtime, workbook, sheet) = open(workbook(
        r#"<sheetData><row r="1"><c r="A1" s="1"><v>45292</v></c><c r="B1" s="2"><v>2</v></c><c r="C1"/></row></sheetData>"#,
    ));
    set(
        &mut runtime,
        sheet,
        &[
            ("A5:C9.Interior.Color", n(255)),
            ("A5:C9.Borders.LineStyle", n(-4119)),
        ],
    );
    let mut paste = |row: u32, kind: i32| {
        call(&mut runtime, sheet, "A1:C1.Copy", &[]);
        call(
            &mut runtime,
            sheet,
            &format!("A{row}.PasteSpecial"),
            &[n(kind)],
        );
    };
    paste(5, -4122);
    paste(6, 7);
    paste(7, 12);
    paste(8, -4163);
    assert_kept(
        &mut runtime,
        workbook,
        sheet,
        &[
            // Formats.
            ("A5.Value2", OmValue::Empty),
            ("A5.Font.Bold", TRUE),
            ("A5.Interior.Pattern", n(NONE)),
            ("C5.Interior.Pattern", n(NONE)),
            ("B5.Borders(10).Weight", n(4)),
            // All except borders.
            ("A6.Value2", n(45_292)),
            ("A6.Font.Bold", TRUE),
            ("A6.Interior.Pattern", n(NONE)),
            ("A6:C6.Borders(12).LineStyle", n(NONE)),
            ("B6.Borders(10).LineStyle", n(-4119)),
            // Values and number formats.
            ("A7.Text", t("1/1/2024")),
            ("A7.Font.Bold", FALSE),
            ("A7:C7.Interior.Color", n(255)),
            ("C7.NumberFormat", t("General")),
            // Values.
            ("A8.Text", t("45292")),
            ("A8:C8.Interior.Color", n(255)),
        ],
    );
}

#[test]
fn a_cut_leaves_no_format_behind() {
    let source = r#"<cols><col min="1" max="1" width="9.140625" style="3"/></cols><sheetData><row r="1"><c r="A1" s="1"><v>1</v></c><c r="B1" s="2"><v>2</v></c></row><row r="2"><c r="A2" s="1"/></row></sheetData><mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells>"#;
    let (mut runtime, handle, sheet) = open(workbook(source));
    copy(&mut runtime, (sheet, "A1:B2.Cut"), (sheet, "B2"));
    let moved = [
        ("A1.Value2", OmValue::Empty),
        ("A1:B1.Font.Bold", FALSE),
        ("A1:A2.NumberFormat", t("General")),
        ("A3.NumberFormat", t("0.00%")),
        ("B2.Value2", n(1)),
        ("B2.Font.Bold", TRUE),
        ("C2.Value2", n(2)),
        ("C2.Borders(10).Weight", n(4)),
        ("B3:C3.MergeCells", TRUE),
        ("A2.MergeCells", FALSE),
    ];
    assert_kept(&mut runtime, handle, sheet, &moved);

    let (mut runtime, source_book, first) = open(workbook(source));
    let (book, second) = open_second(&mut runtime, synthetic_workbook_bytes());
    copy(&mut runtime, (first, "A1:B2.Cut"), (second, "D5"));
    assert_kept(
        &mut runtime,
        book,
        second,
        &[
            ("D5.Font.Bold", TRUE),
            ("D5.Value2", n(1)),
            ("D6:E6.MergeCells", TRUE),
        ],
    );
    assert_kept(
        &mut runtime,
        source_book,
        first,
        &[
            ("A1.Font.Bold", FALSE),
            ("A1.Value2", OmValue::Empty),
            ("A2:B2.MergeCells", FALSE),
        ],
    );
}

#[test]
fn fills_carry_the_format_of_blank_cells_too() {
    let (mut runtime, workbook, sheet) = open(workbook(
        r#"<cols><col min="1" max="1" width="9.140625" style="3"/></cols><sheetData><row r="1"><c r="B1" s="1"/><c r="C1" s="1"><v>5</v></c></row><row r="2"><c r="C2" s="2"><v>6</v></c></row></sheetData>"#,
    ));
    call(&mut runtime, sheet, "A1:B1.FillRight", &[]);
    call(&mut runtime, sheet, "B1:C2.FillUp", &[]);
    assert_kept(
        &mut runtime,
        workbook,
        sheet,
        &[
            ("B1.NumberFormat", t("General")),
            ("B1.Font.Bold", FALSE),
            ("C1.Value2", n(6)),
            ("C1.Borders(10).Weight", n(4)),
        ],
    );
    call(&mut runtime, sheet, "A5:B5.FillRight", &[]);
    assert_kept(
        &mut runtime,
        workbook,
        sheet,
        &[
            ("B5.NumberFormat", t("0.00%")),
            ("B5.Value2", OmValue::Empty),
        ],
    );
}

#[test]
fn whole_sheets_can_be_copied() {
    let (mut runtime, workbook, sheet) = open(workbook(
        r#"<cols><col min="2" max="16384" width="9.140625" style="3"/></cols><sheetData><row r="1" s="1" customFormat="1"><c r="A1" s="1"><v>1</v></c></row><row r="4"><c r="B4" s="2"><v>2</v></c></row></sheetData>"#,
    ));
    set(&mut runtime, sheet, &[("D9.Value2", n(9))]);
    let (book, second) = open_second(&mut runtime, synthetic_workbook_bytes());
    set(&mut runtime, second, &[("7:7.Interior.Color", n(255))]);
    copy(
        &mut runtime,
        (sheet, "A:XFD.Copy"),
        (second, "A1:XFD1048576"),
    );
    assert_kept(
        &mut runtime,
        book,
        second,
        &[
            ("A1:XFD1.Font.Bold", TRUE),
            ("C9.NumberFormat", t("0.00%")),
            ("D9.Value2", n(9)),
            ("7:7.Interior.Pattern", n(NONE)),
            ("B4.Borders(10).Weight", n(4)),
        ],
    );
    call(&mut runtime, sheet, "A:B.Copy", &[]);
    call(&mut runtime, sheet, "F:G.PasteSpecial", &[n(-4163)]);
    assert_kept(
        &mut runtime,
        workbook,
        sheet,
        &[("F1.Value2", n(1)), ("G4.Value2", n(2))],
    );
}

#[test]
fn an_empty_cell_element_has_the_default_format_in_a_styled_row_or_column() {
    let (mut runtime, workbook, sheet) = open(workbook(
        r#"<cols><col min="4" max="4" width="9.140625" style="3"/></cols><sheetData><row r="1" s="1" customFormat="1"><c r="A1"/><c r="B1" s="2"/></row><row r="2"><c r="D2"/><c r="E2"/></row></sheetData>"#,
    ));
    let expected = [
        ("A1.Font.Bold", FALSE),
        ("C1.Font.Bold", TRUE),
        ("D2.NumberFormat", t("General")),
        ("D3.NumberFormat", t("0.00%")),
    ];
    assert_kept(&mut runtime, workbook, sheet, &expected);
    set(&mut runtime, sheet, &[("A1:D3.WrapText", TRUE)]);
    assert_kept(&mut runtime, workbook, sheet, &expected);
    set(&mut runtime, sheet, &[("D2.Value2", n(0.5))]);
    assert_kept(&mut runtime, workbook, sheet, &[("D2.Text", t("0.5"))]);
}
