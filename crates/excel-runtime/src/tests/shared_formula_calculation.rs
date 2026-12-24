use super::*;

const SHARED_FORMULA_SHEET: &str = r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>2</v></c><c r="C1"><f t="shared" ref="C1:D2" si="1">$A$1+A1</f><v>2</v></c><c r="D1"><f t="shared" si="1"/><v>3</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c><c r="C2"><f t="shared" si="1"/><v>3</v></c></row><row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/><v>6</v></c></row></sheetData></worksheet>"#;

fn open_shared_formula_workbook(bytes: Vec<u8>) -> (ExcelRuntime, WorkbookHandle, ObjectHandle) {
    let mut runtime = ExcelRuntime::new();
    let workbook = runtime
        .open_workbook(OpenWorkbookSpec {
            bytes,
            format_hint: Some(FileFormat::Xlsx),
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .expect("open shared formula workbook");
    let active_sheet = expect_object_handle(
        runtime
            .dispatch_get(runtime.root_application(), "ActiveSheet", &[])
            .expect("ActiveSheet"),
    );
    (runtime, workbook, active_sheet)
}

fn shared_formula_workbook_bytes() -> Vec<u8> {
    let mut package =
        OpcPackage::from_bytes(&synthetic_workbook_bytes()).expect("base shared formula package");
    package
        .replace_part_bytes(
            "xl/worksheets/sheet1.xml",
            SHARED_FORMULA_SHEET.as_bytes().to_vec(),
        )
        .expect("replace shared formula worksheet");
    package.to_bytes().expect("shared formula package bytes")
}

fn range(runtime: &mut ExcelRuntime, sheet: ObjectHandle, address: &str) -> ObjectHandle {
    expect_object_handle(
        runtime
            .dispatch_invoke(sheet, "Range", &[OmValue::Text(address.to_string())])
            .unwrap_or_else(|error| panic!("Range({address}): {error:?}")),
    )
}

fn value2(runtime: &mut ExcelRuntime, sheet: ObjectHandle, address: &str) -> f64 {
    let cell = range(runtime, sheet, address);
    expect_number(
        runtime
            .dispatch_get(cell, "Value2", &[])
            .unwrap_or_else(|error| panic!("{address} Value2: {error:?}")),
    )
}

fn formula(runtime: &mut ExcelRuntime, sheet: ObjectHandle, address: &str) -> String {
    let cell = range(runtime, sheet, address);
    match runtime
        .dispatch_get(cell, "Formula", &[])
        .unwrap_or_else(|error| panic!("{address} Formula: {error:?}"))
    {
        OmValue::Empty => String::new(),
        OmValue::Number(number) => number.to_string(),
        value => expect_text(value),
    }
}

#[test]
fn shared_formula_children_expose_and_calculate_their_translated_formula() {
    let (mut runtime, workbook, sheet) =
        open_shared_formula_workbook(shared_formula_workbook_bytes());
    for (address, expected) in [
        ("B1", "=A1*2"),
        ("B2", "=A2*2"),
        ("B3", "=A3*2"),
        ("C1", "=$A$1+A1"),
        ("D1", "=$A$1+B1"),
        ("C2", "=$A$1+A2"),
    ] {
        assert_eq!(formula(&mut runtime, sheet, address), expected, "{address}");
    }
    assert!(
        expect_bool(
            runtime
                .dispatch_get(workbook.0, "Saved", &[])
                .expect("Workbook.Saved after open")
        ),
        "expanding shared children must not dirty a freshly opened workbook"
    );

    for (address, value) in [("A1", 10.0), ("A2", 20.0), ("A3", 30.0)] {
        let cell = range(&mut runtime, sheet, address);
        runtime
            .dispatch_set(cell, "Value2", OmValue::Number(value), &[])
            .unwrap_or_else(|error| panic!("set {address}: {error:?}"));
    }
    runtime
        .dispatch_invoke(runtime.root_application(), "Calculate", &[])
        .expect("calculate shared formulas");
    for (address, expected) in [
        ("B1", 20.0),
        ("B2", 40.0),
        ("B3", 60.0),
        ("C1", 20.0),
        ("C2", 30.0),
        ("D1", 30.0),
    ] {
        assert_eq!(value2(&mut runtime, sheet, address), expected, "{address}");
    }

    let saved = runtime
        .save_workbook(
            workbook,
            SaveWorkbookSpec {
                format: FileFormat::Xlsx,
                profile: ExcelProfile::Excel365,
                lossless: true,
            },
        )
        .expect("save calculated shared formulas");
    let saved_package = OpcPackage::from_bytes(&saved).expect("saved package");
    let sheet_xml = String::from_utf8(
        saved_package
            .part("xl/worksheets/sheet1.xml")
            .expect("saved worksheet")
            .bytes
            .to_vec(),
    )
    .expect("saved worksheet utf-8");
    for expected in [
        r#"<c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>20</v></c>"#,
        r#"<c r="B2"><f t="shared" si="0"/><v>40</v></c>"#,
        r#"<c r="B3"><f t="shared" si="0"/><v>60</v></c>"#,
        r#"<c r="C2"><f t="shared" si="1"/><v>30</v></c>"#,
        r#"<c r="D1"><f t="shared" si="1"/><v>30</v></c>"#,
    ] {
        assert!(
            sheet_xml.contains(expected),
            "missing {expected} in:\n{sheet_xml}"
        );
    }

    let (mut reopened, _, reopened_sheet) = open_shared_formula_workbook(saved);
    assert_eq!(formula(&mut reopened, reopened_sheet, "B3"), "=A3*2");
    assert_eq!(value2(&mut reopened, reopened_sheet, "B3"), 60.0);
}

fn insert_rows(runtime: &mut ExcelRuntime, sheet: ObjectHandle, address: &str) {
    let target = range(runtime, sheet, address);
    runtime
        .dispatch_invoke(
            target,
            "Insert",
            &[OmValue::Number(f64::from(crate::XL_SHIFT_DOWN))],
        )
        .unwrap_or_else(|error| panic!("{address}.Insert: {error:?}"));
}

fn saved_sheet(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> String {
    let saved = runtime
        .save_workbook(
            workbook,
            SaveWorkbookSpec {
                format: FileFormat::Xlsx,
                profile: ExcelProfile::Excel365,
                lossless: true,
            },
        )
        .expect("save shared formula workbook");
    String::from_utf8(
        OpcPackage::from_bytes(&saved)
            .expect("saved package")
            .part("xl/worksheets/sheet1.xml")
            .expect("sheet")
            .bytes
            .to_vec(),
    )
    .expect("sheet utf-8")
}

#[test]
fn whole_row_shifts_unshare_moved_shared_formulas() {
    let (mut runtime, workbook, sheet) =
        open_shared_formula_workbook(shared_formula_workbook_bytes());
    insert_rows(&mut runtime, sheet, "A2:XFD2");
    for (address, expected) in [
        ("B1", "=A1*2"),
        ("B3", "=A3*2"),
        ("B4", "=A4*2"),
        ("C1", "=$A$1+A1"),
        ("D1", "=$A$1+B1"),
        ("C3", "=$A$1+A3"),
    ] {
        assert_eq!(formula(&mut runtime, sheet, address), expected, "{address}");
    }
    runtime
        .calculate_workbook_with_report(workbook)
        .expect("calculate unshared formulas");
    assert_eq!(value2(&mut runtime, sheet, "B4"), 6.0);
    assert_eq!(value2(&mut runtime, sheet, "C3"), 3.0);
    let sheet_xml = saved_sheet(&runtime, workbook);
    assert!(!sheet_xml.contains(r#"t="shared""#), "{sheet_xml}");
    for expected in [
        r#"<c r="B3"><f>A3*2</f>"#,
        r#"<c r="B4"><f>A4*2</f>"#,
        r#"<c r="D1"><f>$A$1+B1</f>"#,
    ] {
        assert!(
            sheet_xml.contains(expected),
            "missing {expected} in:\n{sheet_xml}"
        );
    }
}

#[test]
fn whole_row_shifts_keep_untouched_shared_formulas_shared() {
    let (mut runtime, workbook, sheet) =
        open_shared_formula_workbook(shared_formula_workbook_bytes());
    insert_rows(&mut runtime, sheet, "A10:XFD10");
    let sheet_xml = saved_sheet(&runtime, workbook);
    assert!(
        sheet_xml.contains(r#"<f t="shared" ref="B1:B3" si="0">A1*2</f>"#),
        "{sheet_xml}"
    );
    assert!(
        sheet_xml.contains(r#"<f t="shared" si="0"/>"#),
        "{sheet_xml}"
    );
}

#[test]
fn copies_of_shared_formula_cells_become_ordinary_formulas() {
    let (mut runtime, workbook, sheet) =
        open_shared_formula_workbook(shared_formula_workbook_bytes());
    let source = range(&mut runtime, sheet, "B1:C2");
    let target = range(&mut runtime, sheet, "F5");
    runtime
        .dispatch_invoke(source, "Copy", &[OmValue::Object(target)])
        .expect("copy a master and children");
    for (address, expected) in [
        ("F5", "=E5*2"),
        ("F6", "=E6*2"),
        ("G5", "=$A$1+E5"),
        ("G6", "=$A$1+E6"),
        ("B2", "=A2*2"),
    ] {
        assert_eq!(formula(&mut runtime, sheet, address), expected, "{address}");
    }
    let xml = saved_sheet(&runtime, workbook);
    assert!(
        xml.contains(r#"<f t="shared" ref="B1:B3" si="0">A1*2</f>"#),
        "{xml}"
    );
    assert_eq!(xml.matches(r#"t="shared""#).count(), 6, "{xml}");
}

fn set(runtime: &mut ExcelRuntime, sheet: ObjectHandle, address: &str, member: &str, value: &str) {
    let cell = range(runtime, sheet, address);
    let value = value
        .parse()
        .map_or_else(|_| OmValue::Text(value.to_string()), OmValue::Number);
    runtime
        .dispatch_set(cell, member, value, &[])
        .unwrap_or_else(|error| panic!("set {address}.{member}: {error:?}"));
}

/// Checks formulas before and after a save, and parts of the saved worksheet.
fn assert_formulas(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    sheet: ObjectHandle,
    formulas: &[(&str, &str)],
    parts: &[&str],
) {
    for (address, expected) in formulas {
        assert_eq!(formula(runtime, sheet, address), *expected, "{address}");
    }
    let xml = saved_sheet(runtime, workbook);
    for part in parts {
        assert!(xml.contains(part), "missing {part} in:\n{xml}");
    }
    let saved = runtime
        .save_workbook(
            workbook,
            SaveWorkbookSpec {
                format: FileFormat::Xlsx,
                profile: ExcelProfile::Excel365,
                lossless: true,
            },
        )
        .expect("save");
    let (mut reopened, _, sheet) = open_shared_formula_workbook(saved);
    for (address, expected) in formulas {
        assert_eq!(
            formula(&mut reopened, sheet, address),
            *expected,
            "reopened {address}"
        );
    }
}

#[test]
fn an_overwritten_cell_leaves_its_shared_formula() {
    let (mut runtime, workbook, sheet) =
        open_shared_formula_workbook(shared_formula_workbook_bytes());
    set(&mut runtime, sheet, "B2", "Formula", "=A2*100");
    set(&mut runtime, sheet, "D1", "Value2", "7");
    assert_formulas(
        &mut runtime,
        workbook,
        sheet,
        &[
            ("B1", "=A1*2"),
            ("B2", "=A2*100"),
            ("B3", "=A3*2"),
            ("C1", "=$A$1+A1"),
            ("D1", "7"),
            ("C2", "=$A$1+A2"),
        ],
        &[
            r#"<c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>2</v></c>"#,
            r#"<c r="B2"><f>A2*100</f></c>"#,
            r#"<c r="B3"><f t="shared" si="0"/><v>6</v></c>"#,
            r#"<c r="D1"><v>7</v></c>"#,
        ],
    );
    set(&mut runtime, sheet, "A2", "Value2", "5");
    runtime
        .calculate_workbook_with_report(workbook)
        .expect("calculate");
    assert_eq!(value2(&mut runtime, sheet, "B2"), 500.0);
    assert_eq!(value2(&mut runtime, sheet, "C2"), 6.0);
}

#[test]
fn the_next_cell_takes_over_the_text_of_a_shared_formula() {
    let (mut runtime, workbook, sheet) =
        open_shared_formula_workbook(shared_formula_workbook_bytes());
    set(&mut runtime, sheet, "B1", "Value2", "9");
    set(&mut runtime, sheet, "C1", "Formula", "=1+1");
    let formulas = [
        ("B1", "9"),
        ("B2", "=A2*2"),
        ("B3", "=A3*2"),
        ("C1", "=1+1"),
        ("D1", "=$A$1+B1"),
        ("C2", "=$A$1+A2"),
    ];
    assert_formulas(
        &mut runtime,
        workbook,
        sheet,
        &formulas,
        &[
            r#"<c r="B1"><v>9</v></c>"#,
            r#"<c r="B2"><f t="shared" si="0" ref="B1:B3">A2*2</f><v>4</v></c>"#,
            r#"<c r="B3"><f t="shared" si="0"/><v>6</v></c>"#,
            r#"<c r="C1"><f>1+1</f></c>"#,
            r#"<c r="D1"><f t="shared" si="1" ref="C1:D2">$A$1+B1</f><v>3</v></c>"#,
        ],
    );
    // A second change after a save, down to one cell of each group.
    let saved = saved_sheet(&runtime, workbook);
    let mut package = OpcPackage::from_bytes(&shared_formula_workbook_bytes()).expect("package");
    package
        .replace_part_bytes("xl/worksheets/sheet1.xml", saved.into_bytes())
        .expect("sheet");
    let (mut runtime, workbook, sheet) =
        open_shared_formula_workbook(package.to_bytes().expect("bytes"));
    let cells = range(&mut runtime, sheet, "B2,D1");
    runtime
        .dispatch_invoke(cells, "ClearContents", &[])
        .expect("clear");
    assert_formulas(
        &mut runtime,
        workbook,
        sheet,
        &[("B2", ""), ("B3", "=A3*2"), ("D1", ""), ("C2", "=$A$1+A2")],
        &[
            r#"<c r="B3"><f>A3*2</f><v>6</v></c>"#,
            r#"<c r="C2"><f>$A$1+A2</f><v>3</v></c>"#,
        ],
    );
    let cells = range(&mut runtime, sheet, "A1:D3");
    runtime
        .dispatch_invoke(cells, "Clear", &[])
        .expect("clear all");
    assert!(!saved_sheet(&runtime, workbook).contains("<f"));
}

/// A reference two columns to the left has no place in column A, so a formula there cannot stand for
/// the others.
#[test]
fn a_shared_formula_whose_reference_leaves_the_grid_becomes_ordinary_formulas() {
    let mut package = OpcPackage::from_bytes(&shared_formula_workbook_bytes()).expect("package");
    package
        .replace_part_bytes(
            "xl/worksheets/sheet1.xml",
            SHARED_FORMULA_SHEET
                .replace(
                    r#"<v>6</v></c></row>"#,
                    concat!(
                        r#"<v>6</v></c><c r="E3"><f t="shared" ref="A3:E5" si="2">C1</f></c></row>"#,
                        r#"<row r="4"><c r="A4"><f t="shared" si="2"/></c><c r="E4"><f t="shared" si="2"/></c></row>"#,
                        r#"<row r="5"><c r="D5"><f t="shared" si="2"/></c></row>"#
                    ),
                )
                .into_bytes(),
        )
        .expect("sheet");
    let (mut runtime, workbook, sheet) =
        open_shared_formula_workbook(package.to_bytes().expect("bytes"));
    let outside = formula(&mut runtime, sheet, "A4");
    set(&mut runtime, sheet, "E3", "Value2", "1");
    assert_formulas(
        &mut runtime,
        workbook,
        sheet,
        &[("A4", outside.as_str()), ("E4", "=C2"), ("D5", "=B3")],
        &[
            r#"<c r="E4"><f>C2</f></c>"#,
            r#"<c r="D5"><f>B3</f></c>"#,
            r#"<f t="shared" si="0"/>"#,
        ],
    );
}

#[test]
fn cells_of_shared_formulas_can_be_cut_filled_pasted_over_replaced_and_merged() {
    let run = |member: &str,
               address: &str,
               args: &dyn Fn(&mut ExcelRuntime, ObjectHandle) -> Vec<OmValue>,
               formulas: &[(&str, &str)]| {
        let (mut runtime, workbook, sheet) =
            open_shared_formula_workbook(shared_formula_workbook_bytes());
        let cells = range(&mut runtime, sheet, address);
        let args = args(&mut runtime, sheet);
        runtime
            .dispatch_invoke(cells, member, &args)
            .unwrap_or_else(|error| panic!("{address}.{member}: {error:?}"));
        assert_formulas(&mut runtime, workbook, sheet, formulas, &[]);
    };
    let to = |address: &'static str| {
        move |runtime: &mut ExcelRuntime, sheet: ObjectHandle| {
            vec![OmValue::Object(range(runtime, sheet, address))]
        }
    };
    let none = |_: &mut ExcelRuntime, _: ObjectHandle| Vec::new();
    run(
        "Cut",
        "B1:B2",
        &to("F5"),
        &[
            ("F5", "=A1*2"),
            ("F6", "=A2*2"),
            ("B1", ""),
            ("B2", ""),
            ("B3", "=A3*2"),
        ],
    );
    run(
        "Copy",
        "A1:A2",
        &to("B2"),
        &[("B1", "=A1*2"), ("B2", "1"), ("B3", "2")],
    );
    run(
        "FillDown",
        "C1:C3",
        &none,
        &[
            ("C1", "=$A$1+A1"),
            ("C2", "=$A$1+A2"),
            ("C3", "=$A$1+A3"),
            ("D1", "=$A$1+B1"),
        ],
    );
    run(
        "Merge",
        "B1:B3",
        &none,
        &[("B1", "=A1*2"), ("B2", ""), ("B3", "")],
    );
    run(
        "Replace",
        "B1:B3",
        &|_, _| vec![OmValue::Text("*2".into()), OmValue::Text("*3".into())],
        &[
            ("B1", "=A1*3"),
            ("B2", "=A2*3"),
            ("B3", "=A3*3"),
            ("C2", "=$A$1+A2"),
        ],
    );
}
