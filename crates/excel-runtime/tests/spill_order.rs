use excel_runtime::{ExcelRuntime, RuntimeEnvironment};
use office_common::{
    CellError, ExcelProfile, FileFormat, ObjectHandle, OmValue, OpenWorkbookSpec, SaveWorkbookSpec,
    WorkbookHandle,
};

fn object(value: OmValue) -> ObjectHandle {
    let OmValue::Object(handle) = value else {
        panic!("expected object, got {value:?}")
    };
    handle
}

fn open() -> (ExcelRuntime, WorkbookHandle, ObjectHandle) {
    let mut runtime = ExcelRuntime::new();
    runtime.set_environment(RuntimeEnvironment {
        random_seed: Some(7),
        ..RuntimeEnvironment::default()
    });
    let book = runtime.create_workbook().unwrap();
    let sheet = object(runtime.dispatch_get(book.0, "ActiveSheet", &[]).unwrap());
    (runtime, book, sheet)
}

fn range(runtime: &mut ExcelRuntime, sheet: ObjectHandle, address: &str) -> ObjectHandle {
    object(
        runtime
            .dispatch_invoke(sheet, "Range", &[OmValue::Text(address.into())])
            .unwrap(),
    )
}

fn set(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    address: &str,
    member: &str,
    value: OmValue,
) {
    let cell = range(runtime, sheet, address);
    runtime.dispatch_set(cell, member, value, &[]).unwrap();
}

fn spill(runtime: &mut ExcelRuntime, sheet: ObjectHandle, address: &str, formula: &str) {
    set(
        runtime,
        sheet,
        address,
        "Formula2",
        OmValue::Text(formula.into()),
    );
}

fn value(runtime: &mut ExcelRuntime, sheet: ObjectHandle, address: &str) -> OmValue {
    let cell = range(runtime, sheet, address);
    runtime.dispatch_get(cell, "Value2", &[]).unwrap()
}

#[test]
fn reverse_spill_chain_materializes_resizes_and_reopens_in_one_pass() {
    let (mut runtime, book, sheet) = open();
    set(&mut runtime, sheet, "J1", "Value2", OmValue::Number(3.0));
    spill(&mut runtime, sheet, "A1", "=D1#+10");
    spill(&mut runtime, sheet, "D1", "=$G$1#*2");
    spill(&mut runtime, sheet, "G1", "=SEQUENCE(J1,1)");
    set(
        &mut runtime,
        sheet,
        "L1",
        "Formula",
        OmValue::Text("=SUM(A1#)".into()),
    );
    spill(&mut runtime, sheet, "M1", "=\"M1#\"");
    let report = runtime.calculate_workbook_with_report(book).unwrap();
    assert_eq!(
        value(&mut runtime, sheet, "A3"),
        OmValue::Number(16.0),
        "{report:?}"
    );
    assert_eq!(value(&mut runtime, sheet, "L1"), OmValue::Number(42.0));
    assert_eq!(
        value(&mut runtime, sheet, "M1"),
        OmValue::Text("M1#".into())
    );
    assert_eq!(report.evaluated.len(), 5);
    set(&mut runtime, sheet, "J1", "Value2", OmValue::Number(2.0));
    runtime.dispatch_invoke(sheet, "Calculate", &[]).unwrap();
    for address in ["A3", "D3", "G3"] {
        assert_eq!(value(&mut runtime, sheet, address), OmValue::Empty);
    }
    assert_eq!(value(&mut runtime, sheet, "L1"), OmValue::Number(26.0));
    let bytes = runtime
        .save_workbook(
            book,
            SaveWorkbookSpec {
                format: FileFormat::Xlsx,
                profile: ExcelProfile::Excel365,
                lossless: true,
            },
        )
        .unwrap();
    let mut reopened = ExcelRuntime::new();
    let book = reopened
        .open_workbook(OpenWorkbookSpec {
            bytes,
            format_hint: Some(FileFormat::Xlsx),
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .unwrap();
    let sheet = object(reopened.dispatch_get(book.0, "ActiveSheet", &[]).unwrap());
    assert_eq!(value(&mut reopened, sheet, "A2"), OmValue::Number(14.0));
    set(&mut reopened, sheet, "J1", "Value2", OmValue::Number(4.0));
    reopened.calculate_workbook_with_report(book).unwrap();
    assert_eq!(value(&mut reopened, sheet, "A4"), OmValue::Number(18.0));
}

#[test]
fn workbook_calculation_orders_quoted_cross_sheet_spill_chains_and_scalars() {
    let (mut runtime, book, first) = open();
    let sheets = object(runtime.dispatch_get(book.0, "Worksheets", &[]).unwrap());
    let second = object(runtime.dispatch_invoke(sheets, "Add", &[]).unwrap());
    runtime
        .dispatch_set(second, "Name", OmValue::Text("Data sheet".into()), &[])
        .unwrap();
    spill(&mut runtime, first, "C1", "='Data sheet'!A1#*3");
    spill(&mut runtime, second, "A1", "=Sheet1!G1#+1");
    spill(&mut runtime, first, "G1", "=SEQUENCE(3,1)");
    set(
        &mut runtime,
        second,
        "B1",
        "Formula",
        OmValue::Text("=SUM(Sheet1!C1#)".into()),
    );
    let report = runtime.calculate_workbook_with_report(book).unwrap();
    assert_eq!(
        value(&mut runtime, first, "C3"),
        OmValue::Number(12.0),
        "{report:?}"
    );
    assert_eq!(value(&mut runtime, second, "B1"), OmValue::Number(27.0));
    assert_eq!(report.evaluated.len(), 4);
}

#[test]
fn spill_consumers_observe_the_materialized_random_draw() {
    let (mut runtime, book, sheet) = open();
    spill(&mut runtime, sheet, "A1", "=D1#+0");
    spill(&mut runtime, sheet, "D1", "=SEQUENCE(2,1,RAND())");
    set(
        &mut runtime,
        sheet,
        "G1",
        "Formula",
        OmValue::Text("=SUM(D1#)".into()),
    );
    let report = runtime.calculate_workbook_with_report(book).unwrap();
    let OmValue::Number(first) = value(&mut runtime, sheet, "D1") else {
        panic!("{report:?}")
    };
    assert_eq!(value(&mut runtime, sheet, "A1"), OmValue::Number(first));
    assert_eq!(
        value(&mut runtime, sheet, "A2"),
        OmValue::Number(first + 1.0)
    );
    assert_eq!(
        value(&mut runtime, sheet, "G1"),
        OmValue::Number(first + (first + 1.0))
    );
    assert_eq!(report.volatile.len(), 1);
}

#[test]
fn circular_spill_anchors_fail_together_without_hiding_unrelated_spills() {
    let (mut runtime, book, sheet) = open();
    spill(&mut runtime, sheet, "A1", "=C1#+1");
    spill(&mut runtime, sheet, "C1", "=A1#+1");
    spill(&mut runtime, sheet, "E1", "=SEQUENCE(2,1)");
    let report = runtime.calculate_workbook_with_report(book).unwrap();
    assert_eq!(report.circular.len(), 2, "{report:?}");
    assert_eq!(
        value(&mut runtime, sheet, "A1"),
        OmValue::Error(CellError::Calc)
    );
    assert_eq!(
        value(&mut runtime, sheet, "C1"),
        OmValue::Error(CellError::Calc)
    );
    assert_eq!(value(&mut runtime, sheet, "E2"), OmValue::Number(2.0));
}

#[test]
fn a_scalar_random_precedent_is_shared_across_spill_layers() {
    let (mut runtime, book, sheet) = open();
    set(
        &mut runtime,
        sheet,
        "G1",
        "Formula",
        OmValue::Text("=RAND()".into()),
    );
    spill(&mut runtime, sheet, "D1", "=SEQUENCE(2,1,G1)");
    spill(&mut runtime, sheet, "A1", "=D1#+0");
    let report = runtime.calculate_workbook_with_report(book).unwrap();
    let draw = value(&mut runtime, sheet, "G1");
    assert_eq!(value(&mut runtime, sheet, "D1"), draw, "{report:?}");
    assert_eq!(value(&mut runtime, sheet, "A1"), draw);
}

#[test]
fn range_calculate_keeps_an_unrelated_spill_out_of_scope_and_handles_obstructions() {
    let (mut runtime, book, sheet) = open();
    spill(&mut runtime, sheet, "A1", "=D1#+1");
    spill(&mut runtime, sheet, "D1", "=SEQUENCE(2,1)");
    spill(&mut runtime, sheet, "G1", "=SEQUENCE(2,1)");
    set(&mut runtime, sheet, "D2", "Value2", OmValue::Number(7.0));
    let selected = range(&mut runtime, sheet, "A1:D1");
    runtime.dispatch_invoke(selected, "Calculate", &[]).unwrap();
    assert_eq!(
        value(&mut runtime, sheet, "D1"),
        OmValue::Error(CellError::Spill)
    );
    assert_eq!(
        value(&mut runtime, sheet, "A1"),
        OmValue::Error(CellError::Ref)
    );
    assert_eq!(value(&mut runtime, sheet, "G2"), OmValue::Empty);
    let blocker = range(&mut runtime, sheet, "D2");
    runtime
        .dispatch_invoke(blocker, "ClearContents", &[])
        .unwrap();
    runtime.dispatch_invoke(selected, "Calculate", &[]).unwrap();
    assert_eq!(value(&mut runtime, sheet, "A2"), OmValue::Number(3.0));
    assert_eq!(value(&mut runtime, sheet, "G2"), OmValue::Empty);
    runtime.calculate_workbook_with_report(book).unwrap();
    assert_eq!(value(&mut runtime, sheet, "G2"), OmValue::Number(2.0));
}
