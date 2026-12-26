use super::*;
use excel_xlsx::WorkbookIteration;

fn open() -> (ExcelRuntime, WorkbookHandle, ObjectHandle) {
    let mut runtime = ExcelRuntime::new();
    let workbook = runtime
        .open_workbook(OpenWorkbookSpec {
            bytes: blank_workbook_bytes(),
            format_hint: Some(FileFormat::Xlsx),
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .unwrap();
    let sheet = expect_object_handle(
        runtime
            .dispatch_get(runtime.root_application(), "ActiveSheet", &[])
            .unwrap(),
    );
    (runtime, workbook, sheet)
}

fn target(runtime: &mut ExcelRuntime, sheet: ObjectHandle, address: &str) -> ObjectHandle {
    expect_object_handle(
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
    let cell = target(runtime, sheet, address);
    runtime.dispatch_set(cell, member, value, &[]).unwrap();
}

fn formula(runtime: &mut ExcelRuntime, sheet: ObjectHandle, address: &str, text: &str) {
    set(
        runtime,
        sheet,
        address,
        "Formula",
        OmValue::Text(text.into()),
    );
}

fn value(runtime: &mut ExcelRuntime, sheet: ObjectHandle, address: &str) -> OmValue {
    let cell = target(runtime, sheet, address);
    runtime.dispatch_get(cell, "Value2", &[]).unwrap()
}

#[test]
fn incremental_propagates_inputs_through_fanout_and_reuses_clean_branches() {
    let (mut runtime, book, sheet) = open();
    set(&mut runtime, sheet, "A1", "Value2", OmValue::Number(2.0));
    for (cell, text) in [
        ("B1", "=A1+1"),
        ("C1", "=$A$1*2"),
        ("D1", "=B1+C1+E1"),
        ("E1", "=F1+7"),
        ("G1", "=UPPER(\"A1\")"),
    ] {
        formula(&mut runtime, sheet, cell, text);
    }
    let first = runtime.calculate_workbook_incremental(book).unwrap();
    assert_eq!((first.recalculated, first.reused), (5, 0));
    let same = runtime.calculate_workbook_incremental(book).unwrap();
    assert_eq!((same.recalculated, same.reused), (0, 5));
    assert_eq!(same.report, first.report);
    set(&mut runtime, sheet, "A1", "Value2", OmValue::Number(4.0));
    let changed = runtime.calculate_workbook_incremental(book).unwrap();
    assert_eq!((changed.recalculated, changed.reused), (3, 2));
    assert_eq!(value(&mut runtime, sheet, "D1"), OmValue::Number(20.0));
    assert_eq!(
        changed.report,
        runtime.calculate_workbook_with_report(book).unwrap()
    );
    set(&mut runtime, sheet, "F1", "Value2", OmValue::Number(3.0));
    let other = runtime.calculate_workbook_incremental(book).unwrap();
    assert_eq!((other.recalculated, other.reused), (2, 3));
    assert_eq!(value(&mut runtime, sheet, "D1"), OmValue::Number(23.0));
}

#[test]
fn incremental_indexes_sparse_ranges_and_observes_insertions_and_removals() {
    let (mut runtime, book, sheet) = open();
    formula(&mut runtime, sheet, "E1", "=SUM(A1:B1000)");
    formula(&mut runtime, sheet, "F1", "=E1*2");
    formula(&mut runtime, sheet, "G1", "=SUM(B1:B5)");
    runtime.calculate_workbook_incremental(book).unwrap();
    set(&mut runtime, sheet, "B999", "Value2", OmValue::Number(6.0));
    let changed = runtime.calculate_workbook_incremental(book).unwrap();
    assert_eq!((changed.recalculated, changed.reused), (2, 1));
    assert_eq!(value(&mut runtime, sheet, "F1"), OmValue::Number(12.0));
    let cell = target(&mut runtime, sheet, "B999");
    runtime.dispatch_invoke(cell, "ClearContents", &[]).unwrap();
    let removed = runtime.calculate_workbook_incremental(book).unwrap();
    assert_eq!((removed.recalculated, removed.reused), (2, 1));
    assert_eq!(value(&mut runtime, sheet, "F1"), OmValue::Number(0.0));
}

#[test]
fn incremental_rebuilds_after_formula_edits_and_rejects_stale_settings() {
    let (mut runtime, book, sheet) = open();
    formula(&mut runtime, sheet, "B1", "=A1+1");
    formula(&mut runtime, sheet, "C1", "=B1+1");
    runtime.calculate_workbook_incremental(book).unwrap();
    formula(&mut runtime, sheet, "B1", "=D1+5");
    let rewritten = runtime.calculate_workbook_incremental(book).unwrap();
    assert_eq!(rewritten.reused, 0);
    assert_eq!(value(&mut runtime, sheet, "C1"), OmValue::Number(6.0));
    set(&mut runtime, sheet, "A1", "Value2", OmValue::Number(4.0));
    assert_eq!(
        runtime.calculate_workbook_incremental(book).unwrap().reused,
        2
    );
    set(&mut runtime, sheet, "D1", "Value2", OmValue::Number(9.0));
    assert_eq!(
        runtime
            .calculate_workbook_incremental(book)
            .unwrap()
            .recalculated,
        2
    );
    assert_eq!(value(&mut runtime, sheet, "C1"), OmValue::Number(15.0));
    runtime
        .dispatch_set(book.0, "Date1904", OmValue::Bool(true), &[])
        .unwrap();
    assert_eq!(
        runtime.calculate_workbook_incremental(book).unwrap().reused,
        0
    );
    runtime
        .set_workbook_iteration(
            book,
            WorkbookIteration {
                enabled: true,
                max_iterations: 3,
                max_change: 0.01,
            },
        )
        .unwrap();
    assert_eq!(
        runtime.calculate_workbook_incremental(book).unwrap().reused,
        0
    );
}

#[test]
fn incremental_falls_back_for_volatile_unresolved_circular_and_spill_formulas() {
    let (mut runtime, book, sheet) = open();
    formula(&mut runtime, sheet, "A1", "=RAND()");
    formula(&mut runtime, sheet, "B1", "=A1");
    runtime.calculate_workbook_incremental(book).unwrap();
    let first_random = value(&mut runtime, sheet, "A1");
    let volatile = runtime.calculate_workbook_incremental(book).unwrap();
    assert_eq!(volatile.reused, 0);
    assert_eq!(volatile.report.volatile.len(), 1);
    assert_ne!(value(&mut runtime, sheet, "A1"), first_random);
    assert_eq!(
        value(&mut runtime, sheet, "B1"),
        value(&mut runtime, sheet, "A1")
    );
    formula(&mut runtime, sheet, "A1", "=MISSING_FUNCTION(1)");
    for _ in 0..2 {
        let partial = runtime.calculate_workbook_incremental(book).unwrap();
        assert_eq!(partial.reused, 0);
        assert!(!partial.report.unsupported.is_empty());
    }
    formula(&mut runtime, sheet, "A1", "=B1");
    assert_eq!(
        runtime
            .calculate_workbook_incremental(book)
            .unwrap()
            .report
            .circular
            .len(),
        2
    );
    set(
        &mut runtime,
        sheet,
        "A1",
        "Formula2",
        OmValue::Text("=SEQUENCE(2,1)".into()),
    );
    for _ in 0..2 {
        assert_eq!(
            runtime.calculate_workbook_incremental(book).unwrap().reused,
            0
        );
        assert_eq!(value(&mut runtime, sheet, "A2"), OmValue::Number(2.0));
    }
}

#[test]
fn incremental_cross_sheet_writeback_matches_full_calculation_and_reopens_cold() {
    let (mut runtime, book, sheet) = open();
    let sheets = expect_object_handle(runtime.dispatch_get(book.0, "Worksheets", &[]).unwrap());
    let other = expect_object_handle(runtime.dispatch_invoke(sheets, "Add", &[]).unwrap());
    formula(&mut runtime, sheet, "B1", "=A1+3");
    formula(&mut runtime, other, "A1", "='Sheet1'!B1*2");
    formula(&mut runtime, other, "B1", "=100");
    runtime.calculate_workbook_incremental(book).unwrap();
    set(&mut runtime, sheet, "A1", "Value2", OmValue::Number(4.0));
    let changed = runtime.calculate_workbook_incremental(book).unwrap();
    assert_eq!((changed.recalculated, changed.reused), (2, 1));
    assert_eq!(value(&mut runtime, other, "A1"), OmValue::Number(14.0));
    let save = |runtime: &ExcelRuntime| {
        runtime
            .save_workbook(
                book,
                SaveWorkbookSpec {
                    format: FileFormat::Xlsx,
                    profile: ExcelProfile::Excel365,
                    lossless: true,
                },
            )
            .unwrap()
    };
    let bytes = save(&runtime);
    assert_eq!(
        changed.report,
        runtime.calculate_workbook_with_report(book).unwrap()
    );
    assert_eq!(bytes, save(&runtime));
    runtime.close_workbook(book).unwrap();
    let reopened = runtime
        .open_workbook(OpenWorkbookSpec {
            bytes,
            format_hint: Some(FileFormat::Xlsx),
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .unwrap();
    let cold = runtime.calculate_workbook_incremental(reopened).unwrap();
    assert_eq!((cold.recalculated, cold.reused), (3, 0));
    assert_eq!(cold.report, changed.report);
}

#[test]
fn incremental_error_results_use_normal_reporting_and_invalidate_reuse() {
    let (mut runtime, book, sheet) = open();
    set(&mut runtime, sheet, "A1", "Value2", OmValue::Number(4.0));
    formula(&mut runtime, sheet, "B1", "=4/A1");
    formula(&mut runtime, sheet, "C1", "=IFERROR(B1,9)");
    formula(&mut runtime, sheet, "D1", "=42");
    runtime.calculate_workbook_incremental(book).unwrap();
    set(&mut runtime, sheet, "A1", "Value2", OmValue::Number(0.0));
    let error = runtime.calculate_workbook_incremental(book).unwrap();
    assert_eq!((error.recalculated, error.reused), (2, 1));
    assert_eq!(error.report.errors.len(), 1);
    assert_eq!(value(&mut runtime, sheet, "C1"), OmValue::Number(9.0));
    assert_eq!(
        error.report,
        runtime.calculate_workbook_with_report(book).unwrap()
    );
    assert_eq!(
        runtime.calculate_workbook_incremental(book).unwrap().reused,
        0
    );
}

#[test]
fn incremental_avoids_reuse_when_an_aggregate_reads_outside_a_supplied_range() {
    let (mut runtime, book, sheet) = open();
    set(&mut runtime, sheet, "A2", "Value2", OmValue::Number(1.0));
    formula(&mut runtime, sheet, "C1", "=SUMIF(A1:A2,1,B1)");
    runtime.calculate_workbook_incremental(book).unwrap();
    set(&mut runtime, sheet, "B2", "Value2", OmValue::Number(8.0));
    let changed = runtime.calculate_workbook_incremental(book).unwrap();
    assert_eq!(changed.reused, 0);
    assert_eq!(value(&mut runtime, sheet, "C1"), OmValue::Number(8.0));
}
