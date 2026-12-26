use super::*;

fn rejected(
    rt: &mut ExcelRuntime,
    book: WorkbookHandle,
    object: ObjectHandle,
    method: &str,
    args: &[OmValue],
) {
    let session = runtime_session_mutation_snapshot(rt);
    let snapshot = runtime_workbook_persistence_snapshot(rt, book);
    let error = rt.dispatch_invoke(object, method, args).unwrap_err();
    assert_eq!(error.code, OmErrorCode::Unsupported, "{method}: {error:?}");
    assert!(error.message.contains("pivot"));
    assert_eq!(runtime_session_mutation_snapshot(rt), session);
    assert_eq!(runtime_workbook_persistence_snapshot(rt, book), snapshot);
}

#[test]
fn pivot_chart_sheet_creation_checks_both_collection_entry_points() {
    let mut rt = ExcelRuntime::new();
    let book = open_synthetic_pivot_workbook(&mut rt);
    let charts = expect_object_handle(rt.dispatch_get(book.0, "Charts", &[]).unwrap());
    rejected(&mut rt, book, charts, "Add", &[]);
    let sheets = expect_object_handle(rt.dispatch_get(book.0, "Sheets", &[]).unwrap());
    rejected(
        &mut rt,
        book,
        sheets,
        "Add",
        &[
            OmValue::Missing,
            OmValue::Missing,
            OmValue::Number(2.),
            OmValue::Number(f64::from(crate::XL_SHEET_TYPE_CHART)),
        ],
    );
}

#[test]
fn pivot_chart_sheet_actions_fail_before_registering_handles() {
    let mut rt = ExcelRuntime::new();
    let book = rt.create_workbook().unwrap();
    let charts = expect_object_handle(rt.dispatch_get(book.0, "Charts", &[]).unwrap());
    let chart = expect_object_handle(rt.dispatch_invoke(charts, "Add", &[]).unwrap());
    // Model an existing chart sheet, without depending on a supported add in a pivot workbook.
    let donor = open_synthetic_pivot_workbook(&mut rt);
    let inventory = rt
        .runtime_workbook(donor)
        .unwrap()
        .loaded
        .support_parts
        .pivot_inventory
        .clone();
    rt.runtime_workbook_mut(book)
        .unwrap()
        .loaded
        .support_parts
        .pivot_inventory = inventory;
    rejected(&mut rt, book, chart, "Copy", &[]);
    rejected(&mut rt, book, chart, "Delete", &[]);
    rejected(
        &mut rt,
        book,
        chart,
        "Location",
        &[
            OmValue::Number(f64::from(crate::XL_LOCATION_AS_OBJECT)),
            OmValue::Text("Sheet1".into()),
        ],
    );
}

#[test]
fn embedded_chart_cannot_promote_into_or_out_of_a_pivot_book() {
    let mut rt = ExcelRuntime::new();
    let source = rt
        .open_workbook(OpenWorkbookSpec {
            bytes: synthetic_workbook_with_embedded_chart_relationship_graph_bytes(),
            profile: ExcelProfile::Excel365,
            format_hint: Some(FileFormat::Xlsx),
            read_only: false,
        })
        .unwrap();
    let sheet = expect_object_handle(
        rt.dispatch_get(source.0, "Worksheets", &[OmValue::Number(1.)])
            .unwrap(),
    );
    let objects = expect_object_handle(rt.dispatch_get(sheet, "ChartObjects", &[]).unwrap());
    let object = expect_object_handle(
        rt.dispatch_invoke(objects, "Item", &[OmValue::Number(1.)])
            .unwrap(),
    );
    let chart = expect_object_handle(rt.dispatch_get(object, "Chart", &[]).unwrap());
    let target = open_synthetic_pivot_workbook(&mut rt);
    let pivot_sheet = expect_object_handle(
        rt.dispatch_get(target.0, "Worksheets", &[OmValue::Number(1.)])
            .unwrap(),
    );
    let before = runtime_workbook_persistence_snapshot(&rt, source);
    rejected(
        &mut rt,
        target,
        chart,
        "Move",
        &[OmValue::Object(pivot_sheet)],
    );
    assert_eq!(runtime_workbook_persistence_snapshot(&rt, source), before);
    let inventory = rt
        .runtime_workbook(target)
        .unwrap()
        .loaded
        .support_parts
        .pivot_inventory
        .clone();
    rt.runtime_workbook_mut(source)
        .unwrap()
        .loaded
        .support_parts
        .pivot_inventory = inventory;
    rejected(&mut rt, source, chart, "Move", &[]);
    rejected(
        &mut rt,
        source,
        chart,
        "Location",
        &[OmValue::Number(f64::from(crate::XL_LOCATION_AS_NEW_SHEET))],
    );
}
