use super::*;

/// Operators over typed values, as Excel evaluates them. P1 holds 10, P2 the text "abc", P3 the
/// text "3", and P9 is blank.
#[test]
fn operators_coerce_and_compare_typed_values() {
    let mut runtime = ExcelRuntime::new();
    let workbook = runtime
        .open_workbook(OpenWorkbookSpec {
            bytes: synthetic_workbook_bytes(),
            format_hint: Some(FileFormat::Xlsx),
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .expect("open workbook");
    let sheet = expect_object_handle(
        runtime
            .dispatch_get(runtime.root_application(), "ActiveSheet", &[])
            .expect("ActiveSheet"),
    );
    let range = |runtime: &mut ExcelRuntime, address: &str| {
        expect_object_handle(
            runtime
                .dispatch_invoke(sheet, "Range", &[OmValue::Text(address.to_string())])
                .unwrap_or_else(|error| panic!("Range({address}): {error:?}")),
        )
    };
    for (address, value) in [
        ("P1", OmValue::Number(10.0)),
        ("P2", OmValue::Text("abc".to_string())),
        ("P3", OmValue::Text("3".to_string())),
    ] {
        let cell = range(&mut runtime, address);
        runtime
            .dispatch_set(cell, "Value2", value, &[])
            .expect("seed value");
    }
    let number = OmValue::Number;
    let logical = OmValue::Bool;
    let text = |value: &str| OmValue::Text(value.to_string());
    let error = |value| OmValue::from(CellValue::Error(value));
    let cases = [
        // Comparisons return logicals, compare text without case, and order numbers before
        // text before logicals.
        ("=1=1", logical(true)),
        ("=P1>5", logical(true)),
        ("=1<>2", logical(true)),
        ("=\"a\"=\"A\"", logical(true)),
        ("=\"a\"<\"B\"", logical(true)),
        ("=P2=\"ABC\"", logical(true)),
        ("=\"x\">1", logical(true)),
        ("=TRUE>1", logical(true)),
        ("=TRUE>\"z\"", logical(true)),
        // A blank compares as the empty value of the other operand's type.
        ("=P9=0", logical(true)),
        ("=P9=\"\"", logical(true)),
        ("=P9=FALSE", logical(true)),
        ("=#N/A=1", error(CellError::NA)),
        // Arithmetic coerces logicals, blanks, and numeric text.
        ("=TRUE+1", number(2.0)),
        ("=\"3\"+1", number(4.0)),
        ("=P3*2", number(6.0)),
        ("=P9+1", number(1.0)),
        ("=\"x\"+1", error(CellError::Value)),
        ("=(P1>5)*2", number(2.0)),
        ("=1/0", error(CellError::Div0)),
        // `^` and `%`, with negation binding tighter than `^`.
        ("=2^3", number(8.0)),
        ("=2*3^2", number(18.0)),
        ("=2^3^2", number(64.0)),
        ("=-2^2", number(4.0)),
        ("=2^-1", number(0.5)),
        ("=0^0", error(CellError::Num)),
        ("=0^-1", error(CellError::Div0)),
        ("=(-8)^(1/3)", error(CellError::Num)),
        ("=50%", number(0.5)),
        ("=10%*P1", number(1.0)),
        // `&` joins text forms, binding looser than arithmetic.
        ("=1&2", text("12")),
        ("=(1&2)+1", number(13.0)),
        ("=P2&1", text("abc1")),
        ("=\"v\"&TRUE", text("vTRUE")),
        ("=P1+1&\"x\"", text("11x")),
        ("=P1&\"\"=\"10\"", logical(true)),
        // Logical functions return logicals; unary plus keeps text.
        ("=NOT(P1>5)", logical(false)),
        ("=AND(TRUE,1)", logical(true)),
        ("=ISNUMBER(P1)", logical(true)),
        ("=+P2", text("abc")),
        ("=-P1", number(-10.0)),
        ("=IF(P1>5,\"y\",\"n\")", text("y")),
        // Function arguments use the same operators and coercions.
        ("=SUM(2^3,\"3\")", number(11.0)),
        ("=ABS(-2^2)", number(4.0)),
        ("=IF(\"a\"=\"A\",\"y\",\"n\")", text("y")),
        ("=ROUND(10%*P1+0.25,1)", number(1.3)),
        ("=LEN(1=1)", number(4.0)),
        ("=UPPER(\"a\"&1=1)", text("FALSE")),
        ("=CONCAT(\"x\",2^2)", text("x4")),
        ("=IFERROR(1/0,\"z\")", text("z")),
        ("=ISERROR(P2+1)", logical(true)),
        // Errors are values: they stop at the operator or function that catches them.
        ("=ISERROR(\"abc\")", logical(false)),
        ("=ISERROR(1/0+5)", logical(true)),
        ("=IFERROR(SUM(1/0,2),0)", number(0.0)),
        ("=IFERROR(P2*2,\"bad\")", text("bad")),
        ("=IFNA(#N/A,1)", number(1.0)),
        ("=#N/A&\"x\"", error(CellError::NA)),
        ("=1/0>#N/A", error(CellError::Div0)),
    ];
    for (index, (formula, _)) in cases.iter().enumerate() {
        let cell = range(&mut runtime, &format!("R{}", index + 1));
        runtime
            .dispatch_set(cell, "Formula", OmValue::Text(formula.to_string()), &[])
            .unwrap_or_else(|error| panic!("set {formula}: {error:?}"));
    }
    runtime
        .calculate_workbook_with_report(workbook)
        .expect("calculate operators");
    let mut failures = Vec::new();
    for (index, (formula, expected)) in cases.into_iter().enumerate() {
        let cell = range(&mut runtime, &format!("R{}", index + 1));
        let actual = runtime.dispatch_get(cell, "Value2", &[]).expect("value");
        if actual != expected {
            failures.push(format!("{formula}: expected {expected:?}, got {actual:?}"));
        }
    }
    assert!(failures.is_empty(), "{failures:#?}");
}

/// P1:P3 holds 1, 2, 3 and Q1:Q3 holds 10, 20, 30. Column R holds scalar formulas.
fn check_array_formulas(
    cases: &[(&str, OmValue)],
    spills: &[(&str, &str)],
    spill_cells: &[(&str, f64)],
) {
    let mut runtime = ExcelRuntime::new();
    let workbook = runtime
        .open_workbook(OpenWorkbookSpec {
            bytes: synthetic_workbook_bytes(),
            format_hint: Some(FileFormat::Xlsx),
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .expect("open workbook");
    let sheet = expect_object_handle(
        runtime
            .dispatch_get(runtime.root_application(), "ActiveSheet", &[])
            .expect("ActiveSheet"),
    );
    let range = |runtime: &mut ExcelRuntime, address: &str| {
        expect_object_handle(
            runtime
                .dispatch_invoke(sheet, "Range", &[OmValue::Text(address.to_string())])
                .unwrap_or_else(|error| panic!("Range({address}): {error:?}")),
        )
    };
    for (address, value) in [
        ("P1", 1.0),
        ("P2", 2.0),
        ("P3", 3.0),
        ("Q1", 10.0),
        ("Q2", 20.0),
        ("Q3", 30.0),
    ] {
        let cell = range(&mut runtime, address);
        runtime
            .dispatch_set(cell, "Value2", OmValue::Number(value), &[])
            .expect("seed value");
    }
    for (index, (formula, _)) in cases.iter().enumerate() {
        let cell = range(&mut runtime, &format!("R{}", index + 1));
        runtime
            .dispatch_set(cell, "Formula", OmValue::Text(formula.to_string()), &[])
            .unwrap_or_else(|error| panic!("set {formula}: {error:?}"));
    }
    // A dynamic-array formula spills the array an expression computes.
    for &(address, formula) in spills {
        let spill = range(&mut runtime, address);
        runtime
            .dispatch_set(spill, "Formula2", OmValue::Text(formula.to_string()), &[])
            .expect("set spilling formula");
    }
    runtime
        .calculate_workbook_with_report(workbook)
        .expect("calculate arrays");
    let mut failures = Vec::new();
    for (index, (formula, expected)) in cases.iter().enumerate() {
        let cell = range(&mut runtime, &format!("R{}", index + 1));
        let actual = runtime.dispatch_get(cell, "Value2", &[]).expect("value");
        if &actual != expected {
            failures.push(format!("{formula}: expected {expected:?}, got {actual:?}"));
        }
    }
    for &(address, expected) in spill_cells {
        let cell = range(&mut runtime, address);
        let actual = runtime.dispatch_get(cell, "Value2", &[]).expect("value");
        if actual != OmValue::Number(expected) {
            failures.push(format!(
                "spill {address}: expected {expected}, got {actual:?}"
            ));
        }
    }
    assert!(failures.is_empty(), "{failures:#?}");
}

#[test]
fn operators_apply_element_by_element_to_arrays() {
    let number = OmValue::Number;
    let logical = OmValue::Bool;
    let text = |value: &str| OmValue::Text(value.to_string());
    let cases = [
        ("=SUM((P1:P3>1)*1)", number(2.0)),
        ("=SUMPRODUCT((P1:P3>1)*Q1:Q3)", number(50.0)),
        ("=SUMPRODUCT(--(P1:P3>1))", number(2.0)),
        ("=SUM(--(P1:P3>1))", number(2.0)),
        ("=SUM(P1:P3*Q1:Q3)", number(140.0)),
        ("=SUM(P1:P3*2)", number(12.0)),
        ("=SUM({1,2,3}*2)", number(12.0)),
        ("=MAX(P1:P3-Q1:Q3)", number(-9.0)),
        ("=AVERAGE(P1:P3^2)", number(14.0 / 3.0)),
        ("=SUM(IF(P1:P3>1,Q1:Q3,0))", number(50.0)),
        ("=COUNT(IF(P1:P3>1,1,\"\"))", number(2.0)),
        ("=AND(P1:P3>0)", logical(true)),
        ("=OR(P1:P3>2)", logical(true)),
        ("=CONCAT(P1:P3&\"x\")", text("1x2x3x")),
        ("=TEXTJOIN(\",\",TRUE,P1:P3*2)", text("2,4,6")),
        ("=SUM(SEQUENCE(3)*P1:P3)", number(14.0)),
        // A single row or column stretches across the other operand; a larger array's extra
        // positions are #N/A.
        ("=SUM({1,2;3,4}*{10,100})", number(640.0)),
        ("=SUM(P1:P3*{1,2})", number(18.0)),
        (
            "=SUM(P1:P3*{1;2})",
            OmValue::from(CellValue::Error(CellError::NA)),
        ),
        // Where one value is wanted, a computed array shows its top-left element.
        ("=SUM(P1:P3)*{2,3}", number(12.0)),
    ];
    check_array_formulas(
        &cases,
        &[("T1", "=P1:P3*2")],
        &[("T1", 2.0), ("T2", 4.0), ("T3", 6.0)],
    );
}

#[test]
fn index_and_dimensions_distinguish_references_from_computed_arrays() {
    let number = OmValue::Number;
    let logical = OmValue::Bool;
    let text = |value: &str| OmValue::Text(value.to_string());
    let cases = [
        // A bare reference needs no value reads. An expression starting with one still
        // has to be evaluated to find its shape.
        ("=ROWS(P1:Q3*2)", number(3.0)),
        ("=COLUMNS(P1:P3*{1,2})", number(2.0)),
        ("=COLS(SEQUENCE(2,3))", number(3.0)),
        ("=ROWS({#N/A,2;3,4})", number(2.0)),
        ("=ROWS(INDEX(SEQUENCE(3,2),0,2))", number(3.0)),
        ("=COLUMNS(INDEX(P1:Q3,2,0))", number(2.0)),
        ("=ROWS(R1:R100)", number(100.0)),
        ("=IFERROR(ROWS(1/0),99)", number(99.0)),
        ("=INDEX(P1:Q3*2,2,2)", number(40.0)),
        ("=INDEX({#N/A,\"x\";TRUE,4},1,2)", text("x")),
        ("=INDEX({#N/A,\"x\";TRUE,4},2,1)", logical(true)),
        ("=INDEX({10,20,30},2)", number(20.0)),
        ("=INDEX(SEQUENCE(3),2)", number(2.0)),
        ("=SUM(INDEX(SEQUENCE(2,3),2))", number(15.0)),
        ("=SUM(INDEX(SEQUENCE(2,3),,2))", number(7.0)),
        ("=INDEX(INDEX(SEQUENCE(3,2),0,2),2)", number(4.0)),
        ("=INDEX(P1:Q1,2)", number(10.0)),
        ("=SUM(INDEX({1,2;3,4},0,2))", number(6.0)),
        ("=SUM(INDEX(P1:Q3*2,2,0))", number(44.0)),
        ("=SUM(INDEX(SEQUENCE(2,3),0,0))", number(21.0)),
        ("=SUM(INDEX(P1:Q3,0,2)*2)", number(120.0)),
        ("=ROW(INDEX(P1:Q3,2,2))", number(2.0)),
        ("=ISREF(INDEX(P1:Q3,2,2))", logical(true)),
        ("=ISREF(INDEX({1,2;3,4},2,2))", logical(false)),
        (
            "=INDEX({1,2;3,4},3,1)",
            OmValue::from(CellValue::Error(CellError::Ref)),
        ),
        (
            "=INDEX({1,2;3,4},-1,1)",
            OmValue::from(CellValue::Error(CellError::Value)),
        ),
        (
            "=INDEX({1,#N/A;3,4},1,2)",
            OmValue::from(CellValue::Error(CellError::NA)),
        ),
    ];
    check_array_formulas(
        &cases,
        &[
            ("U1", "=INDEX(SEQUENCE(3,2),0,2)"),
            ("V1", "=INDEX(P1:Q3,3,0)"),
        ],
        &[
            ("U1", 2.0),
            ("U2", 4.0),
            ("U3", 6.0),
            ("V1", 3.0),
            ("W1", 30.0),
        ],
    );
}

#[test]
fn index_keeps_formula_errors_at_their_own_coordinates() {
    let cases = [
        ("=3", OmValue::Number(3.0)),
        ("=1/0", OmValue::Error(CellError::Div0)),
        ("=INDEX(R1:R2,0,1)", OmValue::Number(3.0)),
        ("=INDEX(R1:R2*2,1)", OmValue::Number(6.0)),
        ("=INDEX(R1:R2*2,2)", OmValue::Error(CellError::Div0)),
        ("=ROWS(R1:R2*2)", OmValue::Number(2.0)),
        ("=ISREF(INDEX(P1:Q3,9,1))", OmValue::Bool(false)),
        ("=ISREF(INDEX(P1:Q3,2,2)*2)", OmValue::Bool(false)),
        ("=U2", OmValue::Error(CellError::Div0)),
    ];
    check_array_formulas(&cases, &[("U1", "=INDEX(R1:R2,0,1)")], &[("U1", 3.0)]);
}

#[test]
fn matrix_functions_consume_and_return_typed_arrays() {
    let number = OmValue::Number;
    let error = OmValue::Error;
    let cases = [
        ("=SUM(MMULT({1,2;3,4},{1,2;3,4}))", number(54.0)),
        ("=INDEX(MMULT(P1:Q3*2,{1;2}),3)", number(126.0)),
        ("=MMULT({2,3},SEQUENCE(2))", number(8.0)),
        ("=MMULT(OFFSET(P1,0,0,1,2),{3;4})", number(43.0)),
        ("=SUM(MMULT(P1:Q3,MUNIT(2)))", number(66.0)),
        ("=ROWS(MMULT({1;2;3},{1,2}))", number(3.0)),
        ("=COLUMNS(MMULT({1;2;3},{1,2}))", number(2.0)),
        ("=SUM(MUNIT(3))", number(3.0)),
        ("=SUM(MINVERSE({2,0;0,4}))", number(0.75)),
        ("=MDETERM({1,2;0,4}*2)", number(16.0)),
        ("=MDETERM(MUNIT(3))", number(1.0)),
        ("=MDETERM({1,2;2,4})", number(0.0)),
        ("=MINVERSE({1,2;2,4})", error(CellError::Num)),
        ("=MDETERM({1,2;3,4;5,6})", error(CellError::Value)),
        ("=MMULT({1,2},{3,4})", error(CellError::Value)),
        ("=MMULT({1,\"2\"},{3;4})", error(CellError::Value)),
        ("=MMULT({1,#N/A},{3;4})", error(CellError::NA)),
        ("=MMULT(P3:P4,Q1)", error(CellError::Value)),
        ("=MDETERM(P3:Q4)", error(CellError::Value)),
        ("=MMULT({1,TRUE},{3;4})", error(CellError::Value)),
        ("=MINVERSE({0})", error(CellError::Num)),
        ("=IFERROR(MMULT({1,2},{3,4}),7)", number(7.0)),
        ("=MUNIT(0)", error(CellError::Value)),
        ("=MUNIT(65536)", error(CellError::Num)),
        (
            "=MMULT(SEQUENCE(4096),SEQUENCE(1,4096))",
            error(CellError::Num),
        ),
    ];
    check_array_formulas(
        &cases,
        &[
            ("T1", "=MMULT(SEQUENCE(2,2),{1,0,1;0,1,2})"),
            ("T4", "=MINVERSE({0,2;4,0})"),
            ("T7", "=MUNIT(2)"),
        ],
        &[
            ("T1", 1.0),
            ("U1", 2.0),
            ("V1", 5.0),
            ("T2", 3.0),
            ("U2", 4.0),
            ("V2", 11.0),
            ("T4", 0.0),
            ("U4", 0.25),
            ("T5", 0.5),
            ("U5", 0.0),
            ("T7", 1.0),
            ("U7", 0.0),
            ("T8", 0.0),
            ("U8", 1.0),
        ],
    );
}

#[test]
fn matrix_spill_replaces_a_smaller_extent_and_survives_save_reopen() {
    let (mut runtime, workbook, sheet, _) = runtime_with_sequence_spill();
    let anchor = expect_object_handle(
        runtime
            .dispatch_invoke(sheet, "Range", &[OmValue::Text("J10".into())])
            .expect("spill anchor"),
    );
    runtime
        .dispatch_set(
            anchor,
            "Formula2",
            OmValue::Text("=MMULT(SEQUENCE(2,2),{1,0,1;0,1,2})".into()),
            &[],
        )
        .expect("replace the 2x2 spill with a 2x3 matrix");
    runtime
        .calculate_workbook_with_report(workbook)
        .expect("calculate matrix");
    let bytes = runtime
        .save_workbook(
            workbook,
            SaveWorkbookSpec {
                format: FileFormat::Xlsx,
                profile: ExcelProfile::Excel365,
                lossless: true,
            },
        )
        .expect("save matrix workbook");

    let mut reopened = ExcelRuntime::new();
    let workbook = reopened
        .open_workbook(OpenWorkbookSpec {
            bytes,
            format_hint: Some(FileFormat::Xlsx),
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .expect("reopen matrix workbook");
    let sheet_id = reopened.worksheets(workbook).unwrap()[0].id;
    let check_spill = |runtime: &ExcelRuntime| {
        let sheet = runtime
            .workbook_state(workbook)
            .unwrap()
            .worksheet_data_for_sheet(sheet_id)
            .unwrap();
        assert_eq!(sheet.spill_owners.get(&(11, 12)), Some(&(10, 10)));
        assert_eq!(sheet.cells[&(11, 12)].value, CellValue::Number(11.0));
    };
    check_spill(&reopened);
    reopened
        .calculate_workbook_with_report(workbook)
        .expect("recalculate matrix");
    check_spill(&reopened);
}

#[test]
fn single_cell_matrices_are_scalars_and_product_errors_stay_local() {
    let cases = [
        ("=ABS(MMULT(P1:Q1,P1:P2))", OmValue::Number(21.0)),
        ("=ISNUMBER(MUNIT(1))", OmValue::Bool(true)),
        ("=MINVERSE({2})+1", OmValue::Number(1.5)),
        ("=INDEX(MMULT(10^200,{0,10}^200),1,1)", OmValue::Number(0.0)),
        (
            "=INDEX(MMULT(10^200,{0,10}^200),1,2)",
            OmValue::Error(CellError::Num),
        ),
    ];
    check_array_formulas(&cases, &[], &[]);
}

#[test]
fn scalar_functions_broadcast_over_typed_arrays() {
    let cases = [
        ("=SUM(ABS({-1,2;-3,-4}))", OmValue::Number(10.0)),
        (
            "=SUM(ABS(MMULT({1,-2;3,4},MUNIT(2))))",
            OmValue::Number(10.0),
        ),
        ("=SUM(LEN({\"aa\";\"b\"}))", OmValue::Number(3.0)),
        ("=SUM(LEN(Q1:Q3))", OmValue::Number(6.0)),
        ("=SUM(LEN(P1:P3&\"!\"))", OmValue::Number(6.0)),
        ("=SUM(SQRT({1,4,9}))", OmValue::Number(6.0)),
        ("=SUM(POWER({2;3},{1,2}))", OmValue::Number(18.0)),
        ("=SUM(ROUND({1.21,2.42},0))", OmValue::Number(3.0)),
        ("=SUM(ABS(1-P1:P3))", OmValue::Number(3.0)),
        ("=INDEX(SQRT({-1,4}),1,2)", OmValue::Number(2.0)),
        ("=INDEX(SQRT({-1,4}),1,1)", OmValue::Error(CellError::Num)),
        ("=INDEX(ABS({-1,#N/A}),1,2)", OmValue::Error(CellError::NA)),
        ("=INDEX(LEN({#N/A,\"ok\"}),1,2)", OmValue::Number(2.0)),
        (
            "=INDEX(POWER({2;3;4},{2;3}),3,1)",
            OmValue::Error(CellError::NA),
        ),
        ("=ROWS(POWER({2;3},1/0))", OmValue::Number(2.0)),
        (
            "=INDEX(POWER({#N/A;2},1/0),1)",
            OmValue::Error(CellError::NA),
        ),
        ("=INDEX(ISEVEN(SEQUENCE(3)),2)", OmValue::Bool(true)),
        ("=INDEX(NOT({TRUE,FALSE}),1,1)", OmValue::Bool(false)),
        ("=SUM(LENB({\"한A\",\"Z\"}))", OmValue::Number(4.0)),
        ("=SUM(ABS({TRUE,\"-3\"}))", OmValue::Number(4.0)),
        ("=IFERROR(ROUND(1/0,UNMODELED()),99)", OmValue::Number(99.0)),
        (
            "=POWER(SEQUENCE(4096),SEQUENCE(1,4096))",
            OmValue::Error(CellError::Num),
        ),
        ("=AND({TRUE,FALSE})", OmValue::Bool(false)),
        ("=OR({TRUE,FALSE})", OmValue::Bool(true)),
    ];
    check_array_formulas(
        &cases,
        &[
            ("T1", "=POWER({2;3},{1,2})"),
            ("T4", "=LEN({\"abc\";\"\"})"),
        ],
        &[
            ("T1", 2.0),
            ("T2", 3.0),
            ("U1", 4.0),
            ("U2", 9.0),
            ("T4", 3.0),
            ("T5", 0.0),
        ],
    );
}
