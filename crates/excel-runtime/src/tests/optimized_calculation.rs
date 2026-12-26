use super::*;
use crate::RuntimeEnvironment;
use crate::calc::{CalcContext, FormulaEvalError, FormulaEvaluator};
use excel_model::{CellData, WorkbookState};

fn calculation_state() -> WorkbookState {
    let mut runtime = ExcelRuntime::new();
    let book = runtime
        .open_workbook(OpenWorkbookSpec {
            bytes: synthetic_workbook_bytes(),
            format_hint: Some(FileFormat::Xlsx),
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .unwrap();
    runtime.workbook_state(book).unwrap().clone()
}

#[test]
fn sparse_criteria_only_read_stored_offsets_and_preserve_blank_semantics() {
    let mut state = calculation_state();
    let sheet = state.worksheets()[0].id;
    let cells = &mut state.worksheet_data_for_sheet_mut(sheet).unwrap().cells;
    for (key, value) in [
        ((1, 16), CellValue::Number(1.0)),
        ((100_000, 16), CellValue::Number(0.0)),
        ((8, 16), CellValue::Blank),
        ((2, 17), CellValue::Number(10.0)),
        ((9, 17), CellValue::Number(4.0)),
        ((10, 17), CellValue::Number(6.0)),
        ((12, 18), CellValue::Error(CellError::Div0)),
    ] {
        cells.insert(
            key,
            CellData {
                value,
                formula: None,
                style_id: None,
            },
        );
    }
    let context = CalcContext::new(&RuntimeEnvironment::default(), false, 1);
    for (formula, expected) in [
        (r#"=COUNTIF(P1:P100000,">0")"#, Ok(1.0)),
        (r#"=COUNTIF(P1:P100000,"")"#, Ok(99_998.0)),
        (r#"=COUNTIF(P1:P100000,"=0")"#, Ok(1.0)),
        (r#"=COUNTIF(P1:P100000,"<>")"#, Ok(2.0)),
        (r#"=SUMIF(P1:P100000,">0",Q2:Q100001)"#, Ok(10.0)),
        (r#"=SUMIF(P1:P100000,"",Q2:Q100001)"#, Ok(10.0)),
        (r#"=AVERAGEIF(P1:P100000,"",Q2:Q100001)"#, Ok(5.0)),
        (r#"=COUNTIF(R1:R100000,"")"#, Err(FormulaEvalError::Div0)),
        (
            r#"=SUMIF(P1:P100000,"",R1:R100000)"#,
            Err(FormulaEvalError::Div0),
        ),
        (r#"=SUMIF(P1:P100000,">0",R1:R100000)"#, Ok(0.0)),
    ] {
        let mut evaluator = FormulaEvaluator::new(&state, &context);
        assert_eq!(
            evaluator.evaluate_formula_text(sheet, formula, None),
            expected.map(CellValue::Number),
            "{formula}"
        );
        assert!(
            evaluator.range_reads <= 16,
            "{formula}: {} reads",
            evaluator.range_reads
        );
    }
}

fn array_state(formula: &str) -> WorkbookState {
    let mut state = calculation_state();
    let sheet = state.worksheets()[0].id;
    state
        .worksheet_data_for_sheet_mut(sheet)
        .unwrap()
        .cells
        .insert(
            (1, 16),
            CellData {
                value: CellValue::Blank,
                formula: Some(office_common::FormulaSource {
                    text: formula.to_string(),
                    is_r1c1: false,
                }),
                style_id: None,
            },
        );
    state
}

fn calculate_array(formula: &str) -> crate::calc::FormulaArrayResult {
    let state = array_state(formula);
    let sheet = state.worksheets()[0].id;
    let context = CalcContext::new(&RuntimeEnvironment::default(), false, 1);
    FormulaEvaluator::new(&state, &context)
        .evaluate_dynamic_array_formula_cell_result(sheet, 1, 16)
        .unwrap_or_else(|error| panic!("{formula}: {error:?}"))
}

#[test]
fn error_functions_recover_or_identify_each_array_element() {
    let number = CellValue::Number;
    let logical = CellValue::Bool;
    let error = CellValue::Error;
    let fallback = calculate_array("=IFERROR(1/{1,0},{2;3})");
    assert_eq!((fallback.rows, fallback.cols), (2, 2));
    assert_eq!(
        fallback.values,
        [number(1.0), number(2.0), number(1.0), number(3.0)]
    );
    let cases = [
        (
            "=IFNA({#N/A,1,#DIV/0!},{4,5,6})",
            [number(4.0), number(1.0), error(CellError::Div0)],
        ),
        (
            "=IFERROR({1,#N/A,#DIV/0!},{#REF!,2,#VALUE!})",
            [number(1.0), number(2.0), error(CellError::Value)],
        ),
        (
            "=ISERROR({1,#N/A,#DIV/0!})",
            [logical(false), logical(true), logical(true)],
        ),
        (
            "=ISNA({1,#N/A,#DIV/0!})",
            [logical(false), logical(true), logical(false)],
        ),
        (
            "=ISERR({1,#N/A,#DIV/0!})",
            [logical(false), logical(false), logical(true)],
        ),
        (
            r#"=ISNUMBER({1,#N/A,"text"})"#,
            [logical(true), logical(false), logical(false)],
        ),
        (
            r#"=ISTEXT({1,#N/A,"text"})"#,
            [logical(false), logical(false), logical(true)],
        ),
        (
            "=ERROR.TYPE({1,#N/A,#DIV/0!})",
            [error(CellError::NA), number(7.0), number(2.0)],
        ),
    ];
    for (formula, expected) in cases {
        assert_eq!(calculate_array(formula).values, expected, "{formula}");
    }
}

#[test]
fn text_transformations_keep_array_shapes_and_element_errors() {
    let text = |value: &str| CellValue::Text(value.to_string());
    let result = calculate_array(r#"=UPPER(TRIM({"  one   two  ","ß";"a",#N/A}))"#);
    assert_eq!((result.rows, result.cols), (2, 2));
    assert_eq!(
        result.values,
        [
            text("ONE TWO"),
            text("SS"),
            text("A"),
            CellValue::Error(CellError::NA)
        ]
    );
    assert_eq!(
        calculate_array(r#"=LOWER(IFERROR({"HELLO",#N/A,123},"WORLD"))"#).values,
        [text("hello"), text("world"), text("123")]
    );
    assert_eq!(
        calculate_array(r#"=PROPER({"one TWO","three"})"#).values,
        [text("One Two"), text("Three")]
    );
    assert_eq!(
        calculate_array("=CLEAN({\"a\tb\",\"x\"})").values,
        [text("ab"), text("x")]
    );
    let left = calculate_array(r#"=LEFT({"abc";"xy"},{1,2,-1})"#);
    assert_eq!((left.rows, left.cols), (2, 3));
    assert_eq!(
        left.values,
        [
            text("a"),
            text("ab"),
            CellValue::Error(CellError::Value),
            text("x"),
            text("xy"),
            CellValue::Error(CellError::Value)
        ]
    );
    assert_eq!(
        calculate_array(r#"=RIGHT({"abc","xy"})"#).values,
        [text("c"), text("y")]
    );
    assert_eq!(
        calculate_array(r#"=MID("abcdef",{1,3,0},{3,1,2})"#).values,
        [text("abc"), text("c"), CellValue::Error(CellError::Value)]
    );
}

#[test]
fn mmult_reuses_left_coefficients_without_reordering_dot_products() {
    // Rounding makes (1e16 + 1) - 1e16 + 1 differ from (1e16 - 1e16) + (1 + 1).
    let formula = "=MMULT({10000000000000000,1,-10000000000000000,1;0,2,0,3},SEQUENCE(4,129)^0)";
    let state = array_state(formula);
    let sheet = state.worksheets()[0].id;
    let context = CalcContext::new(&RuntimeEnvironment::default(), false, 1);
    let mut evaluator = FormulaEvaluator::new(&state, &context);
    let product = evaluator
        .evaluate_dynamic_array_formula_cell_result(sheet, 1, 16)
        .unwrap();
    assert_eq!((product.rows, product.cols), (2, 129));
    assert_eq!(&product.values[..129], &vec![CellValue::Number(1.0); 129]);
    assert_eq!(&product.values[129..], &vec![CellValue::Number(5.0); 129]);
    assert!(
        evaluator.mmult_coefficient_reads <= 32,
        "left coefficient reads: {}",
        evaluator.mmult_coefficient_reads
    );
}
