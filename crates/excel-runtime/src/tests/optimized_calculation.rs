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
