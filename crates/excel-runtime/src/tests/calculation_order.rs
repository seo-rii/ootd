//! Which formulas are circular, and in which order formulas are calculated.

use super::formula_checks::{check, check_formulas, error, number};
use super::*;

#[test]
fn a_reference_that_is_not_read_makes_no_circle() {
    // Each row reads the sum of the rows above it through its own cell in column A, as reserving
    // worksheets do.
    let cases = [
        ("Formula", "A1", "=IF(ROW()=1,5,B1*2)", number(5.0)),
        (
            "Formula",
            "B1",
            "=IF(ROW()=1,0,SUM(OFFSET(A1,-1,0)))",
            number(0.0),
        ),
        ("Formula", "A2", "=IF(ROW()=1,5,B2*2)", number(10.0)),
        (
            "Formula",
            "B2",
            "=IF(ROW()=1,0,SUM(OFFSET(A2,-1,0)))",
            number(5.0),
        ),
        ("Formula", "A3", "=IF(ROW()=1,5,B3*2)", number(20.0)),
        (
            "Formula",
            "B3",
            "=IF(ROW()=1,0,SUM(OFFSET(A3,-1,0)))",
            number(10.0),
        ),
        (
            "Formula",
            "D3",
            "=ROWS(D$1:D3)+SUM(D$1:INDEX(D:D,ROW()-1))",
            number(9.0),
        ),
        (
            "Formula",
            "D2",
            "=ROWS(D$1:D2)+SUM(D$1:INDEX(D:D,ROW()-1))",
            number(4.0),
        ),
        ("Formula", "D1", "=ROWS(D$1:D1)+1", number(2.0)),
        ("Formula", "F1", "=IF(TRUE,F2,F3)", number(7.0)),
        ("Formula", "F2", "=IF(FALSE,F1,7)", number(7.0)),
        ("Formula", "F3", "=F1+1", number(8.0)),
    ];
    check(&[], &cases);
}

#[test]
fn an_implicit_intersection_reads_one_cell() {
    let cases = [
        ("Formula", "A1", "=C1:C3+C1:C3", number(2.0)),
        ("Formula", "A3", "=C1:C3*2", number(6.0)),
        ("Formula", "C1", "=1", number(1.0)),
        ("Formula", "C2", "=A1+1", number(3.0)),
        ("Formula", "C3", "=C2", number(3.0)),
    ];
    check(&[], &cases);
}

#[test]
fn only_the_cells_of_a_circle_and_their_readers_are_circular() {
    let cases = [
        ("Formula", "A1", "=A2+1", error(CellError::Calc)),
        ("Formula", "A2", "=IFERROR(A3,0)", error(CellError::Calc)),
        ("Formula", "A3", "=A1*2", error(CellError::Calc)),
        ("Formula", "A4", "=A1", error(CellError::Calc)),
        ("Formula", "A5", "=ROWS(A1:A3)", number(3.0)),
        ("Formula", "A6", "=IF(A5=3,A7,A1)", number(4.0)),
        ("Formula", "A7", "=A5+1", number(4.0)),
    ];
    check(&[], &cases);
}

#[test]
fn long_chains_need_no_stack() {
    // A formula of a range is relative to its first cell.
    let chain = |address: &'static str, formula: &'static str, check: &str, value: f64| {
        let seeds = [(address, OmValue::Text(formula.to_string()))];
        check_formulas(&seeds, &[(check, number(value))]);
    };
    chain("M1:M2999", "=M2+1", "=M1", 2_999.0);
    // `OFFSET` hides which cell is read.
    chain("N2:N3000", "=OFFSET(N2,-1,0)+1", "=N3000", 2_999.0);
    chain("O1:O2999", "=OFFSET(O1,1,0)+1", "=O1", 2_999.0);
    // Every formula names its own cell, and reads the cells above it.
    chain(
        "P2:P300",
        "=MAX(P$1:INDEX(P$1:P2,ROW()-1))+1",
        "=P300",
        299.0,
    );
}
