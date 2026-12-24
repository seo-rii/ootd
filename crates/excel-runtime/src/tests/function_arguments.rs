//! What lookup, logical, and statistical functions make of unusual arguments, with the values
//! that Excel stored in the test workbooks of Apache POI and LibreOffice.

use super::formula_checks::{check, check_formulas, error, number, text};
use super::*;

fn seeds() -> Vec<(&'static str, OmValue)> {
    let label = |value: &str| OmValue::Text(value.to_string());
    vec![
        ("A1", label("a")),
        ("B1", number(1.0)),
        ("C1", number(10.0)),
        ("A2", label("b")),
        ("B2", number(2.0)),
        ("C2", number(20.0)),
        ("A3", label("c")),
        ("B3", number(3.0)),
        ("C3", number(30.0)),
        // Ascending numbers with repeats.
        ("E1", number(1.0)),
        ("E2", number(2.0)),
        ("E3", number(2.0)),
        ("E4", number(2.0)),
        ("E5", number(3.0)),
        ("F1", label("one")),
        ("F2", label("two")),
        ("F3", label("two again")),
        ("F4", label("last two")),
        ("F5", label("three")),
        ("G1", label("'1.1")),
    ]
}

#[test]
fn lookups_check_their_arguments_in_order() {
    check_formulas(
        &seeds(),
        &[
            ("=VLOOKUP(#N/A,A1:C3,#REF!,FALSE)", error(CellError::NA)),
            ("=VLOOKUP(\"a\",A1:C3,2,\"no\")", error(CellError::Value)),
            ("=VLOOKUP(\"a\",A1:C3,2,#DIV/0!)", error(CellError::Div0)),
            ("=VLOOKUP(\"a\",A1:C3,#DIV/0!,FALSE)", error(CellError::Ref)),
            ("=VLOOKUP(\"a\",A1:C3,\"x\",FALSE)", error(CellError::Ref)),
            ("=VLOOKUP(\"a\",A1:C3,0,FALSE)", error(CellError::Value)),
            ("=VLOOKUP(\"a\",A1:C3,4,FALSE)", error(CellError::Ref)),
            ("=VLOOKUP(\"b\",A1:C3,\"3\",FALSE)", number(20.0)),
            ("=HLOOKUP(\"a\",A1:C3,\"x\",FALSE)", error(CellError::Ref)),
        ],
    );
}

#[test]
fn an_approximate_lookup_takes_the_last_of_equal_keys() {
    check_formulas(
        &seeds(),
        &[
            ("=VLOOKUP(2,E1:F5,2)", text("last two")),
            ("=LOOKUP(2.5,E1:E5,F1:F5)", text("last two")),
            ("=MATCH(2,E1:E5)", number(4.0)),
            ("=MATCH(2,E1:E5,0)", number(2.0)),
        ],
    );
}

#[test]
fn an_ordinary_lookup_uses_the_first_of_several_values() {
    check(
        &seeds(),
        &[
            (
                "Formula",
                "Z1",
                "=SUM(VLOOKUP(\"b\",A1:C3,{2,3},FALSE))",
                number(2.0),
            ),
            (
                "Formula2",
                "Z2",
                "=SUM(VLOOKUP(\"b\",A1:C3,{2,3},FALSE))",
                number(22.0),
            ),
            (
                "Formula",
                "Z3",
                "=SUMPRODUCT(VLOOKUP(\"b\",A1:C3,{2,3},FALSE))",
                number(22.0),
            ),
            (
                "Formula",
                "Z4",
                "=SUM(VLOOKUP({\"b\",\"a\",\"b\"},A1:C3,2,FALSE))",
                number(2.0),
            ),
        ],
    );
}

#[test]
fn index_wants_both_positions_in_a_table() {
    check_formulas(
        &seeds(),
        &[
            ("=INDEX(A1:C3,2)", error(CellError::Ref)),
            ("=INDEX(A1:C3,-1)", error(CellError::Value)),
            ("=INDEX(A1:C3,2,-1)", error(CellError::Value)),
            ("=INDEX(A1:C3,9,-1)", error(CellError::Value)),
            ("=INDEX(A1:C3,9,1)", error(CellError::Ref)),
            ("=INDEX(A1:C3,2,3)", number(20.0)),
            ("=INDEX(A1:C1,3)", number(10.0)),
            ("=INDEX(A1:A3,2)", text("b")),
        ],
    );
}

#[test]
fn logical_functions_take_empty_arguments_as_false() {
    check_formulas(
        &seeds(),
        &[
            ("=AND(TRUE,)", OmValue::Bool(false)),
            ("=AND(,TRUE)", OmValue::Bool(false)),
            ("=OR(,TRUE)", OmValue::Bool(true)),
            ("=AND(\"1\",1)", error(CellError::Value)),
            ("=AND(\"true\",1)", OmValue::Bool(true)),
            ("=AND(\"x\",1)", error(CellError::Value)),
            ("=XOR(TRUE,,TRUE,TRUE)", OmValue::Bool(true)),
        ],
    );
}

#[test]
fn mode_ignores_text() {
    check_formulas(
        &seeds(),
        &[
            ("=MODE(1.1,G1,\"1\",1)", error(CellError::NA)),
            ("=MODE(1,\"1\",2,3)", error(CellError::NA)),
            ("=MODE(1,\"1\",2,3,3)", number(3.0)),
            ("=MODE(E1:E5,3,3)", number(2.0)),
            ("=MODE(0,-0,1,1)", number(0.0)),
            ("=MODE(2,2,Z9)", error(CellError::Value)),
            ("=MODE(2,2,Y9:Z9)", number(2.0)),
        ],
    );
}

#[test]
fn text_in_the_other_reference_style_is_no_reference() {
    check_formulas(
        &seeds(),
        &[
            ("=INDIRECT(\"B2\",FALSE)", error(CellError::Ref)),
            ("=INDIRECT(\"R2C2\",FALSE)", number(2.0)),
            ("=INDIRECT(\"R2C2\")", error(CellError::Ref)),
            ("=INDIRECT(\"B2\")", number(2.0)),
        ],
    );
}

#[test]
fn a_range_that_is_an_error_is_that_error() {
    check_formulas(
        &seeds(),
        &[
            ("=COUNTIF(#REF!,1)", error(CellError::Ref)),
            ("=SUMIF(#REF!,1)", error(CellError::Ref)),
            ("=SUMIF(B1:B3,1,#REF!)", error(CellError::Ref)),
            ("=COUNTIF(B1:B3,1)", number(1.0)),
        ],
    );
}

#[test]
fn a_t_test_of_unequal_variances_keeps_fractional_degrees_of_freedom() {
    // Welch's test for these samples has 50/17 degrees of freedom and t = -1.5492. The
    // probabilities come from integrating the density numerically.
    let numbers = [
        ("A1", 1.0),
        ("A2", 2.0),
        ("A3", 3.0),
        ("B1", 2.0),
        ("B2", 4.0),
        ("B3", 6.0),
    ];
    let seeds = numbers.map(|(address, value)| (address, number(value)));
    check_formulas(
        &seeds,
        &[
            ("=ROUND(T.TEST(A1:A3,B1:B3,2,3),10)", number(0.2208808405)),
            ("=ROUND(TTEST(A1:A3,B1:B3,1,3),10)", number(0.1104404202)),
        ],
    );
}

#[test]
fn a_range_binds_tighter_than_an_intersection() {
    // Column `Z` holds the formulas, and an ordinary formula reads the cell in its own row.
    check_formulas(
        &seeds(),
        &[
            ("=A1:(B1) (B1):C1", number(1.0)),
            ("=A1:(B1) (B2):C2", error(CellError::Null)),
            ("=2:2 C1:C3", number(20.0)),
            ("=2:2 A3", error(CellError::Null)),
            ("=(B1):B9", number(0.0)),
            ("=SUM((B1):B3)", number(6.0)),
            ("=ROWS(2:3)+(B1)*(B2)", number(4.0)),
            ("=SUM(B1:(B3))", number(6.0)),
            ("=SUM(B1:C3 (B2):C2)", number(22.0)),
        ],
    );
}

#[test]
fn an_intersection_with_a_union_has_the_cells_of_each_area() {
    check_formulas(
        &seeds(),
        &[
            ("=SUM(B1:C3 (B1,C3))", number(31.0)),
            ("=SUM((B1:C3 (B1,C3)))", number(31.0)),
            ("=SUM((B1,C3) B1:C3,(B2))", number(33.0)),
            ("=SUM((B1:B2,B2:C3) B2:B3)", number(7.0)),
            ("=AREAS((B1:C3 (B1,C3,Y9)))", number(2.0)),
            ("=((B1:C3 (B1,C3)) (B1))+1", number(2.0)),
            ("=SUM(B1:B2 (C1,C3))", error(CellError::Null)),
        ],
    );
}

#[test]
fn cells_of_a_deleted_sheet_are_a_deleted_reference() {
    check_formulas(
        &seeds(),
        &[
            ("=#REF!$A$1", error(CellError::Ref)),
            ("=IF(#REF!$E15=\"\",\"\",#REF!$E15)", error(CellError::Ref)),
            ("=IFERROR(SUM(#REF!$A$1:$B$3),7)", number(7.0)),
            ("=IFERROR(#REF!A:B+1,8)", number(8.0)),
            ("=IFERROR(#REF!,9)+1", number(10.0)),
        ],
    );
}

#[test]
fn no_result_is_a_negative_zero() {
    check_formulas(
        &seeds(),
        &[
            ("=1/SUM(Y1:Y2)", error(CellError::Div0)),
            ("=SUM(Y1:Y2)", number(0.0)),
            ("=-(B1-B1)", number(0.0)),
        ],
    );
}

#[test]
fn a_probability_of_zero_has_an_inverse() {
    // The help of these functions excludes probabilities below 0 and above 1 only.
    check_formulas(
        &seeds(),
        &[
            ("=GAMMA.INV(0,2,3)", number(0.0)),
            ("=GAMMAINV(0,2,3)", number(0.0)),
            ("=CHISQ.INV(0,3)", number(0.0)),
            ("=CHISQ.INV.RT(1,3)", number(0.0)),
            ("=GAMMA.INV(-0.1,2,3)", error(CellError::Num)),
            ("=CHISQ.INV.RT(1.1,3)", error(CellError::Num)),
        ],
    );
}
