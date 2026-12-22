use super::formula_checks::{check, check_formulas, error, logical, number, text};
use super::*;

/// A1:A12 hold one value of every kind; A4 is empty. B1:B12 hold 1, 2, 4, 8, and so on, so a
/// conditional sum shows exactly which rows a criterion selects.
fn seeds() -> Vec<(&'static str, OmValue)> {
    let mut seeds = vec![
        ("A1", number(5.0)),
        ("A2", number(-3.0)),
        ("A3", text("apple")),
        ("A5", text("Apple pie")),
        ("A6", logical(true)),
        ("A7", text("=NA()")),
        ("A8", text("5")),
        ("A9", text("=\"\"")),
        ("A10", number(0.0)),
        ("A11", text("a*b")),
        ("A12", number(45_292.0)),
        ("D1", number(5.0)),
        ("D2", text("APPLE")),
        ("D3", text(">0")),
        ("D5", logical(true)),
        ("D6", text("=NA()")),
        ("D7", text("Über")),
        ("D8", text("über")),
    ];
    let rows = [
        "B1", "B2", "B3", "B4", "B5", "B6", "B7", "B8", "B9", "B10", "B11", "B12",
    ];
    seeds.extend(
        rows.into_iter()
            .enumerate()
            .map(|(index, address)| (address, number(f64::from(1u32 << index)))),
    );
    seeds
}

#[test]
fn a_criterion_selects_cells_by_type_and_value() {
    let sum = |rows: &[u32]| number(rows.iter().map(|row| f64::from(1u32 << (row - 1))).sum());
    let all_but = |rows: &[u32]| {
        number(
            (1..=12u32)
                .filter(|row| !rows.contains(row))
                .map(|row| f64::from(1u32 << (row - 1)))
                .sum(),
        )
    };
    check_formulas(
        &seeds(),
        &[
            // Numbers match numeric text; text matches without case.
            ("=SUMIF(A1:A12,5,B1:B12)", sum(&[1, 8])),
            ("=SUMIF(A1:A12,\"5\",B1:B12)", sum(&[1, 8])),
            ("=SUMIF(A1:A12,\"=5\",B1:B12)", sum(&[1, 8])),
            ("=SUMIF(A1:A12,\"apple\",B1:B12)", sum(&[3])),
            ("=SUMIF(A1:A12,\"apple*\",B1:B12)", sum(&[3, 5])),
            ("=SUMIF(A1:A12,\"a~*b\",B1:B12)", sum(&[11])),
            ("=SUMIF(A1:A12,\"2024-01-01\",B1:B12)", sum(&[12])),
            ("=COUNTIF(D7:D8,\"ÜBER\")", number(2.0)),
            // Order operators compare values of the operand's type only.
            ("=SUMIF(A1:A12,\">0\",B1:B12)", sum(&[1, 12])),
            ("=SUMIF(A1:A12,\"<=0\",B1:B12)", sum(&[2, 10])),
            ("=SUMIF(A1:A12,\">apple\",B1:B12)", sum(&[5])),
            // Empty cells and empty text.
            ("=COUNTIF(A1:A12,\"\")", number(2.0)),
            ("=COUNTIF(A1:A12,\"=\")", number(1.0)),
            ("=COUNTIF(A1:A12,\"<>\")", number(11.0)),
            // `<>` selects every cell that is not equal, whatever its type.
            ("=SUMIF(A1:A12,\"<>5\",B1:B12)", all_but(&[1, 8])),
            ("=SUMIF(A1:A12,\"<>apple*\",B1:B12)", all_but(&[3, 5])),
            ("=COUNTIF(A1:A12,\"<>zzz\")", number(12.0)),
            // Logicals and errors match only themselves.
            ("=SUMIF(A1:A12,TRUE,B1:B12)", sum(&[6])),
            ("=SUMIF(A1:A12,1,B1:B12)", number(0.0)),
            ("=COUNTIF(A1:A12,\"#N/A\")", number(1.0)),
            ("=COUNTIF(A1:A12,D6)", number(1.0)),
            // Criteria come from cells and expressions. An empty criterion cell is 0.
            ("=SUMIF(A1:A12,D1,B1:B12)", sum(&[1, 8])),
            ("=SUMIF(A1:A12,D2,B1:B12)", sum(&[3])),
            ("=SUMIF(A1:A12,D3,B1:B12)", sum(&[1, 12])),
            ("=SUMIF(A1:A12,D4,B1:B12)", sum(&[10])),
            ("=SUMIF(A1:A12,D5,B1:B12)", sum(&[6])),
            ("=SUMIF(A1:A12,\">\"&D1,B1:B12)", sum(&[12])),
            ("=SUMIF(A1:A12,D1-8,B1:B12)", sum(&[2])),
        ],
    );
}

#[test]
fn conditional_aggregates_combine_ranges_and_arrays() {
    check_formulas(
        &seeds(),
        &[
            // The value range takes the criteria range's size.
            ("=SUMIF(A1:A12,5,B1)", number(129.0)),
            ("=SUMIF(A1:A2,\">0\")", number(5.0)),
            ("=AVERAGEIF(A1:A12,5,B1:B12)", number(64.5)),
            ("=AVERAGEIF(A1:A12,77,B1:B12)", error(CellError::Div0)),
            ("=SUMIFS(B1:B12,A1:A12,\">0\",B1:B12,\"<100\")", number(1.0)),
            ("=COUNTIFS(A1:A12,\"<>\",B1:B12,\">\"&D1)", number(8.0)),
            ("=COUNTIFS(A1:A12,\"<>apple\",B1:B12,\"<>1\")", number(10.0)),
            ("=MINIFS(B1:B12,A1:A12,\"5\")", number(1.0)),
            ("=MAXIFS(B1:B12,A1:A12,5)", number(128.0)),
            ("=MAXIFS(B1:B12,A1:A12,77)", number(0.0)),
            ("=SUMIFS(B1:B12,A1:A11,5)", error(CellError::Value)),
            // An error among the added cells is the result; one that is not selected is not.
            ("=SUMIF(B1:B12,64,A1:A12)", error(CellError::NA)),
            ("=SUMIF(B1:B12,1,A1:A12)", number(5.0)),
            // Whole columns.
            ("=COUNTIF(A:A,5)", number(2.0)),
            ("=COUNTIF(A:A,\"\")", number(1_048_566.0)),
            ("=SUMIF(A:A,\">0\",B:B)", number(2_049.0)),
            // One result for each criterion of an array.
            ("=SUM(COUNTIF(A1:A12,{5,\"apple\",TRUE}))", number(4.0)),
            (
                "=SUM(SUMIFS(B1:B12,A1:A12,{5,\"apple\"},B1:B12,{\">1\";\"<9\"}))",
                number(137.0),
            ),
            ("=SUMPRODUCT(1/COUNTIF(D7:D8,D7:D8))", number(1.0)),
            ("=SUMPRODUCT(COUNTIF(A1:A12,D1:D2)*1)", number(3.0)),
        ],
    );
    check(
        &seeds(),
        &[
            ("Formula2", "E1", "=COUNTIF(A1:A12,D1:D2)", number(2.0)),
            // An ordinary formula reads the criterion in its own row.
            ("Formula", "F2", "=COUNTIF(A1:A12,D1:D2)", number(1.0)),
        ],
    );
}

#[test]
fn database_criteria_select_text_by_its_beginning() {
    check_formulas(
        &[
            ("A1", text("Tree")),
            ("B1", text("Yield")),
            ("A2", text("Apple")),
            ("B2", number(14.0)),
            ("A3", text("Apple pie")),
            ("B3", number(10.0)),
            ("A4", text("Pear")),
            ("B4", text("none")),
            ("D1", text("tree")),
            ("E1", text("Yield")),
            ("D2", text("App")),
            ("F1", text("Tree")),
            ("F2", text("=\"=Apple\"")),
            ("G1", text("Tree")),
            ("G2", text("P*r")),
        ],
        &[
            ("=DSUM(A1:B4,\"Yield\",D1:E2)", number(24.0)),
            ("=DSUM(A1:B4,2,F1:F2)", number(14.0)),
            ("=DCOUNT(A1:B4,2,G1:G2)", number(0.0)),
            ("=DCOUNTA(A1:B4,2,G1:G2)", number(1.0)),
            // Without a field, the matching records are counted.
            ("=DCOUNT(A1:B4,,G1:G2)", number(1.0)),
        ],
    );
}
