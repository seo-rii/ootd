//! `LINEST`, `LOGEST`, `TREND` and `GROWTH`, with values that Excel gives.

use super::formula_checks::{check, check_formulas, error, number};
use super::*;

/// The values of a table from a cell on, row by row.
fn seeds(rows: &[&[f64]], first_col: u8) -> Vec<(String, OmValue)> {
    rows.iter()
        .enumerate()
        .flat_map(|(row, values)| {
            values.iter().enumerate().map(move |(col, value)| {
                let col = char::from(first_col + col as u8);
                (format!("{col}{}", row + 1), number(*value))
            })
        })
        .collect()
}

fn check_with(seeds: &[(String, OmValue)], cases: &[(&str, OmValue)]) {
    let seeds: Vec<_> = seeds
        .iter()
        .map(|(address, value)| (address.as_str(), value.clone()))
        .collect();
    check_formulas(&seeds, cases);
}

#[test]
fn linest_gives_coefficients_and_statistics() {
    // The office buildings of Microsoft's example: floor space, offices, entrances, age, value.
    let buildings: [&[f64]; 11] = [
        &[2310.0, 2.0, 2.0, 20.0, 142_000.0],
        &[2333.0, 2.0, 2.0, 12.0, 144_000.0],
        &[2356.0, 3.0, 1.5, 33.0, 151_000.0],
        &[2379.0, 3.0, 2.0, 43.0, 150_000.0],
        &[2402.0, 2.0, 3.0, 53.0, 139_000.0],
        &[2425.0, 4.0, 2.0, 23.0, 169_000.0],
        &[2448.0, 2.0, 1.5, 99.0, 126_000.0],
        &[2471.0, 2.0, 2.0, 34.0, 142_900.0],
        &[2494.0, 3.0, 3.0, 23.0, 163_000.0],
        &[2517.0, 4.0, 4.0, 55.0, 169_000.0],
        &[2540.0, 2.0, 3.0, 22.0, 149_000.0],
    ];
    let cases = [
        ("=ROUND(LINEST(E1:E11,A1:D11),7)", number(-234.237_164_5)),
        (
            "=ROUND(INDEX(LINEST(E1:E11,A1:D11),1,5),4)",
            number(52_317.830_5),
        ),
        (
            "=ROUND(INDEX(LINEST(E1:E11,A1:D11,TRUE,TRUE),1,3),5)",
            number(12_529.768_17),
        ),
        (
            "=ROUND(INDEX(LINEST(E1:E11,A1:D11,TRUE,TRUE),2,1),7)",
            number(13.268_011_5),
        ),
        (
            "=ROUND(INDEX(LINEST(E1:E11,A1:D11,TRUE,TRUE),2,5),4)",
            number(12_237.361_6),
        ),
        (
            "=ROUND(INDEX(LINEST(E1:E11,A1:D11,TRUE,TRUE),3,1),8)",
            number(0.996_747_99),
        ),
        (
            "=ROUND(INDEX(LINEST(E1:E11,A1:D11,TRUE,TRUE),3,2),6)",
            number(970.578_463),
        ),
        (
            "=ROUND(INDEX(LINEST(E1:E11,A1:D11,TRUE,TRUE),4,1),6)",
            number(459.753_674),
        ),
        ("=INDEX(LINEST(E1:E11,A1:D11,TRUE,TRUE),4,2)", number(6.0)),
        (
            "=ROUND(INDEX(LINEST(E1:E11,A1:D11,TRUE,TRUE),5,2),3)",
            number(5_652_135.316),
        ),
        (
            "=INDEX(LINEST(E1:E11,A1:D11,TRUE,TRUE),3,3)",
            error(CellError::NA),
        ),
        ("=LINEST({1;9;5;7},{0;4;2;3},,FALSE)", number(2.0)),
        ("=LINEST({3;5;7.5})", number(2.25)),
        // Variables in rows, and a table as one variable.
        ("=LINEST({1,3,2,9},{1,2,3,4;1,0,0,1})", number(2.5)),
        ("=LINEST({1,3;5,7},{0,1;2,3})", number(2.0)),
        ("=LINEST({1;2;3},{1;2})", error(CellError::Ref)),
        ("=LINEST(Y1:Y2,{1;2})", error(CellError::Value)),
        ("=LINEST({1,#N/A})", error(CellError::NA)),
        (
            "=INDEX(LINEST({2;3;5},{1;2;3},FALSE,TRUE),2,2)",
            error(CellError::NA),
        ),
        ("=ROUND(LOGEST({2;4;8},{1;2;3},0),12)", number(2.0)),
        (
            "=ROUND(INDEX(LOGEST({33100;47300;69000;102000;150000;220000},{11;12;13;14;15;16},TRUE,TRUE),2,1),9)",
            number(0.002_633_403),
        ),
        ("=LOGEST({1;0;2})", error(CellError::Num)),
    ];
    check_with(&seeds(&buildings, b'A'), &cases);
}

#[test]
fn a_redundant_variable_counts_as_zero() {
    let cases = [
        // Of two variables of which one is twice the other, the smaller one is redundant.
        ("=LINEST({1;2;4;7},{2,1;4,2;6,3;8,4})", number(0.0)),
        ("=LINEST({1;2;4;7},{1,2;2,4;3,6;4,8})", number(1.0)),
        ("=LINEST({1;2;6},{5;5;5})", number(0.0)),
        ("=INDEX(LINEST({1;2;6},{5;5;5}),1,2)", number(3.0)),
        ("=INDEX(LINEST({5;5;5},{1;2;3},TRUE,TRUE),3,1)", number(1.0)),
        (
            "=INDEX(LINEST({5;5;5},{1;2;3},TRUE,TRUE),4,1)",
            error(CellError::Num),
        ),
        ("=INDEX(LINEST({1;3},{1;2},TRUE,TRUE),4,2)", number(0.0)),
        ("=INDEX(LINEST({5}),1,2)", number(5.0)),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn trend_follows_one_or_several_variables() {
    let table: [&[f64]; 9] = [
        &[12.0, 24.0, 5.0, 2.0],
        &[213.0, 24.0, 45.0, 32.0],
        &[4.0, 654.0, 1.0, 34.0],
        &[23_423.0, 234.0, 45.0, 34.0],
        &[423.0, 567.0, 4.0, 32_423.0],
        &[423.0, 57.0, 23.0, 42.0],
        &[532.0, 324.0, 3.0, 44.0],
        &[2342.0, 234.0, 4.0, 1.0],
        &[323.0, 234.0, 5.0, 2.0],
    ];
    // Values that Excel stored.
    let cases = [
        (
            "=TREND(F1:F9,G1:G9,H1:H9,FALSE)",
            number(32.013_139_756_562_545),
        ),
        ("=ROUND(TREND(F1:F9,G1:H9),6)", number(-2791.046_84)),
        ("=ROUND(TREND(F1:F9,G1:I9),6)", number(-3087.920_731)),
        ("=ROUND(TREND(F1:F9,G1:H9,H1:I1),6)", number(-3970.014_038)),
        ("=ROUND(TREND(F1:I1,F2:I4),9)", number(12.0)),
        ("=ROUND(TREND(F1:F3,G1:H3,G4:H6),6)", number(217.033_333)),
        (
            "=ROUND(TREND(F1:F3,G1:H3,G4:H6,FALSE),9)",
            number(211.384_458_726),
        ),
        ("=ROUND(TREND(F1:F9,,G1:G9),6)", number(-1455.227_778)),
        ("=ROUND(TREND(F1:G9,H1:I9,F1:H6),6)", number(1733.335_599)),
        // One y value next to several x values.
        ("=TREND(F1,G1:G9)", number(12.0)),
        (
            "=ROUND(TREND(F1,G1:G9,H1:H9,FALSE),12)",
            number(0.018_348_623_853),
        ),
        ("=TREND(F1,G1:G9,5)", error(CellError::Ref)),
        ("=TREND(F1,G1:H2)", error(CellError::Ref)),
        ("=TREND(F1:I4,F5:I9)", error(CellError::Ref)),
        ("=TREND({12;12},{3;3})", number(12.0)),
        ("=TREND(Y1:Y4)", error(CellError::Value)),
        ("=ROUND(GROWTH({2;4;8},{1;2;3},4),9)", number(16.0)),
        ("=GROWTH({2;-4;8})", error(CellError::Num)),
    ];
    check_with(&seeds(&table, b'F'), &cases);
}

#[test]
fn trend_spills_in_the_shape_of_the_new_values() {
    check(
        &[
            ("A1", number(1.0)),
            ("A2", number(3.0)),
            ("A3", number(5.0)),
        ],
        &[
            ("Formula2", "C1", "=TREND(A1:A3,,{4,5;6,7})", number(7.0)),
            ("Formula2", "F1", "=SUM(C1#)", number(40.0)),
            ("Formula2", "C5", "=LINEST(A1:A3)", number(2.0)),
            ("Formula2", "F5", "=INDEX(C5#,1,2)", number(-1.0)),
        ],
    );
}
