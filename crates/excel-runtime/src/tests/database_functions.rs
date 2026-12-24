//! `DSUM` and the other database functions, and the criteria they take.

use super::formula_checks::{check_formulas, error, number, text};
use super::*;

/// A database in `A1:C6` whose last record is blank, and criteria from column `E` on.
fn orchard() -> Vec<(&'static str, OmValue)> {
    let label = |value: &str| OmValue::Text(value.to_string());
    vec![
        ("A1", label("Tree")),
        ("B1", label("Height")),
        ("C1", label("Yield")),
        ("A2", label("Apple")),
        ("B2", number(18.0)),
        ("C2", number(14.0)),
        ("A3", label("Pear")),
        ("B3", number(12.0)),
        ("C3", number(10.0)),
        ("A4", label("Apple")),
        ("B4", number(14.0)),
        ("C4", number(9.0)),
        ("A5", label("Cherry")),
        ("B5", number(13.0)),
        // `Yield` of the cherry is blank.
        ("E1", label("tree")),
        ("E2", label("apple")),
        ("F1", label("Height")),
        ("F2", label(">15")),
        // Two rows are alternatives.
        ("H1", label("Tree")),
        ("H2", label("Pear")),
        ("H3", label("Cherry")),
        // A formula below a heading that is no label looks at the first record.
        ("J1", label("tall")),
        ("J2", label("=B2>AVERAGE($B$2:$B$5)")),
        ("K2", label("=B2>AVERAGE($B$2:$B$5)")),
        ("L1", label("Tree")),
        ("L2", label("=\"=Cherry\"")),
        // Text that is empty matches text of any kind.
        ("M1", label("Tree")),
        ("M2", label("=\"\"")),
        ("N1", label("Height")),
        ("N2", label("=\"\"")),
        ("P1", label("Nothing")),
        ("P2", label("Apple")),
    ]
}

#[test]
fn database_functions_take_labels_numbers_and_alternatives() {
    check_formulas(
        &orchard(),
        &[
            ("=DSUM(A1:C5,\"Yield\",E1:E2)", number(23.0)),
            ("=DSUM(A1:C5,\"yield\",E1:F2)", number(14.0)),
            ("=DSUM(A1:C5,3,H1:H3)", number(10.0)),
            ("=DCOUNT(A1:C5,\"Yield\",H1:H3)", number(1.0)),
            ("=DCOUNT(A1:C5,,H1:H3)", number(2.0)),
            ("=DCOUNTA(A1:C5,\"Tree\",H1:H3)", number(2.0)),
            ("=DMAX(A1:C5,\"Height\",H1:H3)", number(13.0)),
            ("=DMIN(A1:C5,\"Height\",E1:E2)", number(14.0)),
            ("=DPRODUCT(A1:C5,\"Yield\",E1:E2)", number(126.0)),
            ("=DAVERAGE(A1:C5,\"Height\",E1:E2)", number(16.0)),
            ("=DVARP(A1:C5,\"Height\",E1:E2)", number(4.0)),
            ("=DSUM(A1:C5,\"Height\",L1:L2)", number(13.0)),
            ("=DSUM(A1:C5,\"Width\",E1:E2)", error(CellError::Value)),
            ("=DSUM(A1:C5,4,E1:E2)", error(CellError::Value)),
        ],
    );
}

#[test]
fn criteria_below_other_headings_are_computed_for_each_record() {
    check_formulas(
        &orchard(),
        &[
            // The average height is 14.25.
            ("=DSUM(A1:C5,\"Height\",J1:J2)", number(18.0)),
            ("=DSUM(A1:C5,\"Height\",K1:K2)", number(18.0)),
            // A constant that is no truth value and no number fits no record.
            ("=DCOUNT(A1:C5,,P1:P2)", number(0.0)),
        ],
    );
}

#[test]
fn an_empty_text_as_criterion_matches_text() {
    check_formulas(
        &orchard(),
        &[
            ("=DCOUNT(A1:C5,,M1:M2)", number(4.0)),
            ("=DCOUNT(A1:C5,,N1:N2)", number(0.0)),
        ],
    );
}

#[test]
fn dget_wants_one_value() {
    check_formulas(
        &orchard(),
        &[
            ("=DGET(A1:C5,\"Yield\",E1:F2)", number(14.0)),
            ("=DGET(A1:C5,\"Tree\",E1:F2)", text("Apple")),
            ("=DGET(A1:C5,\"Yield\",E1:E2)", error(CellError::Num)),
            // The yield of the cherry is blank and does not count.
            ("=DGET(A1:C5,\"Yield\",H1:H3)", number(10.0)),
            ("=DGET(A1:C5,\"Yield\",L1:L2)", error(CellError::Value)),
            ("=DGET(A1:C5,\"Yield\",P1:P2)", error(CellError::Value)),
        ],
    );
}
