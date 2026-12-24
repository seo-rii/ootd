//! `GROUPBY`, `PIVOTBY` and `MODE.MULT` as whole tables.

use super::tables::Book;
use super::*;

const SALES: [&str; 8] = [
    "Region|City|Year|Sales",
    "West|Reno|2023|10",
    "East|Rome|2023|1",
    "West|Bend|2024|20",
    "East|Rome|2024|2",
    "East|Bath|2023|4",
    "West|Reno|2023|30",
    "East|Bath|2023|8",
];

/// The table that a formula in `G1` spills, one text for each row.
fn spilled(book: &mut Book, formula: &str) -> Vec<String> {
    let anchor = book.range("G1");
    book.set(anchor, "Formula2", OmValue::Text(formula.to_string()));
    book.calculate();
    // Empty texts are part of a table, blank cells are not.
    let text = |value: &OmValue| match value {
        OmValue::Number(number) => number.to_string(),
        OmValue::Text(text) => text.clone(),
        value => format!("{value:?}"),
    };
    let OmValue::Array(cells) = book.value("G1:P20") else {
        panic!("cells");
    };
    cells
        .values
        .chunks(cells.cols)
        .map(|row| row.iter().take_while(|value| **value != OmValue::Empty))
        .map(|row| row.map(text).collect::<Vec<_>>())
        .take_while(|row| !row.is_empty())
        .map(|row| row.join("|"))
        .collect()
}

fn check(cases: &[(&str, &[&str])]) {
    let mut book = Book::new(&SALES);
    for (formula, table) in cases {
        assert_eq!(spilled(&mut book, formula), *table, "{formula}");
    }
}

#[test]
fn values_are_grouped_with_a_total() {
    check(&[
        (
            "=GROUPBY(A1:A8,D1:D8,SUM)",
            &["East|15", "West|60", "Total|75"],
        ),
        (
            "=GROUPBY(A2:A8,D2:D8,AVERAGE,,0)",
            &["East|3.75", "West|20"],
        ),
        (
            "=GROUPBY(A2:A8,D2:D8,LAMBDA(x,MAX(x)-MIN(x)),,-1)",
            &["Total|29", "East|7", "West|20"],
        ),
        // Headers of the source, and ones that are made up.
        (
            "=GROUPBY(A1:A8,C1:D8,MAX,3)",
            &[
                "Region|Year|Sales",
                "East|2024|8",
                "West|2024|30",
                "Total|2024|30",
            ],
        ),
        (
            "=GROUPBY(A2:A8,D2:D8,SUM,2,0)",
            &["Row Field 1|Value 1", "East|15", "West|60"],
        ),
        // Some rows only.
        (
            "=GROUPBY(A1:A8,D1:D8,SUM,,,,C1:C8=2023)",
            &["East|13", "West|40", "Total|53"],
        ),
    ]);
}

#[test]
fn groups_have_subtotals() {
    check(&[
        (
            "=GROUPBY(A2:B8,D2:D8,SUM)",
            &[
                "East|Bath|12",
                "East|Rome|3",
                "West|Bend|20",
                "West|Reno|40",
                "Total||75",
            ],
        ),
        (
            "=GROUPBY(A2:B8,D2:D8,SUM,,2)",
            &[
                "East|Bath|12",
                "East|Rome|3",
                "East||15",
                "West|Bend|20",
                "West|Reno|40",
                "West||60",
                "Grand Total||75",
            ],
        ),
        (
            "=GROUPBY(A2:B8,D2:D8,SUM,,-2)",
            &[
                "Grand Total||75",
                "East||15",
                "East|Bath|12",
                "East|Rome|3",
                "West||60",
                "West|Bend|20",
                "West|Reno|40",
            ],
        ),
    ]);
}

#[test]
fn groups_are_sorted_by_their_names_or_their_values() {
    check(&[
        ("=GROUPBY(A2:A8,D2:D8,SUM,,0,-1)", &["West|60", "East|15"]),
        (
            "=GROUPBY(B2:B8,D2:D8,SUM,,0,-2)",
            &["Reno|40", "Bend|20", "Bath|12", "Rome|3"],
        ),
        // The cities follow their sales within their region.
        (
            "=GROUPBY(A2:B8,D2:D8,SUM,,0,-3)",
            &[
                "East|Bath|12",
                "East|Rome|3",
                "West|Reno|40",
                "West|Bend|20",
            ],
        ),
        (
            "=GROUPBY(A2:B8,D2:D8,SUM,,0,-3,,1)",
            &[
                "West|Reno|40",
                "West|Bend|20",
                "East|Bath|12",
                "East|Rome|3",
            ],
        ),
        (
            "=GROUPBY(A2:B8,D2:D8,SUM,,0,{-1,2})",
            &[
                "West|Bend|20",
                "West|Reno|40",
                "East|Bath|12",
                "East|Rome|3",
            ],
        ),
    ]);
}

#[test]
fn several_functions_are_side_by_side_or_below_each_other() {
    check(&[
        (
            "=GROUPBY(A2:A8,D2:D8,HSTACK(COUNT,SUM),0)",
            &["|COUNT|SUM", "East|4|15", "West|3|60", "Total|7|75"],
        ),
        (
            "=GROUPBY(A1:A8,D1:D8,HSTACK(COUNT,SUM),3,0)",
            &["|COUNT|SUM", "Region|Sales|Sales", "East|4|15", "West|3|60"],
        ),
        (
            r#"=GROUPBY(A2:A8,D2:D8,VSTACK(HSTACK(COUNT,LAMBDA(x,SUM(x)*2)),HSTACK("Orders","Twice")),0,0)"#,
            &["|Orders|Twice", "East|4|30", "West|3|120"],
        ),
        (
            "=GROUPBY(A2:A8,D2:D8,VSTACK(MIN,MAX),0,0)",
            &["East|MIN|1", "East|MAX|8", "West|MIN|10", "West|MAX|30"],
        ),
    ]);
}

#[test]
fn values_are_grouped_in_rows_and_columns() {
    check(&[
        (
            "=PIVOTBY(A2:A8,C2:C8,D2:D8,SUM)",
            &[
                "|2023|2024|Total",
                "East|13|2|15",
                "West|40|20|60",
                "Total|53|22|75",
            ],
        ),
        // Cells without values are empty.
        (
            "=PIVOTBY(B2:B8,C2:C8,D2:D8,SUM,,0,,0,-1)",
            &["|2024|2023", "Bath||12", "Bend|20|", "Reno||40", "Rome|2|1"],
        ),
        (
            "=PIVOTBY(A1:A8,C1:C8,D1:D8,SUM,3)",
            &[
                "|Year||",
                "|2023|2024|Total",
                "Region|Sales|Sales|Sales",
                "East|13|2|15",
                "West|40|20|60",
                "Total|53|22|75",
            ],
        ),
        (
            "=PIVOTBY(A2:A8,C2:C8,D2:D8,HSTACK(COUNT,SUM),0,0,,0)",
            &[
                "|2023|2023|2024|2024",
                "|COUNT|SUM|COUNT|SUM",
                "East|3|13|1|2",
                "West|2|40|1|20",
            ],
        ),
        // Rows that follow their totals.
        (
            "=PIVOTBY(B2:B8,C2:C8,D2:D8,SUM,,0,-2,0)",
            &["|2023|2024", "Reno|40|", "Bend||20", "Bath|12|", "Rome|1|2"],
        ),
        (
            "=PIVOTBY(A2:A8,,D2:D8,SUM)",
            &["East|15", "West|60", "Total|75"],
        ),
    ]);
}

#[test]
fn shares_are_of_the_total_that_was_asked_for() {
    let mut book = Book::new(&["a|x|1", "a|y|1", "b|x|1", "b|y|5"]);
    let table = "=PIVOTBY(A1:A4,B1:B4,C1:C4,PERCENTOF,0,,,,,";
    for (relative_to, rows) in [
        // Columns, the default.
        (
            "",
            [
                "a|0.5|0.16666666666666666|0.25",
                "b|0.5|0.8333333333333334|0.75",
                "Total|1|1|1",
            ],
        ),
        (
            ",1",
            [
                "a|0.5|0.5|1",
                "b|0.16666666666666666|0.8333333333333334|1",
                "Total|0.25|0.75|1",
            ],
        ),
        (
            ",2",
            [
                "a|0.125|0.125|0.25",
                "b|0.125|0.625|0.75",
                "Total|0.25|0.75|1",
            ],
        ),
    ] {
        let formula = format!("{table}{relative_to})");
        assert_eq!(spilled(&mut book, &formula)[1..], rows, "{formula}");
    }
    assert_eq!(
        spilled(&mut book, "=GROUPBY(A1:A4,C1:C4,PERCENTOF)"),
        ["a|0.25", "b|0.75", "Total|1"]
    );
    // Within the groups above them.
    assert_eq!(
        spilled(&mut book, "=PIVOTBY(A1:B4,,C1:C4,PERCENTOF,0,2,,,,,4)"),
        [
            "a|x|0.5",
            "a|y|0.5",
            "a||0.25",
            "b|x|0.16666666666666666",
            "b|y|0.8333333333333334",
            "b||0.75",
            "Grand Total||1",
        ]
    );
}

#[test]
fn wrong_arguments_of_a_grouping_are_errors() {
    let value_error = OmValue::from(CellValue::Error(CellError::Value));
    let mut book = Book::new(&SALES);
    for formula in [
        "=GROUPBY(A2:A8,D2:D7,SUM)",
        "=GROUPBY(A2:A8,D2:D8,SUM,,2)",
        "=GROUPBY(A2:A8,D2:D8,SUM,,,3)",
        "=GROUPBY(A2:A8,D2:D8,SUM,,,,C2:C7=2023)",
        "=GROUPBY(A2:A8,D2:D8,SUM,4)",
        r#"=GROUPBY(A2:A8,D2:D8,VSTACK(HSTACK(MIN,MAX),"Least"))"#,
        "=GROUPBY(A2:A8,D2:D8,5)",
    ] {
        assert_eq!(
            spilled(&mut book, formula),
            [format!("{value_error:?}")],
            "{formula}"
        );
    }
}

/// What is not known is not made up: the cell keeps the value that it had.
#[test]
fn groupings_whose_look_is_not_known_are_left_alone() {
    let mut book = Book::new(&SALES);
    book.set_formula("A9", "=\"\"");
    for formula in [
        // An empty group.
        "=GROUPBY(A2:A9,D2:D9,SUM)",
        "=GROUPBY(A2:A8,D2:D8,VSTACK(MIN,MAX),0,1)",
        "=GROUPBY(A2:A8,C2:D8,HSTACK(MIN,MAX),0)",
        "=GROUPBY(A2:A8,D2:D8,SUM,,,,D2:D8>99)",
        "=PIVOTBY(A1:A8,B1:C8,D1:D8,SUM,3)",
    ] {
        book.set_formula("F1", "=1+1");
        let cell = book.range("F1");
        book.set(cell, "Formula2", OmValue::Text(formula.to_string()));
        let workbook = book.workbook;
        let report = book
            .runtime
            .calculate_workbook_with_report(workbook)
            .expect("report");
        assert_eq!(report.unsupported.len(), 1, "{formula}");
    }
}

#[test]
fn all_modes_are_given_below_each_other() {
    let mut book = Book::new(&[
        "1|9", "2|8", "3|7", "4|1", "3|2", "2|3", "1|x", "2", "3", "5", "6", "1",
    ]);
    assert_eq!(spilled(&mut book, "=MODE.MULT(A1:A12)"), ["1", "2", "3"]);
    assert_eq!(spilled(&mut book, "=SUM(MODE.MULT(A1:A12))"), ["6"]);
    let not_available = OmValue::from(CellValue::Error(CellError::NA));
    assert_eq!(
        spilled(&mut book, "=MODE.MULT(B1:B7)"),
        [format!("{not_available:?}")]
    );
}

#[test]
fn functions_are_given_to_others_by_their_name() {
    let mut book = Book::new(&["-1|2", "3|-4"]);
    for (formula, table) in [
        ("=MAP(A1:B2,ABS)", &["1|2", "3|4"][..]),
        ("=MAKEARRAY(2,2,POWER)", &["1|1", "2|4"]),
        ("=REDUCE(0,A1:B2,MAX)", &["3"]),
        ("=BYROW(A1:B2,SUM)", &["1", "-1"]),
    ] {
        assert_eq!(spilled(&mut book, formula), *table, "{formula}");
    }
}

#[test]
fn a_grouping_is_stored_as_excel_stores_it() {
    let mut book = Book::new(&SALES);
    let formula = "=GROUPBY(A2:A8,D2:D8,HSTACK(COUNT,SUM),0)";
    let table = spilled(&mut book, formula);
    let (package, mut reopened) = book.reopened();
    let sheet = package.part("xl/worksheets/sheet1.xml").expect("sheet");
    let xml = String::from_utf8(sheet.bytes.to_vec()).expect("text");
    assert!(
        xml.contains("_xlfn.GROUPBY(A2:A8,D2:D8,_xlfn.HSTACK(_xleta.COUNT,_xleta.SUM),0)"),
        "{xml}"
    );
    let anchor = reopened.range("G1");
    let read = reopened.get(anchor, "Formula2");
    assert_eq!(read, OmValue::Text(formula.to_string()));
    assert_eq!(spilled(&mut reopened, formula), table);
}
