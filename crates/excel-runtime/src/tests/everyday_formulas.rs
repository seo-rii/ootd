//! Rounding, dates, counting, and subtotals as everyday workbooks use them.

use super::formula_checks::{check, check_formulas, error, number, text};
use super::*;

#[test]
fn rounding_uses_the_decimal_digits_a_cell_shows() {
    let cases = [
        ("=ROUND(2.675,2)", number(2.68)),
        ("=ROUND(1.005,2)", number(1.01)),
        ("=ROUND(-0.5,0)", number(-1.0)),
        ("=ROUND(1234.567,-2)", number(1200.0)),
        ("=ROUNDDOWN(1.15,2)", number(1.15)),
        ("=ROUNDUP(0.07,2)", number(0.07)),
        ("=ROUNDUP(3.2,0)", number(4.0)),
        ("=TRUNC(-4.35,1)", number(-4.3)),
        ("=CEILING(1.1,0.1)", number(1.1)),
        ("=FLOOR(0.3,0.1)", number(0.3)),
        ("=CEILING(2.5,0)", number(0.0)),
        ("=FLOOR(2.5,0)", error(CellError::Div0)),
        ("=CEILING.MATH(-5.5,2)", number(-4.0)),
        ("=TEXT(ROUND(0.285,2),\"0.00\")", text("0.29")),
        ("=FIXED(2.675,2)", text("2.68")),
        ("=NORM.S.DIST(1.96,TRUE)", number(0.975_002_104_851_779_5)),
        ("=NORM.S.INV(0.975)", number(1.959_963_984_540_054)),
        ("=ERFC(2.5)", number(4.069_520_174_449_588_6e-4)),
        ("=AVEDEV(Y1:Y2)", error(CellError::Num)),
        ("=DEVSQ(Y1:Y2)", error(CellError::Num)),
        ("=PRODUCT(Y1:Y2)", number(0.0)),
        ("=PRODUCT(Y1:Y2,3)", number(3.0)),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn dates_start_at_day_zero() {
    let cases = [
        ("=YEAR(Y1)", number(1900.0)),
        ("=MONTH(Y1)", number(1.0)),
        ("=DAY(0)", number(0.0)),
        ("=DATE(1900,1,0)", number(0.0)),
        ("=DATE(1900,2,29)", number(60.0)),
        ("=DATE(1900,3,0)", number(60.0)),
        ("=DATE(1900,1,61)", number(61.0)),
        ("=DATE(1900,1,-1)", error(CellError::Num)),
        ("=DATE(9999,12,32)", error(CellError::Num)),
        ("=EDATE(0,1)", number(31.0)),
        ("=EOMONTH(0,0)", number(31.0)),
        ("=WEEKDAY(1)", number(1.0)),
        ("=WEEKDAY(DATE(2024,2,29))", number(5.0)),
        ("=YEAR(-1)", error(CellError::Num)),
        ("=WORKDAY.INTL(DATE(2024,1,5),1,,Y1:Y2)", number(45_299.0)),
        (
            "=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,5),{45293,45294})",
            number(3.0),
        ),
    ];
    check_formulas(&[], &cases);
}

#[test]
fn counting_passes_over_errors() {
    let seeds = [
        ("A1", number(1.0)),
        ("A2", text("x")),
        ("A3", text("=1/0")),
        ("A4", number(4.0)),
        ("A6", OmValue::Bool(true)),
        ("B1", number(50.0)),
        ("B2", number(1.0)),
        ("B4", number(100.0)),
    ];
    let cases = [
        ("=COUNT(A1:A6)", number(2.0)),
        ("=COUNT(2,\"A\",\"\",#REF!,#DIV/0!)", number(1.0)),
        ("=COUNT(\"5\",TRUE)", number(2.0)),
        ("=COUNT(#REF!)", number(0.0)),
        ("=COUNTA(#REF!)", number(1.0)),
        ("=COUNT({1,\"a\",3})", number(2.0)),
        ("=COUNT(1/(A1:A4=1))", number(1.0)),
        ("=AGGREGATE(15,6,B1:B4/{0;0;0;1},1)", number(100.0)),
        ("=AGGREGATE(15,6,{5;7;9},1)", number(5.0)),
        ("=AGGREGATE(15,6,B1:B4*1,1)", number(0.0)),
        ("=SUM(A1:A6)", error(CellError::Div0)),
        ("=AGGREGATE(9,6,A1:A6)", number(5.0)),
        ("=AGGREGATE(14,6,A1:A6,1)", number(4.0)),
        ("=AGGREGATE(15,6,ROW(A1:A6)/(A1:A6>0),2)", number(2.0)),
        ("=AGGREGATE(15,6,B1:B4/(A1:A4=4),1)", number(100.0)),
        (
            "=IFERROR(AGGREGATE(15,6,B1:B4/(A1:A4=9),1),\"none\")",
            text("none"),
        ),
        ("=SUBTOTAL(2,A1:A6)", number(2.0)),
        ("=SUBTOTAL(3,A1:A6)", number(5.0)),
        ("=SUBTOTAL(2,#REF!)", error(CellError::Ref)),
        ("=SUBTOTAL(103,#REF!)", error(CellError::Ref)),
        ("=RANK(B1,(B1:B2,B4),1)", number(2.0)),
        ("=VLOOKUP(9,B1:B4,0,FALSE)", error(CellError::NA)),
        ("=VLOOKUP(1,B1:B4,0,FALSE)", error(CellError::Value)),
        (
            "=ADDRESS(2,3,3,TRUE,\"[Book1]Sheet1\")",
            text("[Book1]Sheet1!$C2"),
        ),
        ("=ADDRESS(1,1,1,TRUE,\"2024\")", text("'2024'!$A$1")),
        ("=ADDRESS(1,1,1,TRUE,\"데이터\")", text("데이터!$A$1")),
        ("=CELL(\"width\",A1)", number(8.0)),
        ("=CELL(\"protect\",A1)", number(1.0)),
    ];
    // An aggregate of `COUNT(1/(…))` counts matches where ranges are arrays.
    let (arrays, plain): (Vec<_>, Vec<_>) = cases
        .into_iter()
        .partition(|(formula, _)| formula.starts_with("=COUNT(1/"));
    check_formulas(&seeds, &plain);
    let arrays = arrays
        .into_iter()
        .map(|(formula, expected)| ("Formula2", "Z1", formula, expected))
        .collect::<Vec<_>>();
    check(&seeds, &arrays);
}

#[test]
fn references_made_from_arrays_calculate_one_by_one() {
    let seeds = [
        ("A1", number(1.0)),
        ("A2", number(2.0)),
        ("A3", number(3.0)),
        ("B1", text("x")),
        ("B2", text("y")),
        ("B3", text("x")),
        ("D1", text("A")),
        ("D2", text("B")),
    ];
    let cases = [
        (
            "=SUMPRODUCT(SUBTOTAL(9,OFFSET(A1,ROW(A1:A3)-ROW(A1),0)),(B1:B3=\"x\")*1)",
            number(4.0),
        ),
        (
            "=SUMPRODUCT(SUBTOTAL(103,OFFSET(B1,ROW(B1:B3)-ROW(B1),0))*(B1:B3=\"x\"))",
            number(2.0),
        ),
        ("=SUMPRODUCT(N(OFFSET(A1,{0,2},0)))", number(4.0)),
        (
            "=SUMPRODUCT(SUMIF(INDIRECT(D1:D2&\"1:\"&D1:D2&\"3\"),\">1\"))",
            number(5.0),
        ),
        (
            "=SUMPRODUCT(COUNTIF(INDIRECT({\"A1:A2\",\"A3\"}),\">1\"))",
            number(2.0),
        ),
    ];
    check_formulas(&seeds, &cases);
}

#[test]
fn paired_values_keep_their_rows_around_blank_cells() {
    let seeds = [
        ("A1", number(1.0)),
        ("A3", number(3.0)),
        ("A4", number(4.0)),
        ("A5", number(5.0)),
        ("B1", number(2.0)),
        ("B2", number(4.0)),
        ("B3", number(6.0)),
        ("B4", text("n/a")),
        ("B5", number(10.0)),
        ("C1", number(0.25)),
        ("C3", number(0.25)),
        ("C5", number(0.5)),
        ("D3", text("=NA()")),
    ];
    let cases = [
        ("=SLOPE(B1:B5,A1:A5)", number(2.0)),
        ("=INTERCEPT(B1:B5,A1:A5)", number(0.0)),
        ("=CORREL(A1:A5,B1:B5)", number(1.0)),
        ("=FORECAST(6,B1:B5,A1:A5)", number(12.0)),
        ("=SUMXMY2(A1:A5,B1:B5)", number(35.0)),
        ("=SUMX2PY2(A1:A2,B4:B5)", error(CellError::Div0)),
        ("=SUMXMY2(A1:A5,{2,4,6,\"\",10})", number(35.0)),
        ("=SUMXMY2(A1:A5,B1:B4)", error(CellError::NA)),
        ("=CORREL(A1:A5,D1:D5)", error(CellError::NA)),
        ("=PROB(A1:A5,C1:C5,3,5)", number(0.75)),
        (
            "=ROUND(T.TEST(A1:A5,B1:B5,2,1)-T.DIST.2T(3/SQRT(4/3),2),12)",
            number(0.0),
        ),
    ];
    check_formulas(&seeds, &cases);
}

#[test]
fn text_reads_as_a_condition_and_as_a_first_value() {
    let seeds = [
        ("A1", text("=UPPER(\"true\")")),
        ("B1", text("first")),
        ("B2", text("second")),
        ("C1", number(7.0)),
        ("C2", number(8.0)),
    ];
    let cases = [
        ("=IF(\"tRue\",\"A\",\"B\")", text("A")),
        ("=IF(\"FALSE\",\"A\",\"B\")", text("B")),
        ("=IF(\"yes\",\"A\",\"B\")", error(CellError::Value)),
        ("=IF(A1,\"A\",\"B\")", text("A")),
        ("=IF(\"1\",\"A\",\"B\")", error(CellError::Value)),
        ("=AND(\"1\",1)", error(CellError::Value)),
        ("=SUM(Y1:Y2)&\"\"", text("0")),
        ("=TEXT(SUMSQ(Y1:Y2),\"0.0\")", text("0.0")),
        ("=AND(\"TRUE\",1)", OmValue::Bool(true)),
        ("=OR(\"false\",0)", OmValue::Bool(false)),
        ("=AND(\"x\",1)", error(CellError::Value)),
        ("=T(B1:B2)", text("first")),
        ("=N(C1:C2)", number(7.0)),
        ("=SUBSTITUTE(\"as is\",\"\",\"!\")", text("as is")),
        ("=SUBSTITUTE(\"as is\",\"\",\"!\",1)", text("as is")),
    ];
    check_formulas(&seeds, &cases);
}

#[test]
fn an_approximate_lookup_stays_with_an_equal_value() {
    let seeds = [
        ("A1", number(0.0)),
        ("A2", number(1.0)),
        ("A3", number(534.0)),
        ("A4", number(-9.0)),
        ("A5", number(-2.0)),
        ("B1", number(1.0)),
        ("B2", number(2.0)),
        ("B3", number(2.0)),
        ("B4", number(2.0)),
        ("B5", number(3.0)),
    ];
    let cases = [
        ("=MATCH(534,A1:A5)", number(3.0)),
        ("=MATCH(2,B1:B5)", number(4.0)),
        ("=MATCH(2.5,B1:B5)", number(4.0)),
        ("=LOOKUP(2,1/(B1:B5=2),A1:A5)", number(-9.0)),
        ("=LOOKUP(1,1/(B1:B5=2),A1:A5)", number(-9.0)),
    ];
    check_formulas(&seeds, &cases);
}
