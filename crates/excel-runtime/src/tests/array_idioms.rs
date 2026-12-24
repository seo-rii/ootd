use super::formula_checks::{check, check_formulas, error, number, text};
use super::*;

/// A1:C6 is a small sales list: region, product, amount. E1:E3 hold lookup keys.
fn seeds() -> Vec<(&'static str, OmValue)> {
    vec![
        ("A1", text("North")),
        ("B1", text("pen")),
        ("C1", number(10.0)),
        ("A2", text("South")),
        ("B2", text("ink")),
        ("C2", number(20.0)),
        ("A3", text("North")),
        ("B3", text("ink")),
        ("C3", number(30.0)),
        ("A4", text("East")),
        ("B4", text("pen")),
        ("C4", number(40.0)),
        ("A5", text("South")),
        ("B5", text("pen")),
        ("C5", number(50.0)),
        ("E1", text("South")),
        ("E2", text("pen")),
        ("E3", number(25.0)),
        ("G1", number(45_292.0)),
        ("G2", number(45_323.0)),
        ("G3", number(45_325.0)),
    ]
}

#[test]
fn functions_of_single_values_apply_to_each_element() {
    let cases = [
        ("=SUMPRODUCT(LEN(A1:A5))", number(24.0)),
        ("=SUMPRODUCT(--(LEFT(A1:A5,1)=\"S\"),C1:C5)", number(70.0)),
        ("=SUMPRODUCT((MONTH(G1:G3)=2)*1)", number(2.0)),
        ("=SUMPRODUCT(--ISNUMBER(SEARCH(\"o\",A1:A5)))", number(4.0)),
        ("=SUMPRODUCT(ROUND(C1:C5/3,0))", number(50.0)),
        (
            "=SUMPRODUCT(--(TEXT(G1:G3,\"yyyy-mm\")=\"2024-02\"))",
            number(2.0),
        ),
        ("=SUMPRODUCT(MOD(C1:C5,20))", number(30.0)),
        ("=SUMPRODUCT(--EXACT(B1:B5,\"pen\"))", number(3.0)),
        (
            "=SUMPRODUCT(LEN(A1:A5)-LEN(SUBSTITUTE(A1:A5,\"o\",\"\")))",
            number(4.0),
        ),
        ("=SUMPRODUCT(--NOT(A1:A5=\"East\"))", number(4.0)),
        (
            "=SUMPRODUCT(IFERROR(1/(C1:C5-30),0))",
            number(1.0 / -20.0 + 1.0 / -10.0 + 0.1 + 0.05),
        ),
        ("=SUM(LEN({\"a\",\"bcd\"}))", number(4.0)),
        ("=SUMPRODUCT(MAX((A1:A5=E1)*C1:C5))", number(50.0)),
        ("=LOOKUP(2,1/((A1:A5=E1)*(B1:B5=E2)),C1:C5)", number(50.0)),
        ("=SUMPRODUCT((ROW(A1:A5)>2)*C1:C5)", number(120.0)),
    ];
    let addresses = (1..=cases.len())
        .map(|row| format!("Z{row}"))
        .collect::<Vec<_>>();
    let cases = cases
        .iter()
        .zip(&addresses)
        .map(|((formula, expected), address)| {
            ("Formula", address.as_str(), *formula, expected.clone())
        })
        .collect::<Vec<_>>();
    check(&seeds(), &cases);
}

#[test]
fn array_functions_take_computed_arrays() {
    check(
        &seeds(),
        &[
            ("Formula2", "J1", "=FILTER(C1:C5,A1:A5=E1)", number(20.0)),
            (
                "Formula2",
                "K1",
                "=SUM(FILTER(C1:C5,(A1:A5=E1)*(B1:B5=E2)))",
                number(50.0),
            ),
            ("Formula2", "L1", "=FILTER(A1:C5,C1:C5>E3)", text("North")),
            (
                "Formula2",
                "P1",
                "=FILTER(C1:C5,A1:A5=\"West\",\"none\")",
                text("none"),
            ),
            ("Formula2", "Q1", "=SORT(UNIQUE(A1:A5))", text("East")),
            ("Formula2", "R1", "=ROWS(UNIQUE(A1:A5))", number(3.0)),
            (
                "Formula2",
                "S1",
                "=COUNTA(UNIQUE(FILTER(B1:B5,C1:C5>15)))",
                number(2.0),
            ),
            ("Formula2", "T1", "=TAKE(SORT(C1:C5,,-1),2)", number(50.0)),
            (
                "Formula2",
                "U1",
                "=TEXTJOIN(\",\",TRUE,SORT(UNIQUE(B1:B5)))",
                text("ink,pen"),
            ),
            ("Formula2", "V1", "=INDEX(SORT(C1:C5,1,-1),2)", number(40.0)),
            (
                "Formula2",
                "W1",
                "=SUM(TRANSPOSE(C1:C5)*{1,0,0,0,1})",
                number(60.0),
            ),
            (
                "Formula2",
                "X1",
                "=XLOOKUP(1,(A1:A5=E1)*(B1:B5=E2),C1:C5)",
                number(50.0),
            ),
            (
                "Formula2",
                "Y1",
                "=INDEX(C1:C5,MATCH(1,(A1:A5=E1)*(B1:B5=E2),0))",
                number(50.0),
            ),
            (
                "Formula2",
                "Z1",
                "=INDEX(C1:C5,MATCH(E1&E2,A1:A5&B1:B5,0))",
                number(50.0),
            ),
            (
                "Formula2",
                "AA1",
                "=MAX(IF(A1:A5=\"North\",C1:C5))",
                number(30.0),
            ),
            ("Formula2", "AB1", "=SUM(LARGE(C1:C5,{1,2}))", number(90.0)),
            (
                "Formula2",
                "AC1",
                "=VLOOKUP(E1,CHOOSE({1,2},A1:A5,C1:C5),2,FALSE)",
                number(20.0),
            ),
            (
                "Formula2",
                "AD1",
                "=SUM(VLOOKUP({\"North\",\"East\"},A1:C5,3,FALSE))",
                number(50.0),
            ),
            (
                "Formula2",
                "AE1",
                "=SMALL(IF(A1:A5=E1,ROW(A1:A5)),2)",
                number(5.0),
            ),
            (
                "Formula2",
                "AF1",
                "=SUM(--(FREQUENCY(C1:C5,{15,35})>0))",
                number(3.0),
            ),
            (
                "Formula2",
                "AG1",
                "=SUM(MMULT({1,2;3,4},{1;1}))",
                number(10.0),
            ),
            (
                "Formula2",
                "AH1",
                "=LET(x,FILTER(C1:C5,B1:B5=\"pen\"),SUM(x)/COUNT(x))",
                number(100.0 / 3.0),
            ),
            (
                "Formula2",
                "AI1",
                "=SUM(BYROW(C1:C5,LAMBDA(r,SUM(r)*2)))",
                number(300.0),
            ),
            (
                "Formula2",
                "AJ1",
                "=SUM(MAP(C1:C5,LAMBDA(v,v+1)))",
                number(155.0),
            ),
            (
                "Formula2",
                "AK1",
                "=TEXTJOIN(\"-\",TRUE,TEXTSPLIT(\"a,b,c\",\",\"))",
                text("a-b-c"),
            ),
            (
                "Formula2",
                "AL1",
                "=SUM(SEQUENCE(3)*SEQUENCE(1,2))",
                number(18.0),
            ),
            ("Formula2", "AM1", "=XLOOKUP(E1,A1:A5,B1:C5)", text("ink")),
            ("Formula2", "AO1", "=INDEX(A1:C5,2,0)", text("South")),
            ("Formula2", "AS1", "=SUM(INDEX(A1:C5,0,3))", number(150.0)),
            ("Formula2", "AT1", "=SUM(C1:INDEX(C1:C5,3))", number(60.0)),
            ("Formula2", "AU1", "=SUM(OFFSET(C1,1,0,3,1))", number(90.0)),
            (
                "Formula2",
                "AV1",
                "=STDEV.P(IF(A1:A5=\"North\",C1:C5))",
                number(10.0),
            ),
            (
                "Formula2",
                "AW1",
                "=PERCENTILE.INC(IF(C1:C5>10,C1:C5),0.5)",
                number(35.0),
            ),
            ("Formula2", "AX1", "=AND(C1:C5>5)", OmValue::Bool(true)),
            ("Formula2", "AY1", "=SUM(ABS(C1:C5-30))", number(60.0)),
            ("Formula2", "AZ1", "=LEN(A1:A5)", number(5.0)),
            ("Formula2", "BA2", "=SORTBY(A1:A5,C1:C5,-1)", text("South")),
            (
                "Formula2",
                "BB1",
                "=SUM(CHOOSECOLS(A1:C5,3))",
                number(150.0),
            ),
            (
                "Formula2",
                "BC1",
                "=SUM(VSTACK(C1:C2,C4:C5))",
                number(120.0),
            ),
            (
                "Formula2",
                "BD1",
                "=TEXTJOIN(\",\",TRUE,IF(C1:C5>25,A1:A5,\"\"))",
                text("North,East,South"),
            ),
        ],
    );
}

#[test]
fn lookups_match_like_excel() {
    let mut seeds = seeds();
    seeds.extend([
        ("L1", number(1.0)),
        ("L2", text("skip")),
        ("L3", number(3.0)),
        ("L5", number(5.0)),
        ("M1", text("a*b")),
        ("M2", text("axb")),
        ("M3", text("Straße")),
        ("M4", text("12")),
        ("M5", number(12.0)),
        ("N1", number(7.0)),
        ("O1", number(8.0)),
        ("P1", number(9.0)),
    ]);
    let cases = [
        // Text matches without case and by wildcards; `~` makes a wildcard literal.
        ("=MATCH(\"so*\",A1:A5,0)", number(2.0)),
        ("=VLOOKUP(\"*st\",A1:C5,3,FALSE)", number(40.0)),
        ("=MATCH(\"a~*b\",M1:M5,0)", number(1.0)),
        ("=MATCH(\"a?b\",M2:M5,0)", number(1.0)),
        ("=MATCH(\"STRASSE\",M1:M5,0)", error(CellError::NA)),
        // Text and numbers never equal each other.
        ("=MATCH(12,M1:M5,0)", number(5.0)),
        ("=MATCH(\"12\",M1:M5,0)", number(4.0)),
        // Approximate matches pass over text and blanks.
        ("=MATCH(4,L1:L5)", number(3.0)),
        ("=MATCH(1E+99,L1:L5)", number(5.0)),
        ("=LOOKUP(\"zzz\",A1:A5)", text("South")),
        ("=LOOKUP(4,L1:L5,C1:C5)", number(30.0)),
        ("=LOOKUP(25,C1:D5)", OmValue::Number(0.0)),
        // One index into a row counts its columns, and an empty index is all of them.
        ("=INDEX(N1:P1,2)", number(8.0)),
        ("=SUM(INDEX(N1:P1,0))", number(24.0)),
        ("=SUM(INDEX(A1:C5,,3))", number(150.0)),
        ("=INDEX(C1:C5,2.9)", number(20.0)),
        ("=INDEX((A1:A5,C1:C5),3,1,2)", number(30.0)),
        // An omitted last argument is an exact match, a missing one an approximate match.
        ("=VLOOKUP(\"East\",A1:C5,3,)", number(40.0)),
        ("=MATCH(1,A1:C5,0)", error(CellError::NA)),
        ("=VLOOKUP(\"none\",A1:C5,3,FALSE)", error(CellError::NA)),
        ("=XLOOKUP(\"none\",A1:A5,C1:C5,\"?\")", text("?")),
        ("=XLOOKUP(\"South\",A1:A5,C1:C5,,0,-1)", number(50.0)),
        ("=XLOOKUP(35,C1:C5,A1:A5,,-1)", text("North")),
        ("=XLOOKUP(35,C1:C5,A1:A5,,1)", text("East")),
        ("=XMATCH(\"e*\",A1:A5,2)", number(4.0)),
    ];
    check_formulas(&seeds, &cases);
}

#[test]
fn references_come_from_operators_and_functions() {
    let cases = [
        ("=SUM(C1:INDEX(C1:C5,3))", number(60.0)),
        ("=SUM(INDEX(C1:C5,2):INDEX(C1:C5,4))", number(90.0)),
        ("=SUM(OFFSET(C1,1,0):C5)", number(140.0)),
        ("=SUM(IF(TRUE,C1:C5,0))", number(150.0)),
        ("=SUM(IF(FALSE,C1:C5,7))", number(7.0)),
        ("=SUM(CHOOSE(2,A1:A5,C1:C5))", number(150.0)),
        ("=SUM(C1:C3 A2:C5)", number(50.0)),
        ("=C1:C3 A2:C2", number(20.0)),
        ("=SUM(A1:A2 C1:C2)", error(CellError::Null)),
        ("=SUM((C1:C2,C5))", number(80.0)),
        ("=SUM(OFFSET(C5,0,0,-2,1))", number(90.0)),
        ("=SUM(Sheet1!C1:Sheet1!C2)", number(30.0)),
        ("=SUM(INDIRECT(\"C\"&1):INDIRECT(\"C\"&2))", number(30.0)),
        ("=ROWS(TRIMRANGE(C1:C100))", number(5.0)),
        ("=ROWS(TRIMRANGE({\"\";1;\"\"}))", number(3.0)),
        ("=SUM(TRIMRANGE({1,2;3,4},2,))", number(10.0)),
        ("=ROWS(_xlfn._TRO_TRAILING(C:C))", number(5.0)),
        ("=IFERROR(INDEX(C1:C5,9),\"none\")", text("none")),
        ("=IF(TRUE,1,NOFUNCTION(2))", number(1.0)),
        ("=IFS(FALSE,1,TRUE,2)", number(2.0)),
        ("=SWITCH(E3,24,\"a\",25,\"b\",\"c\")", text("b")),
        ("=SWITCH(E3,24,\"a\",\"c\")", text("c")),
    ];
    check_formulas(&seeds(), &cases);
}

#[test]
fn criteria_and_lookups_repeat_over_arrays() {
    let cases = [
        ("=SUM(COUNTIF(A1:A5,{\"North\",\"East\"}))", number(3.0)),
        ("=SUMPRODUCT(1/COUNTIF(A1:A5,A1:A5))", number(3.0)),
        ("=SUMPRODUCT(SUMIF(A1:A5,E1:E2,C1:C5))", number(70.0)),
        (
            "=SUMPRODUCT(ISNUMBER(MATCH(A1:A5,{\"East\",\"North\"},0))*C1:C5)",
            number(80.0),
        ),
        (
            "=SUMPRODUCT(LARGE(C1:C5,ROW(INDIRECT(\"1:2\"))))",
            number(90.0),
        ),
        ("=SUM(SMALL(C1:C5,{1,2,3}))", number(60.0)),
        ("=SUM(INDEX(C1:C5,N(IF(1,{1,3}))))", number(40.0)),
        ("=SUM(IF({1,0},C1:C5,1))", number(155.0)),
        ("=COUNTA({1,\"a\",TRUE})", number(3.0)),
        ("=COUNTA(\"text\",#N/A)", number(2.0)),
        ("=SUM(IF(ISNUMBER({1,\"x\",3}),1,0))", number(2.0)),
        ("=MATCH(TRUE,{FALSE,TRUE},0)", number(2.0)),
        ("=AVERAGE(IFERROR({1,#N/A,3},\"\"))", number(2.0)),
    ];
    check_formulas(&seeds(), &cases);
}

#[test]
fn array_functions_cover_their_edge_cases() {
    let cases = [
        ("Formula2", "Z1", "=SUM(TAKE(C1:C5,9))", number(150.0)),
        ("Formula2", "Z2", "=TAKE(C1:C5,0)", error(CellError::Calc)),
        ("Formula2", "Z3", "=DROP(C1:C5,5)", error(CellError::Calc)),
        ("Formula2", "Z4", "=SUM(DROP(C1:C5,-3))", number(30.0)),
        (
            "Formula2",
            "Z5",
            "=WRAPROWS(A1:B2,2)",
            error(CellError::Value),
        ),
        (
            "Formula2",
            "Z6",
            "=TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"a=1;b\",\"=\",\";\",,,\"-\"))",
            text("a|1|b|-"),
        ),
        (
            "Formula2",
            "Z7",
            "=TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"a, b;c\",{\", \",\";\"}))",
            text("a|b|c"),
        ),
        (
            "Formula2",
            "Z8",
            "=SUM(FREQUENCY(C1:C5,{35,15}))",
            number(5.0),
        ),
        (
            "Formula2",
            "Z9",
            "=INDEX(FREQUENCY(C1:C5,{35,15}),1)",
            number(2.0),
        ),
        (
            "Formula2",
            "Z10",
            "=TEXTJOIN(\",\",TRUE,SORT(A1:C5,{1,3},{1,-1}))",
            text("East,pen,40,North,ink,30,North,pen,10,South,pen,50,South,ink,20"),
        ),
        (
            "Formula2",
            "Z11",
            "=INDEX(MINVERSE({2,0;0,4}),2,2)",
            number(0.25),
        ),
        ("Formula2", "Z12", "=MDETERM(MUNIT(3))", number(1.0)),
        (
            "Formula2",
            "Z13",
            "=MMULT({1,2},{1,2})",
            error(CellError::Value),
        ),
        (
            "Formula2",
            "Z14",
            "=TEXTJOIN(\",\",TRUE,SCAN(0,{1,2,3},LAMBDA(a,b,a+b)))",
            text("1,3,6"),
        ),
        (
            "Formula2",
            "Z15",
            "=REDUCE(,{1,2,3},LAMBDA(a,b,a*b))",
            number(6.0),
        ),
        (
            "Formula2",
            "Z16",
            "=SUM(MAKEARRAY(2,3,LAMBDA(r,c,r*c)))",
            number(18.0),
        ),
        ("Formula2", "Z17", "=SUM(BYROW(C1:D5,SUM))", number(150.0)),
        (
            "Formula2",
            "Z18",
            "=TEXTJOIN(\",\",TRUE,UNIQUE({\"a\",\"A\",\"b\"},TRUE))",
            text("a,b"),
        ),
        (
            "Formula2",
            "Z19",
            "=TEXTJOIN(\",\",TRUE,UNIQUE({1;2;1},,TRUE))",
            text("2"),
        ),
        (
            "Formula2",
            "Z20",
            "=COLUMNS(HSTACK(A1:B2,C1:C3))",
            number(3.0),
        ),
        (
            "Formula2",
            "Z21",
            "=INDEX(HSTACK(A1:B2,C1:C3),3,1)",
            error(CellError::NA),
        ),
        (
            "Formula2",
            "Z22",
            "=SUM(FILTER({1,2,3},{1,0,1}))",
            number(4.0),
        ),
    ];
    check(&seeds(), &cases);
}

#[test]
fn numbers_read_exponents() {
    let cases = [
        ("=1.5E+3", number(1500.0)),
        ("=2e-2*100", number(2.0)),
        ("=1E3", number(1000.0)),
        ("=LOOKUP(9.99999999999999E+307,C1:C5)", number(50.0)),
        ("=SUM({1E2,-1E1})", number(90.0)),
        ("=AVERAGEA(1,\"x\")", error(CellError::Value)),
    ];
    check_formulas(&seeds(), &cases);
}

#[test]
fn arrays_that_depend_on_other_arrays_settle_in_one_calculation() {
    let seeds = [
        ("A1", text("b")),
        ("A2", text("a")),
        ("A3", text("b")),
        ("A4", text("c")),
    ];
    // Each formula stands before the one that it depends on.
    let cases = [
        (
            "Formula2",
            "C1",
            "=TEXTJOIN(\"-\",TRUE,D1#)",
            text("a1-b2-c1"),
        ),
        (
            "Formula2",
            "D1",
            "=SORT(E1#)&COUNTIF(A1:A4,SORT(E1#))",
            text("a1"),
        ),
        ("Formula2", "E1", "=UNIQUE(A1:A4)", text("b")),
        ("Formula2", "D9", "=SUM(E9:F10)", number(10.0)),
        ("Formula2", "E9", "=SEQUENCE(2,ROWS(E1#)-1)", number(1.0)),
        ("Formula2", "H1", "=SEQUENCE(2)", error(CellError::Spill)),
        ("Formula2", "H2", "=ROWS(E1#)", number(3.0)),
    ];
    check(&seeds, &cases);
}
