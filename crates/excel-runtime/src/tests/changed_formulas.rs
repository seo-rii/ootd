//! `Application.Calculate` calculates the formulas that a change concerns. In tests every such
//! calculation is compared with one of all formulas, so that these tests only need to make
//! changes and calculate.

use super::legacy_array_calculation::open_legacy_array_workbook;
use super::tables::{Book, n, t};
use super::*;
use crate::calculation_memory::CalculationMemory;
use crate::format_rect_address_with_flags;

impl Book {
    /// The addresses of the formulas that the next calculation is about, or `None` if it is
    /// about all of them.
    fn concerned(&mut self) -> Option<Vec<String>> {
        let context = self.runtime.calc_context(self.workbook).expect("context");
        let runtime = self.runtime.runtime_workbook(self.workbook).expect("book");
        let memory = runtime.calculation_memory.as_ref()?;
        let mut memory = CalculationMemory::clone(memory);
        let changes = memory.changed_formulas(&runtime.loaded.state, context.locale())?;
        let sheets = runtime.loaded.state.worksheets().iter();
        let sheets = sheets.filter_map(|sheet| changes.cells.get(&sheet.id));
        let address = |(row, column): &(u32, u32)| {
            format_rect_address_with_flags(Rect::single_cell(*row, *column), false, false)
        };
        Some(sheets.flatten().map(address).collect())
    }

    /// Fills `Z1:Z40` with formulas that a change elsewhere does not concern.
    fn add_bystanders(&mut self) {
        self.set_formula("Z1:Z40", "=ROW()*2");
    }

    /// The formulas that a value in a cell concerns, which is then calculated.
    fn concerned_by(&mut self, address: &str, value: OmValue) -> Vec<String> {
        self.set_value(address, value);
        let concerned = self.concerned().expect("some formulas");
        self.calculate();
        concerned
    }
}

#[test]
fn a_change_concerns_what_reads_it() {
    let mut book = Book::new(&["1|2|3", "4|5|6", "7|8|9"]);
    book.add_bystanders();
    book.set_formula("E1:E3", "=A1+B1");
    book.set_formula("F1", "=SUM(E1:E3)");
    book.set_formula("F2", "=IF(A1>0,B1,C1)");
    book.set_formula("F3", "=INDIRECT(\"C\"&A1)");
    book.set_formula("F4", "=SUMIF(A1:A3,\">1\",B1)");
    book.set_formula("F5", "=F1*2");
    assert_eq!(book.concerned(), None);
    book.calculate();
    assert_eq!(book.concerned(), Some(Vec::new()));

    let concerned = book.concerned_by("A2", n(40.0));
    assert_eq!(concerned, ["F1", "E2", "F4", "F5"]);
    assert_eq!(book.value("F5"), n(2.0 * (3.0 + 45.0 + 15.0)));
    // The branch that `IF` does not take is no reason to calculate it.
    assert_eq!(book.concerned_by("C1", n(30.0)), ["F3"]);
    assert_eq!(book.concerned_by("C2", n(30.0)), [""; 0]);
    // `SUMIF` reads as many cells as its criteria range has.
    assert_eq!(book.concerned_by("B3", n(80.0)), ["F1", "E3", "F4", "F5"]);
    // The formulas now read other cells.
    book.concerned_by("A1", n(-1.0));
    book.concerned_by("A1", n(2.0));
    assert_eq!(book.concerned_by("C2", n(31.0)), ["F3"]);
    assert_eq!(book.value("F3"), n(31.0));
    // The same value again is no change, and neither is a format.
    assert_eq!(book.concerned_by("C2", n(31.0)), [""; 0]);
    let cell = book.range("C2");
    let font = book.object(cell, "Font");
    book.set(font, "Bold", OmValue::Bool(true));
    assert_eq!(book.concerned(), Some(Vec::new()));
}

#[test]
fn changed_formulas_are_calculated_with_their_readers() {
    let mut book = Book::new(&["1|2", "4|5"]);
    book.add_bystanders();
    book.set_formula("D1", "=A1");
    book.set_formula("D2", "=D1+1");
    book.set_formula("D3", "=FORMULATEXT(D1)");
    book.set_formula("D4", "=ISFORMULA(D5)");
    book.calculate();
    book.set_formula("D1", "=B1");
    assert_eq!(
        book.concerned(),
        Some(vec!["D1".into(), "D2".into(), "D3".into()])
    );
    book.calculate();
    assert_eq!(book.value("D2"), n(3.0));
    assert_eq!(book.value("D3"), t("=B1"));
    // A formula in the place of a value, and a value in the place of a formula.
    book.set_formula("D5", "=A2");
    book.set_value("D1", n(10.0));
    book.calculate();
    assert_eq!(book.value("D2"), n(11.0));
    assert_eq!(
        book.value("D3"),
        OmValue::from(CellValue::Error(CellError::NA))
    );
    assert_eq!(book.value("D4"), OmValue::Bool(true));
    let cell = book.range("D5");
    book.call(cell, "ClearContents", &[]);
    book.calculate();
    assert_eq!(book.value("D4"), OmValue::Bool(false));
}

#[test]
fn some_formulas_are_always_calculated() {
    let mut book = Book::new(&["1", "2", "3"]);
    book.add_bystanders();
    book.set_formula("C1", "=RAND()");
    book.set_formula("C2", "=C1*2");
    book.set_formula("C3", "=NOW()");
    book.set_formula("C4", "=SUBTOTAL(109,A1:A3)");
    book.set_formula("C5", "=SUBTOTAL(109,A1:A3)*0+OFFSET(A1,1,0)");
    book.set_formula("C6", "=OFFSET(A1,1,0)");
    book.calculate();
    let drawn = book.value("C1");
    let always = ["C1", "C2", "C3", "C4", "C5"].map(String::from).to_vec();
    assert_eq!(book.concerned(), Some(always));
    book.calculate();
    assert_ne!(book.value("C1"), drawn);
    // Which rows are hidden is not among the cells.
    let row = book.range("A2:A2");
    let row = book.object(row, "EntireRow");
    book.set(row, "Hidden", OmValue::Bool(true));
    book.calculate();
    assert_eq!(book.value("C4"), n(4.0));
}

#[test]
fn names_tables_and_worksheets_concern_all_formulas() {
    let mut book = Book::new(&["Qty|Price", "4|5", "6|7"]);
    book.add_bystanders();
    let names = book.object(book.workbook.0, "Names");
    book.call(names, "Add", &[t("Rate"), t("=Sheet1!$A$2")]);
    book.add_table("A1:B3", 1.0);
    book.set_formula("D1", "=Rate*2");
    book.set_formula("D2", "=SUM(Table1[Price])");
    book.calculate();
    assert_eq!(book.concerned(), Some(Vec::new()));
    assert_eq!(book.concerned_by("A2", n(8.0)), ["D1"]);
    assert_eq!(book.concerned_by("B3", n(9.0)), ["D2"]);
    let name = book.item(names, "Item", t("Rate"));
    book.set(name, "RefersTo", t("=Sheet1!$A$3"));
    assert_eq!(book.concerned(), None);
    book.calculate();
    assert_eq!(book.value("D1"), n(12.0));
    book.set(book.sheet, "Name", t("Other"));
    assert_eq!(book.concerned(), None);
    book.calculate();
    assert_eq!(book.concerned(), Some(Vec::new()));
}

#[test]
fn arrays_change_as_a_whole() {
    let mut book = Book::new(&["3|1", "1|2", "2|3"]);
    book.add_bystanders();
    let anchor = book.range("D1");
    book.set(anchor, "Formula2", t("=SORT(A1:A3)"));
    book.set_formula("E1", "=D3");
    book.set_formula("E2", "=SUM(D1#)");
    book.calculate();
    assert_eq!(book.value("E1"), n(3.0));
    assert_eq!(book.concerned_by("A2", n(9.0)), ["D1", "E1", "E2"]);
    assert_eq!(book.value("E1"), n(9.0));

    // An array that gets more values, and one that has no room.
    let anchor = book.range("J1");
    book.set(anchor, "Formula2", t("=FILTER(A1:A3,A1:A3>2)"));
    book.set_formula("K1", "=J3");
    book.calculate();
    book.set_value("A3", n(4.0));
    book.calculate();
    assert_eq!(book.value("K1"), n(4.0));
    book.set_value("A3", n(0.0));
    book.calculate();
    book.set_value("J3", t("in the way"));
    book.set_value("A3", n(4.0));
    book.calculate();
    let spill = OmValue::from(CellValue::Error(CellError::Spill));
    assert_eq!(book.value("J1"), spill);
    let cell = book.range("J3");
    book.call(cell, "ClearContents", &[]);
    book.calculate();
    assert_eq!(book.value("K1"), n(4.0));
}

#[test]
fn legacy_arrays_change_as_a_whole() {
    let (runtime, workbook, sheet) = open_legacy_array_workbook();
    let mut book = Book {
        runtime,
        workbook,
        sheet,
    };
    book.add_bystanders();
    book.set_formula("R1", "=J2");
    book.set_formula("R2", "=O2+1");
    book.set_formula("R3", "=M1");
    book.calculate();
    assert_eq!(book.concerned(), Some(Vec::new()));
    let concerned = book.concerned_by("A2", n(7.0));
    assert_eq!(concerned, ["J1", "K1", "M1", "N1", "R1", "R2", "R3"]);
    assert_eq!(book.value("O2"), n(7.0));
    assert_eq!(book.value("R2"), n(8.0));
}

#[test]
fn circles_and_formulas_without_a_value_are_remembered() {
    let mut book = Book::new(&["1|2"]);
    book.add_bystanders();
    book.set_formula("D1", "=A1/0");
    book.set_formula("D2", "=IFERROR(D1,B1)");
    book.set_formula("D3", "=NOSUCHFUNCTION(A1)");
    book.set_formula("D4", "=IFERROR(D3,5)+B1");
    book.calculate();
    book.concerned_by("B1", n(3.0));
    book.concerned_by("A1", n(3.0));
    let report = book.runtime.calculate_workbook_with_report(book.workbook);
    let report = report.expect("report");
    let row = |cell: &CalculationCell| (cell.row, cell.column);
    let errors = report.errors.iter().map(|error| row(&error.cell));
    assert!(errors.eq([(1, 4)]) || !report.errors.is_empty());
    assert_eq!(
        report.evaluated.len() + report.errors.len() + report.unsupported.len(),
        44
    );

    book.set_formula("E1", "=E2");
    book.set_formula("E2", "=E1+A1");
    book.calculate();
    assert_eq!(book.concerned(), None);
    book.set_formula("E2", "=A1");
    book.calculate();
    assert_eq!(book.value("E1"), n(3.0));
    assert_eq!(book.concerned(), Some(Vec::new()));
}

#[test]
fn a_workbook_that_changed_since_is_saved_without_the_state_of_its_calculation() {
    let mut book = Book::new(&["1|2"]);
    book.add_bystanders();
    book.set_formula("D1", "=A1");
    book.calculate();
    let inputs = |book: &Book| {
        let runtime = book.runtime.runtime_workbook(book.workbook).expect("book");
        let snapshot = runtime.calculation_snapshot.as_ref().expect("snapshot");
        let inputs = snapshot.inputs.as_ref().expect("inputs");
        inputs.are_those_of(&runtime.loaded.state)
    };
    assert!(inputs(&book));
    let cell = book.range("A1");
    let font = book.object(cell, "Font");
    book.set(font, "Bold", OmValue::Bool(true));
    assert!(inputs(&book));
    book.set_value("A1", n(9.0));
    assert!(!inputs(&book));
    book.set_value("A1", n(1.0));
    assert!(inputs(&book));
    let names = book.object(book.workbook.0, "Names");
    book.call(names, "Add", &[t("Rate"), t("=Sheet1!$A$2")]);
    assert!(!inputs(&book));
}

#[test]
fn a_calculation_is_forgotten_when_most_cells_move() {
    let mut book = Book::new(&["1|2"]);
    book.set_formula("A2:D1000", "=A1+1");
    book.calculate();
    let row = book.range("A990");
    let row = book.object(row, "EntireRow");
    book.call(row, "Insert", &[]);
    book.calculate();
    let row = book.range("A990");
    let row = book.object(row, "EntireRow");
    book.call(row, "Delete", &[]);
    assert!(book.concerned().is_some_and(|formulas| formulas.len() < 60));
    book.calculate();
    let row = book.range("A2");
    let row = book.object(row, "EntireRow");
    book.call(row, "Insert", &[]);
    let runtime = book.runtime.runtime_workbook(book.workbook).expect("book");
    assert!(runtime.calculation_memory.is_none());
    let snapshot = runtime.calculation_snapshot.as_ref().expect("snapshot");
    assert!(snapshot.inputs.is_none());
    book.calculate();
    assert_eq!(book.value("A999"), n(998.0));
}

/// Numbers that look random and are the same in every run.
struct Draws(u32);

impl Draws {
    fn below(&mut self, limit: u32) -> u32 {
        self.0 ^= self.0 << 13;
        self.0 ^= self.0 >> 17;
        self.0 ^= self.0 << 5;
        self.0 % limit
    }

    fn one_of<'a>(&mut self, choices: &[&'a str]) -> &'a str {
        choices[self.below(choices.len() as u32) as usize]
    }
}

#[test]
fn any_changes_give_what_a_calculation_of_all_formulas_gives() {
    // `P` stands for the column before that of the formula, so that there are no circles.
    const FORMULAS: &[&str] = &[
        "=A1+B1*2",
        "=SUM(A$1:A1)",
        "=SUM(A:B)",
        "=IF(A1>5,P1,C1)",
        "=IFERROR(VLOOKUP(A1,$A$1:$C$12,3,FALSE),\"none\")",
        "=INDEX($A$1:$C$12,MOD(ROW(),12)+1,2)",
        "=COUNTIF($A$1:$A$12,A1)",
        "=SUMIF($A$1:$A$12,\">4\",B$1)",
        "=SUMIFS(P$1:P$12,$A$1:$A$12,\"<\"&A1)",
        "=OFFSET(A1,1,0)",
        "=INDIRECT(\"P\"&(MOD(A1,3)+1))",
        "=SUBTOTAL(9,P$1:P$12)",
        "=CHOOSE(MOD(A1,3)+1,B1,P1,P2)",
        "=P1/C1",
        "=ISERROR(P1)",
        "=IFERROR(P1,0)+1",
        "=MAX(A1:P1)",
        "=SUMPRODUCT(($A$1:$A$12>3)*$B$1:$B$12)",
        "=Rate*A1",
        "=NOSUCHFUNCTION(A1)",
        "=COUNTA(A$1:P$12)",
        "=MATCH(A1,$A$1:$A$12,0)",
        "=AVERAGE(P1:P2)",
        "=TEXT(P1,\"0.0\")&B1",
        "=DSUM($A$1:$C$12,2,$M$1:$M$2)",
        "=ROW()+COLUMN()",
        "=$O$3",
        "=SUM(O1#)",
        "=SUM($Q$1:$Q$9)",
    ];
    const SEED: u32 = 77;
    const ROUNDS: usize = 8;
    const ARRAYS: &[&str] = &[
        "=SORT(A1:A12)",
        "=FILTER(B1:B12,A1:A12>4,0)",
        "=UNIQUE(A1:A12)",
        "=TRANSPOSE(A1:A3)",
        "=SEQUENCE(MOD(A2,4)+1)",
        "=A1:A12*2",
    ];
    let formula = |draws: &mut Draws, column: &str| {
        let before = (column.as_bytes()[0] - 1) as char;
        let formula = draws.one_of(FORMULAS);
        let mut output = String::new();
        let mut rest = formula;
        while let Some(place) = rest.find('P') {
            let after = rest[place + 1..].chars().next().unwrap_or(' ');
            let is_column = !rest[..place].ends_with(char::is_alphabetic) && !after.is_alphabetic();
            output.push_str(&rest[..place]);
            output.push(if is_column { before } else { 'P' });
            rest = &rest[place + 1..];
        }
        output + rest
    };
    let mut draws = Draws(SEED);
    let (mut some, mut all) = (0, 0);
    for _ in 0..ROUNDS {
        let mut book = Book::new(&["2|3|4", "5|6|7", "8|9|1"]);
        let names = book.object(book.workbook.0, "Names");
        book.call(names, "Add", &[t("Rate"), t("=Sheet1!$C$2")]);
        book.set_formula("AZ1:AZ60", "=ROW()+$A$1*0+1");
        for column in ["E", "F", "G", "H"] {
            let (formula, range) = (formula(&mut draws, column), format!("{column}1:{column}12"));
            book.set_formula(&range, &formula);
        }
        book.calculate();
        for _ in 0..60 {
            for _ in 0..=draws.below(3) {
                let row = 1 + draws.below(12);
                match draws.below(20) {
                    0..8 => {
                        let address = format!("{}{row}", draws.one_of(&["A", "B", "C"]));
                        let value = match draws.below(8) {
                            0 => OmValue::Empty,
                            1 => t("text"),
                            _ => n(draws.below(10).into()),
                        };
                        book.set_value(&address, value);
                    }
                    8..13 => {
                        let column = draws.one_of(&["E", "F", "G", "H"]);
                        let formula = formula(&mut draws, column);
                        book.set_formula(&format!("{column}{row}"), &formula);
                    }
                    13 => {
                        let address = format!("{}{row}", draws.one_of(&["E", "F", "G"]));
                        book.set_value(&address, n(1.0));
                    }
                    14 | 15 => {
                        let anchor = book.range(draws.one_of(&["O1", "Q1", "S3", "U2"]));
                        // A place where an array is may refuse another formula.
                        let formula = t(draws.one_of(ARRAYS));
                        let _ = book.runtime.dispatch_set(anchor, "Formula2", formula, &[]);
                    }
                    16 => {
                        let cell = book.range(&format!("P{row}"));
                        let _ = book.runtime.dispatch_set(cell, "Value", n(5.0), &[]);
                    }
                    17 => {
                        let row = book.range(&format!("A{row}"));
                        let row = book.object(row, "EntireRow");
                        let hidden = OmValue::Bool(draws.below(2) == 0);
                        book.set(row, "Hidden", hidden);
                    }
                    18 if draws.below(3) == 0 => {
                        let cells = book.range(&format!("A{row}:C{row}"));
                        let member = draws.one_of(&["Insert", "Delete"]);
                        let _ = book.runtime.dispatch_invoke(cells, member, &[]);
                    }
                    _ => {
                        let from = book.range(&format!("A{row}:H{row}"));
                        let to = book.range(&format!("A{}", 1 + draws.below(12)));
                        let to = [OmValue::Object(to)];
                        let _ = book.runtime.dispatch_invoke(from, "Copy", &to);
                    }
                }
            }
            match book.concerned() {
                Some(_) => some += 1,
                None => all += 1,
            }
            book.calculate();
        }
    }
    assert!(some > all / 2, "{some} of {}", some + all);
}
