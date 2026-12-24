//! `GETPIVOTDATA` and `PivotTable.GetPivotData`.

use super::*;

fn crossed() -> Shape {
    let mut shape = Shape::new(SALES);
    shape.rows = vec![PRODUCT];
    shape.columns = vec![REGION];
    shape.location = ("A3:D8", 2, 1);
    shape
}

/// What a formula in the cell G1 of the worksheet with the pivot table is.
fn calculated(book: &mut Book, formula: &str) -> OmValue {
    let cell = [OmValue::Text("G1".to_string())];
    let cell = book.runtime.dispatch_invoke(book.sheet, "Range", &cell);
    let cell = expect_object_handle(cell.expect("Range"));
    let formula = OmValue::Text(formula.to_string());
    let set = book.runtime.dispatch_set(cell, "Formula", formula, &[]);
    set.expect("Formula");
    book.runtime
        .calculate_workbook_with_report(book.workbook)
        .expect("calculate");
    book.value("G1")
}

#[test]
fn formulas_find_the_values_that_a_pivot_table_shows() {
    let mut book = crossed().book();
    let reference = OmValue::from(CellValue::Error(CellError::Ref));
    let cases = [
        (r#"GETPIVOTDATA("Units",$A$3)"#, OmValue::Number(56.0)),
        (r#"GETPIVOTDATA("Sum of Units",C6)"#, OmValue::Number(56.0)),
        (
            r#"GETPIVOTDATA("",A3,"Region","South")"#,
            OmValue::Number(35.0),
        ),
        (
            r#"GETPIVOTDATA("Units",A3,"Product","apple")"#,
            OmValue::Number(23.0),
        ),
        (
            r#"GETPIVOTDATA("Units",A3,"Region","South","Product","Pear")"#,
            OmValue::Number(11.0),
        ),
        (
            r#"GETPIVOTDATA("Units",Sheet1!A3,"Product","Pear","Region","North")*2"#,
            OmValue::Number(10.0),
        ),
        // Nothing is shown there: no value, no such item, no such field, and no pivot table.
        (
            r#"GETPIVOTDATA("Units",A3,"Region","West")"#,
            reference.clone(),
        ),
        (
            r#"GETPIVOTDATA("Units",A3,"Shop","South")"#,
            reference.clone(),
        ),
        (r#"GETPIVOTDATA("Price",A3)"#, reference.clone()),
        (r#"GETPIVOTDATA("Units",F20)"#, reference.clone()),
        (r#"GETPIVOTDATA("Units",Data!A1)"#, reference),
    ];
    for (formula, expected) in cases {
        assert_eq!(
            calculated(&mut book, &format!("={formula}")),
            expected,
            "{formula}"
        );
    }
}

/// The value is that of the cell. A pivot table that says nothing for some items has a blank one.
#[test]
fn a_blank_value_of_a_pivot_table_is_zero_in_a_formula() {
    let mut book = crossed().book();
    let formula = r#"=GETPIVOTDATA("Units",A3,"Region","North","Product","Fig")+1"#;
    assert_eq!(calculated(&mut book, formula), OmValue::Number(1.0));
}

#[test]
fn items_that_are_not_shown_have_no_value() {
    let mut shape = crossed();
    shape.items = vec![(1, 2, r#"h="1""#)];
    shape.location = ("A3:D7", 2, 1);
    let mut book = shape.book();
    let formula = r#"=GETPIVOTDATA("Units",A3,"Product","Pear")"#;
    let reference = OmValue::from(CellValue::Error(CellError::Ref));
    assert_eq!(calculated(&mut book, formula), reference);
    let formula = r#"=GETPIVOTDATA("Units",A3)"#;
    assert_eq!(calculated(&mut book, formula), OmValue::Number(40.0));
}

/// The syntax of Excel 2000, with everything in one text, is not understood. Its values stay.
#[test]
fn the_old_syntax_keeps_the_stored_value() {
    let mut shape = crossed();
    shape.columns = Vec::new();
    shape.location = ("A3:B7", 1, 1);
    let mut package = shape.package("<sheetData/>", "");
    let sheet = "xl/worksheets/sheet1.xml";
    let cells = r#"<sheetData><row r="1"><c r="G1"><f>GETPIVOTDATA(A3,"Pear Units")</f><v>7</v></c><c r="H1"><f>G1+1</f></c></row></sheetData>"#;
    let xml = part_text(&package, sheet).replace("<sheetData/>", cells);
    package
        .replace_part_bytes(sheet, xml.into_bytes())
        .expect("replace part");
    let mut book = Book::open(package.to_bytes().expect("bytes"));
    let report = book.runtime.calculate_workbook_with_report(book.workbook);
    let report = report.expect("calculate");
    assert_eq!(report.unsupported.len(), 1, "{report:?}");
    assert_eq!(book.value("G1"), OmValue::Number(7.0));
}

#[test]
fn programs_get_the_cell_of_a_value() {
    let mut book = crossed().book();
    let table = book.pivot();
    let text = |text: &str| OmValue::Text(text.to_string());
    let cases: [(&[&str], &str); 4] = [
        (&[], "D8"),
        (&["Units"], "D8"),
        (&["Units", "Region", "North"], "B8"),
        (&["Units", "Region", "South", "Product", "Fig"], "C6"),
    ];
    for (args, expected) in cases {
        let args = args.iter().map(|arg| text(arg)).collect::<Vec<_>>();
        let cell = book.runtime.dispatch_invoke(table, "GetPivotData", &args);
        let cell = expect_object_handle(cell.expect("GetPivotData"));
        assert_eq!(book.text(cell, "Address").replace('$', ""), expected);
    }
    for args in [["Units", "Region", "West"], ["Units", "Shop", "South"]] {
        let args = args.map(text);
        assert!(
            book.runtime
                .dispatch_invoke(table, "GetPivotData", &args)
                .is_err()
        );
    }
}
