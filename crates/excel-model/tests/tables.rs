//! How tables, their cells, and the formulas that name them change together.

use std::collections::BTreeMap;

use excel_model::{
    CellShift, CellShiftDirection, ColumnTotals, DefinedNameTable, Table, TableFormula,
    TableHeaders, TotalsCalculation, WorkbookState, WorkbookStateParts, WorksheetData,
};
use office_common::{
    CellValue, FileFormat, FormulaSource, NameScope, NameValidationMode, OmArray, OmErrorCode,
    OmResult, OmValue, RangeRef, Rect, SheetId, SheetKind, SheetScope, SheetVisibility,
    StructuralShift, WorkbookId, WorkbookModel, WorksheetModel,
};

const SHEET: SheetId = SheetId(1);
const OTHER: SheetId = SheetId(2);

fn follow(_: StructuralShift) -> OmResult<()> {
    Ok(())
}

/// `B2:D5` as a rectangle. Columns have one letter.
fn rect(text: &str) -> Rect {
    let cell = |text: &str| {
        let col = u32::from(text.as_bytes()[0] - b'A') + 1;
        (text[1..].parse::<u32>().expect("row"), col)
    };
    let (first, last) = text.split_once(':').unwrap_or((text, text));
    let ((row_first, col_first), (row_last, col_last)) = (cell(first), cell(last));
    Rect {
        row_first,
        row_last,
        col_first,
        col_last,
    }
}

struct Book(WorkbookState);

impl Book {
    fn new() -> Self {
        let worksheet = |id: SheetId, name: &str| WorksheetModel {
            id,
            workbook_id: WorkbookId(1),
            name: name.to_string(),
            kind: SheetKind::Worksheet,
            visibility: SheetVisibility::Visible,
            relationship_id: Some(format!("rId{}", id.0)),
            part_uri: Some(format!("xl/worksheets/sheet{}.xml", id.0)),
        };
        let state = WorkbookState::try_new(WorkbookStateParts {
            model: WorkbookModel {
                id: WorkbookId(1),
                display_name: "Book".to_string(),
                format: FileFormat::Xlsx,
                date1904: false,
                is_addin: false,
            },
            worksheets: vec![worksheet(SHEET, "Data"), worksheet(OTHER, "Other")],
            worksheet_data: BTreeMap::from([
                (SHEET, WorksheetData::default()),
                (OTHER, WorksheetData::default()),
            ]),
            defined_names: DefinedNameTable::default(),
            charts: BTreeMap::new(),
            drawings: BTreeMap::new(),
            chart_sheets: BTreeMap::new(),
            opaque_parts: Vec::new(),
        })
        .expect("workbook");
        Self(state)
    }

    /// A table `Sales` in B2:D4 with the calculated column `Net`, and formulas that name it.
    fn with_sales() -> Self {
        let mut book = Self::new();
        book.put(
            SHEET,
            "B2",
            &["Region | Price | Net", "North | 10 | ", "South | 20 | "],
        );
        let id = book.add("B2:D4", "Sales");
        assert_eq!(id, 1);
        book.put(SHEET, "D3", &["=[@Price]*2", "=[@Price]*2"]);
        book.put(SHEET, "F1", &["=SUM(Sales[Net])", "=SUM(C3:C4)"]);
        book.put(OTHER, "A1", &["=Sales[[#Totals],[Net]]+ROWS(Sales)"]);
        book
    }

    fn range(sheet: SheetId, rect: Rect) -> RangeRef {
        RangeRef {
            workbook_id: WorkbookId(1),
            scope: SheetScope::Single(sheet),
            areas: vec![rect],
        }
    }

    /// Writes rows of cells separated by `|`. Numbers and formulas are read as such.
    fn try_put(&mut self, sheet: SheetId, first: &str, rows: &[&str]) -> OmResult<bool> {
        let cells = rows
            .iter()
            .map(|row| row.split('|').map(str::trim).collect::<Vec<_>>())
            .collect::<Vec<_>>();
        let first = rect(first);
        let area = Rect {
            row_last: first.row_first + rows.len() as u32 - 1,
            col_last: first.col_first + cells[0].len() as u32 - 1,
            ..first
        };
        let values = cells
            .iter()
            .flatten()
            .map(|text| match text.parse::<f64>() {
                _ if text.is_empty() => OmValue::Empty,
                Ok(number) => OmValue::Number(number),
                Err(_) => OmValue::Text((*text).to_string()),
            })
            .collect();
        let values = OmArray::new(rows.len(), cells[0].len(), values).expect("array");
        self.0
            .set_range_formulas_with_change(&Self::range(sheet, area), &values)
    }

    fn put(&mut self, sheet: SheetId, first: &str, rows: &[&str]) {
        self.try_put(sheet, first, rows).expect("write cells");
    }

    fn rows(&self, sheet: SheetId, area: &str) -> Vec<String> {
        let area = rect(area);
        (area.row_first..=area.row_last)
            .map(|row| {
                (area.col_first..=area.col_last)
                    .map(|col| match self.0.cell(sheet, row, col) {
                        None => String::new(),
                        Some(cell) => match (&cell.formula, &cell.value) {
                            (Some(formula), _) => format!("={}", formula.text),
                            (None, CellValue::Number(number)) => number.to_string(),
                            (None, value) => value.as_text().unwrap_or_default().to_string(),
                        },
                    })
                    .collect::<Vec<_>>()
                    .join(" | ")
            })
            .collect()
    }

    fn add(&mut self, area: &str, name: &str) -> u32 {
        let area = rect(area);
        let headers = (area.col_first..=area.col_last)
            .map(|col| {
                let cell = self.0.cell(SHEET, area.row_first, col);
                cell.and_then(|cell| cell.value.as_text())
                    .unwrap_or_default()
                    .to_string()
            })
            .collect();
        self.0
            .add_table(
                SHEET,
                area,
                TableHeaders::InFirstRow(headers),
                Some(name),
                None,
                &follow,
            )
            .expect("add table")
    }

    fn table(&self) -> &Table {
        self.0.table(SHEET, 1).expect("table 1")
    }

    fn columns(&self) -> Vec<&str> {
        let columns = &self.table().columns;
        columns.iter().map(|column| column.name.as_str()).collect()
    }

    fn shift(&mut self, area: &str, direction: CellShiftDirection) -> OmResult<bool> {
        self.0
            .shift_cells(SHEET, CellShift::new(rect(area), direction))
    }

    fn add_row(&mut self, index: u32) {
        self.0
            .insert_table_rows(SHEET, 1, index, 1, false, &follow)
            .expect("add a row");
    }
}

#[test]
fn a_table_names_its_columns_after_its_headers() {
    let mut book = Book::new();
    book.put(SHEET, "A1", &["Name | name | | 5", "a | b | c | d"]);
    book.0
        .add_table(
            SHEET,
            rect("A1:D2"),
            TableHeaders::InFirstRow(["Name", "name", "", "5"].map(str::to_string).to_vec()),
            None,
            None,
            &follow,
        )
        .expect("add table");
    assert_eq!(book.table().name, "Table1");
    assert_eq!(book.columns(), ["Name", "name2", "Column1", "5"]);
    assert_eq!(book.rows(SHEET, "A1:D1"), ["Name | name2 | Column1 | 5"]);
    assert_eq!(
        book.0.cell(SHEET, 1, 4).expect("header").value,
        CellValue::Text("5".to_string()),
        "a header is text"
    );
}

#[test]
fn a_table_without_headers_gets_a_row_for_them() {
    let mut book = Book::new();
    book.put(SHEET, "A1", &["1 | 2", "3 | 4", " | ", "note | "]);
    book.0
        .add_table(
            SHEET,
            rect("A1:B2"),
            TableHeaders::Missing,
            None,
            None,
            &follow,
        )
        .expect("add table");
    assert_eq!(
        book.rows(SHEET, "A1:B4"),
        ["Column1 | Column2", "1 | 2", "3 | 4", "note | "],
        "the empty row takes in the data"
    );
    assert_eq!(book.table().range, rect("A1:B3"));
}

#[test]
fn a_table_does_not_share_cells() {
    let mut book = Book::with_sales();
    let headers = || TableHeaders::InFirstRow(vec!["x".to_string()]);
    let mut add = |area: &str, name: Option<&str>| {
        book.0
            .add_table(SHEET, rect(area), headers(), name, None, &follow)
            .expect_err("no table")
            .code
    };
    assert_eq!(add("D4:D6", None), OmErrorCode::InvalidArgument);
    for name in ["sales", "A1", "R1C1", "two words", ""] {
        assert_eq!(
            add("H1:H2", Some(name)),
            OmErrorCode::InvalidArgument,
            "{name}"
        );
    }
}

#[test]
fn a_calculated_column_follows_what_its_cells_have() {
    let mut book = Book::with_sales();
    let formula = |text: &str| {
        Some(TableFormula {
            text: text.to_string(),
            is_array: false,
        })
    };
    assert_eq!(book.table().columns[2].formula, formula("[@Price]*2"));
    book.put(SHEET, "D4", &["5"]);
    assert_eq!(
        book.table().columns[2].formula,
        formula("[@Price]*2"),
        "one cell can differ"
    );
    book.put(SHEET, "D3", &["=C3+1", "=C4+1"]);
    assert_eq!(book.table().columns[2].formula, formula("C3+1"));
    book.put(SHEET, "D3", &["1", "2"]);
    assert_eq!(book.table().columns[2].formula, None);
}

#[test]
fn a_new_last_row_takes_the_cells_below_and_grows_ranges() {
    let mut book = Book::with_sales();
    book.put(SHEET, "B6", &["note"]);
    book.add_row(2);
    assert_eq!(book.table().range, rect("B2:D5"));
    assert_eq!(
        book.rows(SHEET, "B2:D6"),
        [
            "Region | Price | Net",
            "North | 10 | =[@Price]*2",
            "South | 20 | =[@Price]*2",
            " |  | =[@Price]*2",
            "note |  | "
        ]
    );
    assert_eq!(
        book.rows(SHEET, "F1:F2"),
        ["=SUM(Sales[Net])", "=SUM(C3:C5)"]
    );
    // The next row has something: everything below the table moves.
    book.add_row(3);
    assert_eq!(book.rows(SHEET, "B7:B7"), ["note"]);
    assert_eq!(book.table().row_count(), 4);
}

#[test]
fn a_new_first_row_gets_the_formulas_of_its_own_row() {
    let mut book = Book::with_sales();
    book.put(SHEET, "D3", &["=C3*2", "=C4*2"]);
    book.add_row(0);
    assert_eq!(
        book.rows(SHEET, "B3:D5"),
        [" |  | =C3*2", "North | 10 | =C4*2", "South | 20 | =C5*2"]
    );
    let formula = book.table().columns[2].formula.as_ref().expect("formula");
    assert_eq!(formula.text, "C3*2");
}

#[test]
fn deleted_rows_leave_at_least_an_empty_one() {
    let mut book = Book::with_sales();
    book.put(SHEET, "D3", &["=C3*2", "=C4*2"]);
    book.0
        .delete_table_rows(SHEET, 1, 0, 1, &follow)
        .expect("delete the first row");
    assert_eq!(book.rows(SHEET, "B3:D4"), ["South | 20 | =C3*2", " |  | "]);
    let formula = book.table().columns[2].formula.clone().expect("formula");
    assert_eq!(
        formula.text, "C3*2",
        "the formula is for the row that is first now"
    );
    book.0
        .delete_table_rows(SHEET, 1, 0, 1, &follow)
        .expect("delete the last row");
    assert_eq!(book.table().range, rect("B2:D3"));
    assert_eq!(book.table().row_count(), 0);
    book.add_row(0);
    assert_eq!(
        book.table().range,
        rect("B2:D3"),
        "the empty row is used first"
    );
    assert_eq!(book.rows(SHEET, "B3:D3"), [" |  | =C3*2"]);
}

#[test]
fn names_of_tables_and_columns_are_the_same_everywhere() {
    let mut book = Book::with_sales();
    let refers_to = FormulaSource {
        text: "SUM(Sales[Price])".to_string(),
        is_r1c1: false,
    };
    book.0
        .add_defined_name(
            NameScope::Workbook,
            "Total",
            refers_to,
            NameValidationMode::StrictExcel,
        )
        .expect("name");
    book.0.rename_table(SHEET, 1, "Orders").expect("rename");
    book.put(SHEET, "C2", &["Unit price"]);
    book.0
        .rename_table_column(SHEET, 1, 2, "Net #")
        .expect("rename column");
    assert_eq!(book.columns(), ["Region", "Unit price", "Net #"]);
    assert_eq!(
        book.rows(SHEET, "B2:D3"),
        [
            "Region | Unit price | Net #",
            "North | 10 | =[@[Unit price]]*2"
        ]
    );
    assert_eq!(book.rows(SHEET, "F1:F1"), ["=SUM(Orders[Net '#])"]);
    assert_eq!(
        book.rows(OTHER, "A1:A1"),
        ["=Orders[[#Totals],[Net '#]]+ROWS(Orders)"]
    );
    let name = book.0.lookup_name(None, "Total").expect("name");
    assert_eq!(name.refers_to.text, "SUM(Orders[Unit price])");
    assert!(
        book.0
            .rename_table_column(SHEET, 1, 0, "unit PRICE")
            .is_err()
    );
}

#[test]
fn a_header_cell_always_has_a_text() {
    let mut book = Book::with_sales();
    assert!(book.try_put(SHEET, "C2", &["=1+1"]).is_err());
    book.0
        .clear_range_contents(&Book::range(SHEET, rect("C2:D3")))
        .expect("clear");
    assert_eq!(book.columns(), ["Region", "Column1", "Column2"]);
    book.put(SHEET, "B2", &["Region | region | 2024"]);
    assert_eq!(book.columns(), ["Region", "region2", "2024"]);
    assert_eq!(book.rows(SHEET, "F1:F1"), ["=SUM(Sales[2024])"]);
}

#[test]
fn columns_can_be_added_and_removed_inside_and_at_the_end() {
    let mut book = Book::with_sales();
    book.0
        .insert_table_columns(SHEET, 1, 1, 1, &follow)
        .expect("add a column");
    book.0
        .insert_table_columns(SHEET, 1, 4, 1, &follow)
        .expect("add a last column");
    assert_eq!(
        book.columns(),
        ["Region", "Column1", "Price", "Net", "Column2"]
    );
    assert_eq!(book.table().range, rect("B2:F4"));
    assert_eq!(
        book.rows(SHEET, "B2:F3"),
        [
            "Region | Column1 | Price | Net | Column2",
            "North |  | 10 | =[@Price]*2 | "
        ]
    );
    book.0
        .delete_table_column(SHEET, 1, 2, &follow)
        .expect("remove a column");
    assert_eq!(book.columns(), ["Region", "Column1", "Net", "Column2"]);
    assert_eq!(book.rows(SHEET, "D3:D3"), ["=[@#REF!]*2"]);
}

#[test]
fn cells_can_move_around_and_through_whole_tables_only() {
    let mut book = Book::with_sales();
    assert!(book.shift("B4:C4", CellShiftDirection::Down).is_err());
    assert!(book.shift("A2:A2", CellShiftDirection::Right).is_err());
    assert!(
        book.shift("A2:H2", CellShiftDirection::Up).is_err(),
        "the header"
    );
    assert!(
        book.shift("A3:H4", CellShiftDirection::Up).is_err(),
        "all data"
    );
    book.shift("A4:D4", CellShiftDirection::Down)
        .expect("a row across the table");
    assert_eq!(book.table().range, rect("B2:D5"));
    assert_eq!(book.rows(SHEET, "D4:D4"), ["=[@Price]*2"]);
    book.shift("A1:D2", CellShiftDirection::Down)
        .expect("above the table");
    assert_eq!(book.table().range, rect("B4:D7"));
    book.shift("A1:P9", CellShiftDirection::Up)
        .expect("all of it");
    assert_eq!(book.0.tables().count(), 0);
    assert_eq!(book.rows(OTHER, "A1:A1"), ["=#REF!+ROWS(#REF!)"]);
}

#[test]
fn a_totals_row_comes_and_goes() {
    let mut book = Book::with_sales();
    book.put(SHEET, "B5", &["note"]);
    let show = |book: &mut Book, shown: bool| {
        book.0
            .set_table_totals_row(SHEET, 1, shown, &follow)
            .expect("totals row");
    };
    show(&mut book, true);
    assert_eq!(
        book.rows(SHEET, "B5:D6"),
        ["Total |  | =SUBTOTAL(103,Sales[Net])", "note |  | "]
    );
    book.0
        .set_table_column_totals(
            SHEET,
            1,
            1,
            ColumnTotals {
                calculation: TotalsCalculation::Average,
                ..ColumnTotals::default()
            },
        )
        .expect("average");
    book.put(SHEET, "D5", &["=subtotal(109, [Net])"]);
    let calculations = |book: &Book| {
        let columns = &book.table().columns;
        columns
            .iter()
            .map(|column| column.totals.calculation)
            .collect::<Vec<_>>()
    };
    let chosen = [
        TotalsCalculation::None,
        TotalsCalculation::Average,
        TotalsCalculation::Sum,
    ];
    assert_eq!(calculations(&book), chosen);
    book.add_row(2);
    assert_eq!(
        book.rows(SHEET, "B5:D6"),
        [
            " |  | =[@Price]*2",
            "Total | =SUBTOTAL(101,Sales[Price]) | =subtotal(109, [Net])"
        ],
        "a new row goes above the totals"
    );
    show(&mut book, false);
    assert_eq!(book.rows(SHEET, "B6:D6"), [" |  | "]);
    assert_eq!(calculations(&book), chosen, "the choice stays");
    show(&mut book, true);
    assert_eq!(
        book.rows(SHEET, "B6:D6"),
        ["Total | =SUBTOTAL(101,Sales[Price]) | =SUBTOTAL(109,Sales[Net])"]
    );
}

#[test]
fn a_header_row_comes_and_goes() {
    let mut book = Book::with_sales();
    let mut show = |shown: bool| {
        book.0
            .set_table_header_row(SHEET, 1, shown, &follow)
            .expect("header row");
        (book.table().range, book.rows(SHEET, "B2:D3"))
    };
    let (range, rows) = show(false);
    assert_eq!(range, rect("B3:D4"));
    assert_eq!(rows, [" |  | ", "North | 10 | =[@Price]*2"]);
    let (range, rows) = show(true);
    assert_eq!(range, rect("B2:D4"));
    assert_eq!(rows[0], "Region | Price | Net");
}

#[test]
fn a_table_takes_another_range() {
    let mut book = Book::with_sales();
    book.put(SHEET, "B5", &["East | 30 | "]);
    book.put(SHEET, "E2", &["Net"]);
    let resize = |book: &mut Book, area: &str, headers: &[&str]| {
        let headers = headers.iter().map(ToString::to_string).collect::<Vec<_>>();
        book.0.resize_table(SHEET, 1, rect(area), &headers)
    };
    resize(&mut book, "C2:E5", &["Price", "Net", "Net"]).expect("resize");
    assert_eq!(book.columns(), ["Price", "Net", "Net2"]);
    assert_eq!(
        book.rows(SHEET, "B2:E5"),
        [
            "Region | Price | Net | Net2",
            "North | 10 | =[@Price]*2 | ",
            "South | 20 | =[@Price]*2 | ",
            "East | 30 | =[@Price]*2 | "
        ]
    );
    assert!(
        resize(&mut book, "C3:E5", &["", "", ""]).is_err(),
        "other row"
    );
    assert!(resize(&mut book, "G2:H5", &["", ""]).is_err(), "no overlap");
    assert!(
        resize(&mut book, "C2:E2", &["", "", ""]).is_err(),
        "no data"
    );
}

#[test]
fn cells_of_a_former_table_keep_what_they_have() {
    let mut book = Book::with_sales();
    book.0.unlist_table(SHEET, 1).expect("unlist");
    assert_eq!(
        book.rows(SHEET, "B3:D3"),
        ["North | 10 | ='Data'!$C3*2"],
        "a reference to the own row stays relative"
    );
    assert_eq!(book.rows(SHEET, "F1:F1"), ["=SUM('Data'!$D$3:$D$4)"]);
    let mut book = Book::with_sales();
    book.0.delete_table(SHEET, 1).expect("delete");
    assert_eq!(book.rows(SHEET, "B2:D3"), [" |  | ", " |  | "]);
    assert_eq!(book.rows(SHEET, "F1:F1"), ["=SUM(#REF!)"]);
}

#[test]
fn a_table_that_does_not_fit_its_range_only_moves() {
    let mut book = Book::with_sales();
    let id = book.table().id;
    let table = book.0.table_mut(SHEET, id).expect("table");
    table.columns.truncate(1);
    let before = book.0.clone();
    for refused in [
        book.0.insert_table_rows(SHEET, id, 1, 1, false, &follow),
        book.0.insert_table_columns(SHEET, id, 1, 1, &follow),
        book.0.delete_table_column(SHEET, id, 0, &follow),
        book.0.set_table_totals_row(SHEET, id, true, &follow),
        book.shift("C1:C9", CellShiftDirection::Left).map(drop),
    ] {
        assert_eq!(
            refused.map_err(|error| error.code),
            Err(OmErrorCode::Unsupported)
        );
    }
    assert_eq!(book.0, before);
    book.shift("A1:Z1", CellShiftDirection::Down)
        .expect("the table moves");
    assert_eq!(book.table().range, rect("B3:D5"));
}
