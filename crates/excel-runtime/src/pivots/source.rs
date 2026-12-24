//! The source data of a pivot cache: the columns of a range of cells, by the names above them.

use excel_model::{PivotSource, PivotValue, WorkbookState, WorksheetData};
use office_common::{CellValue, OmError, OmErrorCode, OmResult, Rect, SheetId, WorkbookHandle};
use std::collections::{HashMap, HashSet};

use crate::ExcelRuntime;
use crate::calc::{CellFormats, FormulaEvaluator, parse_rect_a1};

/// A column of source data.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct SourceColumn {
    pub(crate) name: String,
    /// The number of the format of its first value.
    pub(crate) number_format: u32,
    pub(crate) values: Vec<PivotValue>,
}

const SECONDS_A_DAY: f64 = 86_400.0;
/// The first number that is no date any more.
const END_OF_DATES: f64 = 2_958_466.0;

fn refused(detail: String) -> OmError {
    OmError::new(OmErrorCode::InvalidState, detail)
}

/// The cells that a name stands for: those of a table without its totals, or of a defined name.
fn named_cells(
    state: &WorkbookState,
    evaluator: &mut FormulaEvaluator<'_>,
    name: &str,
    scope: Option<SheetId>,
) -> OmResult<(SheetId, Rect)> {
    let wanted = name.to_lowercase();
    for sheet in state.worksheets() {
        let Ok(data) = state.worksheet_data_for_sheet(sheet.id) else {
            continue;
        };
        let tables = &data.structural_owners.tables;
        if let Some(table) = tables
            .iter()
            .find(|table| table.name.to_lowercase() == wanted)
        {
            if !table.header_row {
                return Err(refused(format!(
                    "the table {name} has no headers, which a pivot table needs"
                )));
            }
            let mut range = table.range;
            range.row_last -= u32::from(table.totals_row);
            return Ok((sheet.id, range));
        }
    }
    let first = state.worksheets().first().map(|sheet| sheet.id);
    let areas = scope
        .or(first)
        .and_then(|sheet| evaluator.evaluate_reference_text(sheet, name).ok());
    match areas.as_deref() {
        Some([area]) => Ok(*area),
        _ => Err(refused(format!(
            "the source {name} of a pivot table is no range of cells"
        ))),
    }
}

/// A value of a cell as a cache has it.
fn source_value(value: &CellValue, is_date: impl Fn() -> bool) -> PivotValue {
    match value {
        CellValue::Blank => PivotValue::Missing,
        CellValue::Number(number) if (0.0..END_OF_DATES).contains(number) && is_date() => {
            // Caches have no parts of seconds.
            PivotValue::Date((number * SECONDS_A_DAY).round() / SECONDS_A_DAY)
        }
        CellValue::Number(number) => PivotValue::Number(*number),
        CellValue::Text(text) => PivotValue::Text(text.clone()),
        CellValue::RichText(text) => PivotValue::Text(text.as_str().to_string()),
        CellValue::IsoDateTime(date) => PivotValue::Text(date.as_str().to_string()),
        CellValue::Bool(flag) => PivotValue::Bool(*flag),
        CellValue::Error(error) => PivotValue::Error(error.clone()),
    }
}

/// The last row that has a cell, whether there is something in it or only a format.
fn last_used_row(worksheet: &WorksheetData) -> u32 {
    let last = worksheet.cells.keys().next_back();
    last.map_or(0, |(row, _)| *row)
}

fn columns(
    worksheet: &WorksheetData,
    range: Rect,
    formats: &CellFormats<'_>,
) -> OmResult<Vec<SourceColumn>> {
    // Whole columns are read as far as the sheet is used, and a row further, which is blank.
    let used = last_used_row(worksheet).max(range.row_first) + 1;
    let range = Rect {
        row_last: range.row_last.min(used),
        ..range
    };
    if range.row_first == range.row_last {
        return Err(refused(
            "a pivot table needs a row of names and at least one row of data".to_string(),
        ));
    }
    let count = (range.row_last - range.row_first) as usize;
    let first = |column| (range.row_first + 1, column);
    // A text is a name as it is, whatever its number format adds to it.
    let name = |key: (u32, u32)| match worksheet.cells.get(&key).map(|cell| &cell.value) {
        Some(CellValue::Text(text)) => text.clone(),
        Some(CellValue::RichText(text)) => text.as_str().to_string(),
        _ => formats.text(worksheet, key),
    };
    let mut columns = (range.col_first..=range.col_last)
        .map(|column| SourceColumn {
            name: name((range.row_first, column)),
            number_format: u32::try_from(formats.number(worksheet, first(column))).unwrap_or(0),
            values: vec![PivotValue::Missing; count],
        })
        .collect::<Vec<_>>();
    if columns.iter().any(|column| column.name.is_empty()) {
        return Err(refused(
            "a column of the source of a pivot table has no name".to_string(),
        ));
    }
    let mut names = HashSet::new();
    for column in &mut columns {
        let mut number = 1;
        let mut name = column.name.clone();
        while !names.insert(name.to_lowercase()) {
            number += 1;
            name = format!("{}{number}", column.name);
        }
        column.name = name;
    }
    let mut dates = HashMap::new();
    let data = Rect {
        row_first: range.row_first + 1,
        ..range
    };
    for (key, cell) in worksheet.stored_cells(data) {
        let format = formats.number(worksheet, key);
        let mut is_date = || {
            *dates
                .entry(format)
                .or_insert_with(|| formats.shows_dates(format))
        };
        let is_date = matches!(cell.value, CellValue::Number(_)) && is_date();
        let (row, column) = (key.0 - data.row_first, key.1 - data.col_first);
        columns[column as usize].values[row as usize] = source_value(&cell.value, || is_date);
    }
    Ok(columns)
}

impl ExcelRuntime {
    /// The cells with the source data of a pivot cache, with the names above them.
    pub(crate) fn pivot_source_cells(
        &self,
        workbook: WorkbookHandle,
        source: &PivotSource,
    ) -> OmResult<(SheetId, Rect)> {
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        let sheet_named = |name: &str| {
            let mut sheets = state.worksheets().iter();
            let sheet = sheets.find(|sheet| sheet.name.to_lowercase() == name.to_lowercase());
            sheet.map(|sheet| sheet.id).ok_or_else(|| {
                refused(format!(
                    "the sheet {name} with the source of a pivot table is missing"
                ))
            })
        };
        let elsewhere = |what: &str| {
            OmError::unsupported(format!(
                "a pivot table with data from {what} cannot be refreshed"
            ))
        };
        match source {
            PivotSource::Cells { sheet, reference } => {
                Ok((sheet_named(sheet)?, parse_rect_a1(reference)?))
            }
            PivotSource::Name { name, sheet } => {
                let scope = sheet.as_deref().map(sheet_named).transpose()?;
                let context = self.calc_context(workbook)?;
                let mut evaluator = FormulaEvaluator::new(state, &context);
                let found = named_cells(state, &mut evaluator, name, scope)?;
                self.commit_calc_context(&context);
                Ok(found)
            }
            PivotSource::OtherWorkbook => Err(elsewhere("another workbook")),
            PivotSource::External => Err(elsewhere("a database")),
            PivotSource::Consolidation => Err(elsewhere("several ranges")),
            PivotSource::Scenario => Err(elsewhere("a scenario")),
            PivotSource::Unknown => Err(elsewhere("an unknown source")),
        }
    }

    /// Reads the source data of a pivot cache as it is now.
    pub(crate) fn pivot_source_columns(
        &self,
        workbook: WorkbookHandle,
        source: &PivotSource,
    ) -> OmResult<Vec<SourceColumn>> {
        let (sheet_id, range) = self.pivot_source_cells(workbook, source)?;
        let loaded = &self.runtime_workbook(workbook)?.loaded;
        let state = &loaded.state;
        let styles = loaded.support_parts.styles_summary.as_ref();
        let formats = CellFormats::new(styles, self.calc_context(workbook)?);
        columns(state.worksheet_data_for_sheet(sheet_id)?, range, &formats)
    }
}
