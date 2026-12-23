//! Fitting rows and columns to their cells, compared with what Excel fitted.

use std::collections::BTreeMap;

use excel_runtime::ExcelRuntime;
use office_common::{CellValue, ObjectHandle, OmValue, Rect, SheetId, SheetKind, WorkbookHandle};

use super::formats::worksheet_object;
use super::tables::{object, text};
use super::{
    Failure, Probe, SweepFit, a1, cells, changed_parts, failed, first_difference, open, parts,
    producer, reopen, save,
};

const MOST_SHEETS: usize = 8;
const MOST_ROWS: usize = 400;
const MOST_COLUMNS: u32 = 200;
/// Two pixels, in points and in characters of the usual default font.
const CLOSE_HEIGHT: f64 = 1.5;
const CLOSE_WIDTH: f64 = 0.3;
/// A line or a character is missing beyond this.
const SMALL_HEIGHT: f64 = 9.0;
const SMALL_WIDTH: f64 = 1.0;

/// The heights and the widths that Excel fitted, by row and column.
type Fitted = (BTreeMap<u32, f64>, BTreeMap<u32, f64>);

/// What the source says it fitted, for rows and columns with cells of their own.
fn fitted_by_source(
    runtime: &ExcelRuntime,
    workbook: WorkbookHandle,
    sheet_id: SheetId,
) -> Result<Fitted, Failure> {
    let worksheet = runtime
        .workbook_state(workbook)?
        .worksheet_data_for_sheet(sheet_id)?;
    let owners = &worksheet.structural_owners;
    let is_merged = |row: u32, col: u32| {
        let merges = &mut owners.merged_ranges.iter();
        merges.any(|merge| merge.contains(row, col))
    };
    let (mut heights, mut widths) = Fitted::default();
    for (&(row, col), cell) in &worksheet.cells {
        if cell.value == CellValue::Blank || is_merged(row, col) {
            continue;
        }
        if let Some(layout) = owners.row_layouts.get(&row)
            && let Some(height) = layout.height
            && !layout.custom_height
            && !layout.hidden
        {
            heights.insert(row, height);
        }
        let layout = owners
            .column_layouts
            .iter()
            .find(|(range, _)| (range.col_first..=range.col_last).contains(&col));
        if let Some((_, layout)) = layout
            && let Some(width) = layout.width
            && layout.best_fit
            && !layout.hidden
        {
            widths.insert(col, width);
        }
    }
    Ok((heights, widths))
}

fn part_key(uri: &str) -> String {
    uri.trim_start_matches('/').to_ascii_lowercase()
}

fn number(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    address: &str,
    member: &str,
) -> Result<f64, Failure> {
    let range = object(runtime.dispatch_invoke(sheet, "Range", &[text(address)])?)?;
    match runtime.dispatch_get(range, member, &[])? {
        OmValue::Number(number) => Ok(number),
        other => Err(failed(format!("{member} of {address} is {other:?}"))),
    }
}

/// The heights of some rows and the widths of some columns.
fn sizes(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    rows: &[u32],
    columns: u32,
) -> Result<Vec<(String, f64)>, Failure> {
    let mut sizes = Vec::new();
    for row in rows {
        let address = format!("{row}:{row}");
        let height = number(runtime, sheet, &address, "RowHeight")?;
        sizes.push((address, height));
    }
    for column in 1..=columns {
        let address = a1(1, column);
        let width = number(runtime, sheet, &address, "ColumnWidth")?;
        sizes.push((address, width));
    }
    Ok(sizes)
}

fn fit(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    used: Rect,
    member: &str,
) -> Result<(), Failure> {
    let last = a1(used.row_last, used.col_last);
    let range = object(runtime.dispatch_invoke(sheet, "Range", &[text(&format!("A1:{last}"))])?)?;
    let whole = object(runtime.dispatch_get(range, member, &[])?)?;
    runtime.dispatch_invoke(whole, "AutoFit", &[])?;
    Ok(())
}

fn require_same_sizes(
    place: &str,
    expected: &[(String, f64)],
    found: &[(String, f64)],
) -> Result<(), Failure> {
    match expected.iter().zip(found).find(|(old, new)| old != new) {
        None => Ok(()),
        Some((old, new)) => Err(failed(format!(
            "{place}: {} is {} instead of {}",
            old.0, new.1, old.1
        ))),
    }
}

/// Fits the rows and then the columns of every worksheet, which changes neither cells nor other
/// parts, comes back after a save, and leaves nothing to fit. Counts how close the sizes come to
/// those that Excel fitted.
pub(super) fn fit_sizes(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let is_from_excel = producer(&runtime, workbook)?.starts_with("Microsoft Excel");
    let before = cells(&runtime, workbook)?;
    let (plain, plain_book) = open(&save(&runtime, workbook)?)?;
    let parts_before = parts(&plain, plain_book)?;
    let worksheet_parts = runtime
        .workbook_state(workbook)?
        .worksheets()
        .iter()
        .filter_map(|sheet| Some(part_key(sheet.part_uri.as_deref()?)))
        .collect::<Vec<_>>();
    let sheets = runtime
        .workbook_state(workbook)?
        .worksheets()
        .iter()
        .enumerate()
        .filter(|(_, sheet)| sheet.kind == SheetKind::Worksheet)
        .map(|(index, sheet)| (index, sheet.id))
        .take(MOST_SHEETS)
        .collect::<Vec<_>>();
    let mut summary = SweepFit::default();
    let mut fitted_sheets = Vec::new();
    for (index, sheet_id) in sheets {
        let keys = before.range((index, 0, 0)..(index + 1, 0, 0));
        let used = keys
            .map(|(&(_, row, col), _)| Rect::single_cell(row, col))
            .reduce(|used, cell| Rect {
                row_last: used.row_last.max(cell.row_last),
                col_last: used.col_last.max(cell.col_last),
                ..used
            });
        let Some(used) = used else {
            continue;
        };
        let source = if is_from_excel {
            fitted_by_source(&runtime, workbook, sheet_id)?
        } else {
            Fitted::default()
        };
        let sheet = worksheet_object(&mut runtime, workbook, index)?;
        fit(&mut runtime, sheet, used, "EntireRow")?;
        let step = source.0.len().div_ceil(MOST_ROWS).max(1);
        for (row, height) in source.0.iter().step_by(step) {
            let new = number(&mut runtime, sheet, &format!("{row}:{row}"), "RowHeight")?;
            summary.rows += 1;
            summary.close_rows += usize::from((new - height).abs() <= CLOSE_HEIGHT);
            summary.low_rows += usize::from(new < height - SMALL_HEIGHT);
        }
        fit(&mut runtime, sheet, used, "EntireColumn")?;
        let worksheet = runtime
            .workbook_state(workbook)?
            .worksheet_data_for_sheet(sheet_id)?;
        for (column, width) in source.1 {
            let new = worksheet.column_layout(column).width.unwrap_or_default();
            summary.columns += 1;
            summary.close_columns += usize::from((new - width).abs() <= CLOSE_WIDTH);
            summary.narrow_columns += usize::from(new < width - SMALL_WIDTH);
        }

        // Wrapped text needs fewer lines in wider columns.
        fit(&mut runtime, sheet, used, "EntireRow")?;

        let rows = before.range((index, 0, 0)..(index + 1, 0, 0));
        let mut rows = rows.map(|(&(_, row, _), _)| row).collect::<Vec<_>>();
        rows.dedup();
        let step = rows.len().div_ceil(MOST_ROWS).max(1);
        let rows = rows.into_iter().step_by(step).collect::<Vec<_>>();
        let columns = used.col_last.min(MOST_COLUMNS);
        let expected = sizes(&mut runtime, sheet, &rows, columns)?;
        fit(&mut runtime, sheet, used, "EntireColumn")?;
        fit(&mut runtime, sheet, used, "EntireRow")?;
        require_same_sizes(
            "fitted again",
            &expected,
            &sizes(&mut runtime, sheet, &rows, columns)?,
        )?;
        fitted_sheets.push((index, rows, columns, expected));
    }

    let output = save(&runtime, workbook)?;
    let (mut reopened, reopened_book) = reopen(&output, &runtime, workbook)?;
    let parts_after = parts(&reopened, reopened_book)?;
    for part in changed_parts(&parts_before, &parts_after) {
        let part = part_key(&part);
        // A changed workbook asks for a calculation.
        let is_expected = worksheet_parts.contains(&part)
            || part == "[content_types].xml"
            || part.contains("workbook")
            || part.ends_with("calcchain.xml");
        if !is_expected {
            return Err(failed(format!("fitting changed {part}")));
        }
    }
    if let Some(difference) = first_difference(&before, &cells(&reopened, reopened_book)?) {
        return Err(failed(format!("after fitting: {difference}")));
    }
    for (index, rows, columns, expected) in fitted_sheets {
        let sheet = worksheet_object(&mut reopened, reopened_book, index)?;
        let found = sizes(&mut reopened, sheet, &rows, columns)?;
        require_same_sizes("after a reopen", &expected, &found)?;
    }
    Ok(Probe {
        output: Some(output),
        fit: Some(summary),
        ..Probe::default()
    })
}
