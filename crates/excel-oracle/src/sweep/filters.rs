//! Applying the filters that a workbook has, sorting their rows, and filtering a workbook that has
//! no filter.

use std::collections::BTreeMap;

use excel_runtime::ExcelRuntime;
use office_common::{ObjectHandle, OmResult, OmValue, SheetKind, WorkbookHandle};

use super::formats::worksheet_object;
use super::tables::{count, is_refusal, object, text};
use super::{Cells, Failure, Probe, a1, cells, failed, first_difference, open, reopen, save};

/// What each filter gets, one after another.
const STEPS: [Step; 7] = [
    Step::Apply,
    Step::ShowAll,
    Step::Sort { descending: true },
    Step::Sort { descending: false },
    Step::SortByColor,
    Step::Select,
    Step::SelectColor,
];

#[derive(Debug, Clone, Copy)]
pub(super) enum Step {
    Apply,
    ShowAll,
    /// Sorts the rows by the first column.
    Sort {
        descending: bool,
    },
    /// Selects the rows whose first cell shows the same as the one below the headers.
    Select,
    /// Puts the rows first whose first cell has the same fill as the one below the headers.
    SortByColor,
    /// Selects these rows.
    SelectColor,
}

const XL_NONE: OmValue = OmValue::Number(-4142.0);
/// `xlFilterCellColor` and `xlFilterNoFill`.
const BY_COLOR: OmValue = OmValue::Number(8.0);
const WITHOUT_FILL: OmValue = OmValue::Number(12.0);

/// The color that the fill of a cell shows, or `None` where it has none or one with a pattern.
fn shown_color(runtime: &mut ExcelRuntime, cell: ObjectHandle) -> Result<Option<OmValue>, Failure> {
    let shown = object(runtime.dispatch_get(cell, "DisplayFormat", &[])?)?;
    let interior = object(runtime.dispatch_get(shown, "Interior", &[])?)?;
    let pattern = runtime.dispatch_get(interior, "Pattern", &[])?;
    // xlSolid
    if pattern == OmValue::Number(1.0) {
        Ok(Some(runtime.dispatch_get(interior, "Color", &[])?))
    } else {
        Ok((pattern == XL_NONE).then_some(XL_NONE))
    }
}

/// The filters, orders, and hidden rows of all worksheets, and the styles of their cells.
fn arrangement(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> OmResult<Vec<String>> {
    let state = runtime.workbook_state(workbook)?;
    let mut found = Vec::new();
    for (index, sheet) in state.worksheets().iter().enumerate() {
        if sheet.kind != SheetKind::Worksheet {
            continue;
        }
        let worksheet = state.worksheet_data_for_sheet(sheet.id)?;
        let owners = &worksheet.structural_owners;
        let mut filters = vec![owners.auto_filter.clone()];
        filters.extend(owners.tables.iter().map(|table| table.auto_filter.clone()));
        for column in filters
            .iter_mut()
            .flatten()
            .flat_map(|filter| filter.columns.values_mut())
        {
            column.source = None;
        }
        let orders = owners.tables.iter().map(|table| &table.sort_state);
        let orders = orders.collect::<Vec<_>>();
        let rows = owners.row_layouts.iter();
        let hidden = rows.filter(|(_, row)| row.hidden).map(|(row, _)| *row);
        let hidden = hidden.collect::<Vec<_>>();
        let index = index + 1;
        found.push(format!("sheet {index} filters: {filters:?}"));
        found.push(format!("sheet {index} filtered: {}", owners.filter_mode));
        found.push(format!("sheet {index} order: {:?}", owners.sort_state));
        found.push(format!("sheet {index} table orders: {orders:?}"));
        found.push(format!("sheet {index} hidden rows: {hidden:?}"));
        found.extend(worksheet.cells.iter().map(|(&(row, col), cell)| {
            format!(
                "sheet {index} style of {}: {:?}",
                a1(row, col),
                cell.style_id
            )
        }));
    }
    Ok(found)
}

/// How often each value and each kind of cell occurs, which sorting does not change.
fn occurrences(cells: &Cells) -> BTreeMap<String, usize> {
    let mut counts = BTreeMap::new();
    for ((sheet, _, _), (value, formula)) in cells {
        let key = format!("{sheet} {value:?} {}", formula.is_some());
        *counts.entry(key).or_default() += 1;
    }
    counts
}

pub(super) fn take_step(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    filter: ObjectHandle,
    step: Step,
) -> Result<(), Failure> {
    let range = object(runtime.dispatch_get(filter, "Range", &[])?)?;
    match step {
        Step::Apply => {
            runtime.dispatch_invoke(filter, "ApplyFilter", &[])?;
        }
        Step::ShowAll => {
            runtime.dispatch_invoke(filter, "ShowAllData", &[])?;
        }
        Step::Sort { descending } => {
            let sort = object(runtime.dispatch_get(filter, "Sort", &[])?)?;
            let fields = object(runtime.dispatch_get(sort, "SortFields", &[])?)?;
            let columns = object(runtime.dispatch_get(range, "Columns", &[])?)?;
            let key = runtime.dispatch_invoke(columns, "Item", &[OmValue::Number(1.0)])?;
            let order = OmValue::Number(if descending { 2.0 } else { 1.0 });
            runtime.dispatch_invoke(fields, "Clear", &[])?;
            runtime.dispatch_invoke(fields, "Add", &[key, OmValue::Number(0.0), order])?;
            runtime.dispatch_invoke(sort, "Apply", &[])?;
        }
        Step::Select => {
            let rows = object(runtime.dispatch_get(range, "Rows", &[])?)?;
            if count(runtime, rows)? < 2.0 {
                return Ok(());
            }
            let place = [OmValue::Number(2.0), OmValue::Number(1.0)];
            let cell = object(runtime.dispatch_get(range, "Cells", &place)?)?;
            let OmValue::Text(shown) = runtime.dispatch_get(cell, "Text", &[])? else {
                return Ok(());
            };
            let criterion = text(&format!("={shown}"));
            runtime.dispatch_invoke(range, "AutoFilter", &[OmValue::Number(1.0), criterion])?;
            let row = object(runtime.dispatch_get(cell, "EntireRow", &[])?)?;
            let is_hidden = runtime.dispatch_get(row, "Hidden", &[])? != OmValue::Bool(false);
            if is_hidden && !shown.contains(['*', '?', '~']) {
                return Err(failed(format!("the row that shows {shown:?} is hidden")));
            }
            runtime.dispatch_get(sheet, "FilterMode", &[])?;
        }
        Step::SelectColor | Step::SortByColor => {
            let rows = object(runtime.dispatch_get(range, "Rows", &[])?)?;
            if count(runtime, rows)? < 2.0 {
                return Ok(());
            }
            let place = [OmValue::Number(2.0), OmValue::Number(1.0)];
            let cell = object(runtime.dispatch_get(range, "Cells", &place)?)?;
            let Some(color) = shown_color(runtime, cell)? else {
                return Ok(());
            };
            if matches!(step, Step::SelectColor) {
                let (color, operator) = if color == XL_NONE {
                    (OmValue::Missing, WITHOUT_FILL)
                } else {
                    (color, BY_COLOR)
                };
                let criterion = [OmValue::Number(1.0), color, operator];
                runtime.dispatch_invoke(range, "AutoFilter", &criterion)?;
                let row = object(runtime.dispatch_get(cell, "EntireRow", &[])?)?;
                if runtime.dispatch_get(row, "Hidden", &[])? != OmValue::Bool(false) {
                    return Err(failed("the row with the color is hidden"));
                }
                return Ok(());
            }
            let before = runtime.dispatch_get(cell, "Value2", &[])?;
            let sort = object(runtime.dispatch_get(filter, "Sort", &[])?)?;
            let fields = object(runtime.dispatch_get(sort, "SortFields", &[])?)?;
            let columns = object(runtime.dispatch_get(range, "Columns", &[])?)?;
            let key = runtime.dispatch_invoke(columns, "Item", &[OmValue::Number(1.0)])?;
            runtime.dispatch_invoke(fields, "Clear", &[])?;
            let field = [key, OmValue::Number(1.0), OmValue::Number(1.0)];
            let field = object(runtime.dispatch_invoke(fields, "Add", &field)?)?;
            let sought = object(runtime.dispatch_get(field, "SortOnValue", &[])?)?;
            let member = if color == XL_NONE {
                "ColorIndex"
            } else {
                "Color"
            };
            runtime.dispatch_set(sought, member, color, &[])?;
            runtime.dispatch_invoke(sort, "Apply", &[])?;
            if runtime.dispatch_get(cell, "Value2", &[])? != before {
                return Err(failed("the first row with the color did not stay first"));
            }
        }
    }
    Ok(())
}

/// The filters of the workbook with their worksheets, or a new one around the first cell of the
/// first worksheet that has any.
pub(super) fn filters(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
) -> Result<Vec<(ObjectHandle, ObjectHandle)>, Failure> {
    let state = runtime.workbook_state(workbook)?;
    let mut worksheets = Vec::new();
    for (index, sheet) in state.worksheets().iter().enumerate() {
        if sheet.kind == SheetKind::Worksheet {
            let cells = &state.worksheet_data_for_sheet(sheet.id)?.cells;
            let first = cells.iter().find(|(_, cell)| {
                cell.formula.is_some() || cell.value != office_common::CellValue::Blank
            });
            worksheets.push((index, first.map(|(key, _)| *key)));
        }
    }
    let mut found = Vec::new();
    for &(index, _) in &worksheets {
        let sheet = worksheet_object(runtime, workbook, index)?;
        let mut owners = vec![sheet];
        let list = object(runtime.dispatch_get(sheet, "ListObjects", &[])?)?;
        for number in 1..=count(runtime, list)? as u32 {
            let number = OmValue::Number(f64::from(number));
            owners.push(object(runtime.dispatch_invoke(list, "Item", &[number])?)?);
        }
        for owner in owners {
            if let OmValue::Object(filter) = runtime.dispatch_get(owner, "AutoFilter", &[])? {
                found.push((sheet, filter));
            }
        }
    }
    if found.is_empty()
        && let Some((index, (row, col))) = worksheets
            .into_iter()
            .find_map(|(index, first)| Some((index, first?)))
    {
        let sheet = worksheet_object(runtime, workbook, index)?;
        let cell = object(runtime.dispatch_invoke(sheet, "Range", &[text(&a1(row, col))])?)?;
        let mut owner = sheet;
        if let OmValue::Object(table) = runtime.dispatch_get(cell, "ListObject", &[])? {
            if runtime.dispatch_get(table, "ShowHeaders", &[])? != OmValue::Bool(true) {
                return Ok(found);
            }
            owner = table;
        }
        runtime.dispatch_invoke(cell, "AutoFilter", &[])?;
        found.push((
            sheet,
            object(runtime.dispatch_get(owner, "AutoFilter", &[])?)?,
        ));
    }
    Ok(found)
}

/// Takes every step with every filter. A refused step must leave the workbook as it was, sorting
/// must keep all values, and the saved file must read back alike.
pub(super) fn filter_and_sort(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let mut refusals = Vec::new();
    for (position, (sheet, filter)) in filters(&mut runtime, workbook)?.into_iter().enumerate() {
        for step in STEPS {
            let before = (arrangement(&runtime, workbook)?, cells(&runtime, workbook)?);
            let result = take_step(&mut runtime, sheet, filter, step);
            let after = cells(&runtime, workbook)?;
            let place = format!("{step:?} with filter {}", position + 1);
            match result {
                Ok(()) if occurrences(&before.1) != occurrences(&after) => {
                    return Err(failed(format!("{place} lost or added values")));
                }
                Ok(()) => {}
                // Nothing is filtered, or a part of an array would move.
                Err(failure)
                    if is_refusal(&failure) || failure.message.starts_with("InvalidState") =>
                {
                    if before != (arrangement(&runtime, workbook)?, after) {
                        let message = &failure.message;
                        return Err(failed(format!("{place} was refused half-way: {message}")));
                    }
                    refusals.push(format!("{step:?}: {}", failure.message));
                }
                Err(failure) => {
                    return Err(failed(format!("{place}: {}", failure.message)));
                }
            }
        }
    }

    let output = save(&runtime, workbook)?;
    let (reopened, reopened_workbook) = reopen(&output, &runtime, workbook)?;
    let (expected, found) = (
        arrangement(&runtime, workbook)?,
        arrangement(&reopened, reopened_workbook)?,
    );
    if let Some((expected, found)) = expected
        .iter()
        .zip(&found)
        .find(|(expected, found)| expected != found)
    {
        return Err(failed(format!("expected {expected}, found {found}")));
    }
    if let Some(difference) = first_difference(
        &cells(&runtime, workbook)?,
        &cells(&reopened, reopened_workbook)?,
    ) {
        return Err(failed(format!("cells changed: {difference}")));
    }
    Ok(Probe {
        output: Some(output),
        refusals,
        ..Probe::default()
    })
}
