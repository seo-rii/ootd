//! Changing the tables that a workbook has, and making one where it has none.

use excel_runtime::ExcelRuntime;
use office_common::{ObjectHandle, OmResult, OmValue, SheetKind, WorkbookHandle};

use super::formats::worksheet_object;
use super::{Failure, Probe, SweepStatus, a1, cells, failed, first_difference, open, reopen, save};

/// Changes that each table gets, one after another. Excel refuses some of them on some tables.
const CHANGES: [Change; 8] = [
    Change::Copy,
    Change::AddRow,
    Change::RenameColumn,
    Change::AddColumn,
    Change::Rename,
    Change::ToggleTotals,
    Change::DeleteColumn,
    Change::DeleteRow,
];
const MAX_ROW: u32 = 1_048_576;

#[derive(Debug, Clone, Copy)]
enum Change {
    Copy,
    AddRow,
    RenameColumn,
    AddColumn,
    Rename,
    ToggleTotals,
    DeleteColumn,
    DeleteRow,
}

pub(super) fn object(value: OmValue) -> Result<ObjectHandle, Failure> {
    match value {
        OmValue::Object(object) => Ok(object),
        other => Err(failed(format!("expected an object, found {other:?}"))),
    }
}

pub(super) fn text(value: &str) -> OmValue {
    OmValue::Text(value.to_string())
}

/// All tables of the workbook as the model has them, without where the file keeps them.
fn tables(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> OmResult<Vec<String>> {
    let state = runtime.workbook_state(workbook)?;
    let mut found = Vec::new();
    for (index, sheet) in state.worksheets().iter().enumerate() {
        if sheet.kind != SheetKind::Worksheet {
            continue;
        }
        let owners = &state.worksheet_data_for_sheet(sheet.id)?.structural_owners;
        for table in &owners.tables {
            let mut table = table.clone();
            table.relationship_id.clear();
            table.part_uri.clear();
            table.changed = false;
            found.push(format!("sheet {}: {table:?}", index + 1));
        }
    }
    found.sort();
    Ok(found)
}

pub(super) fn count(runtime: &mut ExcelRuntime, list: ObjectHandle) -> Result<f64, Failure> {
    match runtime.dispatch_get(list, "Count", &[])? {
        OmValue::Number(count) => Ok(count),
        other => Err(failed(format!("Count returned {other:?}"))),
    }
}

/// The row after all cells and tables of the worksheet that has the table.
fn row_below(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    sheet: ObjectHandle,
) -> Result<u32, Failure> {
    let OmValue::Number(index) = runtime.dispatch_get(sheet, "Index", &[])? else {
        return Err(failed("Index is no number"));
    };
    let state = runtime.workbook_state(workbook)?;
    let sheet = state.worksheets()[index as usize - 1].id;
    let data = state.worksheet_data_for_sheet(sheet)?;
    let tables = data.structural_owners.tables.iter();
    let tables = tables.map(|table| table.range.row_last);
    let rows = data.cells.keys().map(|key| key.0).chain(tables);
    Ok(rows.max().unwrap_or(0) + 1)
}

/// Copies all cells of a table below everything else on its worksheet, where they are a table
/// with the same columns if no filter hides a row of it.
fn copy_table(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    table: ObjectHandle,
) -> Result<(), Failure> {
    let sheet = object(runtime.dispatch_get(table, "Parent", &[])?)?;
    let range = object(runtime.dispatch_get(table, "Range", &[])?)?;
    // In a damaged file another table can be there too.
    let first = object(runtime.dispatch_get(range, "ListObject", &[])?)?;
    if runtime.dispatch_get(first, "Name", &[])? != runtime.dispatch_get(table, "Name", &[])? {
        return Ok(());
    }
    let row = row_below(runtime, workbook, sheet)? + 2;
    let OmValue::Number(column) = runtime.dispatch_get(range, "Column", &[])? else {
        return Err(failed("Column is no number"));
    };
    let rows = object(runtime.dispatch_get(range, "Rows", &[])?)?;
    if f64::from(row) + count(runtime, rows)? > f64::from(MAX_ROW) {
        return Ok(());
    }
    let address = text(&a1(row, column as u32));
    let target = object(runtime.dispatch_invoke(sheet, "Range", &[address])?)?;
    runtime.dispatch_invoke(range, "Copy", &[OmValue::Object(target)])?;
    let OmValue::Object(copy) = runtime.dispatch_get(target, "ListObject", &[])? else {
        return Ok(());
    };
    let mut names = Vec::new();
    for table in [table, copy] {
        let columns = object(runtime.dispatch_get(table, "ListColumns", &[])?)?;
        let last = OmValue::Number(count(runtime, columns)?);
        let last = object(runtime.dispatch_invoke(columns, "Item", &[last])?)?;
        names.push(runtime.dispatch_get(last, "Name", &[])?);
    }
    if names[0] != names[1] {
        return Err(failed(format!("the copy has other columns: {names:?}")));
    }
    Ok(())
}

fn change_table(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    table: ObjectHandle,
    number: usize,
    change: Change,
) -> Result<(), Failure> {
    let columns = object(runtime.dispatch_get(table, "ListColumns", &[])?)?;
    let rows = object(runtime.dispatch_get(table, "ListRows", &[])?)?;
    match change {
        Change::Copy => copy_table(runtime, workbook, table)?,
        Change::AddRow => {
            runtime.dispatch_invoke(rows, "Add", &[])?;
        }
        Change::DeleteRow => {
            let first = object(runtime.dispatch_invoke(rows, "Item", &[OmValue::Number(1.0)])?)?;
            runtime.dispatch_invoke(first, "Delete", &[])?;
        }
        Change::AddColumn => {
            runtime.dispatch_invoke(columns, "Add", &[])?;
        }
        Change::DeleteColumn => {
            let last = count(runtime, columns)?;
            let last =
                object(runtime.dispatch_invoke(columns, "Item", &[OmValue::Number(last)])?)?;
            runtime.dispatch_invoke(last, "Delete", &[])?;
        }
        Change::RenameColumn => {
            let first =
                object(runtime.dispatch_invoke(columns, "Item", &[OmValue::Number(1.0)])?)?;
            runtime.dispatch_set(first, "Name", text("Sweep's [column] #1"), &[])?;
        }
        Change::Rename => {
            runtime.dispatch_set(table, "Name", text(&format!("SweepTable{number}")), &[])?;
        }
        Change::ToggleTotals => {
            let shown = runtime.dispatch_get(table, "ShowTotals", &[])?;
            let shown = matches!(shown, OmValue::Bool(true));
            runtime.dispatch_set(table, "ShowTotals", OmValue::Bool(!shown), &[])?;
        }
    }
    Ok(())
}

/// Applies every change to every table, or adds a table below the cells of the first worksheet.
/// A refused change must leave the workbook as it was. The saved file must read back alike.
pub(super) fn edit_tables(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let mut worksheets = Vec::new();
    let state = runtime.workbook_state(workbook)?;
    for (index, sheet) in state.worksheets().iter().enumerate() {
        if sheet.kind == SheetKind::Worksheet {
            let last_row = state
                .worksheet_data_for_sheet(sheet.id)?
                .cells
                .keys()
                .map(|key| key.0)
                .max()
                .unwrap_or(0);
            worksheets.push((index, last_row));
        }
    }
    let Some(&(first_index, last_row)) = worksheets.first() else {
        return Ok(Probe::default());
    };

    let mut refusals = Vec::new();
    let mut handles = Vec::new();
    for &(index, _) in &worksheets {
        let sheet = worksheet_object(&mut runtime, workbook, index)?;
        let list = object(runtime.dispatch_get(sheet, "ListObjects", &[])?)?;
        for number in 1..=count(&mut runtime, list)? as u32 {
            let number = OmValue::Number(f64::from(number));
            handles.push(object(runtime.dispatch_invoke(list, "Item", &[number])?)?);
        }
    }
    if handles.is_empty() && last_row < MAX_ROW - 10 {
        let sheet = worksheet_object(&mut runtime, workbook, first_index)?;
        let range = format!("{}:{}", a1(last_row + 3, 2), a1(last_row + 6, 4));
        let range = object(runtime.dispatch_invoke(sheet, "Range", &[text(&range)])?)?;
        let list = object(runtime.dispatch_get(sheet, "ListObjects", &[])?)?;
        let arguments = [
            OmValue::Number(1.0),
            OmValue::Object(range),
            OmValue::Missing,
            OmValue::Number(2.0),
        ];
        match runtime.dispatch_invoke(list, "Add", &arguments) {
            Ok(table) => handles.push(object(table)?),
            // Something else is there, such as a drawing or a pivot table.
            Err(error) if is_refusal(&error.clone().into()) => {
                refusals.push(format!("Add: {:?}: {}", error.code, error.message));
            }
            Err(error) => return Err(error.into()),
        }
    }
    for (position, &table) in handles.iter().enumerate() {
        for change in CHANGES {
            let before = (tables(&runtime, workbook)?, cells(&runtime, workbook)?);
            match change_table(&mut runtime, workbook, table, position + 1, change) {
                Ok(()) => {}
                // A table goes with its last column.
                Err(failure) if failure.message.starts_with("NotFound") => break,
                Err(failure) if is_refusal(&failure) => {
                    let after = (tables(&runtime, workbook)?, cells(&runtime, workbook)?);
                    if before != after {
                        return Err(failed(format!(
                            "{change:?} on table {} was refused half-way: {}",
                            position + 1,
                            failure.message
                        )));
                    }
                    refusals.push(format!("{change:?}: {}", failure.message));
                }
                Err(failure) => {
                    return Err(failed(format!(
                        "{change:?} on table {}: {}",
                        position + 1,
                        failure.message
                    )));
                }
            }
        }
    }

    let output = save(&runtime, workbook)?;
    let (reopened, reopened_workbook) = reopen(&output, &runtime, workbook)?;
    let (expected, found) = (
        tables(&runtime, workbook)?,
        tables(&reopened, reopened_workbook)?,
    );
    if expected != found {
        let changed = expected
            .iter()
            .zip(&found)
            .find(|(expected, found)| expected != found);
        return Err(failed(match changed {
            Some((expected, found)) => format!("table changed: expected {expected}, found {found}"),
            None => format!("{} tables instead of {}", found.len(), expected.len()),
        }));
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

/// Copies a cell and pastes a part of it. The first cell of an array goes nowhere without the
/// others, which is noted as a refusal.
pub(super) fn paste(
    runtime: &mut ExcelRuntime,
    source: ObjectHandle,
    target: ObjectHandle,
    part: OmValue,
    refusals: &mut Vec<String>,
) -> Result<bool, Failure> {
    runtime.dispatch_invoke(source, "Copy", &[])?;
    match runtime.dispatch_invoke(target, "PasteSpecial", &[part]) {
        Err(error) if error.message.starts_with("cannot copy") => {
            refusals.push(error.message);
            Ok(false)
        }
        result => {
            result?;
            Ok(true)
        }
    }
}

/// Whether the object model said no, as Excel does for a change that a table cannot take.
pub(super) fn is_refusal(failure: &Failure) -> bool {
    failure.status == SweepStatus::Refused || failure.message.starts_with("InvalidArgument")
}
