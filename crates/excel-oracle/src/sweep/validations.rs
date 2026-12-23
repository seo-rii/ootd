//! Reading, restating, splitting, and copying the validations that a workbook has, and validating
//! a cell of a workbook that has none.

use excel_runtime::ExcelRuntime;
use office_common::{ObjectHandle, OmResult, OmValue, SheetKind, WorkbookHandle};

use super::formats::worksheet_object;
use super::tables::{is_refusal, object, paste, text};
use super::{Failure, Probe, a1, cells, failed, first_difference, open, save};

const READ: [&str; 11] = [
    "IgnoreBlank",
    "InCellDropdown",
    "ShowInput",
    "ShowError",
    "InputTitle",
    "InputMessage",
    "ErrorTitle",
    "ErrorMessage",
    "IMEMode",
    "Parent",
    "Value",
];
/// The arguments of `Validation.Modify`.
const STATED: [&str; 5] = ["Type", "AlertStyle", "Operator", "Formula1", "Formula2"];

/// The most validations of a worksheet that are tried one by one.
const MOST_TRIED: usize = 40;

/// The validations of all worksheets, in an order that saving keeps.
fn validations(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> OmResult<Vec<String>> {
    let state = runtime.workbook_state(workbook)?;
    let mut found = Vec::new();
    for (index, sheet) in state.worksheets().iter().enumerate() {
        if sheet.kind != SheetKind::Worksheet {
            continue;
        }
        let worksheet = state.worksheet_data_for_sheet(sheet.id)?;
        let mut validations = worksheet.validations().to_vec();
        validations.sort_by_key(|validation| validation.extension);
        found.push(format!("sheet {} has {}", index + 1, validations.len()));
        for mut validation in validations {
            validation.source = None;
            found.push(format!("sheet {}: {validation:?}", index + 1));
        }
    }
    Ok(found)
}

fn range(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    address: &str,
) -> Result<ObjectHandle, Failure> {
    object(runtime.dispatch_invoke(sheet, "Range", &[text(address)])?)
}

/// Reads the validation of a cell, states it again, and puts another one in its place.
fn try_validation(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    sheet: ObjectHandle,
    address: &str,
    refusals: &mut Vec<String>,
) -> Result<(), Failure> {
    let cell = range(runtime, sheet, address)?;
    let validation = object(runtime.dispatch_get(cell, "Validation", &[])?)?;
    for member in READ {
        if let Err(error) = runtime.dispatch_get(validation, member, &[]) {
            let failure = Failure::from(error);
            if !is_refusal(&failure) {
                return Err(failure);
            }
            refusals.push(failure.message);
        }
    }
    let stated = STATED
        .iter()
        .map(|member| runtime.dispatch_get(validation, member, &[]))
        .collect::<OmResult<Vec<_>>>()?;
    let before = validations(runtime, workbook)?;
    if let Err(error) = runtime.dispatch_invoke(validation, "Modify", &stated) {
        if before != validations(runtime, workbook)? {
            return Err(failed(format!("Modify was refused half-way: {error:?}")));
        }
        refusals.push(format!("Modify: {:?}: {}", error.code, error.message));
    }
    let restated = STATED
        .iter()
        .map(|member| runtime.dispatch_get(validation, member, &[]))
        .collect::<OmResult<Vec<_>>>()?;
    if restated != stated {
        return Err(failed(format!("{stated:?} became {restated:?}")));
    }

    runtime.dispatch_invoke(validation, "Delete", &[])?;
    if runtime.dispatch_get(validation, "Type", &[]).is_ok() {
        return Err(failed("a validation is left after Delete"));
    }
    validate(runtime, validation)
}

/// Allows whole numbers that are no larger than ten times the cell to the right.
fn validate(runtime: &mut ExcelRuntime, validation: ObjectHandle) -> Result<(), Failure> {
    let number = OmValue::Number;
    let arguments = [
        number(1.0),
        number(2.0),
        number(1.0),
        number(1.0),
        text("=B1*10"),
    ];
    runtime.dispatch_invoke(validation, "Add", &arguments)?;
    runtime.dispatch_set(validation, "InputTitle", text("A & B"), &[])?;
    runtime.dispatch_set(validation, "InputMessage", text("One\ntwo"), &[])?;
    Ok(())
}

/// Tries the validations of all worksheets, or a new one. The saved file must read back alike.
pub(super) fn validate_cells(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let mut refusals = Vec::new();
    let mut places = Vec::new();
    let mut last = None;
    let state = runtime.workbook_state(workbook)?;
    for (index, sheet) in state.worksheets().iter().enumerate() {
        if sheet.kind != SheetKind::Worksheet {
            continue;
        }
        let worksheet = state.worksheet_data_for_sheet(sheet.id)?;
        let first = worksheet.cells.keys().next().copied();
        last = last.or(first.map(|(row, col)| (index, a1(row, col))));
        for validation in worksheet.validations().iter().take(MOST_TRIED) {
            let first = validation.ranges[0];
            places.push((index, a1(first.row_first, first.col_first)));
        }
    }
    if places.is_empty()
        && let Some((index, address)) = last
    {
        let sheet = worksheet_object(&mut runtime, workbook, index)?;
        let cell = range(&mut runtime, sheet, &address)?;
        let validation = object(runtime.dispatch_get(cell, "Validation", &[])?)?;
        validate(&mut runtime, validation)?;
        places.push((index, address));
    }
    for (index, address) in places {
        let sheet = worksheet_object(&mut runtime, workbook, index)?;
        try_validation(&mut runtime, workbook, sheet, &address, &mut refusals).map_err(
            |failure| {
                failed(format!(
                    "{address} of sheet {}: {}",
                    index + 1,
                    failure.message
                ))
            },
        )?;
        // A cell far from the others gets the validation of this one.
        let source = range(&mut runtime, sheet, &address)?;
        let target = range(&mut runtime, sheet, "XFA1048570")?;
        let rules = OmValue::Number(6.0);
        if !paste(&mut runtime, source, target, rules, &mut refusals)? {
            continue;
        }
        let validation = object(runtime.dispatch_get(target, "Validation", &[])?)?;
        if runtime.dispatch_get(validation, "InputTitle", &[])? != text("A & B") {
            return Err(failed(format!("{address} was not copied")));
        }
    }

    let output = save(&runtime, workbook)?;
    let (reopened, reopened_workbook) =
        open(&output).map_err(|error| failed(format!("reopen: {}", error.message)))?;
    let (expected, found) = (
        validations(&runtime, workbook)?,
        validations(&reopened, reopened_workbook)?,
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
