//! Overwriting cells of the shared formulas that a workbook holds.

use office_common::{CellValue, OmArray, OmValue, RangeRef, SetRangeValuesSpec, SheetKind};

use super::{Failure, Probe, cells, failed, first_difference, open, save};

/// Overwrites the first cell, a later cell, or both of each shared formula, and requires that all
/// other cells keep their formulas and values.
pub(super) fn edit_shared_formulas(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let mut expected = cells(&runtime, workbook)?;
    let state = runtime.workbook_state(workbook)?;
    let workbook_id = state.model().id;
    let mut edits = Vec::new();
    for (index, sheet) in state.worksheets().iter().enumerate() {
        if sheet.kind != SheetKind::Worksheet {
            continue;
        }
        let groups = &state.worksheet_data_for_sheet(sheet.id)?.formula_groups;
        let shared = groups
            .iter()
            .filter(|(_, group)| group.shared_index.is_some());
        for (position, (&anchor, group)) in shared.enumerate() {
            let later = group.members.iter().nth(group.members.len() / 2).copied();
            let keys = match position % 3 {
                0 => [Some(anchor), None],
                1 => [later, None],
                _ => [Some(anchor), later],
            };
            edits.extend(keys.into_iter().flatten().map(|key| (index, sheet.id, key)));
        }
    }
    if edits.is_empty() {
        return Ok(Probe::default());
    }
    for (index, sheet, (row, column)) in edits {
        runtime.set_range_values(SetRangeValuesSpec {
            workbook,
            range: RangeRef::single_cell(workbook_id, sheet, row, column),
            values: OmArray::scalar(OmValue::Number(5432.25)),
        })?;
        expected.insert((index, row, column), (CellValue::Number(5432.25), None));
    }
    let output = save(&runtime, workbook)?;
    let (reopened, reopened_workbook) =
        open(&output).map_err(|error| failed(format!("reopen: {}", error.message)))?;
    if let Some(difference) = first_difference(&expected, &cells(&reopened, reopened_workbook)?) {
        return Err(failed(format!("cells changed: {difference}")));
    }
    Ok(Probe {
        output: Some(output),
        calculation: None,
    })
}
