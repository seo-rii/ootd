//! Worksheets that are copied or moved to a new workbook. What refers from one of the two
//! workbooks to the other must give the same results as before.

use std::collections::BTreeSet;

use excel_runtime::ExcelRuntime;
use office_common::{OmResult, SheetKind, SheetVisibility, WorkbookHandle, renumber_books};

use super::moved_references::calculated;
use super::sheet_copies::{
    belongings, compare_results, require_same_belongings, sheet_object, sheets_to_copy, took_place,
};
use super::tables::object;
use super::{Cells, Failure, Probe, cells, failed, first_difference, names, open, reopen, save};

/// Whether another calculation gives other results, as each one goes on with circular formulas.
fn goes_on(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> OmResult<bool> {
    Ok(runtime.workbook_iteration(workbook)?.enabled)
}

/// Every number of another workbook in a formula must be that of a link.
fn require_links(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> Result<(), Failure> {
    let state = runtime.workbook_state(workbook)?;
    let links = u32::try_from(state.external_books.len()).unwrap_or(u32::MAX);
    let mut missing = BTreeSet::new();
    let cells = state
        .worksheet_data()
        .values()
        .flat_map(|data| data.cells.values());
    let formulas = cells
        .filter_map(|cell| cell.formula.as_ref())
        .chain(state.defined_names.iter().map(|name| &name.refers_to));
    for formula in formulas.filter(|formula| formula.text.contains('[')) {
        renumber_books(&formula.text, |number| {
            if number > links {
                missing.insert(number);
            }
            None
        });
    }
    match missing.first() {
        None => Ok(()),
        Some(number) => Err(failed(format!(
            "a formula has the number {number} of another workbook, and there are {links} links"
        ))),
    }
}

/// Saves a workbook and opens it again, which must not change its cells.
pub(super) fn saved(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> Result<Vec<u8>, Failure> {
    let output = save(runtime, workbook)?;
    let (reopened, reopened_workbook) = reopen(&output, runtime, workbook)?;
    let (expected, found) = (
        cells(runtime, workbook)?,
        cells(&reopened, reopened_workbook)?,
    );
    if let Some(difference) = first_difference(&expected, &found) {
        return Err(failed(format!("cells changed: {difference}")));
    }
    require_links(&reopened, reopened_workbook)?;
    Ok(output)
}

pub(super) fn active_workbook(runtime: &mut ExcelRuntime) -> Result<WorkbookHandle, Failure> {
    let application = runtime.root_application();
    let workbook = object(runtime.dispatch_get(application, "ActiveWorkbook", &[])?)?;
    Ok(WorkbookHandle(workbook))
}

/// The results of a workbook with the clock that the last calculation had.
fn results(runtime: &mut ExcelRuntime, workbook: WorkbookHandle) -> OmResult<Cells> {
    runtime.calculate_workbook_with_report(workbook)?;
    cells(runtime, workbook)
}

/// Whether a formula has a reference like `Sheet1:Sheet3!A1`.
fn spans_sheets(formula: &str) -> bool {
    let mut parts = formula.split('!').collect::<Vec<_>>();
    parts.pop();
    parts.iter().any(|part| match part.strip_suffix('\'') {
        Some(quoted) => {
            let sheets = quoted.rsplit('\'').next();
            sheets.is_some_and(|sheets| sheets.contains(':'))
        }
        None => {
            let sheets = part.rsplit(|ch: char| "(,;+-*/^&=<>{ ".contains(ch)).next();
            let first = sheets.and_then(|sheets| sheets.split_once(':'));
            // The colon of `A1:Data!B2` comes after another reference.
            first.is_some_and(|(first, _)| !is_cell(first))
        }
    })
}

fn is_cell(text: &str) -> bool {
    let text = text.replace('$', "");
    let row = text.trim_start_matches(|ch: char| ch.is_ascii_alphabetic());
    let letters = text.len() - row.len();
    (1..=3).contains(&letters) && !row.is_empty() && row.bytes().all(|byte| byte.is_ascii_digit())
}

/// Copies each of the first worksheets to a new workbook of its own.
pub(super) fn copy_to_new_workbook(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let before = calculated(&mut runtime, workbook, 1)?;
    let place = runtime.worksheets(workbook)?.len();
    let goes_on = goes_on(&runtime, workbook)?;
    let mut probe = Probe::default();
    for (index, id, kind) in sheets_to_copy(&runtime, workbook)? {
        let sheet = sheet_object(&mut runtime, workbook, index, kind)?;
        if !took_place(runtime.dispatch_invoke(sheet, "Copy", &[]), &mut probe)? {
            continue;
        }
        let copied = active_workbook(&mut runtime)?;
        let [copy] = runtime.worksheets(copied)? else {
            return Err(failed("the new workbook has other sheets too"));
        };
        require_same_belongings(
            index,
            &belongings(&runtime, workbook, id)?,
            &belongings(&runtime, copied, copy.id)?,
        )?;
        let output = saved(&runtime, copied)?;
        let after = results(&mut runtime, copied)?;
        // The place of a copy in its workbook tells nothing about its formulas.
        let after = after.into_iter();
        let after = after.map(|((_, row, column), cell)| ((place, row, column), cell));
        if !goes_on {
            compare_results(bytes, &before, &after.collect(), &[(index, place)])?;
        }
        if probe.output.is_none() {
            probe.output = Some(output);
        }
    }
    Ok(probe)
}

/// Moves the worksheet that the others refer to most to a new workbook. The others must give what
/// they gave.
pub(super) fn move_to_new_workbook(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let before = calculated(&mut runtime, workbook, 1)?;
    let sheets = runtime.worksheets(workbook)?.to_vec();
    let stays_visible = |moved: usize| {
        let mut others = sheets
            .iter()
            .enumerate()
            .filter(|(other, _)| *other != moved);
        others.any(|(_, sheet)| sheet.visibility == SheetVisibility::Visible)
    };
    let formulas = before.iter().filter_map(|((sheet, _, _), (_, formula))| {
        let formula = formula.as_deref()?;
        formula.contains('!').then_some((*sheet, formula))
    });
    let formulas = formulas.collect::<Vec<_>>();
    let moved = sheets
        .iter()
        .enumerate()
        .filter(|(index, sheet)| sheet.kind == SheetKind::Worksheet && stays_visible(*index))
        .max_by_key(|(index, sheet)| {
            let readers = formulas
                .iter()
                .filter(|(reader, formula)| reader != index && formula.contains(&sheet.name));
            (readers.count(), std::cmp::Reverse(*index))
        });
    let mut probe = Probe::default();
    let Some((index, _)) = moved else {
        return Ok(probe);
    };
    let lost_names = |runtime: &ExcelRuntime| -> OmResult<usize> {
        let names = names(runtime, workbook)?;
        let is_lost = |name: &&(Option<usize>, String, String)| name.2.contains("#REF!");
        Ok(names.iter().filter(is_lost).count())
    };
    let lost_before = lost_names(&runtime)?;
    let sheet = sheet_object(&mut runtime, workbook, index, SheetKind::Worksheet)?;
    if !took_place(runtime.dispatch_invoke(sheet, "Move", &[]), &mut probe)? {
        return Ok(probe);
    }
    let lost = lost_names(&runtime)?;
    if lost > lost_before {
        return Err(failed(format!(
            "{lost} names refer to nothing, {lost_before} did before"
        )));
    }
    let new = active_workbook(&mut runtime)?;
    saved(&runtime, new)?;
    probe.output = Some(saved(&runtime, workbook)?);
    let after = results(&mut runtime, workbook)?;
    // A place of its own for each sheet, as the formulas are not the same.
    let places = (0..sheets.len()).filter(|sheet| *sheet != index);
    let places = places.zip(sheets.len()..).collect::<Vec<_>>();
    let after = after.into_iter();
    let after = after
        .map(|((sheet, row, column), cell)| ((sheet + sheets.len(), row, column), cell))
        .collect();
    // What spans several worksheets loses the one that is not there any more, as in Excel.
    let has_spans = formulas.iter().any(|(_, formula)| spans_sheets(formula));
    if !has_spans && !goes_on(&runtime, workbook)? {
        compare_results(bytes, &before, &after, &places)?;
    }
    Ok(probe)
}
