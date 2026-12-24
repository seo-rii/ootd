//! Finding cells by what they hold, copying and deleting the rows that a filter shows, and deleting
//! blocks of rows together.

use std::collections::BTreeMap;

use excel_runtime::ExcelRuntime;
use office_common::{ObjectHandle, OmErrorCode, OmValue, Rect, SheetKind, WorkbookHandle};

use super::filters::{Step, filters, take_step};
use super::formats::worksheet_object;
use super::tables::{count, is_refusal, object, text};
use super::{
    Cells, Failure, Probe, a1, cells, changed_parts, failed, first_difference, first_worksheet,
    open, parts, reopen, save,
};

const MOST_FILTERS: usize = 4;
/// How many blocks of rows are deleted together at most.
const MOST_BLOCKS: u32 = 24;
const CONSTANTS: f64 = 2.0;
const BLANKS: f64 = 4.0;
const FORMULAS: f64 = -4123.0;

/// Cells by row and column, a formula as nothing but that, because its references move.
type Rows = BTreeMap<(u32, u32), Option<String>>;

fn address(rect: Rect) -> OmValue {
    let first = a1(rect.row_first, rect.col_first);
    text(&format!("{first}:{}", a1(rect.row_last, rect.col_last)))
}

/// The smallest range with all cells of a worksheet.
fn used_range(cells: &Cells, index: usize) -> Option<Rect> {
    let keys = cells.range((index, 0, 0)..(index + 1, 0, 0));
    keys.map(|(&(_, row, col), _)| Rect::single_cell(row, col))
        .reduce(|used, cell| Rect {
            row_first: used.row_first,
            row_last: cell.row_last,
            col_first: used.col_first.min(cell.col_first),
            col_last: used.col_last.max(cell.col_last),
        })
}

/// The cells of some columns in some rows, as if these rows followed one another from the first.
fn rows_of(
    cells: &Cells,
    index: usize,
    rows: impl IntoIterator<Item = u32>,
    (first, last): (u32, u32),
) -> Rows {
    let mut found = Rows::new();
    for (place, row) in (1..).zip(rows) {
        for (&(_, _, col), (value, formula)) in
            cells.range((index, row, first)..=(index, row, last))
        {
            let value = formula.is_none().then(|| format!("{value:?}"));
            found.insert((place, col - first + 1), value);
        }
    }
    found
}

fn require_same_rows(place: &str, expected: &Rows, found: &Rows) -> Result<(), Failure> {
    let mut keys = expected.keys().chain(found.keys());
    match keys.find(|key| expected.get(*key) != found.get(*key)) {
        None => Ok(()),
        Some(key) => Err(failed(format!(
            "{place}: expected {:?} in {}, found {:?}",
            expected.get(key),
            a1(key.0, key.1),
            found.get(key)
        ))),
    }
}

/// Every cell of a range is a constant, a formula, or blank.
fn count_kinds(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    range: Rect,
) -> Result<(), Failure> {
    let cells = object(runtime.dispatch_invoke(sheet, "Range", &[address(range)])?)?;
    let mut counts = [0.0; 3];
    for (kind, found) in [CONSTANTS, FORMULAS, BLANKS].into_iter().zip(&mut counts) {
        *found = match runtime.dispatch_invoke(cells, "SpecialCells", &[OmValue::Number(kind)]) {
            Ok(cells) => count(runtime, object(cells)?)?,
            Err(error) if error.code == OmErrorCode::NotFound => 0.0,
            Err(error) => return Err(error.into()),
        };
    }
    let rows = f64::from(range.row_last - range.row_first + 1);
    let all = rows * f64::from(range.col_last - range.col_first + 1);
    // One cell stands for all that the worksheet uses.
    if all > 1.0 && counts.iter().sum::<f64>() != all {
        let [constants, formulas, blanks] = counts;
        return Err(failed(format!(
            "{constants} constants, {formulas} formulas, and {blanks} blanks are not {all} cells"
        )));
    }
    Ok(())
}

/// The position of a worksheet and the cells that a filter is for.
fn place_of(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    sheet: ObjectHandle,
    filter: ObjectHandle,
) -> Result<(usize, Rect), Failure> {
    let range = object(runtime.dispatch_get(filter, "Range", &[])?)?;
    let rows = object(runtime.dispatch_get(range, "Rows", &[])?)?;
    let columns = object(runtime.dispatch_get(range, "Columns", &[])?)?;
    let (rows, columns) = (
        count(runtime, rows)? as u32,
        count(runtime, columns)? as u32,
    );
    let mut number = |object, member| match runtime.dispatch_get(object, member, &[])? {
        OmValue::Number(number) => Ok(number as u32),
        other => Err(failed(format!("{member} returned {other:?}"))),
    };
    let (row, col) = (number(range, "Row")?, number(range, "Column")?);
    let index = number(sheet, "Index")? as usize - 1;
    let sheets = runtime.workbook_state(workbook)?.worksheets();
    if sheets.get(index).map(|sheet| sheet.kind) != Some(SheetKind::Worksheet) {
        return Err(failed("a filter is not on a worksheet"));
    }
    let range = Rect {
        row_first: row,
        row_last: row + rows - 1,
        col_first: col,
        col_last: col + columns - 1,
    };
    Ok((index, range))
}

/// Copies the cells of a filter to a new workbook, which gets the rows that are shown, and deletes
/// the rows with data, of which the hidden ones are left.
fn copy_and_delete(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    sheet: ObjectHandle,
    filter: ObjectHandle,
) -> Result<(), Failure> {
    let (index, range) = place_of(runtime, workbook, sheet, filter)?;
    let before = cells(runtime, workbook)?;
    let Some(used) = used_range(&before, index) else {
        return Ok(());
    };
    let last = range.row_last.min(used.row_last);
    if last <= range.row_first {
        return Ok(());
    }
    let shown = |runtime: &ExcelRuntime| {
        let state = runtime.workbook_state(workbook)?;
        let id = state.worksheets()[index].id;
        let worksheet = state.worksheet_data_for_sheet(id)?;
        let rows = worksheet.rows_that_filters_show(range.row_first, last);
        let rows = rows.into_iter().flat_map(|(first, last)| first..=last);
        Ok::<_, Failure>(rows.collect::<Vec<_>>())
    };
    let mut rows = shown(runtime)?;
    let all = (range.row_first..=last).count();
    if rows.len() == all {
        take_step(runtime, sheet, filter, Step::Select)?;
        rows = shown(runtime)?;
    }

    let place = format!(
        "sheet {} {}",
        index + 1,
        a1(range.row_first, range.col_first)
    );
    // Results of a dynamic array that is not copied as a whole come back with the calculation.
    let state = runtime.workbook_state(workbook)?;
    let worksheet = state.worksheet_data_for_sheet(state.worksheets()[index].id)?;
    let mut copied = before.clone();
    for (&anchor, spill) in &worksheet.spill_ranges {
        copied.retain(|&(sheet, row, col), _| {
            sheet != index || (row, col) == anchor || !spill.contains(row, col)
        });
    }
    let source = Rect {
        row_last: last,
        ..range
    };
    let source = object(runtime.dispatch_invoke(sheet, "Range", &[address(source)])?)?;
    let target = runtime.create_workbook()?;
    let target_sheet = worksheet_object(runtime, target, 0)?;
    let destination = object(runtime.dispatch_invoke(target_sheet, "Range", &[text("A1")])?)?;
    runtime.dispatch_invoke(source, "Copy", &[OmValue::Object(destination)])?;
    let columns = (range.col_first, range.col_last);
    let width = range.col_last - range.col_first + 1;
    let expected = rows_of(&copied, index, rows.iter().copied(), columns);
    let all_expected = rows_of(&before, index, rows.iter().copied(), columns);
    let mut found = rows_of(&cells(runtime, target)?, 0, 1..=all as u32, (1, width));
    found.retain(|key, value| expected.contains_key(key) || all_expected.get(key) != Some(&*value));
    require_same_rows(&format!("{place} copied"), &expected, &found)?;

    // With no row shown or none hidden, all rows would be deleted.
    if rows.len() < 2 || rows.len() == all {
        return Ok(());
    }
    let data = text(&format!("{}:{last}", range.row_first + 1));
    let data = object(runtime.dispatch_invoke(sheet, "Range", &[data])?)?;
    runtime.dispatch_invoke(data, "Delete", &[])?;
    let kept = (1..=used.row_last).filter(|row| *row == range.row_first || !rows.contains(row));
    let columns = (1, used.col_last);
    require_same_rows(
        &format!("{place} deleted"),
        &rows_of(&before, index, kept, columns),
        &rows_of(
            &cells(runtime, workbook)?,
            index,
            1..=used.row_last,
            columns,
        ),
    )
}

/// Whether a step was turned down on purpose, also because part of an array would move.
fn is_turned_down(failure: &Failure) -> bool {
    is_refusal(failure) || failure.message.starts_with("InvalidState")
}

/// Deletes blocks of rows of the first worksheet, all in one call or one after another.
fn delete_blocks(bytes: &[u8], is_together: bool) -> Result<Option<Vec<u8>>, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let before = cells(&runtime, workbook)?;
    let Some((index, sheet_id, _)) = first_worksheet(&runtime, workbook)? else {
        return Ok(None);
    };
    let Some(used) = used_range(&before, index) else {
        return Ok(None);
    };
    // Every other block of the rows, and one or two rows of it.
    let step = used.row_last.div_ceil(MOST_BLOCKS).max(3);
    let firsts = (2..=used.row_last).step_by(step as usize);
    let blocks = firsts.enumerate().map(|(position, first)| {
        let last = first + (position as u32 + 1) % 2;
        format!("{first}:{last}")
    });
    // Of blocks with rows that a filter hides, one is deleted as it is, but only the others of
    // several.
    let state = runtime.workbook_state(workbook)?;
    let worksheet = state.worksheet_data_for_sheet(sheet_id)?;
    if worksheet.rows_that_filters_show(1, used.row_last + 1).len() > 1 {
        return Ok(None);
    }
    let mut blocks = blocks.collect::<Vec<_>>();
    if blocks.len() < 2 {
        return Ok(None);
    }
    if is_together {
        blocks = vec![blocks.join(",")];
    }
    let sheet = worksheet_object(&mut runtime, workbook, index)?;
    for block in blocks.iter().rev() {
        let rows = object(runtime.dispatch_invoke(sheet, "Range", &[text(block)])?)?;
        if let Err(error) = runtime.dispatch_invoke(rows, "Delete", &[]) {
            let failure = Failure::from(error);
            if is_together
                && let Some(difference) = first_difference(&before, &cells(&runtime, workbook)?)
            {
                let message = &failure.message;
                return Err(failed(format!(
                    "rows were deleted before a refusal: {message}: {difference}"
                )));
            }
            return Err(failure);
        }
    }
    let output = save(&runtime, workbook)
        .map_err(|error| failed(format!("save: {:?}: {}", error.code, error.message)))?;
    Ok(Some(output))
}

/// The XML of a worksheet without cells that have nothing, not even a format, and without rows of
/// nothing but such cells. They may be left where cells were.
fn without_empty_cells(xml: &str) -> String {
    let mut left = String::with_capacity(xml.len());
    let mut rest = xml;
    while let Some(start) = rest.find("<c r=\"") {
        let (before, cell) = rest.split_at(start);
        left.push_str(before);
        let name = cell[6..].find('"').map_or(cell.len(), |end| end + 7);
        let is_empty = cell[name..].starts_with("/>");
        let taken = if is_empty { name + 2 } else { name };
        if !is_empty {
            left.push_str(&cell[..taken]);
        }
        rest = &cell[taken..];
    }
    left.push_str(rest);
    let rows = left.split_inclusive("</row>");
    let is_empty = |row: &&str| row.starts_with("<row r=\"") && row.ends_with("\"></row>");
    rows.filter(|row| !is_empty(row)).collect()
}

/// Blocks of rows that are deleted together leave the file that is left after one by one.
fn compare_deletions(bytes: &[u8], refusals: &mut Vec<String>) -> Result<(), Failure> {
    let together = delete_blocks(bytes, true);
    let one_by_one = delete_blocks(bytes, false);
    match (together, one_by_one) {
        (Ok(together), Ok(one_by_one)) if together == one_by_one => Ok(()),
        (Ok(Some(together)), Ok(Some(one_by_one))) => {
            let mut found = Vec::new();
            for bytes in [&together, &one_by_one] {
                let (runtime, workbook) =
                    open(bytes).map_err(|error| failed(format!("reopen: {}", error.message)))?;
                let mut parts = parts(&runtime, workbook)?;
                for part in runtime.opaque_parts(workbook)? {
                    if part.uri.starts_with("/xl/worksheets/sheet") {
                        let xml = String::from_utf8_lossy(&part.bytes);
                        parts.insert(part.uri.clone(), without_empty_cells(&xml));
                    }
                }
                found.push((cells(&runtime, workbook)?, parts));
            }
            let cells = first_difference(&found[1].0, &found[0].0);
            let parts = changed_parts(&found[1].1, &found[0].1);
            if cells.is_none() && parts.is_empty() {
                return Ok(());
            }
            Err(failed(format!(
                "deleting rows together differs in {parts:?}: {cells:?}"
            )))
        }
        (Err(failure), _) if !is_turned_down(&failure) => Err(failure),
        (Err(together), Err(one_by_one)) if is_turned_down(&one_by_one) => {
            refusals.push(format!("rows together: {}", together.message));
            Ok(())
        }
        (Err(failure), _) => Err(failed(format!(
            "only one by one are rows deleted: {}",
            failure.message
        ))),
        (_, Err(failure)) => Err(failed(format!(
            "only together are rows deleted: {}",
            failure.message
        ))),
        _ => Err(failed("only one of two ways deletes rows")),
    }
}

/// Counts the cells of every worksheet by kind, copies and deletes what the first filters show, and
/// deletes blocks of rows.
pub(super) fn take_shown_cells(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let mut refusals = Vec::new();
    let all_cells = cells(&runtime, workbook)?;
    for index in 0..runtime.workbook_state(workbook)?.worksheets().len() {
        if let Some(used) = used_range(&all_cells, index) {
            let sheet = worksheet_object(&mut runtime, workbook, index)?;
            count_kinds(&mut runtime, sheet, used)
                .map_err(|failure| failed(format!("sheet {}: {}", index + 1, failure.message)))?;
        }
    }
    drop(all_cells);
    match filters(&mut runtime, workbook) {
        Ok(filters) => {
            for (sheet, filter) in filters.into_iter().take(MOST_FILTERS) {
                match copy_and_delete(&mut runtime, workbook, sheet, filter) {
                    Err(failure) if is_turned_down(&failure) => refusals.push(failure.message),
                    result => result?,
                }
            }
        }
        Err(failure) if is_turned_down(&failure) => refusals.push(failure.message),
        Err(failure) => return Err(failure),
    }
    let output = save(&runtime, workbook)?;
    let (reopened, reopened_workbook) = reopen(&output, &runtime, workbook)?;
    if let Some(difference) = first_difference(
        &cells(&runtime, workbook)?,
        &cells(&reopened, reopened_workbook)?,
    ) {
        return Err(failed(format!("cells changed: {difference}")));
    }
    drop((runtime, reopened));
    compare_deletions(bytes, &mut refusals)?;
    Ok(Probe {
        output: Some(output),
        refusals,
        ..Probe::default()
    })
}
