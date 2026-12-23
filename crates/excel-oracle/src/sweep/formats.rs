//! Stages that change formats and that carry them into another workbook.

use std::collections::{BTreeMap, BTreeSet};

use excel_runtime::ExcelRuntime;
use office_common::{ObjectHandle, OmResult, OmValue, Rect, SheetId, WorkbookHandle};

use super::{
    Failure, Probe, SweepStatus, a1, cells, changed_parts, failed, first_difference,
    first_worksheet, open, parts, reopen, save,
};

const MAX_ROW: u32 = 1_048_576;
/// A cell that hardly any workbook formats.
const LAST_CELL: (u32, u32) = (MAX_ROW, 16_384);
/// Cells whose formats are read back one by one.
const MAX_SAMPLES: usize = 150;
const CENTER: f64 = -4108.0;
const CONTINUOUS: f64 = 1.0;
/// What the first cells of the sheet get.
const FILL_COLOR: f64 = 13_434_879.0;
const NUMBER_FORMAT: &str = "0.0000";
const CHANGED_BLOCK: &str = "A1:H20";

/// Members that none of the changes below touch.
const KEPT_MEMBERS: [&str; 12] = [
    "Font.Bold",
    "Font.Italic",
    "Font.Underline",
    "Font.Strikethrough",
    "Borders(7).LineStyle",
    "Borders(8).LineStyle",
    "Borders(9).LineStyle",
    "Borders(10).LineStyle",
    "Borders(9).Weight",
    "VerticalAlignment",
    "WrapText",
    "Locked",
];
/// The members that a copy brings along as well.
const COPIED_MEMBERS: [&str; 5] = [
    "NumberFormat",
    "HorizontalAlignment",
    "IndentLevel",
    "Interior.Pattern",
    "Interior.TintAndShade",
];

/// The object and the last member of a path such as `B2.Borders(9).Weight`.
fn follow<'a>(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    range: &str,
    path: &'a str,
) -> Result<(ObjectHandle, &'a str), Failure> {
    let object = |value: OmValue| match value {
        OmValue::Object(object) => Ok(object),
        other => Err(failed(format!("{path} returned {other:?}"))),
    };
    let range = OmValue::Text(range.to_string());
    let mut current = object(runtime.dispatch_invoke(sheet, "Range", &[range])?)?;
    let (parents, member) = path.rsplit_once('.').unwrap_or(("", path));
    for parent in parents.split('.').filter(|parent| !parent.is_empty()) {
        let (name, index) = parent
            .strip_suffix(')')
            .and_then(|parent| parent.split_once('('))
            .map_or((parent, None), |(name, index)| (name, index.parse().ok()));
        let index = index.map(OmValue::Number);
        current = object(runtime.dispatch_get(current, name, index.as_slice())?)?;
    }
    Ok((current, member))
}

fn get(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    range: &str,
    path: &str,
) -> Result<OmValue, Failure> {
    let (object, member) = follow(runtime, sheet, range, path)?;
    Ok(runtime.dispatch_get(object, member, &[])?)
}

pub(super) fn worksheet_object(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    index: usize,
) -> Result<ObjectHandle, Failure> {
    match runtime.dispatch_get(workbook.0, "Sheets", &[OmValue::Number((index + 1) as f64)])? {
        OmValue::Object(sheet) => Ok(sheet),
        other => Err(failed(format!("Sheets returned {other:?}"))),
    }
}

/// Stored cells spread evenly over the worksheet, or over one range of it.
fn samples(
    runtime: &ExcelRuntime,
    workbook: WorkbookHandle,
    sheet_id: SheetId,
    within: Option<Rect>,
) -> OmResult<Vec<(u32, u32)>> {
    let state = runtime.workbook_state(workbook)?;
    let keys = state
        .worksheet_data_for_sheet(sheet_id)?
        .cells
        .keys()
        .filter(|(row, column)| {
            within.is_none_or(|rect| {
                (rect.row_first..=rect.row_last).contains(row)
                    && (rect.col_first..=rect.col_last).contains(column)
            })
        })
        .copied()
        .collect::<Vec<_>>();
    let step = keys.len().div_ceil(MAX_SAMPLES).max(1);
    Ok(keys.into_iter().step_by(step).collect())
}

fn merges(
    runtime: &ExcelRuntime,
    workbook: WorkbookHandle,
    sheet_id: SheetId,
) -> OmResult<BTreeSet<Vec<u32>>> {
    let state = runtime.workbook_state(workbook)?;
    let owners = &state.worksheet_data_for_sheet(sheet_id)?.structural_owners;
    Ok(owners.merged_ranges.iter().map(corners).collect())
}

fn corners(rect: &Rect) -> Vec<u32> {
    vec![rect.row_first, rect.col_first, rect.row_last, rect.col_last]
}

/// Reads members of cells one by one. A member that is not supported reads as its error.
fn read(
    runtime: &mut ExcelRuntime,
    sheet: ObjectHandle,
    keys: &[(u32, u32)],
    members: &[&'static str],
) -> Result<Vec<(String, &'static str, OmValue)>, Failure> {
    let mut values = Vec::with_capacity(keys.len() * members.len());
    for &(row, column) in keys {
        let address = a1(row, column);
        for &member in members {
            let value = match get(runtime, sheet, &address, member) {
                Err(failure) if failure.status == SweepStatus::Refused => {
                    OmValue::Text(failure.message)
                }
                value => value?,
            };
            values.push((address.clone(), member, value));
        }
    }
    Ok(values)
}

fn require_same(
    place: &str,
    expected: &[(String, &'static str, OmValue)],
    actual: &[(String, &'static str, OmValue)],
) -> Result<(), Failure> {
    match expected
        .iter()
        .zip(actual)
        .find(|(old, new)| old.2 != new.2)
    {
        Some((old, new)) => Err(failed(format!(
            "{place}: {} of {} is {:?} instead of {:?}",
            old.1, old.0, new.2, old.2
        ))),
        None => Ok(()),
    }
}

/// Formats the first cells, a column, a row, and a merged block below the used range of the first
/// worksheet, then requires that they read back and that nothing else changed.
pub(super) fn format_cells(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let Some((index, sheet_id, part_uri)) = first_worksheet(&runtime, workbook)? else {
        return Ok(Probe::default());
    };
    let before_parts = parts(&runtime, workbook)?;
    let before_cells = cells(&runtime, workbook)?;
    let mut expected_merges = merges(&runtime, workbook, sheet_id)?;
    let sheet = worksheet_object(&mut runtime, workbook, index)?;
    let keys = samples(&runtime, workbook, sheet_id, None)?;
    let before = read(&mut runtime, sheet, &keys, &KEPT_MEMBERS)?;

    let mut changes = vec![
        (
            CHANGED_BLOCK.to_string(),
            "Interior.Color",
            OmValue::Number(FILL_COLOR),
        ),
        (
            CHANGED_BLOCK.to_string(),
            "NumberFormat",
            OmValue::Text(NUMBER_FORMAT.to_string()),
        ),
        (
            "C:C".to_string(),
            "HorizontalAlignment",
            OmValue::Number(CENTER),
        ),
        ("C:C".to_string(), "ColumnWidth", OmValue::Number(22.0)),
    ];
    let state = runtime.workbook_state(workbook)?;
    let data = state.worksheet_data_for_sheet(sheet_id)?;
    let last_row = data
        .cells
        .keys()
        .map(|key| key.0)
        .chain(expected_merges.iter().map(|merge| merge[2]))
        .chain(
            data.structural_owners
                .tables
                .iter()
                .map(|table| table.range.row_last),
        )
        .max()
        .unwrap_or(0)
        .max(20);
    let block = (last_row + 4 <= MAX_ROW).then(|| Rect {
        row_first: last_row + 2,
        row_last: last_row + 3,
        col_first: 5,
        col_last: 7,
    });
    if let Some(rect) = &block {
        let address = format!("E{}:G{}", rect.row_first, rect.row_last);
        let (range, _) = follow(&mut runtime, sheet, &address, "")?;
        runtime.dispatch_invoke(range, "Merge", &[])?;
        expected_merges.insert(corners(rect));
        changes.push((
            address.clone(),
            "Borders.LineStyle",
            OmValue::Number(CONTINUOUS),
        ));
        changes.push((address, "Font.Bold", OmValue::Bool(true)));
        changes.push((
            format!("{0}:{0}", rect.row_first),
            "RowHeight",
            OmValue::Number(33.0),
        ));
    }
    for (range, path, value) in &changes {
        let (object, member) = follow(&mut runtime, sheet, range, path)?;
        runtime.dispatch_set(object, member, value.clone(), &[])?;
    }

    let check = |place: &str,
                 runtime: &mut ExcelRuntime,
                 workbook: WorkbookHandle,
                 sheet_id: SheetId|
     -> Result<(), Failure> {
        let sheet = worksheet_object(runtime, workbook, index)?;
        for (range, path, value) in &changes {
            let read = get(runtime, sheet, range, path)?;
            if read != *value {
                return Err(failed(format!(
                    "{place}: {path} of {range} is {read:?} instead of {value:?}"
                )));
            }
        }
        require_same(place, &before, &read(runtime, sheet, &keys, &KEPT_MEMBERS)?)?;
        if merges(runtime, workbook, sheet_id)? != expected_merges {
            return Err(failed(format!("{place}: merged cells changed")));
        }
        match first_difference(&before_cells, &cells(runtime, workbook)?) {
            Some(difference) => Err(failed(format!("{place}: cells changed: {difference}"))),
            None => Ok(()),
        }
    };
    check("after the change", &mut runtime, workbook, sheet_id)?;
    let output = save(&runtime, workbook)
        .map_err(|error| failed(format!("save: {:?}: {}", error.code, error.message)))?;
    let (mut reopened, reopened_workbook) = reopen(&output, &runtime, workbook)?;
    let reopened_sheet = first_worksheet(&reopened, reopened_workbook)?
        .ok_or_else(|| failed("reopen: the worksheet is gone"))?
        .1;
    check("reopened", &mut reopened, reopened_workbook, reopened_sheet)?;
    let unexpected = changed_parts(&before_parts, &parts(&reopened, reopened_workbook)?)
        .into_iter()
        .filter(|uri| {
            let lower = uri.to_ascii_lowercase();
            !(Some(lower.trim_start_matches('/')) == part_uri.as_deref()
                || lower == "/[content_types].xml"
                || lower.contains("workbook")
                || lower.contains("styles")
                || lower.ends_with("calcchain.xml"))
        })
        .collect::<Vec<_>>();
    if !unexpected.is_empty() {
        return Err(failed(format!("parts changed: {}", unexpected.join(", "))));
    }
    Ok(Probe {
        output: Some(output),
        ..Probe::default()
    })
}

/// Copies the first cells of the first worksheet into a new workbook and requires that they look
/// the same there.
pub(super) fn copy_cells(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let Some((index, sheet_id, _)) = first_worksheet(&runtime, workbook)? else {
        return Ok(Probe::default());
    };
    let copied = Rect {
        row_first: 1,
        row_last: 60,
        col_first: 1,
        col_last: 20,
    };
    let sheet = worksheet_object(&mut runtime, workbook, index)?;
    // A line at the edge may belong to a cell that is not copied.
    let inner = Rect {
        row_last: copied.row_last - 1,
        col_last: copied.col_last - 1,
        ..copied
    };
    // Rows that a filter hides stay behind, and the others move up.
    let shown = runtime
        .workbook_state(workbook)?
        .worksheet_data_for_sheet(sheet_id)?
        .rows_that_filters_show(copied.row_first, copied.row_last);
    let shown = shown.into_iter().flat_map(|(first, last)| first..=last);
    let new_rows = shown.zip(1..).collect::<BTreeMap<u32, u32>>();
    let mut keys = samples(&runtime, workbook, sheet_id, Some(inner))?;
    keys.retain(|(row, _)| new_rows.contains_key(row));
    let new_keys = keys.iter().map(|(row, col)| (new_rows[row], *col));
    let new_keys = new_keys.collect::<Vec<_>>();
    let members = KEPT_MEMBERS
        .into_iter()
        .chain(COPIED_MEMBERS)
        .collect::<Vec<_>>();
    let mut before = read(&mut runtime, sheet, &keys, &members)?;
    let expected_merges = merges(&runtime, workbook, sheet_id)?
        .into_iter()
        .filter(|merge| merge[2] <= copied.row_last && merge[3] <= copied.col_last)
        .filter_map(|merge| {
            let row = |index: usize| new_rows.get(&merge[index]).copied();
            Some(vec![row(0)?, merge[1], row(2)?, merge[3]])
        })
        .collect::<BTreeSet<_>>();

    let target = runtime.create_workbook()?;
    let target_sheet = worksheet_object(&mut runtime, target, 0)?;
    let (source, _) = follow(&mut runtime, sheet, "A1:T60", "")?;
    let (destination, _) = follow(&mut runtime, target_sheet, "A1", "")?;
    runtime.dispatch_invoke(source, "Copy", &[OmValue::Object(destination)])?;
    let output = save(&runtime, target)
        .map_err(|error| failed(format!("save: {:?}: {}", error.code, error.message)))?;
    let after = read(&mut runtime, target_sheet, &new_keys, &members)?;
    // Cells in the default format of one workbook take that of the other.
    let source_default = read(&mut runtime, sheet, &[LAST_CELL], &members)?;
    let target_default = read(&mut runtime, target_sheet, &[LAST_CELL], &members)?;
    for (index, (old, new)) in before.iter_mut().zip(&after).enumerate() {
        let member = index % members.len();
        if old.2 == source_default[member].2 && new.2 == target_default[member].2 {
            old.2 = new.2.clone();
        }
    }
    require_same("after the copy", &before, &after)?;

    let (mut reopened, reopened_workbook) = reopen(&output, &runtime, target)?;
    let (_, reopened_id, _) = first_worksheet(&reopened, reopened_workbook)?
        .ok_or_else(|| failed("reopen: the worksheet is gone"))?;
    if merges(&reopened, reopened_workbook, reopened_id)? != expected_merges {
        return Err(failed("reopened: merged cells changed"));
    }
    let reopened_object = worksheet_object(&mut reopened, reopened_workbook, 0)?;
    require_same(
        "reopened",
        &before,
        &read(&mut reopened, reopened_object, &new_keys, &members)?,
    )?;
    Ok(Probe {
        output: Some(output),
        ..Probe::default()
    })
}
