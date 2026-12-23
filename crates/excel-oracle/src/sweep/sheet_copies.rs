//! Copying worksheets and deleting the copies, which must leave the workbook as it was.

use std::collections::{BTreeMap, BTreeSet};

use excel_runtime::ExcelRuntime;
use office_common::{
    CellValue, ObjectHandle, OmErrorCode, OmResult, OmValue, SheetId, SheetKind, WorkbookHandle,
};

use super::moved_references::{calculated, worksheet};
use super::tables::object;
use super::{
    Cells, Failure, Probe, a1, cells, describe, failed, first_difference, open, reopen, save,
    values_match,
};

/// How many worksheets of a workbook are copied.
const MOST_COPIED: usize = 2;

/// Functions whose results depend on which worksheet a formula is on or how many there are.
const SHEET_FUNCTIONS: [&str; 6] = [
    "SHEET(",
    "SHEETS(",
    "CELL(",
    "FORMULATEXT(",
    "INFO(",
    "INDIRECT(",
];

/// What a worksheet says about being in front.
const FRONT: [&str; 6] = [
    r#" tabSelected="1""#,
    r#" tabSelected="0""#,
    r#" tabSelected="true""#,
    r#" tabSelected="false""#,
    r#"<sheetViews><sheetView workbookViewId="0"/></sheetViews>"#,
    r#"<x:sheetViews><x:sheetView workbookViewId="0"/></x:sheetViews>"#,
];

/// What is on a sheet besides its cells.
pub(super) fn belongings(
    runtime: &ExcelRuntime,
    workbook: WorkbookHandle,
    id: SheetId,
) -> OmResult<Vec<String>> {
    let state = runtime.workbook_state(workbook)?;
    let data = state.worksheet_data_for_sheet(id)?;
    let owners = &data.structural_owners;
    // A calculation forgets that a single cell spilled to itself.
    let spills = data.spill_ranges.values();
    let spills = spills
        .filter(|cells| (cells.row_first, cells.col_first) != (cells.row_last, cells.col_last));
    let mut belongings = vec![
        format!("merges {:?}", owners.merged_ranges),
        format!("validations {}", owners.validations.len()),
        format!("conditional formats {}", owners.conditional_formats.len()),
        format!("hyperlinks {}", owners.hyperlinks.len()),
        format!("notes {}", owners.notes.len()),
        format!("pivot tables {:?}", owners.pivot_table_ranges),
        format!("page setup {:?}", owners.page_setup),
        format!("spills {:?}", spills.collect::<Vec<_>>()),
    ];
    belongings.extend(owners.tables.iter().map(|table| {
        let columns = table.columns.iter().map(|column| &column.name);
        format!("table {:?} {:?}", table.range, columns.collect::<Vec<_>>())
    }));
    for drawing in state
        .drawings
        .values()
        .filter(|drawing| drawing.host_sheet_id == id)
    {
        belongings.push(format!("drawing with {} objects", drawing.objects.len()));
    }
    if let Some(binding) = state.chart_sheets.get(&id) {
        let chart = state.charts.get(&binding.chart_id);
        belongings.push(format!("chart {}", chart.is_some()));
    }
    Ok(belongings)
}

/// The parts of a package with what is in them. Which sheet is in front is left out.
fn contents(
    runtime: &ExcelRuntime,
    workbook: WorkbookHandle,
) -> OmResult<BTreeMap<String, String>> {
    let parts = runtime.opaque_parts(workbook)?;
    let is_about_all = |uri: &str| {
        let uri = uri.to_ascii_lowercase();
        ["content_types", "workbook", "calcchain", "metadata.xml"]
            .iter()
            .any(|name| uri.contains(name))
    };
    Ok(parts
        .iter()
        .filter(|part| !is_about_all(&part.uri))
        .map(|part| {
            let text = String::from_utf8_lossy(&part.bytes);
            let text = text.split_whitespace().collect::<Vec<_>>().join(" ");
            let text = FRONT.iter().fold(text.replace(" />", "/>"), |text, front| {
                text.replace(front, "")
            });
            (part.uri.clone(), text)
        })
        .collect())
}

pub(super) fn sheet_object(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    index: usize,
    kind: SheetKind,
) -> Result<ObjectHandle, Failure> {
    if kind == SheetKind::Worksheet {
        return worksheet(runtime, workbook, index);
    }
    #[expect(clippy::cast_precision_loss, reason = "workbooks have few sheets")]
    let position = OmValue::Number((index + 1) as f64);
    object(runtime.dispatch_get(workbook.0, "Sheets", &[position])?)
}

/// Whether an operation went well, and not whether it was refused.
pub(super) fn took_place<T>(result: OmResult<T>, probe: &mut Probe) -> Result<bool, Failure> {
    match result {
        Ok(_) => Ok(true),
        Err(error) if error.code == OmErrorCode::Unsupported => {
            probe.refusals.push(error.message);
            Ok(false)
        }
        Err(error) => Err(error.into()),
    }
}

/// A copy must have what the sheet at a place has.
pub(super) fn require_same_belongings(
    index: usize,
    expected: &[String],
    found: &[String],
) -> Result<(), Failure> {
    if expected == found {
        return Ok(());
    }
    let other = expected.iter().zip(found).find(|(old, new)| old != new);
    Err(failed(format!(
        "sheet {} has {} things and its copy {}: {other:?}",
        index + 1,
        expected.len(),
        found.len(),
    )))
}

/// The first sheets of a workbook that are to be copied: their places, ids, and kinds.
pub(super) fn sheets_to_copy(
    runtime: &ExcelRuntime,
    workbook: WorkbookHandle,
) -> OmResult<Vec<(usize, SheetId, SheetKind)>> {
    let mut sheets = Vec::new();
    for (index, sheet) in runtime.worksheets(workbook)?.iter().enumerate() {
        let limit = match sheet.kind {
            SheetKind::Worksheet => MOST_COPIED,
            SheetKind::ChartSheet => 1,
            _ => 0,
        };
        let copied = sheets.iter().filter(|(_, _, kind)| *kind == sheet.kind);
        if copied.count() < limit {
            sheets.push((index, sheet.id, sheet.kind));
        }
    }
    Ok(sheets)
}

/// Copies worksheets to the end of their workbook and deletes the copies again.
pub(super) fn copy_worksheets(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let before = calculated(&mut runtime, workbook, 1)?;
    let (mut runtime, workbook) = open(bytes)?;
    let original = contents(&runtime, workbook)?;
    let original_names = super::names(&runtime, workbook)?;
    let sheets = sheets_to_copy(&runtime, workbook)?;
    let mut probe = Probe::default();
    let mut copies = Vec::new();
    for &(index, id, kind) in &sheets {
        let count = runtime.worksheets(workbook)?.len();
        let sheet = sheet_object(&mut runtime, workbook, index, kind)?;
        let last_kind = runtime.worksheets(workbook)?[count - 1].kind;
        let last = sheet_object(&mut runtime, workbook, count - 1, last_kind)?;
        let place = [OmValue::Missing, OmValue::Object(last)];
        let copied = runtime.dispatch_invoke(sheet, "Copy", &place);
        if !took_place(copied, &mut probe)? {
            continue;
        }
        let copy = runtime.worksheets(workbook)?[count].id;
        require_same_belongings(
            index,
            &belongings(&runtime, workbook, id)?,
            &belongings(&runtime, workbook, copy)?,
        )?;
        copies.push((index, count));
    }
    let output = save(&runtime, workbook)?;
    let (reopened, reopened_workbook) = reopen(&output, &runtime, workbook)?;
    let (expected, found) = (
        cells(&runtime, workbook)?,
        cells(&reopened, reopened_workbook)?,
    );
    if let Some(difference) = first_difference(&expected, &found) {
        return Err(failed(format!("cells changed: {difference}")));
    }
    let after = calculated(&mut runtime, workbook, 1)?;
    let count = runtime.worksheets(workbook)?.len() - copies.len();
    let places = (0..count).map(|sheet| (sheet, sheet));
    let places = places.chain(copies.iter().copied()).collect::<Vec<_>>();
    compare_results(bytes, &before, &after, &places)?;

    // Without the copies, everything is as it was.
    if !copies.is_empty() {
        let (mut runtime, workbook) = (reopened, reopened_workbook);
        let application = runtime.root_application();
        runtime.dispatch_set(application, "DisplayAlerts", OmValue::Bool(false), &[])?;
        for (_, copy) in copies.iter().rev() {
            let kind = runtime.worksheets(workbook)?[*copy].kind;
            let sheet = sheet_object(&mut runtime, workbook, *copy, kind)?;
            runtime.dispatch_invoke(sheet, "Delete", &[])?;
        }
        let left = save(&runtime, workbook)?;
        let (runtime, workbook) = reopen(&left, &runtime, workbook)?;
        let names = super::names(&runtime, workbook)?;
        if let Some(name) = names.symmetric_difference(&original_names).next() {
            return Err(failed(format!("a name is not as it was: {name:?}")));
        }
        let contents = contents(&runtime, workbook)?;
        let uris = contents.keys().chain(original.keys());
        let changed = uris
            .filter(|uri| contents.get(*uri) != original.get(*uri))
            .collect::<BTreeSet<_>>();
        if let Some(uri) = changed.first() {
            return Err(failed(format!(
                "{} parts are not as they were, such as {uri}: {}",
                changed.len(),
                first_other_text(original.get(*uri), contents.get(*uri))
            )));
        }
    }
    probe.output = Some(output);
    Ok(probe)
}

/// Where two texts start to differ.
fn first_other_text(old: Option<&String>, new: Option<&String>) -> String {
    let (Some(old), Some(new)) = (old, new) else {
        return format!("was there {}, is there {}", old.is_some(), new.is_some());
    };
    let same = old
        .char_indices()
        .zip(new.chars())
        .find(|((_, left), right)| left != right)
        .map_or(old.len().min(new.len()), |((index, _), _)| index);
    let from = (0..=same.saturating_sub(40))
        .rev()
        .find(|index| old.is_char_boundary(*index))
        .unwrap_or(0);
    let excerpt = |text: &str| {
        let text = text.get(from..).unwrap_or_default();
        text.chars().take(120).collect::<String>()
    };
    format!("{:?} is {:?}", excerpt(old), excerpt(new))
}

/// Sheets must give what they gave at the first of two places, a copy the same as its source.
/// A sheet that stays at its place keeps its formulas too.
pub(super) fn compare_results(
    bytes: &[u8],
    before: &Cells,
    after: &Cells,
    places: &[(usize, usize)],
) -> Result<(), Failure> {
    let depends_on_sheets = before
        .values()
        .filter_map(|(_, formula)| formula.as_ref())
        .any(|formula| {
            let formula = formula.to_ascii_uppercase();
            SHEET_FUNCTIONS.iter().any(|name| formula.contains(name))
        });
    let has_lost = |formula: &Option<String>| {
        let formula = formula.as_deref().unwrap_or_default();
        formula.matches("#REF!").count()
    };
    let blank = (CellValue::Blank, None);
    let mut differences = Vec::new();
    let mut expected = 0;
    for (&key, (old, formula)) in before {
        for &(from, to) in places.iter().filter(|(from, _)| *from == key.0) {
            expected += 1;
            let place = (to, key.1, key.2);
            let (new, new_formula) = after.get(&place).unwrap_or(&blank);
            let keeps_formula = if from == to {
                formula == new_formula
            } else {
                has_lost(new_formula) == has_lost(formula)
                    && new_formula.is_some() == formula.is_some()
            };
            if !keeps_formula || !(values_match(old, new) || depends_on_sheets) {
                differences.push((key, place, old, new));
            }
        }
    }
    if after.len() != expected {
        return Err(failed(format!(
            "expected {expected} cells, found {}",
            after.len()
        )));
    }
    if differences.is_empty() {
        return Ok(());
    }
    // Random numbers and the time are not the same for more cells.
    let (mut runtime, workbook) = open(bytes)?;
    let later = calculated(&mut runtime, workbook, 2)?;
    let real = differences
        .iter()
        .find(|(key, _, old, _)| later.get(key).is_some_and(|cell| cell.0 == **old));
    let Some((key, place, old, new)) = real else {
        return Ok(());
    };
    let text = |cells: &Cells, key| {
        let formula = cells.get(key).and_then(|cell| cell.1.clone());
        formula.unwrap_or_default()
    };
    Err(failed(format!(
        "{}!{} ={} gave {}, and {}!{} ={} gives {}",
        key.0 + 1,
        a1(key.1, key.2),
        text(before, key),
        describe(old),
        place.0 + 1,
        a1(place.1, place.2),
        text(after, place),
        describe(new),
    )))
}
