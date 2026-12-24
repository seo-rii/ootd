//! Pivot tables that are made from the lists on worksheets, and taken away again.

use std::collections::{BTreeMap, BTreeSet};

use excel_runtime::ExcelRuntime;
use office_common::{
    CellValue, ObjectHandle, OmError, OmResult, OmValue, Rect, SheetKind, WorkbookHandle,
};
use office_opc::OpcPackage;

use super::departed_sheets::saved;
use super::pivot_tables::{Steps, count_records, ensure_fitting, member, pivot_ranges, problems};
use super::sheet_copies::sheet_object;
use super::{Cells, Failure, Probe, failed, first_difference, open, reopen, save};

const MOST_LISTS: usize = 2;
const MOST_ROWS: u32 = 500;
const MOST_COLUMNS: u32 = 20;
/// A field with more values than these is not put on columns.
const MOST_ACROSS: usize = 50;

const XL_DATABASE: f64 = 1.0;
const XL_ROW_FIELD: f64 = 1.0;
const XL_COLUMN_FIELD: f64 = 2.0;
const XL_PAGE_FIELD: f64 = 3.0;

/// Cells with names in their first row and something in each row after that.
struct List {
    sheet: usize,
    cells: Rect,
    /// The records with something in the first column, which is what a count of it gives.
    count: f64,
    /// Whether the second column has few values.
    is_short_across: bool,
}

/// The first list of a worksheet: from the first row with names in two columns or more that has
/// something beneath each.
fn list_of(sheet: usize, cells: &BTreeMap<(u32, u32), String>, pivots: &[Rect]) -> Option<List> {
    let is_filled = |row: u32, column: u32| cells.contains_key(&(row, column));
    let first = cells.keys().find(|(row, column)| {
        let is_start = *column == 1 || !is_filled(*row, *column - 1);
        is_start
            && (0..=1).all(|row_offset| {
                is_filled(row + row_offset, *column) && is_filled(row + row_offset, *column + 1)
            })
    })?;
    let (top, left) = *first;
    let right = (left..left + MOST_COLUMNS).take_while(|column| is_filled(top, *column));
    let right = right.last()?;
    let has_some = |row: &u32| (left..=right).any(|column| is_filled(*row, column));
    let bottom = (top..top + MOST_ROWS).take_while(has_some).last()?;
    let list = Rect {
        row_first: top,
        col_first: left,
        row_last: bottom,
        col_last: right,
    };
    let is_apart = |pivot: &Rect| {
        pivot.row_last < top
            || pivot.row_first > bottom
            || pivot.col_last < left
            || pivot.col_first > right
    };
    if !pivots.iter().all(is_apart) {
        return None;
    }
    let rows = || top + 1..=bottom;
    let across = rows().map(|row| cells.get(&(row, left + 1)));
    Some(List {
        sheet,
        cells: list,
        count: f64::from(u32::try_from(rows().filter(|row| is_filled(*row, left)).count()).ok()?),
        is_short_across: across.collect::<BTreeSet<_>>().len() <= MOST_ACROSS,
    })
}

fn lists(runtime: &ExcelRuntime, workbook: WorkbookHandle, cells: &Cells) -> OmResult<Vec<List>> {
    let pivots = pivot_ranges(runtime, workbook)?;
    let mut by_sheet = BTreeMap::<usize, BTreeMap<_, _>>::new();
    for ((sheet, row, column), (value, _)) in cells {
        // A formula without a stored result gives nothing to count.
        if *value != CellValue::Blank {
            let cells = by_sheet.entry(*sheet).or_default();
            cells.insert((*row, *column), format!("{value:?}"));
        }
    }
    let lists = by_sheet.iter().filter_map(|(sheet, cells)| {
        let pivots = pivots.get(sheet).map_or(&[][..], Vec::as_slice);
        list_of(*sheet, cells, pivots)
    });
    Ok(lists.take(MOST_LISTS).collect())
}

fn known_object(value: OmValue) -> OmResult<ObjectHandle> {
    match value {
        OmValue::Object(object) => Ok(object),
        other => Err(OmError::type_mismatch(format!("{other:?} is no object"))),
    }
}

fn put_field(
    runtime: &mut ExcelRuntime,
    table: ObjectHandle,
    number: f64,
    orientation: f64,
) -> OmResult<()> {
    let field = member(runtime, table, "PivotFields", &[OmValue::Number(number)])?;
    runtime.dispatch_set(field, "Orientation", OmValue::Number(orientation), &[])
}

/// Makes a pivot table from a list on a worksheet of its own after the others: the first column
/// on rows, the second on columns or as a page field, and the number of records.
fn make(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    sheet_name: &str,
    list: &List,
) -> OmResult<ObjectHandle> {
    let sheets = runtime.dispatch_get(workbook.0, "Sheets", &[])?;
    let sheets = known_object(sheets)?;
    let last = runtime.dispatch_get(sheets, "Count", &[])?;
    let last = known_object(runtime.dispatch_get(sheets, "Item", &[last])?)?;
    let after = [OmValue::Missing, OmValue::Object(last)];
    let sheet = member(runtime, sheets, "Add", &after)?;
    let cells = &list.cells;
    let source = format!(
        "'{}'!R{}C{}:R{}C{}",
        sheet_name.replace('\'', "''"),
        cells.row_first,
        cells.col_first,
        cells.row_last,
        cells.col_last
    );
    let caches = member(runtime, workbook.0, "PivotCaches", &[])?;
    let source = [OmValue::Number(XL_DATABASE), OmValue::Text(source)];
    let cache = member(runtime, caches, "Create", &source)?;
    let place = member(runtime, sheet, "Range", &[OmValue::Text("A3".to_string())])?;
    let table = member(
        runtime,
        cache,
        "CreatePivotTable",
        &[OmValue::Object(place)],
    )?;
    put_field(runtime, table, 1.0, XL_ROW_FIELD)?;
    let across = if list.is_short_across {
        XL_COLUMN_FIELD
    } else {
        XL_PAGE_FIELD
    };
    put_field(runtime, table, 2.0, across)?;
    count_records(runtime, table)?;
    Ok(table)
}

/// The names of the parts that have to do with pivot tables.
fn pivot_parts(package: &OpcPackage) -> BTreeSet<String> {
    let names = package.parts().iter().map(|part| part.name.to_lowercase());
    names.filter(|name| name.contains("pivot")).collect()
}

/// Makes pivot tables from the first lists of the workbook. Their grand totals are the numbers of
/// records, no other cells change, and the tables fit to their caches in the saved file and show
/// the same after a refresh there. After their cells are cleared nothing of them is left.
pub(super) fn make_pivot_tables(bytes: &[u8]) -> Result<Probe, Failure> {
    let mut probe = Probe::default();
    let (runtime, workbook) = open(bytes)?;
    let mut steps = Steps::of(runtime, workbook, &mut probe)?;
    let lists = lists(&steps.runtime, workbook, &steps.cells)?;
    if lists.is_empty() {
        return Ok(probe);
    }
    let original = OpcPackage::from_bytes(&saved(&steps.runtime, workbook)?)?;
    let earlier = problems(&original);
    let names = steps.runtime.worksheets(workbook)?.iter();
    let names = names.map(|sheet| sheet.name.clone()).collect::<Vec<_>>();
    let mut tables = Vec::new();
    for list in &lists {
        let what = format!("a pivot table from sheet {}", list.sheet + 1);
        let name = names.get(list.sheet).map_or("", String::as_str);
        let place = steps.runtime.worksheets(workbook)?.len();
        let table = steps.step(&what, |runtime| make(runtime, workbook, name, list))?;
        let Some(table) = table else {
            continue;
        };
        let ranges = pivot_ranges(&steps.runtime, workbook)?;
        let range = ranges.get(&place).and_then(|ranges| ranges.last());
        let range = range.ok_or_else(|| failed(format!("{what} is not there")))?;
        let total = steps.cells.get(&(place, range.row_last, range.col_last));
        let is_count = |value: &CellValue| matches!(value, CellValue::Number(total) if (total - list.count).abs() < 0.5);
        if !total.is_some_and(|(value, _)| is_count(value)) {
            let count = list.count;
            return Err(failed(format!("{what} counts {total:?}, not {count}")));
        }
        tables.push((place, table));
    }
    if tables.is_empty() {
        return Ok(probe);
    }
    let output = save(&steps.runtime, workbook)?;
    ensure_fitting(&output, &earlier)?;
    let (reopened, new) = reopen(&output, &steps.runtime, workbook)?;
    let mut others = Probe::default();
    let mut again = Steps::of(reopened, new, &mut others)?;
    if let Some(difference) = first_difference(&steps.cells, &again.cells) {
        return Err(failed(format!("cells changed in the file: {difference}")));
    }
    for (place, _) in &tables {
        let sheet = sheet_object(&mut again.runtime, new, *place, SheetKind::Worksheet)?;
        again.step("a refresh of a new table", |runtime| {
            let table = member(runtime, sheet, "PivotTables", &[OmValue::Number(1.0)])?;
            runtime.dispatch_invoke(table, "RefreshTable", &[])
        })?;
    }
    if let Some(difference) = first_difference(&steps.cells, &again.cells) {
        return Err(failed(format!("a refresh changed {difference}")));
    }
    for (_, table) in &tables {
        let cleared = steps.step("the removal of a new table", |runtime| {
            let cells = member(runtime, *table, "TableRange2", &[])?;
            runtime.dispatch_invoke(cells, "Clear", &[])
        })?;
        if cleared.is_none() {
            return Err(failed("a new pivot table cannot be removed"));
        }
    }
    let left = OpcPackage::from_bytes(&save(&steps.runtime, workbook)?)?;
    let (left, original) = (pivot_parts(&left), pivot_parts(&original));
    if let Some(part) = left.symmetric_difference(&original).next() {
        return Err(failed(format!("making and removing a table left {part}")));
    }
    probe.output = Some(output);
    Ok(probe)
}
