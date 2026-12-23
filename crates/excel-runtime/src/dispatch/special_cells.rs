//! `Range.SpecialCells`: the cells of a range that have something in common.

use super::super::ExcelRuntime;
use super::arguments::{argument, at_most};
use excel_model::{
    CellData, CellRule, FormulaGroupKind, WorksheetData, have_overlaps, intersection, joined_runs,
    ranges_of_cells, within, without,
};
use office_common::{
    CellValue, OmError, OmErrorCode, OmResult, OmValue, RangeArea, RangeSet, Rect, SheetScope,
    WorkbookHandle,
};
use std::collections::BTreeMap;

/// The kinds of cells, by their `XlCellType`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum CellKind {
    AllFormatConditions,
    AllValidation,
    Blanks,
    Comments,
    Constants(ValueKinds),
    Formulas(ValueKinds),
    LastCell,
    SameFormatConditions,
    SameValidation,
    Visible,
}

/// The kinds of values that are looked for, as a sum of `XlSpecialCellsValue`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct ValueKinds(u32);

impl ValueKinds {
    const NUMBERS: u32 = 1;
    const TEXT: u32 = 2;
    const LOGICAL: u32 = 4;
    const ERRORS: u32 = 16;
    const ALL: Self = Self(Self::NUMBERS | Self::TEXT | Self::LOGICAL | Self::ERRORS);

    fn has(self, value: &CellValue) -> bool {
        let kind = match value {
            // A formula that refers to an empty cell gives zero.
            CellValue::Blank | CellValue::Number(_) | CellValue::IsoDateTime(_) => Self::NUMBERS,
            CellValue::Text(_) | CellValue::RichText(_) => Self::TEXT,
            CellValue::Bool(_) => Self::LOGICAL,
            CellValue::Error(_) => Self::ERRORS,
        };
        self.0 & kind != 0
    }
}

fn integer(value: &OmValue, name: &str, kind: &str) -> OmResult<i32> {
    match value {
        OmValue::Number(number)
            if number.fract() == 0.0
                && (f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(number) =>
        {
            Ok(*number as i32)
        }
        _ => Err(OmError::type_mismatch(format!(
            "Range.SpecialCells {name} expects an integral {kind} value"
        ))),
    }
}

impl CellKind {
    fn from_arguments(args: &[OmValue]) -> OmResult<Self> {
        at_most("Range.SpecialCells", args, 2)?;
        let kind = argument(args, 0)
            .ok_or_else(|| OmError::invalid_argument("Range.SpecialCells expects a Type"))?;
        let kind = integer(kind, "Type", "XlCellType")?;
        let values = || match argument(args, 1) {
            None => Ok(ValueKinds::ALL),
            Some(value) => {
                let value = integer(value, "Value", "XlSpecialCellsValue")?;
                u32::try_from(value)
                    .ok()
                    .filter(|value| *value != 0 && value & !ValueKinds::ALL.0 == 0)
                    .map(ValueKinds)
                    .ok_or_else(|| {
                        OmError::invalid_argument(
                            "Range.SpecialCells Value expects a sum of XlSpecialCellsValue values",
                        )
                    })
            }
        };
        Ok(match kind {
            -4172 => Self::AllFormatConditions,
            -4174 => Self::AllValidation,
            4 => Self::Blanks,
            -4144 => Self::Comments,
            2 => Self::Constants(values()?),
            -4123 => Self::Formulas(values()?),
            11 => Self::LastCell,
            -4173 => Self::SameFormatConditions,
            -4175 => Self::SameValidation,
            12 => Self::Visible,
            other => {
                return Err(OmError::invalid_argument(format!(
                    "Range.SpecialCells Type {other} is no XlCellType value"
                )));
            }
        })
    }
}

fn is_empty(cell: &CellData) -> bool {
    cell.formula.is_none() && cell.value == CellValue::Blank
}

/// The ranges that an array formula or a data table fills. All of their cells have its results.
fn filled_ranges(worksheet: &WorksheetData, area: Rect) -> Vec<Rect> {
    let groups = worksheet.formula_groups.values();
    let groups = groups.filter(|group| group.kind != FormulaGroupKind::Shared);
    let spills = worksheet.spill_ranges.values().copied();
    let ranges = groups.map(|group| group.range).chain(spills);
    ranges.filter(|range| range.overlaps(&area)).collect()
}

/// The cells of a range that have no content, as runs in row order.
fn blank_runs(worksheet: &WorksheetData, area: Rect) -> Vec<Rect> {
    let filled = filled_ranges(worksheet, area);
    let is_filled = |row, col| filled.iter().any(|range| range.contains(row, col));
    let mut contents = BTreeMap::<u32, Vec<u32>>::new();
    for ((row, col), cell) in worksheet.stored_cells(area) {
        if !is_empty(cell) || is_filled(row, col) {
            contents.entry(row).or_default().push(col);
        }
    }
    let mut runs = Vec::new();
    let mut next_row = area.row_first;
    for (row, cols) in contents {
        if next_row < row {
            runs.push(Rect {
                row_first: next_row,
                row_last: row - 1,
                ..area
            });
        }
        next_row = row + 1;
        let mut next_col = area.col_first;
        for col in cols.into_iter().chain([area.col_last + 1]) {
            if next_col < col {
                runs.push(Rect {
                    row_first: row,
                    row_last: row,
                    col_first: next_col,
                    col_last: col - 1,
                });
            }
            next_col = col + 1;
        }
    }
    if next_row <= area.row_last {
        runs.push(Rect {
            row_first: next_row,
            ..area
        });
    }
    runs
}

/// The cells whose content is, or is not, the result of a formula.
fn cells_with_values(
    worksheet: &WorksheetData,
    area: Rect,
    calculated: bool,
    kinds: ValueKinds,
) -> Vec<Rect> {
    let filled = filled_ranges(worksheet, area);
    let is_calculated = |(row, col): (u32, u32), cell: &CellData| {
        cell.formula.is_some() || filled.iter().any(|range| range.contains(row, col))
    };
    let cells = worksheet.stored_cells(area).into_iter();
    let cells = cells.filter(|(key, cell)| {
        let is_calculated = is_calculated(*key, cell);
        is_calculated == calculated && (is_calculated || !is_empty(cell)) && kinds.has(&cell.value)
    });
    ranges_of_cells(cells.map(|(key, _)| key))
}

/// The cells of the areas that a rule applies to.
fn cells_with_rules<R: CellRule>(rules: &[R], areas: &[Rect]) -> Vec<Rect> {
    let ranges = rules.iter().flat_map(|rule| rule.ranges().iter().copied());
    within(&ranges.collect::<Vec<_>>(), areas)
}

/// The cells of the areas that have the same rules as one that has any.
fn cells_with_rules_of<R: CellRule>(rules: &[R], cell: (u32, u32), areas: &[Rect]) -> Vec<Rect> {
    let (own, others): (Vec<&R>, Vec<&R>) = rules.iter().partition(|rule| rule.applies_to(cell));
    if own.is_empty() {
        return Vec::new();
    }
    let mut cells = areas.to_vec();
    for rule in own {
        cells = within(rule.ranges(), &cells);
    }
    for rule in others {
        cells = without(&cells, rule.ranges());
    }
    cells
}

/// The cells of a range in the rows and columns that are not hidden.
fn visible_cells(worksheet: &WorksheetData, area: Rect) -> Vec<Rect> {
    let columns = worksheet.shown_columns(area.col_first, area.col_last);
    let mut ranges = Vec::new();
    for (row_first, row_last) in worksheet.shown_rows(area.row_first, area.row_last) {
        ranges.extend(columns.iter().map(|&(col_first, col_last)| Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        }));
    }
    ranges
}

/// The cells with a note.
fn cells_with_notes(worksheet: &WorksheetData, areas: &[Rect]) -> Vec<Rect> {
    let notes = worksheet.notes().iter().filter(|note| !note.is_threaded);
    let cells = notes.map(|note| note.cell);
    let is_inside = |&(row, col): &(u32, u32)| areas.iter().any(|area| area.contains(row, col));
    let mut cells = cells.filter(is_inside).collect::<Vec<_>>();
    cells.sort_unstable();
    ranges_of_cells(cells)
}

/// The cells of areas that are of a kind, each once. `first` is the cell that others are compared
/// with.
fn special_ranges(
    worksheet: &WorksheetData,
    kind: CellKind,
    first: (u32, u32),
    areas: &[Rect],
) -> Vec<Rect> {
    let formats = worksheet.conditional_formats();
    let validations = worksheet.validations();
    let each = areas.iter().copied();
    let mut ranges = match kind {
        CellKind::Blanks => {
            return each
                .flat_map(|area| joined_runs(blank_runs(worksheet, area)))
                .collect();
        }
        CellKind::Constants(kinds) => {
            return each
                .flat_map(|area| cells_with_values(worksheet, area, false, kinds))
                .collect();
        }
        CellKind::Formulas(kinds) => {
            return each
                .flat_map(|area| cells_with_values(worksheet, area, true, kinds))
                .collect();
        }
        CellKind::Visible => {
            return each
                .flat_map(|area| visible_cells(worksheet, area))
                .collect();
        }
        CellKind::Comments => return cells_with_notes(worksheet, areas),
        CellKind::AllFormatConditions => cells_with_rules(formats, areas),
        CellKind::AllValidation => cells_with_rules(validations, areas),
        CellKind::SameFormatConditions => cells_with_rules_of(formats, first, areas),
        CellKind::SameValidation => cells_with_rules_of(validations, first, areas),
        CellKind::LastCell => {
            let last = |area: &Rect| (area.row_last, area.col_last);
            let last = areas.iter().map(last).max();
            last.into_iter()
                .map(|(row, col)| Rect::single_cell(row, col))
                .collect()
        }
    };
    ranges.sort_unstable_by_key(|range| (range.row_first, range.col_first));
    ranges
}

impl ExcelRuntime {
    /// `Range.SpecialCells`. One cell stands for all that the worksheet uses, and nothing beyond
    /// that counts as blank.
    pub(crate) fn special_cells(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let kind = CellKind::from_arguments(args)?;
        let (sheet_id, rects) = Self::range_set_single_sheet_rects(range)?;
        let used = self.used_range_rect(workbook, sheet_id)?;
        let first = (rects[0].row_first, rects[0].col_first);
        let is_one_cell = rects.len() == 1 && rects[0].width() == 1 && rects[0].height() == 1;
        let mut areas = if is_one_cell || kind == CellKind::LastCell {
            vec![used]
        } else if have_overlaps(&rects) {
            within(&rects, &rects)
        } else {
            rects
        };
        if kind == CellKind::Blanks {
            areas = areas
                .into_iter()
                .filter_map(|area| intersection(area, used))
                .collect();
        }
        let worksheet = self.runtime_workbook(workbook)?.worksheet(sheet_id)?;
        let found = special_ranges(worksheet, kind, first, &areas);
        if found.is_empty() {
            return Err(OmError::new(
                OmErrorCode::NotFound,
                "Range.SpecialCells: no cells were found",
            ));
        }
        let areas = found
            .into_iter()
            .map(|rect| RangeArea::new(SheetScope::Single(sheet_id), rect))
            .collect::<OmResult<Vec<_>>>()?;
        let found = RangeSet::new(range.workbook_id(), areas)?;
        Ok(OmValue::Object(
            self.register_range_set_handle(workbook, found).0,
        ))
    }
}
