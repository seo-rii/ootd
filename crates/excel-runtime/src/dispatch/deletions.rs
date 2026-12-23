//! `Range.Delete`: which cells go, and in which order.

use super::super::{
    EXCEL_MAX_COLUMN_INDEX, EXCEL_MAX_ROW_INDEX, ExcelRuntime, RuntimeWorkbook, XL_SHIFT_TO_LEFT,
    XL_SHIFT_UP,
};
use super::arguments::argument;
use excel_model::{CellShift, CellShiftDirection, WorksheetData, have_overlaps};
use office_common::{
    OmError, OmResult, OmValue, RangeSet, Rect, SheetId, StructuralShift, WorkbookHandle,
};

fn is_whole_columns(rect: Rect) -> bool {
    (rect.row_first, rect.row_last) == (1, EXCEL_MAX_ROW_INDEX)
}

fn is_whole_rows(rect: Rect) -> bool {
    (rect.col_first, rect.col_last) == (1, EXCEL_MAX_COLUMN_INDEX)
}

/// Where the cells that close the gap come from.
fn direction(shift: Option<&OmValue>, rects: &[Rect]) -> OmResult<CellShiftDirection> {
    match shift {
        None | Some(OmValue::Null) => {
            let is_columns = |rect: &Rect| is_whole_columns(*rect) && !is_whole_rows(*rect);
            Ok(if rects.iter().all(is_columns) {
                CellShiftDirection::Left
            } else {
                CellShiftDirection::Up
            })
        }
        Some(OmValue::Number(shift)) if shift.fract() == 0.0 => {
            if *shift == f64::from(XL_SHIFT_UP) {
                Ok(CellShiftDirection::Up)
            } else if *shift == f64::from(XL_SHIFT_TO_LEFT) {
                Ok(CellShiftDirection::Left)
            } else {
                Err(OmError::unsupported(format!(
                    "Range.Delete Shift {shift} is not implemented"
                )))
            }
        }
        Some(OmValue::Number(_)) => Err(OmError::invalid_argument(
            "Range.Delete Shift expects an integral XlDeleteShiftDirection value",
        )),
        Some(_) => Err(OmError::type_mismatch(
            "Range.Delete Shift expects a numeric XlDeleteShiftDirection value when provided",
        )),
    }
}

/// The ranges without the rows that a filter hides. Whole columns keep all of their rows, and
/// ranges that a filter hides altogether stay what they are.
fn shown_parts(worksheet: &WorksheetData, rects: &[Rect]) -> Vec<Rect> {
    let mut parts = Vec::new();
    for &rect in rects {
        if is_whole_columns(rect) {
            parts.push(rect);
            continue;
        }
        let rows = worksheet.rows_that_filters_show(rect.row_first, rect.row_last);
        parts.extend(rows.into_iter().map(|(row_first, row_last)| Rect {
            row_first,
            row_last,
            ..rect
        }));
    }
    if parts.is_empty() {
        rects.to_vec()
    } else {
        parts
    }
}

impl RuntimeWorkbook {
    /// Refuses edits, made one after the other, that what a worksheet has besides its cells cannot
    /// follow.
    fn check_shifts(
        &self,
        sheet_id: SheetId,
        shifts: impl IntoIterator<Item = StructuralShift>,
    ) -> OmResult<()> {
        let Some(mut parts) = self.loaded.worksheet_support_parts.get(&sheet_id).cloned() else {
            return Ok(());
        };
        let recorded = self.worksheet(sheet_id)?.structural_shifts.clone();
        for shift in recorded.into_iter().chain(shifts) {
            parts.apply_structural_shift(shift)?;
        }
        Ok(())
    }
}

impl ExcelRuntime {
    /// `Range.Delete`. Several areas go together or not at all.
    pub(crate) fn delete_range(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        if args.len() > 1 {
            return Err(OmError::invalid_argument(
                "Range.Delete accepts at most one Shift argument",
            ));
        }
        let (sheet_id, rects) = Self::range_set_single_sheet_rects(range)?;
        let direction = direction(argument(args, 0), &rects)?;
        let runtime = self.runtime_workbook(workbook)?;
        if runtime.read_only {
            return Err(OmError::invalid_state("cannot modify a read-only workbook"));
        }
        if have_overlaps(&rects) {
            return Err(OmError::invalid_argument(
                "Range.Delete cannot be used on overlapping areas",
            ));
        }
        let mut parts = shown_parts(runtime.worksheet(sheet_id)?, &rects);
        // From the last to the first, so that the others stay where they are.
        parts.sort_unstable_by_key(|part| match direction {
            CellShiftDirection::Left => std::cmp::Reverse(part.col_first),
            _ => std::cmp::Reverse(part.row_first),
        });
        let shifts = parts
            .iter()
            .map(|part| CellShift::new(*part, direction).structural());
        runtime.check_shifts(sheet_id, shifts)?;
        let is_together = direction == CellShiftDirection::Up
            && parts.iter().all(|part| {
                (part.col_first, part.col_last) == (parts[0].col_first, parts[0].col_last)
            });
        if is_together {
            parts.reverse();
        }
        let delete = |runtime: &mut Self| {
            let state = &mut runtime.runtime_workbook_mut(workbook)?.loaded.state;
            if is_together {
                return state.delete_rows(sheet_id, &parts);
            }
            let mut changed = false;
            for part in &parts {
                changed |= state.shift_cells_with_change(sheet_id, *part, direction)?;
            }
            Ok(changed)
        };
        let changed = if parts.len() == 1 {
            delete(self)?
        } else {
            self.in_one_edit(workbook, delete)?
        };
        if changed {
            self.runtime_workbook_mut(workbook)?.mark_semantic_dirty();
            self.find_state = None;
            self.cut_copy_mode = None;
            self.clipboard = None;
        }
        Ok(OmValue::Empty)
    }
}
