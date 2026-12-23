//! Deleting many rows at once, such as those that a filter shows.

use office_common::{DeletedRows, OmResult, Rect, ReferenceShift, SheetId};

use crate::{CellShift, CellShiftDirection, FormulaGroupKind, WorkbookState, WorksheetData};

impl WorksheetData {
    /// Whether cells from a row on have results of an array formula or a data table, which move
    /// only as a whole.
    fn has_arrays_from(&self, first: u32) -> bool {
        let reaches = |range: &Rect| range.row_last >= first;
        self.spill_ranges.values().any(reaches)
            || self
                .dynamic_array_formulas
                .iter()
                .any(|(row, _)| *row >= first)
            || self.formula_groups.values().any(|group| match group.kind {
                FormulaGroupKind::Shared => false,
                FormulaGroupKind::LegacyArray => reaches(&group.range),
                // Its inputs may be anywhere.
                FormulaGroupKind::DataTable => true,
            })
    }
}

impl WorkbookState {
    /// Deletes several ranges and moves up the cells below them, as if one after the other from
    /// the last to the first. The ranges have the same columns, come in order, and do not overlap.
    ///
    /// When this fails, some of the ranges may be gone already.
    pub fn delete_rows(&mut self, sheet_id: SheetId, ranges: &[Rect]) -> OmResult<bool> {
        let Some(first) = ranges.first() else {
            return Ok(false);
        };
        let shifts = ranges
            .iter()
            .rev()
            .map(|range| CellShift::new(*range, CellShiftDirection::Up));
        let worksheet = self.worksheet_data_for_sheet(sheet_id)?;
        if ranges.len() == 1 || worksheet.has_arrays_from(first.row_first) {
            let mut changed = false;
            for shift in shifts {
                changed |= self.shift_cells(sheet_id, shift)?;
            }
            return Ok(changed);
        }

        // Cells move once for all of the ranges. Until then each range finds the cells above it,
        // which it can look at, where they were.
        let filtered = worksheet
            .auto_filter()
            .filter(|filter| filter.is_active())
            .map(|filter| filter.range);
        let band = CellShift::new(*first, CellShiftDirection::Up)
            .structural()
            .band;
        let rows = ranges.iter().map(|range| (range.row_first, range.row_last));
        let deleted = DeletedRows::new(band, rows);
        let hidden = worksheet.hidden_rows_that_move(&deleted);
        for shift in shifts {
            self.shift_cells_or_rest(sheet_id, shift, false)?;
        }
        let is_affected = |&(row, col): &(u32, u32)| {
            row >= first.row_first && (first.col_first..=first.col_last).contains(&col)
        };

        let (rewrites, mut unshared) = self.formula_rewrites(sheet_id, &deleted, "Delete")?;
        let worksheet = self.worksheet_data_for_sheet(sheet_id)?;
        let moved_groups = worksheet.formula_groups.iter().filter(|(anchor, group)| {
            group.kind == FormulaGroupKind::Shared
                && (is_affected(anchor) || group.members.iter().any(is_affected))
        });
        unshared.extend(moved_groups.map(|(anchor, _)| (sheet_id, *anchor)));
        let groups = self.take_shared_groups(&unshared, "Delete")?;

        let worksheet = self.worksheet_data_for_sheet_mut(sheet_id)?;
        let is_filtered = worksheet
            .auto_filter()
            .is_some_and(|filter| filter.is_active());
        if let Some(range) = filtered.filter(|_| !is_filtered) {
            worksheet.show_rows(range.row_first, range.row_last)?;
        }
        worksheet.delete_cells(&deleted, is_affected);
        if band.is_none() {
            worksheet.delete_row_formats(&deleted);
        }
        worksheet.dirty = true;
        self.mark_unshared(sheet_id, groups, &deleted)?;
        self.apply_formula_rewrites(sheet_id, &deleted, rewrites)?;
        self.worksheet_data_for_sheet_mut(sheet_id)?
            .move_hidden_rows(&hidden, &deleted)?;
        Ok(true)
    }
}

impl WorksheetData {
    fn delete_cells(&mut self, deleted: &DeletedRows, is_affected: impl Fn(&(u32, u32)) -> bool) {
        let old = std::mem::take(&mut self.cells);
        self.cells = old
            .iter()
            .filter_map(|(key, cell)| Some((deleted.cell(*key)?, cell.clone())))
            .collect();
        // Also a cell that is like the one before it in its place brings what the source says about
        // it.
        let keys = old.keys().chain(self.cells.keys());
        self.dirty_cells
            .extend(keys.filter(|key| is_affected(key)).copied());
    }
}
