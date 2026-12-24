//! Pivot tables that go when their cells are cleared or deleted.

use super::super::super::pivots::whole_range;
use super::super::super::{ExcelRuntime, RuntimeObjectKind};
use super::slicers::has_controls;
use excel_model::PivotTable;
use excel_xlsx::{CellFormat, StyleRequest};
use office_common::{
    ObjectHandle, OmError, OmResult, OmValue, RangeSet, Rect, SheetId, SheetScope, WorkbookHandle,
};
use std::collections::{BTreeMap, BTreeSet};
use std::sync::Arc;

/// The members of a range that take away the pivot tables whose cells are all in it.
const REMOVING_MEMBERS: [&str; 3] = ["Clear", "ClearContents", "Delete"];

impl ExcelRuntime {
    /// The pivot tables whose cells are all in one area of a range. A range with only a part of
    /// one is refused, unless its cells are to be deleted, which has checks of its own.
    fn pivot_tables_in(
        &self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        member: &str,
    ) -> OmResult<Vec<Arc<PivotTable>>> {
        let runtime = self.runtime_workbook(workbook)?;
        let mut areas = BTreeMap::<SheetId, Vec<Rect>>::new();
        for area in range.areas() {
            if let SheetScope::Single(sheet_id) = area.scope {
                areas.entry(sheet_id).or_default().push(area.rect);
            }
        }
        let mut found = Vec::new();
        for (sheet_id, areas) in areas {
            let Ok(worksheet) = runtime.worksheet(sheet_id) else {
                continue;
            };
            let owned = &worksheet.structural_owners.pivot_table_ranges;
            if !owned
                .iter()
                .any(|own| areas.iter().any(|area| area.overlaps(own)))
            {
                continue;
            }
            for part in runtime.pivot_table_parts(sheet_id)? {
                let table = runtime.pivot_table(sheet_id, &part)?;
                let whole = whole_range(&table);
                let has_all = |area: &Rect| {
                    area.contains(whole.row_first, whole.col_first)
                        && area.contains(whole.row_last, whole.col_last)
                };
                let is_touched = |own: &Rect| areas.iter().any(|area| area.overlaps(own));
                let pages = table.page_range();
                let is_touched = is_touched(&table.location.range) || pages.iter().any(is_touched);
                if areas.iter().any(has_all) {
                    found.push(table);
                } else if member != "Delete" && is_touched {
                    return Err(OmError::invalid_state(format!(
                        "Range.{member} cannot change a part of the pivot table '{}'",
                        table.name
                    )));
                }
            }
        }
        Ok(found)
    }

    /// Runs a member of a range that takes pivot tables away with the cells, if it takes any.
    pub(crate) fn remove_pivot_tables_with_cells(
        &mut self,
        handle: ObjectHandle,
        object: &RuntimeObjectKind,
        member: &str,
        args: &[OmValue],
    ) -> Option<OmResult<OmValue>> {
        let RuntimeObjectKind::Range {
            workbook, range, ..
        } = object
        else {
            return None;
        };
        if !REMOVING_MEMBERS.contains(&member) {
            return None;
        }
        let tables = match self.pivot_tables_in(*workbook, range, member) {
            Ok(tables) if tables.is_empty() => return None,
            Ok(tables) => tables,
            Err(error) => return Some(Err(error)),
        };
        Some(self.in_one_edit(*workbook, |runtime| {
            for table in tables {
                runtime.remove_pivot_table(*workbook, &table)?;
            }
            runtime.finish_edit(*workbook, true)?;
            runtime.dispatch_invoke(handle, member, args)
        }))
    }

    /// Takes a pivot table off its sheet. Its cells keep what they show.
    fn remove_pivot_table(&mut self, workbook: WorkbookHandle, table: &PivotTable) -> OmResult<()> {
        let loaded = &mut self.editable_workbook(workbook)?.loaded;
        if has_controls(table) {
            return Err(OmError::unsupported(format!(
                "the pivot table '{}' has slicers, without which it cannot be removed yet",
                table.name
            )));
        }
        loaded.remove_pivot_table(table)?;
        // Without the table its cells have no buttons, and no format is for its items.
        let state = &mut loaded.state;
        let range = whole_range(table);
        let worksheet = state.worksheet_data_for_sheet_mut(table.sheet_id)?;
        let rules = worksheet.conditional_formats_of(&[range]);
        let rules = rules.into_iter().filter(|rule| rule.pivot).cloned();
        for mut rule in rules.collect::<Vec<_>>() {
            rule.pivot = false;
            worksheet.replace_conditional_format(rule);
        }
        let cells = worksheet.stored_cells(range).into_iter();
        let cells = cells.map(|((row, column), _)| ((row, column), ()));
        let cells = cells
            .map(|(key, ())| (key, worksheet.effective_style(key)))
            .collect::<Vec<_>>();
        let change = |cell: &mut CellFormat| cell.pivot_button = false;
        let request = StyleRequest {
            styles: cells
                .iter()
                .map(|(_, style)| *style)
                .collect::<BTreeSet<_>>(),
            change: &change,
        };
        let derived = loaded.derive_styles(&[request])?;
        let changed = cells.into_iter().filter_map(|(key, style)| {
            let derived = derived[0].get(&style).copied()?;
            (derived != style).then_some((key, Some(derived)))
        });
        let changed = changed.collect::<BTreeMap<_, _>>();
        let worksheet = loaded.state.worksheet_data_for_sheet_mut(table.sheet_id)?;
        worksheet.set_cell_styles(&changed);
        Ok(())
    }
}
