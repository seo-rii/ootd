//! The sheet in front and what is selected on it.
//!
//! The model has both, as a view of each worksheet and a window of the workbook, so they come from
//! the file that is opened and go into the one that is saved. A sheet that comes to the front again
//! still has what was selected on it.

use super::{ExcelRuntime, RuntimeSelection};
use office_common::{
    OmError, OmErrorCode, OmResult, RangeArea, RangeSet, Rect, SheetId, SheetScope, WorkbookHandle,
};

impl ExcelRuntime {
    pub(crate) fn active_sheet_id(&self, workbook: WorkbookHandle) -> OmResult<SheetId> {
        self.runtime_workbook(workbook)?
            .loaded
            .state
            .active_sheet()
            .ok_or_else(|| {
                OmError::new(OmErrorCode::NotFound, "workbook has no visible worksheets")
            })
    }

    /// The active cell of a workbook and its first selected area.
    pub(crate) fn current_selection(&self, workbook: WorkbookHandle) -> OmResult<RuntimeSelection> {
        let sheet_id = self.active_sheet_id(workbook)?;
        let (cell, areas) = self.sheet_selection(workbook, sheet_id)?;
        Ok(RuntimeSelection {
            workbook,
            sheet_id,
            cell,
            rect: areas[0],
        })
    }

    /// The active cell and the selected areas that a sheet has when it is in front.
    fn sheet_selection(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
    ) -> OmResult<((u32, u32), Vec<Rect>)> {
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        Ok(state.worksheet_data_for_sheet(sheet_id)?.view().selection())
    }

    /// The range that is selected on a sheet.
    pub(crate) fn selected_range(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
    ) -> OmResult<RangeSet> {
        let areas = self
            .sheet_selection(workbook, sheet_id)?
            .1
            .into_iter()
            .map(|rect| RangeArea::new(SheetScope::Single(sheet_id), rect))
            .collect::<OmResult<Vec<_>>>()?;
        RangeSet::new(self.workbook_model(workbook)?.id, areas)
    }

    /// Brings a workbook to the front with the sheet that is active in it.
    pub(crate) fn show_workbook(&mut self, workbook: WorkbookHandle) -> OmResult<()> {
        let sheet_id = self.active_sheet_id(workbook)?;
        self.show_sheet(workbook, sheet_id)
    }

    /// Brings a sheet to the front with what was last selected on it.
    pub(crate) fn show_sheet(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
    ) -> OmResult<()> {
        let state = &mut self.runtime_workbook_mut(workbook)?.loaded.state;
        state.activate_sheet(sheet_id)?;
        let chart_id = state
            .chart_sheets
            .get(&sheet_id)
            .map(|binding| binding.chart_id);
        self.active_workbook = Some(workbook);
        self.active_chart = chart_id.map(|chart_id| (workbook, chart_id, None));
        Ok(())
    }

    /// Selects sheets together, which hidden ones cannot be. The first comes to the front, or the
    /// one that is there stays when the others that are selected do.
    pub(crate) fn select_sheets(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &[SheetId],
        replaces: bool,
        operation: &str,
    ) -> OmResult<()> {
        for &sheet in sheets {
            self.ensure_worksheet_visible(workbook, sheet, operation)?;
        }
        let state = &mut self.runtime_workbook_mut(workbook)?.loaded.state;
        state.select_sheets(sheets, replaces)?;
        self.show_workbook(workbook)
    }

    /// Brings a worksheet to the front and selects areas on it.
    pub(crate) fn select_areas(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        areas: Vec<Rect>,
    ) -> OmResult<()> {
        self.show_sheet(workbook, sheet_id)?;
        self.runtime_workbook_mut(workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet_mut(sheet_id)?
            .change_view(|view| view.select(areas));
        Ok(())
    }

    pub(crate) fn set_range_selection(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        operation: &str,
    ) -> OmResult<()> {
        self.ensure_range_set_targets_grid_worksheets(workbook, range, operation)?;
        let (sheet_id, rects) = Self::range_set_single_sheet_rects(range)?;
        self.select_areas(workbook, sheet_id, rects)
    }
}
