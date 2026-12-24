//! Copies and cuts between workbooks: what the cells say about the workbook that they come from,
//! and what that one says about cells that are cut.

use super::super::super::{ExcelRuntime, RuntimeWorkbook};
use super::copies::CellPlace;
use excel_model::{BookLink, LeftBehind, TravellingFormulas, TravellingTable, WorkbookState};
use office_common::{ObjectHandle, OmError, OmResult, WorkbookHandle};

impl ExcelRuntime {
    /// Makes formulas from the worksheet of `source` refer to its workbook as to another one.
    /// `state` is that workbook. Returns what they need of it, or nothing if they need nothing.
    pub(super) fn send_off_formulas(
        &self,
        state: &WorkbookState,
        source: CellPlace,
        target: CellPlace,
        formulas: &mut TravellingFormulas<'_>,
    ) -> OmResult<Option<LeftBehind>> {
        let place = self.place_of(source.workbook)?;
        let link = place.target_from(&self.place_of(target.workbook)?);
        let left_behind = state.send_off(source.sheet_id, formulas, &link)?;
        let is_needed = !left_behind.names.is_empty() || !formulas.other_books().is_empty();
        Ok(is_needed.then_some(left_behind))
    }

    /// Links the workbook of `target` with those that arriving formulas refer to.
    pub(super) fn take_in_formulas(
        &mut self,
        source: CellPlace,
        target: CellPlace,
        formulas: &mut TravellingFormulas<'_>,
        left_behind: &LeftBehind,
    ) -> OmResult<()> {
        let places = (
            self.place_of(source.workbook)?,
            self.place_of(target.workbook)?,
        );
        self.with_two_workbooks(source.workbook, target.workbook, |source, target| {
            let places = (&places.0, &places.1);
            let loaded = &mut target.loaded;
            loaded.take_in_formulas(&source.loaded, formulas, left_behind, places)
        })
    }

    /// Makes what the workbook of `source` says about cells that were cut refer to them where they
    /// are now, in the workbook of `target`. `tables` went with them.
    pub(super) fn leave_cut_cells(
        &mut self,
        source: CellPlace,
        target: CellPlace,
        tables: &[TravellingTable],
    ) -> OmResult<()> {
        let (_, formulas) = self.link_between(source.workbook, target.workbook, |_| true)?;
        let place = self.place_of(source.workbook)?;
        let target_place = self.place_of(target.workbook)?;
        let is_linked =
            self.with_two_workbooks(target.workbook, source.workbook, |other, own| {
                let loaded = &mut own.loaded;
                let number = loaded.number_for_link(&target_place, &place)?;
                let link = BookLink {
                    target: &target_place.target_from(&place),
                    other_formulas: &formulas,
                };
                let other = &other.loaded.state;
                let known =
                    loaded
                        .state
                        .follow_cut_out(other, (target.sheet_id, tables), number, link)?;
                if let Some(known) = &known {
                    loaded.link_book(&target_place, &place, known)?;
                }
                Ok(known.is_some())
            })?;
        if is_linked {
            self.invalidate_workbook_calc_chain(source.workbook)?;
        }
        Ok(())
    }

    /// Reads from one workbook while another one changes.
    pub(super) fn with_two_workbooks<T>(
        &mut self,
        source: WorkbookHandle,
        target: WorkbookHandle,
        change: impl FnOnce(&RuntimeWorkbook, &mut RuntimeWorkbook) -> OmResult<T>,
    ) -> OmResult<T> {
        self.editable_workbook(target)?;
        let WorkbookHandle(ObjectHandle(target)) = target;
        let mut workbook = self
            .workbooks
            .remove(&target)
            .ok_or_else(|| OmError::invalid_state("unknown workbook handle"))?;
        let result = self
            .runtime_workbook(source)
            .and_then(|source| change(source, &mut workbook));
        self.workbooks.insert(target, workbook);
        result
    }
}
