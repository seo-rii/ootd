//! Copies of sheets, in their workbook or in another one.

use super::calc::expand_shared_formula_children_of;
use super::{ExcelRuntime, SaveWorkbookSpec};
use excel_model::SheetCopies;
use excel_xlsx::LoadedXlsxWorkbook;
use office_common::{
    ExcelProfile, LoadOptions, ObjectHandle, OmError, OmResult, SheetId, WorkbookHandle,
};

impl ExcelRuntime {
    /// Copies sheets together, the first of them to the place `index` of `target`. What one of
    /// them says about itself or about another one of them, its copy says about the copies.
    pub(super) fn copy_sheets(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &[SheetId],
        target: WorkbookHandle,
        index: usize,
    ) -> OmResult<Vec<SheetId>> {
        if self.runtime_workbook(target)?.read_only {
            return Err(OmError::invalid_state("cannot modify a read-only workbook"));
        }
        let snapshot = self.begin_runtime_workbook_mutation(target)?;
        let result = self.copy_sheets_in_place(workbook, sheets, target, index);
        if result.is_err() {
            self.rollback_runtime_workbook_mutation(snapshot);
        }
        result
    }

    fn copy_sheets_in_place(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &[SheetId],
        target: WorkbookHandle,
        index: usize,
    ) -> OmResult<Vec<SheetId>> {
        let (source, copies) = self.prepared_copies(workbook, sheets, target)?;
        let runtime = self.runtime_workbook_mut(target)?;
        let copied = runtime.loaded.adopt_sheets(&source, &copies, index)?;
        expand_shared_formula_children_of(&mut runtime.loaded.state, &copied)?;
        runtime.mark_semantic_dirty();
        self.invalidate_workbook_calc_chain(target)?;
        self.find_state = None;
        self.cut_copy_mode = None;
        self.clipboard = None;
        if let Some(&first) = copied.first() {
            self.show_sheet(target, first)?;
        }
        Ok(copied)
    }

    /// What a workbook would be saved as if some of its sheets already were their copies.
    fn prepared_copies(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &[SheetId],
        target: WorkbookHandle,
    ) -> OmResult<(LoadedXlsxWorkbook, SheetCopies)> {
        let mut prepared = self.runtime_workbook(workbook)?.clone();
        let copies = prepared.loaded.state.turn_into_copies(
            sheets,
            &self.runtime_workbook(target)?.loaded.state,
            workbook == target,
        )?;
        let format = prepared.loaded.detected_format;
        let handle = self.next_handle;
        self.next_handle += 1;
        self.workbooks.insert(handle, prepared);
        let profile = ExcelProfile::Excel365;
        let saved = self.save_workbook(
            WorkbookHandle(ObjectHandle(handle)),
            SaveWorkbookSpec {
                format,
                profile,
                lossless: true,
            },
        );
        self.workbooks.remove(&handle);
        let options = LoadOptions {
            profile,
            preserve_unknown_parts: true,
            read_calc_chain: true,
        };
        Ok((self.codec.load(&saved?, options)?, copies))
    }
}
