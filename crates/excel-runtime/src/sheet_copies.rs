//! Copies of sheets, in their workbook or in another one.

use super::calc::expand_shared_formula_children_of;
use super::{
    ExcelRuntime, OpenWorkbookSpec, SaveWorkbookSpec, reorder_workbook_sheet_entries,
    workbook_part_name_of,
};
use excel_model::{BookLink, SheetCopies};
use excel_xlsx::{BookPlace, LoadedXlsxWorkbook};
use office_common::{
    ExcelProfile, FileFormat, LoadOptions, ObjectHandle, OmError, OmResult, SheetId,
    SheetVisibility, WorkbookHandle, WorksheetModel,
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
        let places = (self.place_of(workbook)?, self.place_of(target)?);
        let runtime = self.runtime_workbook_mut(target)?;
        let places = (&places.0, &places.1);
        let copied = runtime
            .loaded
            .adopt_sheets(&source, &copies, index, places)?;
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
        let target_state = &self.runtime_workbook(target)?.loaded.state;
        let state = &mut prepared.loaded.state;
        let copies = if workbook == target {
            state.turn_into_copies(sheets, target_state, None)?
        } else {
            let link = self.link_between(workbook, target, |sheet| sheets.contains(&sheet))?;
            let link = BookLink {
                target: &link.0,
                other_formulas: &link.1,
            };
            state.turn_into_copies(sheets, target_state, Some(link))?
        };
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

    fn place_of(&self, workbook: WorkbookHandle) -> OmResult<BookPlace> {
        let runtime = self.runtime_workbook(workbook)?;
        Ok(match &runtime.source_path {
            Some(path) => match std::path::absolute(path) {
                Ok(path) => BookPlace::of_file(&path),
                Err(_) => BookPlace::of_file(path),
            },
            None => BookPlace::unsaved(&runtime.loaded.state.model().display_name),
        })
    }

    /// What `other` calls the file of a workbook, and the formulas that parts of `workbook` which
    /// the model does not know have for some of its sheets.
    fn link_between(
        &self,
        workbook: WorkbookHandle,
        other: WorkbookHandle,
        is_reader: impl Fn(SheetId) -> bool,
    ) -> OmResult<(String, Vec<String>)> {
        let target = self.place_of(workbook)?.target_from(&self.place_of(other)?);
        let formulas = self
            .runtime_workbook(workbook)?
            .loaded
            .preserved_formulas()?;
        let formulas = formulas.into_iter();
        let formulas = formulas.filter(|(sheet, _)| sheet.is_none_or(&is_reader));
        Ok((target, formulas.map(|(_, formula)| formula).collect()))
    }

    /// Copies sheets together into a new workbook that has nothing else.
    pub(super) fn copy_sheets_to_new_workbook(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &[SheetId],
    ) -> OmResult<(WorkbookHandle, Vec<SheetId>)> {
        let snapshot = self.begin_runtime_workbook_mutation(workbook)?;
        let result = self.new_workbook_with_copies(workbook, sheets);
        if result.is_err() {
            self.rollback_runtime_workbook_mutation(snapshot);
        }
        result
    }

    fn new_workbook_with_copies(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &[SheetId],
    ) -> OmResult<(WorkbookHandle, Vec<SheetId>)> {
        let bytes = self.runtime_workbook(workbook)?.loaded.empty_workbook()?;
        let new_workbook = self.create_detached_workbook(OpenWorkbookSpec {
            bytes,
            format_hint: Some(FileFormat::Xlsx),
            profile: ExcelProfile::Excel365,
            read_only: false,
        })?;
        let first = self
            .runtime_workbook(new_workbook)?
            .loaded
            .state
            .worksheets()[0]
            .id;
        // Excel iterates in all open workbooks or in none.
        let iteration = self.workbook_iteration(workbook)?;
        self.set_workbook_iteration(new_workbook, iteration)?;
        let copied = self.copy_sheets(workbook, sheets, new_workbook, 1)?;
        let state = &mut self.runtime_workbook_mut(new_workbook)?.loaded.state;
        let is_visible = |sheet: &WorksheetModel| {
            sheet.id != first && sheet.visibility == SheetVisibility::Visible
        };
        if !state.worksheets().iter().any(is_visible)
            && let Some(&sheet) = copied.first()
        {
            // A workbook has a sheet that can be seen.
            state.set_worksheet_visibility(sheet, SheetVisibility::Visible)?;
        }
        self.delete_worksheet(new_workbook, first, false)?;
        if let Some(&first) = copied.first() {
            self.show_sheet(new_workbook, first)?;
        }
        Ok((new_workbook, copied))
    }

    /// Moves sheets together to a place in their workbook or in another one, or into a new one.
    pub(super) fn move_sheets(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &[SheetId],
        target: Option<(WorkbookHandle, usize)>,
        operation: &str,
    ) -> OmResult<()> {
        let runtime = self.runtime_workbook(workbook)?;
        if runtime.read_only {
            return Err(OmError::invalid_state("cannot modify a read-only workbook"));
        }
        match target {
            Some((target, index)) if target == workbook => {
                self.move_sheets_within(workbook, sheets, index)
            }
            _ => {
                Self::ensure_pivot_sheet_lifecycle_supported(runtime, operation)?;
                if let Some((target, _)) = target {
                    let target = self.runtime_workbook(target)?;
                    Self::ensure_pivot_sheet_lifecycle_supported(target, operation)?;
                }
                self.move_sheets_out(workbook, sheets, target)
            }
        }
    }

    fn move_sheets_within(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &[SheetId],
        index: usize,
    ) -> OmResult<()> {
        let loaded = &mut self.runtime_workbook_mut(workbook)?.loaded;
        let old_order = loaded.state.worksheets().to_vec();
        let is_moved = |sheet: &WorksheetModel| sheets.contains(&sheet.id);
        let before = old_order.iter().take(index);
        let index = before.filter(|sheet| !is_moved(sheet)).count();
        let (moved, mut order) = old_order.iter().cloned().partition::<Vec<_>, _>(is_moved);
        order.splice(index..index, moved);
        if order != old_order {
            let ids = order.iter().map(|sheet| sheet.id).collect::<Vec<_>>();
            loaded.state.validate_worksheet_reorder(&ids)?;
            let part_uri = workbook_part_name_of(loaded);
            let workbook_part = loaded
                .package
                .part(&part_uri)
                .ok_or_else(|| OmError::invalid_state("the package has no workbook"))?;
            let xml = reorder_workbook_sheet_entries(&workbook_part.bytes, &order)?;
            loaded.package.replace_part_bytes(&part_uri, xml)?;
            loaded.state.reorder_worksheets(&ids)?;
            self.runtime_workbook_mut(workbook)?.mark_semantic_dirty();
            self.find_state = None;
            self.cut_copy_mode = None;
            self.clipboard = None;
        }
        Ok(())
    }

    /// Moves sheets together into another workbook, the first of them to a place there, or into
    /// a new one. What the workbook says about them refers to the other workbook then. One that
    /// has no other sheets is closed.
    fn move_sheets_out(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &[SheetId],
        target: Option<(WorkbookHandle, usize)>,
    ) -> OmResult<()> {
        let runtime = self.runtime_workbook(workbook)?;
        let others_stay = runtime.loaded.state.worksheets().len() > sheets.len();
        if others_stay {
            self.ensure_sheet_block_can_be_deleted_from_workbook(workbook, sheets)?;
        }
        let target_snapshot = match target {
            Some((target, _)) => Some(self.begin_runtime_workbook_mutation(target)?),
            None => None,
        };
        let snapshot = self.begin_runtime_workbook_mutation(workbook)?;
        let result = (|| {
            let (target, moved) = match target {
                Some((target, index)) => {
                    let moved = self.copy_sheets(workbook, sheets, target, index)?;
                    (target, moved)
                }
                None => self.copy_sheets_to_new_workbook(workbook, sheets)?,
            };
            if others_stay {
                self.leave_moved_sheets(workbook, sheets, target, &moved)?;
                for &sheet in sheets {
                    self.delete_worksheet(workbook, sheet, false)?;
                }
            } else {
                self.close_workbook(workbook)?;
            }
            if let Some(&first) = moved.first() {
                self.show_sheet(target, first)?;
            }
            Ok(())
        })();
        if result.is_err() {
            self.rollback_runtime_workbook_mutation(snapshot);
            if let Some(snapshot) = target_snapshot {
                self.rollback_runtime_workbook_mutation(snapshot);
            }
        }
        result
    }

    /// Makes what a workbook says about sheets refer to where they are now.
    fn leave_moved_sheets(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &[SheetId],
        target: WorkbookHandle,
        moved: &[SheetId],
    ) -> OmResult<()> {
        let is_reader = |sheet| !sheets.contains(&sheet);
        let formulas = self.link_between(workbook, target, is_reader)?.1;
        let (place, target_place) = (self.place_of(workbook)?, self.place_of(target)?);
        let target_state = self.runtime_workbook(target)?.loaded.state.clone();
        let pairs = sheets.iter().copied().zip(moved.iter().copied());
        let pairs = pairs.collect::<Vec<_>>();
        let loaded = &mut self.runtime_workbook_mut(workbook)?.loaded;
        let number = loaded.number_for_link(&target_place, &place)?;
        let link = BookLink {
            target: &target_place.target_from(&place),
            other_formulas: &formulas,
        };
        let known = loaded
            .state
            .follow_moved_worksheets(&pairs, &target_state, number, link)?;
        if let Some(known) = known {
            loaded.link_book(&target_place, &place, &known)?;
            self.invalidate_workbook_calc_chain(workbook)?;
        }
        Ok(())
    }
}
