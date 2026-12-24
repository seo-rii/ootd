use super::calc::dependencies::Dependencies;
use super::calc::{
    CalcContext, ChangedFormulas, FormulaEvalError, PROVIDER_FUNCTION_NAMES,
    VOLATILE_FUNCTION_NAMES, formula_calls_any,
};
use super::calculation_memory::{CalculationFindings, CalculationInputs, CalculationMemory};
use super::{
    EXCEL_MAX_COLUMN_INDEX, EXCEL_MAX_ROW_INDEX, ExcelRuntime, FormulaArrayResult,
    FormulaEvaluator, RuntimeCalculationSnapshot, WorkbookCalculationState, WorkbookIteration,
};
use excel_model::{FormulaGroupKind, WorksheetData};
use office_common::{CellError, CellValue, ObjectHandle, OmResult, Rect, SheetId, WorkbookHandle};
use std::collections::BTreeSet;
use std::sync::Arc;

/// Which formulas a calculation of a workbook is about.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum CalculationScope {
    /// Those that a change since the last calculation concerns.
    Changed,
    All,
}

/// Whether an iterative pass changed no formula result by more than `max_change`. A change of type
/// (for example, a number becoming an error) always counts as unconverged.
fn formula_values_converged(
    before: &std::collections::BTreeMap<(SheetId, u32, u32), CellValue>,
    after: &std::collections::BTreeMap<(SheetId, u32, u32), CellValue>,
    max_change: f64,
) -> bool {
    before.len() == after.len()
        && after
            .iter()
            .all(|(key, value)| match (before.get(key), value) {
                (Some(CellValue::Number(previous)), CellValue::Number(current)) => {
                    (current - previous).abs() <= max_change
                }
                (Some(previous), current) => previous == current,
                (None, _) => false,
            })
}

/// The value a fixed-size legacy (CSE) array shows at an offset of its range: a one-row or
/// one-column result repeats across the range, and positions beyond the result are `#N/A`.
fn legacy_array_cell_value(result: &FormulaArrayResult, row: usize, col: usize) -> CellValue {
    let row = if result.rows == 1 { 0 } else { row };
    let col = if result.cols == 1 { 0 } else { col };
    if row >= result.rows || col >= result.cols {
        return CellValue::Error(CellError::NA);
    }
    result.values[row * result.cols + col].clone()
}

/// Whether the cells from an anchor on already show the whole result of its formula.
fn spill_shows(worksheet: &WorksheetData, anchor: (u32, u32), result: &FormulaArrayResult) -> bool {
    worksheet.spill_ranges.get(&anchor).is_some_and(|rect| {
        (rect.height() as usize, rect.width() as usize) == (result.rows, result.cols)
            && result.values.iter().enumerate().all(|(index, value)| {
                let row = anchor.0 + (index / result.cols) as u32;
                let col = anchor.1 + (index % result.cols) as u32;
                worksheet
                    .cells
                    .get(&(row, col))
                    .is_some_and(|cell| cell.value == *value)
            })
    })
}

/// Writes the result of an array formula from its anchor on, or `#SPILL!` into the anchor where
/// it does not fit.
fn write_spill(
    worksheet: &mut WorksheetData,
    anchor: (u32, u32),
    result: FormulaArrayResult,
) -> OmResult<()> {
    let (row, col) = anchor;
    worksheet.clear_owned_spill(anchor)?;
    worksheet.dirty = true;
    worksheet.dirty_cells.insert(anchor);
    let last = |first: u32, count: usize, limit: u32| {
        let last = first
            .checked_add(u32::try_from(count).ok()?)?
            .checked_sub(1)?;
        (last <= limit).then_some(last)
    };
    let rect = last(row, result.rows, EXCEL_MAX_ROW_INDEX)
        .zip(last(col, result.cols, EXCEL_MAX_COLUMN_INDEX))
        .map(|(row_last, col_last)| Rect {
            row_first: row,
            row_last,
            col_first: col,
            col_last,
        })
        .filter(|rect| {
            !(row..=rect.row_last).any(|target_row| {
                (col..=rect.col_last).any(|target_col| {
                    let key = (target_row, target_col);
                    key != anchor
                        && worksheet.cells.get(&key).is_some_and(|cell| {
                            cell.formula.is_some() || !matches!(cell.value, CellValue::Blank)
                        })
                })
            })
        });
    let Some(rect) = rect else {
        if let Some(cell) = worksheet.cells.get_mut(&anchor) {
            cell.value = CellValue::Error(CellError::Spill);
        }
        return Ok(());
    };
    for (index, value) in result.values.into_iter().enumerate() {
        let key = (
            row + (index / result.cols) as u32,
            col + (index % result.cols) as u32,
        );
        if key == anchor {
            if let Some(cell) = worksheet.cells.get_mut(&key) {
                cell.value = value;
            }
            continue;
        }
        if let Some(cell) = worksheet.cells.get_mut(&key) {
            cell.value = value;
            cell.formula = None;
        } else {
            let style_id = worksheet.inherited_style(key);
            worksheet.cells.insert(
                key,
                excel_model::CellData {
                    value,
                    formula: None,
                    style_id,
                },
            );
        }
        worksheet.spill_owners.insert(key, anchor);
        worksheet.dirty_cells.insert(key);
    }
    worksheet.spill_ranges.insert(anchor, rect);
    Ok(())
}

/// What a pass over the formulas of one or more sheets did to array formulas, whose results are
/// written only after the arrays of a sheet are calculated.
#[derive(Clone, Copy, Debug, Default)]
struct ArrayOutcome {
    formulas: usize,
    arrays: usize,
    changed: bool,
    /// Whether formulas were calculated with the results of arrays from before the pass.
    outdated: bool,
}

impl ArrayOutcome {
    /// Adds the outcome of the sheet calculated next. A changed array was too late for the other
    /// arrays of its sheet and for all formulas of the sheets before it.
    fn add(&mut self, sheet: Self) {
        self.outdated |= sheet.changed && (self.formulas > 0 || sheet.arrays > 1);
        self.formulas += sheet.formulas;
        self.arrays += sheet.arrays;
        self.changed |= sheet.changed;
    }

    /// Whether another pass would change nothing. Each pass settles at least one more array of a
    /// chain of them, so more passes than arrays mean that they depend on each other in a circle.
    fn is_settled(&self, passes: u32) -> bool {
        const MAX_PASSES: u32 = 100;
        !self.outdated || passes as usize > self.arrays || passes >= MAX_PASSES
    }
}

/// A one-based formula-cell address within a runtime workbook.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
pub struct CalculationCell {
    pub sheet_id: SheetId,
    pub row: u32,
    pub column: u32,
}

/// A formula cell that completed evaluation with an Excel error value.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct CalculationCellError {
    pub cell: CalculationCell,
    pub error: CellError,
}

/// Outcomes from one workbook calculation pass.
///
/// `volatile` is an annotation and can overlap `evaluated` or `errors`. Unsupported and external
/// formulas retain their existing cached values; circular formulas remain mapped to `#CALC!`.
/// All three unresolved categories make the report incomplete.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct CalculationReport {
    pub evaluated: Vec<CalculationCell>,
    pub unsupported: Vec<CalculationCell>,
    pub external: Vec<CalculationCell>,
    pub circular: Vec<CalculationCell>,
    pub volatile: Vec<CalculationCell>,
    pub errors: Vec<CalculationCellError>,
}

impl CalculationReport {
    /// Returns whether every formula was evaluated without unresolved dependencies or semantics.
    pub fn is_complete(&self) -> bool {
        self.unsupported.is_empty() && self.external.is_empty() && self.circular.is_empty()
    }
}

impl ExcelRuntime {
    /// Notes which state the results of the workbook have, for as long as it stays as it is.
    pub(super) fn record_calculation_snapshot(
        &mut self,
        workbook: WorkbookHandle,
        state: WorkbookCalculationState,
    ) -> OmResult<()> {
        let runtime = self.runtime_workbook_mut(workbook)?;
        let inputs = Some(Arc::new(CalculationInputs::of(&runtime.loaded.state)));
        runtime.calculation_snapshot = Some(RuntimeCalculationSnapshot { inputs, state });
        Ok(())
    }

    pub(super) fn calculate_all_open_workbooks(&mut self, scope: CalculationScope) -> OmResult<()> {
        let workbooks = self
            .workbooks
            .keys()
            .copied()
            .map(|handle| WorkbookHandle(ObjectHandle(handle)))
            .collect::<Vec<_>>();
        for workbook in workbooks {
            self.calculate_workbook_formulas(workbook, scope)?;
        }
        Ok(())
    }

    /// Calculates one workbook and returns address-level outcomes for every formula in scope.
    /// Formulas keep their results when nothing that they read has changed since the last
    /// calculation.
    pub fn calculate_workbook_with_report(
        &mut self,
        workbook: WorkbookHandle,
    ) -> OmResult<CalculationReport> {
        self.calculate_workbook_formulas(workbook, CalculationScope::Changed)?;
        let runtime = self.runtime_workbook(workbook)?;
        let memory = runtime.calculation_memory.as_ref();
        Ok(memory
            .map(|memory| memory.report(&runtime.loaded.state))
            .unwrap_or_default())
    }

    pub(super) fn calculate_workbook_formulas(
        &mut self,
        workbook: WorkbookHandle,
        scope: CalculationScope,
    ) -> OmResult<()> {
        let known = self
            .runtime_workbook_mut(workbook)?
            .calculation_memory
            .take();
        let runtime = self.runtime_workbook(workbook)?;
        let iteration = runtime.loaded.calculation_properties.iteration();
        let locale = self.calc_context(workbook)?.locale();
        let continues = scope == CalculationScope::Changed && !iteration.enabled;
        let mut known = known.filter(|_| continues).map(Arc::unwrap_or_clone);
        let changes = known
            .as_mut()
            .and_then(|memory| memory.changed_formulas(&runtime.loaded.state, locale));
        let mut memory = None;
        if let (Some(mut known), Some(changes)) = (known, changes)
            && self.calculate_changed_formulas(workbook, &mut known, changes)?
        {
            #[cfg(test)]
            self.check_changed_formulas(workbook, &known)?;
            memory = Some(known);
        }
        let memory = match memory {
            Some(memory) => memory,
            None => {
                let context = self
                    .calc_context(workbook)?
                    .with_iteration(iteration.enabled)
                    .with_dependencies(Dependencies::default());
                let mut findings = self.calculate_in_passes(workbook, &context, iteration)?;
                (findings.dependencies, _) = context.into_parts();
                let state = &self.runtime_workbook(workbook)?.loaded.state;
                CalculationMemory::new(state, locale, findings)
            }
        };
        let runtime = self.runtime_workbook_mut(workbook)?;
        runtime.calculation_snapshot = Some(RuntimeCalculationSnapshot {
            inputs: Some(Arc::clone(&memory.inputs)),
            state: if memory.is_complete() {
                WorkbookCalculationState::FullyCalculated
            } else {
                WorkbookCalculationState::PartiallyCalculated
            },
        });
        runtime.calculation_memory = Some(Arc::new(memory));
        Ok(())
    }

    /// Calculates the formulas that a change concerns. Returns `false` when it concerns others as
    /// well, because an array formula now has more or fewer values.
    fn calculate_changed_formulas(
        &mut self,
        workbook: WorkbookHandle,
        memory: &mut CalculationMemory,
        changes: ChangedFormulas,
    ) -> OmResult<bool> {
        let array_ranges = |runtime: &Self| -> OmResult<Vec<_>> {
            let state = &runtime.runtime_workbook(workbook)?.loaded.state;
            let sheets = state.worksheet_data().iter();
            let sheets = sheets.filter(|(_, data)| !data.spill_ranges.is_empty());
            Ok(sheets
                .map(|(sheet_id, data)| (*sheet_id, data.spill_ranges.clone()))
                .collect())
        };
        let ranges = array_ranges(self)?;
        let iteration = WorkbookIteration::default();
        let context = self
            .calc_context(workbook)?
            .with_dependencies(memory.take_dependencies())
            .with_changes(Some(changes));
        let mut findings = self.calculate_in_passes(workbook, &context, iteration)?;
        if array_ranges(self)? != ranges {
            return Ok(false);
        }
        let changes;
        (findings.dependencies, changes) = context.into_parts();
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        memory.update(state, &changes.unwrap_or_default().formulas, findings);
        Ok(true)
    }

    /// Checks that the workbook has the results that a calculation of all formulas gives. Those
    /// that depend on the time or on random numbers cannot be compared.
    #[cfg(test)]
    fn check_changed_formulas(
        &mut self,
        workbook: WorkbookHandle,
        memory: &CalculationMemory,
    ) -> OmResult<()> {
        let random_state = self.random_state.load(std::sync::atomic::Ordering::Relaxed);
        let kept = self.runtime_workbook(workbook)?.clone();
        let context = self
            .calc_context(workbook)?
            .with_dependencies(Dependencies::default());
        let mut findings =
            self.calculate_in_passes(workbook, &context, WorkbookIteration::default())?;
        let locale = context.locale();
        (findings.dependencies, _) = context.into_parts();
        let all = std::mem::replace(self.runtime_workbook_mut(workbook)?, kept);
        self.random_state
            .store(random_state, std::sync::atomic::Ordering::Relaxed);
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        let all_memory = CalculationMemory::new(&all.loaded.state, locale, findings);
        memory.assert_same_results(state, &all_memory, &all.loaded.state);
        Ok(())
    }

    /// Calculates the formulas that a context is about, again and again until arrays and circles
    /// have settled.
    fn calculate_in_passes(
        &mut self,
        workbook: WorkbookHandle,
        context: &CalcContext,
        iteration: WorkbookIteration,
    ) -> OmResult<CalculationFindings> {
        let sheet_ids = self
            .runtime_workbook(workbook)?
            .loaded
            .state
            .worksheets()
            .iter()
            .map(|worksheet| worksheet.id)
            .collect::<Vec<_>>();
        let first_random_state = context.random_state();
        let mut pass = 0;
        loop {
            pass += 1;
            context.set_random_state(first_random_state);
            let before = iteration
                .enabled
                .then(|| self.formula_cell_values(workbook, &sheet_ids))
                .transpose()?;
            let mut findings = CalculationFindings::default();
            let mut arrays = ArrayOutcome::default();
            for &sheet_id in &sheet_ids {
                let sheet_arrays = self.calculate_sheet_formulas_in_context(
                    workbook,
                    sheet_id,
                    None,
                    context,
                    &mut findings,
                );
                self.commit_calc_context(context);
                arrays.add(sheet_arrays?);
            }
            context.forget_cell_results();
            let Some(before) = before else {
                if arrays.is_settled(pass) {
                    return Ok(findings);
                }
                continue;
            };
            let after = self.formula_cell_values(workbook, &sheet_ids)?;
            if pass >= iteration.max_iterations
                || formula_values_converged(&before, &after, iteration.max_change)
            {
                return Ok(findings);
            }
        }
    }

    /// Calculates the formulas of a worksheet, or of a part of it.
    pub(super) fn calculate_sheet_formulas(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        scope: Option<Rect>,
    ) -> OmResult<()> {
        let context = self.calc_context(workbook)?;
        let first_random_state = context.random_state();
        let mut pass = 0;
        loop {
            pass += 1;
            context.set_random_state(first_random_state);
            let mut findings = CalculationFindings::default();
            let sheet_arrays = self.calculate_sheet_formulas_in_context(
                workbook,
                sheet_id,
                scope,
                &context,
                &mut findings,
            );
            self.commit_calc_context(&context);
            let mut arrays = ArrayOutcome::default();
            arrays.add(sheet_arrays?);
            if arrays.is_settled(pass) {
                return Ok(());
            }
            context.forget_cell_results();
        }
    }

    /// The cached value of every formula cell, compared between iterative calculation passes.
    fn formula_cell_values(
        &self,
        workbook: WorkbookHandle,
        sheet_ids: &[SheetId],
    ) -> OmResult<std::collections::BTreeMap<(SheetId, u32, u32), CellValue>> {
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        let mut values = std::collections::BTreeMap::new();
        for &sheet_id in sheet_ids {
            for (&(row, col), cell) in &state.worksheet_data_for_sheet(sheet_id)?.cells {
                if cell.formula.is_some() {
                    values.insert((sheet_id, row, col), cell.value.clone());
                }
            }
        }
        Ok(values)
    }

    /// Opens one calculation cycle: a single clock reading in the workbook date system plus the
    /// current session random stream.
    pub(super) fn calc_context(&self, workbook: WorkbookHandle) -> OmResult<CalcContext> {
        let runtime_workbook = self.runtime_workbook(workbook)?;
        let date1904 = runtime_workbook.loaded.state.model().date1904;
        let context = CalcContext::new(
            &self.environment,
            date1904,
            self.random_state.load(std::sync::atomic::Ordering::Relaxed),
        )
        .with_workbook_path(runtime_workbook.source_path.clone());
        let separator = |text: &str| text.chars().next();
        Ok(
            match (
                self.use_system_separators,
                separator(&self.decimal_separator),
                separator(&self.thousands_separator),
            ) {
                (false, Some(decimal), Some(group)) => context.with_separators(decimal, group),
                _ => context,
            },
        )
    }

    /// Carries the random draws of a finished cycle forward to the next one.
    pub(super) fn commit_calc_context(&self, context: &CalcContext) {
        self.random_state
            .store(context.random_state(), std::sync::atomic::Ordering::Relaxed);
    }

    fn calculate_sheet_formulas_in_context(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        scope: Option<Rect>,
        context: &CalcContext,
        findings: &mut CalculationFindings,
    ) -> OmResult<ArrayOutcome> {
        let runtime = self.runtime_workbook(workbook)?;
        let state = &runtime.loaded.state;
        let worksheet = state.worksheet_data_for_sheet(sheet_id)?;
        let formula_cells = match context.changes() {
            Some(changes) => changes.cells.get(&sheet_id).cloned().unwrap_or_default(),
            None => worksheet
                .cells
                .iter()
                .filter(|(_, cell)| cell.formula.is_some())
                .map(|(key, _)| *key)
                .filter(|(row, col)| scope.is_none_or(|rect| rect.contains(*row, *col)))
                .collect::<Vec<_>>(),
        };
        if formula_cells.is_empty() {
            return Ok(Default::default());
        }

        let formula_has_external_workbook_reference = |formula: &str| {
            let bytes = formula.as_bytes();
            let mut index = 0usize;
            let mut in_string = false;
            let mut saw_open_bracket = false;
            let mut saw_closed_bracket = false;
            while index < bytes.len() {
                let byte = bytes[index];
                if byte == b'"' {
                    if in_string && bytes.get(index + 1) == Some(&b'"') {
                        index += 2;
                        continue;
                    }
                    in_string = !in_string;
                    index += 1;
                    continue;
                }
                if in_string {
                    index += 1;
                    continue;
                }
                match byte {
                    b'[' => {
                        saw_open_bracket = true;
                        saw_closed_bracket = false;
                    }
                    b']' if saw_open_bracket => saw_closed_bracket = true,
                    b'!' if saw_closed_bracket => return true,
                    b'+' | b'-' | b'*' | b'/' | b'^' | b'&' | b'=' | b'<' | b'>' | b',' | b';'
                    | b'(' | b')' => {
                        saw_open_bracket = false;
                        saw_closed_bracket = false;
                    }
                    _ => {}
                }
                index += 1;
            }
            false
        };
        let CalculationFindings {
            report, failures, ..
        } = findings;
        let mut formula_cache_changed = false;
        let mut dynamic_updates = Vec::<((u32, u32), FormulaArrayResult)>::new();
        let mut legacy_array_updates = Vec::<(Rect, FormulaArrayResult)>::new();
        let mut scalar_formula_cells = Vec::new();
        let mut external_cells = BTreeSet::new();
        let mut arrays = ArrayOutcome {
            formulas: formula_cells.len(),
            ..ArrayOutcome::default()
        };
        for (row, col) in formula_cells {
            let cell = worksheet.cells.get(&(row, col));
            let Some(formula) = cell.and_then(|cell| cell.formula.as_ref()) else {
                continue;
            };
            let formula = formula.text.as_str();
            let is_dynamic = worksheet.dynamic_array_formulas.contains(&(row, col));
            let legacy_array_range = worksheet
                .formula_groups
                .get(&(row, col))
                .filter(|group| group.kind == FormulaGroupKind::LegacyArray)
                .map(|group| group.range);
            let calculation_cell = CalculationCell {
                sheet_id,
                row,
                column: col,
            };
            if formula_calls_any(formula, &VOLATILE_FUNCTION_NAMES) {
                report.volatile.push(calculation_cell);
            }
            // External references read the link caches. A formula they leave unresolved, and one
            // that calls a provider such as a cube, keeps its cached value and is reported as
            // external rather than unsupported.
            if formula_has_external_workbook_reference(formula)
                || formula_calls_any(formula, &PROVIDER_FUNCTION_NAMES)
            {
                external_cells.insert((row, col));
            }
            arrays.arrays += usize::from(is_dynamic || legacy_array_range.is_some());
            if let Some(range) = legacy_array_range {
                let mut evaluator = FormulaEvaluator::new(state, context).with_pivots(runtime);
                let result = match evaluator
                    .evaluate_dynamic_array_formula_cell_result(sheet_id, row, col)
                {
                    Ok(result) => {
                        if let Some(CellValue::Error(error)) = result.values.first() {
                            report.errors.push(CalculationCellError {
                                cell: calculation_cell,
                                error: error.clone(),
                            });
                        } else {
                            report.evaluated.push(calculation_cell);
                        }
                        result
                    }
                    Err(FormulaEvalError::Unsupported) => {
                        if external_cells.contains(&(row, col)) {
                            report.external.push(calculation_cell);
                        } else {
                            report.unsupported.push(calculation_cell);
                        }
                        continue;
                    }
                    Err(FormulaEvalError::Circular) => {
                        report.circular.push(calculation_cell);
                        FormulaArrayResult::single(CellValue::Error(CellError::Calc))
                    }
                    Err(error) => {
                        let Some(CellValue::Error(cell_error)) = error.into_cell_value() else {
                            continue;
                        };
                        report.errors.push(CalculationCellError {
                            cell: calculation_cell,
                            error: cell_error.clone(),
                        });
                        FormulaArrayResult::single(CellValue::Error(cell_error))
                    }
                };
                legacy_array_updates.push((range, result));
            } else if is_dynamic {
                let mut evaluator = FormulaEvaluator::new(state, context).with_pivots(runtime);
                match evaluator.evaluate_dynamic_array_formula_cell_result(sheet_id, row, col) {
                    Ok(result) => {
                        if let Some(CellValue::Error(error)) = result.values.first() {
                            report.errors.push(CalculationCellError {
                                cell: calculation_cell,
                                error: error.clone(),
                            });
                        } else {
                            report.evaluated.push(calculation_cell);
                        }
                        dynamic_updates.push(((row, col), result));
                    }
                    Err(FormulaEvalError::Unsupported) => {
                        if external_cells.contains(&(row, col)) {
                            report.external.push(calculation_cell);
                        } else {
                            report.unsupported.push(calculation_cell);
                        }
                    }
                    Err(FormulaEvalError::Circular) => {
                        report.circular.push(calculation_cell);
                        dynamic_updates.push((
                            (row, col),
                            FormulaArrayResult {
                                rows: 1,
                                cols: 1,
                                values: vec![CellValue::Error(CellError::Calc)],
                            },
                        ));
                    }
                    Err(error) => {
                        if let Some(CellValue::Error(cell_error)) = error.into_cell_value() {
                            report.errors.push(CalculationCellError {
                                cell: calculation_cell,
                                error: cell_error.clone(),
                            });
                            dynamic_updates.push((
                                (row, col),
                                FormulaArrayResult {
                                    rows: 1,
                                    cols: 1,
                                    values: vec![CellValue::Error(cell_error)],
                                },
                            ));
                        }
                    }
                }
            } else {
                scalar_formula_cells.push((row, col));
            }
        }

        if !dynamic_updates.is_empty() {
            let worksheet = self
                .runtime_workbook_mut(workbook)?
                .loaded
                .state
                .worksheet_data_for_sheet_mut(sheet_id)?;
            for (anchor, result) in dynamic_updates {
                if spill_shows(worksheet, anchor, &result) {
                    continue;
                }
                let before = worksheet.spill_ranges.get(&anchor).copied();
                let spills = result.values.len() > 1;
                write_spill(worksheet, anchor, result)?;
                formula_cache_changed = true;
                // Formulas that read a single result calculate it themselves.
                let after = worksheet.spill_ranges.get(&anchor).copied();
                arrays.changed |= before != after || (spills && after.is_some());
            }
            context.forget_cell_results();
        }

        if !legacy_array_updates.is_empty() {
            let worksheet = self
                .runtime_workbook_mut(workbook)?
                .loaded
                .state
                .worksheet_data_for_sheet_mut(sheet_id)?;
            for (range, result) in legacy_array_updates {
                for target_row in range.row_first..=range.row_last {
                    for target_col in range.col_first..=range.col_last {
                        let value = legacy_array_cell_value(
                            &result,
                            (target_row - range.row_first) as usize,
                            (target_col - range.col_first) as usize,
                        );
                        let key = (target_row, target_col);
                        let cell = worksheet.cells.entry(key).or_insert(excel_model::CellData {
                            value: CellValue::Blank,
                            formula: None,
                            style_id: None,
                        });
                        if cell.value != value {
                            cell.value = value;
                            worksheet.dirty_cells.insert(key);
                            worksheet.dirty = true;
                            formula_cache_changed = true;
                            arrays.changed = true;
                        }
                    }
                }
            }
            context.forget_cell_results();
        }

        if !scalar_formula_cells.is_empty() {
            let runtime = self.runtime_workbook(workbook)?;
            let state = &runtime.loaded.state;
            let mut scalar_updates = Vec::with_capacity(scalar_formula_cells.len());
            for (row, col) in scalar_formula_cells {
                let calculation_cell = CalculationCell {
                    sheet_id,
                    row,
                    column: col,
                };
                let mut evaluator = FormulaEvaluator::new(state, context).with_pivots(runtime);
                let result = evaluator.evaluate_formula_cell_result(sheet_id, row, col);
                if let Err(error) = &result {
                    failures.insert((sheet_id, row, col), *error);
                }
                match result {
                    Ok(CellValue::Error(error)) => {
                        report.errors.push(CalculationCellError {
                            cell: calculation_cell,
                            error: error.clone(),
                        });
                        scalar_updates.push(((row, col), CellValue::Error(error)));
                    }
                    Ok(value) => {
                        report.evaluated.push(calculation_cell);
                        scalar_updates.push(((row, col), value));
                    }
                    Err(FormulaEvalError::Unsupported) => {
                        if external_cells.contains(&(row, col)) {
                            report.external.push(calculation_cell);
                        } else {
                            report.unsupported.push(calculation_cell);
                        }
                    }
                    Err(FormulaEvalError::Circular) => {
                        report.circular.push(calculation_cell);
                        scalar_updates.push(((row, col), CellValue::Error(CellError::Calc)));
                    }
                    Err(error) => {
                        if let Some(CellValue::Error(cell_error)) = error.into_cell_value() {
                            report.errors.push(CalculationCellError {
                                cell: calculation_cell,
                                error: cell_error.clone(),
                            });
                            scalar_updates.push(((row, col), CellValue::Error(cell_error)));
                        }
                    }
                }
            }
            let worksheet = self
                .runtime_workbook_mut(workbook)?
                .loaded
                .state
                .worksheet_data_for_sheet_mut(sheet_id)?;
            for ((row, col), value) in scalar_updates {
                let coordinates = (row, col);
                let shows = worksheet.cells.get(&coordinates).map(|cell| &cell.value);
                if shows == Some(&value) {
                    continue;
                }
                if let Some(cell) = worksheet.cells.get_mut(&coordinates) {
                    cell.value = value;
                    worksheet.dirty_cells.insert(coordinates);
                    worksheet.dirty = true;
                    formula_cache_changed = true;
                }
            }
        }
        if formula_cache_changed {
            self.runtime_workbook_mut(workbook)?.formula_cache_dirty = true;
        }
        Ok(arrays)
    }
}
