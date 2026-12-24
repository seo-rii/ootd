//! The per-cycle calculation context: clock reading, date system, random stream, and memoized
//! formula results.

use super::dependencies::{CellRows, Dependencies, FormulaKey, FormulaReads};
use super::*;
use crate::pivots::PivotReport;
use excel_model::WorksheetData;
use std::collections::HashSet;

/// The 1900-system serial of the system clock in UTC, used by tests that bracket `NOW()` under the
/// default environment.
#[cfg(test)]
pub(crate) fn formula_current_excel_serial() -> Result<f64, FormulaEvalError> {
    let elapsed = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map_err(|_| FormulaEvalError::Num)?;
    Ok(25_569.0 + elapsed.as_secs_f64() / 86_400.0)
}

/// The deterministic inputs of one calculation cycle: a single clock reading projected into the
/// workbook date system, and the session random stream, which advances only through this context.
pub(crate) struct CalcContext {
    now_serial: Option<f64>,
    date_system: DateSystem,
    random_state: std::cell::Cell<u64>,
    cell_results: std::cell::RefCell<CalcCellResults>,
    iterative: bool,
    locale: RuntimeLocale,
    tables: std::cell::OnceCell<TableIndex>,
    ranges: std::cell::RefCell<range_values::RangeCache>,
    formula_cells: std::cell::RefCell<HashMap<SheetId, Rc<FormulaCellIndex>>>,
    /// Areas whose formula cells all have results.
    settled_areas: std::cell::RefCell<HashSet<(SheetId, Rect)>>,
    layouts: std::cell::RefCell<HashMap<SheetId, Rc<excel_xlsx::WorksheetLayout>>>,
    workbook_path: Option<std::path::PathBuf>,
    pivot_reports: std::cell::RefCell<HashMap<(SheetId, u32, u32), PivotReportResult>>,
    /// What the formulas read, for a calculation that others follow.
    reads: std::cell::RefCell<Option<ReadLog>>,
    changes: Option<ChangedFormulas>,
}

/// What formulas read while they are calculated.
#[derive(Debug, Default)]
struct ReadLog {
    /// The formulas that have begun. Each one waits for the next.
    begun: Vec<FormulaReads>,
    /// Emptied ones for the next formulas.
    spare: Vec<FormulaReads>,
    dependencies: Dependencies,
}

/// The formulas that a calculation is about, when the others keep the results that they have.
#[derive(Debug, Default)]
pub(crate) struct ChangedFormulas {
    pub(crate) formulas: CellRows,
    /// Those of each worksheet row by row.
    pub(crate) cells: HashMap<SheetId, Vec<(u32, u32)>>,
    /// The formulas without a value of their own. What other formulas read from them is not what
    /// their cells show.
    pub(crate) failures: Arc<HashMap<FormulaKey, FormulaEvalError>>,
}

type PivotReportResult = Result<Option<PivotReport>, FormulaEvalError>;

pub(super) type CalcCellResults = HashMap<(SheetId, u32, u32), CalcCellResult>;
pub(super) type CalcCellResult = Result<CellValue, FormulaEvalError>;

/// The formula cells of a worksheet by column, with ascending rows.
#[derive(Default)]
pub(super) struct FormulaCellIndex(std::collections::BTreeMap<u32, Vec<u32>>);

impl FormulaCellIndex {
    fn new(cells: impl IntoIterator<Item = (u32, u32)>) -> Self {
        let mut columns = std::collections::BTreeMap::<u32, Vec<u32>>::new();
        for (row, column) in cells {
            columns.entry(column).or_default().push(row);
        }
        Self(columns)
    }

    fn of(worksheet: &WorksheetData) -> Self {
        let formulas = worksheet.cells.iter();
        let formulas = formulas.filter(|(_, cell)| cell.formula.is_some());
        Self::new(formulas.map(|(key, _)| *key))
    }

    /// The formula cells of a rectangle, row by row.
    pub(super) fn cells_in(&self, rect: Rect) -> Vec<(u32, u32)> {
        let mut cells = Vec::new();
        for (&column, rows) in self.0.range(rect.col_first..=rect.col_last) {
            let first = rows.partition_point(|&row| row < rect.row_first);
            let last = rows.partition_point(|&row| row <= rect.row_last);
            cells.extend(rows[first..last].iter().map(|&row| (row, column)));
        }
        cells.sort_unstable();
        cells
    }
}

impl CalcContext {
    pub(crate) fn new(environment: &RuntimeEnvironment, date1904: bool, random_state: u64) -> Self {
        let date_system_offset = if date1904 { 1_462.0 } else { 0.0 };
        Self {
            now_serial: environment
                .local_unix_seconds()
                .map(|seconds| 25_569.0 + seconds / 86_400.0 - date_system_offset),
            date_system: if date1904 {
                DateSystem::Excel1904
            } else {
                DateSystem::Excel1900
            },
            random_state: std::cell::Cell::new(random_state),
            cell_results: std::cell::RefCell::new(CalcCellResults::new()),
            iterative: false,
            locale: environment.locale,
            tables: std::cell::OnceCell::new(),
            ranges: Default::default(),
            formula_cells: Default::default(),
            settled_areas: Default::default(),
            layouts: Default::default(),
            workbook_path: None,
            pivot_reports: Default::default(),
            reads: Default::default(),
            changes: None,
        }
    }

    /// Keeps what the formulas read, in the place of what they read before.
    pub(crate) fn with_dependencies(self, dependencies: Dependencies) -> Self {
        *self.reads.borrow_mut() = Some(ReadLog {
            dependencies,
            ..ReadLog::default()
        });
        self
    }

    /// Calculates only these formulas.
    pub(crate) fn with_changes(mut self, changes: Option<ChangedFormulas>) -> Self {
        self.changes = changes;
        self
    }

    pub(crate) fn changes(&self) -> Option<&ChangedFormulas> {
        self.changes.as_ref()
    }

    /// What the formulas read, and which ones the calculation was about.
    pub(crate) fn into_parts(self) -> (Dependencies, Option<ChangedFormulas>) {
        let reads = self.reads.into_inner();
        let dependencies = reads.map(|reads| reads.dependencies);
        (dependencies.unwrap_or_default(), self.changes)
    }

    /// The result of a formula that this calculation is not about.
    pub(super) fn kept_result(&self, key: FormulaKey, shown: &CellValue) -> Option<CalcCellResult> {
        let changes = self.changes.as_ref()?;
        if changes.formulas.contains(key) {
            return None;
        }
        Some(match changes.failures.get(&key) {
            Some(error) => Err(*error),
            None => Ok(shown.clone()),
        })
    }

    /// Begins with a formula, whose reads are kept from here on.
    pub(super) fn begin_formula(&self) {
        if let Some(log) = self.reads.borrow_mut().as_mut() {
            let reads = log.spare.pop().unwrap_or_default();
            log.begun.push(reads);
        }
    }

    /// Ends the formula that began last. One that is set aside, without a `key`, begins again
    /// later.
    pub(super) fn end_formula(&self, key: Option<FormulaKey>) {
        if let Some(log) = self.reads.borrow_mut().as_mut()
            && let Some(mut reads) = log.begun.pop()
        {
            if let Some(key) = key {
                log.dependencies.record(key, &reads);
            }
            reads.clear();
            log.spare.push(reads);
        }
    }

    /// Notes that the current formula looks at the cells of an area.
    pub(super) fn note_area(&self, sheet_id: SheetId, rect: Rect) {
        if let Some(log) = self.reads.borrow_mut().as_mut()
            && let Some(reads) = log.begun.last_mut()
        {
            reads.add(sheet_id, rect);
        }
    }

    /// Notes that the result of the current formula depends on something else than cells, names,
    /// and tables.
    pub(super) fn note_other_source(&self) {
        if let Some(log) = self.reads.borrow_mut().as_mut()
            && let Some(reads) = log.begun.last_mut()
        {
            reads.mark_open();
        }
    }

    /// The pivot table of a cell, which is looked up once in a cycle.
    pub(super) fn pivot_report(
        &self,
        cell: (SheetId, u32, u32),
        look_up: impl FnOnce() -> PivotReportResult,
    ) -> PivotReportResult {
        self.note_other_source();
        if let Some(known) = self.pivot_reports.borrow().get(&cell) {
            return known.clone();
        }
        let found = look_up();
        self.pivot_reports.borrow_mut().insert(cell, found.clone());
        found
    }

    /// Replaces the locale's digit separators, as `Application.UseSystemSeparators = False` does
    /// with `DecimalSeparator` and `ThousandsSeparator`.
    pub(crate) fn with_separators(mut self, decimal: char, group: char) -> Self {
        self.locale.decimal_separator = decimal;
        self.locale.group_separator = group;
        self
    }

    /// Gives the file the workbook is stored in, which `CELL("filename")` reports.
    pub(crate) fn with_workbook_path(mut self, path: Option<std::path::PathBuf>) -> Self {
        self.workbook_path = path;
        self
    }

    pub(super) fn workbook_path(&self) -> Option<&std::path::Path> {
        self.note_other_source();
        self.workbook_path.as_deref()
    }

    /// The worksheet layouts this cycle has read.
    pub(super) fn layouts(
        &self,
    ) -> &std::cell::RefCell<HashMap<SheetId, Rc<excel_xlsx::WorksheetLayout>>> {
        self.note_other_source();
        &self.layouts
    }

    pub(crate) fn locale(&self) -> RuntimeLocale {
        self.locale
    }

    /// Enables iterative calculation: a circular reference reads the referenced cell's value from
    /// the previous pass instead of failing as `#CALC!`.
    pub(crate) fn with_iteration(mut self, iterative: bool) -> Self {
        self.iterative = iterative;
        self
    }

    pub(super) fn iterative(&self) -> bool {
        self.iterative
    }

    /// Discards memoized formula results after the cycle changes cell values they may read, such
    /// as newly committed spill ranges.
    pub(crate) fn forget_cell_results(&self) {
        self.cell_results.borrow_mut().clear();
        self.ranges.borrow_mut().clear();
        self.formula_cells.borrow_mut().clear();
        self.settled_areas.borrow_mut().clear();
    }

    /// The formula cells of an area that have no result yet, row by row.
    pub(super) fn unsettled_formula_cells(
        &self,
        state: &WorkbookState,
        sheet_id: SheetId,
        rect: Rect,
    ) -> Vec<(u32, u32)> {
        if self.settled_areas.borrow().contains(&(sheet_id, rect)) {
            return Vec::new();
        }
        let index = {
            let mut indexes = self.formula_cells.borrow_mut();
            Rc::clone(indexes.entry(sheet_id).or_insert_with(|| {
                Rc::new(match &self.changes {
                    Some(changes) => FormulaCellIndex::new(
                        changes.cells.get(&sheet_id).into_iter().flatten().copied(),
                    ),
                    None => state
                        .formula_sheet_data(sheet_id)
                        .map(FormulaCellIndex::of)
                        .unwrap_or_default(),
                })
            }))
        };
        let results = self.cell_results.borrow();
        let mut cells = index.cells_in(rect);
        cells.retain(|&(row, column)| !results.contains_key(&(sheet_id, row, column)));
        if cells.is_empty() {
            self.settled_areas.borrow_mut().insert((sheet_id, rect));
        }
        cells
    }

    pub(super) fn has_cell_result(&self, key: (SheetId, u32, u32)) -> bool {
        self.cell_results.borrow().contains_key(&key)
    }

    /// The range contents this cycle has read.
    pub(super) fn ranges(&self) -> &std::cell::RefCell<range_values::RangeCache> {
        &self.ranges
    }

    pub(super) fn cell_result(&self, key: (SheetId, u32, u32)) -> Option<CalcCellResult> {
        self.cell_results.borrow().get(&key).cloned()
    }

    pub(super) fn remember_cell_result(&self, key: (SheetId, u32, u32), result: &CalcCellResult) {
        self.cell_results.borrow_mut().insert(key, result.clone());
    }

    /// The workbook's tables, which one calculation cycle does not change.
    pub(super) fn tables(&self, state: &WorkbookState) -> &TableIndex {
        self.tables.get_or_init(|| TableIndex::new(state))
    }

    pub(super) fn date_system(&self) -> DateSystem {
        self.date_system
    }

    /// The random stream state after every draw made through this context.
    pub(crate) fn random_state(&self) -> u64 {
        self.random_state.get()
    }

    /// Goes back to an earlier state, so that another pass of the same cycle draws the same
    /// numbers.
    pub(crate) fn set_random_state(&self, state: u64) {
        self.random_state.set(state);
    }

    /// The time of the calculation, if there is a clock.
    pub(crate) fn now(&self) -> Option<f64> {
        self.now_serial
    }

    pub(super) fn now_serial(&self) -> Result<f64, FormulaEvalError> {
        self.note_other_source();
        self.now_serial.ok_or(FormulaEvalError::Num)
    }

    pub(super) fn next_random_u64(&self) -> u64 {
        self.note_other_source();
        let next = self
            .random_state
            .get()
            .wrapping_mul(6_364_136_223_846_793_005)
            .wrapping_add(1_442_695_040_888_963_407);
        self.random_state.set(next);
        next
    }

    pub(super) fn rand(&self) -> f64 {
        const SCALE: f64 = 1.0 / ((1_u64 << 53) as f64);
        ((self.next_random_u64() >> 11) as f64) * SCALE
    }

    pub(super) fn rand_between(&self, bottom: f64, top: f64) -> Result<f64, FormulaEvalError> {
        formula_rand_between(bottom, top, || self.next_random_u64())
    }
}

pub(super) fn formula_rand_between(
    bottom: f64,
    top: f64,
    next_random_u64: impl FnOnce() -> u64,
) -> Result<f64, FormulaEvalError> {
    if !bottom.is_finite() || !top.is_finite() {
        return Err(FormulaEvalError::Value);
    }
    let bottom = bottom.trunc();
    let top = top.trunc();
    if bottom < i64::MIN as f64
        || bottom > i64::MAX as f64
        || top < i64::MIN as f64
        || top > i64::MAX as f64
    {
        return Err(FormulaEvalError::Num);
    }
    let bottom = bottom as i64;
    let top = top as i64;
    if bottom > top {
        return Err(FormulaEvalError::Num);
    }
    let span = i128::from(top) - i128::from(bottom) + 1;
    let span = u64::try_from(span).map_err(|_| FormulaEvalError::Num)?;
    let offset = (next_random_u64() % span) as i128;
    Ok((i128::from(bottom) + offset) as f64)
}
