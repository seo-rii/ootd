//! What a calculation leaves for the next one: the cells and names it was about, what each
//! formula read, and which formulas have no value.
//!
//! The next calculation compares the workbook with these and calculates only the formulas that a
//! change concerns. It looks at the workbook as it is, and so no edit has to say what it changed.

use super::RuntimeLocale;
use super::calc::dependencies::{CellRows, Dependencies, FormulaKey};
use super::calc::{ChangedFormulas, FormulaEvalError};
use super::recalculation::{CalculationCell, CalculationCellError, CalculationReport};
use excel_model::{CellData, CellMap, ExternalBookCache, FormulaGroupKind, Table, WorkbookState};
use office_common::{
    CellError, CellValue, FormulaSource, NameScope, Rect, SheetId, SheetKind, SheetVisibility,
};
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::sync::Arc;

/// Everything of a workbook that formulas read, as it was at one time. What they read from
/// elsewhere, like the time or hidden rows, is not here: [`Dependencies`] knows these formulas.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct CalculationInputs {
    /// Copies share the cells that did not change since.
    cells: BTreeMap<SheetId, CellMap>,
    surroundings: Surroundings,
}

/// What a formula reads besides cells. Any formula may be concerned when it changes.
#[derive(Debug, Clone, PartialEq)]
struct Surroundings {
    date1904: bool,
    worksheets: Vec<(SheetId, String, SheetKind, SheetVisibility)>,
    names: Vec<(NameScope, String, FormulaSource)>,
    tables: Vec<(SheetId, Table)>,
    arrays: Vec<(SheetId, ArrayFormulas)>,
    external_books: Vec<Option<ExternalBookCache>>,
}

/// The array formulas of a worksheet.
#[derive(Debug, Clone, PartialEq)]
struct ArrayFormulas {
    dynamic: BTreeSet<(u32, u32)>,
    /// The cells that show the results of formulas with more than one value.
    ranges: BTreeMap<(u32, u32), Rect>,
}

impl Surroundings {
    fn of(state: &WorkbookState) -> Self {
        let worksheets = state.worksheets().iter();
        let names = state.defined_names.iter();
        let arrays = state
            .worksheet_data()
            .iter()
            .filter_map(|(sheet_id, data)| {
                let groups = data.formula_groups.iter();
                let legacy =
                    groups.filter(|(_, group)| group.kind == FormulaGroupKind::LegacyArray);
                let mut ranges = data.spill_ranges.clone();
                ranges.extend(legacy.map(|(anchor, group)| (*anchor, group.range)));
                let dynamic = data.dynamic_array_formulas.clone();
                let has_arrays = !ranges.is_empty() || !dynamic.is_empty();
                has_arrays.then_some((*sheet_id, ArrayFormulas { dynamic, ranges }))
            });
        Self {
            date1904: state.model().date1904,
            worksheets: worksheets
                .map(|sheet| (sheet.id, sheet.name.clone(), sheet.kind, sheet.visibility))
                .collect(),
            names: names
                .map(|name| {
                    let refers_to = name.refers_to.clone();
                    (name.scope, name.display_name.clone(), refers_to)
                })
                .collect(),
            tables: state
                .tables()
                .map(|(sheet_id, table)| (sheet_id, table.clone()))
                .collect(),
            arrays: arrays.collect(),
            external_books: state.external_books.clone(),
        }
    }
}

impl CalculationInputs {
    pub(super) fn of(state: &WorkbookState) -> Self {
        let cells = state.worksheet_data().iter();
        Self {
            cells: cells
                .map(|(sheet_id, data)| (*sheet_id, data.cells.clone()))
                .collect(),
            surroundings: Surroundings::of(state),
        }
    }

    /// Whether the workbook still has most of the cells where they are stored here.
    pub(super) fn share_most_cells_with(&self, state: &WorkbookState) -> bool {
        let (mut shared, mut all) = (0, 0);
        for (sheet_id, data) in state.worksheet_data() {
            all += data.cells.len();
            let known = self.cells.get(sheet_id);
            shared += known.map_or(0, |known| data.cells.count_shared(known));
        }
        shared > all / 2
    }

    /// Whether formulas read the same in the workbook now.
    pub(super) fn are_those_of(&self, state: &WorkbookState) -> bool {
        self.cells.len() == state.worksheet_data().len()
            && self.surroundings == Surroundings::of(state)
            && state.worksheet_data().iter().all(|(sheet_id, data)| {
                self.cells.get(sheet_id).is_some_and(|before| {
                    let mut differences = data.cells.differences(before).into_iter();
                    differences.all(|cell| content(cell.was) == content(cell.is))
                })
            })
    }
}

/// What formulas can read of a cell.
fn content(cell: Option<&CellData>) -> Option<(&CellValue, Option<&FormulaSource>)> {
    cell.map(|cell| (&cell.value, cell.formula.as_ref()))
}

/// How the calculation of a formula ended.
#[derive(Debug, Clone, PartialEq)]
enum OutcomeKind {
    Evaluated,
    Unsupported,
    External,
    Circular,
    Error(CellError),
}

#[derive(Debug, Clone, PartialEq)]
struct FormulaOutcome {
    kind: OutcomeKind,
    is_volatile: bool,
}

/// What the last calculation of a workbook leaves for the next one.
#[derive(Debug, Clone)]
pub(super) struct CalculationMemory {
    pub(super) inputs: Arc<CalculationInputs>,
    dependencies: Dependencies,
    /// The formulas that did not simply get a value.
    outcomes: BTreeMap<FormulaKey, FormulaOutcome>,
    failures: Arc<HashMap<FormulaKey, FormulaEvalError>>,
    locale: RuntimeLocale,
}

/// What a calculation found out about the formulas that it was about.
#[derive(Debug, Default)]
pub(super) struct CalculationFindings {
    pub(super) report: CalculationReport,
    pub(super) failures: HashMap<FormulaKey, FormulaEvalError>,
    pub(super) dependencies: Dependencies,
}

fn key_of(cell: &CalculationCell) -> FormulaKey {
    (cell.sheet_id, cell.row, cell.column)
}

impl CalculationMemory {
    /// The memory of a calculation of all formulas.
    pub(super) fn new(
        state: &WorkbookState,
        locale: RuntimeLocale,
        findings: CalculationFindings,
    ) -> Self {
        let mut memory = Self {
            inputs: Arc::new(CalculationInputs::of(state)),
            dependencies: Dependencies::default(),
            outcomes: BTreeMap::new(),
            failures: Arc::default(),
            locale,
        };
        memory.learn(findings);
        memory
    }

    /// Takes over what a calculation of `formulas` found, which stands in for what the memory
    /// knew of them.
    pub(super) fn update(
        &mut self,
        state: &WorkbookState,
        formulas: &CellRows,
        findings: CalculationFindings,
    ) {
        self.outcomes.retain(|key, _| !formulas.contains(*key));
        if self.failures.keys().any(|key| formulas.contains(*key)) {
            Arc::make_mut(&mut self.failures).retain(|key, _| !formulas.contains(*key));
        }
        self.learn(findings);
        self.inputs = Arc::new(CalculationInputs::of(state));
    }

    fn learn(&mut self, findings: CalculationFindings) {
        let CalculationFindings {
            report,
            failures,
            dependencies,
        } = findings;
        self.dependencies = dependencies;
        if !failures.is_empty() {
            Arc::make_mut(&mut self.failures).extend(failures);
        }
        let kinds = [
            (&report.unsupported, OutcomeKind::Unsupported),
            (&report.external, OutcomeKind::External),
            (&report.circular, OutcomeKind::Circular),
        ];
        let kinds = kinds
            .into_iter()
            .flat_map(|(cells, kind)| cells.iter().map(move |cell| (cell, kind.clone())));
        let errors = report.errors.iter();
        let errors = errors.map(|cell| (&cell.cell, OutcomeKind::Error(cell.error.clone())));
        for (cell, kind) in kinds.chain(errors) {
            let is_volatile = false;
            let outcome = FormulaOutcome { kind, is_volatile };
            self.outcomes.insert(key_of(cell), outcome);
        }
        for cell in &report.volatile {
            let outcome = self.outcomes.entry(key_of(cell));
            let outcome = outcome.or_insert(FormulaOutcome {
                kind: OutcomeKind::Evaluated,
                is_volatile: true,
            });
            outcome.is_volatile = true;
        }
    }

    /// What the next calculation continues with.
    pub(super) fn take_dependencies(&mut self) -> Dependencies {
        std::mem::take(&mut self.dependencies)
    }

    /// Whether every formula has a result.
    pub(super) fn is_complete(&self) -> bool {
        self.outcomes
            .values()
            .all(|outcome| matches!(outcome.kind, OutcomeKind::Evaluated | OutcomeKind::Error(_)))
    }

    /// The formulas that have to be calculated again, or `None` when it is best to calculate all
    /// of them.
    pub(super) fn changed_formulas(
        &mut self,
        state: &WorkbookState,
        locale: RuntimeLocale,
    ) -> Option<ChangedFormulas> {
        let has_circles = || {
            let mut outcomes = self.outcomes.values();
            outcomes.any(|outcome| outcome.kind == OutcomeKind::Circular)
        };
        let inputs = Arc::clone(&self.inputs);
        if self.locale != locale || has_circles() || inputs.surroundings != Surroundings::of(state)
        {
            return None;
        }
        let limit = self.dependencies.len() / 2;
        let mut formulas = CellRows::default();
        let mut changed = CellRows::default();
        for (sheet_id, data) in state.worksheet_data() {
            let differences = data.cells.differences(inputs.cells.get(sheet_id)?);
            for cell in differences {
                let (was, is) = (content(cell.was), content(cell.is));
                if was == is {
                    continue;
                }
                let (row, column) = cell.key;
                changed.add(*sheet_id, column, (row, row));
                let had_formula = was.and_then(|(_, formula)| formula);
                let formula = is.and_then(|(_, formula)| formula);
                if formula.is_some() {
                    formulas.add(*sheet_id, column, (row, row));
                }
                if had_formula.is_some() && had_formula != formula {
                    let key = (*sheet_id, row, column);
                    self.dependencies.remove(key);
                    self.outcomes.remove(&key);
                    if self.failures.contains_key(&key) {
                        Arc::make_mut(&mut self.failures).remove(&key);
                    }
                }
            }
            if formulas.len() > limit {
                return None;
            }
        }
        for (sheet_id, column, rows) in self.dependencies.open_formulas() {
            formulas.add(sheet_id, column, rows);
        }
        // What stands in the way of an array is not among the cells that its formula reads.
        for (sheet_id, arrays) in &inputs.surroundings.arrays {
            let cells = &state.worksheet_data().get(sheet_id)?.cells;
            for &(row, column) in &arrays.dynamic {
                let value = cells.get(&(row, column)).map(|cell| &cell.value);
                if value == Some(&CellValue::Error(CellError::Spill)) {
                    formulas.add(*sheet_id, column, (row, row));
                }
            }
        }
        let mut areas = formulas.areas();
        areas.extend(changed.areas());
        let mut arrays = inputs.surroundings.arrays.iter();
        let mut arrays = arrays
            .by_ref()
            .flat_map(|(sheet_id, arrays)| {
                let ranges = arrays.ranges.iter();
                ranges.map(|(anchor, range)| (*sheet_id, *anchor, *range))
            })
            .collect::<Vec<_>>();
        while !areas.is_empty() {
            let areas_to_follow = std::mem::take(&mut areas);
            if !self
                .dependencies
                .add_readers(areas_to_follow, &mut formulas, limit)
            {
                return None;
            }
            // An array formula is calculated for all of its cells at once.
            arrays.retain(|&(sheet_id, (row, column), range)| {
                let is_concerned =
                    formulas.contains((sheet_id, row, column)) || changed.overlaps(sheet_id, range);
                if is_concerned {
                    formulas.add(sheet_id, column, (row, row));
                    areas.push((sheet_id, range));
                }
                !is_concerned
            });
        }
        let mut cells = HashMap::<SheetId, Vec<(u32, u32)>>::new();
        for (sheet_id, column, (first, last)) in formulas.iter() {
            let data = state.worksheet_data().get(&sheet_id)?;
            let column_cells = data.cells.within(Rect {
                row_first: first,
                row_last: last,
                col_first: column,
                col_last: column,
            });
            let with_formulas = column_cells.filter(|(_, cell)| cell.formula.is_some());
            let cells = cells.entry(sheet_id).or_default();
            cells.extend(with_formulas.map(|(key, _)| *key));
        }
        for cells in cells.values_mut() {
            cells.sort_unstable();
        }
        Some(ChangedFormulas {
            formulas,
            cells,
            failures: Arc::clone(&self.failures),
        })
    }

    /// The outcome of every formula of the workbook.
    pub(super) fn report(&self, state: &WorkbookState) -> CalculationReport {
        let mut report = CalculationReport::default();
        let sheets = state.worksheets().iter();
        let sheets = sheets.filter_map(|sheet| {
            let data = state.worksheet_data().get(&sheet.id)?;
            Some((sheet.id, data))
        });
        for (sheet_id, data) in sheets {
            for (&(row, column), cell) in &data.cells {
                if cell.formula.is_none() {
                    continue;
                }
                let cell = CalculationCell {
                    sheet_id,
                    row,
                    column,
                };
                let outcome = self.outcomes.get(&(sheet_id, row, column));
                if outcome.is_some_and(|outcome| outcome.is_volatile) {
                    report.volatile.push(cell);
                }
                match outcome.map(|outcome| &outcome.kind) {
                    None | Some(OutcomeKind::Evaluated) => report.evaluated.push(cell),
                    Some(OutcomeKind::Unsupported) => report.unsupported.push(cell),
                    Some(OutcomeKind::External) => report.external.push(cell),
                    Some(OutcomeKind::Circular) => report.circular.push(cell),
                    Some(OutcomeKind::Error(error)) => report.errors.push(CalculationCellError {
                        cell,
                        error: error.clone(),
                    }),
                }
            }
        }
        report
    }
}

#[cfg(test)]
impl CalculationMemory {
    /// Compares the results in `state` with those of a calculation of all formulas.
    pub(super) fn assert_same_results(
        &self,
        state: &WorkbookState,
        all: &Self,
        all_state: &WorkbookState,
    ) {
        const DRAWS: [&str; 5] = ["NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY"];
        let mut drawn = CellRows::default();
        for (sheet_id, data) in all_state.worksheet_data() {
            for (&(row, column), cell) in &data.cells {
                let formula = cell.formula.as_ref();
                if formula
                    .is_some_and(|formula| super::calc::formula_calls_any(&formula.text, &DRAWS))
                {
                    drawn.add(*sheet_id, column, (row, row));
                }
            }
        }
        let areas = drawn.areas();
        all.dependencies
            .clone()
            .add_readers(areas, &mut drawn, usize::MAX);
        for (sheet_id, data) in all_state.worksheet_data() {
            let cells = &state.worksheet_data()[sheet_id].cells;
            for difference in cells.differences(&data.cells) {
                let (row, column) = difference.key;
                let key = (*sheet_id, row, column);
                assert!(
                    drawn.contains(key) || content(difference.was) == content(difference.is),
                    "{key:?} has {:?} instead of {:?}",
                    difference.is,
                    difference.was,
                );
            }
        }
        let outcomes = |memory: &Self| {
            let outcomes = memory
                .outcomes
                .iter()
                .filter(|(key, _)| !drawn.contains(**key));
            outcomes
                .map(|(key, outcome)| (*key, outcome.clone()))
                .collect::<Vec<_>>()
        };
        assert_eq!(outcomes(self), outcomes(all));
        let failures = |memory: &Self| {
            let failures = memory
                .failures
                .iter()
                .filter(|(key, _)| !drawn.contains(**key));
            failures
                .map(|(key, error)| (*key, *error))
                .collect::<BTreeMap<_, _>>()
        };
        assert_eq!(failures(self), failures(all));
        assert_eq!(self.dependencies.len(), all.dependencies.len());
    }
}
