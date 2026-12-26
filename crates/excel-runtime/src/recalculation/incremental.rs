//! Persistent reverse dependencies for conservative scalar recalculation.
use super::{CalcContext, CalculationCell, CalculationReport, ExcelRuntime, FormulaEvaluator};
use crate::RuntimeLocale;
use excel_model::WorkbookState;
use office_common::{
    CellValue, FormulaSource, OmResult, Rect, SheetId, WorkbookHandle, WorksheetModel,
};
use std::collections::{BTreeMap, BTreeSet};
use std::sync::Arc;

/// Workbook-wide outcomes, plus how many formula cells needed evaluation on this pass.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct IncrementalCalculationReport {
    pub report: CalculationReport,
    pub recalculated: usize,
    pub reused: usize,
}

#[derive(Debug, Clone)]
struct RangeEdge {
    rect: Rect,
    dependent: CalculationCell,
    // Greatest last row up to and including this edge, sorted by start row.
    prefix_end: u32,
}

#[derive(Debug, Clone, Default)]
struct Dependencies {
    points: BTreeMap<CalculationCell, Vec<CalculationCell>>,
    ranges: BTreeMap<SheetId, Vec<RangeEdge>>,
}

impl Dependencies {
    fn add(&mut self, sheet_id: SheetId, rect: Rect, dependent: CalculationCell) {
        if rect.row_first == rect.row_last && rect.col_first == rect.col_last {
            let source = CalculationCell {
                sheet_id,
                row: rect.row_first,
                column: rect.col_first,
            };
            self.points.entry(source).or_default().push(dependent);
        } else {
            self.ranges.entry(sheet_id).or_default().push(RangeEdge {
                rect,
                dependent,
                prefix_end: rect.row_last,
            });
        }
    }

    fn sort_ranges(&mut self) {
        for edges in self.ranges.values_mut() {
            edges.sort_unstable_by_key(|edge| edge.rect.row_first);
            let mut end = 0;
            for edge in edges {
                end = end.max(edge.rect.row_last);
                edge.prefix_end = end;
            }
        }
    }

    fn dependents(&self, source: CalculationCell) -> impl Iterator<Item = CalculationCell> + '_ {
        let points = self.points.get(&source).into_iter().flatten().copied();
        let ranges = self
            .ranges
            .get(&source.sheet_id)
            .map_or(&[][..], Vec::as_slice);
        let stop = ranges.partition_point(|edge| edge.rect.row_first <= source.row);
        points.chain(
            ranges[..stop]
                .iter()
                .rev()
                .take_while(move |edge| edge.prefix_end >= source.row)
                .filter(move |edge| {
                    source.row <= edge.rect.row_last
                        && (edge.rect.col_first..=edge.rect.col_last).contains(&source.column)
                })
                .map(|edge| edge.dependent),
        )
    }

    fn referenced_values<'a>(
        &'a self,
        state: &'a WorkbookState,
    ) -> impl Iterator<Item = (CalculationCell, &'a CellValue)> {
        cells(state).filter_map(|(key, cell)| {
            (cell.formula.is_none() && self.dependents(key).next().is_some())
                .then_some((key, &cell.value))
        })
    }
}

/// Traverse in (sheet ID, row, column) order even if the workbook's tab order differs.
fn cells(state: &WorkbookState) -> impl Iterator<Item = (CalculationCell, &excel_model::CellData)> {
    state
        .worksheet_data()
        .iter()
        .flat_map(|(&sheet_id, worksheet)| {
            worksheet.cells.iter().map(move |(&(row, column), cell)| {
                (
                    CalculationCell {
                        sheet_id,
                        row,
                        column,
                    },
                    cell,
                )
            })
        })
}

// Equality on floats would hide a change in the sign of zero.
fn same_value(a: &CellValue, b: &CellValue) -> bool {
    match (a, b) {
        (CellValue::Number(a), CellValue::Number(b)) => a.to_bits() == b.to_bits(),
        _ => a == b,
    }
}

/// Cache only scalar expressions whose dependencies are entirely described by lexical references.
/// In particular SUMIF and AVERAGEIF can read beyond a supplied one-cell result range.
fn static_source(source: &FormulaSource) -> bool {
    if source.text.contains(['[', ']', '#', '@']) {
        return false;
    }
    source.text.match_indices('(').all(|(offset, _)| {
        let prefix = source.text[..offset].trim_end();
        let function = prefix
            .rsplit(|ch: char| !ch.is_alphanumeric() && ch != '_' && ch != '.')
            .next()
            .unwrap_or_default();
        matches!(
            function.to_ascii_uppercase().as_str(),
            "" | "SUM"
                | "PRODUCT"
                | "COUNT"
                | "COUNTA"
                | "COUNTIF"
                | "COUNTBLANK"
                | "MIN"
                | "MAX"
                | "AVERAGE"
                | "SUMPRODUCT"
                | "IF"
                | "IFERROR"
                | "IFNA"
                | "AND"
                | "OR"
                | "NOT"
                | "ABS"
                | "ROUND"
                | "ROUNDUP"
                | "ROUNDDOWN"
                | "POWER"
                | "SQRT"
                | "INT"
                | "MOD"
                | "LEN"
                | "LENB"
                | "UPPER"
                | "LOWER"
                | "TRIM"
                | "LEFT"
                | "RIGHT"
                | "MID"
                | "CONCAT"
                | "VALUE"
                | "DATE"
                | "DATEVALUE"
        )
    })
}

#[derive(Debug, Clone)]
struct FormulaEntry {
    key: CalculationCell,
    source: FormulaSource,
    value: CellValue,
}

#[derive(Debug, Clone)]
pub(crate) struct IncrementalIndex {
    sheets: Vec<WorksheetModel>,
    date1904: bool,
    locale: RuntimeLocale,
    dependencies: Dependencies,
    formulas: Vec<FormulaEntry>,
    inputs: Vec<(CalculationCell, CellValue)>,
}

impl IncrementalIndex {
    fn eligible(state: &WorkbookState) -> bool {
        state.defined_names.is_empty()
            && state.external_books.is_empty()
            && state.worksheet_data().values().all(|sheet| {
                sheet.dynamic_array_formulas.is_empty()
                    && sheet.spill_ranges.is_empty()
                    && sheet.spill_owners.is_empty()
                    && sheet.formula_groups.is_empty()
            })
    }

    fn build(state: &WorkbookState, context: &CalcContext) -> Option<Self> {
        let mut evaluator = FormulaEvaluator::new(state, context);
        let mut dependencies = Dependencies::default();
        let mut formulas = Vec::new();
        for (key, cell) in cells(state) {
            let Some(source) = &cell.formula else {
                continue;
            };
            if !static_source(source) {
                return None;
            }
            let address = (key.sheet_id, key.row, key.column);
            for (sheet, rect) in evaluator.lexical_reference_areas(address) {
                dependencies.add(sheet, rect, key);
            }
            formulas.push(FormulaEntry {
                key,
                source: source.clone(),
                value: cell.value.clone(),
            });
        }
        dependencies.sort_ranges();
        let inputs = dependencies
            .referenced_values(state)
            .map(|(key, value)| (key, value.clone()))
            .collect();
        Some(Self {
            sheets: state.worksheets().to_vec(),
            date1904: state.model().date1904,
            locale: context.locale(),
            dependencies,
            formulas,
            inputs,
        })
    }

    fn matches(&self, state: &WorkbookState, context: &CalcContext) -> bool {
        if self.sheets != state.worksheets()
            || self.date1904 != state.model().date1904
            || self.locale != context.locale()
        {
            return false;
        }
        let mut previous = self.formulas.iter();
        for (key, cell) in cells(state) {
            if let Some(source) = &cell.formula
                && !previous.next().is_some_and(|entry| {
                    key == entry.key
                        && source == &entry.source
                        && same_value(&entry.value, &cell.value)
                })
            {
                return false;
            }
        }
        previous.next().is_none()
    }

    /// Merge two sorted sparse input streams, detecting deletions even after Save has cleared
    /// worksheet serialization flags. Never enumerate empty coordinates of a range.
    fn dirty_formulas(&self, state: &WorkbookState) -> BTreeSet<CalculationCell> {
        let mut before = self.inputs.iter().peekable();
        let mut work = Vec::new();
        for (key, value) in self.dependencies.referenced_values(state) {
            while let Some(&(missing, _)) = before.next_if(|(old, _)| *old < key) {
                work.push(missing);
            }
            if let Some((_, old)) = before.next_if(|(old, _)| *old == key)
                && same_value(old, value)
            {
                continue;
            }
            work.push(key);
        }
        work.extend(before.map(|(key, _)| *key));

        let mut dirty = BTreeSet::new();
        while let Some(source) = work.pop() {
            for dependent in self.dependencies.dependents(source) {
                if dirty.insert(dependent) {
                    work.push(dependent);
                }
            }
        }
        dirty
    }

    fn seed(&self, state: &WorkbookState, context: &CalcContext) -> usize {
        let dirty = self.dirty_formulas(state);
        for entry in &self.formulas {
            if !dirty.contains(&entry.key) {
                let key = (entry.key.sheet_id, entry.key.row, entry.key.column);
                context.remember_cell_result(key, &Ok(entry.value.clone()));
            }
        }
        self.formulas.len() - dirty.len()
    }

    fn refresh(&mut self, state: &WorkbookState) {
        self.inputs.clear();
        self.inputs.extend(
            self.dependencies
                .referenced_values(state)
                .map(|(key, value)| (key, value.clone())),
        );
        for entry in &mut self.formulas {
            let key = entry.key;
            entry.value.clone_from(
                &state.worksheet_data()[&key.sheet_id].cells[&(key.row, key.column)].value,
            );
        }
    }
}

impl ExcelRuntime {
    /// Calculates a workbook, reusing clean formula results from earlier incremental passes.
    /// A cold index, a structural change, or ineligible formulas use the full calculation path.
    pub fn calculate_workbook_incremental(
        &mut self,
        workbook: WorkbookHandle,
    ) -> OmResult<IncrementalCalculationReport> {
        let iteration = self.workbook_iteration(workbook)?.enabled;
        let context = self.calc_context(workbook)?.with_iteration(iteration);
        let mut index = self
            .runtime_workbook_mut(workbook)?
            .incremental_index
            .take();
        let runtime = self.runtime_workbook(workbook)?;
        let state = &runtime.loaded.state;
        let eligible = !iteration && IncrementalIndex::eligible(state);
        index = index.filter(|saved| eligible && saved.matches(state, &context));
        let reused = index
            .as_ref()
            .map_or(0, |saved| saved.seed(state, &context));
        let report = self.calculate_workbook_in_context(workbook, &context)?;
        let formulas = report.evaluated.len()
            + report.errors.len()
            + report.external.len()
            + report.unsupported.len()
            + report.circular.len();
        if eligible
            && formulas > 0
            && report.is_complete()
            && report.volatile.is_empty()
            && report.errors.is_empty()
        {
            let runtime = self.runtime_workbook_mut(workbook)?;
            let state = &runtime.loaded.state;
            if let Some(saved) = &mut index {
                if reused != formulas {
                    Arc::make_mut(saved).refresh(state);
                }
            } else {
                index = IncrementalIndex::build(state, &context).map(Arc::new);
            }
            runtime.incremental_index = index;
        }
        Ok(IncrementalCalculationReport {
            report,
            recalculated: formulas - reused,
            reused,
        })
    }
}
