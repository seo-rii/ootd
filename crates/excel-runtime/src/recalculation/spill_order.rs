//! Evaluation order for explicit spill references. Edges point from an anchor to the
//! anchors it needs, even when no cached spill extent exists yet.
use super::{CalcContext, CalculationReport, ExcelRuntime, FormulaEvaluator};
use excel_model::WorkbookState;
use office_common::{OmResult, Rect, SheetId, WorkbookHandle};
use std::collections::{BTreeMap, BTreeSet};

type Anchor = (SheetId, u32, u32);
type Edges = BTreeMap<Anchor, Vec<Anchor>>;

pub(super) enum Batch<'a> {
    Ordinary {
        scope: Option<Rect>,
        skip_spills: bool,
    },
    Spills(&'a [(u32, u32)]),
}

pub(super) fn in_scope(scope: Option<Rect>, row: u32, column: u32) -> bool {
    scope.is_none_or(|rect| {
        (rect.row_first..=rect.row_last).contains(&row)
            && (rect.col_first..=rect.col_last).contains(&column)
    })
}

/// Iterative postorder avoids stack growth on deep spill chains.
fn postorder(edges: &Edges) -> Vec<Anchor> {
    let mut visited = BTreeSet::new();
    let mut order = Vec::with_capacity(edges.len());
    for &root in edges.keys() {
        let mut stack = vec![(root, false)];
        while let Some((node, expanded)) = stack.pop() {
            if expanded {
                order.push(node);
            } else if visited.insert(node) {
                stack.push((node, true));
                stack.extend(edges[&node].iter().map(|&next| (next, false)));
            }
        }
    }
    order
}

// Search the reversed graph in decreasing finish order. Only members of an actual
// component receive a circular result. A downstream IFERROR can still catch that result.
fn cycles(edges: &Edges, order: &[Anchor]) -> BTreeSet<Anchor> {
    let mut reverse = Edges::new();
    for (&target, sources) in edges {
        for &source in sources {
            reverse.entry(source).or_default().push(target);
        }
    }
    let mut circular = BTreeSet::new();
    let mut seen = BTreeSet::new();
    for &root in order.iter().rev() {
        if !seen.insert(root) {
            continue;
        }
        let mut stack = vec![root];
        let mut component = vec![root];
        while let Some(node) = stack.pop() {
            for &next in reverse.get(&node).into_iter().flatten() {
                if seen.insert(next) {
                    component.push(next);
                    stack.push(next);
                }
            }
        }
        if component.len() > 1 || edges[&root].contains(&root) {
            circular.extend(component);
        }
    }
    circular
}

#[derive(Default)]
struct SpillOrder {
    batches: BTreeMap<(usize, SheetId), Vec<(u32, u32)>>,
    circular: BTreeSet<Anchor>,
}

impl SpillOrder {
    fn build(
        state: &WorkbookState,
        sheets: &[SheetId],
        scope: Option<Rect>,
        context: &CalcContext,
    ) -> OmResult<Self> {
        let mut edges = Edges::new();
        for &sheet in sheets {
            let data = state.worksheet_data_for_sheet(sheet)?;
            for &(row, col) in &data.dynamic_array_formulas {
                if in_scope(scope, row, col) {
                    edges.insert((sheet, row, col), Vec::new());
                }
            }
        }
        if edges.is_empty()
            || !sheets.iter().any(|sheet| {
                state.worksheet_data()[sheet].cells.values().any(|cell| {
                    cell.formula
                        .as_ref()
                        .is_some_and(|source| source.text.contains('#'))
                })
            })
        {
            return Ok(Self::default());
        }

        let mut evaluator = FormulaEvaluator::new(state, context);
        let anchors: BTreeSet<_> = edges.keys().copied().collect();
        for (&key, sources) in &mut edges {
            for (id, rect) in evaluator.lexical_spill_anchors(key) {
                let source = (id, rect.row_first, rect.col_first);
                if anchors.contains(&source) {
                    sources.push(source);
                }
            }
        }
        let order = postorder(&edges);
        let circular = cycles(&edges, &order);
        let mut plan = Self {
            circular,
            ..Self::default()
        };
        let mut depths = BTreeMap::new();
        for key @ (id, row, col) in order {
            let depth = if plan.circular.contains(&key) {
                0
            } else {
                edges[&key]
                    .iter()
                    .filter_map(|source| depths.get(source))
                    .max()
                    .map_or(0, |depth| depth + 1)
            };
            depths.insert(key, depth);
            plan.batches
                .entry((depth, id))
                .or_default()
                .push((row, col));
        }
        Ok(plan)
    }
}

impl CalculationReport {
    fn append(&mut self, other: Self) {
        self.evaluated.extend(other.evaluated);
        self.unsupported.extend(other.unsupported);
        self.external.extend(other.external);
        self.circular.extend(other.circular);
        self.volatile.extend(other.volatile);
        self.errors.extend(other.errors);
    }

    fn sort_addresses(&mut self) {
        self.evaluated.sort_unstable();
        self.unsupported.sort_unstable();
        self.external.sort_unstable();
        self.circular.sort_unstable();
        self.volatile.sort_unstable();
        self.errors.sort_by_key(|outcome| outcome.cell);
    }
}

impl ExcelRuntime {
    pub(super) fn calculate_pass(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &[SheetId],
        scope: Option<Rect>,
        context: &CalcContext,
    ) -> OmResult<CalculationReport> {
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        let plan = SpillOrder::build(state, sheets, scope, context)?;
        let skip_spills = !plan.batches.is_empty();
        let mut staged = BTreeMap::<SheetId, CalculationReport>::new();
        for cell in plan.circular {
            context.pin_cell_result(cell, Err(super::FormulaEvalError::Circular));
        }
        for ((_, sheet), mut anchors) in plan.batches {
            anchors.sort_unstable();
            let batch = self.calculate_sheet_formulas_in_context(
                workbook,
                sheet,
                Batch::Spills(&anchors),
                context,
            )?;
            staged.entry(sheet).or_default().append(batch);
        }
        let mut report = CalculationReport::default();
        for &sheet in sheets {
            let mut current = self.calculate_sheet_formulas_in_context(
                workbook,
                sheet,
                Batch::Ordinary { scope, skip_spills },
                context,
            )?;
            if let Some(spills) = staged.remove(&sheet) {
                current.append(spills);
            }
            current.sort_addresses();
            report.append(current);
        }
        Ok(report)
    }
}
