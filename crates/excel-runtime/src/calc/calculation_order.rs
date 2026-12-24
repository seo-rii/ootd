//! The order in which formula cells are calculated: what a formula reads comes first, and only
//! formulas that really read each other are circular.

use super::*;
use std::collections::HashSet;

type CellKey = (SheetId, u32, u32);

/// How many formulas may calculate each other from within before the walk takes over, which
/// needs no stack for a long chain.
const MAX_NESTED_FORMULAS: usize = 8;

/// The state of a walk over the formula cells that a result depends on.
///
/// The references in the text of a formula say which cells to calculate before it. That order is
/// a guess, as `OFFSET(A5,-1,0)` does not read `A5` and `IF` reads one of its branches. So a
/// formula can still come across a cell without a result. It calculates that cell on the way, or
/// is set aside and calculated again after it.
#[derive(Default)]
pub(super) struct CalculationWalk {
    /// The cells whose formulas have been looked at for references.
    visited: HashSet<CellKey>,
    /// The formulas that have begun. Each one reads the next, except where a chain begins.
    path: Vec<Begun>,
    positions: HashMap<CellKey, usize>,
    /// Where in `path` the chain of the current formula begins. The cells before it wait for
    /// something else, and say nothing about circles.
    chain_start: usize,
    /// How many formulas of `path` are set aside.
    set_aside: usize,
    /// The cell that the current formula has to wait for.
    needed: Option<CellKey>,
    /// Formulas that began too early, with the cell of another chain that each one waits for.
    postponed: HashMap<CellKey, CellKey>,
}

struct Begun {
    key: CellKey,
    circular: bool,
}

/// What a formula finds when it reads a formula cell that has no result yet.
pub(super) enum UnsettledCell {
    /// It can be calculated on the way.
    Calculate,
    /// It has to come first; the reading formula is set aside.
    Wait,
    /// It depends on the reading formula.
    Circular,
}

enum Step {
    /// Look at the references of a formula.
    Visit(CellKey),
    /// Calculate a formula that nothing has read yet.
    Begin(CellKey),
    Calculate(CellKey),
    /// Everything since the last `Begin` has its result.
    End {
        chain_start: usize,
    },
}

impl CalculationWalk {
    pub(super) fn is_idle(&self) -> bool {
        self.path.is_empty()
    }

    pub(super) fn is_set_aside(&self) -> bool {
        self.needed.is_some()
    }

    pub(super) fn enter(&mut self, key: CellKey) {
        self.positions.insert(key, self.path.len());
        self.path.push(Begun {
            key,
            circular: false,
        });
    }

    /// Ends the formula entered last, and returns whether it reads itself.
    pub(super) fn leave(&mut self) -> bool {
        self.path.pop().is_some_and(|begun| {
            self.positions.remove(&begun.key);
            begun.circular
        })
    }

    /// Decides what happens with a cell without a result. Iterative calculation accepts circles.
    pub(super) fn read(&mut self, key: CellKey, iterative: bool) -> UnsettledCell {
        if let Some(awaited) = self.awaited_elsewhere(key) {
            self.needed.get_or_insert(awaited);
            return UnsettledCell::Wait;
        }
        match self.positions.get(&key) {
            Some(&position) if position >= self.chain_start => {
                for begun in &mut self.path[position..] {
                    begun.circular = !iterative;
                }
                UnsettledCell::Circular
            }
            None if self.needed.is_none()
                && self.path.len() - self.set_aside <= MAX_NESTED_FORMULAS =>
            {
                UnsettledCell::Calculate
            }
            _ => {
                self.needed.get_or_insert(key);
                UnsettledCell::Wait
            }
        }
    }

    /// The cell before the current chain that a postponed formula still waits for.
    fn awaited_elsewhere(&self, key: CellKey) -> Option<CellKey> {
        let awaited = self.postponed.get(&key)?;
        let position = self.positions.get(awaited)?;
        (*position < self.chain_start).then_some(*awaited)
    }

    /// Gives up the current chain, which can only be calculated after `awaited`.
    fn postpone_chain(&mut self, awaited: CellKey) {
        while self.path.len() > self.chain_start {
            if let Some(begun) = self.path.last() {
                self.postponed.insert(begun.key, awaited);
            }
            self.take_up();
        }
    }

    fn put_aside(&mut self, key: CellKey) {
        self.enter(key);
        self.set_aside += 1;
    }

    fn take_up(&mut self) -> bool {
        self.set_aside -= 1;
        self.leave()
    }
}

impl FormulaEvaluator<'_> {
    /// Calculates the formulas that a cell depends on, and then the cell itself with `calculate`.
    pub(super) fn calculate_in_order<T>(
        &mut self,
        root: CellKey,
        calculate: impl Fn(&mut Self) -> Result<T, FormulaEvalError>,
    ) -> Result<T, FormulaEvalError> {
        if self.context.has_cell_result(root) {
            return calculate(self);
        }
        let outer = std::mem::take(&mut self.walk);
        // Most formulas read few others, which are calculated on the way. Only when that is not
        // enough, the references say what comes first.
        let mut steps = Vec::new();
        let result = loop {
            self.walk.put_aside(root);
            self.run_steps(steps);
            if self.walk.take_up() {
                break Err(FormulaEvalError::Circular);
            }
            let result = calculate(self);
            let Some(needed) = self.walk.needed.take() else {
                break result;
            };
            steps = vec![Step::Calculate(needed)];
            if self.walk.visited.insert(root) {
                self.visit_precedents(root, &mut steps);
            } else if self.walk.visited.insert(needed) {
                self.visit_precedents(needed, &mut steps);
            }
        };
        self.walk = outer;
        result
    }

    /// Goes through the steps from the last to the first; every result is kept in the
    /// calculation context.
    fn run_steps(&mut self, mut steps: Vec<Step>) {
        while let Some(step) = steps.pop() {
            match step {
                Step::Visit(key) => {
                    if !self.context.has_cell_result(key) && self.walk.visited.insert(key) {
                        steps.push(Step::Begin(key));
                        self.visit_precedents(key, &mut steps);
                    }
                }
                Step::Begin(key) => {
                    let chain_start =
                        std::mem::replace(&mut self.walk.chain_start, self.walk.path.len());
                    steps.push(Step::End { chain_start });
                    steps.push(Step::Calculate(key));
                }
                Step::End { chain_start } => self.walk.chain_start = chain_start,
                Step::Calculate(key) => {
                    let waited = self.walk.path.last().is_some_and(|begun| begun.key == key);
                    if waited && self.walk.take_up() {
                        self.context
                            .remember_cell_result(key, &Err(FormulaEvalError::Circular));
                    }
                    if self.context.has_cell_result(key) {
                        continue;
                    }
                    let _ = self.calculate_cell(key);
                    let Some(needed) = self.walk.needed.take() else {
                        continue;
                    };
                    if self.context.has_cell_result(key) {
                        continue;
                    }
                    self.walk.put_aside(key);
                    if self.walk.positions.contains_key(&needed) {
                        // That cell waits for something else, which this chain was to prepare.
                        self.walk.postpone_chain(needed);
                        while !matches!(steps.last(), None | Some(Step::End { .. })) {
                            steps.pop();
                        }
                        continue;
                    }
                    steps.push(Step::Calculate(key));
                    steps.push(Step::Calculate(needed));
                    if self.walk.visited.insert(needed) {
                        self.visit_precedents(needed, &mut steps);
                    }
                }
            }
        }
    }

    fn visit_precedents(&mut self, key: CellKey, steps: &mut Vec<Step>) {
        let precedents = self.unsettled_formula_precedents(key);
        steps.extend(
            precedents
                .into_iter()
                .rev()
                .filter(|precedent| !self.walk.visited.contains(precedent))
                .map(Step::Visit),
        );
    }
}
