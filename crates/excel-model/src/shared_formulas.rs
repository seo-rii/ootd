//! Taking cells out of shared formulas.
//!
//! A shared formula is one formula that Excel filled over many cells: its first cell has the text,
//! and the others name the group. A cell that gets other content only leaves the group. When it is
//! the first cell, the next one takes over the text, and the range of the group stays as it is.

use std::collections::BTreeSet;

use office_common::r1c1::{convert_formula_a1_to_r1c1, convert_formula_r1c1_to_a1};
use office_common::{CellValue, FormulaSource, Rect};

use super::{CellData, FormulaGroup, FormulaGroupKind, WorksheetData};

type CellKey = (u32, u32);

/// The cells that get other content.
#[derive(Clone, Copy)]
pub(crate) enum ReplacedCells<'a> {
    Areas(&'a [Rect]),
    Keys(&'a BTreeSet<CellKey>),
}

fn contains(rect: Rect, (row, col): CellKey) -> bool {
    (rect.row_first..=rect.row_last).contains(&row)
        && (rect.col_first..=rect.col_last).contains(&col)
}

impl ReplacedCells<'_> {
    /// The replaced cells that belong to a shared formula.
    fn of_group(self, anchor: CellKey, group: &FormulaGroup) -> BTreeSet<CellKey> {
        match self {
            Self::Areas(areas) => areas
                .iter()
                .flat_map(|&area| {
                    let rows = (area.row_first, 0)..=(area.row_last, u32::MAX);
                    group
                        .members
                        .range(rows)
                        .copied()
                        .chain([anchor])
                        .filter(move |&key| contains(area, key))
                })
                .collect(),
            Self::Keys(keys) if keys.len() < group.members.len() => keys
                .iter()
                .copied()
                .filter(|&key| group.owns(anchor, key))
                .collect(),
            Self::Keys(keys) => group
                .members
                .iter()
                .copied()
                .chain([anchor])
                .filter(|key| keys.contains(key))
                .collect(),
        }
    }
}

impl WorksheetData {
    /// Whether a cell takes its formula from a shared formula and has no text of its own, as after
    /// a load without the runtime. Moving such a cell would lose its formula.
    pub(crate) fn lacks_shared_formula_text(&self, key: CellKey) -> bool {
        self.cells
            .get(&key)
            .is_none_or(|cell| cell.formula.is_none())
            && self.formula_groups.iter().any(|(&anchor, group)| {
                group.kind == FormulaGroupKind::Shared
                    && contains(group.range, key)
                    && group.owns(anchor, key)
            })
    }

    /// Takes cells out of their shared formulas, so that they can get other content. Returns
    /// whether there were any; they are written anew on save.
    pub(crate) fn leave_shared_formulas(&mut self, replaced: ReplacedCells<'_>) -> bool {
        let leaving = self
            .formula_groups
            .iter()
            .filter(|(_, group)| group.kind == FormulaGroupKind::Shared)
            .map(|(&anchor, group)| (anchor, replaced.of_group(anchor, group)))
            .filter(|(_, keys)| !keys.is_empty())
            .collect::<Vec<_>>();
        for (anchor, keys) in &leaving {
            self.dirty_cells.extend(keys);
            self.dirty = true;
            if !keys.contains(anchor) {
                if let Some(group) = self.formula_groups.get_mut(anchor) {
                    remove_keys(&mut group.members, keys);
                }
                continue;
            }
            if let Some(mut group) = self.formula_groups.remove(anchor) {
                remove_keys(&mut group.members, keys);
                self.hand_over_shared_formula(*anchor, group);
            }
        }
        !leaving.is_empty()
    }

    /// Makes the first of the remaining cells the one with the text of the shared formula.
    fn hand_over_shared_formula(&mut self, old_anchor: CellKey, mut group: FormulaGroup) {
        let Some(relative) = self
            .cells
            .get(&old_anchor)
            .and_then(|cell| cell.formula.as_ref())
            .map(|formula| relative_text(formula, old_anchor))
        else {
            return;
        };
        let Some(anchor) = group.members.pop_first() else {
            return;
        };
        let text = self.give_formula_text(anchor, &relative);
        self.dirty_cells.insert(anchor);
        if group.members.is_empty() {
            return;
        }
        if relative_text(&text, anchor) == relative {
            self.formula_groups.insert(anchor, group);
            return;
        }
        // The text at the new cell would mean something else to the others, for example because a
        // reference left the grid there. Each cell keeps its own.
        for key in group.members {
            self.give_formula_text(key, &relative);
            self.dirty_cells.insert(key);
        }
    }

    /// Gives every cell of a shared formula a formula of its own.
    pub(crate) fn take_shared_formula_apart(&mut self, anchor: CellKey) {
        let Some(relative) = self
            .cells
            .get(&anchor)
            .and_then(|cell| cell.formula.as_ref())
            .map(|formula| relative_text(formula, anchor))
        else {
            return;
        };
        if let Some(group) = self.formula_groups.remove(&anchor) {
            for &key in &group.members {
                self.give_formula_text(key, &relative);
            }
            self.dirty_cells.insert(anchor);
            self.dirty_cells.extend(group.members);
            self.dirty = true;
        }
    }

    /// Gives cells the formulas that `rewrite` returns for them. Those of a shared formula get
    /// their own, unless the shared one changes for all of them alike.
    pub(crate) fn rewrite_formulas(
        &mut self,
        keeps_shared: bool,
        rewrite: impl Fn(CellKey, &FormulaSource) -> Option<String>,
    ) {
        let mut shared = Vec::new();
        for (&anchor, group) in &self.formula_groups {
            if group.kind != FormulaGroupKind::Shared {
                continue;
            }
            if keeps_shared {
                // The save writes the text of a shared formula at its first cell alone.
                shared.extend(&group.members);
                continue;
            }
            let changes = |key: &CellKey| {
                let formula = self.cells.get(key).and_then(|cell| cell.formula.as_ref());
                formula.is_some_and(|formula| rewrite(*key, formula).is_some())
            };
            if std::iter::once(&anchor).chain(&group.members).any(changes) {
                shared.push(anchor);
            }
        }
        let followers = if keeps_shared {
            shared.into_iter().collect()
        } else {
            for anchor in shared {
                self.take_shared_formula_apart(anchor);
            }
            BTreeSet::new()
        };
        let mut rewritten = Vec::new();
        self.cells.update(|&key, cell| {
            let formula = cell.formula.as_ref()?;
            let text = rewrite(key, formula)?;
            rewritten.push(key);
            Some(CellData {
                formula: Some(FormulaSource {
                    text,
                    is_r1c1: formula.is_r1c1,
                }),
                ..cell.clone()
            })
        });
        self.dirty |= !rewritten.is_empty();
        self.dirty_cells
            .extend(rewritten.into_iter().filter(|key| !followers.contains(key)));
    }

    /// The formula of a cell, which is first taken from the shared one if the cell has none.
    fn give_formula_text(&mut self, key: CellKey, relative: &str) -> FormulaSource {
        let cell = self.cells.entry(key).or_insert(CellData {
            value: CellValue::Blank,
            formula: None,
            style_id: None,
        });
        cell.formula
            .get_or_insert_with(|| FormulaSource {
                text: convert_formula_r1c1_to_a1(relative, key.0, key.1),
                is_r1c1: false,
            })
            .clone()
    }
}

/// The text of a formula with its references relative to its cell.
fn relative_text(formula: &FormulaSource, (row, col): CellKey) -> String {
    if formula.is_r1c1 {
        formula.text.clone()
    } else {
        convert_formula_a1_to_r1c1(&formula.text, row, col)
    }
}

fn remove_keys(members: &mut BTreeSet<CellKey>, keys: &BTreeSet<CellKey>) {
    for key in keys {
        members.remove(key);
    }
}
