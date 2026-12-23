//! What validations and conditional formats have in common: they apply to ranges of cells, and
//! their formulas are written for one cell and move along for the others.
//!
//! That cell is the top left one of the rectangle around all the ranges, even where the rule does
//! not apply to it.

use super::CopyPath;
use std::collections::BTreeMap;

use office_common::{
    Rect, RetargetBlocker, StructuralShift, shift_formula_a1_references_wrapping,
    transpose_formula_references,
};

type Key = (u32, u32);

/// A rule that applies to ranges of cells.
pub trait CellRule: Clone {
    fn ranges(&self) -> &[Rect];

    fn set_ranges(&mut self, ranges: Vec<Rect>);

    /// The formulas, whose relative references are those of the rule's [`anchor`](rule_anchor).
    fn formulas(&self) -> Vec<&str>;

    fn formulas_mut(&mut self) -> Vec<&mut String>;

    fn applies_to(&self, (row, col): Key) -> bool {
        self.ranges().iter().any(|range| range.contains(row, col))
    }
}

/// The cell that the relative references of a rule on these ranges start from.
pub fn rule_anchor(ranges: &[Rect]) -> Key {
    (
        ranges
            .iter()
            .map(|range| range.row_first)
            .min()
            .unwrap_or(1),
        ranges
            .iter()
            .map(|range| range.col_first)
            .min()
            .unwrap_or(1),
    )
}

/// A rule's formula as it reads at another cell. A reference that leaves the grid comes back in
/// on the other side.
pub fn rule_formula_at(formula: &str, from: Key, to: Key) -> String {
    shift_formula_a1_references_wrapping(
        formula,
        i64::from(to.0) - i64::from(from.0),
        i64::from(to.1) - i64::from(from.1),
    )
}

/// The part of both rectangles, if they meet.
pub fn intersection(left: Rect, right: Rect) -> Option<Rect> {
    left.overlaps(&right).then(|| Rect {
        row_first: left.row_first.max(right.row_first),
        row_last: left.row_last.min(right.row_last),
        col_first: left.col_first.max(right.col_first),
        col_last: left.col_last.min(right.col_last),
    })
}

/// Whether two of the ranges have a cell in common.
pub fn have_overlaps(ranges: &[Rect]) -> bool {
    let mut sorted = ranges.to_vec();
    sorted.sort_unstable_by_key(|range| (range.row_first, range.col_first));
    sorted.iter().enumerate().any(|(index, range)| {
        sorted[index + 1..]
            .iter()
            .take_while(|other| other.row_first <= range.row_last)
            .any(|other| other.overlaps(range))
    })
}

/// The parts of the ranges inside the areas, which do not overlap.
pub fn within(ranges: &[Rect], areas: &[Rect]) -> Vec<Rect> {
    let mut parts = Vec::new();
    for area in areas {
        for part in ranges
            .iter()
            .filter_map(|range| intersection(*range, *area))
        {
            add_range(&mut parts, part);
        }
    }
    parts
}

/// The parts of the ranges outside the areas.
pub fn without(ranges: &[Rect], areas: &[Rect]) -> Vec<Rect> {
    let mut ranges = ranges.to_vec();
    for area in areas {
        ranges = ranges
            .into_iter()
            .flat_map(|range| {
                let Some(hole) = intersection(range, *area) else {
                    return vec![range];
                };
                let middle = Rect {
                    row_first: hole.row_first,
                    row_last: hole.row_last,
                    ..range
                };
                [
                    (range.row_first < hole.row_first).then(|| Rect {
                        row_last: hole.row_first - 1,
                        ..range
                    }),
                    (range.col_first < hole.col_first).then(|| Rect {
                        col_last: hole.col_first - 1,
                        ..middle
                    }),
                    (hole.col_last < range.col_last).then(|| Rect {
                        col_first: hole.col_last + 1,
                        ..middle
                    }),
                    (hole.row_last < range.row_last).then(|| Rect {
                        row_first: hole.row_last + 1,
                        ..range
                    }),
                ]
                .into_iter()
                .flatten()
                .collect()
            })
            .collect();
    }
    ranges
}

/// Adds the cells of a range that the others do not have, as one with a range that they make a
/// rectangle with.
pub fn add_range(ranges: &mut Vec<Rect>, range: Rect) {
    let new = without(&[range], ranges);
    for mut range in new {
        while let Some(index) = ranges.iter().position(|other| joins(*other, range)) {
            let other = ranges.remove(index);
            range = Rect {
                row_first: range.row_first.min(other.row_first),
                row_last: range.row_last.max(other.row_last),
                col_first: range.col_first.min(other.col_first),
                col_last: range.col_last.max(other.col_last),
            };
        }
        ranges.push(range);
    }
}

/// The cells, which come in row order, as ranges that do not overlap: the runs of each row, as one
/// range with the same runs of the rows below.
pub fn ranges_of_cells(cells: impl IntoIterator<Item = Key>) -> Vec<Rect> {
    let mut runs = Vec::<Rect>::new();
    for (row, col) in cells {
        match runs.last_mut() {
            Some(run) if run.row_first == row && run.col_last + 1 == col => run.col_last = col,
            _ => runs.push(Rect::single_cell(row, col)),
        }
    }
    joined_runs(runs)
}

/// Runs of cells, which come in row order, with those that continue one from the rows above joined
/// to it.
pub fn joined_runs(runs: impl IntoIterator<Item = Rect>) -> Vec<Rect> {
    let mut ranges = Vec::<Rect>::new();
    let mut last = BTreeMap::<Key, usize>::new();
    for run in runs {
        let columns = (run.col_first, run.col_last);
        let above = last.get(&columns).copied();
        match above.filter(|index| ranges[*index].row_last.checked_add(1) == Some(run.row_first)) {
            Some(index) => ranges[index].row_last = run.row_last,
            None => {
                last.insert(columns, ranges.len());
                ranges.push(run);
            }
        }
    }
    ranges
}

fn joins(left: Rect, right: Rect) -> bool {
    let follows = |last: u32, first: u32| last.checked_add(1) == Some(first);
    let same_columns = (left.col_first, left.col_last) == (right.col_first, right.col_last);
    let same_rows = (left.row_first, left.row_last) == (right.row_first, right.row_last);
    same_columns
        && (follows(left.row_last, right.row_first) || follows(right.row_last, left.row_first))
        || same_rows
            && (follows(left.col_last, right.col_first) || follows(right.col_last, left.col_first))
}

/// Gives a rule other ranges. Its formulas say the same for every cell as before.
pub fn set_rule_ranges<R: CellRule>(rule: &mut R, ranges: Vec<Rect>) {
    let (from, to) = (rule_anchor(rule.ranges()), rule_anchor(&ranges));
    if from != to {
        for formula in rule.formulas_mut() {
            *formula = rule_formula_at(formula, from, to);
        }
    }
    rule.set_ranges(ranges);
}

/// Whether two rules have formulas that say the same for every cell.
pub fn formulas_agree<R: CellRule>(left: &R, right: &R) -> bool {
    let (from, to) = (rule_anchor(right.ranges()), rule_anchor(left.ranges()));
    let (left, right) = (left.formulas(), right.formulas());
    left.len() == right.len()
        && left
            .iter()
            .zip(right)
            .all(|(left, right)| *left == rule_formula_at(right, from, to))
}

/// Takes the areas out of the rules. A rule without cells goes.
pub(crate) fn clear_rules<R: CellRule>(rules: &mut Vec<R>, areas: &[Rect]) -> bool {
    let mut changed = false;
    rules.retain_mut(|rule| {
        let is_met = rule
            .ranges()
            .iter()
            .any(|range| areas.iter().any(|area| range.overlaps(area)));
        if !is_met {
            return true;
        }
        changed = true;
        let ranges = without(rule.ranges(), areas);
        if ranges.is_empty() {
            return false;
        }
        set_rule_ranges(rule, ranges);
        true
    });
    changed
}

/// The rules of the cells that are copied as they are for the cells that get them.
pub fn copied_rules<R: CellRule>(rules: &[R], path: &CopyPath) -> Vec<R> {
    let copied = |rule: &R| {
        let ranges = rule.ranges().iter();
        let ranges = ranges
            .flat_map(|range| path.target_ranges(*range))
            .collect::<Vec<_>>();
        if ranges.is_empty() {
            return None;
        }
        let mut rule = rule.clone();
        if path.is_transposed() {
            let (from, to) = (rule_anchor(rule.ranges()), rule_anchor(&ranges));
            for formula in rule.formulas_mut() {
                *formula = transpose_formula_references(formula, from, to);
            }
            rule.set_ranges(ranges);
        } else {
            set_rule_ranges(&mut rule, ranges);
        }
        Some(rule)
    };
    rules.iter().filter_map(copied).collect()
}

/// The rules of the row or column `source` as they are for the cells that are filled from it,
/// which span the same columns or rows.
pub(crate) fn filled_rules<R: CellRule>(rules: &[R], source: Rect, target: Rect) -> Vec<R> {
    let is_down = (source.col_first, source.col_last) == (target.col_first, target.col_last);
    let mut filled = rules_within(rules, &[source]);
    for rule in &mut filled {
        let ranges = rule
            .ranges()
            .iter()
            .map(|range| {
                if is_down {
                    Rect {
                        row_first: target.row_first,
                        row_last: target.row_last,
                        ..*range
                    }
                } else {
                    Rect {
                        col_first: target.col_first,
                        col_last: target.col_last,
                        ..*range
                    }
                }
            })
            .collect();
        set_rule_ranges(rule, ranges);
    }
    filled
}

/// The rules as they are for the cells of the areas alone.
pub(crate) fn rules_within<R: CellRule>(rules: &[R], areas: &[Rect]) -> Vec<R> {
    rules
        .iter()
        .filter_map(|rule| {
            let ranges = within(rule.ranges(), areas);
            if ranges.is_empty() {
                return None;
            }
            let mut rule = rule.clone();
            set_rule_ranges(&mut rule, ranges);
            Some(rule)
        })
        .collect()
}

/// A formula that an edit cannot follow, counted from zero within its rule.
pub(crate) type BlockedFormula = (usize, RetargetBlocker);

/// A rule on another worksheet than the one whose cells move.
pub(crate) fn retargeted_rule<R: CellRule>(
    rule: &R,
    retarget: impl Fn(&str) -> Result<String, RetargetBlocker>,
) -> Result<R, BlockedFormula> {
    let mut rule = rule.clone();
    for (index, formula) in rule.formulas_mut().into_iter().enumerate() {
        *formula = retarget(formula).map_err(|blocker| (index, blocker))?;
    }
    Ok(rule)
}

/// What becomes of a rule on the worksheet whose cells move.
///
/// Each range keeps the meaning that the rule has for its first cell that is left. Ranges for
/// which this comes out differently, such as the parts of one that the moving cells cut, become
/// rules of their own.
pub(crate) fn shifted_rule<R: CellRule>(
    rule: &R,
    shift: StructuralShift,
    retarget: impl Fn(&str) -> Result<String, RetargetBlocker>,
) -> Result<Vec<R>, BlockedFormula> {
    struct Part {
        ranges: Vec<Rect>,
        /// The formulas as they are at `cell`.
        formulas: Vec<String>,
        cell: Key,
        /// The formulas as they would be at A1, to compare them.
        at_first_cell: Vec<String>,
    }

    let anchor = rule_anchor(rule.ranges());
    let mut parts = Vec::<Part>::new();
    for old in rule.ranges().iter().flat_map(|range| shift.parts(*range)) {
        let Some(new) = shift.shift_rule_rect(old) else {
            continue;
        };
        let (from, to) = surviving_cell(shift, old).unwrap_or_else(|| {
            let first = |range: Rect| (range.row_first, range.col_first);
            (first(old), first(new))
        });
        let formulas = rule
            .formulas()
            .into_iter()
            .enumerate()
            .map(|(index, formula)| {
                retarget(&rule_formula_at(formula, anchor, from))
                    .map_err(|blocker| (index, blocker))
            })
            .collect::<Result<Vec<_>, _>>()?;
        let at_first_cell = formulas
            .iter()
            .map(|formula| rule_formula_at(formula, to, (1, 1)))
            .collect::<Vec<_>>();
        match parts
            .iter_mut()
            .find(|part| part.at_first_cell == at_first_cell)
        {
            Some(part) => part.ranges.push(new),
            None => parts.push(Part {
                ranges: vec![new],
                formulas,
                cell: to,
                at_first_cell,
            }),
        }
    }
    Ok(parts
        .into_iter()
        .map(|part| {
            let mut rule = rule.clone();
            let anchor = rule_anchor(&part.ranges);
            for (formula, new) in rule.formulas_mut().into_iter().zip(&part.formulas) {
                *formula = rule_formula_at(new, part.cell, anchor);
            }
            rule.set_ranges(part.ranges);
            rule
        })
        .collect())
}

/// The first cell of a range that a shift leaves, before and after it.
fn surviving_cell(shift: StructuralShift, range: Rect) -> Option<(Key, Key)> {
    let first = (range.row_first, range.col_first);
    let after = shift.first.saturating_add(shift.count);
    let after = match shift.axis {
        office_common::StructuralAxis::Rows => (after, range.col_first),
        office_common::StructuralAxis::Columns => (range.row_first, after),
    };
    [first, after]
        .into_iter()
        .filter(|(row, col)| range.contains(*row, *col))
        .find_map(|cell| Some((cell, shift.shift_cell(cell)?)))
}

#[cfg(test)]
mod tests {
    use super::*;
    use office_common::{SheetMatch, StructuralAxis, retarget_formula_references};

    #[derive(Debug, Clone, PartialEq)]
    struct Rule {
        ranges: Vec<Rect>,
        formula: String,
    }

    impl CellRule for Rule {
        fn ranges(&self) -> &[Rect] {
            &self.ranges
        }

        fn set_ranges(&mut self, ranges: Vec<Rect>) {
            self.ranges = ranges;
        }

        fn formulas(&self) -> Vec<&str> {
            vec![&self.formula]
        }

        fn formulas_mut(&mut self) -> Vec<&mut String> {
            vec![&mut self.formula]
        }
    }

    fn rect(row_first: u32, col_first: u32, row_last: u32, col_last: u32) -> Rect {
        Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        }
    }

    fn rule(ranges: &[Rect], formula: &str) -> Rule {
        Rule {
            ranges: ranges.to_vec(),
            formula: formula.to_string(),
        }
    }

    fn rows(first: u32, count: u32, insert: bool, band: Option<(u32, u32)>) -> StructuralShift {
        StructuralShift {
            axis: StructuralAxis::Rows,
            first,
            count,
            insert,
            band,
            until: None,
            grows_from: None,
        }
    }

    fn shifted(rule: &Rule, shift: StructuralShift) -> Vec<Rule> {
        shifted_rule(rule, shift, |formula| {
            retarget_formula_references(formula, shift, false, |_| SheetMatch::Edited)
        })
        .unwrap()
    }

    #[test]
    fn references_start_from_the_corner_of_all_ranges() {
        let ranges = [rect(7, 5, 16, 5), rect(18, 5, 33, 5), rect(5, 5, 5, 5)];
        assert_eq!(rule_anchor(&ranges), (5, 5));
        let mut split = rule(&ranges, "C5>0");
        set_rule_ranges(&mut split, ranges[..2].to_vec());
        assert_eq!(split.formula, "C7>0");
        assert!(formulas_agree(&split, &rule(&ranges, "C5>0")));
        assert!(!formulas_agree(&split, &rule(&ranges, "C6>0")));
    }

    #[test]
    fn ranges_are_taken_apart_and_put_together() {
        let whole = rect(1, 1, 10, 4);
        let rest = without(&[whole], &[rect(3, 2, 5, 3)]);
        assert_eq!(
            rest,
            [
                rect(1, 1, 2, 4),
                rect(3, 1, 5, 1),
                rect(3, 4, 5, 4),
                rect(6, 1, 10, 4)
            ]
        );
        assert_eq!(within(&[whole], &[rect(9, 4, 20, 9)]), [rect(9, 4, 10, 4)]);

        let mut ranges = Vec::new();
        for row in [1, 3, 2, 2, 4] {
            add_range(&mut ranges, rect(row, 1, row, 2));
        }
        add_range(&mut ranges, rect(1, 3, 4, 3));
        assert_eq!(ranges, [rect(1, 1, 4, 3)]);
    }

    #[test]
    fn a_rule_that_loses_its_first_cell_is_restated_for_the_next() {
        // Every cell looks at the one to its left.
        let marks = rule(&[rect(2, 2, 9, 2)], "A2>$D$1");
        assert_eq!(
            shifted(&marks, rows(2, 3, false, None)),
            [rule(&[rect(2, 2, 6, 2)], "A2>$D$1")]
        );
        assert_eq!(
            shifted(&marks, rows(1, 3, false, None)),
            [rule(&[rect(1, 2, 6, 2)], "A1>#REF!")]
        );
        assert_eq!(shifted(&marks, rows(1, 9, false, None)), []);
        // The corner of the ranges is not one of their cells.
        let corner = rule(&[rect(5, 2, 6, 2), rect(3, 4, 4, 4)], "A3");
        assert_eq!(
            shifted(&corner, rows(3, 2, false, None)),
            [rule(&[rect(3, 2, 4, 2)], "A3")]
        );
    }

    #[test]
    fn cells_that_move_apart_get_rules_of_their_own() {
        let marks = rule(&[rect(1, 1, 4, 3)], "$E1>A1");
        assert_eq!(
            shifted(&marks, rows(1, 2, true, Some((2, 2)))),
            [
                rule(&[rect(1, 1, 4, 1), rect(1, 3, 4, 3)], "$E1>A1"),
                rule(&[rect(3, 2, 6, 2)], "$E1>B3"),
            ]
        );
        // One that says the same everywhere stays one.
        let same = rule(&[rect(1, 1, 4, 3)], "$E$1>0");
        assert_eq!(
            shifted(&same, rows(1, 2, true, Some((2, 2)))),
            [rule(
                &[rect(1, 1, 4, 1), rect(3, 2, 6, 2), rect(1, 3, 4, 3)],
                "$E$1>0"
            )]
        );
    }

    #[test]
    fn copied_rules_say_the_same_for_their_new_cells() {
        let rules = [
            rule(&[rect(1, 2, 9, 2)], "A1>$D$1"),
            rule(&[rect(20, 1, 21, 1)], "1"),
        ];
        assert_eq!(
            copied_rules(
                &rules,
                &CopyPath::between(rect(3, 1, 4, 3), rect(13, 5, 14, 7), false)
            ),
            [rule(&[rect(13, 6, 14, 6)], "E13>$D$1")]
        );
        assert_eq!(
            copied_rules(
                &rules,
                &CopyPath::between(rect(3, 1, 4, 3), rect(13, 5, 15, 6), true)
            ),
            [rule(&[rect(14, 5, 14, 6)], "E13>$D$1")]
        );
    }
}
