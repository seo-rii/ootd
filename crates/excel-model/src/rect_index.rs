//! Finding the ranges at a cell without looking at each of them.

use office_common::Rect;

use crate::{FormulaGroup, FormulaGroupKind, WorksheetData};

/// Ranges with a value each, found by the cells that they cover.
///
/// The ranges stand by their first row, and `last_rows` has, for each node of a binary tree over
/// them, the last row that a range under it reaches. A search leaves out every part of the tree
/// whose ranges end before the rows it looks for.
#[derive(Debug, Clone)]
pub struct RectIndex<T> {
    entries: Vec<(Rect, T)>,
    last_rows: Vec<u32>,
    leaves: usize,
}

impl<T> Default for RectIndex<T> {
    fn default() -> Self {
        Self::new([])
    }
}

impl<T> RectIndex<T> {
    pub fn new(ranges: impl IntoIterator<Item = (Rect, T)>) -> Self {
        let mut entries = ranges.into_iter().collect::<Vec<_>>();
        entries.sort_by_key(|(rect, _)| rect.row_first);
        let leaves = entries.len().next_power_of_two();
        let mut last_rows = vec![0; 2 * leaves];
        for (place, (rect, _)) in entries.iter().enumerate() {
            last_rows[leaves + place] = rect.row_last;
        }
        for node in (1..leaves).rev() {
            last_rows[node] = last_rows[2 * node].max(last_rows[2 * node + 1]);
        }
        Self {
            entries,
            last_rows,
            leaves,
        }
    }

    pub fn is_empty(&self) -> bool {
        self.entries.is_empty()
    }

    /// Hands every range that has a cell in `area` to `found` until that returns `false`.
    fn visit<'a>(&'a self, area: Rect, mut found: impl FnMut(&'a Rect, &'a T) -> bool) {
        let end = self
            .entries
            .partition_point(|(rect, _)| rect.row_first <= area.row_last);
        // Each node with the first range under it and the number of them.
        let mut nodes = vec![(1, 0, self.leaves)];
        while let Some((node, first, count)) = nodes.pop() {
            if first >= end || self.last_rows[node] < area.row_first {
                continue;
            }
            if count > 1 {
                let half = count / 2;
                nodes.push((2 * node + 1, first + half, half));
                nodes.push((2 * node, first, half));
                continue;
            }
            let (rect, value) = &self.entries[first];
            if rect.overlaps(&area) && !found(rect, value) {
                return;
            }
        }
    }

    /// The values of the ranges that have a cell in `area`.
    pub fn overlapping(&self, area: Rect) -> Vec<&T> {
        let mut values = Vec::new();
        self.visit(area, |_, value| {
            values.push(value);
            true
        });
        values
    }

    /// Whether a range that has a cell in `area` has a value that `matches` accepts.
    pub fn any_overlapping(&self, area: Rect, mut matches: impl FnMut(&T) -> bool) -> bool {
        let mut found = false;
        self.visit(area, |_, value| {
            found = matches(value);
            !found
        });
        found
    }
}

/// The formula groups of a worksheet by their cells.
///
/// [`WorksheetData::formula_group_owner_for_key`] looks at each group of the worksheet. Whoever
/// asks for many cells of a worksheet that does not change meanwhile makes this index first.
#[derive(Debug, Clone)]
pub struct FormulaGroupIndex<'a>(RectIndex<((u32, u32), &'a FormulaGroup)>);

impl<'a> FormulaGroupIndex<'a> {
    /// The group that has the cell, with the anchor of the group.
    pub fn owner(&self, key: (u32, u32)) -> Option<((u32, u32), &'a FormulaGroup)> {
        if self.0.is_empty() {
            return None;
        }
        let mut owner = None::<((u32, u32), &FormulaGroup)>;
        self.0
            .visit(Rect::single_cell(key.0, key.1), |_, &(anchor, group)| {
                if owner.is_none_or(|(first, _)| anchor < first) && group.owns(anchor, key) {
                    owner = Some((anchor, group));
                }
                true
            });
        owner
    }
}

impl WorksheetData {
    /// An index of the formula groups as they are now.
    pub fn formula_group_index(&self) -> FormulaGroupIndex<'_> {
        FormulaGroupIndex(RectIndex::new(self.formula_groups.iter().map(
            |(&anchor, group)| {
                let rect = if group.kind == FormulaGroupKind::Shared {
                    let cell = |&(row, col): &(u32, u32)| Rect::single_cell(row, col);
                    let members = group.members.iter().map(cell);
                    members.fold(cell(&anchor), |all, member| all.bounding(&member))
                } else {
                    group.range
                };
                (rect, (anchor, group))
            },
        )))
    }
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeSet;

    use super::*;

    fn rect(row_first: u32, col_first: u32, row_last: u32, col_last: u32) -> Rect {
        Rect {
            row_first,
            col_first,
            row_last,
            col_last,
        }
    }

    #[test]
    fn finds_the_same_ranges_as_a_look_at_each_of_them() {
        // Ranges of all sizes, some of them inside of others.
        let mut seed = 7_u32;
        let mut next = |limit: u32| {
            seed = seed.wrapping_mul(1_103_515_245).wrapping_add(12_345);
            (seed >> 16) % limit
        };
        let ranges = (0..300)
            .map(|_| {
                let (row, col) = (next(400) + 1, next(20) + 1);
                let height = if next(10) == 0 { next(400) } else { next(4) };
                rect(row, col, row + height, col + next(3))
            })
            .collect::<Vec<_>>();
        for count in [0, 1, 2, 3, 64, 300] {
            let ranges = &ranges[..count];
            let index = RectIndex::new(ranges.iter().copied().enumerate().map(|(n, r)| (r, n)));
            for row in 1..410 {
                let area = rect(row, 5, row + row % 3, 9);
                let mut found = index
                    .overlapping(area)
                    .into_iter()
                    .copied()
                    .collect::<Vec<_>>();
                found.sort_unstable();
                let expected = (0..count)
                    .filter(|&n| ranges[n].overlaps(&area))
                    .collect::<Vec<_>>();
                assert_eq!(found, expected, "{area:?}");
                assert_eq!(index.any_overlapping(area, |_| true), !expected.is_empty());
            }
        }
    }

    #[test]
    fn finds_the_group_of_a_cell() {
        let group = |kind, range, members: &[(u32, u32)]| FormulaGroup {
            kind,
            range,
            shared_index: None,
            members: members.iter().copied().collect(),
            inputs: BTreeSet::new(),
        };
        let mut data = WorksheetData::default();
        let shared = group(
            FormulaGroupKind::Shared,
            rect(1, 1, 9, 1),
            &[(2, 1), (9, 1)],
        );
        let array = group(FormulaGroupKind::LegacyArray, rect(3, 2, 5, 3), &[]);
        data.formula_groups.insert((1, 1), shared);
        data.formula_groups.insert((3, 2), array);
        // The group of a cell between the members of a shared formula.
        let inner = group(FormulaGroupKind::Shared, rect(4, 1, 5, 1), &[(5, 1)]);
        data.formula_groups.insert((4, 1), inner);

        let index = data.formula_group_index();

        for row in 1..=10 {
            for col in 1..=4 {
                assert_eq!(
                    index.owner((row, col)),
                    data.formula_group_owner_for_key((row, col)),
                    "row {row}, column {col}"
                );
            }
        }
        assert_eq!(index.owner((5, 1)).unwrap().0, (4, 1));
        assert_eq!(index.owner((3, 1)), None);
    }
}
