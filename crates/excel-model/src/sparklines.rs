//! Sparklines: the small charts that cells have in their background.
//!
//! Each is in one cell. Those of a group look alike and can have their axes in common. What they
//! show is a row or a column, which their formula names with its worksheet, so that it moves as the
//! formula of a cell does.

use super::{CopyPath, WorksheetData};
use office_common::{
    Rect, StructuralShift, shift_formula_a1_references, transpose_formula_references,
};

type Key = (u32, u32);

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Sparkline {
    pub cell: Key,
    /// The cells that it shows. One whose cells were deleted has none.
    pub data: Option<String>,
}

/// How the sparklines of a group look, in the words of the file. No edit changes this.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct SparklineLook {
    pub attributes: Vec<(String, String)>,
    /// The names of the colors, with their attributes.
    pub colors: Vec<(String, Vec<(String, String)>)>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SparklineGroup {
    /// Tells the groups of a worksheet apart. It is zero for one that is new there.
    pub key: u32,
    pub look: SparklineLook,
    /// The cells with the dates of the values.
    pub dates: Option<String>,
    pub sparklines: Vec<Sparkline>,
    /// The element that the group was read from.
    pub source: Option<Vec<u8>>,
}

impl SparklineGroup {
    /// The same group with other sparklines.
    fn with(&self, sparklines: Vec<Sparkline>) -> Self {
        Self {
            sparklines,
            ..self.clone()
        }
    }

    /// The group as one that is new on a worksheet.
    pub fn detached(mut self) -> Self {
        self.key = 0;
        self.source = None;
        self
    }

    /// Rewrites the formulas. The dates belong to no cell. What refers to no cells any more goes.
    fn rewrite(&mut self, rewrite: &impl Fn(Option<Key>, &str) -> Option<String>) -> bool {
        let mut changed = false;
        let sparklines = self.sparklines.iter_mut();
        let data = sparklines.map(|sparkline| (Some(sparkline.cell), &mut sparkline.data));
        for (cell, formula) in data.chain([(None, &mut self.dates)]) {
            let new = formula.as_deref().and_then(|text| rewrite(cell, text));
            if let Some(new) = new {
                *formula = Some(new).filter(|new| !is_broken(new));
                changed = true;
            }
        }
        changed
    }
}

/// Whether the range of a formula is gone, or a part of it, or its worksheet.
fn is_broken(formula: &str) -> bool {
    // The name of a worksheet can have anything in it, between apostrophes.
    let range = formula.rsplit('\'').next().unwrap_or(formula);
    range.contains("#REF!")
}

fn is_in(areas: &[Rect], (row, col): Key) -> bool {
    areas.iter().any(|area| area.contains(row, col))
}

/// What becomes of groups when cells of a worksheet move. `retarget` says what a formula is then,
/// or nothing where that cannot be told. The groups are on that worksheet if there is a `shift`.
pub(crate) fn moved_groups(
    groups: &[SparklineGroup],
    shift: Option<StructuralShift>,
    retarget: impl Fn(&str) -> Option<String>,
) -> Vec<SparklineGroup> {
    let rewrite = |_: Option<Key>, formula: &str| {
        let new = retarget(formula)?;
        (new != formula).then_some(new)
    };
    let moved = |group: &SparklineGroup| {
        let mut new = group.clone();
        new.rewrite(&rewrite);
        if let Some(shift) = shift {
            new.sparklines.retain_mut(|sparkline| {
                let cell = shift.shift_cell(sparkline.cell);
                sparkline.cell = cell.unwrap_or(sparkline.cell);
                cell.is_some()
            });
        }
        let is_emptied = new.sparklines.is_empty() && !group.sparklines.is_empty();
        (!is_emptied).then_some(new)
    };
    groups.iter().filter_map(moved).collect()
}

impl WorksheetData {
    pub fn sparkline_groups(&self) -> &[SparklineGroup] {
        &self.structural_owners.sparkline_groups
    }

    pub fn has_sparklines_in(&self, area: Rect) -> bool {
        let mut sparklines = self.sparkline_groups().iter();
        sparklines.any(|group| {
            let mut sparklines = group.sparklines.iter();
            sparklines.any(|sparkline| is_in(&[area], sparkline.cell))
        })
    }

    /// Takes the sparklines out of the cells of the areas.
    pub fn clear_sparklines(&mut self, areas: &[Rect]) -> bool {
        let mut changed = false;
        self.structural_owners.sparkline_groups.retain_mut(|group| {
            let count = group.sparklines.len();
            group
                .sparklines
                .retain(|sparkline| !is_in(areas, sparkline.cell));
            let is_met = group.sparklines.len() != count;
            changed |= is_met;
            !(is_met && group.sparklines.is_empty())
        });
        self.sparklines_changed(changed)
    }

    /// The sparklines of the cells that are copied, as they are for the cells that get them: the
    /// relative references to what they show move along. The dates of a group stay the same cells.
    pub fn copied_sparklines(&self, path: &CopyPath) -> Vec<SparklineGroup> {
        self.sparklines_at(
            |cell| path.target_keys(cell),
            |data, from, to| {
                if path.is_transposed() {
                    transpose_formula_references(data, from, to)
                } else {
                    shift_formula_a1_references(
                        data,
                        i64::from(to.0) - i64::from(from.0),
                        i64::from(to.1) - i64::from(from.1),
                    )
                }
            },
        )
    }

    /// The sparklines of cells that are cut, in the cells where these are put. They show what
    /// they do now.
    pub fn sparklines_of_cut(&self, source: Rect, target: Rect) -> Vec<SparklineGroup> {
        let landing = |(row, col): Key| {
            let is_cut = is_in(&[source], (row, col));
            is_cut.then(|| {
                (
                    row - source.row_first + target.row_first,
                    col - source.col_first + target.col_first,
                )
            })
        };
        self.sparklines_at(
            |cell| landing(cell).into_iter().collect(),
            |data, _, _| data.to_string(),
        )
    }

    fn sparklines_at(
        &self,
        places: impl Fn(Key) -> Vec<Key>,
        data_at: impl Fn(&str, Key, Key) -> String,
    ) -> Vec<SparklineGroup> {
        let groups = self.sparkline_groups().iter().map(|group| {
            let sparklines = group.sparklines.iter().flat_map(|sparkline| {
                let copy = |cell| Sparkline {
                    cell,
                    data: sparkline
                        .data
                        .as_deref()
                        .map(|data| data_at(data, sparkline.cell, cell))
                        .filter(|data| !is_broken(data)),
                };
                places(sparkline.cell).into_iter().map(copy)
            });
            group.with(sparklines.collect())
        });
        groups
            .filter(|group| !group.sparklines.is_empty())
            .collect()
    }

    /// Puts sparklines in the place of those that the cells of the areas have. They join the group
    /// that they come from while the worksheet has it.
    pub fn put_sparklines(&mut self, areas: &[Rect], groups: Vec<SparklineGroup>) -> bool {
        let mut changed = self.clear_sparklines(areas);
        for mut group in groups {
            group
                .sparklines
                .retain(|sparkline| is_in(areas, sparkline.cell));
            if group.sparklines.is_empty() {
                continue;
            }
            changed = true;
            let own = &mut self.structural_owners.sparkline_groups;
            let is_same = |own: &&mut SparklineGroup| own.key == group.key;
            match own.iter_mut().find(is_same) {
                Some(own) => own.sparklines.append(&mut group.sparklines),
                None => {
                    if group.key == 0 {
                        group.key = own.iter().map(|own| own.key).max().unwrap_or(0) + 1;
                    }
                    own.push(group);
                }
            }
        }
        self.sparklines_changed(changed)
    }

    /// Gives the cells of `target` the sparklines of the row or column `source` next to it.
    pub fn fill_sparklines(&mut self, source: Rect, target: Rect) -> bool {
        if self.sparkline_groups().is_empty() {
            return false;
        }
        let filled = self.copied_sparklines(&CopyPath::between(source, target, false));
        self.put_sparklines(&[target], filled)
    }

    /// Rewrites the formulas of the sparklines. `rewrite` also gets the cell that one is in.
    pub(crate) fn rewrite_sparklines(
        &mut self,
        rewrite: impl Fn(Option<Key>, &str) -> Option<String>,
    ) {
        let mut changed = false;
        for group in &mut self.structural_owners.sparkline_groups {
            changed |= group.rewrite(&rewrite);
        }
        self.sparklines_changed(changed);
    }

    pub(crate) fn sparklines_changed(&mut self, changed: bool) -> bool {
        if changed {
            self.layout_changes.sparklines = true;
            self.dirty = true;
        }
        changed
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn rect(row_first: u32, col_first: u32, row_last: u32, col_last: u32) -> Rect {
        Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        }
    }

    /// A worksheet with one group.
    fn sheet(sparklines: &[(Key, &str)]) -> WorksheetData {
        let mut sheet = WorksheetData::default();
        let sparklines = sparklines.iter().map(|(cell, data)| Sparkline {
            cell: *cell,
            data: Some(data.to_string()),
        });
        sheet.structural_owners.sparkline_groups = vec![SparklineGroup {
            key: 1,
            look: SparklineLook::default(),
            dates: Some("Sheet1!B1:D1".to_string()),
            sparklines: sparklines.collect(),
            source: Some(b"source".to_vec()),
        }];
        sheet
    }

    fn shown(sheet: &WorksheetData) -> Vec<(u32, Key, Option<&str>)> {
        let groups = sheet.sparkline_groups().iter();
        let sparklines = groups.flat_map(|group| {
            let sparklines = group.sparklines.iter();
            sparklines.map(|sparkline| (group.key, sparkline.cell, sparkline.data.as_deref()))
        });
        sparklines.collect()
    }

    #[test]
    fn copies_look_at_other_cells_and_join_the_group() {
        let mut sheet = sheet(&[((2, 5), "Sheet1!B2:D2"), ((3, 5), "Sheet1!$B$3:$D$3")]);
        // E2:E3 to E4:E7
        let path = CopyPath::between(rect(2, 5, 3, 5), rect(4, 5, 7, 5), false);
        let copies = sheet.copied_sparklines(&path);
        assert!(sheet.put_sparklines(&[rect(4, 5, 7, 5)], copies));
        assert_eq!(
            shown(&sheet),
            [
                (1, (2, 5), Some("Sheet1!B2:D2")),
                (1, (3, 5), Some("Sheet1!$B$3:$D$3")),
                (1, (4, 5), Some("Sheet1!B4:D4")),
                (1, (6, 5), Some("Sheet1!B6:D6")),
                (1, (5, 5), Some("Sheet1!$B$3:$D$3")),
                (1, (7, 5), Some("Sheet1!$B$3:$D$3")),
            ]
        );
        assert!(sheet.layout_changes.sparklines && sheet.dirty);

        // Turned over, and off the grid.
        let path = CopyPath::between(rect(2, 5, 2, 5), rect(9, 9, 9, 9), true);
        assert_eq!(
            sheet.copied_sparklines(&path)[0].sparklines[0]
                .data
                .as_deref(),
            Some("Sheet1!I6:I8")
        );
        let path = CopyPath::between(rect(2, 5, 2, 5), rect(1, 1, 1, 1), false);
        assert_eq!(sheet.copied_sparklines(&path)[0].sparklines[0].data, None);

        // On another worksheet, the group is another one.
        let mut other = WorksheetData::default();
        let copies = sheet.copied_sparklines(&path).into_iter();
        let copies = copies.map(SparklineGroup::detached).collect();
        assert!(other.put_sparklines(&[rect(1, 1, 1, 1)], copies));
        assert_eq!(shown(&other), [(1, (1, 1), None)]);
        assert_eq!(other.sparkline_groups()[0].source, None);
    }

    #[test]
    fn cells_that_are_cleared_or_pasted_over_lose_theirs() {
        let mut sheet = sheet(&[((2, 5), "Sheet1!B2:D2"), ((3, 5), "Sheet1!B3:D3")]);
        assert!(!sheet.clear_sparklines(&[rect(4, 1, 9, 9)]) && !sheet.dirty);
        assert!(sheet.has_sparklines_in(rect(3, 5, 9, 9)));
        assert!(sheet.put_sparklines(&[rect(3, 5, 3, 5)], Vec::new()));
        assert_eq!(shown(&sheet), [(1, (2, 5), Some("Sheet1!B2:D2"))]);
        assert!(sheet.clear_sparklines(&[rect(1, 1, 9, 9)]));
        assert!(sheet.sparkline_groups().is_empty());
    }

    #[test]
    fn a_group_that_is_cut_stays_itself() {
        let mut sheet = sheet(&[((2, 5), "Sheet1!B2:D2")]);
        let (from, to) = (rect(1, 4, 3, 5), rect(11, 14, 13, 15));
        let moved = sheet.sparklines_of_cut(from, to);
        sheet.clear_sparklines(&[from]);
        sheet.put_sparklines(&[to], moved);
        assert_eq!(shown(&sheet), [(1, (12, 15), Some("Sheet1!B2:D2"))]);
        assert!(sheet.sparkline_groups()[0].source.is_some());
    }

    #[test]
    fn what_a_sparkline_shows_can_go() {
        for (formula, broken) in [
            ("Sheet1!#REF!", true),
            ("'A B'!#REF!:C1", true),
            ("#REF!A1:B1", true),
            ("'#REF!'!A1:B1", false),
        ] {
            assert_eq!(is_broken(formula), broken, "{formula}");
        }

        let sheet = sheet(&[((2, 5), "Sheet1!B2:D2"), ((3, 5), "Sheet1!B3:D3")]);
        let delete = StructuralShift {
            axis: office_common::StructuralAxis::Rows,
            first: 2,
            count: 1,
            insert: false,
            band: None,
            until: None,
            grows_from: None,
        };
        let broken = |formula: &str| {
            Some(match formula {
                "Sheet1!B2:D2" => "Sheet1!#REF!".to_string(),
                "Sheet1!B3:D3" => "Sheet1!B2:D2".to_string(),
                formula => formula.to_string(),
            })
        };
        let moved = moved_groups(sheet.sparkline_groups(), Some(delete), broken);
        assert_eq!(
            moved[0].sparklines,
            [Sparkline {
                cell: (2, 5),
                data: Some("Sheet1!B2:D2".to_string()),
            }]
        );
        let moved = moved_groups(sheet.sparkline_groups(), None, broken);
        assert_eq!(moved[0].sparklines[0].data, None);
        assert_eq!(moved[0].dates.as_deref(), Some("Sheet1!B1:D1"));
    }
}
