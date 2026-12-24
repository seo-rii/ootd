//! Array formulas, and data tables, whose cells are replaced, moved, or copied.
//!
//! A `Ctrl+Shift+Enter` array and the results of a data table are one thing: their cells change
//! together or not at all. A dynamic array formula is in one cell and puts its results into the
//! cells beside it, which go when that cell gets something else.

use std::collections::{BTreeMap, BTreeSet};

use office_common::{CellValue, OmError, OmResult, Rect};

use super::shared_formulas::ReplacedCells;
use super::{CellData, CopyPath, FormulaGroup, FormulaGroupKind, WorksheetData};

type Key = (u32, u32);

/// How an array formula fills cells.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ArrayKind {
    /// The formula of one cell, and the range that the results it has now fill, if there are
    /// several.
    Dynamic(Option<Rect>),
    /// A `Ctrl+Shift+Enter` formula for all cells of a range.
    Fixed(Rect),
}

/// An array formula, by the cell that has its text.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ArrayFormula {
    pub anchor: Key,
    pub kind: ArrayKind,
}

/// The array formulas that a copy brings to its destination.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct CopiedArrays {
    pub formulas: Vec<ArrayFormula>,
    /// The cells that show results of these formulas already.
    pub results: BTreeSet<Key>,
    /// The cells that get nothing, because the formula beside them will fill them.
    pub awaiting: BTreeSet<Key>,
}

fn cells_of(range: Rect) -> impl Iterator<Item = Key> {
    (range.row_first..=range.row_last)
        .flat_map(move |row| (range.col_first..=range.col_last).map(move |col| (row, col)))
}

fn is_one_cell(range: Rect) -> bool {
    range.height() == 1 && range.width() == 1
}

fn is_fixed(group: &FormulaGroup) -> bool {
    group.kind != FormulaGroupKind::Shared
}

/// The array that a range belongs to, as error messages name it.
fn kind_name(group: &FormulaGroup) -> &'static str {
    if group.kind == FormulaGroupKind::DataTable {
        "data table"
    } else {
        "legacy array"
    }
}

impl ReplacedCells<'_> {
    /// The first cell of a range that is replaced.
    fn first_in(self, range: Rect) -> Option<Key> {
        match self {
            Self::Areas(areas) => areas
                .iter()
                .filter(|area| area.overlaps(&range))
                .map(|area| {
                    let row = area.row_first.max(range.row_first);
                    (row, area.col_first.max(range.col_first))
                })
                .min(),
            Self::Keys(keys) => (range.row_first..=range.row_last).find_map(|row| {
                let columns = (row, range.col_first)..=(row, range.col_last);
                keys.range(columns).next().copied()
            }),
        }
    }

    fn has(self, (row, col): Key) -> bool {
        match self {
            Self::Areas(areas) => areas.iter().any(|area| area.contains(row, col)),
            Self::Keys(keys) => keys.contains(&(row, col)),
        }
    }

    /// Whether every cell of a range is replaced.
    fn has_all_of(self, range: Rect) -> bool {
        if let Self::Areas(areas) = self
            && areas.iter().any(|area| {
                area.contains(range.row_first, range.col_first)
                    && area.contains(range.row_last, range.col_last)
            })
        {
            return true;
        }
        cells_of(range).all(|key| self.has(key))
    }
}

impl WorksheetData {
    /// Refuses to replace a part of an array or of a data table, and results of a dynamic array
    /// formula that stays.
    pub(crate) fn ensure_arrays_are_replaceable(
        &self,
        replaced: ReplacedCells<'_>,
        operation: &str,
    ) -> OmResult<()> {
        self.ensure_other_arrays_are_replaceable(replaced, None, operation)
    }

    /// Like `ensure_arrays_are_replaceable`, where the arrays of `moved` leave their cells first.
    pub(crate) fn ensure_other_arrays_are_replaceable(
        &self,
        replaced: ReplacedCells<'_>,
        moved: Option<Rect>,
        operation: &str,
    ) -> OmResult<()> {
        let stays = |(row, col): &Key| !moved.is_some_and(|moved| moved.contains(*row, *col));
        for (anchor, group) in self
            .formula_groups
            .iter()
            .filter(|(anchor, group)| is_fixed(group) && stays(anchor))
        {
            let Some(key) = replaced.first_in(group.range) else {
                continue;
            };
            if !replaced.has_all_of(group.range) {
                return Err(OmError::invalid_state(format!(
                    "cannot {operation} {} cell R{}C{}; formula group anchor is R{}C{}",
                    kind_name(group),
                    key.0,
                    key.1,
                    anchor.0,
                    anchor.1,
                )));
            }
        }
        for (&anchor, range) in &self.spill_ranges {
            if let Some(key) = replaced.first_in(*range)
                && stays(&anchor)
                && !replaced.has(anchor)
            {
                return Err(OmError::invalid_state(format!(
                    "cannot {operation} spill child R{}C{}; spill anchor is R{}C{}",
                    key.0, key.1, anchor.0, anchor.1,
                )));
            }
        }
        Ok(())
    }

    /// Refuses to cut a part of an array, and results of a data table.
    pub(crate) fn ensure_arrays_can_be_cut(&self, cut: Rect) -> OmResult<()> {
        self.ensure_arrays_are_replaceable(ReplacedCells::Areas(&[cut]), "cut")?;
        let table = self.formula_groups.iter().find(|(_, group)| {
            group.kind == FormulaGroupKind::DataTable && group.range.overlaps(&cut)
        });
        match table {
            None => Ok(()),
            Some((anchor, _)) => Err(OmError::invalid_state(format!(
                "cannot cut data table cell R{}C{}",
                anchor.0, anchor.1
            ))),
        }
    }

    /// Refuses an array over several cells in a table, where Excel has none.
    pub(crate) fn ensure_array_fits(&self, range: Rect) -> OmResult<()> {
        let mut tables = self.structural_owners.tables.iter();
        if !is_one_cell(range) && tables.any(|table| table.range.overlaps(&range)) {
            return Err(OmError::invalid_state(
                "a table cannot have an array formula over several cells",
            ));
        }
        Ok(())
    }

    /// Refuses array formulas in merged cells, where Excel has none.
    pub fn ensure_array_is_unmerged(&self, range: Rect) -> OmResult<()> {
        let mut merges = self.structural_owners.merged_ranges.iter();
        if merges.any(|merge| merge.overlaps(&range)) {
            return Err(OmError::invalid_state(
                "merged cells cannot get an array formula",
            ));
        }
        Ok(())
    }

    /// Forgets the arrays and data tables whose cells are all replaced. The new content of the
    /// cells is still to be written.
    pub(crate) fn drop_fixed_arrays(&mut self, replaced: ReplacedCells<'_>) -> bool {
        let dropped = self
            .formula_groups
            .iter()
            .filter(|(anchor, group)| is_fixed(group) && replaced.has(**anchor))
            .map(|(&anchor, group)| (anchor, group.range))
            .collect::<Vec<_>>();
        for (anchor, range) in &dropped {
            self.formula_groups.remove(anchor);
            self.dirty_cells.extend(cells_of(*range));
            self.dirty = true;
        }
        !dropped.is_empty()
    }

    /// Takes the content out of cells, with whole arrays. Styles stay. Returns whether there was any.
    pub(crate) fn empty_cells(&mut self, areas: &[Rect]) -> bool {
        let mut changed = self.drop_fixed_arrays(ReplacedCells::Areas(areas));
        changed |= self.leave_shared_formulas(ReplacedCells::Areas(areas));
        for area in areas {
            let anchors = self.spill_ranges.keys().copied();
            let arrays = anchors.chain(self.dynamic_array_formulas.iter().copied());
            let arrays = arrays
                .filter(|(row, col)| area.contains(*row, *col))
                .collect::<BTreeSet<_>>();
            let mut emptied = arrays.clone();
            for anchor in arrays {
                self.prepare_cell_for_edit(anchor);
            }
            let stored = self.stored_cells(*area).into_iter();
            let filled =
                stored.filter(|(_, cell)| cell.formula.is_some() || cell.value != CellValue::Blank);
            emptied.extend(filled.map(|(key, _)| key));
            for key in emptied {
                if let Some(cell) = self.cells.get_mut(&key) {
                    cell.value = CellValue::Blank;
                    cell.formula = None;
                    if cell.style_id.is_none() {
                        self.cells.remove(&key);
                    }
                }
                self.dirty = true;
                self.dirty_cells.insert(key);
                changed = true;
            }
        }
        changed
    }

    /// Refuses to move cells that take their formula from a shared one and have no text of it.
    pub(crate) fn ensure_formulas_have_text(
        &self,
        keys: &BTreeSet<Key>,
        operation: &str,
    ) -> OmResult<()> {
        if self.formula_groups.is_empty() {
            return Ok(());
        }
        match keys
            .iter()
            .find(|key| self.lacks_shared_formula_text(**key))
        {
            None => Ok(()),
            Some((row, col)) => Err(OmError::invalid_state(format!(
                "cannot {operation} shared formula cell R{row}C{col} without its formula text"
            ))),
        }
    }

    /// Whether a cell has a dynamic array formula or one of its results.
    pub(crate) fn is_of_dynamic_array(&self, key: Key) -> bool {
        self.dynamic_array_formulas.contains(&key)
            || self.spill_ranges.contains_key(&key)
            || self.spill_owners.contains_key(&key)
    }

    /// Takes the array formulas of a range off its cells before these are cut. The results of
    /// dynamic ones go, also those outside the range.
    pub fn lift_arrays(&mut self, cut: Rect) -> bool {
        let anchors = (self.dynamic_array_formulas.iter().copied())
            .filter(|(row, col)| cut.contains(*row, *col))
            .collect::<Vec<_>>();
        for anchor in &anchors {
            self.clear_owned_spill_unchecked(*anchor);
            self.dynamic_array_formulas.remove(anchor);
            self.dirty_cells.insert(*anchor);
            self.dirty = true;
        }
        self.drop_fixed_arrays(ReplacedCells::Areas(&[cut])) || !anchors.is_empty()
    }

    /// Makes array formulas of formulas that were written to their cells.
    pub(crate) fn place_arrays(&mut self, arrays: Vec<ArrayFormula>) {
        for ArrayFormula { anchor, kind } in arrays {
            self.dirty = true;
            self.dirty_cells.insert(anchor);
            match kind {
                ArrayKind::Fixed(range) => {
                    self.dirty_cells.extend(cells_of(range));
                    self.formula_groups.insert(
                        anchor,
                        FormulaGroup {
                            kind: FormulaGroupKind::LegacyArray,
                            range,
                            shared_index: None,
                            members: BTreeSet::new(),
                            inputs: BTreeSet::new(),
                        },
                    );
                }
                ArrayKind::Dynamic(range) => {
                    self.dynamic_array_formulas.insert(anchor);
                    let Some(range) = range else {
                        continue;
                    };
                    for key in cells_of(range).filter(|key| *key != anchor) {
                        if !self.cells.contains_key(&key) {
                            let style_id = self.inherited_style(key);
                            let blank = CellData {
                                value: CellValue::Blank,
                                formula: None,
                                style_id,
                            };
                            self.cells.insert(key, blank);
                        }
                        self.spill_owners.insert(key, anchor);
                        self.dirty_cells.insert(key);
                    }
                    self.spill_ranges.insert(anchor, range);
                }
            }
        }
    }

    /// Makes a `Ctrl+Shift+Enter` formula of the formula of each of these cells.
    pub fn make_single_cell_arrays(&mut self, cells: &[Key]) {
        let arrays = cells.iter().map(|&anchor| ArrayFormula {
            anchor,
            kind: ArrayKind::Fixed(Rect::single_cell(anchor.0, anchor.1)),
        });
        self.place_arrays(arrays.collect());
    }

    /// The array formula that fills a cell, without data tables.
    pub fn array_formula_of(&self, (row, col): Key) -> Option<ArrayFormula> {
        let fixed = self.formula_groups.iter().find(|(_, group)| {
            group.kind == FormulaGroupKind::LegacyArray && group.range.contains(row, col)
        });
        if let Some((&anchor, group)) = fixed {
            let kind = ArrayKind::Fixed(group.range);
            return Some(ArrayFormula { anchor, kind });
        }
        let spilled = || {
            let mut spills = self.spill_ranges.iter();
            spills.find(|(_, range)| range.contains(row, col))
        };
        let anchor = if self.dynamic_array_formulas.contains(&(row, col)) {
            (row, col)
        } else {
            *spilled()?.0
        };
        let kind = ArrayKind::Dynamic(self.spill_ranges.get(&anchor).copied());
        Some(ArrayFormula { anchor, kind })
    }

    /// What a copy of cells with their formulas makes of the array formulas among them.
    ///
    /// An array is copied as a whole. The cell of a dynamic array formula takes the formula along,
    /// which fills the cells beside it anew unless all of its results are copied with it. Results
    /// without the formula are values, and so are those of a data table.
    pub fn copied_arrays(&self, path: &CopyPath) -> OmResult<CopiedArrays> {
        let mut copied = CopiedArrays::default();
        for (&anchor, group) in &self.formula_groups {
            if group.kind != FormulaGroupKind::LegacyArray
                || path.target_ranges(group.range).is_empty()
            {
                continue;
            }
            let range = group.range;
            let is_turned = path.is_transposed() && !is_one_cell(range);
            if is_turned || !path.has_whole(range) {
                let part = if is_turned {
                    "turning"
                } else {
                    "copying a part of"
                };
                return Err(OmError::unsupported(format!(
                    "{part} the array formula at R{}C{} is only supported for its values",
                    anchor.0, anchor.1
                )));
            }
            for target in path.target_copies(range) {
                copied.results.extend(cells_of(target));
                copied.formulas.push(ArrayFormula {
                    anchor: (target.row_first, target.col_first),
                    kind: ArrayKind::Fixed(target),
                });
            }
        }
        for &anchor in &self.dynamic_array_formulas {
            if !path.has(anchor) {
                continue;
            }
            let spill = self.spill_ranges.get(&anchor).copied();
            let whole = spill.filter(|spill| !path.is_transposed() && path.has_whole(*spill));
            if let Some(spill) = whole {
                for target in path.target_copies(spill) {
                    copied.results.extend(cells_of(target));
                    copied.formulas.push(ArrayFormula {
                        anchor: (target.row_first, target.col_first),
                        kind: ArrayKind::Dynamic(Some(target)),
                    });
                }
                continue;
            }
            for anchor in path.target_keys(anchor) {
                copied.results.insert(anchor);
                copied.formulas.push(ArrayFormula {
                    anchor,
                    kind: ArrayKind::Dynamic(None),
                });
            }
            for results in spill.iter().flat_map(|spill| path.target_ranges(*spill)) {
                copied.awaiting.extend(cells_of(results));
            }
        }
        let formulas = copied.formulas.iter().map(|formula| formula.anchor);
        for anchor in formulas.collect::<Vec<_>>() {
            copied.awaiting.remove(&anchor);
        }
        Ok(copied)
    }

    /// The array formulas of the cells that are moved one by one, or an error if one of them fills
    /// several cells.
    pub fn single_cell_arrays(
        &self,
        is_moved: impl Fn(Rect) -> bool,
    ) -> OmResult<BTreeMap<Key, ArrayKind>> {
        let mut single = BTreeMap::new();
        for (&anchor, group) in &self.formula_groups {
            if !is_fixed(group) || !is_moved(group.range) {
                continue;
            }
            if group.kind == FormulaGroupKind::DataTable || !is_one_cell(group.range) {
                return Err(OmError::invalid_state(format!(
                    "cannot rearrange {} cell R{}C{}",
                    kind_name(group),
                    anchor.0,
                    anchor.1
                )));
            }
            single.insert(anchor, ArrayKind::Fixed(group.range));
        }
        let mut spills = self.spill_ranges.iter();
        if let Some((anchor, _)) =
            spills.find(|(_, spill)| !is_one_cell(**spill) && is_moved(**spill))
        {
            return Err(OmError::invalid_state(format!(
                "cannot rearrange the results of the array formula at R{}C{}",
                anchor.0, anchor.1
            )));
        }
        let dynamic = (self.dynamic_array_formulas.iter().copied())
            .filter(|(row, col)| is_moved(Rect::single_cell(*row, *col)));
        single.extend(dynamic.map(|anchor| (anchor, ArrayKind::Dynamic(None))));
        Ok(single)
    }
}

#[cfg(test)]
mod tests {
    use office_common::{FormulaSource, OmErrorCode, StyleId};

    use super::*;

    fn rect(first: Key, last: Key) -> Rect {
        Rect::single_cell(first.0, first.1).bounding(&Rect::single_cell(last.0, last.1))
    }

    fn cell(value: f64, formula: Option<&str>) -> CellData {
        CellData {
            value: CellValue::Number(value),
            formula: formula.map(|text| FormulaSource {
                text: text.to_string(),
                is_r1c1: false,
            }),
            style_id: None,
        }
    }

    /// `{=…}` in B2:C3 and in E2, a dynamic array formula in B6 with results to B8, and one in E6
    /// with a single result.
    fn sheet() -> WorksheetData {
        let mut data = WorksheetData::default();
        for (key, formula) in [
            ((2, 2), Some("A1:B2*2")),
            ((2, 3), None),
            ((3, 2), None),
            ((3, 3), None),
            ((2, 5), Some("SUM(A1:B2*2)")),
            ((6, 2), Some("SEQUENCE(3)")),
            ((7, 2), None),
            ((8, 2), None),
            ((6, 5), Some("SUM(A1:B2)")),
        ] {
            data.cells
                .insert(key, cell(f64::from(key.0 * 10 + key.1), formula));
        }
        let fixed = |anchor: Key, range| ArrayFormula {
            anchor,
            kind: ArrayKind::Fixed(range),
        };
        let dynamic = |anchor: Key, range| ArrayFormula {
            anchor,
            kind: ArrayKind::Dynamic(range),
        };
        data.place_arrays(vec![
            fixed((2, 2), rect((2, 2), (3, 3))),
            fixed((2, 5), rect((2, 5), (2, 5))),
            dynamic((6, 2), Some(rect((6, 2), (8, 2)))),
            dynamic((6, 5), None),
        ]);
        data.dirty = false;
        data.dirty_cells.clear();
        data
    }

    fn copied(from: Rect, to: Rect, transposed: bool) -> OmResult<CopiedArrays> {
        sheet().copied_arrays(&CopyPath::between(from, to, transposed))
    }

    fn keys(range: Rect) -> BTreeSet<Key> {
        cells_of(range).collect()
    }

    #[test]
    fn a_copy_takes_whole_arrays_along() {
        let all = copied(rect((1, 1), (8, 5)), rect((11, 1), (18, 5)), false).expect("copy");
        assert_eq!(
            all.formulas,
            [
                ArrayFormula {
                    anchor: (12, 2),
                    kind: ArrayKind::Fixed(rect((12, 2), (13, 3))),
                },
                ArrayFormula {
                    anchor: (12, 5),
                    kind: ArrayKind::Fixed(rect((12, 5), (12, 5))),
                },
                ArrayFormula {
                    anchor: (16, 2),
                    kind: ArrayKind::Dynamic(Some(rect((16, 2), (18, 2)))),
                },
                ArrayFormula {
                    anchor: (16, 5),
                    kind: ArrayKind::Dynamic(None),
                },
            ]
        );
        assert!(all.awaiting.is_empty());
        assert_eq!(all.results.len(), 9);

        // The formula of one cell goes to each cell of the destination.
        let filled = copied(rect((2, 5), (2, 5)), rect((3, 5), (4, 6)), false).expect("copy");
        assert_eq!(filled.formulas.len(), 4);
        assert_eq!(filled.results, keys(rect((3, 5), (4, 6))));
    }

    #[test]
    fn a_copy_of_a_part_of_an_array_is_refused_and_one_of_results_has_values() {
        for (from, transposed) in [
            (rect((2, 2), (2, 3)), false),
            (rect((3, 3), (3, 3)), false),
            (rect((2, 2), (3, 3)), true),
        ] {
            let to = rect((20, 20), (19 + from.height(), 19 + from.width()));
            let error = copied(from, to, transposed).expect_err("a part of an array");
            assert_eq!(error.code, OmErrorCode::Unsupported, "{from:?}");
            assert!(error.message.contains("R2C2"), "{error:?}");
        }

        // A formula with some of its results fills all of them again.
        let part = copied(rect((6, 2), (7, 2)), rect((6, 8), (7, 8)), false).expect("copy");
        assert_eq!(part.formulas.len(), 1);
        assert_eq!(part.formulas[0].kind, ArrayKind::Dynamic(None));
        assert_eq!(part.awaiting, BTreeSet::from([(7, 8)]));
        let turned = copied(rect((6, 2), (8, 2)), rect((20, 1), (20, 3)), true).expect("copy");
        assert_eq!(turned.formulas[0].anchor, (20, 1));
        assert_eq!(turned.awaiting, keys(rect((20, 2), (20, 3))));

        let results = copied(rect((7, 2), (8, 2)), rect((7, 8), (8, 8)), false).expect("copy");
        assert_eq!(results, CopiedArrays::default());
    }

    #[test]
    fn arrays_are_replaced_as_a_whole() {
        let data = sheet();
        let check = |areas: &[Rect]| {
            let replaced = ReplacedCells::Areas(areas);
            let by_area = data.ensure_arrays_are_replaceable(replaced, "edit");
            let keys = areas.iter().copied().flat_map(cells_of).collect();
            let by_key = data.ensure_arrays_are_replaceable(ReplacedCells::Keys(&keys), "edit");
            assert_eq!(by_area, by_key, "{areas:?}");
            by_area.map_err(|error| error.message)
        };
        for areas in [
            vec![rect((2, 2), (3, 3))],
            vec![rect((1, 1), (9, 9))],
            vec![rect((2, 2), (3, 2)), rect((2, 3), (3, 3))],
            vec![rect((6, 2), (6, 2))],
            vec![rect((6, 2), (7, 2))],
            vec![rect((2, 5), (2, 5))],
            vec![rect((4, 1), (5, 9))],
        ] {
            check(&areas).expect("whole arrays");
        }
        assert_eq!(
            check(&[rect((3, 1), (3, 9))]).expect_err("a part"),
            "cannot edit legacy array cell R3C2; formula group anchor is R2C2"
        );
        assert_eq!(
            check(&[rect((8, 1), (8, 9))]).expect_err("a result"),
            "cannot edit spill child R8C2; spill anchor is R6C2"
        );
    }

    #[test]
    fn emptying_and_cutting_take_arrays_away() {
        let mut data = sheet();
        data.cells
            .get_mut(&(3, 3))
            .expect("array cell")
            .style_id
            .replace(StyleId(4));
        // The results of the formula in B6 go with it, also those outside the range.
        assert!(data.empty_cells(&[rect((2, 2), (6, 3))]));
        assert_eq!(
            data.cells.keys().copied().collect::<Vec<_>>(),
            [(2, 5), (3, 3), (6, 5)]
        );
        assert_eq!(data.formula_groups.len(), 1);
        assert_eq!(data.dynamic_array_formulas, BTreeSet::from([(6, 5)]));
        assert!(data.spill_ranges.is_empty() && data.spill_owners.is_empty());
        assert!(data.dirty_cells.contains(&(8, 2)));
        assert!(!data.empty_cells(&[rect((2, 2), (6, 3))]));

        let mut data = sheet();
        assert!(data.lift_arrays(rect((2, 2), (6, 3))));
        assert!(data.cells.contains_key(&(2, 2)) && data.cells.contains_key(&(6, 2)));
        assert!(!data.cells.contains_key(&(7, 2)) && !data.cells.contains_key(&(8, 2)));
        assert_eq!(data.formula_groups.len(), 1);
        assert_eq!(data.dynamic_array_formulas, BTreeSet::from([(6, 5)]));
        assert!(!data.lift_arrays(rect((2, 2), (6, 3))));
    }

    #[test]
    fn only_arrays_of_one_cell_move_cell_by_cell() {
        let data = sheet();
        let single = data
            .single_cell_arrays(|range| range.col_first == 5)
            .expect("single cells");
        assert_eq!(
            single,
            BTreeMap::from([
                ((2, 5), ArrayKind::Fixed(rect((2, 5), (2, 5)))),
                ((6, 5), ArrayKind::Dynamic(None)),
            ])
        );
        for row in [2, 6] {
            let error = data
                .single_cell_arrays(|range| range.row_first == row && range.col_first == 2)
                .expect_err("several cells");
            assert_eq!(error.code, OmErrorCode::InvalidState);
        }
    }
}
