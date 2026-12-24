//! What each formula read when it was calculated, so that a later calculation finds the formulas
//! that a change concerns.
//!
//! The reads are those that happened, not those that the text of a formula names: `SUMIF` reads
//! more cells than its last argument has, `IF` reads one of its branches, and `INDIRECT` reads
//! what a text says. As long as none of these cells changes, the formula takes the same way
//! through the same cells to the same result.

use office_common::{ExcelLimits, Rect, SheetId};
use std::collections::{BTreeMap, BTreeSet, HashMap};

use excel_model::RectIndex;

/// A formula cell: its worksheet, row, and column.
pub(crate) type FormulaKey = (SheetId, u32, u32);

/// Areas that one formula reads before they are put together into one for each worksheet.
const MAX_AREAS_READ: usize = 64;

/// What one formula read.
#[derive(Clone, Debug, Default, PartialEq)]
pub(crate) struct FormulaReads {
    areas: Vec<(SheetId, Rect)>,
    /// Whether the result can be another one although every cell stays as it is, like the result
    /// of `NOW()` or one that leaves out hidden rows.
    is_open: bool,
}

impl FormulaReads {
    pub(crate) fn clear(&mut self) {
        self.areas.clear();
        self.is_open = false;
    }

    /// Such a formula is always calculated, whatever it reads.
    pub(crate) fn mark_open(&mut self) {
        self.areas.clear();
        self.is_open = true;
    }

    /// Adds an area. Cells that are read one after the other become one area.
    pub(crate) fn add(&mut self, sheet: SheetId, rect: Rect) {
        if self.is_open {
            return;
        }
        let is_known = |(known, area): &(SheetId, Rect)| *known == sheet && covers(area, &rect);
        if self.areas.iter().rev().take(8).any(is_known) {
            return;
        }
        match self.areas.last_mut() {
            Some((last_sheet, last)) if *last_sheet == sheet && follows(last, &rect) => {
                *last = last.bounding(&rect);
                self.join_rows();
            }
            _ => self.areas.push((sheet, rect)),
        }
        if self.areas.len() > MAX_AREAS_READ {
            let mut all = BTreeMap::<SheetId, Rect>::new();
            for (sheet, rect) in self.areas.drain(..) {
                all.entry(sheet)
                    .and_modify(|area| *area = area.bounding(&rect))
                    .or_insert(rect);
            }
            self.areas.extend(all);
        }
    }

    /// Joins the last area with the one before it when it is the next row of that.
    fn join_rows(&mut self) {
        if let [.., (above_sheet, above), (sheet, below)] = self.areas.as_mut_slice()
            && above_sheet == sheet
            && (above.col_first, above.col_last) == (below.col_first, below.col_last)
            && above.row_last.checked_add(1) == Some(below.row_first)
        {
            above.row_last = below.row_last;
            self.areas.pop();
        }
    }
}

fn covers(area: &Rect, other: &Rect) -> bool {
    area.contains(other.row_first, other.col_first) && area.contains(other.row_last, other.col_last)
}

/// Whether two areas make a larger one, with `next` below or right of `area`.
fn follows(area: &Rect, next: &Rect) -> bool {
    let is_below = (area.col_first, area.col_last) == (next.col_first, next.col_last)
        && area.row_last.checked_add(1) == Some(next.row_first);
    let is_right = (area.row_first, area.row_last) == (next.row_first, next.row_last)
        && area.col_last.checked_add(1) == Some(next.col_first);
    is_below || is_right
}

/// Rows of a column, from the first to the last.
type Rows = (u32, u32);

/// Cells of columns as rows that follow each other.
#[derive(Clone, Debug, Default)]
pub(crate) struct CellRows {
    /// The rows of each column in order, with a gap between any two of them.
    columns: BTreeMap<(SheetId, u32), Vec<Rows>>,
    len: usize,
}

impl CellRows {
    pub(crate) fn len(&self) -> usize {
        self.len
    }

    pub(crate) fn contains(&self, (sheet, row, column): FormulaKey) -> bool {
        self.columns.get(&(sheet, column)).is_some_and(|rows| {
            let after = rows.partition_point(|(first, _)| *first <= row);
            after > 0 && rows[after - 1].1 >= row
        })
    }

    /// Adds rows of a column and returns those that are new.
    pub(crate) fn add(&mut self, sheet: SheetId, column: u32, (first, last): Rows) -> Vec<Rows> {
        let rows = self.columns.entry((sheet, column)).or_default();
        // The rows from `start` on touch the added ones, up to `end`.
        let start = rows.partition_point(|known| known.1.saturating_add(1) < first);
        let end = start + rows[start..].partition_point(|known| known.0 <= last.saturating_add(1));
        let mut new = Vec::new();
        let mut next = first;
        for &(known_first, known_last) in &rows[start..end] {
            if next < known_first {
                new.push((next, known_first - 1));
            }
            next = next.max(known_last.saturating_add(1));
        }
        if next <= last {
            new.push((next, last));
        }
        if new.is_empty() {
            return new;
        }
        self.len += new
            .iter()
            .map(|(first, last)| (last - first) as usize + 1)
            .sum::<usize>();
        let joined = match rows[start..end] {
            [] => (first, last),
            [begin, ..] => (first.min(begin.0), last.max(rows[end - 1].1)),
        };
        rows.splice(start..end, [joined]);
        new
    }

    /// Whether one of the cells is in an area.
    pub(crate) fn overlaps(&self, sheet: SheetId, area: Rect) -> bool {
        let columns = self
            .columns
            .range((sheet, area.col_first)..=(sheet, area.col_last));
        columns.into_iter().any(|(_, rows)| {
            let after = rows.partition_point(|(first, _)| *first <= area.row_last);
            after > 0 && rows[after - 1].1 >= area.row_first
        })
    }

    pub(crate) fn areas(&self) -> Vec<(SheetId, Rect)> {
        let area = |(sheet, column, (row_first, row_last))| {
            let area = Rect {
                row_first,
                row_last,
                col_first: column,
                col_last: column,
            };
            (sheet, area)
        };
        self.iter().map(area).collect()
    }

    /// The worksheet, the column, and the rows of each piece.
    pub(crate) fn iter(&self) -> impl Iterator<Item = (SheetId, u32, Rows)> {
        self.columns.iter().flat_map(|(&(sheet, column), rows)| {
            rows.iter().map(move |&rows| (sheet, column, rows))
        })
    }
}

/// The areas that formulas of a run may read together.
const MAX_RUN_AREAS: usize = 8;

/// The worksheet, the column, and the first row of a run.
type RunKey = (SheetId, u32, u32);

/// The formulas of cells below each other. A formula that is filled down a column reads the same
/// cells as seen from its own, so that one run stands for all of them.
#[derive(Clone, Debug)]
struct Run {
    row_last: u32,
    is_open: bool,
    areas: Vec<RunArea>,
}

/// An area that the formula of `row` reads. Those of the other rows read none of it, or the same
/// area with one or both of its ends as many rows away as the formulas are from each other.
#[derive(Clone, Copy, Debug)]
struct RunArea {
    sheet: SheetId,
    rect: Rect,
    row: u32,
    moves: Option<Moves>,
}

/// Which ends of an area move with the formula.
#[derive(Clone, Copy, Debug, PartialEq)]
struct Moves {
    first: bool,
    last: bool,
}

impl RunArea {
    fn new(row: u32, &(sheet, rect): &(SheetId, Rect)) -> Self {
        Self {
            sheet,
            rect,
            row,
            moves: None,
        }
    }

    /// The first and last row that the formula of a row reads, which may lie outside the grid.
    fn rows_read_by(&self, row: u32) -> Option<(i64, i64)> {
        let away = i64::from(row) - i64::from(self.row);
        let moves = match self.moves {
            Some(moves) => moves,
            None if away == 0 => Moves {
                first: false,
                last: false,
            },
            None => return None,
        };
        let end = |row: u32, moves: bool| i64::from(row) + if moves { away } else { 0 };
        Some((
            end(self.rect.row_first, moves.first),
            end(self.rect.row_last, moves.last),
        ))
    }

    /// Whether the formula of a row is known to read the area.
    fn covers(&self, row: u32, (sheet, rect): &(SheetId, Rect)) -> bool {
        self.sheet == *sheet
            && self.rect.col_first <= rect.col_first
            && rect.col_last <= self.rect.col_last
            && self.rows_read_by(row).is_some_and(|(first, last)| {
                first <= i64::from(rect.row_first) && i64::from(rect.row_last) <= last
            })
    }

    /// How the ends move if the formula of another row reads `rect` in the place of this area.
    fn moves_to(&self, row: u32, (sheet, rect): &(SheetId, Rect)) -> Option<Moves> {
        if self.moves.is_some()
            || self.row == row
            || self.sheet != *sheet
            || (self.rect.col_first, self.rect.col_last) != (rect.col_first, rect.col_last)
        {
            return None;
        }
        let away = i64::from(row) - i64::from(self.row);
        let moves = |from: u32, to: u32| match i64::from(to) - i64::from(from) {
            0 => Some(false),
            distance if distance == away => Some(true),
            _ => None,
        };
        Some(Moves {
            first: moves(self.rect.row_first, rect.row_first)?,
            last: moves(self.rect.row_last, rect.row_last)?,
        })
    }

    /// An area with everything that the formulas of some rows read.
    fn bounds(&self, rows: Rows) -> Rect {
        let ends = [rows.0, rows.1].map(|row| self.rows_read_by(row));
        let [Some(from), Some(to)] = ends else {
            return self.rect;
        };
        let row = |row: i64| row.clamp(1, i64::from(ExcelLimits::MAX_ROW_INDEX)) as u32;
        Rect {
            row_first: row(from.0.min(to.0)),
            row_last: row(from.1.max(to.1)),
            ..self.rect
        }
    }

    /// The rows among `rows` whose formulas read something of `changed`.
    fn readers(&self, rows: Rows, changed: &Rect) -> Option<Rows> {
        if self.rect.col_first > changed.col_last || self.rect.col_last < changed.col_first {
            return None;
        }
        let Some(moves) = self.moves else {
            let is_read = (rows.0..=rows.1).contains(&self.row) && self.rect.overlaps(changed);
            return is_read.then_some((self.row, self.row));
        };
        let (mut first, mut last) = (i64::from(rows.0), i64::from(rows.1));
        // The first row read must not be below the changed ones, and the last not above them.
        let room_below = i64::from(changed.row_last) - i64::from(self.rect.row_first);
        let room_above = i64::from(changed.row_first) - i64::from(self.rect.row_last);
        if moves.first {
            last = last.min(i64::from(self.row) + room_below);
        } else if room_below < 0 {
            return None;
        }
        if moves.last {
            first = first.max(i64::from(self.row) + room_above);
        } else if room_above > 0 {
            return None;
        }
        (first <= last).then_some((first as u32, last as u32))
    }
}

impl Run {
    fn new(row: u32, reads: &FormulaReads) -> Self {
        Self {
            row_last: row,
            is_open: reads.is_open,
            areas: reads
                .areas
                .iter()
                .map(|area| RunArea::new(row, area))
                .collect(),
        }
    }

    fn covers(&self, row: u32, reads: &FormulaReads) -> bool {
        self.is_open == reads.is_open
            && reads.areas.iter().enumerate().all(|(place, area)| {
                // The formulas of a run mostly read their areas in the same order.
                let same_place = self.areas.get(place);
                same_place.is_some_and(|known| known.covers(row, area))
                    || self.areas.iter().any(|known| known.covers(row, area))
            })
    }

    /// Takes in the formula of a row next to those of the run, if what it reads is like what they
    /// read.
    fn take_in(&mut self, row: u32, reads: &FormulaReads) -> bool {
        if self.is_open != reads.is_open {
            return false;
        }
        if self.covers(row, reads) {
            return true;
        }
        let is_like_known = |area: &(SheetId, Rect)| {
            let mut known = self.areas.iter();
            known.any(|known| known.covers(row, area) || known.moves_to(row, area).is_some())
        };
        let others = reads.areas.iter().filter(|area| !is_like_known(area));
        let others = others.count();
        // Every formula of a run counts as a reader of what the run reads.
        let is_unlike = 2 * others > reads.areas.len();
        if is_unlike || (others > 0 && self.areas.len() + others > MAX_RUN_AREAS) {
            return false;
        }
        for area in &reads.areas {
            if self.areas.iter().any(|known| known.covers(row, area)) {
                continue;
            }
            let like = self
                .areas
                .iter_mut()
                .find_map(|known| known.moves_to(row, area).map(|moves| (known, moves)));
            match like {
                Some((known, moves)) => known.moves = Some(moves),
                None => self.areas.push(RunArea::new(row, area)),
            }
        }
        true
    }
}

/// What the formulas of a workbook read.
#[derive(Clone, Debug, Default)]
pub(crate) struct Dependencies {
    runs: BTreeMap<RunKey, Run>,
    /// The runs with formulas whose results can change by themselves.
    open: BTreeSet<RunKey>,
    /// How many formulas are in the runs.
    len: usize,
    /// The runs by what they read, once somebody has asked for them. A run may have changed since,
    /// so that its own areas count.
    readers: Option<HashMap<SheetId, RunIndex>>,
}

/// The runs that read a worksheet, by an area with all that they read.
#[derive(Clone, Debug, Default)]
struct RunIndex {
    sorted: RectIndex<RunKey>,
    sorted_len: usize,
    /// Those that came after the others were sorted.
    others: Vec<(Rect, RunKey)>,
}

impl Dependencies {
    pub(crate) fn len(&self) -> usize {
        self.len
    }

    /// The run that has a formula.
    fn run_of(&self, (sheet, row, column): FormulaKey) -> Option<(RunKey, &Run)> {
        let (key, run) = self
            .runs
            .range((sheet, column, 0)..=(sheet, column, row))
            .next_back()?;
        (run.row_last >= row).then_some((*key, run))
    }

    fn insert_run(&mut self, key: RunKey, run: Run) {
        if run.is_open {
            self.open.insert(key);
        }
        self.runs.insert(key, run);
        self.show_run(key);
    }

    fn remove_run(&mut self, key: RunKey) -> Option<Run> {
        self.open.remove(&key);
        self.runs.remove(&key)
    }

    /// Makes a new or changed run known to those who look for what reads a cell.
    fn show_run(&mut self, key: RunKey) {
        let Some(readers) = &mut self.readers else {
            return;
        };
        let Some(run) = self.runs.get(&key) else {
            return;
        };
        for area in &run.areas {
            let index = readers.entry(area.sheet).or_default();
            index.others.push((area.bounds((key.2, run.row_last)), key));
        }
    }

    /// Keeps what a formula read, in the place of what it read before.
    pub(crate) fn record(&mut self, key: FormulaKey, reads: &FormulaReads) {
        let (sheet, row, column) = key;
        // A formula that comes after the last one of its column belongs to the run before it.
        let before = self
            .runs
            .range_mut((sheet, column, 0)..=(sheet, column, row))
            .next_back();
        let before = before.map(|(key, run)| (*key, run));
        if let Some((run_key, run)) = before {
            if run.row_last >= row {
                if run.covers(row, reads) {
                    return;
                }
                self.remove(key);
                return self.record(key, reads);
            }
            if run.row_last + 1 == row && run.take_in(row, reads) {
                run.row_last = row;
                self.len += 1;
                self.show_run(run_key);
                return;
            }
        }
        // Formulas can also be calculated from the last row up.
        let below = (sheet, column, row + 1);
        if let Some(run) = self.runs.get_mut(&below)
            && run.take_in(row, reads)
            && let Some(run) = self.remove_run(below)
        {
            self.len += 1;
            self.insert_run((sheet, column, row), run);
            return;
        }
        self.len += 1;
        self.insert_run((sheet, column, row), Run::new(row, reads));
    }

    /// Forgets a formula.
    pub(crate) fn remove(&mut self, key: FormulaKey) {
        let Some((run_key, _)) = self.run_of(key) else {
            return;
        };
        let Some(run) = self.remove_run(run_key) else {
            return;
        };
        let (sheet, row, column) = key;
        self.len -= 1;
        if run.row_last > row {
            self.insert_run((sheet, column, row + 1), run.clone());
        }
        if run_key.2 < row {
            let row_last = row - 1;
            self.insert_run(run_key, Run { row_last, ..run });
        }
    }

    /// The formulas whose results can change by themselves.
    pub(crate) fn open_formulas(&self) -> impl Iterator<Item = (SheetId, u32, Rows)> {
        self.open.iter().filter_map(|key| {
            let run = self.runs.get(key)?;
            Some((key.0, key.1, (key.2, run.row_last)))
        })
    }

    /// The formulas that read something of an area: their worksheet, column, and rows.
    pub(crate) fn readers(&mut self, sheet: SheetId, area: Rect) -> Vec<(SheetId, u32, Rows)> {
        let runs = &self.runs;
        let all = self.readers.get_or_insert_with(|| {
            let mut areas = HashMap::<SheetId, Vec<(Rect, RunKey)>>::new();
            for (key, run) in runs {
                for area in &run.areas {
                    let area = (area.sheet, area.bounds((key.2, run.row_last)));
                    areas.entry(area.0).or_default().push((area.1, *key));
                }
            }
            let index = |others: Vec<_>| RunIndex {
                others,
                ..RunIndex::default()
            };
            areas
                .into_iter()
                .map(|(sheet, areas)| (sheet, index(areas)))
                .collect()
        });
        let Some(index) = all.get_mut(&sheet) else {
            return Vec::new();
        };
        if index.others.len() > 64 + index.sorted_len / 4 {
            let mut areas = Vec::new();
            for (key, run) in runs {
                let read = run.areas.iter().filter(|area| area.sheet == sheet);
                areas.extend(read.map(|area| (area.bounds((key.2, run.row_last)), *key)));
            }
            index.others.clear();
            index.sorted_len = areas.len();
            index.sorted = RectIndex::new(areas);
        }
        let others = index.others.iter();
        let others = others.filter(|(read, _)| read.overlaps(&area));
        let mut keys = index
            .sorted
            .overlapping(area)
            .into_iter()
            .chain(others.map(|(_, key)| key))
            .copied()
            .collect::<Vec<_>>();
        keys.sort_unstable();
        keys.dedup();
        let mut readers = Vec::new();
        for key in keys {
            let Some(run) = runs.get(&key) else {
                continue;
            };
            let rows = (key.2, run.row_last);
            let read = run.areas.iter().filter(|area| area.sheet == sheet);
            let read = read.filter_map(|read| read.readers(rows, &area));
            readers.extend(read.map(|rows| (key.0, key.1, rows)));
        }
        readers
    }

    /// Adds the formulas that read something of `changed`, those that read these, and so on, to
    /// `formulas`. Returns `false` once there are more than `limit` of them.
    pub(crate) fn add_readers(
        &mut self,
        mut changed: Vec<(SheetId, Rect)>,
        formulas: &mut CellRows,
        limit: usize,
    ) -> bool {
        while let Some((sheet, area)) = changed.pop() {
            for (sheet, column, rows) in self.readers(sheet, area) {
                for (row_first, row_last) in formulas.add(sheet, column, rows) {
                    let area = Rect {
                        row_first,
                        row_last,
                        col_first: column,
                        col_last: column,
                    };
                    changed.push((sheet, area));
                }
            }
            if formulas.len() > limit {
                return false;
            }
        }
        true
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const HERE: SheetId = SheetId(1);
    const THERE: SheetId = SheetId(2);

    fn area(row_first: u32, row_last: u32, col_first: u32, col_last: u32) -> Rect {
        Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        }
    }

    fn reads(areas: &[(SheetId, Rect)]) -> FormulaReads {
        let mut reads = FormulaReads::default();
        for (sheet, rect) in areas {
            reads.add(*sheet, *rect);
        }
        reads
    }

    /// Numbers that look random and are the same in every run.
    struct Draws(u32);

    impl Draws {
        fn below(&mut self, limit: u32) -> u32 {
            self.0 ^= self.0 << 13;
            self.0 ^= self.0 >> 17;
            self.0 ^= self.0 << 5;
            self.0 % limit
        }
    }

    #[test]
    fn cells_read_one_after_the_other_are_one_area() {
        let cell = |row, column| (HERE, Rect::single_cell(row, column));
        let rows = (3..6).flat_map(|row| (2..5).map(move |column| cell(row, column)));
        assert_eq!(
            reads(&rows.collect::<Vec<_>>()).areas,
            [(HERE, area(3, 5, 2, 4))]
        );
        // Cells of an area that is known add nothing.
        let sum = [(HERE, area(1, 9, 1, 1)), cell(4, 1), cell(5, 1), cell(1, 7)];
        assert_eq!(reads(&sum).areas, [sum[0], sum[3]]);
        // So many cells here and there become one area for each worksheet.
        let mut many = (0..200)
            .map(|index| cell(2 + index * 3, 1 + index % 5))
            .collect::<Vec<_>>();
        many.push((THERE, area(1, 1, 1, 1)));
        let many = reads(&many);
        assert!(many.areas.len() <= MAX_AREAS_READ);
        assert!(many.areas.contains(&(THERE, area(1, 1, 1, 1))));
    }

    #[test]
    fn one_run_stands_for_a_formula_filled_down() {
        let mut dependencies = Dependencies::default();
        for row in 2..=1_000 {
            // =A2*$F$1+SUM(B$2:B2)
            let read = [
                (HERE, area(row, row, 1, 1)),
                (THERE, area(1, 1, 6, 6)),
                (HERE, area(2, row, 2, 2)),
            ];
            dependencies.record((HERE, row, 3), &reads(&read));
        }
        assert_eq!(dependencies.runs.len(), 1);
        assert_eq!(dependencies.len(), 999);
        let of = |dependencies: &mut Dependencies, sheet, row, column| {
            dependencies.readers(sheet, Rect::single_cell(row, column))
        };
        assert_eq!(of(&mut dependencies, HERE, 7, 1), [(HERE, 3, (7, 7))]);
        assert_eq!(of(&mut dependencies, HERE, 7, 2), [(HERE, 3, (7, 1_000))]);
        assert_eq!(of(&mut dependencies, THERE, 1, 6), [(HERE, 3, (2, 1_000))]);
        assert!(of(&mut dependencies, HERE, 1, 6).is_empty());

        // One formula of them becomes another one.
        let other = reads(&[(HERE, area(5, 5, 9, 9))]);
        dependencies.record((HERE, 7, 3), &other);
        assert!(of(&mut dependencies, HERE, 7, 1).is_empty());
        assert_eq!(of(&mut dependencies, HERE, 8, 1), [(HERE, 3, (8, 8))]);
        assert_eq!(of(&mut dependencies, HERE, 5, 9), [(HERE, 3, (7, 7))]);
        dependencies.remove((HERE, 7, 3));
        assert!(of(&mut dependencies, HERE, 5, 9).is_empty());
        assert_eq!(dependencies.len(), 998);

        let mut open = FormulaReads::default();
        open.mark_open();
        dependencies.record((HERE, 1_001, 3), &open);
        let open: Vec<_> = dependencies.open_formulas().collect();
        assert_eq!(open, [(HERE, 3, (1_001, 1_001))]);
    }

    #[test]
    fn readers_are_all_that_read_a_changed_cell() {
        let mut draws = Draws(11);
        let mut dependencies = Dependencies::default();
        let mut expected = BTreeMap::<FormulaKey, Vec<(SheetId, Rect)>>::new();
        for step in 0..6_000 {
            let column = 10 + draws.below(4);
            let row = match step {
                // First down the columns, then up, and then anywhere.
                0..1_000 => 2 + step / 4,
                1_000..2_000 => 600 - step / 4,
                _ => 2 + draws.below(500),
            };
            let key = (HERE, row, if step < 2_000 { 10 + step % 4 } else { column });
            if draws.below(5) == 0 && step >= 2_000 {
                dependencies.remove(key);
                expected.remove(&key);
            } else {
                let mut areas = vec![(HERE, area(row, row, 1, 1 + key.2 % 3))];
                if draws.below(4) == 0 {
                    areas.push((THERE, area(1 + draws.below(3), 40, 2, 2)));
                }
                if draws.below(3) == 0 {
                    areas.push((HERE, area(1, row, 5, 5)));
                }
                if draws.below(30) == 0 {
                    areas.push((THERE, area(row, row + draws.below(9), 7, 8)));
                }
                dependencies.record(key, &reads(&areas));
                expected.insert(key, areas);
            }
            if step % 40 != 0 {
                continue;
            }
            assert_eq!(dependencies.len(), expected.len());
            let sheet = if draws.below(2) == 0 { HERE } else { THERE };
            let (row, column) = (1 + draws.below(510), 1 + draws.below(9));
            let changed = area(row, row + draws.below(3), column, column);
            let mut found = CellRows::default();
            for (sheet, column, rows) in dependencies.readers(sheet, changed) {
                found.add(sheet, column, rows);
            }
            for (key, areas) in &expected {
                let is_reader = areas
                    .iter()
                    .any(|(read, area)| *read == sheet && area.overlaps(&changed));
                // More may be found, but nothing may be missing.
                assert!(!is_reader || found.contains(*key), "{key:?} {changed:?}");
            }
            for (sheet, column, rows) in found.iter() {
                for row in rows.0..=rows.1 {
                    assert!(expected.contains_key(&(sheet, row, column)));
                }
            }
        }
    }

    #[test]
    fn rows_are_kept_once() {
        let mut draws = Draws(5);
        let mut rows = CellRows::default();
        let mut expected = BTreeSet::new();
        for _ in 0..2_000 {
            let first = 1 + draws.below(900);
            let last = first + draws.below(6);
            let new = rows.add(HERE, 4, (first, last));
            let new = new.into_iter().flat_map(|(first, last)| first..=last);
            let added = (first..=last).filter(|row| expected.insert(*row));
            assert!(new.eq(added.collect::<Vec<_>>()));
            assert_eq!(rows.len(), expected.len());
        }
        for row in 0..910 {
            assert_eq!(rows.contains((HERE, row, 4)), expected.contains(&row));
            let area = area(row.max(1), row + 3, 2, 5);
            let overlaps = expected.range(row.max(1)..=row + 3).next().is_some();
            assert_eq!(rows.overlaps(HERE, area), overlaps);
        }
        let pieces: Vec<_> = rows.iter().map(|(_, _, rows)| rows).collect();
        assert!(pieces.windows(2).all(|pair| pair[0].1 + 1 < pair[1].0));
        assert!(!rows.contains((THERE, 5, 4)) && !rows.contains((HERE, 5, 5)));
    }

    #[test]
    fn a_change_reaches_the_readers_of_its_readers() {
        let mut dependencies = Dependencies::default();
        for row in 2..=500 {
            // C has a running total, D doubles it, and E1 has a sum of D.
            let total = [
                (HERE, area(row - 1, row - 1, 3, 3)),
                (HERE, area(row, row, 2, 2)),
            ];
            dependencies.record((HERE, row, 3), &reads(&total));
            let double = [(HERE, area(row, row, 3, 3))];
            dependencies.record((HERE, row, 4), &reads(&double));
        }
        dependencies.record((HERE, 1, 5), &reads(&[(HERE, area(2, 500, 4, 4))]));
        let mut formulas = CellRows::default();
        let changed = vec![(HERE, Rect::single_cell(400, 2))];
        assert!(dependencies.add_readers(changed.clone(), &mut formulas, 1_000));
        let found: Vec<_> = formulas.iter().collect();
        assert_eq!(
            found,
            [
                (HERE, 3, (400, 500)),
                (HERE, 4, (400, 500)),
                (HERE, 5, (1, 1))
            ]
        );
        assert!(!dependencies.add_readers(changed, &mut CellRows::default(), 50));
    }
}
