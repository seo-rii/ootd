//! The way that copied cells take: which cells of the destination get which cells of the source.
//!
//! The rows and columns that are copied need not follow each other, for a filter hides some, or a
//! range has several areas. They come without gaps, as a block. Where the destination is larger,
//! it gets the block several times.

use office_common::Rect;

type Key = (u32, u32);

/// Rows or columns of the source that follow each other, with their place in the block, from zero.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Run {
    first: u32,
    last: u32,
    place: u32,
}

/// The rows or the columns of the source.
#[derive(Debug, Clone, PartialEq, Eq)]
struct Lines {
    runs: Vec<Run>,
    count: u32,
}

impl Lines {
    fn new(spans: &[(u32, u32)]) -> Self {
        let mut runs = Vec::<Run>::new();
        let mut count = 0;
        for &(first, last) in spans {
            match runs.last_mut() {
                Some(run) if run.last + 1 == first => run.last = last,
                _ => runs.push(Run {
                    first,
                    last,
                    place: count,
                }),
            }
            count += last - first + 1;
        }
        Self { runs, count }
    }

    /// The line at a place of the block.
    fn at(&self, place: u32) -> u32 {
        let next = self.runs.partition_point(|run| run.place <= place);
        let run = self.runs[next - 1];
        run.first + (place - run.place)
    }

    fn place(&self, line: u32) -> Option<u32> {
        let mut runs = self.runs.iter();
        let run = runs.find(|run| (run.first..=run.last).contains(&line))?;
        Some(run.place + line - run.first)
    }

    /// Whether the lines from `first` to `last` are all there, one after the other.
    fn has_all(&self, first: u32, last: u32) -> bool {
        let mut runs = self.runs.iter();
        runs.any(|run| run.first <= first && last <= run.last)
    }

    /// Where the lines from `first` to `last` are in a destination of `size` lines. What fills it
    /// without gaps is one span when the repetitions may be joined.
    fn spans(&self, (first, last): (u32, u32), size: u32, joins: bool) -> Vec<(u32, u32)> {
        let mut parts = Vec::<(u32, u32)>::new();
        for run in &self.runs {
            let (first, last) = (first.max(run.first), last.min(run.last));
            if first > last {
                continue;
            }
            let (start, end) = (run.place + first - run.first, run.place + last - run.first);
            match parts.last_mut() {
                Some(part) if part.1 + 1 == start => part.1 = end,
                _ => parts.push((start, end)),
            }
        }
        if joins && parts == [(0, self.count - 1)] {
            return vec![(0, size - 1)];
        }
        let blocks = (0..size / self.count).map(|block| block * self.count);
        let moved = |by| {
            parts
                .iter()
                .map(move |(first, last)| (first + by, last + by))
        };
        blocks.flat_map(moved).collect()
    }
}

/// Which cells of the destination get which cells of the source.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CopyPath {
    rows: Lines,
    columns: Lines,
    target: Rect,
    transpose: bool,
}

impl CopyPath {
    /// The way from rows and columns, each given as spans in their order, to a destination that is
    /// a multiple of them.
    pub fn new(rows: &[(u32, u32)], columns: &[(u32, u32)], target: Rect, transpose: bool) -> Self {
        let path = Self {
            rows: Lines::new(rows),
            columns: Lines::new(columns),
            target,
            transpose,
        };
        let (height, width) = path.block();
        debug_assert!(target.height().is_multiple_of(height));
        debug_assert!(target.width().is_multiple_of(width));
        path
    }

    /// The way from one range to another one that is as large, or a multiple of it.
    pub fn between(source: Rect, target: Rect, transpose: bool) -> Self {
        Self::new(
            &[(source.row_first, source.row_last)],
            &[(source.col_first, source.col_last)],
            target,
            transpose,
        )
    }

    pub fn target(&self) -> Rect {
        self.target
    }

    pub fn is_transposed(&self) -> bool {
        self.transpose
    }

    /// The rows and columns of what is copied, as it lies in the destination.
    pub fn block(&self) -> (u32, u32) {
        if self.transpose {
            (self.columns.count, self.rows.count)
        } else {
            (self.rows.count, self.columns.count)
        }
    }

    /// The cell of the source that a cell of the destination gets.
    pub fn source_key(&self, (row, column): Key) -> Key {
        let (height, width) = self.block();
        let row = (row - self.target.row_first) % height;
        let column = (column - self.target.col_first) % width;
        if self.transpose {
            (self.rows.at(column), self.columns.at(row))
        } else {
            (self.rows.at(row), self.columns.at(column))
        }
    }

    /// Whether a cell of the source is copied.
    pub fn has(&self, (row, column): Key) -> bool {
        self.rows.place(row).is_some() && self.columns.place(column).is_some()
    }

    /// Whether all cells of a range of the source are copied.
    pub fn has_whole(&self, range: Rect) -> bool {
        self.rows.has_all(range.row_first, range.row_last)
            && self.columns.has_all(range.col_first, range.col_last)
    }

    /// The cells of the destination that get a cell of the source.
    pub fn target_keys(&self, (row, column): Key) -> Vec<Key> {
        let cells = self.parts(Rect::single_cell(row, column), false);
        let keys = cells.iter().map(|cell| (cell.row_first, cell.col_first));
        keys.collect()
    }

    /// The parts of the destination that get cells of a range of the source, as few as they can be.
    pub fn target_ranges(&self, range: Rect) -> Vec<Rect> {
        self.parts(range, true)
    }

    /// The copies of a range of the source, each for itself.
    pub fn target_copies(&self, range: Rect) -> Vec<Rect> {
        self.parts(range, false)
    }

    fn parts(&self, range: Rect, joins: bool) -> Vec<Rect> {
        let rows = (range.row_first, range.row_last);
        let columns = (range.col_first, range.col_last);
        let (height, width) = (self.target.height(), self.target.width());
        let (rows, columns) = if self.transpose {
            (
                self.columns.spans(columns, height, joins),
                self.rows.spans(rows, width, joins),
            )
        } else {
            (
                self.rows.spans(rows, height, joins),
                self.columns.spans(columns, width, joins),
            )
        };
        let (row, column) = (self.target.row_first, self.target.col_first);
        let part = |(first, last): (u32, u32), (left, right): (u32, u32)| Rect {
            row_first: row + first,
            row_last: row + last,
            col_first: column + left,
            col_last: column + right,
        };
        let parts = rows.iter();
        let parts = parts.flat_map(|rows| columns.iter().map(|columns| part(*rows, *columns)));
        parts.collect()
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

    #[test]
    fn a_larger_destination_gets_the_block_again_and_again() {
        // B2:C3 to E5:H10
        let path = CopyPath::between(rect(2, 2, 3, 3), rect(5, 5, 10, 8), false);
        assert_eq!(path.block(), (2, 2));
        assert_eq!(path.source_key((5, 5)), (2, 2));
        assert_eq!(path.source_key((8, 8)), (3, 3));
        assert_eq!(path.source_key((9, 7)), (2, 2));
        assert_eq!(
            path.target_keys((3, 2)),
            [(6, 5), (6, 7), (8, 5), (8, 7), (10, 5), (10, 7)]
        );
        // What goes through the block goes through the destination.
        assert_eq!(path.target_ranges(rect(1, 1, 9, 9)), [rect(5, 5, 10, 8)]);
        assert_eq!(
            path.target_ranges(rect(2, 3, 9, 9)),
            [rect(5, 6, 10, 6), rect(5, 8, 10, 8)]
        );
        assert_eq!(path.target_copies(rect(2, 2, 3, 3)).len(), 6);
        assert!(path.target_ranges(rect(4, 2, 9, 9)).is_empty());
        assert!(path.has((2, 3)) && !path.has((2, 4)));
    }

    #[test]
    fn a_block_that_is_turned_over_has_rows_for_columns() {
        // A1:C1 to E1:F6
        let path = CopyPath::between(rect(1, 1, 1, 3), rect(1, 5, 6, 6), true);
        assert_eq!(path.block(), (3, 1));
        assert_eq!(path.source_key((5, 6)), (1, 2));
        assert_eq!(path.target_keys((1, 3)), [(3, 5), (3, 6), (6, 5), (6, 6)]);
        assert_eq!(
            path.target_ranges(rect(1, 1, 1, 2)),
            [rect(1, 5, 2, 6), rect(4, 5, 5, 6)]
        );
    }

    #[test]
    fn rows_with_others_between_them_come_without_gaps() {
        // Rows 2, 3, 6, and 9 of A:B to D1:E4
        let rows = [(2, 2), (3, 3), (6, 6), (9, 9)];
        let path = CopyPath::new(&rows, &[(1, 2)], rect(1, 4, 4, 5), false);
        let sources = (1..=4).map(|row| path.source_key((row, 4)).0);
        assert_eq!(sources.collect::<Vec<_>>(), [2, 3, 6, 9]);
        assert_eq!(path.target_keys((6, 2)), [(3, 5)]);
        assert!(path.target_keys((5, 2)).is_empty() && !path.has((5, 2)));
        assert_eq!(path.target_ranges(rect(3, 1, 7, 1)), [rect(2, 4, 3, 4)]);
        assert_eq!(path.target_ranges(rect(1, 1, 20, 2)), [rect(1, 4, 4, 5)]);
    }
}
