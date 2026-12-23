//! Where the recorded shifts of a worksheet put its cells. A filter can leave thousands of rows to
//! delete, each block with a shift of its own, and every cell of the source looks for its place.

use office_common::{DeletedRows, ReferenceShift, StructuralAxis, StructuralShift};
use std::collections::BTreeMap;

type CellKey = (u32, u32);

enum CellMove {
    One(StructuralShift),
    /// Shifts that each delete rows above those of the one before.
    Many(DeletedRows),
}

pub(crate) struct CellMoves(Vec<CellMove>);

impl CellMoves {
    pub(crate) fn of(shifts: &[StructuralShift]) -> Self {
        let continues = |last: &StructuralShift, next: &StructuralShift| {
            let deletes_rows =
                |shift: &StructuralShift| !shift.insert && shift.axis == StructuralAxis::Rows;
            deletes_rows(last)
                && deletes_rows(next)
                && last.band == next.band
                && next.first + next.count <= last.first
        };
        let moves = shifts.chunk_by(continues).map(|run| match run {
            [shift] => CellMove::One(*shift),
            _ => {
                let rows = run.iter().rev();
                let rows = rows.map(|shift| (shift.first, shift.first + shift.count - 1));
                CellMove::Many(DeletedRows::new(run[0].band, rows))
            }
        });
        Self(moves.collect())
    }

    pub(crate) fn cell(&self, key: CellKey) -> Option<CellKey> {
        self.0.iter().try_fold(key, |key, step| match step {
            CellMove::One(shift) => shift.shift_cell(key),
            CellMove::Many(deleted) => deleted.cell(key),
        })
    }

    pub(crate) fn remap<T>(&self, map: &mut BTreeMap<CellKey, T>) {
        *map = std::mem::take(map)
            .into_iter()
            .filter_map(|(key, value)| self.cell(key).map(|key| (key, value)))
            .collect();
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn runs_of_deletions_put_cells_where_each_one_would() {
        let rows = |first, count, band| StructuralShift {
            axis: StructuralAxis::Rows,
            first,
            count,
            insert: false,
            band,
            until: None,
            grows_from: None,
        };
        let shifts = [
            rows(12, 2, None),
            rows(9, 1, None),
            rows(4, 5, None),
            // Not above the last one.
            rows(4, 1, None),
            rows(3, 1, Some((1, 2))),
            rows(1, 1, Some((1, 2))),
            StructuralShift {
                insert: true,
                ..rows(2, 3, None)
            },
            rows(1, 1, None),
        ];
        let moves = CellMoves::of(&shifts);
        assert_eq!(moves.0.len(), 5);
        for row in 1..25 {
            for col in 1..4 {
                let one_by_one = shifts
                    .iter()
                    .try_fold((row, col), |key, shift| shift.shift_cell(key));
                assert_eq!(moves.cell((row, col)), one_by_one, "R{row}C{col}");
            }
        }
    }
}
