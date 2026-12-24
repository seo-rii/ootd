//! Where things stand on a sheet: between cells in the old format, and in EMU or pixels in the
//! new one.

use super::art::Anchor;
use std::collections::BTreeMap;

/// How many EMU a pixel has.
pub(super) const PIXEL: i64 = 9_525;

const COLUMNS: u32 = 256;
const ROWS: u32 = 65_536;

/// The sizes of columns and rows in pixels.
#[derive(Debug, Default)]
pub(super) struct Sizes {
    pub widths: Vec<u32>,
    /// Those of rows that have another height than most.
    pub heights: BTreeMap<u32, u32>,
    pub height: u32,
}

/// A rectangle by its left and top edge, its width, and its height, in EMU.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(super) struct Box {
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
}

impl Box {
    /// The same middle, but with width and height exchanged.
    pub fn turned(self) -> Self {
        let shift = (self.width - self.height) / 2;
        Self {
            x: self.x + shift,
            y: self.y - shift,
            width: self.height,
            height: self.width,
        }
    }
}

/// The corners of a shape: a column with the distance from it, a row with the distance from it,
/// and the same for the other corner.
pub(super) type Corners = [u32; 8];

impl Sizes {
    fn width(&self, column: u32) -> u32 {
        let width = self.widths.get(column as usize).copied();
        width.unwrap_or(64)
    }

    fn height(&self, row: u32) -> u32 {
        self.heights.get(&row).copied().unwrap_or(self.height)
    }

    /// Columns and rows with the distances from them in pixels.
    pub fn in_pixels(&self, anchor: &Anchor) -> Corners {
        let mut pixels = [0; 8];
        for (place, (line, part)) in anchor.iter().enumerate() {
            let line = u32::from(*line);
            let part = u32::from(part.max(&0).unsigned_abs());
            let distance = if place % 2 == 0 {
                (self.width(line) * part.min(1024) + 512) / 1024
            } else {
                (self.height(line) * part.min(256) + 128) / 256
            };
            pixels[place * 2] = line;
            pixels[place * 2 + 1] = distance;
        }
        pixels
    }

    /// The rectangle between two corners.
    pub fn place(&self, corners: &Corners) -> Box {
        let x = |column: u32| {
            let widths = (0..column.min(COLUMNS)).map(|column| i64::from(self.width(column)));
            widths.sum::<i64>()
        };
        let y = |row: u32| {
            let others = self.heights.range(..row.min(ROWS));
            let changes = others.map(|(_, height)| i64::from(*height) - i64::from(self.height));
            i64::from(row) * i64::from(self.height) + changes.sum::<i64>()
        };
        let [
            left,
            left_part,
            top,
            top_part,
            right,
            right_part,
            bottom,
            bottom_part,
        ] = *corners;
        let (left, top) = (x(left) + i64::from(left_part), y(top) + i64::from(top_part));
        let (right, bottom) = (
            x(right) + i64::from(right_part),
            y(bottom) + i64::from(bottom_part),
        );
        Box {
            x: left * PIXEL,
            y: top * PIXEL,
            width: (right - left).max(0) * PIXEL,
            height: (bottom - top).max(0) * PIXEL,
        }
    }

    /// The corners of a rectangle.
    pub fn corners(&self, place: &Box) -> Corners {
        let find = |distance: i64, count: u32, size: &dyn Fn(u32) -> u32| {
            let mut rest = u32::try_from(distance.max(0) / PIXEL).unwrap_or(u32::MAX);
            for line in 0..count {
                let size = size(line);
                if rest < size {
                    return [line, rest];
                }
                rest -= size;
            }
            [count - 1, 0]
        };
        let column = |distance| find(distance, COLUMNS, &|column| self.width(column));
        let row = |distance| find(distance, ROWS, &|row| self.height(row));
        let [left, left_part] = column(place.x);
        let [top, top_part] = row(place.y);
        let [right, right_part] = column(place.x + place.width);
        let [bottom, bottom_part] = row(place.y + place.height);
        [
            left,
            left_part,
            top,
            top_part,
            right,
            right_part,
            bottom,
            bottom_part,
        ]
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn places_between_cells_are_places_on_the_sheet() {
        let sizes = Sizes {
            widths: vec![64, 100, 50],
            heights: BTreeMap::from([(3, 40)]),
            height: 17,
        };
        let anchor = [(1, 512), (3, 128), (2, 1024), (7, 0)];
        let corners = sizes.in_pixels(&anchor);
        assert_eq!(corners, [1, 50, 3, 20, 2, 50, 7, 0]);
        let place = sizes.place(&corners);
        let pixels = [place.x, place.y, place.width, place.height].map(|value| value / PIXEL);
        assert_eq!(pixels, [114, 71, 100, 71]);
        // The end of a column is the start of the next one.
        assert_eq!(sizes.corners(&place), [1, 50, 3, 20, 3, 0, 7, 0]);
        let turned = Box {
            x: 100,
            y: 50,
            width: 40,
            height: 20,
        };
        let expected = Box {
            x: 110,
            y: 40,
            width: 20,
            height: 40,
        };
        assert_eq!(turned.turned(), expected);
        assert_eq!(expected.turned(), turned);
    }
}
