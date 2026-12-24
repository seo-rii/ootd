//! The drawing of a sheet ([MS-ODRAW]) as far as the boxes of its notes need it.

use crate::records::Values;
use std::collections::BTreeMap;

const CLIENT_ANCHOR: u16 = 0xF010;
const CLIENT_DATA: u16 = 0xF011;
const SHAPE_CONTAINER: u16 = 0xF004;

/// A column or a row, and how far into it a corner lies, in 1/1024 or 1/256 of its size.
type Edge = (u16, i16);

/// Where a shape stands: its left, top, right, and bottom edge.
pub(super) type Anchor = [Edge; 4];

/// The places of the shapes that have an object, in the order of these objects.
pub(super) fn anchors(drawing: &[u8]) -> Vec<Option<Anchor>> {
    let mut anchors = Vec::new();
    let mut anchor = None;
    let mut values = Values::new(drawing);
    let mut next = || {
        let (version, kind) = (values.u16().ok()?, values.u16().ok()?);
        let size = values.u32().ok()? as usize;
        // Containers have no data but records.
        let is_container = version & 0xF == 0xF;
        let data = if is_container {
            &[][..]
        } else {
            values.take(size).ok()?
        };
        Some((kind, data))
    };
    while let Some((kind, data)) = next() {
        match kind {
            SHAPE_CONTAINER => anchor = None,
            CLIENT_ANCHOR => anchor = read_anchor(Values::new(data)),
            CLIENT_DATA => anchors.push(anchor.take()),
            _ => {}
        }
    }
    anchors
}

fn read_anchor(mut values: Values<'_>) -> Option<Anchor> {
    values.skip(2).ok()?;
    let mut edge = || Some((values.u16().ok()?, values.i16().ok()?));
    Some([edge()?, edge()?, edge()?, edge()?])
}

/// The sizes of columns and rows in pixels.
#[derive(Debug, Default)]
pub(super) struct Sizes {
    pub widths: Vec<u32>,
    /// Those of rows that have another height than most.
    pub heights: BTreeMap<u32, u32>,
    pub height: u32,
}

impl Sizes {
    /// Columns and rows with the distances from them, as notes in the XML format have them.
    pub fn in_pixels(&self, anchor: &Anchor) -> [u32; 8] {
        let mut pixels = [0; 8];
        for (place, (line, part)) in anchor.iter().enumerate() {
            let line = u32::from(*line);
            let part = u32::from(part.max(&0).unsigned_abs());
            let distance = if place % 2 == 0 {
                let width = self.widths.get(line as usize).copied();
                width.unwrap_or(64) * part / 1024
            } else {
                let height = self.heights.get(&line).copied();
                height.unwrap_or(self.height) * part / 256
            };
            pixels[place * 2] = line;
            pixels[place * 2 + 1] = distance;
        }
        pixels
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn shapes_have_their_places_in_order() {
        let record = |version: u16, kind: u16, size: usize, data: &[u8]| {
            let size = u32::try_from(size).unwrap();
            [
                &version.to_le_bytes()[..],
                &kind.to_le_bytes(),
                &size.to_le_bytes(),
                data,
            ]
            .concat()
        };
        let anchor = [2, 1, 512, 3, 128, 2, 1024, 7, 0_u16];
        let anchor = anchor.map(u16::to_le_bytes).concat();
        let drawing = [
            record(0xF, 0xF002, 1000, &[]),
            record(0xF, SHAPE_CONTAINER, 100, &[]),
            record(0, CLIENT_ANCHOR, 18, &anchor),
            record(0, CLIENT_DATA, 0, &[]),
            record(0xF, SHAPE_CONTAINER, 100, &[]),
            record(0, CLIENT_DATA, 0, &[]),
            vec![1, 2, 3],
        ]
        .concat();
        let anchors = anchors(&drawing);
        assert_eq!(anchors.len(), 2);
        assert_eq!(anchors[1], None);
        let sizes = Sizes {
            widths: vec![64, 100, 50],
            heights: BTreeMap::from([(3, 40)]),
            height: 17,
        };
        assert_eq!(
            sizes.in_pixels(&anchors[0].expect("anchor")),
            [1, 50, 3, 20, 2, 50, 7, 0]
        );
    }
}
