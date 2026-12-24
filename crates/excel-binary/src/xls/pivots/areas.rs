//! Which cells of a pivot table a format, a sort, or a calculated item is about.

use super::{Cursor, addition, all_items};
use crate::records::damaged;
use crate::xls::build::{Bytes, Records};
use crate::xls::kind;
use crate::xls::stream::{Biff, Pieces};
use crate::xlsb::kind as new;
use office_common::OmResult;

/// The number that stands for the field of the values.
const DATA_FIELD: u32 = u32::MAX - 1;

#[derive(Debug, Default)]
pub(super) struct Area {
    field: i32,
    /// The axis, and what kind of area it is.
    axis: u8,
    kind: u8,
    /// Which cells it has, by the bits of the new format.
    marks: u8,
    position: u8,
    /// The first and the last row, and the first and the last column, counted from its start.
    part: Option<[u8; 4]>,
    filters: Vec<Filter>,
}

#[derive(Debug, Default)]
struct Filter {
    field: u32,
    subtotals: u16,
    is_selected: bool,
    items: Vec<u32>,
}

fn marks(marks: [bool; 6]) -> u8 {
    let marks = marks.iter().enumerate();
    marks.map(|(bit, is_set)| u8::from(*is_set) << bit).sum()
}

impl Area {
    /// The cells that an item of the values has.
    pub fn of_data(item: u16) -> Self {
        Self {
            field: -1,
            kind: 1,
            filters: vec![Filter {
                field: DATA_FIELD,
                subtotals: 1,
                is_selected: false,
                items: vec![item.into()],
            }],
            ..Self::default()
        }
    }

    /// Reads the records that come next (`PIVOTRULE`).
    pub fn read(cursor: &mut Cursor<'_, '_>) -> OmResult<Self> {
        let mut values = cursor.expect(kind::SX_RULE)?;
        let position = values.u8()?;
        let field = match values.u8()? {
            0xFF => -1,
            0xFE => -2,
            field => i32::from(field),
        };
        let flags = values.u16()?;
        values.skip(2)?;
        let count = values.u16()?;
        let has = |bit: u16| flags >> bit & 1 != 0;
        let [axis_and_kind, _] = flags.to_le_bytes();
        let part = has(8).then(|| bytes(&mut values)).transpose()?;
        let filters = (0..count).map(|_| Filter::read(cursor));
        Ok(Self {
            field,
            axis: axis_and_kind & 0x0F,
            kind: axis_and_kind >> 4,
            marks: marks([has(9), has(10), has(11), has(12), has(14), false]),
            position,
            part,
            filters: filters.collect::<OmResult<_>>()?,
        })
    }

    /// Reads those among the records that a later version added (`SXADDLSXRULE`).
    pub fn read_added(records: &[&Biff<'_>]) -> OmResult<Self> {
        let mut area = Self::default();
        let mut is_known = false;
        for record in records {
            let (class, kind, mut values) = addition(record)?;
            match (class, kind) {
                (0x0C, 0x13) => {
                    values.skip(6)?;
                    let flags = values.u32()?;
                    let more = values.u16()?;
                    let has = |bit: u32| flags >> bit & 1 != 0;
                    let [axis_and_kind, ..] = flags.to_le_bytes();
                    let part = bytes(&mut values)?;
                    values.skip(4)?;
                    let position = values.u32()?.to_le_bytes()[0];
                    area = Self {
                        field: values.u32()?.cast_signed(),
                        axis: axis_and_kind & 0x0F,
                        kind: axis_and_kind >> 4,
                        marks: marks([has(9), has(10), has(11), has(12), false, more & 2 != 0])
                            | u8::from(has(16)) << 7,
                        position,
                        part: has(8).then_some(part),
                        filters: Vec::new(),
                    };
                    is_known = true;
                }
                (0x0D, 0x14) => {
                    values.skip(6)?;
                    let flags = values.u16()?;
                    let subtotals = values.u16()?;
                    values.skip(4)?;
                    area.filters.push(Filter {
                        field: values.u32()?,
                        subtotals: subtotals & 0x1FFF,
                        is_selected: flags >> 4 & 1 != 0,
                        items: Vec::new(),
                    });
                }
                (0x0D, 0x15) => {
                    values.skip(6)?;
                    let filter = area.filters.last_mut();
                    let filter = filter.ok_or_else(|| damaged("items belong to no filter"))?;
                    while !values.is_empty() {
                        filter.items.push(all_items(values.u16()?));
                    }
                }
                _ => {}
            }
        }
        if is_known {
            Ok(area)
        } else {
            Err(damaged("a pivot table sorts by an unknown area"))
        }
    }

    pub fn records(&self) -> Records {
        let position = if self.axis == 0 || self.position > 0xFE {
            0
        } else {
            self.position
        };
        let place = u16::from(self.axis) | u16::from(position) << 4;
        let marks = self.marks | u8::from(self.part.is_some()) << 6;
        let data = Bytes::default().i32(self.field).u8(self.kind);
        let data = data.u8(marks).u16(place);
        let part = self.part.into_iter().flatten();
        let data = part.fold(data, |data, number| data.u32(number));
        let mut out = Records::default();
        out.add(new::BEGIN_P_RULE, &data);
        if !self.filters.is_empty() {
            let count = Bytes::default().count(self.filters.len());
            out.add(new::BEGIN_PR_FILTERS, &count);
            for filter in &self.filters {
                filter.write(&mut out);
            }
            out.mark(new::END_PR_FILTERS);
        }
        out.mark(new::END_P_RULE);
        out
    }
}

fn bytes(values: &mut Pieces<'_>) -> OmResult<[u8; 4]> {
    Ok([values.u8()?, values.u8()?, values.u8()?, values.u8()?])
}

impl Filter {
    fn read(cursor: &mut Cursor<'_, '_>) -> OmResult<Self> {
        let mut values = cursor.expect(kind::SX_FILT)?;
        values.skip(2)?;
        let field = values.u16()?;
        let subtotals = values.u16()? & 0x1FFF;
        let count = values.u16()?;
        let mut items = Vec::new();
        if count > 0 {
            let mut values = cursor.expect(kind::SX_ITM)?;
            for _ in 0..count {
                items.push(all_items(values.u16()?));
            }
        }
        Ok(Self {
            field: match field & 0x3FF {
                0x3FE => DATA_FIELD,
                field => field.into(),
            },
            subtotals,
            is_selected: field >> 10 & 1 != 0,
            items,
        })
    }

    fn write(&self, out: &mut Records) {
        let data = Bytes::default().u32(self.field).count(self.items.len());
        let flags = self.subtotals | u16::from(self.is_selected) << 14;
        out.add(new::BEGIN_PR_FILTER, &data.u16(flags));
        for item in &self.items {
            out.add(new::BEGIN_PRF_ITEM, &Bytes::default().u32(*item));
            out.mark(new::END_PRF_ITEM);
        }
        out.mark(new::END_PR_FILTER);
    }
}
