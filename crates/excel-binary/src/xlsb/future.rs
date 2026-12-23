//! What records of versions after Excel 2007 have in front ([MS-XLSB] 2.5.54).

use crate::formula::Tokens;
use crate::records::{Range, Values};
use office_common::OmResult;

/// Ranges, formulas, and a relationship that belong to a record.
#[derive(Default)]
pub(super) struct Header<'a> {
    /// The ranges of each list of ranges.
    pub ranges: Vec<Vec<Range>>,
    pub formulas: Vec<Tokens<'a>>,
}

impl<'a> Header<'a> {
    pub fn read(values: &mut Values<'a>) -> OmResult<Self> {
        let flags = values.u32()?;
        let mut header = Self::default();
        if flags & 1 != 0 {
            for _ in 0..values.count(20)? {
                values.skip(4)?;
                header.ranges.push(vec![values.range()?]);
            }
        }
        if flags & 2 != 0 {
            for _ in 0..values.count(8)? {
                values.skip(4)?;
                header.ranges.push(values.ranges()?);
            }
        }
        if flags & 4 != 0 {
            for _ in 0..values.count(12)? {
                values.skip(4)?;
                let (size, extra_size) = (values.u32()? as usize, values.u32()? as usize);
                let tokens = values.take(size)?;
                let extra = values.take(extra_size)?;
                header.formulas.push(Tokens { tokens, extra });
            }
        }
        if flags & 8 != 0 {
            values.optional_text()?;
        }
        Ok(header)
    }

    /// The ranges that a rule is for.
    pub fn first_ranges(&self) -> &[Range] {
        self.ranges.first().map_or(&[], |ranges| ranges)
    }
}
