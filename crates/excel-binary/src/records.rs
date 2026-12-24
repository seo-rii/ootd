//! The records of a binary part ([MS-XLSB] 2.1.4) and the values in them.

use office_common::{OmError, OmResult};

/// A record: what kind it is, and its data.
#[derive(Debug, Clone, Copy)]
pub(crate) struct Record<'a> {
    pub kind: u16,
    pub data: &'a [u8],
}

impl<'a> Record<'a> {
    pub fn values(&self) -> Values<'a> {
        Values::new(self.data)
    }
}

pub(crate) fn damaged(what: &str) -> OmError {
    OmError::parse(format!("the binary workbook is damaged: {what}"))
}

/// All records of a part, in their order.
pub(crate) fn records(part: &[u8]) -> OmResult<Vec<Record<'_>>> {
    let mut records = Vec::new();
    let mut rest = Values::new(part);
    while !rest.is_empty() {
        let low = rest.u8()?;
        let kind = if low & 0x80 == 0 {
            u16::from(low)
        } else {
            u16::from(low & 0x7F) | u16::from(rest.u8()? & 0x7F) << 7
        };
        let mut size = 0;
        for shift in [0, 7, 14, 21] {
            let byte = rest.u8()?;
            size |= usize::from(byte & 0x7F) << shift;
            if byte & 0x80 == 0 {
                break;
            }
        }
        let data = rest.take(size)?;
        records.push(Record { kind, data });
    }
    Ok(records)
}

/// Reads one value after the other. Data that ends too early is damage.
#[derive(Debug, Clone, Copy)]
pub(crate) struct Values<'a> {
    rest: &'a [u8],
}

impl<'a> Values<'a> {
    pub fn new(data: &'a [u8]) -> Self {
        Self { rest: data }
    }

    pub fn is_empty(&self) -> bool {
        self.rest.is_empty()
    }

    pub fn rest(&self) -> &'a [u8] {
        self.rest
    }

    pub fn take(&mut self, size: usize) -> OmResult<&'a [u8]> {
        let (taken, rest) = self
            .rest
            .split_at_checked(size)
            .ok_or_else(|| damaged("a record ends too early"))?;
        self.rest = rest;
        Ok(taken)
    }

    pub fn skip(&mut self, size: usize) -> OmResult<()> {
        self.take(size).map(|_| ())
    }

    fn array<const SIZE: usize>(&mut self) -> OmResult<[u8; SIZE]> {
        let taken = self.take(SIZE)?;
        Ok(taken.try_into().expect("as many bytes as were taken"))
    }

    pub fn u8(&mut self) -> OmResult<u8> {
        Ok(self.array::<1>()?[0])
    }

    pub fn u16(&mut self) -> OmResult<u16> {
        self.array().map(u16::from_le_bytes)
    }

    pub fn i16(&mut self) -> OmResult<i16> {
        self.array().map(i16::from_le_bytes)
    }

    pub fn u32(&mut self) -> OmResult<u32> {
        self.array().map(u32::from_le_bytes)
    }

    pub fn i32(&mut self) -> OmResult<i32> {
        self.array().map(i32::from_le_bytes)
    }

    pub fn f64(&mut self) -> OmResult<f64> {
        self.array().map(f64::from_le_bytes)
    }

    /// A count or a length, which cannot be more than the bytes that are left.
    pub fn count(&mut self, item_size: usize) -> OmResult<usize> {
        let count = self.u32()? as usize;
        if count > self.rest.len() / item_size.max(1) {
            return Err(damaged("a record says that it has more than it has"));
        }
        Ok(count)
    }

    /// Characters of two bytes each.
    pub fn characters(&mut self, count: usize) -> OmResult<String> {
        let bytes = self.take(count.saturating_mul(2))?;
        let units = bytes.chunks_exact(2);
        let units = units.map(|unit| u16::from_le_bytes([unit[0], unit[1]]));
        Ok(char::decode_utf16(units)
            .map(|character| character.unwrap_or(char::REPLACEMENT_CHARACTER))
            .collect())
    }

    /// A text after its length (`XLWideString`). Early files leave texts out that must be there.
    pub fn text(&mut self) -> OmResult<String> {
        self.optional_text().map(Option::unwrap_or_default)
    }

    /// A text that can be missing (`XLNullableWideString`).
    pub fn optional_text(&mut self) -> OmResult<Option<String>> {
        if self.rest.starts_with(&[0xFF; 4]) {
            self.skip(4)?;
            return Ok(None);
        }
        let count = self.count(2)?;
        self.characters(count).map(Some)
    }

    /// A number that tells one thing from all others.
    pub fn guid(&mut self) -> OmResult<String> {
        let (first, second, third) = (self.u32()?, self.u16()?, self.u16()?);
        let rest = u64::from_be_bytes(self.array()?);
        let (fourth, fifth) = (rest >> 48, rest & 0xFFFF_FFFF_FFFF);
        Ok(format!(
            "{{{first:08X}-{second:04X}-{third:04X}-{fourth:04X}-{fifth:012X}}}"
        ))
    }

    /// First row, last row, first column, last column (`RfX`).
    pub fn range(&mut self) -> OmResult<Range> {
        let (first_row, last_row) = (self.u32()?, self.u32()?);
        let (first_column, last_column) = (self.u32()?, self.u32()?);
        Range::new(first_row, last_row, first_column, last_column)
    }

    pub fn ranges(&mut self) -> OmResult<Vec<Range>> {
        let count = self.count(16)?;
        (0..count).map(|_| self.range()).collect()
    }
}

pub(crate) const ROWS: u32 = 1_048_576;
pub(crate) const COLUMNS: u32 = 16_384;

/// A range of cells, counted from zero.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Range {
    pub first_row: u32,
    pub last_row: u32,
    pub first_column: u32,
    pub last_column: u32,
}

impl Range {
    fn new(first_row: u32, last_row: u32, first_column: u32, last_column: u32) -> OmResult<Self> {
        Self::try_new(first_row, last_row, first_column, last_column)
            .ok_or_else(|| damaged("a range lies outside the worksheet"))
    }

    pub fn try_new(
        first_row: u32,
        last_row: u32,
        first_column: u32,
        last_column: u32,
    ) -> Option<Self> {
        let is_in_grid = first_row <= last_row
            && last_row < ROWS
            && first_column <= last_column
            && last_column < COLUMNS;
        let range = Self {
            first_row,
            last_row,
            first_column,
            last_column,
        };
        is_in_grid.then_some(range)
    }

    pub fn contains(&self, row: u32, column: u32) -> bool {
        (self.first_row..=self.last_row).contains(&row)
            && (self.first_column..=self.last_column).contains(&column)
    }
}

impl std::fmt::Display for Range {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str(&address(self.first_row, self.first_column))?;
        if (self.first_row, self.first_column) != (self.last_row, self.last_column) {
            write!(formatter, ":{}", address(self.last_row, self.last_column))?;
        }
        Ok(())
    }
}

/// The letters of a column that is counted from zero.
pub(crate) fn column_letters(column: u32) -> String {
    let mut letters = Vec::new();
    let mut rest = column + 1;
    while rest > 0 {
        let digit = u8::try_from((rest - 1) % 26).expect("less than 26");
        letters.push(char::from(b'A' + digit));
        rest = (rest - 1) / 26;
    }
    letters.iter().rev().collect()
}

/// The address of a cell whose row and column are counted from zero.
pub(crate) fn address(row: u32, column: u32) -> String {
    format!("{}{}", column_letters(column), row + 1)
}

/// A list of ranges, as attributes write it.
pub(crate) fn addresses(ranges: &[Range]) -> String {
    let ranges = ranges.iter().map(ToString::to_string);
    ranges.collect::<Vec<_>>().join(" ")
}

/// A number of two kinds in four bytes ([MS-XLSB] 2.5.123).
pub fn short_number(value: u32) -> f64 {
    let number = if value & 2 != 0 {
        f64::from(value.cast_signed() >> 2)
    } else {
        f64::from_bits(u64::from(value & !3) << 32)
    };
    if value & 1 != 0 {
        number / 100.0
    } else {
        number
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn records_have_kinds_and_sizes_of_several_bytes() {
        // The example of the specification: kind 637 with a size of 200 bytes.
        let mut part = vec![0b1111_1101, 0b0000_0100, 0b1100_1000, 0b0000_0001];
        part.resize(204, 7);
        part.extend([5, 1, 9]);
        let records = records(&part).expect("records");
        assert_eq!(records.len(), 2);
        assert_eq!((records[0].kind, records[0].data.len()), (637, 200));
        assert_eq!((records[1].kind, records[1].data), (5, &[9][..]));
        assert!(super::records(&part[..100]).is_err());
    }

    #[test]
    fn ranges_have_addresses() {
        let range = |values: [u32; 4]| {
            let bytes = values.iter().flat_map(|value| value.to_le_bytes());
            Values::new(&bytes.collect::<Vec<_>>()).range()
        };
        assert_eq!(range([0, 9, 25, 26]).expect("range").to_string(), "Z1:AA10");
        assert_eq!(range([1, 1, 702, 702]).expect("range").to_string(), "AAA2");
        assert!(range([0, 1_048_576, 0, 0]).is_err());
        assert!(range([2, 1, 0, 0]).is_err());
    }

    #[test]
    fn a_length_cannot_be_more_than_what_is_left() {
        let mut values = Values::new(&[0xFF, 0xFF, 0xFF, 0x7F, 0, 0]);
        assert!(values.text().is_err());
        assert_eq!(
            Values::new(&[0xFF; 4]).optional_text().expect("no text"),
            None
        );
    }

    #[test]
    fn short_numbers_are_whole_or_have_thirty_bits() {
        assert_eq!(short_number(0x402A_0000), 13.0);
        assert_eq!(short_number(0x4072_F001), 3.03);
        assert_eq!(short_number(10 << 2 | 2), 10.0);
        assert_eq!(short_number((-5_i32 << 2).cast_unsigned() | 3), -0.05);
    }
}
