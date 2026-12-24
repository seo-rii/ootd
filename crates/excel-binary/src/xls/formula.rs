//! Formulas: from the tokens of the old format ([MS-XLS] 2.2.2) to those of the new one.
//!
//! Most tokens are the same. References have fewer bytes, texts can have one byte for each
//! character, and worksheets had 65,536 rows and 256 columns: a reference to all of them is one
//! to all rows or columns of the larger worksheets.

use super::stream::Pieces;
use crate::records::{COLUMNS, ROWS};
use office_common::OmError;

pub(super) const OLD_ROWS: u32 = 65_536;
pub(super) const OLD_COLUMNS: u32 = 256;

/// The tokens of a formula in the new format, and the values that do not fit into them.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(super) struct Widened {
    pub tokens: Vec<u8>,
    pub extra: Vec<u8>,
    /// Whether a distance leads over an edge of the old worksheet to its other side.
    pub goes_around: bool,
}

impl Widened {
    /// What a cell has whose formula is that of a group.
    pub fn member((row, column): (u32, u32)) -> Self {
        Self {
            tokens: [&[0x01][..], &row.to_le_bytes()].concat(),
            extra: column.to_le_bytes().to_vec(),
            goes_around: false,
        }
    }
}

/// Why a formula cannot be taken over.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Refused(pub String);

impl From<OmError> for Refused {
    fn from(error: OmError) -> Self {
        Self(error.message)
    }
}

/// Where a formula stands, which says from where its distances count.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Place {
    /// The row and the column of a cell.
    Cell(u32, u32),
    /// The first cell of a rule. References to other sheets are distances too, and stay so.
    Rule(u32, u32),
    /// Names stand nowhere.
    Name,
}

/// What formulas need to know about the workbook.
#[derive(Debug, Default)]
pub(super) struct Scope {
    /// For each reference to other sheets, whether they are of this workbook.
    pub own_spans: Vec<bool>,
}

/// The first and the last row or column, or those of a whole worksheet.
pub(super) fn whole(first: u32, last: u32, old_count: u32, count: u32) -> (u32, u32) {
    if (first, last) == (0, old_count - 1) {
        (0, count - 1)
    } else {
        (first, last)
    }
}

/// The cell of a group that a formula belongs to, if it is only a sign for the group's formula.
pub(super) fn member_of(tokens: &[u8]) -> Option<(u32, u32)> {
    let mut tokens = Pieces::new(tokens);
    matches!(tokens.u8().ok()?, 0x01 | 0x02).then(|| {
        let row = u32::from(tokens.u16().ok()?);
        Some((row, u32::from(tokens.u16().ok()?)))
    })?
}

struct Widener<'a> {
    tokens: Pieces<'a>,
    extra: Pieces<'a>,
    scope: &'a Scope,
    place: Place,
    out: Widened,
}

/// A corner of a reference: its row, and its column with the marks of what is relative.
type Corner = (u32, u16);

const COLUMN_IS_RELATIVE: u16 = 0x4000;
const ROW_IS_RELATIVE: u16 = 0x8000;
const MARKS: u16 = COLUMN_IS_RELATIVE | ROW_IS_RELATIVE;

/// Translates the tokens of a formula. `extra` are the values after them.
pub(super) fn widen(
    tokens: &[u8],
    extra: &[u8],
    place: Place,
    scope: &Scope,
) -> Result<Widened, Refused> {
    let mut widener = Widener {
        tokens: Pieces::new(tokens),
        extra: Pieces::new(extra),
        scope,
        place,
        out: Widened::default(),
    };
    while !widener.tokens.is_empty() {
        widener.token()?;
    }
    Ok(widener.out)
}

impl Widener<'_> {
    fn put(&mut self, bytes: &[u8]) {
        self.out.tokens.extend_from_slice(bytes);
    }

    fn put_extra(&mut self, bytes: &[u8]) {
        self.out.extra.extend_from_slice(bytes);
    }

    /// Takes over as many bytes as they are.
    fn copy(&mut self, size: usize) -> Result<(), Refused> {
        let bytes = self.tokens.take(size)?;
        self.put(bytes);
        Ok(())
    }

    fn token(&mut self) -> Result<(), Refused> {
        let token = self.tokens.u8()?;
        let kind = if token >= 0x20 {
            token & 0x1F | 0x20
        } else {
            token
        };
        match kind {
            0x03..=0x16 => self.put(&[token]),
            0x17 => {
                let text = self.tokens.short_text()?;
                self.put(&[token]);
                self.put_text(&text, false);
            }
            0x19 => self.attribute()?,
            0x1C | 0x1D => {
                self.put(&[token]);
                self.copy(1)?;
            }
            0x1E => {
                self.put(&[token]);
                self.copy(2)?;
            }
            0x1F => {
                self.put(&[token]);
                self.copy(8)?;
            }
            0x20 => {
                self.tokens.skip(7)?;
                self.put(&[token]);
                self.put(&[0; 14]);
                self.array()?;
            }
            0x21 => {
                self.put(&[token]);
                self.copy(2)?;
            }
            0x22 => {
                let count = self.tokens.u8()?;
                self.put(&[token, count & 0x7F]);
                self.copy(2)?;
            }
            0x23 => {
                self.put(&[token]);
                self.copy(4)?;
            }
            0x24 | 0x2C => {
                let corner = (u32::from(self.tokens.u16()?), self.tokens.u16()?);
                self.put(&[self.settled(token)]);
                self.put_corner(corner, kind == 0x2C, false);
            }
            0x25 | 0x2D => {
                let area = self.area()?;
                self.put(&[self.settled(token)]);
                self.put_area(area, kind == 0x2D, false);
            }
            // The areas that an expression gives. They are not needed, for the expression follows.
            0x26 => {
                self.tokens.skip(6)?;
                let areas = usize::from(self.extra.u16()?);
                self.extra.skip(areas * 8)?;
                self.put(&[token]);
                self.put(&[0; 6]);
                self.put_extra(&[0; 4]);
            }
            0x27 | 0x28 => {
                self.put(&[token]);
                self.copy(6)?;
            }
            0x29 => {
                self.put(&[token]);
                self.copy(2)?;
            }
            0x2A => {
                self.tokens.skip(4)?;
                self.put(&[token]);
                self.put(&[0; 6]);
            }
            0x2B => {
                self.tokens.skip(8)?;
                self.put(&[token]);
                self.put(&[0; 12]);
            }
            0x39 => {
                let span = self.tokens.u16()?;
                let name = self.tokens.u32()?;
                // Names of this workbook have a token of their own.
                if self.scope.own_spans.get(usize::from(span)) == Some(&true) {
                    self.put(&[token & 0x60 | 0x03]);
                } else {
                    self.put(&[token]);
                    self.put(&span.to_le_bytes());
                }
                self.put(&name.to_le_bytes());
            }
            0x3A..=0x3D => {
                self.put(&[token]);
                self.copy(2)?;
                let is_distance = !matches!(self.place, Place::Cell(..));
                match kind {
                    0x3A => {
                        let corner = (u32::from(self.tokens.u16()?), self.tokens.u16()?);
                        self.put_corner(corner, is_distance, true);
                    }
                    0x3B => {
                        let area = self.area()?;
                        self.put_area(area, is_distance, true);
                    }
                    0x3C => {
                        self.tokens.skip(4)?;
                        self.put(&[0; 6]);
                    }
                    _ => {
                        self.tokens.skip(8)?;
                        self.put(&[0; 12]);
                    }
                }
            }
            0x18 => {
                let other = self.tokens.u8()?;
                // A name that only formulas of pivot tables have.
                if other == 0x1D {
                    self.put(&[token, other]);
                    return self.copy(4);
                }
                return Err(Refused(format!("it has the token 18 {other:02X}")));
            }
            other => return Err(Refused(format!("it has the token {other:02X}"))),
        }
        Ok(())
    }

    /// The token of a reference that is no distance any more once its cell is known.
    fn settled(&self, token: u8) -> u8 {
        match self.place {
            Place::Cell(..) | Place::Rule(..) => token & !0x08,
            Place::Name => token,
        }
    }

    fn put_text(&mut self, text: &str, is_extra: bool) {
        let units = text.encode_utf16().collect::<Vec<_>>();
        let length = u16::try_from(units.len()).unwrap_or(u16::MAX);
        let mut bytes = length.to_le_bytes().to_vec();
        bytes.extend(units.into_iter().flat_map(u16::to_le_bytes));
        if is_extra {
            self.put_extra(&bytes);
        } else {
            self.put(&bytes);
        }
    }

    fn attribute(&mut self) -> Result<(), Refused> {
        let kind = self.tokens.u8()?;
        self.put(&[0x19, kind]);
        if kind == 0x04 {
            let choices = self.tokens.u16()?;
            self.put(&choices.to_le_bytes());
            self.copy((usize::from(choices) + 1) * 2)
        } else {
            self.copy(2)
        }
    }

    fn area(&mut self) -> Result<(Corner, Corner), Refused> {
        let rows = (self.tokens.u16()?, self.tokens.u16()?);
        let columns = (self.tokens.u16()?, self.tokens.u16()?);
        Ok(((rows.0.into(), columns.0), (rows.1.into(), columns.1)))
    }

    /// The cell that a corner means, or how far it is away where nobody knows from what.
    fn corner(&mut self, (row, column): Corner, is_distance: bool) -> Corner {
        let (mut row, mut index) = (row, u32::from(column & !MARKS));
        if is_distance {
            let [low, high, ..] = index.to_le_bytes();
            match self.place {
                Place::Cell(base_row, base_column) | Place::Rule(base_row, base_column) => {
                    if column & ROW_IS_RELATIVE != 0 {
                        let is_up = row >= OLD_ROWS / 2;
                        self.out.goes_around |= is_up == (row + base_row < OLD_ROWS);
                        row = (row + base_row) % OLD_ROWS;
                    }
                    if column & COLUMN_IS_RELATIVE != 0 {
                        index = u32::from(low) + base_column;
                        self.out.goes_around |= (low >= 0x80) == (index < OLD_COLUMNS);
                        index %= OLD_COLUMNS;
                    }
                }
                Place::Name => {
                    if column & ROW_IS_RELATIVE != 0 && row >= OLD_ROWS / 2 {
                        row += ROWS - OLD_ROWS;
                    }
                    if column & COLUMN_IS_RELATIVE != 0 && (low >= 0x80 || high != 0) {
                        index = u32::from(low) + COLUMNS - OLD_COLUMNS;
                    }
                }
            }
        }
        let index = u16::try_from(index % COLUMNS).expect("less than 16,384");
        (row, index | column & MARKS)
    }

    /// The new distance of a cell in a rule, which the token for other sheets keeps.
    fn away(&self, (row, column): Corner, is_other_sheet: bool) -> Corner {
        let Place::Rule(base_row, base_column) = self.place else {
            return (row, column);
        };
        let (mut row, mut index) = (row, u32::from(column & !MARKS));
        if is_other_sheet && column & ROW_IS_RELATIVE != 0 {
            row = (row + ROWS - base_row) % ROWS;
        }
        if is_other_sheet && column & COLUMN_IS_RELATIVE != 0 {
            index = (index + COLUMNS - base_column) % COLUMNS;
        }
        let index = u16::try_from(index).expect("less than 16,384");
        (row, index | column & MARKS)
    }

    fn put_corner(&mut self, corner: Corner, is_distance: bool, is_other_sheet: bool) {
        let corner = self.corner(corner, is_distance);
        let (row, column) = self.away(corner, is_other_sheet);
        self.put(&row.to_le_bytes());
        self.put(&column.to_le_bytes());
    }

    fn put_area(
        &mut self,
        (first, last): (Corner, Corner),
        is_distance: bool,
        is_other_sheet: bool,
    ) {
        let (first, last) = (
            self.corner(first, is_distance),
            self.corner(last, is_distance),
        );
        let rows = whole(first.0, last.0, OLD_ROWS, ROWS);
        let columns = (u32::from(first.1 & !MARKS), u32::from(last.1 & !MARKS));
        let columns = whole(columns.0, columns.1, OLD_COLUMNS, COLUMNS);
        let corners = [(rows.0, columns.0, first.1), (rows.1, columns.1, last.1)];
        let corners = corners.map(|(row, index, marks)| {
            let index = u16::try_from(index).expect("less than 16,384");
            self.away((row, index | marks & MARKS), is_other_sheet)
        });
        self.put(&corners.map(|(row, _)| row.to_le_bytes()).concat());
        self.put(&corners.map(|(_, column)| column.to_le_bytes()).concat());
    }

    fn array(&mut self) -> Result<(), Refused> {
        let columns = u32::from(self.extra.u8()?) + 1;
        let rows = u32::from(self.extra.u16()?) + 1;
        self.put_extra(&rows.to_le_bytes());
        self.put_extra(&columns.to_le_bytes());
        for _ in 0..rows * columns {
            let kind = self.extra.u8()?;
            if kind == 0x02 {
                let text = self.extra.text()?;
                self.put_extra(&[0x01]);
                self.put_text(&text, true);
                continue;
            }
            let value = self.extra.take(8)?;
            match kind {
                // A constant that is not there is an empty text.
                0x00 => self.put_extra(&[0x01, 0, 0]),
                0x01 => {
                    self.put_extra(&[0x00]);
                    self.put_extra(value);
                }
                0x04 => self.put_extra(&[0x02, value[0]]),
                0x10 => self.put_extra(&[0x04, value[0], 0, 0, 0]),
                other => {
                    return Err(Refused(format!("it has an unknown constant {other}")));
                }
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::formula::{self, References, Tokens, formula_text};

    fn text(tokens: &[u8], extra: &[u8], place: Place) -> Result<String, String> {
        let scope = Scope {
            own_spans: vec![true],
        };
        let widened = widen(tokens, extra, place, &scope).map_err(|why| why.0)?;
        let references = References {
            sheets: vec!["Sheet1".to_string()],
            books: vec![formula::Book::Itself],
            spans: vec![formula::SheetSpan {
                book: 0,
                first: 0,
                last: 0,
            }],
            names: vec![formula::DefinedName {
                text: "Total".to_string(),
                sheet: None,
            }],
            ..References::default()
        };
        let is_rule = matches!(place, Place::Rule(..));
        let place = match place {
            Place::Cell(row, column) | Place::Rule(row, column) => formula::Place {
                sheet: Some(0),
                row,
                column,
                is_rule,
            },
            Place::Name => formula::Place::default(),
        };
        let tokens = Tokens {
            tokens: &widened.tokens,
            extra: &widened.extra,
        };
        formula_text(tokens, &references, place).map_err(|why| why.0)
    }

    const HERE: Place = Place::Cell(9, 2);

    #[test]
    fn references_reach_the_end_of_larger_worksheets() {
        let cell = [0x44, 4, 0, 1, 0xC0];
        assert_eq!(text(&cell, &[], HERE).as_deref(), Ok("B5"));
        let area = [0x25, 0, 0, 0xFF, 0xFF, 1, 0x40, 2, 0];
        assert_eq!(text(&area, &[], HERE).as_deref(), Ok("B:$C"));
        let rows = [0x25, 0, 0, 1, 0, 0, 0x80, 0xFF, 0x80];
        assert_eq!(text(&rows, &[], HERE).as_deref(), Ok("1:2"));
        let other = [0x3A, 0, 0, 2, 0, 3, 0];
        assert_eq!(text(&other, &[], HERE).as_deref(), Ok("Sheet1!$D$3"));
    }

    #[test]
    fn distances_count_from_the_cell_and_go_around_the_old_worksheet() {
        // One row up, one column left.
        let cell = [0x2C, 0xFF, 0xFF, 0xFF, 0xFF];
        assert_eq!(text(&cell, &[], HERE).as_deref(), Ok("B9"));
        assert_eq!(
            text(&cell, &[], Place::Cell(0, 0)).as_deref(),
            Ok("IV65536")
        );
        let old = [0x2C, 0xFF, 0xFF, 0xFF, 0xC0];
        assert_eq!(text(&old, &[], HERE).as_deref(), Ok("B9"));
        let area = [0x2D, 0, 0, 0xFF, 0xFF, 1, 0x40, 1, 0x40];
        assert_eq!(text(&area, &[], HERE).as_deref(), Ok("D:D"));
        // Names count from A1, around the new worksheet.
        let name = [0x3A, 0, 0, 0xFF, 0xFF, 0xFF, 0xFF];
        assert_eq!(
            text(&name, &[], Place::Name).as_deref(),
            Ok("Sheet1!XFD1048576")
        );
        let name = [0x3A, 0, 0, 1, 0, 1, 0xC0];
        assert_eq!(text(&name, &[], Place::Name).as_deref(), Ok("Sheet1!B2"));
        // In rules, references to other sheets count from the first cell as well.
        let rule = [0x5A, 0, 0, 1, 0, 0, 0xC0];
        assert_eq!(
            text(&rule, &[], Place::Rule(9, 2)).as_deref(),
            Ok("Sheet1!C11")
        );
        let above = [0x3B, 0, 0, 0xFF, 0xFF, 1, 0, 0, 0xC0, 2, 0x80];
        assert_eq!(
            text(&above, &[], Place::Rule(9, 2)).as_deref(),
            Ok("Sheet1!C9:$C11")
        );
        let columns = [0x3B, 0, 0, 0, 0, 0xFF, 0xFF, 0xFF, 0x40, 2, 0];
        assert_eq!(
            text(&columns, &[], Place::Rule(9, 2)).as_deref(),
            Ok("Sheet1!B:$C")
        );
        assert_eq!(text(&rule, &[], HERE).as_deref(), Ok("Sheet1!A2"));
    }

    #[test]
    fn texts_names_functions_and_arrays_are_taken_over() {
        let tokens = [
            &[0x17, 2, 0, b'a', b'"', 0x17, 1, 1, 0xAC, 0x20, 0x08][..],
            &[0x23, 1, 0, 0, 0, 0x08, 0x39, 0, 0, 1, 0, 0, 0, 0x08],
            &[0x42, 0x81, 4, 0],
        ]
        .concat();
        assert_eq!(
            text(&tokens, &[], HERE).as_deref(),
            Ok("SUM(\"a\"\"\"&\"€\"&Total&Total)")
        );
        let extra = [
            &[1, 1, 0, 1][..],
            &1.5_f64.to_le_bytes(),
            &[2, 1, 0, 0, b'x', 4, 1, 0, 0, 0, 0, 0, 0, 0],
            &[0x10, 0x2A, 0, 0, 0, 0, 0, 0, 0],
        ]
        .concat();
        assert_eq!(
            text(&[0x60, 0, 0, 0, 0, 0, 0, 0], &extra, HERE).as_deref(),
            Ok("{1.5,\"x\";TRUE,#N/A}")
        );
        assert_eq!(member_of(&[0x01, 4, 0, 3, 0]), Some((4, 3)));
        assert_eq!(member_of(&[0x24, 4, 0, 3, 0]), None);
    }

    #[test]
    fn what_is_unknown_or_too_short_is_refused() {
        assert_eq!(
            text(&[0x18, 0x03, 0, 0, 0, 0], &[], HERE).unwrap_err(),
            "it has the token 18 03"
        );
        for tokens in [&[0x24, 0][..], &[0x17, 9, 0], &[0x20, 0, 0, 0, 0, 0, 0, 0]] {
            assert!(text(tokens, &[], HERE).is_err());
        }
    }
}
