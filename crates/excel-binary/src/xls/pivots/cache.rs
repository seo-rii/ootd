//! A stream with the data of pivot tables ([MS-XLS] 2.1.7.12): the fields, the different values
//! in them, and the records.

use super::Cursor;
use super::areas::Area;
use crate::records::damaged;
use crate::xls::build::{Bytes, Records};
use crate::xls::formula::{Place, Scope, widen};
use crate::xls::kind;
use crate::xls::stream::{Biff, Pieces};
use crate::xlsb::kind as new;
use office_common::OmResult;

/// The value of a field in a record, or one of those that are different from each other.
#[derive(Debug, Clone, PartialEq)]
enum Item {
    Missing,
    Number(f64),
    Truth(bool),
    Error(u8),
    Text(String),
    /// The year, the month, the day, the hour, the minute, and the second.
    Moment([u16; 6]),
}

/// The day as a number, counted from the end of 1899 or from the start of 1904.
fn serial([year, month, day, hour, minute, second]: [u16; 6], is_1904: bool) -> f64 {
    let day = if year == 1900 && month <= 2 {
        // A day of the year 1900 that never was stands between February and March.
        i32::from(day) + if month == 2 { 31 } else { 0 }
    } else {
        let (shifted_year, shifted_month) = if month > 2 {
            (i32::from(year), i32::from(month) - 3)
        } else {
            (i32::from(year) - 1, i32::from(month) + 9)
        };
        let leap_days = shifted_year / 4 - shifted_year / 100 + shifted_year / 400;
        let day_of_year = (153 * shifted_month + 2) / 5 + i32::from(day) - 1;
        // The 30th of December 1899 has the number 693,899 in this calendar.
        shifted_year * 365 + leap_days + day_of_year - 693_899
    };
    let day = if is_1904 { day - 1_462 } else { day };
    let seconds = i32::from(hour) * 3_600 + i32::from(minute) * 60 + i32::from(second);
    f64::from(day) + f64::from(seconds) / 86_400.0
}

impl Item {
    fn read(record: &Biff<'_>) -> OmResult<Option<Self>> {
        let mut values = record.pieces();
        Ok(Some(match record.kind {
            kind::SX_NIL => Self::Missing,
            kind::SX_NUM => Self::Number(values.f64()?),
            kind::SX_INT => Self::Number(f64::from(values.u16()?.cast_signed())),
            kind::SX_BOOL => Self::Truth(values.u16()? != 0),
            kind::SX_ERR => Self::Error(values.u16()?.to_le_bytes()[0]),
            kind::SX_STRING => match values.u16()? {
                u16::MAX => Self::Text(String::new()),
                count => Self::Text(values.text_of(count.into())?),
            },
            kind::SX_DTR => Self::Moment(moment(values)?),
            _ => return Ok(None),
        }))
    }

    /// Adds the record of the item.
    fn write(&self, out: &mut Records) {
        let data = Bytes::default();
        let (number, data) = match self {
            Self::Missing => (0, data),
            Self::Number(value) => (1, data.f64(*value)),
            Self::Truth(value) => (2, data.u8((*value).into())),
            Self::Error(code) => (3, data.u8(*code)),
            Self::Text(text) => (4, data.text(text)),
            Self::Moment([year, month, parts @ ..]) => {
                let data = data.u16(*year).u16(*month);
                let parts = parts.iter().map(|part| part.to_le_bytes()[0]);
                (5, parts.fold(data, Bytes::u8))
            }
        };
        out.add(new::PCDI_MISSING + number, &data);
    }
}

fn moment(mut values: Pieces<'_>) -> OmResult<[u16; 6]> {
    let mut parts = [values.u16()?, values.u16()?, 0, 0, 0, 0];
    for part in &mut parts[2..] {
        *part = values.u8()?.into();
    }
    Ok(parts)
}

/// What kinds of values a field has.
#[derive(Debug, Default)]
struct Kinds {
    has_text: bool,
    is_blank: bool,
    has_long_text: bool,
    /// The smallest and the largest number, and whether all are whole.
    numbers: Option<([f64; 2], bool)>,
    /// The first and the last date, and whether all are days without a time.
    moments: Option<([f64; 2], bool)>,
}

fn widen_limits(limits: &mut Option<([f64; 2], bool)>, value: f64) {
    let is_whole = value.fract() == 0.0;
    let ([first, last], was_whole) = limits.get_or_insert(([value; 2], true));
    *first = first.min(value);
    *last = last.max(value);
    *was_whole &= is_whole;
}

impl Kinds {
    fn note(&mut self, item: &Item, is_1904: bool) {
        match item {
            Item::Missing => self.is_blank = true,
            Item::Number(value) => widen_limits(&mut self.numbers, *value),
            Item::Truth(_) | Item::Error(_) => self.has_text = true,
            Item::Text(text) => {
                self.has_text = true;
                self.has_long_text |= text.encode_utf16().count() > 255;
            }
            Item::Moment(parts) => {
                widen_limits(&mut self.moments, serial(*parts, is_1904));
            }
        }
    }

    /// The start of the list of a field with that many items.
    fn bytes(&self, count: usize) -> Bytes {
        let (has_numbers, has_dates) = (self.numbers.is_some(), self.moments.is_some());
        let is_mixed =
            usize::from(self.has_text) + usize::from(has_numbers) + usize::from(has_dates) > 1;
        // Nothing is said about a field that has no values.
        let has_text = self.has_text || !(self.is_blank || has_numbers || has_dates);
        let has_numbers = has_numbers && !has_dates;
        let limits = match (self.numbers, self.moments) {
            (Some((limits, _)), None) => Some(limits),
            // The last day ends where the next one begins.
            (None, Some(([first, last], true))) if !is_mixed => Some([first, last + 1.0]),
            (None, Some((limits, false))) if !is_mixed => Some(limits),
            _ => None,
        };
        let flags = [
            has_text || self.is_blank || is_mixed,
            has_text || self.numbers.is_some(),
            has_dates,
            has_text,
            self.is_blank,
            is_mixed,
            has_numbers,
            has_numbers && self.numbers.is_some_and(|(_, are_whole)| are_whole),
            limits.is_some(),
            self.has_long_text,
        ];
        let flags = flags.iter().enumerate();
        let flags = flags.map(|(bit, is_set)| u16::from(*is_set) << bit).sum();
        let data = Bytes::default().u16(flags).count(count);
        limits.into_iter().flatten().fold(data, Bytes::f64)
    }
}

/// A formula, and the names in it.
struct Formula {
    data: Bytes,
    names: Records,
}

struct Field {
    name: String,
    flags: u16,
    data_type: u16,
    parent: u16,
    base: u16,
    formula: Option<Formula>,
    group_items: Vec<Item>,
    range: Option<Bytes>,
    /// To which group each item of the field below belongs.
    groups: Vec<u16>,
    items: Vec<Item>,
    kinds: Kinds,
}

impl Field {
    fn has(&self, bit: u16) -> bool {
        self.flags >> bit & 1 != 0
    }

    /// Whether the records have the places of its values in the list, and not the values.
    fn has_items(&self) -> bool {
        self.has(0)
    }
}

/// What a stream holds, in the new format.
pub(super) struct Cache {
    /// What stands at the start of the definition: whether records are kept, and other answers.
    pub flags: u16,
    pub date: f64,
    pub who: Option<String>,
    /// The names of the fields.
    pub names: Vec<String>,
    /// The fields and the calculated items.
    pub fields: Records,
    pub record_count: usize,
    pub records: Records,
}

fn formula(cursor: &mut Cursor<'_, '_>) -> OmResult<Formula> {
    let mut values = cursor.expect(kind::SX_FMLA)?;
    let (size, count) = (values.u16()?, values.u16()?);
    let tokens = values.take(size.into())?;
    let widened = widen(tokens, values.rest(), Place::Name, &Scope::default());
    let widened = widened.map_err(|why| damaged(&why.0))?;
    let mut names = Records::default();
    if count > 0 {
        names.add(new::BEGIN_P_NAMES, &Bytes::default().u32(count));
        for _ in 0..count {
            let mut values = cursor.expect(kind::SX_NAME)?;
            let flags = values.u16()?;
            let field = values.u16()?.cast_signed();
            let function = values.u16()?.to_le_bytes()[0];
            let pairs = values.u16()?;
            let data = Bytes::default().i32(field.into()).u8(function);
            names.add(
                new::BEGIN_P_NAME,
                &data.u8((flags >> 1 & 1).to_le_bytes()[0]),
            );
            if pairs > 0 {
                names.add(new::BEGIN_PN_PAIRS, &Bytes::default().u32(pairs));
                for _ in 0..pairs {
                    let mut values = cursor.expect(kind::SX_PAIR)?;
                    let field = values.u16()?;
                    let item = values.u16()?.cast_signed();
                    values.skip(2)?;
                    let flags = (values.u16()? >> 3 & 3).to_le_bytes()[0];
                    let data = Bytes::default().u8(flags).u32(field).i32(item.into());
                    names.add(new::BEGIN_PN_PAIR, &data);
                    names.mark(new::END_PN_PAIR);
                }
                names.mark(new::END_PN_PAIRS);
            }
            names.mark(new::END_P_NAME);
        }
        names.mark(new::END_P_NAMES);
    }
    Ok(Formula {
        data: Bytes::default().formula(&widened),
        names,
    })
}

fn items(cursor: &mut Cursor<'_, '_>, count: u16) -> OmResult<Vec<Item>> {
    let items = (0..count).map(|_| {
        let item = cursor.next().map(Item::read).transpose()?.flatten();
        item.ok_or_else(|| damaged("an item of a pivot cache is missing"))
    });
    items.collect()
}

/// How numbers or dates are put together (`SXRng` and what follows it).
fn range(cursor: &mut Cursor<'_, '_>, is_1904: bool) -> OmResult<Bytes> {
    let flags = cursor.expect(kind::SX_RNG)?.u16()?;
    let limits = items(cursor, 3)?;
    let numbers = limits.iter().map(|item| match item {
        Item::Number(value) => Ok(*value),
        Item::Moment(parts) => Ok(serial(*parts, is_1904)),
        _ => Err(damaged("a field is grouped by nothing")),
    });
    let numbers = numbers.collect::<OmResult<Vec<_>>>()?;
    let has_dates = matches!(limits[0], Item::Moment(_));
    let marks = (flags & 3).to_le_bytes()[0] | u8::from(has_dates) << 2;
    let data = Bytes::default().u8((flags >> 2 & 7).to_le_bytes()[0]);
    Ok(numbers.into_iter().fold(data.u8(marks), Bytes::f64))
}

fn field(cursor: &mut Cursor<'_, '_>, is_1904: bool) -> OmResult<Field> {
    let mut values = cursor.expect(kind::SX_FDB)?;
    let flags = values.u16()?;
    let (parent, base) = (values.u16()?, values.u16()?);
    values.skip(2)?;
    let (group_count, grouped_count, item_count) = (values.u16()?, values.u16()?, values.u16()?);
    let name = values.text()?;
    let data_type = cursor.expect(kind::SX_FDB_TYPE)?.u16()?;
    let mut field = Field {
        name,
        flags,
        data_type,
        parent,
        base,
        formula: None,
        group_items: Vec::new(),
        range: None,
        groups: Vec::new(),
        items: Vec::new(),
        kinds: Kinds::default(),
    };
    if field.has(15) {
        field.formula = Some(formula(cursor)?);
    } else {
        field.group_items = items(cursor, group_count)?;
        if field.has(4) {
            field.range = Some(range(cursor, is_1904)?);
        }
        while field.groups.len() < usize::from(grouped_count) {
            let mut values = cursor.expect(kind::SX_ISXOPER)?;
            while !values.is_empty() && field.groups.len() < usize::from(grouped_count) {
                field.groups.push(values.u16()?);
            }
        }
    }
    field.items = items(cursor, item_count)?;
    for item in &field.items {
        field.kinds.note(item, is_1904);
    }
    Ok(field)
}

/// Reads the records, and notes the kinds of values that no list of a field has.
fn read_records(
    cursor: &mut Cursor<'_, '_>,
    fields: &mut [Field],
    is_1904: bool,
) -> OmResult<(usize, Records)> {
    let has_places = fields.iter().any(Field::has_items);
    let mut count = 0;
    let mut out = Records::default();
    while !fields.is_empty() && cursor.peek().is_some() {
        let mut places = if has_places {
            cursor.expect(kind::SX_DBB)?
        } else {
            Pieces::new(&[])
        };
        out.mark(new::PCR_RECORD_DT);
        for field in &mut *fields {
            if field.has_items() {
                let place = if field.has(9) {
                    places.u16()?
                } else {
                    places.u8()?.into()
                };
                if usize::from(place) >= field.items.len() {
                    return Err(damaged("a record of a pivot cache has an unknown item"));
                }
                out.add(new::PCDI_MISSING + 6, &Bytes::default().u32(place));
            } else {
                let item = cursor.next().map(Item::read).transpose()?.flatten();
                let item = item.ok_or_else(|| damaged("a record of a pivot cache ends early"))?;
                item.write(&mut out);
                field.kinds.note(&item, is_1904);
            }
        }
        count += 1;
    }
    Ok((count, out))
}

/// Adds a field. The first ones come from the data, and all others are made from them.
fn write_field(out: &mut Records, fields: &[Field], index: usize, own_count: usize) {
    let field = &fields[index];
    let is_in_records = index < own_count;
    let flags = field.flags >> 13 & 3
        | u16::from(is_in_records) << 2
        | u16::from(field.formula.is_some()) << 8;
    let data = Bytes::default().u16(flags).u32(0_u32).u16(field.data_type);
    let data = data.bytes(&[0; 12]).text(&field.name);
    let formula = field.formula.as_ref();
    out.add(
        new::BEGIN_PCD_FIELD,
        &formula.map_or(data.clone(), |formula| data.bytes(&formula.data.0)),
    );
    if let Some(formula) = formula {
        out.append(formula.names.clone());
    }
    if is_in_records {
        out.add(new::BEGIN_PCDF_ATBL, &field.kinds.bytes(field.items.len()));
        for item in &field.items {
            item.write(out);
        }
        out.mark(new::END_PCDF_ATBL);
    }
    let is_group = field.range.is_some() || !field.group_items.is_empty();
    if field.has(3) || is_group {
        let known = |number: usize| {
            if number < fields.len() {
                number
            } else {
                usize::MAX
            }
        };
        let parent = if field.has(3) {
            known(field.parent.into())
        } else {
            usize::MAX
        };
        let base = match (is_group, is_in_records) {
            (false, _) => usize::MAX,
            // What it says about itself can be wrong.
            (true, true) => index,
            (true, false) => known(field.base.into()),
        };
        // The largest number stands for none.
        let data = Bytes::default().count(parent).count(base);
        out.add(new::BEGIN_PCDF_GROUP, &data);
        if let Some(range) = &field.range {
            out.add(new::BEGIN_PCDFG_RANGE, range);
            out.mark(new::END_PCDFG_RANGE);
        } else if !field.groups.is_empty() {
            out.add(
                new::BEGIN_PCDFG_DISCRETE,
                &Bytes::default().count(field.groups.len()),
            );
            for group in &field.groups {
                out.add(new::PCDI_MISSING + 6, &Bytes::default().u32(*group));
            }
            out.mark(new::END_PCDFG_DISCRETE);
        }
        if is_group {
            out.add(
                new::BEGIN_PCDFG_ITEMS,
                &Bytes::default().count(field.group_items.len()),
            );
            for item in &field.group_items {
                item.write(out);
            }
            out.mark(new::END_PCDFG_ITEMS);
        }
        out.mark(new::END_PCDF_GROUP);
    }
    out.mark(new::END_PCD_FIELD);
}

/// Reads a stream.
pub(super) fn cache(records: &[Biff<'_>], is_1904: bool) -> OmResult<Cache> {
    let records = records.iter().collect::<Vec<_>>();
    let mut cursor = Cursor::new(&records);
    let mut values = cursor.expect(kind::SX_DB)?;
    values.skip(6)?;
    let flags = values.u16()?;
    values.skip(2)?;
    let (own_count, count) = (usize::from(values.u16()?), values.u16()?);
    values.skip(4)?;
    let who = match values.u16()? {
        u16::MAX | 0 => None,
        count => Some(values.text_of(count.into())?),
    };
    let date = cursor.expect(kind::SX_DB_EX)?.f64()?;

    let mut calculated = Vec::new();
    while cursor.peek().is_some_and(|kind| kind == kind::SX_FMLA) {
        let formula = formula(&mut cursor)?;
        let area = Area::read(&mut cursor)?.records();
        cursor.expect(kind::SX_FORMULA)?;
        calculated.push((formula, area));
    }
    let mut fields = Vec::new();
    for _ in 0..count {
        fields.push(field(&mut cursor, is_1904)?);
    }
    if own_count > fields.len() {
        return Err(damaged("a pivot cache has too few fields"));
    }
    let (record_count, records) = if flags & 1 != 0 {
        read_records(&mut cursor, &mut fields[..own_count], is_1904)?
    } else {
        Default::default()
    };

    let mut out = Records::default();
    out.add(new::BEGIN_PCD_FIELDS, &Bytes::default().u32(count));
    for index in 0..fields.len() {
        write_field(&mut out, &fields, index, own_count);
    }
    out.mark(new::END_PCD_FIELDS);
    if !calculated.is_empty() {
        out.add(
            new::BEGIN_PCD_CALC_ITEMS,
            &Bytes::default().count(calculated.len()),
        );
        for (formula, area) in calculated {
            let data = Bytes::default().i32(-1).bytes(&formula.data.0);
            out.add(new::BEGIN_PCD_CALC_ITEM, &data);
            out.append(area).append(formula.names);
            out.mark(new::END_PCD_CALC_ITEM);
        }
        out.mark(new::END_PCD_CALC_ITEMS);
    }
    Ok(Cache {
        flags,
        date,
        who,
        names: fields.into_iter().map(|field| field.name).collect(),
        fields: out,
        record_count,
        records,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn days_have_the_numbers_that_cells_have() {
        for (parts, number) in [
            ([1900, 1, 0, 6, 0, 0], 0.25),
            ([1900, 1, 1, 0, 0, 0], 1.0),
            ([1900, 2, 29, 0, 0, 0], 60.0),
            ([1900, 3, 1, 0, 0, 0], 61.0),
            ([2000, 2, 29, 12, 0, 0], 36_585.5),
            ([2016, 1, 6, 0, 0, 0], 42_375.0),
            ([9999, 12, 31, 0, 0, 0], 2_958_465.0),
        ] {
            assert_eq!(serial(parts, false), number, "{parts:?}");
        }
        assert_eq!(serial([1904, 1, 2, 0, 0, 0], true), 1.0);
    }

    #[test]
    fn fields_say_what_kinds_of_values_they_have() {
        let day = |day| Item::Moment([2016, 1, day, 0, 0, 0]);
        let text = |text: &str| Item::Text(text.to_string());
        let number = Item::Number;
        // The flags are those that Excel writes: 0 mixed with anything, 1 not only dates,
        // 2 dates, 3 texts, 4 blank, 5 mixed, 6 numbers, 7 whole numbers, 8 limits, 9 long texts.
        for (items, flags, limits) in [
            (vec![], 0b00_0000_1011, vec![]),
            (vec![text("a"), Item::Truth(true)], 0b00_0000_1011, vec![]),
            (vec![text(&"a".repeat(256))], 0b10_0000_1011, vec![]),
            (
                vec![number(1.0), number(3.0)],
                0b01_1100_0010,
                vec![1.0, 3.0],
            ),
            (
                vec![number(1.5), number(-2.0)],
                0b01_0100_0010,
                vec![-2.0, 1.5],
            ),
            (
                vec![number(1.0), Item::Missing],
                0b01_1101_0011,
                vec![1.0, 1.0],
            ),
            (vec![number(1.0), text("a")], 0b01_1110_1011, vec![1.0, 1.0]),
            (
                vec![number(1.5), Item::Error(7)],
                0b01_0110_1011,
                vec![1.5, 1.5],
            ),
            (
                vec![day(6), day(8)],
                0b01_0000_0100,
                vec![42_375.0, 42_378.0],
            ),
            (
                vec![day(6), Item::Missing],
                0b01_0001_0101,
                vec![42_375.0, 42_376.0],
            ),
            (vec![day(6), text("a")], 0b00_0010_1111, vec![]),
            (vec![Item::Missing], 0b00_0001_0001, vec![]),
        ] {
            let mut kinds = Kinds::default();
            for item in &items {
                kinds.note(item, false);
            }
            let expected = Bytes::default().u16(flags).count(items.len());
            let expected = limits.into_iter().fold(expected, Bytes::f64);
            assert_eq!(kinds.bytes(items.len()), expected, "{items:?}");
        }
    }
}
