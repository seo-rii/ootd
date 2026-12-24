//! The filter of a worksheet, and how its cells were sorted.

use super::build::{Bytes, Records};
use super::kind;
use super::sheet::{Context, range, widened};
use super::stream::{Biff, Pieces};
use crate::records::{Range, damaged, short_number};
use crate::xlsb::kind as new;
use crate::xml::number;
use office_common::OmResult;
use std::collections::BTreeMap;

#[derive(Default)]
pub(super) struct Filters {
    /// Whether the sheet has a filter, even if it has no conditions.
    is_there: bool,
    range: Option<Range>,
    columns: BTreeMap<u16, Records>,
    /// How the filter, and then other cells of the sheet, were sorted.
    orders: [Records; 2],
}

/// One of the values that a filter compares cells with.
struct Condition {
    kind: u8,
    comparison: u8,
    value: [u8; 8],
    has_wildcards: bool,
    text: Option<String>,
}

impl Filters {
    pub fn take(&mut self, record: &Biff<'_>, context: &mut Context<'_>) -> OmResult<bool> {
        let mut values = record.pieces();
        match record.kind {
            kind::AUTO_FILTER_INFO => self.is_there = true,
            kind::AUTO_FILTER => self.read(values)?,
            kind::AUTO_FILTER12 => self.read_later(values, context)?,
            kind::SORT_DATA => {
                values.skip(12)?;
                let flags = values.u16()?;
                let order = match flags >> 3 & 7 {
                    0 => 1,
                    2 => 0,
                    // Tables, and how they are sorted, are left out.
                    _ => return Ok(true),
                };
                self.orders[order] = sort_state(flags & 7, values)?;
            }
            _ => return Ok(false),
        }
        Ok(true)
    }

    fn set(&mut self, column: u16, is_hidden: bool, conditions: Records) {
        let mut records = Records::default();
        let data = Bytes::default().u32(column).u16(is_hidden.into());
        records.add(new::BEGIN_FILTER_COLUMN, &data);
        records.append(conditions).mark(new::END_FILTER_COLUMN);
        self.columns.insert(column, records);
    }

    /// Reads a filter as Excel 2003 knew them.
    fn read(&mut self, mut values: Pieces<'_>) -> OmResult<()> {
        let column = values.u16()?;
        let flags = values.u16()?;
        let mut conditions = [
            Condition::read(&mut values, true)?,
            Condition::read(&mut values, true)?,
        ];
        let mut records = Records::default();
        if flags & 1 << 4 != 0 {
            let flags = flags >> 5;
            let count = f64::from(flags >> 2);
            let data = Bytes::default().u8(flags.to_le_bytes()[0] & 3);
            records.add(new::TOP10FILTER, &data.f64(count).f64(0.0));
        } else {
            for condition in &mut conditions {
                condition.read_text(&mut values)?;
            }
            let conditions = conditions.iter().filter(|condition| condition.kind != 0);
            let conditions = conditions.collect::<Vec<_>>();
            write_conditions(&mut records, &conditions, flags & 3 == 0);
        }
        self.set(column, false, records);
        Ok(())
    }

    /// Reads a filter that only later versions know.
    fn read_later(&mut self, mut values: Pieces<'_>, context: &mut Context<'_>) -> OmResult<()> {
        values.skip(4)?;
        let range = range(&mut values)?;
        let column = values.u16()?;
        let is_hidden = values.u32()? != 0;
        let (kind, custom) = (values.u32()?, values.u32()?);
        let (criteria, dates) = (values.u32()?, values.u32()?);
        values.skip(6)?;
        // Filters of tables are left out with them.
        if values.u32()? != u32::MAX {
            return Ok(());
        }
        values.skip(16)?;
        self.range = Some(range);
        let mut records = Records::default();
        match kind {
            0 if custom != 0 => {
                let data = Bytes::default().u32(custom).u8(0).f64(0.0).f64(0.0);
                records.add(new::DYNAMIC_FILTER, &data);
            }
            0 => {
                let mut conditions = Vec::new();
                for _ in 0..criteria {
                    let mut condition = Condition::read(&mut values, false)?;
                    condition.read_text(&mut values)?;
                    conditions.push(condition);
                }
                let mut groups = Vec::new();
                for _ in 0..dates {
                    groups.push(Bytes(values.take(24)?.to_vec()));
                }
                let conditions = conditions.iter().collect::<Vec<_>>();
                if groups.is_empty() {
                    write_conditions(&mut records, &conditions, false);
                } else {
                    write_list(&mut records, &conditions, &groups);
                }
            }
            1 | 2 => {
                let size = values.rest().len();
                let format = context.styles.read_difference(&mut values, Some(size))?;
                let format = format.ok_or_else(|| damaged("a filter has no color"))?;
                let data = Bytes::default().u32(format).u32(kind == 1);
                records.add(new::COLOR_FILTER, &data);
            }
            3 => {
                let data = Bytes::default().bytes(values.take(8)?);
                records.add(new::ICON_FILTER, &data);
            }
            _ => return Err(damaged("a filter has an unknown kind")),
        }
        self.set(column, is_hidden, records);
        Ok(())
    }

    pub fn write(self, out: &mut Records, context: &mut Context<'_>) {
        let [filter, others] = self.orders;
        if self.is_there || !self.columns.is_empty() {
            let range = context.globals.filtered_range(context.old_number);
            match range.or(self.range).map(widened) {
                Some(range) => {
                    let width = range.last_column - range.first_column;
                    out.add(new::BEGIN_A_FILTER, &Bytes::default().range(range));
                    for (column, records) in self.columns {
                        if u32::from(column) <= width {
                            out.append(records);
                        }
                    }
                    out.append(filter).mark(new::END_A_FILTER);
                }
                None => context
                    .report
                    .leave_out("a filter that does not say of which cells"),
            }
        }
        out.append(others);
    }
}

impl Condition {
    /// Reads a condition without its text, which follows later.
    fn read(values: &mut Pieces<'_>, is_old: bool) -> OmResult<Self> {
        let (mut kind, comparison) = (values.u8()?, values.u8()?);
        let mut value = [0; 8];
        value.copy_from_slice(values.take(8)?);
        let mut text = None;
        let mut has_wildcards = false;
        match kind {
            0x02 => {
                let number = u32::from_le_bytes([value[0], value[1], value[2], value[3]]);
                value = short_number(number).to_le_bytes();
                kind = 0x04;
            }
            0x06 => {
                let place = if is_old { 4 } else { 0 };
                has_wildcards = value[place + 1] == 0;
                // How long it is, until it is read.
                value = [value[place], 0, 0, 0, 0, 0, 0, 0];
                text = Some(String::new());
            }
            _ => {}
        }
        Ok(Self {
            kind,
            comparison,
            value,
            has_wildcards,
            text,
        })
    }

    fn read_text(&mut self, values: &mut Pieces<'_>) -> OmResult<()> {
        if let Some(text) = &mut self.text {
            *text = values.text_of(self.value[0].into())?;
            self.value = [0; 8];
        }
        Ok(())
    }

    /// The text of the cells that it shows, if these are all with one text.
    fn listed(&self) -> Option<String> {
        match (self.kind, self.comparison) {
            (0x04, 2) => Some(number(f64::from_le_bytes(self.value))),
            (0x06, 2) if !self.has_wildcards => self.text.clone(),
            _ => None,
        }
    }

    fn shows_blanks(&self) -> bool {
        self.kind == 0x0C
    }
}

/// Writes conditions, as a list of texts if they are only that.
fn write_conditions(out: &mut Records, conditions: &[&Condition], needs_all: bool) {
    let is_list = |condition: &&Condition| {
        condition.shows_blanks() || condition.kind == 0x06 && condition.listed().is_some()
    };
    if conditions.len() > 2
        || conditions.iter().all(is_list) && !(needs_all && conditions.len() > 1)
    {
        write_list(out, conditions, &[]);
        return;
    }
    let needs_one = !(needs_all && conditions.len() > 1);
    out.add(new::BEGIN_CUSTOM_FILTERS, &Bytes::default().u32(needs_one));
    for condition in conditions {
        let data = Bytes::default().u8(condition.kind).u8(condition.comparison);
        let data = data.bytes(&condition.value);
        let data = match &condition.text {
            Some(text) => data.text(text),
            None => data,
        };
        out.add(new::CUSTOM_FILTER, &data);
    }
    out.mark(new::END_CUSTOM_FILTERS);
}

fn write_list(out: &mut Records, conditions: &[&Condition], dates: &[Bytes]) {
    let shows_blanks = conditions.iter().any(|condition| condition.shows_blanks());
    out.add(new::BEGIN_FILTERS, &Bytes::default().u32(shows_blanks));
    for text in conditions.iter().filter_map(|condition| condition.listed()) {
        out.add(new::FILTER, &Bytes::default().text(&text));
    }
    for date in dates {
        out.add(new::A_FILTER_DATE_GROUP_ITEM, date);
    }
    out.mark(new::END_FILTERS);
}

/// Reads a range whose rows and columns have four bytes (`RFX`).
fn large_range(values: &mut Pieces<'_>) -> OmResult<Range> {
    let rows = (values.u32()?, values.u32()?);
    let range = Range::try_new(rows.0, rows.1, values.u32()?, values.u32()?);
    range.ok_or_else(|| damaged("a range lies outside the worksheet"))
}

fn sort_state(flags: u16, mut values: Pieces<'_>) -> OmResult<Records> {
    let range = widened(large_range(&mut values)?);
    let count = values.u32()?;
    values.skip(4)?;
    let mut out = Records::default();
    let data = Bytes::default().u16(flags).range(range);
    out.add(new::BEGIN_SORT_STATE, &data.u32(count));
    for _ in 0..count {
        let flags = values.u16()?;
        let range = widened(large_range(&mut values)?);
        let data = Bytes::default().u16(flags & 0x1F).range(range);
        let data = data.bytes(values.take(8)?);
        let length = values.u32()? as usize;
        let list = if length > 0 {
            Some(values.text_of(length)?)
        } else {
            None
        };
        out.add(new::BEGIN_SORT_COND, &data.optional_text(list.as_deref()));
        out.mark(new::END_SORT_COND);
    }
    out.mark(new::END_SORT_STATE);
    Ok(out)
}
