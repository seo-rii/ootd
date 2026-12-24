//! The rows of a sheet and what their cells contain.

use super::build::{Bytes, Records};
use super::formula::{OLD_COLUMNS, OLD_ROWS, Place, Widened, member_of, widen};
use super::kind;
use super::sheet::{Context, small_range};
use super::stream::{Biff, Pieces};
use super::strings::RichText;
use crate::records::{Range, address};
use crate::xlsb::kind as new;
use office_common::OmResult;
use std::collections::{BTreeMap, BTreeSet};

/// The kind of formulas in earlier versions. Excel reads such a record as if it were a new one.
const OLD_FORMULA: u16 = 0x0406;

struct Row {
    /// In twentieths of a point, if it is not that of all rows.
    height: Option<u16>,
    flags: u16,
    format: u16,
}

struct Cell {
    row: u32,
    column: u32,
    format: u16,
    content: Content,
}

enum Content {
    /// A value alone, or together with the formula whose result it is.
    Value(Value),
    Formula(Box<Formula>, Value),
}

#[derive(Clone)]
enum Value {
    Blank,
    Short(u32),
    Number(f64),
    Bool(u8),
    Error(u8),
    Shared(u32),
    Text(String),
    Rich(RichText),
}

struct Formula {
    flags: u16,
    tokens: Vec<u8>,
    extra: Vec<u8>,
}

/// A formula that several cells have.
enum Group {
    Shared {
        range: Range,
        tokens: Vec<u8>,
    },
    Array {
        range: Range,
        flags: u16,
        tokens: Vec<u8>,
        extra: Vec<u8>,
    },
    /// The results of a formula for other values of one or two cells.
    Table(Bytes),
}

#[derive(Default)]
pub(super) struct Cells {
    rows: BTreeMap<u32, Row>,
    cells: Vec<Cell>,
    /// By the cells that the members of a group name.
    groups: BTreeMap<(u32, u32), Group>,
    /// Whether the text that the last formula gives is still to come.
    waits_for_text: bool,
}

impl Cells {
    /// Takes a record, if it is one of a row or a cell.
    pub fn take(&mut self, record: &Biff<'_>) -> OmResult<bool> {
        let mut values = record.pieces();
        match record.kind {
            kind::ROW => {
                let row = u32::from(values.u16()?);
                values.skip(4)?;
                let height = values.u16()?;
                values.skip(4)?;
                let (flags, format) = (values.u16()?, values.u16()?);
                let row_format = Row {
                    height: Some(height & 0x7FFF).filter(|_| height & 0x8000 == 0),
                    flags,
                    format,
                };
                self.rows.insert(row, row_format);
            }
            kind::BLANK => self.add(&mut values, Value::Blank)?,
            kind::MUL_BLANK | kind::MUL_RK => {
                let (row, first) = (u32::from(values.u16()?), u32::from(values.u16()?));
                let is_blank = record.kind == kind::MUL_BLANK;
                let size = if is_blank { 2 } else { 6 };
                let count = values.rest().len().saturating_sub(2) / size;
                for column in (first..OLD_COLUMNS).take(count) {
                    let format = values.u16()?;
                    let value = if is_blank {
                        Value::Blank
                    } else {
                        Value::Short(values.u32()?)
                    };
                    self.put((row, column), format, Content::Value(value));
                }
            }
            kind::RK => {
                let cell = values.take(6)?;
                let value = Value::Short(values.u32()?);
                self.add(&mut Pieces::new(cell), value)?;
            }
            kind::NUMBER => {
                let cell = values.take(6)?;
                let value = Value::Number(values.f64()?);
                self.add(&mut Pieces::new(cell), value)?;
            }
            kind::BOOL_ERR => {
                let cell = values.take(6)?;
                let (value, is_error) = (values.u8()?, values.u8()? != 0);
                let value = if is_error {
                    Value::Error(value)
                } else {
                    Value::Bool(value)
                };
                self.add(&mut Pieces::new(cell), value)?;
            }
            kind::LABEL_SST => {
                let cell = values.take(6)?;
                let value = Value::Shared(values.u32()?);
                self.add(&mut Pieces::new(cell), value)?;
            }
            kind::LABEL | kind::R_STRING => {
                let cell = values.take(6)?;
                let text = values.text()?;
                let value = if record.kind == kind::R_STRING {
                    let mut text = RichText::plain(text);
                    for _ in 0..values.u16()? {
                        text.add_run((values.u16()?, values.u16()?));
                    }
                    Value::Rich(text)
                } else {
                    Value::Text(text)
                };
                self.add(&mut Pieces::new(cell), value)?;
            }
            kind::FORMULA | OLD_FORMULA => self.formula(values)?,
            kind::STRING => {
                let text = values.text()?;
                if std::mem::take(&mut self.waits_for_text)
                    && let Some(cell) = self.cells.last_mut()
                    && let Content::Formula(_, value) = &mut cell.content
                {
                    *value = Value::Text(text);
                }
            }
            kind::SHR_FMLA => {
                let range = small_range(&mut values)?;
                values.skip(2)?;
                let size = usize::from(values.u16()?);
                let tokens = values.take(size)?.to_vec();
                self.group(range, |range| Group::Shared { range, tokens });
            }
            kind::ARRAY => {
                let range = small_range(&mut values)?;
                let flags = values.u16()?;
                values.skip(4)?;
                let size = usize::from(values.u16()?);
                let tokens = values.take(size)?.to_vec();
                let extra = values.rest().to_vec();
                self.group(range, |range| Group::Array {
                    range,
                    flags,
                    tokens,
                    extra,
                });
            }
            kind::TABLE => {
                let range = small_range(&mut values)?;
                let flags = values.u16()?;
                let mut data = Bytes::default();
                for _ in 0..4 {
                    data = data.u32(values.u16()?);
                }
                let flags = flags >> 2 & 0x0F | (flags & 1) << 4;
                let data = data.u8(flags.to_le_bytes()[0]);
                self.group(range, |range| {
                    Group::Table(Bytes::default().range(range).bytes(&data.0))
                });
            }
            _ => return Ok(false),
        }
        Ok(true)
    }

    /// Adds a cell from where it is and its format.
    fn add(&mut self, cell: &mut Pieces<'_>, value: Value) -> OmResult<()> {
        let place = (cell.u16()?.into(), cell.u16()?.into());
        self.put(place, cell.u16()?, Content::Value(value));
        Ok(())
    }

    fn put(&mut self, (row, column): (u32, u32), format: u16, content: Content) {
        if row < OLD_ROWS && column < OLD_COLUMNS {
            self.cells.push(Cell {
                row,
                column,
                format,
                content,
            });
        }
    }

    fn formula(&mut self, mut values: Pieces<'_>) -> OmResult<()> {
        let place = (values.u16()?.into(), values.u16()?.into());
        let format = values.u16()?;
        let mut result = Pieces::new(values.take(8)?);
        let result = match result.rest() {
            [kind, _, value, .., 0xFF, 0xFF] => match kind {
                0 => {
                    self.waits_for_text = true;
                    Value::Text(String::new())
                }
                1 => Value::Bool(*value),
                2 => Value::Error(*value),
                _ => Value::Text(String::new()),
            },
            _ => Value::Number(result.f64()?),
        };
        let flags = values.u16()?;
        values.skip(4)?;
        let size = usize::from(values.u16()?);
        let formula = Formula {
            flags,
            tokens: values.take(size)?.to_vec(),
            extra: values.rest().to_vec(),
        };
        self.put(place, format, Content::Formula(Box::new(formula), result));
        Ok(())
    }

    /// Adds the formula of a group. The cell before says how the others name it.
    fn group(&mut self, range: Range, group: impl FnOnce(Range) -> Group) {
        let first = self.cells.last().and_then(|cell| match &cell.content {
            Content::Formula(formula, _) => member_of(&formula.tokens),
            Content::Value(_) => None,
        });
        let first = first.unwrap_or((range.first_row, range.first_column));
        self.groups.insert(first, group(range));
    }

    /// The smallest range with all cells, for sheets that do not say it right.
    pub fn used_range(&self) -> Option<Range> {
        let rows = self.cells.iter().map(|cell| cell.row);
        let columns = self.cells.iter().map(|cell| cell.column);
        let (first_row, last_row) = (rows.clone().min()?, rows.max()?);
        Range::try_new(first_row, last_row, columns.clone().min()?, columns.max()?)
    }

    /// The heights of rows in pixels where they are not the usual one.
    pub fn heights(&self) -> BTreeMap<u32, u32> {
        let own = self.rows.iter().filter_map(|(row, format)| {
            let is_hidden = format.flags & 1 << 5 != 0;
            let height = if is_hidden { Some(0) } else { format.height };
            Some((*row, u32::from(height?) / 15))
        });
        own.collect()
    }

    /// Writes everything between the begin and the end of the cells. In `phonetic` the texts say
    /// how they are read aloud.
    pub fn write(mut self, height: u16, phonetic: &[Range], context: &mut Context<'_>) -> Records {
        // The last of several records about a cell is the one that counts.
        self.cells.sort_by_key(|cell| (cell.row, cell.column));
        let mut out = Records::default();
        let mut cells = std::mem::take(&mut self.cells).into_iter().peekable();
        let rows = std::mem::take(&mut self.rows);
        let mut rows = rows.into_iter().peekable();
        let mut writer = Writer {
            groups: self.groups,
            begun: BTreeSet::new(),
            expanded: BTreeSet::new(),
        };
        loop {
            let next = [
                rows.peek().map(|(row, _)| *row),
                cells.peek().map(|cell| cell.row),
            ];
            let Some(row) = next.into_iter().flatten().min() else {
                break;
            };
            let format = rows.next_if(|(number, _)| *number == row);
            let format = format.map(|(_, format)| format);
            let has_cells = cells.peek().is_some_and(|cell| cell.row == row);
            if !has_cells && format.as_ref().is_none_or(|row| row.is_usual(height)) {
                continue;
            }
            out.add(new::ROW_HDR, &row_header(row, format, height, context));
            while let Some(cell) = cells.next_if(|cell| cell.row == row) {
                let is_replaced = cells
                    .peek()
                    .is_some_and(|next| (next.row, next.column) == (row, cell.column));
                if !is_replaced {
                    let is_read_aloud = phonetic
                        .iter()
                        .any(|range| range.contains(cell.row, cell.column));
                    writer.cell(&mut out, cell, is_read_aloud, context);
                }
            }
        }
        out
    }
}

impl Row {
    fn is_usual(&self, height: u16) -> bool {
        self.height.is_none_or(|own| own == height)
            && self.flags & 0xF7 == 0
            && self.format & 0x7000 == 0
    }
}

fn row_header(row: u32, format: Option<Row>, height: u16, context: &mut Context<'_>) -> Bytes {
    let Some(format) = format else {
        let data = Bytes::default().u32(row).u32(0_u32).u16(height);
        return data.bytes(&[0; 7]);
    };
    let has = |flags: u16, bit: u32| u8::from(flags >> bit & 1 != 0);
    let flags = format.flags;
    let style = if has(flags, 7) != 0 {
        context.styles.cell_format(format.format & 0x0FFF)
    } else {
        0
    };
    let level = (flags & 7).to_le_bytes()[0];
    let main =
        level | has(flags, 4) << 3 | has(flags, 5) << 4 | has(flags, 6) << 5 | has(flags, 7) << 6;
    let edges = has(format.format, 12) | has(format.format, 13) << 1;
    let data = Bytes::default().u32(row).u32(style);
    let data = data.u16(format.height.unwrap_or(height));
    let data = data.u8(edges).u8(main).u8(has(format.format, 14));
    data.u32(0_u32)
}

struct Writer {
    groups: BTreeMap<(u32, u32), Group>,
    /// Groups whose first cell is written.
    begun: BTreeSet<(u32, u32)>,
    /// Groups each of whose cells gets a formula of its own.
    expanded: BTreeSet<(u32, u32)>,
}

impl Writer {
    fn cell(&mut self, out: &mut Records, cell: Cell, is_aloud: bool, context: &mut Context<'_>) {
        let style = context.styles.cell_format(cell.format & 0x0FFF);
        let start = Bytes::default().u32(cell.column);
        let start = start.u32(style & 0x00FF_FFFF | u32::from(is_aloud) << 24);
        let place = (cell.row, cell.column);
        let (formula, value) = match cell.content {
            Content::Value(value) => (None, value),
            Content::Formula(formula, value) => (Some(formula), value),
        };
        let value = settled(value, place, context);
        if let Some(formula) = formula {
            match self.formula(&formula, place, context) {
                Ok((widened, group)) => {
                    let (kind, data) = match value {
                        Value::Text(text) => (new::FMLA_STRING, start.text(&text)),
                        Value::Bool(value) => (new::FMLA_BOOL, start.u8(value)),
                        Value::Error(value) => (new::FMLA_ERROR, start.u8(value)),
                        Value::Number(value) => (new::FMLA_NUM, start.f64(value)),
                        _ => (new::FMLA_STRING, start.text("")),
                    };
                    out.add(kind, &data.u16((formula.flags & 1) << 1).formula(&widened));
                    if let Some((kind, data)) = group {
                        out.add(kind, &data);
                    }
                    return;
                }
                Err(why) => {
                    let place = address(cell.row, cell.column);
                    let sheet = context.name;
                    context
                        .report
                        .leave_out(format!("the formula of {sheet}!{place}: {why}"));
                }
            }
        }
        let (kind, data) = match value {
            Value::Blank => (new::CELL_BLANK, start),
            Value::Short(value) => (new::CELL_RK, start.u32(value)),
            Value::Number(value) => (new::CELL_REAL, start.f64(value)),
            Value::Bool(value) => (new::CELL_BOOL, start.u8(value)),
            Value::Error(value) => (new::CELL_ERROR, start.u8(value)),
            Value::Shared(number) => (new::CELL_ISST, start.u32(number)),
            Value::Text(text) => (new::CELL_ST, start.text(&text)),
            Value::Rich(text) => {
                let text = text.bytes(context.styles);
                (new::CELL_R_STRING, start.bytes(&text.0))
            }
        };
        out.add(kind, &data);
    }

    /// The formula of a cell, and that of its group if it is the first cell of it.
    fn formula(
        &mut self,
        formula: &Formula,
        place: (u32, u32),
        context: &Context<'_>,
    ) -> Result<(Widened, Option<(u16, Bytes)>), String> {
        let (tokens, extra) = (&formula.tokens, &formula.extra);
        let here = Place::Cell(place.0, place.1);
        let scope = context.scope;
        let own = |tokens, extra| widen(tokens, extra, here, scope).map_err(|why| why.0);
        let Some(first) = member_of(tokens) else {
            return Ok((own(tokens, extra)?, None));
        };
        let group = self.groups.get(&first);
        let group = group.ok_or("the formula of its group is missing")?;
        match group {
            Group::Shared { range, tokens }
                if self.expanded.contains(&first) || !range.contains(place.0, place.1) =>
            {
                return Ok((own(tokens, &[])?, None));
            }
            Group::Array { range, .. } if !range.contains(place.0, place.1) => {
                return Err("the formula of its group is for other cells".to_string());
            }
            _ => {}
        }
        if self.begun.contains(&first) {
            return Ok((Widened::member(first), None));
        }
        self.begun.insert(first);
        let member = Widened::member(first);
        let (kind, data) = match group {
            Group::Shared { range, tokens } => {
                let corners = [
                    (range.first_row, range.first_column),
                    (range.last_row, range.last_column),
                ];
                let goes_around = corners.into_iter().any(|(row, column)| {
                    let widened = widen(tokens, &[], Place::Cell(row, column), scope);
                    widened.is_ok_and(|formula| formula.goes_around)
                });
                // The other cells count from this one, and there are more rows to count now.
                if goes_around {
                    self.expanded.insert(first);
                    return Ok((own(tokens, &[])?, None));
                }
                let data = Bytes::default().range(*range);
                (new::SHR_FMLA, data.formula(&own(tokens, &[])?))
            }
            Group::Array {
                range,
                flags,
                tokens,
                extra,
            } => {
                let flags = u8::from(flags & 1 != 0);
                let data = Bytes::default().range(*range).u8(flags);
                (new::ARR_FMLA, data.formula(&own(tokens, extra)?))
            }
            Group::Table(data) => (new::TABLE, data.clone()),
        };
        Ok((member, Some((kind, data))))
    }
}

/// The value, unless it is none that the new format knows.
fn settled(value: Value, (row, column): (u32, u32), context: &mut Context<'_>) -> Value {
    let what = match &value {
        Value::Shared(number) if *number as usize >= context.text_count => "whose text is missing",
        Value::Error(0x00 | 0x07 | 0x0F | 0x17 | 0x1D | 0x24 | 0x2A) => return value,
        Value::Error(_) => "with an unknown error",
        _ => return value,
    };
    let (sheet, place) = (context.name, address(row, column));
    context
        .report
        .leave_out(format!("the cell {sheet}!{place} {what}"));
    match value {
        Value::Error(_) => Value::Error(0x2A),
        _ => Value::Blank,
    }
}
