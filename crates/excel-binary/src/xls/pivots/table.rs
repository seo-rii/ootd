//! How a sheet shows the data of a cache ([MS-XLS] 2.1.7.20.5, `PIVOTCORE` and `PIVOTFRT`).

use super::areas::Area;
use super::{Cursor, added_text, addition, all_items};
use crate::records::{Range, damaged};
use crate::xls::build::{Bytes, Records};
use crate::xls::kind;
use crate::xls::sheet::{Context, range};
use crate::xls::stream::{Biff, Pieces};
use crate::xlsb::{PIVOT_TABLES, kind as new};
use office_common::OmResult;

/// The records of the tables of a sheet.
#[derive(Default)]
pub(in crate::xls) struct Tables<'r, 'a>(Vec<Vec<&'r Biff<'a>>>);

/// The kinds of lines, by the numbers that old files give them. Their order changed.
const LINES: [u16; 15] = [0, 1, 2, 3, 8, 4, 5, 6, 7, 9, 10, 11, 12, 13, 14];
const GRAND_TOTAL: u16 = 13;
const BLANK: u16 = 14;

impl<'r, 'a> Tables<'r, 'a> {
    /// Takes a record if it belongs to a table.
    pub fn take(&mut self, record: &'r Biff<'a>) -> bool {
        if record.kind == kind::SX_VIEW {
            self.0.push(vec![record]);
            return true;
        }
        let Some(table) = self.0.last_mut() else {
            return false;
        };
        let belongs = match record.kind {
            kind::SXVD
            | kind::SXVI
            | kind::SXVD_EX
            | kind::SX_IVD
            | kind::SXPI
            | kind::SXDI
            | kind::SXLI
            | kind::SX_EX
            | kind::SX_SELECT
            | kind::SX_RULE
            | kind::SX_FILT
            | kind::SX_ITM
            | kind::SX_FORMAT
            | kind::SX_DXF
            | kind::SX_VIEW_EX9
            | kind::SX_ADDL => true,
            // Query tables have these too.
            kind::QSI_SX_TAG => record.data.get(4) == Some(&1),
            _ => false,
        };
        if belongs {
            table.push(record);
        }
        belongs
    }

    /// Makes the parts of the tables.
    pub fn write(self, context: &mut Context<'_>) {
        for records in self.0 {
            if write_table(&records, context).is_err() {
                context.report.leave_out(PIVOT_TABLES);
            }
        }
    }
}

/// Yes or no answers that stand one after the other, from the lowest bit.
struct Bits<const SIZE: usize>([u8; SIZE]);

impl<const SIZE: usize> Default for Bits<SIZE> {
    fn default() -> Self {
        Self([0; SIZE])
    }
}

impl<const SIZE: usize> Bits<SIZE> {
    fn set(&mut self, bit: usize, is_set: bool) {
        let mask = 1 << (bit % 8);
        if is_set {
            self.0[bit / 8] |= mask;
        } else {
            self.0[bit / 8] &= !mask;
        }
    }

    /// Copies some answers. Each pair says which bit of `flags` answers which one.
    fn copy(&mut self, flags: u32, pairs: &[(u8, usize)]) {
        for (from, to) in pairs {
            self.set(*to, flags >> from & 1 != 0);
        }
    }
}

/// A text whose length stands somewhere before it, and that can be missing.
fn text_of(values: &mut Pieces<'_>, count: u16) -> OmResult<Option<String>> {
    let count = Some(usize::from(count)).filter(|count| *count != usize::from(u16::MAX));
    count.map(|count| values.text_of(count)).transpose()
}

struct Item {
    kind: u8,
    flags: u16,
    place: i16,
    name: Option<String>,
}

#[derive(Default)]
struct Field {
    axes: u8,
    /// The functions of subtotals, and answers that came with later versions.
    marks: Bits<3>,
    name: Option<String>,
    items: Vec<Item>,
    flags: Bits<4>,
    shown_items: i32,
    rank: i16,
    format: u16,
    subtotal: Option<String>,
    scope: Option<Area>,
}

impl Field {
    fn read(cursor: &mut Cursor<'_, '_>) -> OmResult<Self> {
        let mut values = cursor.expect(kind::SXVD)?;
        let axes = values.u16()?.to_le_bytes()[0] & 0x0F;
        values.skip(2)?;
        let [low, high] = (values.u16()? & 0x0FFF).to_le_bytes();
        let count = values.u16()?;
        let length = values.u16()?;
        let mut field = Self {
            axes,
            marks: Bits([low, high, 0]),
            name: text_of(&mut values, length)?,
            shown_items: 10,
            rank: -1,
            ..Self::default()
        };
        for _ in 0..count {
            let mut values = cursor.expect(kind::SXVI)?;
            let kind = values.u16()?;
            let flags = values.u16()?;
            let place = values.u16()?.cast_signed();
            let length = values.u16()?;
            field.items.push(Item {
                kind: u8::try_from(kind).map_err(|_| damaged("an item has no kind"))?,
                flags: flags & 3 | (flags >> 3 & 3) << 2,
                place,
                name: text_of(&mut values, length)?,
            });
        }
        // Where items can go, what they are sorted by, and how many are shown.
        field.flags.0 = [0b0001_1111, 0, 0, 0];
        if cursor.peek() == Some(kind::SXVD_EX) {
            let mut values = cursor.expect(kind::SXVD_EX)?;
            let flags = values.u32()?;
            field.flags.copy(
                flags,
                &[
                    (0, 5),
                    (1, 0),
                    (2, 1),
                    (3, 2),
                    (4, 3),
                    (7, 9),
                    (9, 12),
                    (11, 14),
                    (12, 15),
                    (14, 11),
                    (15, 16),
                    (21, 6),
                    (22, 7),
                    (23, 8),
                ],
            );
            // These two mean the opposite.
            field.flags.copy(!flags, &[(5, 4), (10, 13)]);
            field.shown_items = i32::from(flags.to_le_bytes()[3]);
            let sort = values.u16()?;
            field.rank = values.u16()?.cast_signed();
            field.format = values.u16()?;
            if flags >> 9 & 1 != 0 && sort.cast_signed() >= 0 {
                field.scope = Some(Area::of_data(sort));
            }
            if !values.is_empty() {
                let length = values.u16()?;
                values.skip(8)?;
                field.subtotal = text_of(&mut values, length)?;
            }
        }
        Ok(field)
    }

    fn write(&mut self, out: &mut Records) {
        self.marks.set(21, self.name.is_some());
        self.marks.set(22, self.subtotal.is_some());
        let data = Bytes::default().u8(self.axes).bytes(&self.marks.0);
        let data = data.u32(self.format).bytes(&self.flags.0);
        let data = data.i32(self.shown_items).i32(self.rank.into());
        let texts = [&self.name, &self.subtotal].into_iter().flatten();
        let data = texts.fold(data, |data, text| data.text(text));
        out.add(new::BEGIN_SXVD, &data);
        if !self.items.is_empty() {
            let count = Bytes::default().count(self.items.len());
            out.add(new::BEGIN_SXVIS, &count);
            for item in &self.items {
                let flags = item.flags | u16::from(item.name.is_some()) << 4;
                let data = Bytes::default().u8(item.kind).u16(flags);
                let data = data.i32(item.place.into());
                let name = item.name.iter();
                let data = name.fold(data, |data, name| data.text(name));
                out.add(new::BEGIN_SXVI, &data).mark(new::END_SXVI);
            }
            out.mark(new::END_SXVIS);
        }
        if let Some(scope) = &self.scope {
            out.mark(new::BEGIN_AUTO_SORT_SCOPE);
            out.append(scope.records());
            out.mark(new::END_AUTO_SORT_SCOPE);
        }
        out.mark(new::END_SXVD);
    }
}

/// The start of a table (`SxView`).
struct View {
    range: Range,
    /// The first row with captions, and the first row and the first column with values.
    first: [u16; 3],
    cache: u16,
    data_axis: u8,
    data_position: i16,
    /// How many fields the table, its rows, its columns, and its pages have.
    fields: [u16; 4],
    flags: u16,
    auto_format: u16,
    name: String,
    data_caption: Option<String>,
}

impl View {
    fn read(mut values: Pieces<'_>) -> OmResult<Self> {
        let range = range(&mut values)?;
        let first = [values.u16()?, values.u16()?, values.u16()?];
        let cache = values.u16()?;
        values.skip(2)?;
        let data_axis = values.u16()?.to_le_bytes()[0];
        let data_position = values.u16()?.cast_signed();
        let fields = [values.u16()?, values.u16()?, values.u16()?, values.u16()?];
        values.skip(6)?;
        let (flags, auto_format) = (values.u16()?, values.u16()?);
        let lengths = (values.u16()?, values.u16()?);
        let name = text_of(&mut values, lengths.0)?.unwrap_or_default();
        Ok(Self {
            range,
            first,
            cache,
            data_axis,
            data_position,
            fields,
            flags,
            auto_format,
            name,
            data_caption: text_of(&mut values, lengths.1)?,
        })
    }
}

/// What the table says about itself after its fields and lines (`SXEx`, `SXViewEx9`, `SXAddl`).
struct Additions {
    marks: Bits<11>,
    wrap: u8,
    /// How many rows and columns its pages take.
    pages: [u16; 2],
    /// For errors, for what is missing, a tag, and the styles of its pages, of the table, and of
    /// the cells that it leaves.
    texts: [Option<String>; 6],
    total_caption: Option<String>,
    captions: [Option<String>; 2],
    /// The versions that made it, that refreshed it last, and that are able to refresh it.
    versions: [u8; 3],
    auto_format: Option<u16>,
    /// What the style of the table shows, and its name.
    style: (u16, Option<String>),
}

impl Additions {
    fn new(view: &View) -> Self {
        let mut marks = Bits::default();
        let flags = u32::from(view.flags);
        let pairs = [
            (0, 37),
            (1, 38),
            (3, 32),
            (4, 48),
            (5, 49),
            (6, 50),
            (7, 51),
            (8, 52),
            (9, 53),
        ];
        marks.copy(flags, &pairs);
        Self {
            marks,
            wrap: 0,
            pages: [0; 2],
            texts: Default::default(),
            total_caption: None,
            captions: [None, None],
            versions: [0; 3],
            auto_format: None,
            // Captions, and the last column.
            style: (0x33, None),
        }
    }

    /// Reads `SXEx`, and gives how many formats and selections follow it.
    fn read(&mut self, mut values: Pieces<'_>) -> OmResult<(u16, u16)> {
        let formats = values.u16()?;
        let mut lengths = [values.u16()?, values.u16()?, values.u16()?, 0, 0, 0];
        let selections = values.u16()?;
        self.pages = [values.u16()?, values.u16()?];
        let flags = values.u32()?;
        for length in &mut lengths[3..] {
            *length = values.u16()?;
        }
        for (text, length) in self.texts.iter_mut().zip(lengths) {
            *text = text_of(&mut values, length)?;
        }
        self.wrap = (flags >> 1).to_le_bytes()[0];
        let pairs = [
            (0, 35),
            (16, 28),
            (17, 29),
            (18, 30),
            (19, 31),
            (20, 42),
            (21, 33),
            (22, 34),
            (23, 36),
        ];
        self.marks.copy(flags, &pairs);
        Ok((formats, selections))
    }

    /// Reads what a later version said about the table.
    fn read_added(&mut self, kind: u8, mut values: Pieces<'_>) -> OmResult<()> {
        match kind {
            0x02 => {
                self.versions[0] = values.u8()?;
                let flags = u32::from(values.u16()?);
                let pairs = [
                    (0, 0),
                    (1, 1),
                    (2, 2),
                    (3, 3),
                    (4, 4),
                    (5, 5),
                    (6, 6),
                    (7, 7),
                    (8, 8),
                ];
                self.marks.copy(flags, &pairs);
            }
            0x19 => {
                let flags = values.u32()?;
                let pairs = [
                    (0, 56),
                    (1, 57),
                    (2, 58),
                    (3, 59),
                    (4, 60),
                    (5, 61),
                    (6, 64),
                    (7, 65),
                    (8, 68),
                    (10, 70),
                    (20, 12),
                    (21, 13),
                    (22, 14),
                    (23, 15),
                    (24, 16),
                    (25, 17),
                    (26, 18),
                    (27, 19),
                    (28, 20),
                    (29, 21),
                    (30, 22),
                    (31, 23),
                ];
                self.marks.copy(flags, &pairs);
            }
            0x1E => {
                values.skip(6)?;
                let flags = values.u16()?;
                let name = values.wide_text()?;
                self.style = (flags, Some(name).filter(|name| !name.is_empty()));
            }
            0x21 => self.captions[1] = Some(added_text(&mut values)?),
            0x22 => self.captions[0] = Some(added_text(&mut values)?),
            _ => {}
        }
        Ok(())
    }

    /// Adds the start of the table.
    fn write(&mut self, out: &mut Records, view: &View) {
        let [error, missing, tag, page_style, table_style, vacated_style] = &self.texts;
        let marks = &mut self.marks;
        marks.set(43, view.data_caption.is_some());
        marks.set(44, self.total_caption.is_some());
        marks.set(45, page_style.is_some());
        marks.set(46, table_style.is_some());
        marks.set(47, vacated_style.is_some());
        marks.set(54, tag.is_some());
        marks.set(62, error.is_none());
        marks.set(63, missing.is_none());
        let [column_caption, row_caption] = &self.captions;
        marks.set(66, row_caption.is_some());
        marks.set(67, column_caption.is_some());
        let [created, updated, minimum] = self.versions;
        let data = Bytes::default().u8(created).bytes(&marks.0);
        let data = data.u8(view.data_axis).u8(self.wrap);
        let data = data.u8(updated).u8(minimum);
        let data = data.i32(view.data_position.into());
        let auto_format = self.auto_format.unwrap_or(view.auto_format);
        let data = data.u16(auto_format).u16(0).u32(0_u32);
        let data = data.u32(u32::from(view.cache) + 1).text(&view.name);
        let texts = [
            &view.data_caption,
            &self.total_caption,
            error,
            missing,
            page_style,
            table_style,
            vacated_style,
            tag,
            column_caption,
            row_caption,
        ];
        let texts = texts.into_iter().flatten();
        let data = texts.fold(data, |data, text| data.text(text));
        out.add(new::BEGIN_SX_VIEW, &data);
        let [captions, values, column] = view.first.map(u32::from);
        let data = Bytes::default().range(view.range);
        let data = data.u32(captions).u32(values).u32(column);
        let data = data.u32(self.pages[0]).u32(self.pages[1]);
        out.add(new::BEGIN_SX_LOCATION, &data);
        out.mark(new::END_SX_LOCATION);
    }
}

/// Adds which fields an axis has. `kinds` are the records before and after them.
fn write_axis(out: &mut Records, fields: &[i16], kinds: [u16; 2]) {
    if !fields.is_empty() {
        let data = Bytes::default().count(fields.len());
        let fields = fields.iter().map(|field| i32::from(*field));
        out.add(kinds[0], &fields.fold(data, Bytes::i32))
            .mark(kinds[1]);
    }
}

/// Adds the rows or the columns of the table. Each has as many items as its axis has fields.
fn write_lines(
    out: &mut Records,
    mut values: Pieces<'_>,
    fields: u16,
    kinds: [u16; 2],
) -> OmResult<()> {
    let mut lines = Records::default();
    let mut count = 0_u32;
    while !values.is_empty() {
        let repeated = values.u16()?;
        let old = values.u16()? & 0x7FFF;
        let shown = values.u16()?;
        let data_item = values.u16()? >> 1 & 0xFF;
        let line = LINES.get(usize::from(old));
        let line = *line.ok_or_else(|| damaged("a line of a pivot table has no kind"))?;
        let mut items = Vec::new();
        for _ in 0..fields {
            items.push(all_items(values.u16()?));
        }
        if matches!(line, GRAND_TOTAL | BLANK) {
            items.fill(0);
        }
        let first = usize::from(repeated);
        let mut own = items
            .get(first..shown.into())
            .map(|own| own.to_vec())
            .unwrap_or_default();
        if line == GRAND_TOTAL && own.is_empty() {
            own.push(0);
        }
        let data = Bytes::default().u16(repeated).u16(line);
        let data = data.count(own.len()).u32(data_item);
        lines.add(new::BEGIN_SXLI, &data);
        if !own.is_empty() {
            let data = own.into_iter().fold(Bytes::default(), Bytes::u32);
            lines.add(new::BEGIN_ISXVIS, &data).mark(new::END_ISXVIS);
        }
        lines.mark(new::END_SXLI);
        count += 1;
    }
    if count > 0 {
        out.add(kinds[0], &Bytes::default().u32(count));
        out.append(lines).mark(kinds[1]);
    }
    Ok(())
}

fn write_data_item(out: &mut Records, mut values: Pieces<'_>) -> OmResult<()> {
    let field = values.u16()?;
    let function = values.u16()?;
    let shown_as = values.u16()?;
    let base = values.u16()?.cast_signed();
    let base_item = values.u16()?;
    let format = values.u16()?;
    let length = values.u16()?;
    let name = text_of(&mut values, length)?;
    let data = Bytes::default().u32(field).u32(function).u32(shown_as);
    let data = data.i32(base.into()).u32(all_items(base_item)).u32(format);
    let data = data.u8(name.is_some().into());
    let data = name.iter().fold(data, |data, name| data.text(name));
    out.add(new::BEGIN_SXDI, &data).mark(new::END_SXDI);
    Ok(())
}

/// Goes through what later versions said about the fields and about the table.
fn read_added(
    records: &[&Biff<'_>],
    names: &[String],
    fields: &mut [Field],
    additions: &mut Additions,
    context: &mut Context<'_>,
) -> OmResult<()> {
    let mut current = None;
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        let (class, kind, mut values) = addition(record)?;
        match (class, kind) {
            (0, kind) => additions.read_added(kind, values)?,
            (1 | 0x17, 0x00) => {
                let name = added_text(&mut values)?;
                current = names.iter().position(|known| *known == name);
            }
            (0x12, 0x00) => {
                let is_end = |record: &&Biff<'_>| {
                    addition(record).is_ok_and(|(class, kind, _)| (class, kind) == (0x12, 0xFF))
                };
                let rest = &records[position..];
                let count = rest.iter().position(is_end);
                let count = count.ok_or_else(|| damaged("the end of a sort is missing"))?;
                if let Some(field) = current.and_then(|field| fields.get_mut(field)) {
                    field.scope = Some(Area::read_added(&rest[..count])?);
                }
                position += count + 1;
            }
            (0x1C, 0x00) => context.report.leave_out("filters of pivot tables"),
            (0x1A, 0x00) => {
                let what = "which part of a pivot table a conditional format is for";
                context.report.leave_out(what);
            }
            _ => {
                let Some(field) = current.and_then(|field| fields.get_mut(field)) else {
                    continue;
                };
                match (class, kind) {
                    (1, 0x02) => field.marks.set(17, values.u8()? & 1 != 0),
                    (0x17, 0x19) => {
                        let flags = u32::from(values.u8()?);
                        // Only data of a server have hidden levels and other captions.
                        field.marks.copy(flags, &[(3, 20)]);
                        field.flags.copy(flags, &[(4, 20), (5, 18)]);
                    }
                    (0x17, 0x37) => field.shown_items = values.u32()?.cast_signed(),
                    _ => {}
                }
            }
        }
    }
    Ok(())
}

fn write_table(records: &[&Biff<'_>], context: &mut Context<'_>) -> OmResult<()> {
    let mut cursor = Cursor::new(records);
    let view = View::read(cursor.expect(kind::SX_VIEW)?)?;
    let cache = context.caches.list.get(usize::from(view.cache));
    let Some(Some(cache)) = cache else {
        return Err(damaged("the data of a pivot table are unknown"));
    };
    let (cache_part, names) = (cache.part, cache.names.clone());
    let [field_count, row_count, column_count, page_count] = view.fields;
    let fields = (0..field_count).map(|_| Field::read(&mut cursor));
    let mut fields = fields.collect::<OmResult<Vec<_>>>()?;

    let mut axes = [Vec::new(), Vec::new()];
    for (axis, count) in axes.iter_mut().zip([row_count, column_count]) {
        if count > 0 {
            let mut values = cursor.expect(kind::SX_IVD)?;
            for _ in 0..count {
                axis.push(values.u16()?.cast_signed());
            }
        }
    }
    let mut pages = Records::default();
    if page_count > 0 {
        let mut values = cursor.expect(kind::SXPI)?;
        let count = Bytes::default().u32(page_count);
        pages.add(new::BEGIN_SXPIS, &count);
        for _ in 0..page_count {
            let field = values.u16()?.cast_signed();
            let item = all_items(values.u16()?);
            values.skip(2)?;
            let data = Bytes::default().i32(field.into()).u32(item);
            pages.add(new::BEGIN_SXPI, &data.u32(0_u32).u8(0));
            pages.mark(new::END_SXPI);
        }
        pages.mark(new::END_SXPIS);
    }
    let mut data_items = Records::default();
    let mut data_count = 0_u32;
    while cursor.peek() == Some(kind::SXDI) {
        write_data_item(&mut data_items, cursor.expect(kind::SXDI)?)?;
        data_count += 1;
    }
    let mut lines = [Records::default(), Records::default()];
    let kinds = [
        [new::BEGIN_SXLI_RWS, new::END_SXLI_RWS],
        [new::BEGIN_SXLI_COLS, new::END_SXLI_COLS],
    ];
    for ((lines, count), kinds) in lines.iter_mut().zip([row_count, column_count]).zip(kinds) {
        if cursor.peek() == Some(kind::SXLI) {
            write_lines(lines, cursor.expect(kind::SXLI)?, count, kinds)?;
        }
    }

    let mut additions = Additions::new(&view);
    let (format_count, selection_count) = additions.read(cursor.expect(kind::SX_EX)?)?;
    for _ in 0..selection_count {
        cursor.expect(kind::SX_SELECT)?;
        Area::read(&mut cursor)?;
    }
    let mut formats = Records::default();
    if format_count > 0 {
        let count = Bytes::default().u32(format_count);
        formats.add(new::BEGIN_SX_FORMATS, &count);
        for _ in 0..format_count {
            let mut values = cursor.expect(kind::SX_FORMAT)?;
            let (is_set, size) = (values.u16()? & 0x0F, values.u16()?);
            let area = Area::read(&mut cursor)?;
            let mut difference = None;
            if size > 0 && cursor.peek() == Some(kind::SX_DXF) {
                let mut values = cursor.expect(kind::SX_DXF)?;
                let size = Some(values.rest().len());
                difference = context.styles.read_difference(&mut values, size)?;
            }
            let data = Bytes::default().u16(is_set);
            let data = data.u32(difference.unwrap_or(u32::MAX));
            formats.add(new::BEGIN_SX_FORMAT, &data);
            formats.append(area.records()).mark(new::END_SX_FORMAT);
        }
        formats.mark(new::END_SX_FORMATS);
    }

    let mut added = Vec::new();
    while let Some(record) = cursor.next() {
        let mut values = record.pieces();
        match record.kind {
            kind::QSI_SX_TAG => {
                values.skip(12)?;
                additions.versions[1] = values.u8()?;
                additions.versions[2] = values.u8()?;
            }
            kind::SX_VIEW_EX9 => {
                values.skip(8)?;
                let flags = values.u32()?;
                additions.marks.copy(flags, &[(1, 39), (5, 41)]);
                additions.auto_format = Some(values.u16()?);
                let caption = values.text()?;
                additions.total_caption = Some(caption).filter(|text| !text.is_empty());
            }
            kind::SX_ADDL => added.push(record),
            _ => {}
        }
    }
    read_added(&added, &names, &mut fields, &mut additions, context)?;

    let mut out = Records::default();
    additions.write(&mut out, &view);
    out.add(new::BEGIN_SXVDS, &Bytes::default().u32(field_count));
    for field in &mut fields {
        field.write(&mut out);
    }
    out.mark(new::END_SXVDS);
    let [rows, columns] = axes;
    let [row_lines, column_lines] = lines;
    write_axis(&mut out, &rows, [new::BEGIN_ISXVD_RWS, new::END_ISXVD_RWS]);
    out.append(row_lines);
    write_axis(
        &mut out,
        &columns,
        [new::BEGIN_ISXVD_COLS, new::END_ISXVD_COLS],
    );
    out.append(column_lines).append(pages);
    if data_count > 0 {
        out.add(new::BEGIN_SXDIS, &Bytes::default().u32(data_count));
        out.append(data_items).mark(new::END_SXDIS);
    }
    out.append(formats);
    let (flags, name) = additions.style;
    let data = Bytes::default().u16(flags);
    out.add(
        new::TABLE_STYLE_CLIENT,
        &data.optional_text(name.as_deref()),
    );
    out.mark(new::END_SX_VIEW);

    let caches = &mut *context.caches;
    caches.tables += 1;
    let part = context.package.add(
        format!("xl/pivotTables/pivotTable{}.bin", caches.tables),
        "application/vnd.ms-excel.pivotTable",
        out.into_bytes(),
    );
    context
        .package
        .relate(part, "pivotCacheDefinition", cache_part);
    context.package.relate(context.part, "pivotTable", part);
    Ok(())
}
