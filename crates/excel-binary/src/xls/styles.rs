//! Formats of cells, named styles, and the theme.
//!
//! The old format has one list with the formats of styles and those of cells, and each of them
//! says itself how its lines and its fill look. The new one has a list for each of these.
//! Versions since 2007 add what colors of a theme a format has, in records of their own.

use super::build::{Bytes, Records};
use super::colors::{FIXED_COLORS, Rgb, numbered};
use super::differences::built_in_code;
use super::stream::{Biff, Pieces};
use super::{Report, kind};
use crate::records::Values;
use crate::xlsb::kind as new;
use office_common::OmResult;
use std::collections::BTreeMap;

/// A color in the eight bytes that both formats have for colors since 2007.
pub(super) type Color = [u8; 8];

pub(super) const AUTOMATIC: Color = [1, 0, 0, 0, 0, 0, 0, 0xFF];

/// The color with a number of the palette, or the one that the system has for texts.
pub(super) fn indexed(index: u16) -> Color {
    match u8::try_from(index) {
        Ok(index) => [3, index, 0, 0, 0, 0, 0, 0xFF],
        Err(_) => AUTOMATIC,
    }
}

/// A color with its kind and its tint in two bytes each (`FullColorExt`, `CFColor`).
pub(super) fn full_color(kind: u16, tint: i16, value: [u8; 4]) -> Color {
    let [low, high] = tint.to_le_bytes();
    let index = value[0];
    match kind {
        1 => [3, index, low, high, 0, 0, 0, 0xFF],
        2 => [5, 0, low, high, value[0], value[1], value[2], 0xFF],
        3 => [7, index, low, high, 0, 0, 0, 0xFF],
        _ => AUTOMATIC,
    }
}

/// A color of a rule or a tab (`CFColor`), if it is one.
pub(super) fn rule_color(values: &mut Pieces<'_>) -> OmResult<Option<Color>> {
    let (kind, value) = (values.u32()?, values.u32()?.to_le_bytes());
    let tint = shade(values.f64()?);
    let kind = u16::try_from(kind).unwrap_or(u16::MAX);
    Ok((kind < 4).then(|| full_color(kind, tint, value)))
}

/// What `XFExt` adds to a format.
#[derive(Default)]
pub(super) struct Additions {
    /// By the number of the property.
    pub colors: BTreeMap<u16, Color>,
    /// From the type of the gradient to its last stop.
    pub gradient: Option<Bytes>,
    pub scheme: Option<u8>,
    pub indent: Option<u8>,
}

/// A format of a cell or of a style.
struct Format {
    is_style: bool,
    parent: usize,
    number: u16,
    font: u16,
    rotation: u8,
    indent: u8,
    flags: u32,
    /// Top, bottom, left, right, and the diagonals: the kind of the line, and its color.
    lines: [(u8, Color); 5],
    diagonals: u8,
    pattern: u32,
    colors: [Color; 2],
    gradient: Option<Bytes>,
}

/// The parts of a font around those that a theme can change.
#[derive(Clone, PartialEq, Eq, PartialOrd, Ord)]
struct Font {
    start: Vec<u8>,
    color: Color,
    scheme: u8,
    name: String,
}

/// How a font looks where only its values are of use.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct FontLook {
    pub name: String,
    /// In 1/20 of a point.
    pub height: u16,
    pub is_bold: bool,
    pub is_italic: bool,
    pub is_struck: bool,
    /// Raised is one, and lowered is two.
    pub script: u16,
    pub underline: u8,
    pub color: Rgb,
    pub is_east_asian: bool,
}

struct NamedStyle {
    format: usize,
    /// The number and the level of a style that Excel has itself.
    built_in: Option<(u8, u8)>,
    name: String,
    /// Whether it is hidden, and whether it was changed.
    is_hidden: bool,
    is_changed: bool,
}

#[derive(Default)]
pub(super) struct Styles {
    fonts: Vec<Font>,
    /// How many fonts the workbook had itself.
    font_count: usize,
    /// Where the font was that is the first now. The two changed places.
    usual_font: u16,
    number_formats: BTreeMap<u16, String>,
    formats: Vec<Format>,
    /// The number of a cell format in the new list.
    cell_formats: BTreeMap<usize, u32>,
    /// The formats of cells, in the order of the new list.
    order: Vec<usize>,
    named: Vec<NamedStyle>,
    /// Formats of rules and table styles.
    differences: Vec<Bytes>,
    table_styles: Records,
    palette: Vec<Rgb>,
    theme: Option<Vec<u8>>,
    needs_theme: bool,
}

/// What can only be used once all formats are there.
#[derive(Default)]
struct Later<'a, 'b> {
    additions: Vec<(usize, Additions)>,
    /// Whether the additions belong to the formats, by the number and the checksum of these.
    fits: bool,
    count: u16,
    checksum: u32,
    table_styles: Vec<&'b Biff<'a>>,
}

/// A text of two bytes for each character without its length.
fn wide(values: &mut Pieces<'_>, count: u16) -> OmResult<Option<String>> {
    let text = values.characters(usize::from(count), true)?;
    Ok((!text.is_empty()).then_some(text))
}

impl Styles {
    pub fn read(records: &[Biff<'_>], report: &mut Report) -> OmResult<Self> {
        let mut styles = Self::default();
        let mut later = Later::default();
        for record in records {
            if styles.read_record(record, &mut later, report).is_err() {
                report.leave_out("a font, a format, or a style that is damaged");
                // Other records count these, so each keeps its place.
                match record.kind {
                    kind::FONT => styles.fonts.push(Font::usual()),
                    kind::XF => styles.formats.push(Format::plain()),
                    _ => {}
                }
            }
        }
        styles.font_count = styles.fonts.len();
        for position in 0..styles.formats.len() {
            styles.formats[position].font = styles.font(styles.formats[position].font);
        }
        // An application that does not know the additions can have changed the formats since.
        if later.fits {
            for (format, additions) in later.additions {
                styles.add_to(format, additions);
            }
        }
        if !later.table_styles.is_empty() && styles.read_table_styles(&later.table_styles).is_err()
        {
            styles.table_styles = Records::default();
            report.leave_out("the styles of tables");
        }
        styles.complete();
        Ok(styles)
    }

    fn read_record<'a, 'b>(
        &mut self,
        record: &'b Biff<'a>,
        later: &mut Later<'a, 'b>,
        report: &mut Report,
    ) -> OmResult<()> {
        let mut values = record.pieces();
        match record.kind {
            kind::FONT => self.fonts.push(Font::read(values)?),
            kind::FORMAT => {
                let id = values.u16()?;
                let code = values.text()?;
                // The other ones are the same everywhere.
                if !matches!(id, 0..=4 | 9..=22 | 45..=49) {
                    self.number_formats.insert(id, code);
                }
            }
            kind::XF => {
                later.checksum = checksum_with(later.checksum, &record.data);
                later.count = later.count.wrapping_add(1);
                self.formats.push(Format::read(record.values())?);
            }
            kind::XF_CRC => {
                values.skip(14)?;
                later.fits = (values.u16()?, values.u32()?) == (later.count, later.checksum);
            }
            kind::XF_EXT => {
                values.skip(14)?;
                let format = usize::from(values.u16()?);
                values.skip(2)?;
                later.additions.push((format, Additions::read(values)?));
            }
            kind::STYLE => self.named.push(NamedStyle::read(values)?),
            kind::STYLE_EXT => {
                values.skip(12)?;
                let (flags, _) = (values.u8()?, values.u8()?);
                let built_in = (values.u8()?, values.u8()?);
                let name = values.wide_text()?;
                if let Some(style) = self.named.last_mut() {
                    style.is_hidden = flags & 2 != 0;
                    style.is_changed = flags & 4 != 0;
                    if flags & 1 != 0 {
                        style.built_in = Some(built_in);
                        style.name = name;
                    }
                }
            }
            kind::DXF => {
                values.skip(12)?;
                self.differences.push(Bytes(values.rest().to_vec()));
            }
            kind::TABLE_STYLES | kind::TABLE_STYLE | kind::TABLE_STYLE_ELEMENT => {
                later.table_styles.push(record);
            }
            kind::PALETTE => {
                let count = values.u16()?;
                for _ in 0..count.min(56) {
                    let color = values.take(4)?;
                    self.palette.push([color[0], color[1], color[2]]);
                }
            }
            kind::THEME => {
                values.skip(12)?;
                let version = values.u32()?;
                self.theme = theme_in(values.rest());
                // Only the usual theme has a version, and it is not brought along.
                self.needs_theme = true;
                if version == 0 && self.theme.is_none() {
                    report.leave_out("a theme that cannot be read");
                }
            }
            _ => {}
        }
        Ok(())
    }

    /// Makes sure that there is what every workbook needs.
    fn complete(&mut self) {
        // Some programs write styles without a name, which nobody can choose.
        self.named.retain(|style| !style.name.is_empty());
        if self.fonts.is_empty() {
            self.fonts.push(Font::usual());
            self.font_count = 1;
        }
        if !self.formats.iter().any(|format| format.is_style) {
            let format = Format::plain();
            self.formats.push(Format {
                is_style: true,
                ..format
            });
        }
        let first = self.formats.iter().position(|format| format.is_style);
        let first = first.expect("one was added");
        for format in 0..self.formats.len() {
            let parent = self.formats[format].parent;
            if !self.formats.get(parent).is_some_and(|other| other.is_style) {
                self.formats[format].parent = first;
            }
        }
        // The width of columns is measured with the first font.
        self.usual_font = self.formats[first].font;
        self.fonts.swap(0, usize::from(self.usual_font));
        for format in 0..self.formats.len() {
            self.formats[format].font = self.moved_font(self.formats[format].font);
        }
        // Cells have this format unless they say otherwise.
        self.cell_format(15);
        for format in 0..self.formats.len() {
            if !self.formats[format].is_style {
                self.cell_format(u16::try_from(format).unwrap_or(u16::MAX));
            }
        }
        if self.named.is_empty() {
            self.named.push(NamedStyle {
                format: first,
                built_in: Some((0, 0xFF)),
                name: "Normal".to_string(),
                is_hidden: false,
                is_changed: false,
            });
        }
    }

    /// The number in the new list of a format that a cell, a row, or a column has.
    pub fn cell_format(&mut self, format: u16) -> u32 {
        let format = usize::from(format);
        if let Some(number) = self.cell_formats.get(&format) {
            return *number;
        }
        let position = match self.formats.get(format) {
            Some(known) if !known.is_style => format,
            // Cells can have the format of a style itself.
            Some(style) => {
                let copy = Format {
                    is_style: false,
                    parent: format,
                    gradient: style.gradient.clone(),
                    flags: style.flags & 0xFFFF,
                    ..*style
                };
                self.formats.push(copy);
                self.formats.len() - 1
            }
            None if format == 15 => {
                let parent = self.formats.iter().position(|format| format.is_style);
                self.formats.push(Format {
                    parent: parent.expect("there is a style"),
                    ..Format::plain()
                });
                self.formats.len() - 1
            }
            None => return 0,
        };
        let number = u32::try_from(self.order.len()).unwrap_or(0);
        self.order.push(position);
        self.cell_formats.insert(format, number);
        self.cell_formats.insert(position, number);
        number
    }

    /// The position of a font. The old format has no font with the number 4.
    pub fn font(&self, number: u16) -> u16 {
        let position = if number > 4 { number - 1 } else { number };
        if usize::from(position) < self.font_count {
            self.moved_font(position)
        } else {
            0
        }
    }

    fn moved_font(&self, position: u16) -> u16 {
        match position {
            0 => self.usual_font,
            position if position == self.usual_font => 0,
            position => position,
        }
    }

    /// How a font looks, by its number in the old workbook.
    pub fn look(&self, number: u16) -> FontLook {
        let font = self.fonts.get(usize::from(self.font(number)));
        font.map_or_else(
            || Font::usual().look(&self.palette),
            |font| font.look(&self.palette),
        )
    }

    /// How a font looks that has its number in the workbook, or behind those in a chart. The old
    /// format has no font with the number 4.
    pub fn look_in_chart(&self, number: u16, own: &[FontLook]) -> FontLook {
        let position = usize::from(if number > 4 { number - 1 } else { number });
        let own = position
            .checked_sub(self.font_count)
            .and_then(|place| own.get(place));
        own.cloned().unwrap_or_else(|| self.look(number))
    }

    /// Reads a font that belongs to a chart.
    pub fn read_font(&self, values: Pieces<'_>) -> OmResult<FontLook> {
        Ok(Font::read(values)?.look(&self.palette))
    }

    /// The code of a number format.
    pub fn number_format(&self, id: u16) -> Option<&str> {
        let own = self.number_formats.get(&id).map(String::as_str);
        own.or_else(|| built_in_code(u8::try_from(id).ok()?))
    }

    /// The colors from the number 8 on, if the workbook has its own.
    pub fn palette(&self) -> &[Rgb] {
        &self.palette
    }

    /// Adds a format for rules and gives its number.
    pub fn add_difference(&mut self, difference: Bytes) -> u32 {
        let known = self
            .differences
            .iter()
            .position(|known| *known == difference);
        let position = known.unwrap_or_else(|| {
            self.differences.push(difference);
            self.differences.len() - 1
        });
        u32::try_from(position).unwrap_or(u32::MAX)
    }

    /// Remembers that something looks as the theme says.
    pub fn need_theme(&mut self) {
        self.needs_theme = true;
    }

    /// Remembers that something has a color, which can be one of the theme.
    pub fn uses(&mut self, color: Color) {
        self.needs_theme |= color[0] >> 1 == 3;
    }

    /// The theme, if the workbook has one or needs one.
    pub fn theme(&mut self) -> Option<Vec<u8>> {
        let theme = self.theme.take();
        theme.or_else(|| self.needs_theme.then(usual_theme))
    }

    fn add_to(&mut self, format: usize, additions: Additions) {
        for color in additions.colors.values() {
            self.uses(*color);
        }
        let Some(format) = self.formats.get_mut(format) else {
            return;
        };
        let mut font_color = None;
        for (property, color) in additions.colors {
            match property {
                0x04 => format.colors[0] = color,
                0x05 => format.colors[1] = color,
                0x07..=0x0B => format.lines[usize::from(property) - 7].1 = color,
                _ => font_color = Some(color),
            }
        }
        if let Some(gradient) = additions.gradient {
            format.gradient = Some(gradient);
            // Its colors are not looked at one by one.
            self.needs_theme = true;
        }
        if let Some(indent) = additions.indent {
            format.indent = indent;
        }
        if font_color.is_none() && additions.scheme.is_none() {
            return;
        }
        let Some(font) = self.fonts.get(usize::from(format.font)) else {
            return;
        };
        let mut font = font.clone();
        font.color = font_color.unwrap_or(font.color);
        font.scheme = additions.scheme.unwrap_or(font.scheme);
        let known = self.fonts.iter().position(|known| *known == font);
        let position = known.unwrap_or_else(|| {
            self.fonts.push(font);
            self.fonts.len() - 1
        });
        format.font = u16::try_from(position).unwrap_or(0);
    }

    fn read_table_styles(&mut self, records: &[&Biff<'_>]) -> OmResult<()> {
        let count = records
            .iter()
            .filter(|record| record.kind == kind::TABLE_STYLE);
        let count = count.count();
        let mut is_open = false;
        let mut has_begun = false;
        for record in records {
            let mut values = record.pieces();
            values.skip(12)?;
            match record.kind {
                kind::TABLE_STYLES if !has_begun => {
                    has_begun = true;
                    values.skip(4)?;
                    let (tables, pivots) = (values.u16()?, values.u16()?);
                    let tables = wide(&mut values, tables)?;
                    let pivots = wide(&mut values, pivots)?;
                    let data = Bytes::default().count(count);
                    let data = data.optional_text(tables.as_deref());
                    let data = data.optional_text(pivots.as_deref());
                    self.table_styles.add(new::BEGIN_TABLE_STYLES, &data);
                }
                kind::TABLE_STYLE if has_begun => {
                    if is_open {
                        self.table_styles.mark(new::END_TABLE_STYLE);
                    }
                    is_open = true;
                    let (flags, elements) = (values.u16()?, values.u32()?);
                    let length = values.u16()?;
                    let name = wide(&mut values, length)?.unwrap_or_default();
                    let data = Bytes::default().u16(flags).u32(elements).text(&name);
                    self.table_styles.add(new::BEGIN_TABLE_STYLE, &data);
                }
                kind::TABLE_STYLE_ELEMENT if is_open => {
                    let data = Bytes::default().bytes(values.take(12)?);
                    self.table_styles.add(new::TABLE_STYLE_ELEMENT, &data);
                }
                _ => {}
            }
        }
        if is_open {
            self.table_styles.mark(new::END_TABLE_STYLE);
        }
        if has_begun {
            self.table_styles.mark(new::END_TABLE_STYLES);
        }
        Ok(())
    }

    /// The part with all formats, once every sheet has said which ones it needs.
    pub fn part(&self) -> Vec<u8> {
        let mut out = Records::default();
        out.mark(new::BEGIN_STYLE_SHEET);
        if !self.number_formats.is_empty() {
            out.mark(new::BEGIN_FMTS);
            for (id, code) in &self.number_formats {
                out.add(new::FMT, &Bytes::default().u16(*id).text(code));
            }
            out.mark(new::END_FMTS);
        }
        out.mark(new::BEGIN_FONTS);
        for font in &self.fonts {
            let data = Bytes::default().bytes(&font.start).bytes(&font.color);
            out.add(new::FONT, &data.u8(font.scheme).text(&font.name));
        }
        out.mark(new::END_FONTS);

        // The first two fills are always the same.
        let mut fills = Unique::default();
        fills.position(fill(0, [indexed(64), indexed(65)], None));
        fills.position(fill(17, [indexed(64), indexed(65)], None));
        let mut borders = Unique::default();
        borders.position(border(0, [(0, AUTOMATIC); 5]));
        let mut lists = [Records::default(), Records::default()];
        let mut styles = BTreeMap::new();
        for (position, format) in self.formats.iter().enumerate() {
            if format.is_style {
                styles.insert(position, u16::try_from(styles.len()).unwrap_or(0));
            }
        }
        let cells = self.order.iter().copied();
        for position in styles.keys().copied().chain(cells) {
            let format = &self.formats[position];
            let fill = fills.position(format.fill());
            let border = borders.position(format.border());
            let parent = if format.is_style {
                u16::MAX
            } else {
                styles.get(&format.parent).copied().unwrap_or(0)
            };
            let data = Bytes::default().u16(parent).u16(format.number);
            let data = data.u16(format.font).u16(fill).u16(border);
            let data = data.u8(format.rotation).u8(format.indent);
            lists[usize::from(!format.is_style)].add(new::XF, &data.u32(format.flags));
        }
        fills.write(&mut out, [new::BEGIN_FILLS, new::FILL, new::END_FILLS]);
        let kinds = [new::BEGIN_BORDERS, new::BORDER, new::END_BORDERS];
        borders.write(&mut out, kinds);
        let [style_list, cell_list] = lists;
        out.mark(new::BEGIN_CELL_STYLE_XFS).append(style_list);
        out.mark(new::END_CELL_STYLE_XFS).mark(new::BEGIN_CELL_XFS);
        out.append(cell_list).mark(new::END_CELL_XFS);

        out.mark(new::BEGIN_STYLES);
        for style in &self.named {
            let Some(format) = styles.get(&style.format) else {
                continue;
            };
            let (id, level) = style.built_in.unwrap_or((0, 0xFF));
            let flags = u16::from(style.built_in.is_some())
                | u16::from(style.is_hidden) << 1
                | u16::from(style.is_changed) << 2;
            let data = Bytes::default().u32(*format).u16(flags);
            out.add(new::STYLE, &data.u8(id).u8(level).text(&style.name));
        }
        out.mark(new::END_STYLES).mark(new::BEGIN_DXFS);
        for difference in &self.differences {
            out.add(new::DXF, difference);
        }
        out.mark(new::END_DXFS).append(self.table_styles.clone());
        if !self.palette.is_empty() {
            out.mark(new::BEGIN_COLOR_PALETTE);
            for [red, green, blue] in FIXED_COLORS.iter().chain(&self.palette) {
                let data = Bytes(vec![*red, *green, *blue, 0]);
                out.add(new::INDEXED_COLOR, &data);
            }
            out.mark(new::END_COLOR_PALETTE);
        }
        out.mark(new::END_STYLE_SHEET);
        out.into_bytes()
    }
}

impl Font {
    fn look(&self, palette: &[Rgb]) -> FontLook {
        let pair = |place: usize| u16::from_le_bytes([self.start[place], self.start[place + 1]]);
        FontLook {
            name: self.name.clone(),
            height: pair(0),
            is_bold: pair(4) >= 600,
            is_italic: pair(2) & 2 != 0,
            is_struck: pair(2) & 8 != 0,
            script: pair(6),
            underline: self.start[8],
            color: match self.color {
                [3, index, ..] => numbered(index.into(), palette),
                _ => [0; 3],
            },
            is_east_asian: matches!(self.start[10], 128..=130 | 134 | 136),
        }
    }

    fn usual() -> Self {
        Self {
            start: vec![200, 0, 0, 0, 0x90, 1, 0, 0, 0, 0, 0, 0],
            color: AUTOMATIC,
            scheme: 0,
            name: "Arial".to_string(),
        }
    }

    fn read(mut values: Pieces<'_>) -> OmResult<Self> {
        let (height, flags) = (values.u16()?, values.u16()?);
        let color = indexed(values.u16()?);
        // The weight, the script, the underline, the family, and the character set.
        let rest = values.take(7)?;
        values.skip(1)?;
        let start = Bytes::default().u16(height).u16(flags).bytes(rest).u8(0);
        Ok(Self {
            start: start.0,
            color,
            scheme: 0,
            name: values.short_text()?,
        })
    }
}

impl Additions {
    pub fn read(mut values: Pieces<'_>) -> OmResult<Self> {
        let mut additions = Self::default();
        let count = values.u16()?;
        for _ in 0..count {
            let kind = values.u16()?;
            let size = usize::from(values.u16()?).saturating_sub(4);
            let mut value = Values::new(values.take(size)?);
            match kind {
                0x04 | 0x05 | 0x07..=0x0B | 0x0D => {
                    let color = (value.u16()?, value.i16()?, value.u32()?);
                    // A color that is not given stays what it was.
                    if color.0 < 4 {
                        let color = full_color(color.0, color.1, color.2.to_le_bytes());
                        additions.colors.insert(kind, color);
                    }
                }
                0x06 => {
                    let start = value.take(44)?;
                    let count = value.count(22)?;
                    let mut gradient = Bytes::default().bytes(start).count(count);
                    for _ in 0..count {
                        let (kind, color) = (value.u16()?, value.u32()?);
                        let (position, tint) = (value.f64()?, value.f64()?);
                        let color = full_color(kind, shade(tint), color.to_le_bytes());
                        gradient = gradient.bytes(&color).f64(position);
                    }
                    additions.gradient = Some(gradient);
                }
                0x0E => additions.scheme = Some(value.u8()?),
                0x0F => additions.indent = u8::try_from(value.u16()?).ok(),
                _ => {}
            }
        }
        Ok(additions)
    }
}

/// A tint from -1 to 1 as the number that colors have.
pub(super) fn shade(tint: f64) -> i16 {
    (tint.clamp(-1.0, 1.0) * f64::from(i16::MAX)).round() as i16
}

impl Format {
    /// One without anything special.
    fn plain() -> Self {
        Self {
            is_style: false,
            parent: 0,
            number: 0,
            font: 0,
            rotation: 0,
            indent: 0,
            flags: 2 << 3 | 1 << 12,
            lines: [(0, AUTOMATIC); 5],
            diagonals: 0,
            pattern: 0,
            colors: [indexed(64), indexed(65)],
            gradient: None,
        }
    }

    fn read(mut values: Values<'_>) -> OmResult<Self> {
        let (font, number, kind) = (values.u16()?, values.u16()?, values.u16()?);
        let alignment = u32::from(values.u8()?);
        let rotation = values.u8()?;
        let (more, used) = (u32::from(values.u8()?), u32::from(values.u8()?));
        let (sides, others, fill) = (values.u32()?, values.u32()?, values.u16()?);
        let is_style = kind & 4 != 0;
        let kind = u32::from(kind);
        let mut flags = alignment & 7
            | (alignment >> 4 & 7) << 3
            | (alignment >> 3 & 1) << 6
            | (alignment >> 7) << 7
            | (more >> 4 & 1) << 8
            | (more >> 6) << 10
            | (kind & 3) << 12
            | (used >> 2) << 16;
        if !is_style {
            flags |= (kind >> 3 & 1) << 15 | u32::from(fill >> 14 & 1) << 14;
        }
        let line = |style: u32, color: u32| {
            let color = u16::try_from(color & 0x7F).expect("seven bits");
            ((style & 0x0F).to_le_bytes()[0], indexed(color))
        };
        Ok(Self {
            is_style,
            parent: (kind >> 4) as usize,
            number,
            font,
            rotation,
            indent: (more & 0x0F).to_le_bytes()[0],
            flags,
            lines: [
                line(sides >> 8, others),
                line(sides >> 12, others >> 7),
                line(sides, sides >> 16),
                line(sides >> 4, sides >> 23),
                line(others >> 21, others >> 14),
            ],
            diagonals: (sides >> 30).to_le_bytes()[0],
            pattern: others >> 26,
            colors: [indexed(fill & 0x7F), indexed(fill >> 7 & 0x7F)],
            gradient: None,
        })
    }

    fn fill(&self) -> Bytes {
        fill(self.pattern, self.colors, self.gradient.as_ref())
    }

    fn border(&self) -> Bytes {
        border(self.diagonals, self.lines)
    }
}

impl NamedStyle {
    fn read(mut values: Pieces<'_>) -> OmResult<Self> {
        let format = values.u16()?;
        let is_built_in = format & 0x8000 != 0;
        let (built_in, name) = if is_built_in {
            let (id, level) = (values.u8()?, values.u8()?);
            let name = match id {
                1 => format!("RowLevel_{}", u16::from(level) + 1),
                2 => format!("ColLevel_{}", u16::from(level) + 1),
                3 => "Comma".to_string(),
                4 => "Currency".to_string(),
                5 => "Percent".to_string(),
                6 => "Comma [0]".to_string(),
                7 => "Currency [0]".to_string(),
                8 => "Hyperlink".to_string(),
                9 => "Followed Hyperlink".to_string(),
                _ => "Normal".to_string(),
            };
            (Some((id, level)), name)
        } else {
            (None, values.text()?)
        };
        Ok(Self {
            format: usize::from(format & 0x0FFF),
            built_in,
            name,
            is_hidden: false,
            is_changed: false,
        })
    }
}

fn fill(pattern: u32, colors: [Color; 2], gradient: Option<&Bytes>) -> Bytes {
    let pattern = if gradient.is_some() { 0x28 } else { pattern };
    // The colors of a fill that is not there do not matter.
    let colors = if pattern == 0 {
        [indexed(64), indexed(65)]
    } else {
        colors
    };
    let data = Bytes::default().u32(pattern);
    let data = data.bytes(&colors[0]).bytes(&colors[1]);
    match gradient {
        Some(gradient) => data.bytes(&gradient.0),
        None => data.bytes(&[0; 48]),
    }
}

fn border(diagonals: u8, lines: [(u8, Color); 5]) -> Bytes {
    lines
        .iter()
        .fold(Bytes::default().u8(diagonals), |data, (style, color)| {
            let color = if *style == 0 { &AUTOMATIC } else { color };
            data.u8(*style).u8(0).bytes(color)
        })
}

/// Items that are there only once.
#[derive(Default)]
struct Unique {
    items: Vec<Bytes>,
    positions: BTreeMap<Bytes, u16>,
}

impl Unique {
    fn position(&mut self, item: Bytes) -> u16 {
        if let Some(position) = self.positions.get(&item) {
            return *position;
        }
        let position = u16::try_from(self.items.len()).unwrap_or(0);
        self.items.push(item.clone());
        self.positions.insert(item, position);
        position
    }

    fn write(&self, out: &mut Records, [begin, kind, end]: [u16; 3]) {
        out.mark(begin);
        for item in &self.items {
            out.add(kind, item);
        }
        out.mark(end);
    }
}

/// Goes on with the checksum of [MS-OSHARED] 2.4.3.
fn checksum_with(checksum: u32, data: &[u8]) -> u32 {
    data.iter().fold(checksum, |checksum, byte| {
        let mut mixed = (checksum >> 24 ^ u32::from(*byte)) << 24;
        for _ in 0..8 {
            let is_high = mixed >> 31 == 1;
            mixed <<= 1;
            if is_high {
                mixed ^= 0xAF;
            }
        }
        checksum << 8 ^ mixed
    })
}

/// The theme inside of the package that a record holds.
fn theme_in(package: &[u8]) -> Option<Vec<u8>> {
    let package = office_opc::OpcPackage::from_bytes(package).ok()?;
    let is_theme = |name: &str| {
        name.trim_start_matches('/')
            .eq_ignore_ascii_case("theme/theme/theme1.xml")
    };
    let mut parts = package.parts().iter();
    Some(parts.find(|part| is_theme(&part.name))?.bytes.to_vec())
}

/// The theme of workbooks that name its colors but do not bring it along.
fn usual_theme() -> Vec<u8> {
    const COLORS: [(&str, &str); 10] = [
        ("dk2", "1F497D"),
        ("lt2", "EEECE1"),
        ("accent1", "4F81BD"),
        ("accent2", "C0504D"),
        ("accent3", "9BBB59"),
        ("accent4", "8064A2"),
        ("accent5", "4BACC6"),
        ("accent6", "F79646"),
        ("hlink", "0000FF"),
        ("folHlink", "800080"),
    ];
    let color = r#"<a:schemeClr val="phClr"/>"#;
    let fill = format!("<a:solidFill>{color}</a:solidFill>");
    let mut xml = String::from(concat!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
        r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
        r#"name="Office Theme"><a:themeElements><a:clrScheme name="Office">"#,
        r#"<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>"#,
        r#"<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>"#,
    ));
    for (name, value) in COLORS {
        xml += &format!(r#"<a:{name}><a:srgbClr val="{value}"/></a:{name}>"#);
    }
    xml += r#"</a:clrScheme><a:fontScheme name="Office">"#;
    for (name, font) in [("majorFont", "Cambria"), ("minorFont", "Calibri")] {
        xml += &format!(
            r#"<a:{name}><a:latin typeface="{font}"/><a:ea typeface=""/><a:cs typeface=""/></a:{name}>"#
        );
    }
    xml += r#"</a:fontScheme><a:fmtScheme name="Office">"#;
    xml += &format!("<a:fillStyleLst>{}</a:fillStyleLst>", fill.repeat(3));
    xml += "<a:lnStyleLst>";
    for width in [9525, 25400, 38100] {
        xml += &format!(r#"<a:ln w="{width}">{fill}<a:prstDash val="solid"/></a:ln>"#);
    }
    xml += "</a:lnStyleLst><a:effectStyleLst>";
    xml += &"<a:effectStyle><a:effectLst/></a:effectStyle>".repeat(3);
    xml += "</a:effectStyleLst>";
    xml += &format!("<a:bgFillStyleLst>{}</a:bgFillStyleLst>", fill.repeat(3));
    xml += "</a:fmtScheme></a:themeElements></a:theme>";
    xml.into_bytes()
}
