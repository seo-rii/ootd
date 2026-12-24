//! Formats that rules lay over those of cells. The old format has all their parts in fixed
//! places, together with marks for what a rule leaves as it is. The new one has only the parts
//! that a rule sets.

use super::build::Bytes;
use super::stream::Pieces;
use super::styles::{AUTOMATIC, Additions, Color, Styles, indexed};
use office_common::OmResult;
use std::collections::BTreeMap;

/// What a rule sets, by the numbers of [MS-XLSB] 2.5.159.
#[derive(Default)]
struct Properties {
    list: BTreeMap<u16, Bytes>,
    stops: Vec<Bytes>,
}

impl Properties {
    fn set(&mut self, kind: u16, data: Bytes) {
        self.list.insert(kind, data);
    }

    fn byte(&mut self, kind: u16, value: u32) {
        self.set(kind, Bytes(vec![value.to_le_bytes()[0]]));
    }

    fn word(&mut self, kind: u16, value: u16) {
        self.set(kind, Bytes::default().u16(value));
    }

    fn color(&mut self, kind: u16, color: Color) {
        self.set(kind, Bytes(color.to_vec()));
    }

    fn text(&mut self, kind: u16, text: &str) {
        let count = u16::try_from(text.encode_utf16().count()).unwrap_or(u16::MAX);
        self.set(kind, Bytes::default().u16(count).characters(text));
    }

    fn line(&mut self, kind: u16, style: u32, color: u32) {
        let color = if style == 0 {
            AUTOMATIC
        } else {
            indexed(low_word(color & 0x7F))
        };
        let style = low_word(style & 0xF);
        self.set(kind, Bytes(color.to_vec()).u16(style));
    }

    /// The record of the format.
    fn bytes(self) -> Bytes {
        let count = self.list.len() + self.stops.len();
        let data = Bytes::default().bytes(&[0; 4]);
        let data = data.u16(u16::try_from(count).unwrap_or(u16::MAX));
        let stops = self.stops.into_iter().map(|stop| (0x04, stop));
        self.list
            .into_iter()
            .chain(stops)
            .fold(data, |data, (kind, value)| {
                let size = u16::try_from(value.0.len() + 4).unwrap_or(u16::MAX);
                data.u16(kind).u16(size).bytes(&value.0)
            })
    }
}

fn low_word(value: u32) -> u16 {
    let [low, high, ..] = value.to_le_bytes();
    u16::from_le_bytes([low, high])
}

impl Styles {
    /// Reads the format of a rule (`DXFN`) and gives its number, unless it sets nothing. `size`
    /// says how many bytes it has with what later versions add to it, if it has that.
    pub fn read_difference(
        &mut self,
        values: &mut Pieces<'_>,
        size: Option<usize>,
    ) -> OmResult<Option<u32>> {
        let mut properties = Properties::default();
        match size {
            None => read(values, &mut properties)?,
            Some(size) => {
                let mut values = Pieces::new(values.take(size)?);
                read(&mut values, &mut properties)?;
                if values.skip(6).is_ok() {
                    self.add_later(Additions::read(values)?, &mut properties);
                }
            }
        }
        let is_empty = properties.list.is_empty() && properties.stops.is_empty();
        Ok((!is_empty).then(|| self.add_difference(properties.bytes())))
    }

    fn add_later(&mut self, additions: Additions, properties: &mut Properties) {
        for (kind, color) in additions.colors {
            self.uses(color);
            match kind {
                0x04 => properties.color(0x01, color),
                0x05 => properties.color(0x02, color),
                0x07..=0x0B => {
                    if let Some(line) = properties.list.get_mut(&(kind - 1)) {
                        line.0[..8].copy_from_slice(&color);
                    }
                }
                _ => properties.color(0x05, color),
            }
        }
        if let Some(gradient) = additions.gradient {
            let (start, stops) = gradient.0.split_at(44);
            properties.set(0x03, Bytes(start.to_vec()));
            for stop in stops[4..].chunks_exact(16) {
                let (color, position) = stop.split_at(8);
                let stop = Bytes(vec![0; 2]).bytes(position).bytes(color);
                properties.stops.push(stop);
            }
        }
        if let Some(scheme) = additions.scheme {
            properties.byte(0x25, scheme.into());
        }
        if let Some(indent) = additions.indent {
            properties.word(0x12, indent.into());
        }
    }
}

fn read(values: &mut Pieces<'_>, properties: &mut Properties) -> OmResult<()> {
    let flags = values.u32()?;
    let more = values.u16()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    let is_set = |bit: u32| !has(bit);
    if has(25) {
        let (id, code) = if more & 1 != 0 {
            let size = usize::from(values.u16()?).saturating_sub(2);
            let mut text = Pieces::new(values.take(size)?);
            (None, Some(text.text()?))
        } else {
            values.skip(1)?;
            let id = values.u8()?;
            (Some(id), built_in_code(id).map(str::to_string))
        };
        if is_set(19)
            && let Some(code) = code
        {
            properties.text(0x26, &code);
            // Any number will do for a format that has none: its code says what it is.
            properties.word(0x29, id.map_or(164, u16::from));
        }
    }
    if has(26) {
        font(Pieces::new(values.take(118)?), is_set(20), properties)?;
    }
    if has(27) {
        let alignment = values.u32()?;
        let indent = values.u32()?.cast_signed();
        for (bit, kind, shift, mask) in [
            (0, 0x0F, 0, 7),
            (1, 0x10, 4, 7),
            (2, 0x14, 3, 1),
            (3, 0x11, 8, 0xFF),
            (4, 0x15, 7, 1),
            (6, 0x16, 20, 1),
            (7, 0x17, 21, 1),
        ] {
            if is_set(bit) {
                properties.byte(kind, alignment >> shift & mask);
            }
        }
        if is_set(31) && more >> 15 & 1 != 0 {
            properties.byte(0x13, alignment >> 22 & 3);
        }
        if is_set(5) {
            if indent == 255 {
                properties.word(0x12, low_word(alignment >> 16 & 0xF));
            } else {
                properties.word(0x2A, low_word(indent.cast_unsigned()));
            }
        }
    }
    if has(28) {
        let (sides, others) = (values.u32()?, values.u32()?);
        for (bit, kind, style, color) in [
            (10, 0x08, sides, sides >> 16),
            (11, 0x09, sides >> 4, sides >> 23),
            (12, 0x06, sides >> 8, others),
            (13, 0x07, sides >> 12, others >> 7),
        ] {
            if is_set(bit) {
                properties.line(kind, style & 0xF, color);
            }
        }
        if is_set(14) {
            properties.byte(0x0E, sides >> 30 & 1);
        }
        if is_set(15) {
            properties.byte(0x0D, sides >> 31);
        }
        if is_set(14) || is_set(15) {
            properties.line(0x0A, others >> 21 & 0xF, others >> 14);
        }
    }
    if has(29) {
        let pattern = values.u32()?;
        if is_set(16) {
            properties.byte(0x00, pattern >> 10 & 0x3F);
        }
        for (bit, kind, shift) in [(17, 0x01, 16), (18, 0x02, 23)] {
            if is_set(bit) {
                properties.color(kind, indexed(low_word(pattern >> shift & 0x7F)));
            }
        }
    }
    if has(30) {
        let protection = u32::from(values.u16()?);
        for (bit, kind, shift) in [(8, 0x2B, 0), (9, 0x2C, 1)] {
            if is_set(bit) {
                properties.byte(kind, protection >> shift & 1);
            }
        }
    }
    Ok(())
}

fn font(mut values: Pieces<'_>, has_name: bool, properties: &mut Properties) -> OmResult<()> {
    let length = usize::from(values.u8()?);
    let mut name = Pieces::new(values.take(63)?);
    if has_name && length > 0 {
        properties.text(0x18, &name.text_of(length)?);
    }
    let height = values.u32()?;
    let style = values.u32()?;
    let (weight, script) = (values.u16()?, values.u16()?);
    let underline = values.u8()?;
    values.skip(3)?;
    let color = values.u32()?;
    values.skip(4)?;
    // Which of these stay as they are.
    let kept_style = values.u32()?;
    let kept = [values.u32()?, values.u32()?, values.u32()?].map(|kept| kept != 0);
    let [keeps_script, keeps_underline, keeps_weight] = kept;
    if (20..=8191).contains(&height) {
        properties.set(0x24, Bytes::default().u32(height));
    }
    for (bit, kind) in [(1, 0x1C), (7, 0x1D)] {
        if kept_style >> bit & 1 == 0 {
            properties.byte(kind, style >> bit & 1);
        }
    }
    if !keeps_weight && weight != u16::MAX && weight != 0 {
        properties.word(0x19, weight);
    }
    if !keeps_script && script != u16::MAX {
        properties.word(0x1B, script);
    }
    if !keeps_underline && underline != u8::MAX {
        properties.word(0x1A, underline.into());
    }
    if let Ok(color @ 0..=0x7FFF) = u16::try_from(color) {
        properties.color(0x05, indexed(color));
    }
    Ok(())
}

/// The codes of formats that only have a number, in the order of these numbers.
pub(super) fn built_in_code(id: u8) -> Option<&'static str> {
    Some(match id {
        0 => "General",
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        5 => r##""$"#,##0_);\("$"#,##0\)"##,
        6 => r##""$"#,##0_);[Red]\("$"#,##0\)"##,
        7 => r##""$"#,##0.00_);\("$"#,##0.00\)"##,
        8 => r##""$"#,##0.00_);[Red]\("$"#,##0.00\)"##,
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "m/d/yyyy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yyyy h:mm",
        37 => "#,##0_);(#,##0)",
        38 => "#,##0_);[Red](#,##0)",
        39 => "#,##0.00_);(#,##0.00)",
        40 => "#,##0.00_);[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mm:ss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => return None,
    })
}
