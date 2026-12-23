//! `sharedStrings.bin`, and other texts whose characters look different from each other.

use super::styles::font_with;
use super::{kind, records_of};
use crate::records::{Values, damaged};
use crate::xml::{MAIN, Xml, xstring};
use office_common::OmResult;

/// The texts of the workbook. Cells that have a text of their own add theirs.
#[derive(Debug)]
pub(super) struct SharedStrings {
    items: Xml,
    count: usize,
}

impl SharedStrings {
    pub fn read(part: Option<&[u8]>, fonts: &[&[u8]]) -> OmResult<Self> {
        let mut strings = Self {
            items: Xml::piece(),
            count: 0,
        };
        for record in part.map_or_else(|| Ok(Vec::new()), records_of)? {
            if record.kind == kind::SST_ITEM {
                strings.add_rich(&mut record.values(), fonts)?;
            }
        }
        Ok(strings)
    }

    pub fn count(&self) -> usize {
        self.count
    }

    /// Adds a text and gives its number.
    pub fn add(&mut self, text: &str) -> usize {
        self.items.start("si").element("t", &xstring(text)).end();
        self.count += 1;
        self.count - 1
    }

    pub fn add_rich(&mut self, values: &mut Values<'_>, fonts: &[&[u8]]) -> OmResult<usize> {
        self.items.start("si");
        rich_text(&mut self.items, values, fonts)?;
        self.items.end();
        self.count += 1;
        Ok(self.count - 1)
    }

    pub fn into_part(self) -> Vec<u8> {
        let mut xml = Xml::new();
        xml.start("sst").attribute("xmlns", MAIN);
        xml.attribute("uniqueCount", self.count);
        xml.insert(self.items).end();
        xml.into_bytes()
    }
}

/// The characters from one place in a text to another. Places count halves of characters that
/// need two.
fn between(units: &[u16], start: usize, end: usize) -> OmResult<String> {
    let units = units.get(start..end.min(units.len()));
    units
        .map(String::from_utf16_lossy)
        .ok_or_else(|| damaged("a run of text begins after the text"))
}

/// Writes a text with the fonts of its parts and how it is read aloud ([MS-XLSB] 2.5.122).
pub(super) fn rich_text(xml: &mut Xml, values: &mut Values<'_>, fonts: &[&[u8]]) -> OmResult<()> {
    let flags = values.u8()?;
    let text = values.text()?;
    let mut runs = Vec::new();
    if flags & 1 != 0 {
        for _ in 0..values.count(4)? {
            runs.push((usize::from(values.u16()?), usize::from(values.u16()?)));
        }
    }
    if runs.is_empty() {
        xml.element("t", &xstring(&text));
    } else {
        let units = text.encode_utf16().collect::<Vec<_>>();
        let first = runs[0].0;
        if first > 0 {
            let text = between(&units, 0, first)?;
            xml.start("r").element("t", &xstring(&text)).end();
        }
        for (index, (start, font)) in runs.iter().enumerate() {
            let end = runs.get(index + 1).map_or(units.len(), |next| next.0);
            let text = between(&units, *start, end.max(*start))?;
            if text.is_empty() {
                continue;
            }
            let font = fonts.get(*font);
            let font = font.ok_or_else(|| damaged("a run of text has no font"))?;
            xml.start("r");
            font_with(xml, "rPr", "rFont", Values::new(font))?;
            xml.element("t", &xstring(&text)).end();
        }
    }
    if flags & 2 != 0 {
        phonetic_text(xml, values)?;
    }
    Ok(())
}

fn phonetic_text(xml: &mut Xml, values: &mut Values<'_>) -> OmResult<()> {
    let phonetic = values.text()?.encode_utf16().collect::<Vec<_>>();
    let mut runs = Vec::new();
    for _ in 0..values.count(6)? {
        let start = usize::from(values.u16()?);
        runs.push((start, values.u16()?, values.u16()?));
    }
    // One font is for all of them, though the specification says that each has its own.
    let font = values.u16().and_then(|font| Ok((font, values.u16()?)));
    for (index, (start, base, length)) in runs.iter().enumerate() {
        let end = runs.get(index + 1).map_or(phonetic.len(), |next| next.0);
        let text = between(&phonetic, *start, end.max(*start))?;
        xml.start("rPh").attribute("sb", base);
        xml.attribute("eb", u32::from(*base) + u32::from(*length));
        xml.element("t", &xstring(&text)).end();
    }
    if let Ok((font, flags)) = font {
        phonetic_properties(xml, font, u32::from(flags & 3), u32::from(flags >> 2 & 3));
    }
    Ok(())
}

/// Writes how the pronunciation of texts is shown.
pub(super) fn phonetic_properties(xml: &mut Xml, font: u16, characters: u32, alignment: u32) {
    xml.start("phoneticPr").attribute("fontId", font);
    match characters {
        0 => xml.attribute("type", "halfwidthKatakana"),
        2 => xml.attribute("type", "Hiragana"),
        3 => xml.attribute("type", "noConversion"),
        _ => xml,
    };
    match alignment {
        0 => xml.attribute("alignment", "noControl"),
        2 => xml.attribute("alignment", "center"),
        3 => xml.attribute("alignment", "distributed"),
        _ => xml,
    };
    xml.end();
}
