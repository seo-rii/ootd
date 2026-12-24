//! Texts whose characters can look different from each other, and how they are read aloud.

use super::build::{Bytes, Records};
use super::kind;
use super::stream::{Biff, Pieces};
use super::styles::Styles;
use crate::xlsb::kind as new;
use office_common::OmResult;

#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(super) struct RichText {
    pub text: String,
    /// From which character on a text has which font.
    pub runs: Vec<(u16, u16)>,
    phonetic: Option<Phonetic>,
}

/// How a text is read aloud.
#[derive(Debug, Clone, PartialEq, Eq)]
struct Phonetic {
    text: String,
    /// Where a part begins, and which characters it is for: the first, and how many.
    runs: Vec<[u16; 3]>,
    font: u16,
    flags: u16,
}

impl Phonetic {
    fn read(mut values: Pieces<'_>) -> OmResult<Option<Self>> {
        values.skip(4)?;
        let (font, flags) = (values.u16()?, values.u16()?);
        let (count, length) = (values.u16()?, values.u16()?);
        if length == 0 {
            return Ok(None);
        }
        let text = values.wide_text()?;
        let mut runs = Vec::new();
        for _ in 0..count {
            runs.push([values.u16()?, values.u16()?, values.u16()?]);
        }
        Ok(Some(Self {
            text,
            runs,
            font,
            flags,
        }))
    }
}

impl RichText {
    /// A text without any format.
    pub fn plain(text: String) -> Self {
        Self {
            text,
            ..Self::default()
        }
    }

    /// Reads a text of the shared strings ([MS-XLS] 2.5.293).
    fn read(values: &mut Pieces<'_>) -> OmResult<Self> {
        let count = usize::from(values.u16()?);
        let flags = values.u8()?;
        let run_count = if flags & 8 != 0 { values.u16()? } else { 0 };
        let size = if flags & 4 != 0 { values.u32()? } else { 0 };
        let text = values.characters(count, flags & 1 != 0)?;
        let mut rich = Self {
            text,
            ..Self::default()
        };
        for _ in 0..run_count {
            let run = (values.u16()?, values.u16()?);
            rich.add_run(run);
        }
        let phonetic = values.take(size as usize)?;
        if flags & 4 != 0 {
            // The text is worth more than this.
            rich.phonetic = Phonetic::read(Pieces::new(phonetic)).ok().flatten();
        }
        Ok(rich)
    }

    /// Adds a run, unless it begins after the text or before the last one.
    pub fn add_run(&mut self, run: (u16, u16)) {
        let is_later = self.runs.last().is_none_or(|last| last.0 < run.0);
        if is_later && usize::from(run.0) < self.text.encode_utf16().count() {
            self.runs.push(run);
        }
    }

    pub fn bytes(&self, styles: &Styles) -> Bytes {
        let flags = u8::from(!self.runs.is_empty()) | u8::from(self.phonetic.is_some()) << 1;
        let mut data = Bytes::default().u8(flags).text(&self.text);
        if !self.runs.is_empty() {
            data = data.count(self.runs.len());
            for (start, font) in &self.runs {
                data = data.u16(*start).u16(styles.font(*font));
            }
        }
        if let Some(phonetic) = &self.phonetic {
            data = data.text(&phonetic.text).count(phonetic.runs.len());
            for value in phonetic.runs.iter().flatten() {
                data = data.u16(*value);
            }
            data = data.u16(styles.font(phonetic.font)).u16(phonetic.flags);
        }
        data
    }
}

/// The texts of the workbook, which cells name by their numbers.
pub(super) struct SharedTexts {
    texts: Vec<RichText>,
}

impl SharedTexts {
    /// Reads the texts up to the first one that is damaged. A cell that needs a later one is
    /// reported with its place.
    pub fn read(records: &[Biff<'_>]) -> Self {
        let mut texts = Vec::new();
        let table = records.iter().find(|record| record.kind == kind::SST);
        if let Some(table) = table {
            let mut values = table.pieces();
            let count = values.skip(4).and_then(|()| values.u32()).unwrap_or(0);
            for _ in 0..count {
                let Ok(text) = RichText::read(&mut values) else {
                    break;
                };
                texts.push(text);
            }
        }
        Self { texts }
    }

    pub fn count(&self) -> usize {
        self.texts.len()
    }

    pub fn part(&self, styles: &Styles) -> Vec<u8> {
        let mut out = Records::default();
        let count = Bytes::default().count(self.texts.len());
        out.add(new::BEGIN_SST, &count.count(self.texts.len()));
        for text in &self.texts {
            out.add(new::SST_ITEM, &text.bytes(styles));
        }
        out.mark(new::END_SST);
        out.into_bytes()
    }
}
