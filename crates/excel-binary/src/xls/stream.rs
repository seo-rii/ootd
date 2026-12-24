//! The records of a `Workbook` stream ([MS-XLS] 2.1.4) and the texts in them.

use super::kind;
use crate::records::{Values, damaged};
use office_common::{OmError, OmResult};
use std::borrow::Cow;

/// Charts can be inside sheets, and nothing is deeper.
const MAX_DEPTH: usize = 4;

/// A record, together with those that continue it.
#[derive(Debug, Clone)]
pub(super) struct Biff<'a> {
    pub kind: u16,
    pub data: Cow<'a, [u8]>,
    /// Where the data of the records that continue this one begins.
    breaks: Vec<usize>,
}

#[cfg(test)]
impl Biff<'static> {
    pub fn new(kind: u16, data: Vec<u8>) -> Self {
        Self {
            kind,
            data: Cow::Owned(data),
            breaks: Vec::new(),
        }
    }
}

impl Biff<'_> {
    pub fn values(&self) -> Values<'_> {
        Values::new(&self.data)
    }

    /// The data as a reader that knows where records end, which matters for texts.
    pub fn pieces(&self) -> Pieces<'_> {
        Pieces {
            data: &self.data,
            breaks: &self.breaks,
            place: 0,
        }
    }

    fn append(&mut self, data: &[u8]) {
        self.breaks.push(self.data.len());
        self.data.to_mut().extend_from_slice(data);
    }
}

/// What stands between the begin and the end of a sheet, a chart, or the workbook itself.
#[derive(Debug, Default)]
pub(super) struct Substream<'a> {
    pub version: u16,
    /// The version of Excel that saved it last, which is 4 for Excel 2007.
    pub saved_by: u8,
    pub records: Vec<Biff<'a>>,
    /// Charts, and before how many of the records each of them stands.
    pub charts: Vec<(usize, Substream<'a>)>,
    /// The drawing, whose parts stand between other records.
    pub drawing: Vec<u8>,
}

/// How much of a text box is still to come in records that continue it.
#[derive(Default)]
struct TextBox {
    characters: usize,
    run_bytes: usize,
}

impl TextBox {
    fn after(record: &[u8]) -> Self {
        let mut values = Values::new(record);
        let sizes = values
            .skip(10)
            .and_then(|()| Ok((values.u16()?, values.u16()?)));
        let (characters, run_bytes) = sizes.unwrap_or_default();
        Self {
            characters: usize::from(characters),
            run_bytes: usize::from(run_bytes),
        }
    }

    /// Whether a record continues the text, and not the drawing that the text stands in.
    fn takes(&mut self, data: &[u8]) -> bool {
        if self.characters > 0 {
            let is_wide = data.first().is_some_and(|flags| flags & 1 != 0);
            let units = data.len().saturating_sub(1) / if is_wide { 2 } else { 1 };
            self.characters = self.characters.saturating_sub(units.max(1));
            return true;
        }
        let takes = self.run_bytes > 0;
        self.run_bytes = self.run_bytes.saturating_sub(data.len().max(1));
        takes
    }
}

/// The kind and the data of the record at a place, and where the next one is.
pub(super) fn record_at(stream: &[u8], place: usize) -> OmResult<(u16, &[u8], usize)> {
    let mut values = Values::new(stream.get(place..).unwrap_or_default());
    let (kind, size) = (values.u16()?, usize::from(values.u16()?));
    Ok((kind, values.take(size)?, place + 4 + size))
}

/// Reads what begins at a place, up to its end.
pub(super) fn substream(stream: &[u8], place: usize) -> OmResult<Substream<'_>> {
    let mut place = place;
    let (kind, data, next) = record_at(stream, place)?;
    if kind != kind::BOF {
        return Err(damaged("a sheet does not begin where it should"));
    }
    place = next;
    let mut substream = opened(data)?;
    read(stream, &mut place, &mut substream, 0)?;
    Ok(substream)
}

/// Reads a stream that has nothing but records up to its end.
pub(super) fn records_of(stream: &[u8]) -> OmResult<Substream<'_>> {
    let mut substream = Substream::default();
    read(stream, &mut 0, &mut substream, 0)?;
    Ok(substream)
}

fn opened<'a>(data: &[u8]) -> OmResult<Substream<'a>> {
    let mut values = Values::new(data);
    let version = values.u16()?;
    let versions = values.skip(10).and_then(|()| values.u32()).unwrap_or(0);
    Ok(Substream {
        version,
        saved_by: versions.to_le_bytes()[1] & 0xF,
        ..Substream::default()
    })
}

fn read<'a>(
    stream: &'a [u8],
    place: &mut usize,
    into: &mut Substream<'a>,
    depth: usize,
) -> OmResult<()> {
    let mut text_box = TextBox::default();
    // The record before, if it is one that others can continue.
    let mut previous = 0;
    loop {
        let (kind, data, next) = record_at(stream, *place)?;
        *place = next;
        match kind {
            kind::EOF => return Ok(()),
            kind::BOF => {
                if depth == MAX_DEPTH {
                    return Err(damaged("there are too many sheets inside each other"));
                }
                let mut inner = opened(data)?;
                read(stream, place, &mut inner, depth + 1)?;
                into.charts.push((into.records.len(), inner));
            }
            kind::MSO_DRAWING | kind::MSO_DRAWING_GROUP => {
                into.drawing.extend_from_slice(data);
            }
            kind::CONTINUE => {
                let is_drawing = match previous {
                    kind::MSO_DRAWING | kind::MSO_DRAWING_GROUP | kind::OBJ => true,
                    // The chart that belongs to an object.
                    kind::BOF => true,
                    kind::TX_O => !text_box.takes(data),
                    _ => false,
                };
                if is_drawing {
                    into.drawing.extend_from_slice(data);
                } else if let Some(record) = into.records.last_mut() {
                    record.append(data);
                }
                continue;
            }
            // Records of later versions name the record or the cells that they are about first.
            kind::CONTINUE_FRT | kind::CONTINUE_FRT11 | kind::CONTINUE_FRT12 => {
                let header = if kind == kind::CONTINUE_FRT { 4 } else { 12 };
                if let Some(record) = into.records.last_mut() {
                    record.append(data.get(header..).unwrap_or_default());
                }
                continue;
            }
            _ => {
                if kind == kind::TX_O {
                    text_box = TextBox::after(data);
                }
                into.records.push(Biff {
                    kind,
                    data: Cow::Borrowed(data),
                    breaks: Vec::new(),
                });
            }
        }
        previous = kind;
    }
}

/// Reads one value after the other, and texts that go on in a record that continues another.
#[derive(Debug, Clone, Copy)]
pub(super) struct Pieces<'a> {
    data: &'a [u8],
    breaks: &'a [usize],
    place: usize,
}

impl<'a> Pieces<'a> {
    pub fn new(data: &'a [u8]) -> Self {
        Self {
            data,
            breaks: &[],
            place: 0,
        }
    }

    pub fn is_empty(&self) -> bool {
        self.place >= self.data.len()
    }

    pub fn rest(&self) -> &'a [u8] {
        self.data.get(self.place..).unwrap_or_default()
    }

    pub fn take(&mut self, size: usize) -> OmResult<&'a [u8]> {
        let taken = Values::new(self.rest()).take(size)?;
        self.place += size;
        Ok(taken)
    }

    pub fn skip(&mut self, size: usize) -> OmResult<()> {
        self.take(size).map(|_| ())
    }

    pub fn u8(&mut self) -> OmResult<u8> {
        Ok(self.take(1)?[0])
    }

    pub fn u16(&mut self) -> OmResult<u16> {
        Values::new(self.take(2)?).u16()
    }

    pub fn u32(&mut self) -> OmResult<u32> {
        Values::new(self.take(4)?).u32()
    }

    pub fn f64(&mut self) -> OmResult<f64> {
        Values::new(self.take(8)?).f64()
    }

    /// Characters of one byte or two. Where they go on in another record, that one says again how
    /// many bytes they have.
    pub fn characters(&mut self, count: usize, is_wide: bool) -> OmResult<String> {
        let mut is_wide = is_wide;
        let mut units = Vec::with_capacity(count.min(self.data.len()));
        while units.len() < count {
            let passed = self.breaks.partition_point(|next| *next <= self.place);
            if passed > 0 && self.breaks[passed - 1] == self.place {
                is_wide = self.u8()? & 1 != 0;
            }
            let end = self.breaks.get(passed).copied().unwrap_or(self.data.len());
            let size = if is_wide { 2 } else { 1 };
            let here = (end.saturating_sub(self.place) / size).min(count - units.len());
            if here == 0 {
                return Err(damaged("a text ends too early"));
            }
            let bytes = self.take(here * size)?;
            if is_wide {
                let pairs = bytes.chunks_exact(2);
                units.extend(pairs.map(|pair| u16::from_le_bytes([pair[0], pair[1]])));
            } else {
                units.extend(bytes.iter().copied().map(u16::from));
            }
        }
        Ok(String::from_utf16_lossy(&units))
    }

    /// A text without its length (`XLUnicodeStringNoCch`).
    pub fn text_of(&mut self, count: usize) -> OmResult<String> {
        if count == 0 && self.is_empty() {
            return Ok(String::new());
        }
        let is_wide = self.u8()? & 1 != 0;
        self.characters(count, is_wide)
    }

    /// A text after its length in one byte (`ShortXLUnicodeString`).
    pub fn short_text(&mut self) -> OmResult<String> {
        let count = usize::from(self.u8()?);
        self.text_of(count)
    }

    /// A text after its length in two bytes (`XLUnicodeString`).
    pub fn text(&mut self) -> OmResult<String> {
        let count = usize::from(self.u16()?);
        self.text_of(count)
    }

    /// A text of two bytes for each character after its length (`LPWideString`).
    pub fn wide_text(&mut self) -> OmResult<String> {
        let count = usize::from(self.u16()?);
        self.characters(count, true)
    }
}

/// The error for a format that is not read at all.
pub(super) fn too_old() -> OmError {
    OmError::unsupported(
        "workbooks of Excel 95 and before cannot be opened; save them as .xlsx with a later Excel",
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    fn record(kind: u16, data: &[u8]) -> Vec<u8> {
        let size = u16::try_from(data.len()).unwrap();
        [&kind.to_le_bytes()[..], &size.to_le_bytes(), data].concat()
    }

    const BEGIN: [u8; 4] = [0, 6, 0x10, 0];

    #[test]
    fn a_text_goes_on_in_the_next_record_with_other_characters() {
        let stream = [
            record(kind::BOF, &BEGIN),
            record(1, &[5, 0, 0, b'a', b'b']),
            record(kind::CONTINUE, &[1, b'c', 0, 0xAC, 0x20]),
            record(kind::CONTINUE, &[0, b'd', 7]),
            record(kind::EOF, &[]),
        ]
        .concat();
        let substream = substream(&stream, 0).expect("substream");
        assert_eq!(substream.version, 0x600);
        let mut pieces = substream.records[0].pieces();
        assert_eq!(pieces.text().expect("text"), "abc€d");
        assert_eq!(pieces.u8().expect("byte"), 7);
        assert!(pieces.u8().is_err());
    }

    #[test]
    fn records_after_a_text_box_continue_the_drawing() {
        let mut text_box = [0; 18];
        text_box[10] = 3;
        text_box[12] = 8;
        let stream = [
            record(kind::BOF, &BEGIN),
            record(kind::MSO_DRAWING, &[1]),
            record(kind::OBJ, &[]),
            record(kind::CONTINUE, &[2]),
            record(kind::MSO_DRAWING, &[3]),
            record(kind::TX_O, &text_box),
            record(kind::CONTINUE, &[0, b'x', b'y']),
            record(kind::CONTINUE, &[0, b'z']),
            record(kind::CONTINUE, &[9; 8]),
            record(kind::CONTINUE, &[4]),
            record(kind::EOF, &[]),
        ]
        .concat();
        let substream = substream(&stream, 0).expect("substream");
        assert_eq!(substream.drawing, [1, 2, 3, 4]);
        assert_eq!(substream.records.len(), 2);
        let mut pieces = substream.records[1].pieces();
        pieces.skip(18).expect("text box");
        assert_eq!(pieces.text_of(3).expect("text"), "xyz");
        assert_eq!(pieces.rest(), [9; 8]);
    }

    #[test]
    fn charts_stand_apart_and_ends_must_be_there() {
        let inner = [record(kind::BOF, &[0, 6, 0x20, 0]), record(2, &[])].concat();
        let end = record(kind::EOF, &[]);
        let stream = [
            record(kind::BOF, &BEGIN),
            record(1, &[]),
            inner,
            end.clone(),
        ]
        .concat();
        assert!(substream(&stream, 0).is_err());
        let stream = [&stream[..], &record(3, &[]), &end].concat();
        let substream = substream(&stream, 0).expect("substream");
        assert_eq!(substream.records.len(), 2);
        assert_eq!(substream.charts.len(), 1);
        assert_eq!(substream.charts[0].0, 1);
        assert_eq!(substream.charts[0].1.records[0].kind, 2);
        let endless = record(kind::BOF, &BEGIN).repeat(10_000);
        assert!(super::substream(&endless, 0).is_err());
    }
}
