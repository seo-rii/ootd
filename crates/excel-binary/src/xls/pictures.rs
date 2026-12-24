//! The pictures of a workbook: from the store that drawings share to files of their own.

use super::art::{Blip, DrawingGroup};
use super::build::Package;
use super::colors::Rgb;
use crate::records::Values;
use flate2::read::ZlibDecoder;
use std::collections::BTreeMap;
use std::io::Read;

/// Packed pictures say how large they are. More than this is not believed.
const MAX_SIZE: u64 = 256 << 20;

/// A picture as a file, with the ending of its name and its type.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Picture {
    pub ending: &'static str,
    pub content_type: &'static str,
    pub bytes: Vec<u8>,
}

/// The number of bytes before the content: names of the picture, of which there can be two.
fn head_size(blip: &Blip) -> usize {
    let single = match blip.kind {
        0xF01A => 0x3D4,
        0xF01B => 0x216,
        0xF01C => 0x542,
        0xF01D | 0xF02A if blip.instance >= 0x6E2 => 0x6E2,
        0xF01D | 0xF02A => 0x46A,
        0xF01E => 0x6E0,
        0xF01F => 0x7A8,
        _ => 0x6E4,
    };
    if blip.instance == single { 16 } else { 32 }
}

impl Picture {
    pub fn read(blip: &Blip) -> Option<Self> {
        let content = blip.data.get(head_size(blip)..)?;
        let is_drawn = matches!(blip.kind, 0xF01A..=0xF01C);
        let bytes = if is_drawn {
            content.get(34..)?
        } else {
            // A byte that only means something to Office stands before the others.
            content.get(1..)?
        };
        let (ending, content_type, bytes) = match blip.kind {
            0xF01A => ("emf", "image/x-emf", unpacked(content)?),
            0xF01B => (
                "wmf",
                "image/x-wmf",
                placeable(content, unpacked(content)?)?,
            ),
            0xF01C => {
                let start = vec![0; 512];
                ("pict", "image/pict", [start, unpacked(content)?].concat())
            }
            0xF01D | 0xF02A => ("jpeg", "image/jpeg", bytes.to_vec()),
            0xF01E => ("png", "image/png", bytes.to_vec()),
            0xF01F => ("bmp", "image/bmp", bitmap_file(bytes)?),
            0xF029 => ("tiff", "image/tiff", bytes.to_vec()),
            _ => return None,
        };
        (!bytes.is_empty()).then_some(Self {
            ending,
            content_type,
            bytes,
        })
    }

    /// The pattern of a fill in two colors: that of its marks, and that behind them. The pattern
    /// itself is a bitmap in black and white, and white pixels are the marks.
    pub fn pattern(blip: &Blip, marks: Rgb, behind: Rgb) -> Option<Self> {
        if blip.kind != 0xF01F {
            return None;
        }
        let mut bitmap = blip.data.get(head_size(blip) + 1..)?.to_vec();
        let head = BitmapHead::read(&bitmap)?;
        if head.colors != 2 {
            return None;
        }
        for color in 0..2 {
            let start = head.size + color * head.color_size;
            let place = bitmap.get_mut(start..start + 3)?;
            let is_light = place.iter().map(|part| u32::from(*part)).sum::<u32>() > 382;
            let [red, green, blue] = if is_light { marks } else { behind };
            place.copy_from_slice(&[blue, green, red]);
        }
        Some(Self {
            ending: "bmp",
            content_type: "image/bmp",
            bytes: bitmap_file(&bitmap)?,
        })
    }
}

/// The content of a picture that consists of drawing orders. It is packed.
fn unpacked(content: &[u8]) -> Option<Vec<u8>> {
    let mut values = Values::new(content);
    let size = values.u32().ok()?;
    values.skip(24).ok()?;
    let packed_size = values.u32().ok()? as usize;
    let method = values.u8().ok()?;
    let data = content.get(34..)?;
    if method != 0 {
        return Some(data.to_vec());
    }
    let data = &data[..packed_size.min(data.len())];
    let mut unpacked = Vec::new();
    let limit = u64::from(size).min(MAX_SIZE);
    let result = ZlibDecoder::new(data)
        .take(limit)
        .read_to_end(&mut unpacked);
    // What was read before some damage can still be of use, but not if it is nothing.
    (result.is_ok() || !unpacked.is_empty()).then_some(unpacked)
}

/// Adds the head that says how large a picture is, without which other programs do not know.
fn placeable(content: &[u8], bytes: Vec<u8>) -> Option<Vec<u8>> {
    const KEY: [u8; 4] = [0xD7, 0xCD, 0xC6, 0x9A];
    if bytes.starts_with(&KEY) {
        return Some(bytes);
    }
    let mut values = Values::new(content);
    values.skip(4).ok()?;
    let mut next = || values.u32().ok().map(u32::cast_signed);
    let bounds = [next()?, next()?, next()?, next()?];
    let width = i64::from(next()?);
    let units = i64::from(bounds[2]) - i64::from(bounds[0]);
    let inch = if width > 0 && units > 0 {
        u16::try_from(units * 914_400 / width).unwrap_or(1_440)
    } else {
        1_440
    };
    let mut head = KEY.to_vec();
    head.extend([0; 2]);
    for bound in bounds {
        let bound = i16::try_from(bound).unwrap_or(i16::MAX);
        head.extend(bound.to_le_bytes());
    }
    head.extend(inch.max(1).to_le_bytes());
    head.extend([0; 4]);
    let pairs = head.chunks_exact(2);
    let sum = pairs.fold(0, |sum, pair| sum ^ u16::from_le_bytes([pair[0], pair[1]]));
    head.extend(sum.to_le_bytes());
    head.extend(bytes);
    Some(head)
}

/// How a bitmap in memory begins.
struct BitmapHead {
    size: usize,
    colors: usize,
    /// The bytes of a color, which old bitmaps save one of.
    color_size: usize,
}

impl BitmapHead {
    fn read(bitmap: &[u8]) -> Option<Self> {
        let mut values = Values::new(bitmap);
        let size = values.u32().ok()? as usize;
        let is_old = size == 12;
        values.skip(if is_old { 6 } else { 10 }).ok()?;
        let bits = values.u16().ok()?;
        let mut colors = if bits <= 8 { 1 << bits } else { 0 };
        if !is_old && size >= 40 {
            let packing = values.u32().ok()?;
            values.skip(12).ok()?;
            let count = values.u32().ok()? as usize;
            if count > 0 {
                colors = count.min(256);
            }
            // Three masks can follow in the place of colors.
            if packing == 3 && size == 40 && bits > 8 {
                colors = 3;
            }
        }
        Some(Self {
            size,
            colors,
            color_size: if is_old { 3 } else { 4 },
        })
    }

    fn pixels(&self) -> usize {
        self.size + self.colors * self.color_size
    }
}

/// The size of the head of a bitmap as programs of today write it.
const HEAD: usize = 40;

/// A bitmap whose head is that of the oldest ones, with a head that all programs can read.
fn with_new_head(bitmap: &[u8], head: &BitmapHead) -> Option<Vec<u8>> {
    let mut values = Values::new(bitmap.get(4..)?);
    let (width, height) = (values.u16().ok()?, values.u16().ok()?);
    let mut new = u32::try_from(HEAD).ok()?.to_le_bytes().to_vec();
    new.extend(u32::from(width).to_le_bytes());
    new.extend(u32::from(height).to_le_bytes());
    // The planes and the bits of a pixel.
    new.extend(bitmap.get(8..12)?);
    new.resize(HEAD, 0);
    for color in bitmap.get(head.size..head.pixels())?.chunks_exact(3) {
        new.extend(color);
        new.push(0);
    }
    new.extend(bitmap.get(head.pixels()..)?);
    Some(new)
}

/// A bitmap as a file.
pub(super) fn bitmap_file(bitmap: &[u8]) -> Option<Vec<u8>> {
    let head = BitmapHead::read(bitmap)?;
    if head.color_size == 3 {
        return bitmap_file(&with_new_head(bitmap, &head)?);
    }
    let pixels = head.pixels();
    bitmap.get(pixels..)?;
    let [size, pixels] = [bitmap.len(), pixels].map(|size| u32::try_from(size + 14).ok());
    let mut file = b"BM".to_vec();
    file.extend(size?.to_le_bytes());
    file.extend([0; 4]);
    file.extend(pixels?.to_le_bytes());
    file.extend_from_slice(bitmap);
    Some(file)
}

/// The pictures of a store, which become parts once something shows them.
#[derive(Default)]
pub(super) struct Pictures {
    pub group: DrawingGroup,
    parts: BTreeMap<usize, Option<usize>>,
}

/// How many pictures have become parts.
#[derive(Default)]
pub(super) struct Media(usize);

impl Media {
    pub fn add(&mut self, picture: Picture, package: &mut Package) -> usize {
        self.0 += 1;
        let name = format!("xl/media/image{}.{}", self.0, picture.ending);
        package.add(name, picture.content_type, picture.bytes)
    }
}

impl Pictures {
    pub fn new(group: DrawingGroup) -> Self {
        Self {
            group,
            parts: BTreeMap::new(),
        }
    }

    /// The part with a picture, by its number, which counts from one.
    pub fn part(&mut self, number: u32, media: &mut Media, package: &mut Package) -> Option<usize> {
        let place = (number as usize).checked_sub(1)?;
        if let Some(part) = self.parts.get(&place) {
            return *part;
        }
        let blip = self.group.blips.get(place).and_then(Option::as_ref);
        let picture = blip.and_then(Picture::read);
        let part = picture.map(|picture| media.add(picture, package));
        self.parts.insert(place, part);
        part
    }

    pub fn blip(&self, number: u32) -> Option<&Blip> {
        let place = (number as usize).checked_sub(1)?;
        self.group.blips.get(place)?.as_ref()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use flate2::Compression;
    use flate2::write::ZlibEncoder;
    use std::io::Write;

    fn drawn(kind: u16, instance: u16, bytes: &[u8]) -> Blip {
        let mut encoder = ZlibEncoder::new(Vec::new(), Compression::default());
        encoder.write_all(bytes).expect("packed");
        let packed = encoder.finish().expect("packed");
        let mut data = vec![7; if instance & 1 == 0 { 16 } else { 32 }];
        let size = u32::try_from(bytes.len()).expect("small");
        data.extend(size.to_le_bytes());
        // 1,440 units are 914,400 EMU here.
        for value in [0, 0, 1_440, 720, 914_400, 457_200] {
            data.extend(u32::to_le_bytes(value));
        }
        data.extend(u32::try_from(packed.len()).expect("small").to_le_bytes());
        data.extend([0, 0xFE]);
        data.extend(packed);
        Blip {
            kind,
            instance,
            data,
        }
    }

    #[test]
    fn packed_pictures_become_files() {
        let picture = Picture::read(&drawn(0xF01A, 0x3D5, b"drawing orders")).expect("picture");
        assert_eq!(
            (picture.ending, &picture.bytes[..]),
            ("emf", &b"drawing orders"[..])
        );
        let picture = Picture::read(&drawn(0xF01B, 0x216, b"\x01\x00\x09\x00")).expect("picture");
        let head = [0x9AC6_CDD7_u32.to_le_bytes(), [0; 4]].concat();
        assert_eq!(picture.bytes[..8], head[..]);
        assert_eq!(picture.bytes[14..16], 1_440_u16.to_le_bytes());
        assert_eq!(picture.bytes[22..], *b"\x01\x00\x09\x00");
        let pairs = picture.bytes[..22].chunks_exact(2);
        let sum = pairs.fold(0, |sum, pair| sum ^ u16::from_le_bytes([pair[0], pair[1]]));
        assert_eq!(sum, 0);
        let picture = Picture::read(&drawn(0xF01C, 0x542, b"mac")).expect("picture");
        assert_eq!((picture.bytes.len(), picture.ending), (515, "pict"));

        let damaged = Blip {
            kind: 0xF01A,
            instance: 0x3D4,
            data: vec![0; 60],
        };
        assert_eq!(Picture::read(&damaged), None);
        let mut store = Pictures::new(DrawingGroup {
            blips: vec![None, Some(drawn(0xF01A, 0x3D4, b"x")), Some(damaged)],
            ..DrawingGroup::default()
        });
        let (mut media, mut package) = (Media::default(), Package::default());
        let mut part = |number| store.part(number, &mut media, &mut package);
        assert_eq!([part(0), part(1), part(3), part(4)], [None; 4]);
        assert_eq!([part(2), part(2)], [Some(0); 2]);
    }

    #[test]
    fn bitmaps_get_a_head_and_patterns_their_colors() {
        let mut bitmap = vec![0; 40];
        bitmap[0] = 40;
        (bitmap[4], bitmap[8], bitmap[12], bitmap[14]) = (8, 8, 1, 1);
        bitmap.extend([0, 0, 0, 0, 0xFF, 0xFF, 0xFF, 0]);
        bitmap.extend([0xAA; 32]);
        let blip = Blip {
            kind: 0xF01F,
            instance: 0x7A8,
            data: [vec![0; 17], bitmap].concat(),
        };
        let picture = Picture::read(&blip).expect("picture");
        assert_eq!(picture.bytes[..2], *b"BM");
        assert_eq!(picture.bytes[2..6], 94_u32.to_le_bytes());
        assert_eq!(picture.bytes[10..14], 62_u32.to_le_bytes());
        let pattern = Picture::pattern(&blip, [1, 2, 3], [4, 5, 6]);
        let pattern = pattern.expect("pattern").bytes;
        assert_eq!(pattern[54..62], [6, 5, 4, 0, 3, 2, 1, 0]);
        assert_eq!(pattern[62..], [0xAA; 32]);

        // The oldest kind: a head of 12 bytes, and colors of three.
        let mut bitmap = vec![12, 0, 0, 0, 8, 0, 2, 0, 1, 0, 1, 0];
        bitmap.extend([1, 2, 3, 4, 5, 6]);
        bitmap.extend([0xAA; 8]);
        let file = bitmap_file(&bitmap).expect("bitmap");
        assert_eq!(file[10..18], [62, 0, 0, 0, 40, 0, 0, 0]);
        assert_eq!(file[18..30], [8, 0, 0, 0, 2, 0, 0, 0, 1, 0, 1, 0]);
        assert_eq!(file[54..62], [1, 2, 3, 0, 4, 5, 6, 0]);
        assert_eq!(file[62..], [0xAA; 8]);
    }
}
