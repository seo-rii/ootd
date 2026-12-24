//! A small workbook in the format of Excel 97 to 2003, record by record. The tests of the runtime
//! use it too.
//!
//! | `Data`    | A         | B              | C                                |
//! |-----------|-----------|----------------|----------------------------------|
//! | 1         | Item      | Price          | With tax                         |
//! | 2         | Pen       | 1.5            | `=B2*1.1`                        |
//! | 3         | Ink       | 4              | `=B3*1.1`                        |
//! | 5         | TRUE      | `=SUM(B2:B3)`  | `='Two words'!$A$1+Total`        |
//!
//! `Two words`, which is hidden, has `=SUM(Data!$B$2:$B$3)` in A1 and a list with a filter in
//! A3:B5.

use office_opc::{CompoundItem, write_compound_file};
use sha1::{Digest, Sha1};

/// The records of a part of the stream.
#[derive(Default, Clone)]
pub struct OldRecords(pub Vec<u8>);

impl OldRecords {
    pub fn add(&mut self, kind: u16, data: &[&[u8]]) -> &mut Self {
        let data = data.concat();
        let size = u16::try_from(data.len()).unwrap();
        self.0.extend(words(&[kind, size]));
        self.0.extend(data);
        self
    }
}

pub fn words(numbers: &[u16]) -> Vec<u8> {
    let bytes = numbers.iter().flat_map(|number| number.to_le_bytes());
    bytes.collect()
}

pub fn long(number: u32) -> [u8; 4] {
    number.to_le_bytes()
}

/// A text with one byte for each character, and its length in one byte.
pub fn short_text(text: &str) -> Vec<u8> {
    let size = u8::try_from(text.len()).unwrap();
    [&[size, 0], text.as_bytes()].concat()
}

/// A text with its length in two bytes.
pub fn text(text: &str) -> Vec<u8> {
    let size = u16::try_from(text.len()).unwrap();
    [&words(&[size]), &[0][..], text.as_bytes()].concat()
}

fn begin(records: &mut OldRecords, kind: u16) {
    let version = words(&[0x0600, kind, 0x0DBB, 0x07CC]);
    records.add(0x0809, &[&version, &[0; 8]]);
}

const FIRST_FONT: [u16; 5] = [200, 0, 0x7FFF, 400, 0];

fn fonts_and_formats(records: &mut OldRecords) {
    // The number 4 is not used, so the last one has the number 5.
    for bold in [false, false, false, false, true] {
        let mut font = FIRST_FONT;
        if bold {
            font[3] = 700;
        }
        // The family is written as Windows has it.
        records.add(
            0x31,
            &[&words(&font), &[0, 0x22, 0, 0], &short_text("Arial")],
        );
    }
    records.add(0x041E, &[&words(&[164]), &text("0.00\\ \"EUR\"")]);
    let mut format = |font: u16, number: u16, flags: u16, used: u8, [above, fill]: [u32; 2]| {
        let start = [&words(&[font, number, flags])[..], &[0x20, 0, 0, used]].concat();
        // The colors of a fill: yellow, or none of its own.
        let colors = if fill == 0 { 0x20C0 } else { 0x2080 | 13 };
        records.add(
            0xE0,
            &[&start, &long(above), &long(fill), &words(&[colors])],
        );
    };
    format(0, 0, 0xFFF5, 0, [0; 2]);
    for _ in 1..15 {
        format(0, 0, 0xFFF5, 0xF4, [0; 2]);
    }
    format(0, 0, 0x0001, 0, [0; 2]);
    // Bold, with a thin line below.
    format(5, 0, 0x0001, 0x68, [0x1000, 64 << 7 | 1 << 26]);
    format(0, 164, 0x0001, 0x04, [0; 2]);
    records.add(0x0293, &[&words(&[0x8000]), &[0, 0xFF]]);
}

/// The start of a rule's format: a yellow fill.
const YELLOW: [u8; 10] = [0xFF, 0xFF, 0x3B, 0x20, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x06];

fn globals() -> OldRecords {
    let mut records = OldRecords::default();
    records.add(0x42, &[&words(&[1200])]);
    records.add(0x3D, &[&words(&[0, 0, 20_000, 10_000, 0x38, 0, 0, 1, 600])]);
    records.add(0x22, &[&words(&[0])]);
    records.add(0x01BA, &[&text("ThisWorkbook")]);
    fonts_and_formats(&mut records);
    records
}

fn links_and_texts() -> OldRecords {
    let mut records = OldRecords::default();
    records.add(0x01AE, &[&words(&[2, 0x0401])]);
    records.add(0x17, &[&words(&[2, 0, 0, 0, 0, 1, 1])]);
    let mut name = |flags: u16, sheet: u16, name: &[u8], tokens: &[u8]| {
        let length = u8::try_from(name.len()).unwrap();
        let size = u16::try_from(tokens.len()).unwrap();
        let start = [
            &words(&[flags])[..],
            &[0, length],
            &words(&[size, 0, sheet]),
        ]
        .concat();
        records.add(0x18, &[&start, &[0; 5], name, tokens]);
    };
    name(0, 0, b"Total", &[&[0x3A][..], &words(&[0, 4, 1])].concat());
    let printed = [&[0x3B][..], &words(&[0, 0, 4, 0, 2])].concat();
    name(0x20, 1, &[6], &printed);
    let filtered = [&[0x3B][..], &words(&[1, 2, 4, 0, 1])].concat();
    name(0x21, 2, &[0x0D], &filtered);
    // No cell in 256 columns, but one in the sheets of later versions.
    name(0, 0, b"TAX2010", &[0x1E, 7, 0]);
    let mut texts = [&long(8)[..], &long(6)].concat();
    for item in ["Item", "Price", "With tax"] {
        texts.extend(text(item));
    }
    // The first letter is bold. The text goes on in another record, with two bytes for each
    // character.
    texts.extend([&words(&[3])[..], &[0x08], &words(&[2]), b"P"].concat());
    let mut rest = [&[1][..], &words(&[u16::from(b'e'), u16::from(b'n')])].concat();
    rest.extend(words(&[0, 5, 1, 0]));
    for item in ["Kind", "Number"] {
        rest.extend(text(item));
    }
    records.add(0xFC, &[&texts]).add(0x3C, &[&rest]);
    records
}

fn row(records: &mut OldRecords, row: u16, columns: u16) {
    let start = words(&[row, 0, columns, 300, 0, 0]);
    records.add(0x0208, &[&start, &long(0x000F_0100)]);
}

/// A cell: its place, its format, and the rest.
fn cell(records: &mut OldRecords, kind: u16, place: [u16; 3], rest: &[&[u8]]) {
    records.add(kind, &[&words(&place), &rest.concat()]);
}

pub fn formula(records: &mut OldRecords, place: [u16; 3], value: f64, tokens: &[u8]) {
    let size = u16::try_from(tokens.len()).unwrap();
    let rest = [&value.to_le_bytes()[..], &[0; 6], &words(&[size]), tokens].concat();
    cell(records, 0x06, place, &[&rest]);
}

/// The box of the note, as the drawing has it.
fn note_box() -> Vec<u8> {
    let atom = |version: u16, kind: u16, data: &[u8]| {
        let size = u32::try_from(data.len()).unwrap();
        [&words(&[version, kind])[..], &long(size), data].concat()
    };
    let shape = atom(
        202 << 4 | 2,
        0xF00A,
        &[&long(1025)[..], &long(0x0A00)].concat(),
    );
    let anchor = atom(0, 0xF010, &words(&[3, 2, 256, 0, 64, 4, 256, 3, 128]));
    atom(0xF, 0xF004, &[shape, anchor, atom(0, 0xF011, &[])].concat())
}

fn add_note(records: &mut OldRecords) {
    records.add(0xEC, &[&note_box()]);
    let common = [&words(&[0x15, 0x12, 0x19, 1, 0x4011])[..], &[0; 12]].concat();
    let note = [&words(&[0x0D, 0x16])[..], &[0; 22]].concat();
    records.add(0x5D, &[&common, &note, &[0; 4]]);
    let start = words(&[0x0212, 0, 0, 0, 0, 11, 16, 0, 0]);
    records.add(0x01B6, &[&start]);
    records.add(0x3C, &[&[0], b"Without tax"]);
    records.add(0x3C, &[&words(&[0, 0, 0, 0, 11, 0, 0, 0])]);
    records.add(0x1C, &[&words(&[1, 1, 0, 1]), &text("Somebody"), &[0]]);
}

fn data() -> OldRecords {
    let mut records = OldRecords::default();
    begin(&mut records, 0x10);
    for (kind, value) in [(0x0D, 1), (0x0C, 100), (0x0F, 1), (0x11, 0), (0x5F, 1)] {
        records.add(kind, &[&words(&[value])]);
    }
    records.add(0x10, &[&0.001_f64.to_le_bytes()]);
    records.add(0x0225, &[&words(&[0, 300])]);
    records.add(0x81, &[&words(&[0x04C1])]);
    records.add(0x14, &[&text("&CPrices")]);
    for (kind, margin) in [(0x26, 0.7), (0x27, 0.7), (0x28, 0.75), (0x29, 0.75)] {
        records.add(kind, &[&f64::to_le_bytes(margin)]);
    }
    let distance = 0.3_f64.to_le_bytes();
    let page = words(&[9, 100, 1, 1, 1, 0, 600, 600]);
    records.add(0xA1, &[&page, &distance, &distance, &words(&[1])]);
    records.add(0x55, &[&words(&[8])]);
    records.add(0x7D, &[&words(&[0, 0, 5120, 15, 2, 0])]);
    records.add(0x0200, &[&long(0), &long(5), &words(&[0, 3, 0])]);
    for (number, columns) in [(0, 3), (1, 3), (2, 3), (4, 3)] {
        row(&mut records, number, columns);
    }
    for column in 0..3_u16 {
        cell(&mut records, 0xFD, [0, column, 16], &[&long(column.into())]);
    }
    cell(&mut records, 0xFD, [1, 0, 15], &[&long(3)]);
    cell(&mut records, 0x0203, [1, 1, 17], &[&1.5_f64.to_le_bytes()]);
    let member = [&[0x01][..], &words(&[1, 2])].concat();
    formula(&mut records, [1, 2, 17], 1.65, &member);
    // `B2*1.1`, one column to the left.
    let left = [&[0x4C][..], &words(&[0, 0xC0FF])].concat();
    let with_tax = [&left[..], &[0x1F], &1.1_f64.to_le_bytes(), &[0x05]].concat();
    let size = u16::try_from(with_tax.len()).unwrap();
    records.add(
        0x04BC,
        &[&words(&[1, 2]), &[2, 2, 0, 2], &words(&[size]), &with_tax],
    );
    cell(&mut records, 0x0204, [2, 0, 15], &[&text("Ink")]);
    cell(&mut records, 0x027E, [2, 1, 17], &[&long(4 << 2 | 2)]);
    formula(&mut records, [2, 2, 17], 4.4, &member);
    cell(&mut records, 0x0205, [4, 0, 15], &[&[1, 0]]);
    let prices = [&[0x25][..], &words(&[1, 2, 0xC001, 0xC001])].concat();
    let sum = [&prices[..], &[0x19, 0x10, 0, 0]].concat();
    formula(&mut records, [4, 1, 15], 5.5, &sum);
    let other = [&[0x5A][..], &words(&[1, 0, 0])].concat();
    let both = [&other[..], &[0x43], &words(&[1, 0]), &[0x03]].concat();
    formula(&mut records, [4, 2, 15], 11.0, &both);
    add_note(&mut records);
    // The first row is frozen.
    records.add(0x023E, &[&words(&[0x07BE, 0, 0, 0x40, 0, 0, 0, 0, 0])]);
    // The column is no use, for the columns are not split.
    records.add(0x41, &[&words(&[0, 1, 1, 64, 2])]);
    records.add(0x1D, &[&[2], &words(&[1, 1, 0, 1, 1, 1]), &[1, 1]]);
    records.add(0xE5, &[&words(&[1, 6, 6, 0, 1])]);
    // Prices over 2 are yellow.
    let prices = words(&[1, 1, 2, 1, 1]);
    records.add(0x01B0, &[&words(&[1, 2]), &prices[2..], &prices]);
    let rule = [&[1, 5][..], &words(&[3, 0]), &YELLOW].concat();
    records.add(0x01B1, &[&rule, &[0x1E, 2, 0]]);
    add_later_rule(&mut records);
    // Between the entries of a list is a zero.
    records.add(
        0x01B2,
        &[&words(&[4, 0, 0, 0, 0]), &long(u32::MAX), &long(1)],
    );
    let nothing = [1, 0, 0, 0];
    let texts = [&nothing[..], &nothing, &nothing, &text("Not for sale")].concat();
    let list = [&[0x17][..], &short_text("Pen\0Ink")].concat();
    let size = u16::try_from(list.len()).unwrap();
    // The second value is no use.
    let second = [&words(&[3, 0])[..], &[0x1E, 0, 0]].concat();
    let formulas = [&words(&[size, 0])[..], &list, &second].concat();
    let flags = long(0x000C_0183);
    records.add(
        0x01BE,
        &[&flags, &texts, &formulas, &words(&[1, 1, 2, 0, 0])],
    );
    add_link(&mut records);
    records.add(0x01BA, &[&text("Sheet1")]);
    let tab = [&words(&[0x0862, 0])[..], &[0; 8], &long(20), &long(10)].concat();
    records.add(0x0862, &[&tab]);
    records.add(0x0A, &[]);
    records
}

/// The start of a record that Excel 2003 leaves alone, with the cells it is for.
fn later(kind: u16, cells: [u16; 4]) -> Vec<u8> {
    words(&[&[kind, 1][..], &cells].concat())
}

/// Bars in the cells with taxes, which only later versions know.
fn add_later_rule(records: &mut OldRecords) {
    let cells = [1, 2, 2, 2];
    let ranges = words(&[&[1][..], &cells].concat());
    let group = [&words(&[1, 4])[..], &words(&cells), &ranges].concat();
    records.add(0x0879, &[&later(0x0879, cells), &group]);
    let no_format = [&long(0)[..], &[0; 2]].concat();
    let start = [&[4, 0][..], &[0; 4], &no_format, &[0; 2]].concat();
    // Its place among the rules, and its template.
    let place = [&[0][..], &words(&[2, 0]), &[16], &[0; 16]].concat();
    let blue = [&long(2)[..], &[0x63, 0x8E, 0xC6, 0xFF], &[0; 8]].concat();
    let bar = [&[0, 0, 0, 0, 10, 90][..], &blue].concat();
    let ends = [2, 0, 0, 3, 0, 0];
    records.add(
        0x087A,
        &[&later(0x087A, cells), &start, &place, &bar, &ends],
    );
}

fn add_link(records: &mut OldRecords) {
    const LINK: [u8; 16] = [
        0xD0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B, 0xA9,
        0x0B,
    ];
    const ADDRESS: [u8; 16] = [
        0xE0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B, 0xA9,
        0x0B,
    ];
    let wide = |text: &str| words(&text.encode_utf16().chain([0]).collect::<Vec<_>>());
    let cell = words(&[4, 4, 0, 0]);
    let address = wide("https://example.com/shop");
    let size = u32::try_from(address.len()).unwrap();
    let link = [&LINK[..], &long(2), &long(3), &ADDRESS, &long(size)].concat();
    records.add(0x01B8, &[&cell, &link, &address]);
    let hint = [words(&[0x0800]), cell, wide("To the shop")].concat();
    records.add(0x0800, &[&hint]);
}

fn second_sheet() -> OldRecords {
    let mut records = OldRecords::default();
    begin(&mut records, 0x10);
    records.add(0x9D, &[&words(&[2])]);
    // Kinds that are `x`, or that begin with `y`.
    let texts = [("x", 1), ("y*", 0)];
    let condition = |(text, is_exact): (&str, u8)| {
        let size = u8::try_from(text.len()).unwrap();
        [&[6, 2][..], &[0; 4], &[size, is_exact, 0, 0]].concat()
    };
    let conditions = texts.map(condition).concat();
    records.add(0x9E, &[&words(&[0, 1]), &conditions, b"\0x", b"\0y*"]);
    records.add(0x0200, &[&long(0), &long(5), &words(&[0, 2, 0])]);
    row(&mut records, 0, 1);
    let prices = [&[0x3B][..], &words(&[0, 1, 2, 1, 1])].concat();
    let sum = [&prices[..], &[0x19, 0x10, 0, 0]].concat();
    formula(&mut records, [0, 0, 15], 5.5, &sum);
    for (number, text) in [(0, 4), (1, 5)] {
        cell(&mut records, 0xFD, [2, number, 15], &[&long(text)]);
    }
    cell(&mut records, 0x0204, [3, 0, 15], &[&text("x")]);
    cell(&mut records, 0x0204, [4, 0, 15], &[&text("yes")]);
    records.add(0x023E, &[&words(&[0x00B6, 0, 0, 0x40, 0, 0, 0, 0, 0])]);
    records.add(0x0A, &[]);
    records
}

/// The parts of the workbook, some of which a test can change.
pub struct OldSample {
    pub globals: OldRecords,
    pub links_and_texts: OldRecords,
    pub sheets: [OldRecords; 2],
    /// What stands beside the workbook.
    pub companions: Vec<(String, CompoundItem)>,
}

impl Default for OldSample {
    fn default() -> Self {
        Self {
            globals: globals(),
            links_and_texts: links_and_texts(),
            sheets: [data(), second_sheet()],
            companions: Vec::new(),
        }
    }
}

impl OldSample {
    /// The records of the whole workbook. Those of `start` follow the first one.
    pub fn stream(&self, start: &OldRecords) -> Vec<u8> {
        let mut records = OldRecords::default();
        begin(&mut records, 0x05);
        records.0.extend(&start.0);
        records.0.extend(&self.globals.0);
        let mut listed = Vec::new();
        for ((name, is_hidden), sheet) in [("Data", 0), ("Two words", 1)].iter().zip(&self.sheets) {
            listed.push(records.0.len() + 4);
            let is_chart = sheet.0.get(6) == Some(&0x20);
            let kind = if is_chart { 2 } else { 0 };
            records.add(0x85, &[&[0; 4], &[*is_hidden, kind], &short_text(name)]);
        }
        records.0.extend(&self.links_and_texts.0);
        records.add(0x0A, &[]);
        for (sheet, listed) in self.sheets.iter().zip(listed) {
            let place = u32::try_from(records.0.len()).unwrap();
            records.0[listed..listed + 4].copy_from_slice(&long(place));
            records.0.extend(&sheet.0);
        }
        records.0
    }

    pub fn file(&self) -> Vec<u8> {
        self.file_with(self.stream(&OldRecords::default()))
    }

    pub fn file_with(&self, stream: Vec<u8>) -> Vec<u8> {
        let workbook = ("Workbook".to_string(), CompoundItem::Stream(stream));
        let mut items = vec![workbook];
        items.extend(self.companions.iter().cloned());
        write_compound_file(items).unwrap()
    }

    /// The file, encrypted the way that Excel 2002 and 2003 offer.
    pub fn encrypted_file(&self, password: &str) -> Vec<u8> {
        const SALT: [u8; 16] = *b"a salt of a test";
        let sha1 = |data: &[u8]| Sha1::digest(data).to_vec();
        let password = words(&password.encode_utf16().collect::<Vec<_>>());
        let base = sha1(&[&SALT[..], &password].concat());
        let key = |block: u32| sha1(&[&base[..], &long(block)].concat())[..16].to_vec();
        let verifier = *b"what is verified";
        let checked = [&verifier[..], &sha1(&verifier)].concat();
        let checked = mixed(&key(0), &checked);
        let provider = words(&"A provider".encode_utf16().chain([0]).collect::<Vec<_>>());
        let header = [4, 0, 0x6801, 0x8004, 128, 1, 0, 0].map(long).concat();
        let size = u32::try_from(header.len() + provider.len()).unwrap();
        let mut start = OldRecords::default();
        start.add(
            0x2F,
            &[
                &words(&[1, 4, 2]),
                &long(4),
                &long(size),
                &header,
                &provider,
                &long(16),
                &SALT,
                &checked[..16],
                &long(20),
                &checked[16..],
            ],
        );
        let encrypt = |stream: &mut Vec<u8>| encrypt(stream, &key);
        let mut stream = self.stream(&start);
        encrypt(&mut stream);
        let mut sample = Self {
            companions: self.companions.clone(),
            ..Self::default()
        };
        for (name, item) in &mut sample.companions {
            // The data of pivot tables.
            if let ("_SX_DB_CUR", CompoundItem::Storage(storage)) = (name.as_str(), item) {
                for (_, item) in &mut storage.items {
                    if let CompoundItem::Stream(stream) = item {
                        encrypt(stream);
                    }
                }
            }
        }
        sample.file_with(stream)
    }
}

/// Encrypts the data of the records in a stream. Each 1,024 bytes have a key of their own.
fn encrypt(stream: &mut [u8], key: &impl Fn(u32) -> Vec<u8>) {
    let blocks = u32::try_from(stream.len().div_ceil(1024)).unwrap();
    let mask = (0..blocks).flat_map(|block| mixed(&key(block), &[0; 1024]));
    let mask = mask.collect::<Vec<_>>();
    let mut place = 0;
    while place < stream.len() {
        let number = |at: usize| u16::from_le_bytes([stream[at], stream[at + 1]]);
        let (kind, size) = (number(place), usize::from(number(place + 2)));
        // How much of the record stays as it is.
        let readable = match kind {
            0x0809 | 0x2F => size,
            0x85 => 4,
            _ => 0,
        };
        for at in place + 4 + readable..place + 4 + size {
            stream[at] ^= mask[at];
        }
        place += 4 + size;
    }
}

/// Data mixed with the bytes that belong to a key (RC4).
fn mixed(key: &[u8], data: &[u8]) -> Vec<u8> {
    let mut state = (0..=255).collect::<Vec<u8>>();
    let mut other = 0_u8;
    for index in 0..256 {
        let part = key[index % key.len()];
        other = other.wrapping_add(state[index]).wrapping_add(part);
        state.swap(index, other.into());
    }
    let (mut first, mut second) = (0_u8, 0_u8);
    let next = |byte: &u8| {
        first = first.wrapping_add(1);
        second = second.wrapping_add(state[usize::from(first)]);
        state.swap(first.into(), second.into());
        let place = state[usize::from(first)].wrapping_add(state[usize::from(second)]);
        byte ^ state[usize::from(place)]
    };
    data.iter().map(next).collect()
}
