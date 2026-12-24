//! A small workbook in the binary format of Excel, record by record. The tests of the runtime
//! use it too.
//!
//! | `Data`    | A         | B              | C                                |
//! |-----------|-----------|----------------|----------------------------------|
//! | 1         | Item      | Price          | With tax                         |
//! | 2         | Pen       | 1.5            | `=B2*1.1`                        |
//! | 3         | Ink       | 4              | `=B3*1.1`                        |
//! | 5         | TRUE      | `=SUM(B2:B3)`  | `='Two words'!$A$1+Total`        |
//!
//! `Two words`, which is hidden, has `=SUM(Prices[Price])` in A1.

use office_opc::{OpcPackage, OpcPart};
use std::fmt::Write as _;

/// The records of a part.
#[derive(Default)]
pub struct Records(Vec<u8>);

impl Records {
    pub fn add(&mut self, kind: u16, data: &[&[u8]]) -> &mut Self {
        let data = data.concat();
        if kind < 0x80 {
            self.0.push(u8::try_from(kind).unwrap());
        } else {
            self.0.push(u8::try_from(kind & 0x7F).unwrap() | 0x80);
            self.0.push(u8::try_from(kind >> 7).unwrap());
        }
        let mut size = data.len();
        while size >= 0x80 {
            self.0.push(u8::try_from(size & 0x7F).unwrap() | 0x80);
            size >>= 7;
        }
        self.0.push(u8::try_from(size).unwrap());
        self.0.extend(data);
        self
    }

    pub fn into_bytes(self) -> Vec<u8> {
        self.0
    }
}

pub fn text(text: &str) -> Vec<u8> {
    let units = text.encode_utf16().collect::<Vec<_>>();
    let mut bytes = u32::try_from(units.len()).unwrap().to_le_bytes().to_vec();
    bytes.extend(units.iter().flat_map(|unit| unit.to_le_bytes()));
    bytes
}

pub fn words(numbers: &[u16]) -> Vec<u8> {
    numbers
        .iter()
        .flat_map(|number| number.to_le_bytes())
        .collect()
}

pub fn numbers(numbers: &[u32]) -> Vec<u8> {
    numbers
        .iter()
        .flat_map(|number| number.to_le_bytes())
        .collect()
}

/// A formula with its tokens and no extra values.
fn formula(tokens: &[&[u8]]) -> Vec<u8> {
    let tokens = tokens.concat();
    let size = numbers(&[u32::try_from(tokens.len()).unwrap()]);
    [size, tokens, numbers(&[0])].concat()
}

const NONE: u32 = u32::MAX;
const NO_TEXT: [u8; 4] = [0xFF; 4];
const AUTOMATIC: [u8; 8] = [0, 0, 0, 0, 0, 0, 0, 0xFF];

fn workbook() -> Vec<u8> {
    let mut records = Records::default();
    records.add(131, &[]);
    records.add(
        153,
        &[&numbers(&[0x1_0020, 124_226]), &text("ThisWorkbook")],
    );
    records.add(135, &[]);
    records.add(
        158,
        &[&numbers(&[0, 0, 20_000, 10_000, 600, 0, 0]), &[0x78]],
    );
    records.add(136, &[]);
    records.add(143, &[]);
    records.add(156, &[&numbers(&[0, 1]), &text("rId1"), &text("Data")]);
    records.add(156, &[&numbers(&[1, 2]), &text("rId2"), &text("Two words")]);
    records.add(144, &[]);
    records.add(353, &[]);
    records.add(357, &[]);
    records.add(362, &[&numbers(&[2, 0, 0, 0, 0, 1, 1])]);
    records.add(354, &[]);
    let total = formula(&[&[0x3A], &words(&[0]), &numbers(&[4]), &words(&[1])]);
    let start = [&numbers(&[0])[..], &[0], &numbers(&[NONE])].concat();
    records.add(39, &[&start, &text("Total"), &total, &text("All prices")]);
    let printed = formula(&[&[0x3B], &words(&[0]), &numbers(&[0, 4]), &words(&[0, 2])]);
    let start = [&numbers(&[0x20])[..], &[0], &numbers(&[0])].concat();
    records.add(39, &[&start, &text("Print_Area"), &printed, &NO_TEXT]);
    records.add(
        157,
        &[
            &numbers(&[191_029, 1, 100]),
            &0.001_f64.to_le_bytes(),
            &numbers(&[1]),
            &words(&[0x4D]),
        ],
    );
    records.add(132, &[]);
    records.0
}

/// A cell: its column, its format, and the rest.
fn cell(records: &mut Records, kind: u16, column: u32, format: u32, rest: &[&[u8]]) {
    records.add(kind, &[&numbers(&[column, format]), &rest.concat()]);
}

fn row(records: &mut Records, row: u32, last_column: u32) {
    let spans = numbers(&[1, 0, last_column]);
    records.add(
        0,
        &[&numbers(&[row, 0]), &words(&[300]), &[0, 0, 0], &spans],
    );
}

fn data() -> Vec<u8> {
    let mut records = Records::default();
    records.add(129, &[]);
    let red = [0x05, 0xFF, 0, 0, 0xFF, 0, 0, 0xFF];
    records.add(
        147,
        &[
            &[0xC9, 0x04, 0x02],
            &red,
            &numbers(&[NONE, NONE]),
            &text("Sheet1"),
        ],
    );
    records.add(148, &[&numbers(&[0, 6, 0, 2])]);
    // The first row is frozen.
    records.add(133, &[]);
    records.add(
        137,
        &[
            &words(&[0x03DC]),
            &numbers(&[0, 0, 0, 0x40]),
            &words(&[120, 0, 0, 0]),
            &numbers(&[0]),
        ],
    );
    records.add(
        151,
        &[
            &0_f64.to_le_bytes(),
            &1_f64.to_le_bytes(),
            &numbers(&[1, 0, 2]),
            &[3],
        ],
    );
    records.add(152, &[&numbers(&[2, 1, 1, 0, 1, 1, 1, 1, 1])]);
    records.add(138, &[]).add(134, &[]);
    records.add(485, &[&numbers(&[NONE]), &words(&[8, 300, 0]), &[0, 0]]);
    records.add(390, &[]);
    records.add(60, &[&numbers(&[0, 0, 5120, 0]), &words(&[2])]);
    records.add(391, &[]);

    records.add(145, &[]);
    row(&mut records, 0, 2);
    for column in 0..3 {
        cell(&mut records, 7, column, 1, &[&numbers(&[column])]);
    }
    let member = [
        &numbers(&[5])[..],
        &[0x01],
        &numbers(&[1]),
        &numbers(&[4]),
        &numbers(&[2]),
    ];
    row(&mut records, 1, 2);
    cell(&mut records, 7, 0, 0, &[&numbers(&[3])]);
    cell(&mut records, 5, 1, 2, &[&1.5_f64.to_le_bytes()]);
    cell(
        &mut records,
        9,
        2,
        2,
        &[&1.65_f64.to_le_bytes(), &words(&[0]), &member.concat()],
    );
    let left = [&[0x4C][..], &numbers(&[0]), &words(&[0xFFFF])].concat();
    let with_tax = formula(&[&left, &[0x1F], &1.1_f64.to_le_bytes(), &[0x05]]);
    records.add(427, &[&numbers(&[1, 2, 2, 2]), &with_tax]);
    row(&mut records, 2, 2);
    cell(&mut records, 6, 0, 0, &[&text("Ink")]);
    cell(&mut records, 2, 1, 2, &[&numbers(&[4 << 2 | 2])]);
    cell(
        &mut records,
        9,
        2,
        2,
        &[&4.4_f64.to_le_bytes(), &words(&[0]), &member.concat()],
    );
    row(&mut records, 4, 2);
    cell(&mut records, 4, 0, 0, &[&[1]]);
    let prices = [&[0x25][..], &numbers(&[1, 2]), &words(&[0xC001, 0xC001])].concat();
    let sum = formula(&[&prices, &[0x19, 0x10, 0, 0]]);
    cell(
        &mut records,
        9,
        1,
        0,
        &[&5.5_f64.to_le_bytes(), &words(&[0]), &sum],
    );
    let other = [&[0x5A][..], &words(&[1]), &numbers(&[0]), &words(&[0])].concat();
    let both = formula(&[&other, &[0x43], &numbers(&[1]), &[0x03]]);
    cell(
        &mut records,
        9,
        2,
        0,
        &[&11_f64.to_le_bytes(), &words(&[0]), &both],
    );
    records.add(146, &[]);

    records.add(177, &[&numbers(&[1])]);
    records.add(176, &[&numbers(&[6, 6, 0, 1])]);
    records.add(178, &[]);
    // Prices over 2 are shown with the first format.
    records.add(461, &[&numbers(&[1, 0, 1, 1, 2, 1, 1])]);
    let two = formula(&[&[0x1E, 2, 0]]);
    records.add(
        463,
        &[
            &numbers(&[1, 0, 0, 1, 5, 0, 0]),
            &words(&[0]),
            &numbers(&[11, 0, 0]),
            &NO_TEXT,
            &two,
        ],
    );
    records.add(464, &[]).add(462, &[]);
    records.add(573, &[&words(&[0]), &numbers(&[0, 0, 0, 1])]);
    let list = [&[0x17][..], &words(&[7]), &text("Pen,Ink")[4..]].concat();
    records.add(
        64,
        &[
            &numbers(&[0x000C_0103, 1, 1, 2, 0, 0]),
            &NO_TEXT,
            &text("Not for sale"),
            &NO_TEXT,
            &NO_TEXT,
            &formula(&[&list]),
            &formula(&[]),
        ],
    );
    records.add(574, &[]);
    let nothing = text("");
    let link = [&nothing[..], &text("To the shop"), &nothing].concat();
    records.add(494, &[&numbers(&[4, 4, 0, 0]), &text("rId3"), &link]);
    let margins = [0.7, 0.7, 0.75, 0.75, 0.3, 0.3].map(f64::to_le_bytes);
    records.add(476, &[&margins.concat()]);
    records.add(
        478,
        &[
            &numbers(&[9, 100, 600, 600, 1, 1, 1, 1]),
            &words(&[2]),
            &NO_TEXT,
        ],
    );
    records.add(479, &[&words(&[0xC]), &text("&CPrices"), &[0xFF; 20]]);
    records.add(480, &[]);
    records.add(551, &[&text("rId2")]);
    records.add(660, &[&numbers(&[1])]);
    records.add(661, &[&text("rId4")]);
    records.add(662, &[]);
    records.add(130, &[]);
    records.0
}

fn second_sheet() -> Vec<u8> {
    let mut records = Records::default();
    records.add(129, &[]);
    records.add(145, &[]);
    row(&mut records, 0, 0);
    let mut column = vec![0x18, 0x19];
    column.extend(words(&[0, 1]));
    column.extend(numbers(&[1]));
    column.extend(words(&[1, 1]));
    let sum = formula(&[&column, &[0x42, 1, 4, 0]]);
    cell(
        &mut records,
        9,
        0,
        0,
        &[&5.5_f64.to_le_bytes(), &words(&[0]), &sum],
    );
    records.add(146, &[]).add(130, &[]);
    records.0
}

fn table() -> Vec<u8> {
    let mut records = Records::default();
    let no_formats = numbers(&[NONE; 6]);
    records.add(
        343,
        &[
            &numbers(&[0, 2, 0, 2, 0, 1, 1, 0, 0]),
            &no_formats,
            &numbers(&[0]),
            &text("Prices"),
            &text("Prices"),
            &NO_TEXT.repeat(4),
        ],
    );
    records.add(161, &[&numbers(&[0, 2, 0, 2])]).add(162, &[]);
    records.add(345, &[&numbers(&[3])]);
    for (id, name) in (1..).zip(["Item", "Price", "With tax"]) {
        records.add(
            347,
            &[
                &numbers(&[id, 0, NONE, NONE, NONE, 0]),
                &NO_TEXT,
                &text(name),
                &NO_TEXT.repeat(4),
            ],
        );
        records.add(348, &[]);
    }
    records.add(346, &[]);
    records.add(513, &[&words(&[4]), &text("TableStyleMedium2")]);
    records.add(344, &[]);
    records.0
}

fn comments() -> Vec<u8> {
    let mut records = Records::default();
    records.add(628, &[]).add(630, &[]);
    records.add(632, &[&text("Somebody")]);
    records.add(631, &[]).add(633, &[]);
    records.add(635, &[&numbers(&[0, 1, 1, 1, 1]), &[0; 16]]);
    records.add(637, &[&[0], &text("Without tax")]);
    records.add(636, &[]).add(634, &[]).add(629, &[]);
    records.0
}

fn texts() -> Vec<u8> {
    let mut records = Records::default();
    records.add(159, &[&numbers(&[4, 4])]);
    for item in ["Item", "Price", "With tax"] {
        records.add(19, &[&[0], &text(item)]);
    }
    // The first letter is bold.
    let run = [numbers(&[1]), words(&[0, 1])].concat();
    let rest = words(&[1, 0]);
    let runs = [&numbers(&[2])[..], &run[4..], &rest].concat();
    records.add(19, &[&[1], &text("Pen"), &runs]);
    records.add(160, &[]);
    records.0
}

fn styles() -> Vec<u8> {
    let mut records = Records::default();
    records.add(278, &[]);
    records.add(615, &[&numbers(&[1])]);
    records.add(44, &[&words(&[164]), &text("0.00\\ \"EUR\"")]);
    records.add(616, &[]);
    records.add(611, &[&numbers(&[2])]);
    for weight in [400, 700] {
        let theme_color = [0x07, 1, 0, 0, 0, 0, 0, 0xFF];
        let sizes = words(&[220, 0, weight, 0]);
        records.add(
            43,
            &[&sizes, &[0, 2, 0, 0], &theme_color, &[2], &text("Calibri")],
        );
    }
    records.add(612, &[]);
    records.add(603, &[&numbers(&[2])]);
    for pattern in [0, 17] {
        records.add(
            45,
            &[&numbers(&[pattern]), &AUTOMATIC, &AUTOMATIC, &[0; 48]],
        );
    }
    records.add(604, &[]);
    records.add(613, &[&numbers(&[1])]);
    records.add(46, &[&[0; 51]]);
    records.add(614, &[]);
    let format = |parent, number, font, flags| {
        [
            words(&[parent, number, font, 0, 0]),
            vec![0, 0],
            numbers(&[flags]),
        ]
        .concat()
    };
    records.add(626, &[&numbers(&[1])]);
    records
        .add(47, &[&format(u16::MAX, 0, 0, 0x1010)])
        .add(627, &[]);
    records.add(617, &[&numbers(&[3])]);
    records.add(47, &[&format(0, 0, 0, 0x1010)]);
    records.add(47, &[&format(0, 0, 1, 0x0002_1012)]);
    records.add(47, &[&format(0, 164, 0, 0x0001_1010)]);
    records.add(618, &[]);
    records.add(619, &[&numbers(&[1])]);
    records.add(
        48,
        &[&numbers(&[0]), &words(&[1]), &[0, 0], &text("Normal")],
    );
    records.add(620, &[]);
    records.add(505, &[&numbers(&[1])]);
    let yellow = [0x05, 0xFF, 0, 0, 0xFF, 0xFF, 0, 0xFF];
    records.add(507, &[&words(&[0, 0, 1, 2, 12]), &yellow]);
    records.add(506, &[]);
    records.add(279, &[]);
    records.0
}

fn relationships(list: &[(&str, &str)]) -> Vec<u8> {
    let mut xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#
        .to_string();
    for (id, (kind, target)) in (1..).zip(list) {
        let mode = if target.contains("://") {
            r#" TargetMode="External""#
        } else {
            ""
        };
        write!(
            xml,
            r#"<Relationship Id="rId{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"{mode}/>"#
        )
        .unwrap();
    }
    xml.push_str("</Relationships>");
    xml.into_bytes()
}

const NOTE_BOX: &str = r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype><v:shape id="_x0000_s1025" type="#_x0000_t202" style="position:absolute;margin-left:100pt;margin-top:10pt;width:100pt;height:50pt;z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>2, 15, 0, 2, 4, 15, 3, 16</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>"##;

/// The workbook, with another version of some of its parts.
pub fn sample_with(others: &[(&str, Vec<u8>)]) -> OpcPackage {
    const RELATIONSHIPS: &str = "application/vnd.openxmlformats-package.relationships+xml";
    const CONTENT_TYPES: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
    const VML: &str = "application/vnd.openxmlformats-officedocument.vmlDrawing";
    let root = relationships(&[("officeDocument", "xl/workbook.bin")]);
    let of_workbook = relationships(&[
        ("worksheet", "worksheets/sheet1.bin"),
        ("worksheet", "worksheets/sheet2.bin"),
        ("styles", "styles.bin"),
        ("sharedStrings", "sharedStrings.bin"),
    ]);
    let of_sheet = relationships(&[
        ("comments", "../comments1.bin"),
        ("vmlDrawing", "../drawings/vmlDrawing1.vml"),
        ("hyperlink", "https://example.com/shop"),
        ("table", "../tables/table1.bin"),
    ]);
    let excel = |kind: &str| format!("application/vnd.ms-excel.{kind}");
    let parts = [
        ("_rels/.rels", RELATIONSHIPS.to_string(), root),
        (
            "xl/workbook.bin",
            excel("sheet.binary.macroEnabled.main"),
            workbook(),
        ),
        (
            "xl/_rels/workbook.bin.rels",
            RELATIONSHIPS.to_string(),
            of_workbook,
        ),
        ("xl/worksheets/sheet1.bin", excel("worksheet"), data()),
        (
            "xl/worksheets/_rels/sheet1.bin.rels",
            RELATIONSHIPS.to_string(),
            of_sheet,
        ),
        (
            "xl/worksheets/sheet2.bin",
            excel("worksheet"),
            second_sheet(),
        ),
        ("xl/styles.bin", excel("styles"), styles()),
        ("xl/sharedStrings.bin", excel("sharedStrings"), texts()),
        ("xl/comments1.bin", excel("comments"), comments()),
        ("xl/tables/table1.bin", excel("table"), table()),
        (
            "xl/drawings/vmlDrawing1.vml",
            VML.to_string(),
            NOTE_BOX.as_bytes().to_vec(),
        ),
    ];
    let mut types = format!(
        r#"<Types xmlns="{CONTENT_TYPES}"><Default Extension="rels" ContentType="{RELATIONSHIPS}"/>"#
    );
    for (name, content_type, _) in parts.iter().filter(|part| part.1 != RELATIONSHIPS) {
        write!(
            types,
            r#"<Override PartName="/{name}" ContentType="{content_type}"/>"#
        )
        .unwrap();
    }
    types.push_str("</Types>");
    let part = |name: &str, content_type, bytes| OpcPart {
        name: name.to_string(),
        content_type,
        compression: Default::default(),
        bytes,
    };
    let mut all = vec![part("[Content_Types].xml", None, types.into_bytes().into())];
    for (name, content_type, bytes) in parts {
        let other = others.iter().find(|other| other.0 == name);
        let bytes = other.map_or(bytes, |other| other.1.clone());
        all.push(part(name, Some(content_type), bytes.into()));
    }
    OpcPackage::try_new(all).unwrap()
}

pub fn sample() -> OpcPackage {
    sample_with(&[])
}
