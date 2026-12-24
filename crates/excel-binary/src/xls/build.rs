//! What the old format becomes: the parts of an `.xlsb` package, record by record. The rest of
//! this crate translates those.

use crate::records::Range;
use crate::xlsb::package::{Relationship, content_types_part, relationships_part};
use office_common::OmResult;
use office_opc::{CompressionMethod, OpcPackage, OpcPart};

/// The records of a part ([MS-XLSB] 2.1.4).
#[derive(Debug, Default, Clone)]
pub(super) struct Records(Vec<u8>);

impl Records {
    /// Adds a record without data.
    pub fn mark(&mut self, kind: u16) -> &mut Self {
        self.add(kind, &Bytes::default())
    }

    pub fn add(&mut self, kind: u16, data: &Bytes) -> &mut Self {
        let [low, high] = [kind & 0x7F, kind >> 7].map(|half| half.to_le_bytes()[0]);
        if high == 0 {
            self.0.push(low);
        } else {
            self.0.extend([low | 0x80, high]);
        }
        let mut size = data.0.len();
        loop {
            let byte = (size & 0x7F).to_le_bytes()[0];
            size >>= 7;
            self.0.push(if size == 0 { byte } else { byte | 0x80 });
            if size == 0 {
                break;
            }
        }
        self.0.extend_from_slice(&data.0);
        self
    }

    pub fn append(&mut self, records: Records) -> &mut Self {
        self.0.extend(records.0);
        self
    }

    pub fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    pub fn into_bytes(self) -> Vec<u8> {
        self.0
    }
}

/// The data of a record, value by value.
#[derive(Debug, Default, Clone, PartialEq, Eq, PartialOrd, Ord)]
pub(super) struct Bytes(pub Vec<u8>);

impl Bytes {
    pub fn u8(mut self, value: u8) -> Self {
        self.0.push(value);
        self
    }

    pub fn u16(self, value: u16) -> Self {
        self.bytes(&value.to_le_bytes())
    }

    pub fn u32(self, value: impl Into<u32>) -> Self {
        self.bytes(&value.into().to_le_bytes())
    }

    pub fn i32(self, value: i32) -> Self {
        self.bytes(&value.to_le_bytes())
    }

    pub fn f64(self, value: f64) -> Self {
        self.bytes(&value.to_le_bytes())
    }

    pub fn bytes(mut self, bytes: &[u8]) -> Self {
        self.0.extend_from_slice(bytes);
        self
    }

    pub fn count(self, count: usize) -> Self {
        self.u32(u32::try_from(count).unwrap_or(u32::MAX))
    }

    /// Characters without their number.
    pub fn characters(mut self, text: &str) -> Self {
        self.0
            .extend(text.encode_utf16().flat_map(u16::to_le_bytes));
        self
    }

    /// A text after its length.
    pub fn text(self, text: &str) -> Self {
        self.count(text.encode_utf16().count()).characters(text)
    }

    pub fn optional_text(self, text: Option<&str>) -> Self {
        match text {
            Some(text) => self.text(text),
            None => self.bytes(&[0xFF; 4]),
        }
    }

    pub fn range(self, range: Range) -> Self {
        self.u32(range.first_row)
            .u32(range.last_row)
            .u32(range.first_column)
            .u32(range.last_column)
    }

    pub fn ranges(self, ranges: &[Range]) -> Self {
        let this = self.count(ranges.len());
        ranges.iter().fold(this, |this, range| this.range(*range))
    }

    /// Tokens and extra values, each after their length.
    pub fn formula(self, formula: &super::formula::Widened) -> Self {
        self.count(formula.tokens.len())
            .bytes(&formula.tokens)
            .count(formula.extra.len())
            .bytes(&formula.extra)
    }
}

const RELATIONSHIPS: &str = crate::xml::RELATIONSHIPS;

struct Part {
    name: String,
    content_type: &'static str,
    bytes: Vec<u8>,
    relationships: Vec<Relationship>,
}

/// A package that is put together.
#[derive(Default)]
pub(super) struct Package {
    root: Vec<Relationship>,
    parts: Vec<Part>,
}

fn relate(list: &mut Vec<Relationship>, kind: &str, target: String, is_external: bool) -> String {
    let id = format!("rId{}", list.len() + 1);
    let kind = if kind.contains('/') {
        kind.to_string()
    } else {
        format!("{RELATIONSHIPS}/{kind}")
    };
    list.push(Relationship::new(id.clone(), kind, target, is_external));
    id
}

impl Package {
    /// Adds a part and gives its number.
    pub fn add(&mut self, name: String, content_type: &'static str, bytes: Vec<u8>) -> usize {
        self.parts.push(Part {
            name,
            content_type,
            bytes,
            relationships: Vec::new(),
        });
        self.parts.len() - 1
    }

    pub fn set_bytes(&mut self, part: usize, bytes: Vec<u8>) {
        self.parts[part].bytes = bytes;
    }

    /// Lets the package itself lead to a part.
    pub fn relate_root(&mut self, kind: &str, target: usize) {
        let target = self.parts[target].name.clone();
        relate(&mut self.root, kind, target, false);
    }

    /// Lets a part lead to another one, and gives the name of the relationship.
    pub fn relate(&mut self, part: usize, kind: &str, target: usize) -> String {
        let target = format!("/{}", self.parts[target].name);
        relate(&mut self.parts[part].relationships, kind, target, false)
    }

    /// Lets a part lead out of the package.
    pub fn relate_out(&mut self, part: usize, kind: &str, target: &str) -> String {
        let list = &mut self.parts[part].relationships;
        relate(list, kind, target.to_string(), true)
    }

    /// Lets a part lead to a place in the workbook, such as `#Sheet1!A1`.
    pub fn relate_place(&mut self, part: usize, kind: &str, place: &str) -> String {
        let list = &mut self.parts[part].relationships;
        relate(list, kind, place.to_string(), false)
    }

    pub fn finish(self) -> OmResult<OpcPackage> {
        let mut parts = Vec::new();
        let part = |name: String, content_type: Option<&str>, bytes: Vec<u8>| OpcPart {
            name,
            content_type: content_type.map(str::to_string),
            compression: CompressionMethod::Deflated,
            bytes: bytes.into(),
        };
        let plumbing = "application/vnd.openxmlformats-package.relationships+xml";
        parts.push(part(
            "_rels/.rels".to_string(),
            Some(plumbing),
            relationships_part(&self.root),
        ));
        for Part {
            name,
            content_type,
            bytes,
            relationships,
        } in self.parts
        {
            if !relationships.is_empty() {
                let (folder, file) = name.rsplit_once('/').unwrap_or(("", &name));
                let name = format!("{folder}/_rels/{file}.rels");
                let bytes = relationships_part(&relationships);
                parts.push(part(name, Some(plumbing), bytes));
            }
            parts.push(part(name, Some(content_type), bytes));
        }
        let types = content_types_part(&parts);
        parts.insert(0, part("[Content_Types].xml".to_string(), None, types));
        OpcPackage::try_new(parts)
    }
}
