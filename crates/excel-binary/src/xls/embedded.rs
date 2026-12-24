//! Objects of other applications and ActiveX controls. Their data stand beside the workbook: each
//! object has a storage of its own, and controls mostly share a stream.

use super::build::{Bytes, Package, Records};
use super::formula::Widened;
use super::objects::{Embedded, Object, object};
use crate::records::Values;
use crate::xlsb::kind as new;
use crate::xml::{RELATIONSHIPS, Xml};
use office_opc::{CompoundFile, CompoundItem, CompoundStorage, write_compound_file};
use std::collections::BTreeMap;

/// Bits of the flags that a picture has.
pub(super) const IS_ICON: u16 = 1 << 3;
pub(super) const IS_CONTROL: u16 = 1 << 4;
pub(super) const IS_IN_STREAM: u16 = 1 << 5;
pub(super) const IS_CAMERA: u16 = 1 << 7;
const LOADS_ITSELF: u16 = 1 << 9;

const CONTROLS: &str = "http://schemas.microsoft.com/office/2006/activeX";
/// The names of controls have at most this many characters.
const MAX_NAME: usize = 32;

/// The data that stand beside the workbook.
#[derive(Debug, Default)]
pub(super) struct Companions {
    controls: Vec<u8>,
    objects: BTreeMap<u32, CompoundStorage>,
}

impl Companions {
    /// Reads them, and says whether some are damaged.
    pub fn read(file: &CompoundFile<'_>) -> (Self, bool) {
        let mut is_damaged = false;
        let controls = file.stream("Ctls").unwrap_or_else(|_| {
            is_damaged = true;
            None
        });
        let mut objects = BTreeMap::new();
        for name in file.storage_names() {
            let number = name.strip_prefix("MBD");
            let number = number.and_then(|number| u32::from_str_radix(number, 16).ok());
            let Some(number) = number else {
                continue;
            };
            match file.storage(&[name]) {
                Ok(Some(storage)) => {
                    objects.insert(number, storage);
                }
                _ => is_damaged = true,
            }
        }
        let companions = Self {
            controls: controls.unwrap_or_default(),
            objects,
        };
        (companions, is_damaged)
    }
}

/// The name of the program that made an object, as the object itself has it ([MS-OLEDS] 2.3.8).
fn program_of(storage: &CompoundStorage) -> Option<String> {
    let mut items = storage.items.iter();
    let (_, item) = items.find(|(name, _)| name == "\u{1}CompObj")?;
    let CompoundItem::Stream(data) = item else {
        return None;
    };
    let mut values = Values::new(data);
    values.skip(28).ok()?;
    let size = values.u32().ok()? as usize;
    values.skip(size).ok()?;
    match values.u32().ok()? {
        0 => {}
        u32::MAX | 0xFFFF_FFFE => values.skip(4).ok()?,
        size => values.skip(size as usize).ok()?,
    }
    let size = values.u32().ok()? as usize;
    let name = values.take(size).ok()?;
    let name = name.iter().take_while(|byte| **byte != 0);
    let name = name.copied().map(char::from).collect::<String>();
    let is_plain =
        !name.is_empty() && name.len() < 40 && name.chars().all(|c| c.is_ascii_graphic());
    is_plain.then_some(name)
}

/// A class as a text such as `{D7053240-CE69-11CD-A777-00DD01143C57}`.
fn class_text(class: [u8; 16]) -> String {
    let mut text = String::from("{");
    let order = [3, 2, 1, 0, 5, 4, 7, 6, 8, 9, 10, 11, 12, 13, 14, 15];
    for (place, index) in order.into_iter().enumerate() {
        if matches!(place, 4 | 6 | 8 | 10) {
            text.push('-');
        }
        text += &format!("{:02X}", class[index]);
    }
    text + "}"
}

/// What an object of a sheet is besides its picture.
pub(super) enum Content {
    /// The program that made it, and a part with its data.
    Object {
        program: String,
        part: usize,
    },
    Control(usize),
}

/// How many parts the workbook has for objects and for controls.
#[derive(Debug, Default)]
pub(super) struct Counts {
    objects: usize,
    controls: usize,
}

impl Counts {
    /// Adds the parts of an object. There are none if its data are missing.
    pub fn content(
        &mut self,
        object: &Object,
        companions: &Companions,
        package: &mut Package,
    ) -> Option<Content> {
        let embedded = object.embedded.as_ref()?;
        let place = embedded.place?;
        if object.picture_flags & IS_CONTROL != 0 {
            let part = self.control(object, embedded, place, companions, package)?;
            return Some(Content::Control(part));
        }
        let storage = companions.objects.get(&place)?;
        let bytes = write_compound_file(storage.clone()).ok()?;
        let mut program = embedded.class.clone();
        // Some have the name that users see here.
        if !program.contains('.')
            && let Some(name) = program_of(storage)
        {
            program = name;
        }
        self.objects += 1;
        let part = package.add(
            format!("xl/embeddings/oleObject{}.bin", self.objects),
            "application/vnd.openxmlformats-officedocument.oleObject",
            bytes,
        );
        Some(Content::Object { program, part })
    }

    fn control(
        &mut self,
        object: &Object,
        embedded: &Embedded,
        place: u32,
        companions: &Companions,
        package: &mut Package,
    ) -> Option<usize> {
        let (class, persistence, bytes) = if object.picture_flags & IS_IN_STREAM != 0 {
            let start = place as usize;
            let end = start.checked_add(embedded.size as usize)?;
            let data = companions.controls.get(start..end)?;
            let class = *data.first_chunk::<16>()?;
            (class, "persistStreamInit", data.to_vec())
        } else {
            let storage = companions.objects.get(&place)?;
            let bytes = write_compound_file(storage.clone()).ok()?;
            (storage.class, "persistStorage", bytes)
        };
        self.controls += 1;
        let number = self.controls;
        let mut out = Xml::new();
        out.start("ax:ocx")
            .attribute("ax:classid", class_text(class));
        let license = embedded.license.chunks_exact(2);
        let license = license.map(|unit| u16::from_le_bytes([unit[0], unit[1]]));
        let license = license.take_while(|unit| *unit != 0).collect::<Vec<_>>();
        if !license.is_empty() {
            out.attribute("ax:license", String::from_utf16_lossy(&license));
        }
        out.attribute("ax:persistence", persistence);
        out.attribute("r:id", "rId1");
        out.attribute("xmlns:ax", CONTROLS);
        out.attribute("xmlns:r", RELATIONSHIPS).end();
        let part = package.add(
            format!("xl/activeX/activeX{number}.xml"),
            "application/vnd.ms-office.activeX+xml",
            out.into_bytes(),
        );
        let data = package.add(
            format!("xl/activeX/activeX{number}.bin"),
            "application/vnd.ms-office.activeX",
            bytes,
        );
        let kind = format!("{}/activeXControlBinary", super::MICROSOFT_RELATIONSHIPS);
        package.relate(part, &kind, data);
        Some(part)
    }
}

/// Where an object comes from.
pub(super) enum Source<'a> {
    /// The relationship to the part with its data.
    Part(&'a str),
    /// What it is linked to, and whether it is always up to date.
    Link(&'a Widened, bool),
}

/// What a sheet lists for its objects and its controls.
#[derive(Default)]
pub(super) struct Lists {
    objects: Records,
    controls: Records,
    names: Vec<String>,
}

impl Lists {
    /// Adds an object that has the shape with this number.
    pub fn add_object(&mut self, shape: u32, object: &Object, program: &str, source: &Source<'_>) {
        let is_icon = object.picture_flags & IS_ICON != 0;
        let (is_linked, update) = match source {
            Source::Part(_) => (false, 0),
            Source::Link(_, true) => (true, 1),
            Source::Link(_, false) => (true, 3_u32),
        };
        let loads = object.picture_flags & LOADS_ITSELF != 0;
        let flags = u16::from(is_linked) | u16::from(loads) << 1;
        let data = Bytes::default().u32(if is_icon { 4_u32 } else { 1 });
        let data = data.u32(update).u32(shape).u16(flags).text(program);
        let data = match source {
            Source::Part(id) => data.text(id),
            Source::Link(link, _) => data.formula(link),
        };
        self.objects.add(new::OLE_OBJECT, &data);
    }

    pub fn add_control(&mut self, shape: u32, id: &str, name: &str) {
        let is_known = |name: &String| self.names.iter().any(|other| other == name);
        let whole = name.chars().take(MAX_NAME).collect::<String>();
        let mut name = whole.clone();
        let mut number = 1;
        while is_known(&name) {
            number += 1;
            let end = format!("_{number}");
            let start = whole.chars().take(MAX_NAME - end.len());
            name = start.collect::<String>() + &end;
        }
        let data = Bytes::default().u32(shape).text(id).text(&name);
        self.controls.add(new::ACTIVE_X, &data);
        self.names.push(name);
    }

    pub fn write(self, out: &mut Records) {
        if !self.objects.is_empty() {
            out.mark(new::BEGIN_OLE_OBJECTS).append(self.objects);
            out.mark(new::END_OLE_OBJECTS);
        }
        if !self.controls.is_empty() {
            out.mark(new::BEGIN_ACTIVE_X_CONTROLS).append(self.controls);
            out.mark(new::END_ACTIVE_X_CONTROLS);
        }
    }
}

/// Whether an object is a picture of what another application or a control shows.
pub(super) fn shows_something_else(object: &Object) -> bool {
    let Some(embedded) = &object.embedded else {
        return false;
    };
    let is_picture = object.kind == object::PICTURE;
    is_picture && (embedded.place.is_some() || embedded.formula.is_some())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn object(flags: u16, embedded: Embedded) -> Object {
        Object {
            kind: object::PICTURE,
            picture_flags: flags,
            embedded: Some(embedded),
            ..Object::default()
        }
    }

    #[test]
    fn controls_and_objects_find_their_data() {
        let class = [
            0x40, 0x32, 0x05, 0xD7, 0x69, 0xCE, 0xCD, 0x11, 0xA7, 0x77, 0, 0xDD, 1, 0x14, 0x3C,
            0x57,
        ];
        let text = "{D7053240-CE69-11CD-A777-00DD01143C57}";
        assert_eq!(class_text(class), text);

        let mut about = vec![0; 28];
        for name in ["Shown\0", "\0\0\0", "A.Program.1\0"] {
            about.extend(u32::try_from(name.len()).expect("short").to_le_bytes());
            about.extend(name.as_bytes());
        }
        let storage = CompoundStorage {
            class,
            items: vec![("\u{1}CompObj".to_string(), CompoundItem::Stream(about))],
        };
        let companions = Companions {
            controls: [&[9; 4][..], &class, &[1, 2, 3]].concat(),
            objects: BTreeMap::from([(7, storage)]),
        };
        let mut package = Package::default();
        let mut counts = Counts::default();
        let mut content = |flags, embedded| {
            let object = object(flags, embedded);
            counts.content(&object, &companions, &mut package)
        };
        let at = |place: u32, size: u32, name: &str| Embedded {
            place: Some(place),
            size,
            class: name.to_string(),
            ..Embedded::default()
        };
        let control = IS_CONTROL | IS_IN_STREAM;
        assert!(matches!(
            content(control, at(4, 19, "")),
            Some(Content::Control(0))
        ));
        assert!(content(control, at(4, 20, "")).is_none());
        assert!(matches!(
            content(IS_CONTROL, at(7, 0, "")),
            Some(Content::Control(2))
        ));
        assert!(content(0, at(8, 0, "")).is_none());
        for (class, expected) in [
            ("Sheet", "A.Program.1"),
            ("Word.Document.8", "Word.Document.8"),
        ] {
            let Some(Content::Object { program, .. }) = content(0, at(7, 0, class)) else {
                panic!("an object");
            };
            assert_eq!(program, expected);
        }
    }

    #[test]
    fn names_of_controls_differ() {
        let mut lists = Lists::default();
        let long = "N".repeat(40);
        for name in ["Button", "Button", "Button", &long, &long] {
            lists.add_control(1, "rId1", name);
        }
        assert_eq!(lists.names[..3], ["Button", "Button_2", "Button_3"]);
        assert_eq!(lists.names[3].len(), 32);
        assert!(lists.names[4].ends_with("N_2") && lists.names[4].len() == 32);
    }
}
