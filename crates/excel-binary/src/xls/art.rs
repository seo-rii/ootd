//! Drawings of Office as they stand in the old format ([MS-ODRAW]): shapes with their
//! properties, groups of them, and the pictures that a workbook has once for all of them.

use super::stream::Pieces;
use crate::records::Values;
use std::collections::BTreeMap;

const STORE: u16 = 0xF001;
const GROUP_CONTAINER: u16 = 0xF003;
const SHAPE_CONTAINER: u16 = 0xF004;
const STORE_ENTRY: u16 = 0xF007;
const GROUP_BOX: u16 = 0xF009;
const SHAPE: u16 = 0xF00A;
const PROPERTIES: u16 = 0xF00B;
const CHILD_ANCHOR: u16 = 0xF00F;
const CLIENT_ANCHOR: u16 = 0xF010;
const CLIENT_DATA: u16 = 0xF011;
const CONNECTOR_RULE: u16 = 0xF012;
const MORE_PROPERTIES: [u16; 2] = [0xF121, 0xF122];

/// Groups can be in groups. Nothing real is deeper.
const MAX_DEPTH: usize = 32;

/// The numbers of properties ([MS-ODRAW] 2.3).
pub(super) mod property {
    pub const ROTATION: u16 = 0x04;
    pub const LOCKS: u16 = 0x7F;
    pub const TEXT_LEFT: u16 = 0x81;
    pub const WRAP: u16 = 0x85;
    pub const TEXT_FLAGS: u16 = 0xBF;
    pub const ART_TEXT: u16 = 0xC0;
    pub const ART_TEXT_SIZE: u16 = 0xC3;
    pub const ART_TEXT_FONT: u16 = 0xC5;
    pub const ART_TEXT_FLAGS: u16 = 0xFF;
    pub const CROP_TOP: u16 = 0x100;
    pub const BLIP: u16 = 0x104;
    pub const BLIP_FLAGS: u16 = 0x106;
    pub const TRANSPARENT: u16 = 0x107;
    pub const CONTRAST: u16 = 0x108;
    pub const BRIGHTNESS: u16 = 0x109;
    pub const BLIP_BOOLEANS: u16 = 0x13F;
    pub const GEOMETRY_LEFT: u16 = 0x140;
    pub const GEOMETRY_TOP: u16 = 0x141;
    pub const GEOMETRY_RIGHT: u16 = 0x142;
    pub const GEOMETRY_BOTTOM: u16 = 0x143;
    pub const PATH_KIND: u16 = 0x144;
    pub const POINTS: u16 = 0x145;
    pub const SEGMENTS: u16 = 0x146;
    pub const FIRST_ADJUST: u16 = 0x147;
    pub const FILL_KIND: u16 = 0x180;
    pub const FILL_COLOR: u16 = 0x181;
    pub const FILL_OPACITY: u16 = 0x182;
    pub const FILL_BACK_COLOR: u16 = 0x183;
    pub const FILL_BACK_OPACITY: u16 = 0x184;
    pub const FILL_BLIP: u16 = 0x186;
    pub const FILL_ANGLE: u16 = 0x18B;
    pub const FILL_FOCUS: u16 = 0x18C;
    pub const FILL_TO_LEFT: u16 = 0x18D;
    pub const FILL_SHADES: u16 = 0x197;
    pub const FILL_BOOLEANS: u16 = 0x1BF;
    pub const LINE_COLOR: u16 = 0x1C0;
    pub const LINE_OPACITY: u16 = 0x1C1;
    pub const LINE_WIDTH: u16 = 0x1CB;
    pub const LINE_STYLE: u16 = 0x1CD;
    pub const LINE_DASHING: u16 = 0x1CE;
    pub const LINE_START: u16 = 0x1D0;
    pub const LINE_END: u16 = 0x1D1;
    pub const LINE_START_WIDTH: u16 = 0x1D2;
    pub const LINE_END_WIDTH: u16 = 0x1D4;
    pub const LINE_JOIN: u16 = 0x1D6;
    pub const LINE_CAP: u16 = 0x1D7;
    pub const LINE_BOOLEANS: u16 = 0x1FF;
    pub const SHADOW_COLOR: u16 = 0x201;
    pub const SHADOW_OPACITY: u16 = 0x204;
    pub const SHADOW_X: u16 = 0x205;
    pub const SHADOW_Y: u16 = 0x206;
    pub const SHADOW_BOOLEANS: u16 = 0x23F;
    pub const NAME: u16 = 0x380;
    pub const DESCRIPTION: u16 = 0x381;
    pub const LINK: u16 = 0x382;
    pub const TIP: u16 = 0x38D;
    pub const SHAPE_BOOLEANS: u16 = 0x3BF;
}

/// The values of properties by their numbers, and the data of those that have more than a value.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(super) struct Properties {
    values: BTreeMap<u16, u32>,
    data: BTreeMap<u16, Vec<u8>>,
}

/// The bytes before the elements of an array: their count, the room for them, and their size.
const ARRAY_HEAD: usize = 6;

/// Whether the data of a property are an array, among those that shapes of a workbook have.
fn is_array(number: u16) -> bool {
    matches!(
        number,
        0x145 | 0x146 | 0x151 | 0x152 | 0x155..=0x157 | 0x197 | 0x1CF | 0x383
    )
}

/// How many bytes the elements of an array take. Some files count only these, and leave out the
/// bytes before them.
fn array_size(data: &[u8]) -> Option<usize> {
    let mut values = Values::new(data);
    let count = usize::from(values.u16().ok()?);
    values.skip(2).ok()?;
    Some(count * element_size(values.u16().ok()?))
}

/// The size of the elements of an array.
pub(super) fn element_size(size: u16) -> usize {
    match size {
        // Elements of eight bytes whose upper halves are not there.
        0xFFF0 => 4,
        size => usize::from(size),
    }
}

impl Properties {
    /// Those in records that stand alone.
    pub fn of(data: &[u8]) -> Self {
        let mut properties = Self::default();
        for atom in atoms(data) {
            if atom.kind == PROPERTIES || MORE_PROPERTIES.contains(&atom.kind) {
                properties.read(atom.instance, atom.data);
            }
        }
        properties
    }

    /// Adds those of a record. The data stand behind all values, in the same order.
    fn read(&mut self, count: u16, data: &[u8]) {
        let mut rest = data.get(usize::from(count) * 6..).unwrap_or_default();
        let mut values = Values::new(data);
        for _ in 0..count {
            let (Ok(id), Ok(value)) = (values.u16(), values.u32()) else {
                return;
            };
            let number = id & 0x3FFF;
            self.values.insert(number, value);
            if id & 0x8000 == 0 {
                continue;
            }
            let mut size = value as usize;
            if is_array(number) && array_size(rest) == Some(size) {
                size += ARRAY_HEAD;
            }
            if let Some((data, after)) = rest.split_at_checked(size) {
                self.data.insert(number, data.to_vec());
                rest = after;
            }
        }
    }

    #[cfg(test)]
    pub fn from_values(values: &[(u16, u32)]) -> Self {
        Self {
            values: values.iter().copied().collect(),
            data: BTreeMap::new(),
        }
    }

    #[cfg(test)]
    pub fn set_data(&mut self, number: u16, data: Vec<u8>) {
        self.data.insert(number, data);
    }

    pub fn get(&self, number: u16) -> Option<u32> {
        self.values.get(&number).copied()
    }

    pub fn data(&self, number: u16) -> Option<&[u8]> {
        self.data.get(&number).map(Vec::as_slice)
    }

    pub fn text(&self, number: u16) -> Option<String> {
        let units = self.data(number)?.chunks_exact(2);
        let units = units.map(|unit| u16::from_le_bytes([unit[0], unit[1]]));
        let units = units.take_while(|unit| *unit != 0).collect::<Vec<_>>();
        (!units.is_empty()).then(|| String::from_utf16_lossy(&units))
    }

    /// One of the answers in a property with many. Another bit says whether it is given.
    pub fn flag(&self, number: u16, bit: u32) -> Option<bool> {
        let value = self.get(number)?;
        (value >> (bit + 16) & 1 != 0).then_some(value >> bit & 1 != 0)
    }
}

/// A column or a row, and how far into it a corner lies, in 1/1024 or 1/256 of its size.
pub(super) type Edge = (u16, i16);

/// Where a shape stands: its left, top, right, and bottom edge.
pub(super) type Anchor = [Edge; 4];

/// A rectangle by its left, top, right, and bottom edge.
pub(super) type Frame = [i32; 4];

#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(super) struct Shape {
    /// Which form it has ([MS-ODRAW] 2.4.24).
    pub form: u16,
    pub id: u32,
    pub is_group: bool,
    pub flips: [bool; 2],
    pub properties: Properties,
    /// How it follows its cells, and where it stands.
    pub anchor: Option<(u16, Anchor)>,
    /// Where it stands in its group.
    pub child_frame: Option<Frame>,
    /// The frame that the shapes of a group count in.
    pub group_frame: Option<Frame>,
    pub children: Vec<Shape>,
    /// Which of the objects of the sheet it is.
    pub object: Option<usize>,
    /// The size of a picture in a header or a footer, in pixels.
    pub size: Option<[u32; 2]>,
    /// The number that a shape without a name shows in its name.
    pub order: u32,
}

impl Shape {
    /// Whether somebody has drawn its form.
    pub fn is_drawn(&self) -> bool {
        self.form == 0 && self.properties.data(property::POINTS).is_some()
    }

    /// Whether it has a fill as long as it does not say otherwise. Lines and pictures do not.
    pub fn has_usual_fill(&self) -> bool {
        !matches!(self.form, 19 | 20 | 32..=40 | 75 | 85..=88 | 185 | 186)
    }

    /// The name of a shape without one.
    pub fn usual_name(&self, kind: &str) -> String {
        format!("{kind} {}", self.order)
    }
}

/// Which shapes a connector holds together, and at which of their places.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct Connection {
    pub connector: u32,
    pub ends: [(u32, u32); 2],
}

/// What a sheet has drawn on it.
#[derive(Debug, Default, PartialEq, Eq)]
pub(super) struct Drawing {
    pub shapes: Vec<Shape>,
    pub connections: Vec<Connection>,
}

/// A record in a drawing.
struct Atom<'a> {
    /// Whether it consists of records.
    is_container: bool,
    /// What the kind of the record gives a meaning.
    instance: u16,
    kind: u16,
    data: &'a [u8],
}

/// The records in a piece of a drawing. What is cut off at the end counts as far as it goes.
fn atoms(data: &[u8]) -> impl Iterator<Item = Atom<'_>> {
    let mut values = Pieces::new(data);
    std::iter::from_fn(move || {
        let version = values.u16().ok()?;
        let kind = values.u16().ok()?;
        let size = values.u32().ok()? as usize;
        let data = values.take(size.min(values.rest().len())).ok()?;
        Some(Atom {
            is_container: version & 0xF == 0xF,
            instance: version >> 4,
            kind,
            data,
        })
    })
}

/// Reads frames, which have four bytes for each edge, or places of cells.
fn frame(data: &[u8]) -> Option<Frame> {
    let mut values = Values::new(data);
    let mut edge = || values.u32().ok().map(u32::cast_signed);
    Some([edge()?, edge()?, edge()?, edge()?])
}

fn anchor(data: &[u8]) -> Option<(u16, Anchor)> {
    let mut values = Values::new(data);
    let flags = values.u16().ok()?;
    let mut edge = || Some((values.u16().ok()?, values.i16().ok()?));
    Some((flags, [edge()?, edge()?, edge()?, edge()?]))
}

#[derive(Default)]
struct Reader {
    objects: usize,
    drawing: Drawing,
}

impl Reader {
    /// The shapes in a piece of the drawing. Those of a group follow the one of the group itself.
    fn shapes(&mut self, data: &[u8], depth: usize) -> Vec<Shape> {
        let mut shapes = Vec::new();
        if depth > MAX_DEPTH {
            return shapes;
        }
        for atom in atoms(data) {
            match atom.kind {
                SHAPE_CONTAINER => shapes.extend(self.shape(atom.data)),
                GROUP_CONTAINER => {
                    let mut inner = self.shapes(atom.data, depth + 1).into_iter();
                    // The first one stands for all others.
                    match inner.next() {
                        Some(mut group) if group.is_group && depth > 1 => {
                            group.children = inner.collect();
                            shapes.push(group);
                        }
                        Some(first) => {
                            shapes.extend((!first.is_group).then_some(first));
                            shapes.extend(inner);
                        }
                        None => {}
                    }
                }
                CONNECTOR_RULE => {
                    let mut values = Values::new(atom.data);
                    let mut next = || values.u32().ok();
                    if let (Some(_), Some(first), Some(second), Some(connector)) =
                        (next(), next(), next(), next())
                        && let (Some(at), Some(to)) = (next(), next())
                    {
                        self.drawing.connections.push(Connection {
                            connector,
                            ends: [(first, at), (second, to)],
                        });
                    }
                }
                _ if atom.is_container => shapes.extend(self.shapes(atom.data, depth + 1)),
                _ => {}
            }
        }
        shapes
    }

    fn shape(&mut self, data: &[u8]) -> Option<Shape> {
        let mut shape = Shape::default();
        let mut is_there = false;
        for atom in atoms(data) {
            match atom.kind {
                SHAPE => {
                    let mut values = Values::new(atom.data);
                    let (Ok(id), Ok(flags)) = (values.u32(), values.u32()) else {
                        continue;
                    };
                    shape.form = atom.instance;
                    shape.id = id;
                    shape.order = id % 1024;
                    shape.is_group = flags & 1 != 0;
                    shape.flips = [flags & 0x40 != 0, flags & 0x80 != 0];
                    // It can be marked as deleted.
                    is_there = flags & 8 == 0;
                }
                PROPERTIES => shape.properties.read(atom.instance, atom.data),
                kind if MORE_PROPERTIES.contains(&kind) => {
                    shape.properties.read(atom.instance, atom.data);
                }
                GROUP_BOX => shape.group_frame = frame(atom.data),
                CHILD_ANCHOR => shape.child_frame = frame(atom.data),
                // In headers and footers it is only a size.
                CLIENT_ANCHOR if atom.data.len() == 8 => {
                    let mut values = Values::new(atom.data);
                    if let (Ok(width), Ok(height)) = (values.u32(), values.u32()) {
                        shape.size = Some([width, height]);
                    }
                }
                CLIENT_ANCHOR => shape.anchor = anchor(atom.data),
                CLIENT_DATA => {
                    shape.object = Some(self.objects);
                    self.objects += 1;
                }
                _ => {}
            }
        }
        is_there.then_some(shape)
    }
}

impl Drawing {
    pub fn read(data: &[u8]) -> Self {
        let mut reader = Reader::default();
        reader.drawing.shapes = reader.shapes(data, 0);
        reader.drawing
    }

    /// Gives all shapes new numbers in their order, and says how many there are. The old ones
    /// can be the same on several sheets if another program than Excel wrote them.
    pub fn renumber(&mut self, first: u32) -> u32 {
        fn number(shapes: &mut [Shape], next: &mut u32, numbers: &mut BTreeMap<u32, u32>) {
            for shape in shapes {
                numbers.entry(shape.id).or_insert(*next);
                shape.id = *next;
                *next += 1;
                number(&mut shape.children, next, numbers);
            }
        }
        let (mut next, mut numbers) = (first, BTreeMap::new());
        number(&mut self.shapes, &mut next, &mut numbers);
        let new = |id: u32| numbers.get(&id).copied().unwrap_or(0);
        for connection in &mut self.connections {
            connection.connector = new(connection.connector);
            connection.ends = connection.ends.map(|(id, place)| (new(id), place));
        }
        next - first
    }

    /// The shape that belongs to an object, wherever it is.
    pub fn shape_of(&self, object: usize) -> Option<&Shape> {
        fn find(shapes: &[Shape], object: usize) -> Option<&Shape> {
            shapes.iter().find_map(|shape| {
                if shape.object == Some(object) {
                    Some(shape)
                } else {
                    find(&shape.children, object)
                }
            })
        }
        find(&self.shapes, object)
    }
}

/// A picture as the workbook keeps it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Blip {
    pub kind: u16,
    /// Says how long the head of the picture is.
    pub instance: u16,
    pub data: Vec<u8>,
}

/// What the workbook has for the drawings of all sheets.
#[derive(Debug, Default, PartialEq, Eq)]
pub(super) struct DrawingGroup {
    /// The pictures in the order that shapes count them.
    pub blips: Vec<Option<Blip>>,
    /// The properties of shapes that do not say otherwise.
    pub defaults: Properties,
}

impl DrawingGroup {
    pub fn read(data: &[u8]) -> Self {
        let mut group = Self::default();
        group.add(data, 0);
        group
    }

    fn add(&mut self, data: &[u8], depth: usize) {
        for atom in atoms(data) {
            match atom.kind {
                STORE => self
                    .blips
                    .extend(atoms(atom.data).map(|entry| blip(&entry))),
                PROPERTIES => self.defaults.read(atom.instance, atom.data),
                kind if MORE_PROPERTIES.contains(&kind) => {
                    self.defaults.read(atom.instance, atom.data);
                }
                _ if atom.is_container && depth < MAX_DEPTH => self.add(atom.data, depth + 1),
                _ => {}
            }
        }
    }
}

/// The picture of a fill that has it itself, and not in the store of the workbook.
pub(super) fn fill_picture(properties: &Properties) -> Option<Blip> {
    blip(&atoms(properties.data(property::FILL_BLIP)?).next()?)
}

/// The picture in an entry of the store. Entries that nothing uses any more are empty.
fn blip(entry: &Atom<'_>) -> Option<Blip> {
    if entry.kind != STORE_ENTRY {
        return Some(Blip {
            kind: entry.kind,
            instance: entry.instance,
            data: entry.data.to_vec(),
        });
    }
    let name_size = usize::from(*entry.data.get(33)?);
    let picture = atoms(entry.data.get(36 + name_size..)?).next()?;
    Some(Blip {
        kind: picture.kind,
        instance: picture.instance,
        data: picture.data.to_vec(),
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn record(version: u16, kind: u16, data: &[u8]) -> Vec<u8> {
        let size = u32::try_from(data.len()).expect("a small record");
        [
            &version.to_le_bytes()[..],
            &kind.to_le_bytes(),
            &size.to_le_bytes(),
            data,
        ]
        .concat()
    }

    fn shape(form: u16, id: u32, flags: u32, more: &[Vec<u8>]) -> Vec<u8> {
        let shape = [id, flags].map(u32::to_le_bytes).concat();
        let start = record(form << 4 | 2, SHAPE, &shape);
        record(0xF, SHAPE_CONTAINER, &[start, more.concat()].concat())
    }

    #[test]
    fn shapes_have_their_places_objects_and_properties() {
        let place = [2, 1, 512, 3, 128, 2, 1024, 7, 0_u16];
        let place = place.map(u16::to_le_bytes).concat();
        let name = "A\0".encode_utf16().flat_map(u16::to_le_bytes);
        let mut properties = Vec::new();
        for (id, value) in [(0x8000 | property::NAME, 4_u32), (0x1BF, 0x0010_0010)] {
            properties.extend(id.to_le_bytes());
            properties.extend(value.to_le_bytes());
        }
        properties.extend(name);
        let child = [1_i32, 2, 3, 4].map(i32::to_le_bytes).concat();
        let group = [
            shape(0, 1026, 0x201, &[record(1, GROUP_BOX, &child)]),
            shape(3, 1027, 0x42, &[record(0, CHILD_ANCHOR, &child)]),
        ]
        .concat();
        let shapes = [
            shape(0, 1024, 5, &[]),
            shape(
                1,
                1025,
                0xA00,
                &[
                    record(0x23, PROPERTIES, &properties),
                    record(0, CLIENT_ANCHOR, &place),
                    record(0, CLIENT_DATA, &[]),
                ],
            ),
            record(0xF, GROUP_CONTAINER, &group),
            shape(1, 1028, 8, &[record(0, CLIENT_DATA, &[])]),
            shape(202, 1029, 0, &[record(0, CLIENT_DATA, &[])]),
        ]
        .concat();
        let rule = [2_u32, 1025, 1027, 1029, 0, 3]
            .map(u32::to_le_bytes)
            .concat();
        let rules = record(0xF, 0xF005, &record(1, CONNECTOR_RULE, &rule));
        let drawing = [record(0xF, GROUP_CONTAINER, &shapes), rules].concat();
        let mut drawing = record(0xF, 0xF002, &drawing);
        drawing.extend([1, 2, 3]);
        let drawing = Drawing::read(&drawing);

        let ids = drawing.shapes.iter().map(|shape| shape.id);
        assert_eq!(ids.collect::<Vec<_>>(), [1025, 1026, 1029]);
        let first = &drawing.shapes[0];
        assert_eq!(first.form, 1);
        let place = (2, [(1, 512), (3, 128), (2, 1024), (7, 0)]);
        assert_eq!(first.anchor, Some(place));
        assert_eq!(first.properties.text(property::NAME).as_deref(), Some("A"));
        let fill = |bit| first.properties.flag(property::FILL_BOOLEANS, bit);
        assert_eq!((fill(4), fill(3)), (Some(true), None));
        let group = &drawing.shapes[1];
        assert_eq!(group.group_frame, Some([1, 2, 3, 4]));
        assert_eq!(group.children[0].child_frame, Some([1, 2, 3, 4]));
        assert_eq!(group.children[0].flips, [true, false]);
        // The one that is gone had an object too.
        assert_eq!(drawing.shape_of(1), None);
        assert_eq!(drawing.shape_of(2).map(|shape| shape.id), Some(1029));
        let connection = Connection {
            connector: 1029,
            ends: [(1025, 0), (1027, 3)],
        };
        assert_eq!(drawing.connections, [connection]);
    }

    #[test]
    fn pictures_keep_their_numbers() {
        let mut entry = vec![0; 36];
        entry[33] = 2;
        entry.extend([b'n', 0]);
        entry.extend(record(0x6E0 << 4, 0xF01E, b"png"));
        let store = [
            record(0x62, STORE_ENTRY, &[0; 36]),
            record(0x62, STORE_ENTRY, &entry),
        ]
        .concat();
        let group = [
            record(0xF, STORE, &store),
            record(0x13, PROPERTIES, &[0x81, 1, 0x41, 0, 0, 8]),
        ]
        .concat();
        let group = DrawingGroup::read(&record(0xF, 0xF000, &group));
        assert_eq!(group.blips.len(), 2);
        assert_eq!(group.blips[0], None);
        let picture = group.blips[1].as_ref().expect("picture");
        assert_eq!((picture.kind, &picture.data[..]), (0xF01E, &b"png"[..]));
        let color = group.defaults.get(property::FILL_COLOR);
        assert_eq!(color, Some(0x0800_0041));
    }
}
