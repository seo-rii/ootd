//! Pictures, shapes, and controls of old workbooks.

use super::{assert_has, opened, part};
use crate::old_sample::{OldRecords, OldSample, long, text, words};
use excel_binary::{Converted, OldWorkbook};
use office_opc::{CompoundFile, CompoundItem, CompoundStorage};

/// A record of a drawing.
fn atom(version: u16, kind: u16, data: &[u8]) -> Vec<u8> {
    let size = u32::try_from(data.len()).unwrap();
    [&words(&[version, kind])[..], &long(size), data].concat()
}

fn container(kind: u16, parts: &[Vec<u8>]) -> Vec<u8> {
    atom(0xF, kind, &parts.concat())
}

/// Where a shape stands: the column, the row, and the parts of them, of two corners.
pub fn place(left: [u16; 2], top: [u16; 2], right: [u16; 2], bottom: [u16; 2]) -> Vec<u8> {
    let corners = [left, top, right, bottom].concat();
    atom(0, 0xF010, &words(&[&[0][..], &corners].concat()))
}

fn place_in_group(corners: [u32; 4]) -> Vec<u8> {
    atom(0, 0xF00F, &corners.map(long).concat())
}

/// Properties with their values, and those that have a text.
fn properties(values: &[(u16, u32)], texts: &[(u16, &str)]) -> Vec<u8> {
    let count = u16::try_from(values.len() + texts.len()).unwrap();
    let mut data = Vec::new();
    for (number, value) in values {
        data.extend([&words(&[*number])[..], &long(*value)].concat());
    }
    let wide = |text: &str| words(&text.encode_utf16().chain([0]).collect::<Vec<_>>());
    for (number, text) in texts {
        let size = u32::try_from(wide(text).len()).unwrap();
        data.extend([&words(&[number | 0x8000])[..], &long(size)].concat());
    }
    for (_, text) in texts {
        data.extend(wide(text));
    }
    atom(count << 4 | 3, 0xF00B, &data)
}

/// The flags that all shapes have: a form, and a place on a sheet or in a group.
pub const ON_SHEET: u32 = 0xA00;
const IN_GROUP: u32 = 0xA02;
const IS_FLIPPED: u32 = 0x40;

pub fn shape(form: u16, id: u32, flags: u32, parts: &[Vec<u8>]) -> Vec<u8> {
    let head = atom(form << 4 | 2, 0xF00A, &[long(id), long(flags)].concat());
    container(0xF004, &[&[head], parts, &[atom(0, 0xF011, &[])]].concat())
}

/// What a sheet knows about a shape: its kind and number, and other parts.
pub fn object(kind: u16, number: u16, parts: &[Vec<u8>]) -> OldRecords {
    object_with(kind, number, 0x4011, parts)
}

fn object_with(kind: u16, number: u16, flags: u16, parts: &[Vec<u8>]) -> OldRecords {
    let mut records = OldRecords::default();
    let common = [&words(&[0x15, 0x12, kind, number, flags])[..], &[0; 12]].concat();
    records.add(0x5D, &[&common, &parts.concat(), &[0; 4]]);
    records
}

fn object_part(kind: u16, data: &[u8]) -> Vec<u8> {
    let size = u16::try_from(data.len()).unwrap();
    [&words(&[kind, size])[..], data].concat()
}

/// A formula in an object: its size, and its tokens behind theirs.
fn object_formula(tokens: &[u8]) -> Vec<u8> {
    let size = u16::try_from(tokens.len()).unwrap();
    let padding = tokens.len() % 2;
    [&words(&[size])[..], &[0; 4], tokens, &vec![0; padding]].concat()
}

fn sized(data: &[u8]) -> Vec<u8> {
    [&words(&[u16::try_from(data.len()).unwrap()])[..], data].concat()
}

/// A text in a shape, with another font from the fourth letter on.
fn add_text(records: &mut OldRecords, flags: u16, content: &str) {
    let length = u16::try_from(content.len()).unwrap();
    records.add(0x01B6, &[&words(&[flags, 0, 0, 0, 0, length, 24, 0, 0])]);
    records.add(0x3C, &[&[0], content.as_bytes()]);
    let runs = [0, 0, 0, 0, 3, 5, 0, 0, length, 0, 0, 0];
    records.add(0x3C, &[&words(&runs)]);
}

/// That a line starts at the side of a box with a number.
fn connection(line: u32, shape: u32, side: u32) -> Vec<u8> {
    let rule = [2, shape, 0, line, side, u32::MAX].map(long).concat();
    container(0xF005, &[atom(1, 0xF012, &rule)])
}

/// The records of a sheet with a drawing: each shape comes before what the sheet knows of it.
/// All of them have a line from the first shape to the second, if this is one.
pub fn drawn(shapes: &[(Vec<u8>, OldRecords)]) -> OldRecords {
    let frame = atom(1, 0xF009, &[0; 16]);
    let base = atom(2, 0xF00A, &[long(1024), long(5)].concat());
    let base = container(0xF004, &[frame, base]);
    let size = shapes.iter().map(|(shape, _)| shape.len()).sum::<usize>();
    let whole = atom(0xF, 0xF003, &[&base[..], &vec![0; size]].concat());
    let count = atom(0x10, 0xF008, &[0; 8]);
    let rules = connection(1026, 1025, 3);
    let whole = container(0xF002, &[count, whole, rules.clone()]);
    let mut start = whole[..whole.len() - size - rules.len()].to_vec();
    let mut records = OldRecords::default();
    for (shape, object) in shapes {
        records.add(0xEC, &[&std::mem::take(&mut start), shape]);
        records.0.extend(&object.0);
    }
    records.add(0xEC, &[&rules]);
    records
}

/// A sheet with nothing but these records.
pub fn on_sheet(records: &OldRecords) -> OldRecords {
    let mut sheet = OldRecords::default();
    sheet.add(0x0809, &[&words(&[0x0600, 0x10, 0, 0]), &[0; 8]]);
    sheet.0.extend(&records.0);
    sheet.add(0x0A, &[]);
    sheet
}

pub fn with_drawing(mut sample: OldSample, shapes: &[(Vec<u8>, OldRecords)]) -> OldSample {
    sample.sheets[1] = on_sheet(&drawn(shapes));
    sample
}

pub fn opened_with(shapes: &[(Vec<u8>, OldRecords)]) -> Converted {
    opened(&with_drawing(OldSample::default(), shapes).file())
}

/// A box with a text, an arrow that points to it, and a group.
fn shapes() -> Vec<(Vec<u8>, OldRecords)> {
    let look = [
        (0x81, 91_440),
        (0x181, 0x0000_FF33),
        (0x1C0, 0x0800_000A),
        (0x1CB, 19_050),
        (0x1CE, 6),
    ];
    let names = [(0x380, "A <box>"), (0x381, "What it shows")];
    let corners = place([1, 512], [1, 0], [2, 512], [5, 128]);
    let box_with_text = shape(
        2,
        1025,
        ON_SHEET,
        &[properties(&look, &names), corners, atom(0, 0xF00D, &[])],
    );
    let mut about_box = object(0x02, 1, &[]);
    add_text(&mut about_box, 0x0224, "Red wine\nand");

    let line = [(0x1BF, 0x0010_0000), (0x1D1, 1)];
    let arrow = shape(
        32,
        1026,
        ON_SHEET | 0x100 | IS_FLIPPED,
        &[
            properties(&line, &[]),
            place([3, 0], [1, 0], [4, 0], [1, 0]),
        ],
    );
    let frame = atom(1, 0xF009, &[0, 0, 200, 100].map(long).concat());
    let turned = [(0x04, 90 << 16), (0x181, 0x0800_0009), (0x182, 0x8000)];
    let group = container(
        0xF003,
        &[
            shape(
                0,
                1027,
                0x201,
                &[frame, place([1, 0], [10, 0], [3, 0], [14, 0])],
            ),
            shape(3, 1028, IN_GROUP, &[place_in_group([0, 0, 100, 100])]),
            shape(
                13,
                1029,
                IN_GROUP,
                &[properties(&turned, &[]), place_in_group([110, 25, 190, 75])],
            ),
        ],
    );
    let mut about_group = object(0x00, 3, &[]);
    about_group.0.extend(object(0x03, 4, &[]).0);
    about_group.0.extend(object(0x02, 5, &[]).0);
    vec![
        (box_with_text, about_box),
        (arrow, object(0x01, 2, &[])),
        (group, about_group),
    ]
}

#[test]
fn shapes_have_their_places_looks_and_texts() {
    let converted = opened_with(&shapes());
    assert_eq!(converted.left_out, Vec::<String>::new());
    let xml = part(&converted, "xl/drawings/drawing2.xml");
    for piece in [
        // A cell is 64 pixels wide and 17 high.
        "<xdr:from><xdr:col>1</xdr:col><xdr:colOff>304800</xdr:colOff><xdr:row>1</xdr:row>\
         <xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col>\
         <xdr:colOff>304800</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>85725</xdr:rowOff></xdr:to>",
        r#"<xdr:cNvPr id="2049" name="A &lt;box&gt;" descr="What it shows"/>"#,
        r#"<a:prstGeom prst="roundRect">"#,
        r#"<a:solidFill><a:srgbClr val="33FF00"/></a:solidFill>"#,
        // A color of the palette.
        r#"<a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash"#,
        r#"<a:t>Red</a:t></a:r><a:r><a:rPr sz="1000" b="1""#,
        "<a:t> wine</a:t></a:r></a:p><a:p>",
        r#"<a:xfrm flipH="1"><a:off x="1828800" y="161925"/><a:ext cx="609600" cy="0"/></a:xfrm>"#,
        r#"<a:stCxn id="2049" idx="3"/>"#,
        r#"<a:tailEnd type="triangle" w="med" len="med"/>"#,
        // Children count in the units of the sheet, and the arrow stands upright.
        r#"<a:chOff x="609600" y="1619250"/><a:chExt cx="1219200" cy="647700"/>"#,
        r#"<a:off x="609600" y="1619250"/><a:ext cx="609600" cy="647700"/></a:xfrm><a:prstGeom prst="ellipse">"#,
        r#"<a:xfrm rot="5400000"><a:off x="1362075" y="1699260"/><a:ext cx="323850" cy="487680"/>"#,
        r#"<a:srgbClr val="FFFFFF"><a:alpha val="50000"/></a:srgbClr>"#,
    ] {
        assert_has(&xml, piece);
    }
    let sheet = part(&converted, "xl/worksheets/sheet2.xml");
    assert_has(&sheet, r#"<drawing r:id="rId1"/>"#);
}

const CONTENTS: [&[u8]; 2] = [b"a picture", b"another picture"];

/// The pictures of a workbook: files of PNG pictures behind their heads.
fn store() -> Vec<u8> {
    let entries = CONTENTS.map(|content| {
        let picture = atom(0x6E00, 0xF01E, &[&[1; 17], content].concat());
        let size = u32::try_from(picture.len()).unwrap();
        let head = [&[6; 18][..], &[0; 2], &long(size), &long(1), &[0; 8]].concat();
        atom(0x62, 0xF007, &[head, picture].concat())
    });
    container(0xF000, &[container(0xF001, &entries)])
}

fn sample_with_pictures() -> OldSample {
    let mut sample = OldSample::default();
    sample.globals.add(0xEB, &[&store()]);
    sample
}

const PICTURE: u16 = 75;
const CORNER: [[u16; 2]; 4] = [[1, 0], [2, 0], [2, 0], [4, 0]];

fn in_corner() -> Vec<u8> {
    let [left, top, right, bottom] = CORNER;
    place(left, top, right, bottom)
}

#[test]
fn pictures_stand_on_behind_and_above_the_cells() {
    // A tenth is cut off at the top. The first picture is not used.
    let cut = properties(&[(0x104, 2), (0x100, 6_554)], &[(0x105, "photo.png")]);
    let picture = shape(PICTURE, 1025, ON_SHEET, &[cut, in_corner()]);
    let mut sample = with_drawing(
        sample_with_pictures(),
        &[(picture, object(0x08, 1, &[object_part(0x07, &[2, 0])]))],
    );
    let end = sample.sheets[1].0.len() - 4;
    let end = sample.sheets[1].0.split_off(end);
    let sheet = &mut sample.sheets[1];
    // Two pixels behind the cells, with the oldest kind of a head.
    let mut bitmap = vec![12, 0, 0, 0, 2, 0, 1, 0, 1, 0, 24, 0];
    bitmap.extend([1, 2, 3, 4, 5, 6, 0, 0]);
    let size = u32::try_from(bitmap.len()).unwrap();
    sheet.add(0xE9, &[&words(&[9, 1]), &long(size), &bitmap]);
    sheet.add(0x14, &[&text("&L&G")]);
    let logo = shape(
        PICTURE,
        1025,
        ON_SHEET,
        &[
            properties(&[(0x104, 1)], &[(0x380, "LH")]),
            atom(0, 0xF010, &[long(720), long(360)].concat()),
        ],
    );
    let logo = container(0xF002, &[container(0xF003, &[logo])]);
    let start = [&words(&[0x0866, 0])[..], &[0; 8]].concat();
    let group = [&start[..], &[2, 0], &store()].concat();
    sample.globals.add(0x0866, &[&group]);
    let sheet = &mut sample.sheets[1];
    sheet.add(0x0866, &[&start, &[1, 0], &logo]);
    sheet.0.extend(end);

    let converted = opened(&sample.file());
    assert_eq!(converted.left_out, Vec::<String>::new());
    let xml = part(&converted, "xl/drawings/drawing2.xml");
    assert_has(&xml, r#"<a:blip r:embed="rId1"/>"#);
    assert_has(&xml, r#"<a:srcRect t="10000"/>"#);
    let sheet = part(&converted, "xl/worksheets/sheet2.xml");
    assert_has(&sheet, "<oddHeader>&amp;L&amp;G</oddHeader>");
    assert_has(&sheet, "<legacyDrawingHF r:id=");
    assert_has(&sheet, "<picture r:id=");
    let vml = part(&converted, "xl/drawings/vmlDrawing2.vml");
    assert_has(&vml, r#"<v:shape id="LH""#);
    assert_has(&vml, "width:540pt;height:270pt");

    // The picture that belongs to a part.
    let related = |name: &str| {
        let relationships = part(&converted, name);
        let start = relationships.find("/xl/media/").unwrap() + 1;
        let target = relationships[start..].split('"').next().unwrap();
        converted.package.part(target).unwrap().bytes.clone()
    };
    let picture = related("xl/drawings/_rels/drawing2.xml.rels");
    assert_eq!(picture, CONTENTS[1]);
    let logo = related("xl/drawings/_rels/vmlDrawing2.vml.rels");
    assert_eq!(logo, CONTENTS[0]);
    let background = related("xl/worksheets/_rels/sheet2.xml.rels");
    // Programs of today cannot all read the old head, so it is a new one.
    assert_eq!(background[10..18], [54, 0, 0, 0, 40, 0, 0, 0]);
    assert!(background.ends_with(&[1, 2, 3, 4, 5, 6, 0, 0]));
}

const CONTROL: u16 = 201;

/// A button with a macro, a box to check, and a list that opens.
fn controls() -> Vec<(Vec<u8>, OldRecords)> {
    let control = |id: u32| shape(CONTROL, id, ON_SHEET, &[in_corner()]);
    // The first name of the workbook.
    let name = object_formula(&[&[0x23][..], &words(&[1, 0])].concat());
    let mut button = object(0x07, 1, &[object_part(0x04, &name)]);
    add_text(&mut button, 0x0224, "Press");

    let cell = object_formula(&[&[0x24][..], &words(&[4, 0xC002])].concat());
    let checked = words(&[1, u16::from(b'K'), 0, 2]);
    let mut check = object(
        0x0B,
        2,
        &[
            object_part(0x0A, &[0; 12]),
            object_part(0x14, &cell),
            object_part(0x12, &checked),
        ],
    );
    add_text(&mut check, 0x0212, "Checked");

    let cells = object_formula(&[&[0x25][..], &words(&[0, 9, 0xC000, 0xC000])].concat());
    let scroll = words(&[0, 0, 0, 0, 2, 1, 8, 0, 16, 1]);
    // The size of this part says something else.
    let list = [
        &words(&[0x13, 0x1FEE])[..],
        &sized(&cells),
        &words(&[10, 3, 0, 0]),
        &words(&[0, 8, 0]),
        &[0; 4],
    ]
    .concat();
    let list = object(
        0x14,
        3,
        &[object_part(0x0C, &scroll), object_part(0x0E, &cell), list],
    );
    vec![
        (control(1025), button),
        (control(1026), check),
        (control(1027), list),
    ]
}

#[test]
fn controls_keep_their_macros_cells_and_states() {
    let converted = opened_with(&controls());
    assert_eq!(converted.left_out, Vec::<String>::new());
    let xml = part(&converted, "xl/drawings/vmlDrawing2.vml");
    for piece in [
        r##"<v:shape id="_x0000_s2049" type="#_x0000_t201" style="position:absolute;"##,
        r#"margin-left:48pt;margin-top:25.5pt;width:48pt;height:25.5pt;z-index:1" o:button="t""#,
        r##"<font face="Arial" size="200" color="#000000">Pre</font>"##,
        r#"<x:ClientData ObjectType="Button"><x:Anchor>1, 0, 2, 0, 2, 0, 4, 0</x:Anchor>"#,
        "<x:FmlaMacro>[0]!Total</x:FmlaMacro><x:TextHAlign>Center</x:TextHAlign>",
        "<x:Checked>1</x:Checked><x:Accel>75</x:Accel><x:FmlaLink>C5</x:FmlaLink></x:ClientData>",
        "<x:FmlaRange>A1:A10</x:FmlaRange><x:Sel>3</x:Sel><x:SelType>Single</x:SelType>",
        "<x:DropStyle>Combo</x:DropStyle><x:DropLines>8</x:DropLines>",
    ] {
        assert_has(&xml, piece);
    }
    let sheet = part(&converted, "xl/worksheets/sheet2.xml");
    assert_has(&sheet, r#"<legacyDrawing r:id="rId1"/>"#);
}

/// A class, and a stream with some data of a control behind it.
const CLASS: [u8; 16] = *b"ABCDEFGHIJKLMNOP";

fn objects() -> OldSample {
    let shown = |form: u16, id: u32| {
        let picture = properties(&[(0x104, 1)], &[]);
        shape(form, id, ON_SHEET, &[picture, in_corner()])
    };
    let class = "Word.Document.8";
    let source = |place: u32, class: &str, more: &[u8]| {
        let name = [
            &[3, u8::try_from(class.len()).unwrap(), 0, 0],
            class.as_bytes(),
        ]
        .concat();
        let tokens = [&words(&[5])[..], &[0; 4], &[2, 0, 0, 0, 0], &name].concat();
        let padding = vec![0; tokens.len() % 2];
        let formula = sized(&[tokens, padding].concat());
        object_part(0x09, &[&formula[..], &long(place), more].concat())
    };
    let flags = |flags: u16| object_part(0x08, &words(&[flags]));
    let document = object(0x08, 1, &[flags(0), source(0x1A, class, &[])]);
    let gone = object(0x08, 2, &[flags(0), source(0x1B, class, &[])]);
    let more = [&long(20)[..], &long(0), &[0; 4]].concat();
    let control = object(0x08, 3, &[flags(0x30), source(2, "Forms.X.1", &more)]);
    let mut sample = with_drawing(
        sample_with_pictures(),
        &[
            (shown(PICTURE, 1025), document),
            (shown(PICTURE, 1026), gone),
            (shown(CONTROL, 1027), control),
        ],
    );
    let storage = CompoundStorage {
        class: CLASS,
        items: vec![("Data".to_string(), CompoundItem::Stream(b"text".to_vec()))],
    };
    let controls = [&[9; 2][..], &CLASS, b"data"].concat();
    sample.companions = vec![
        ("MBD0000001A".to_string(), CompoundItem::Storage(storage)),
        ("Ctls".to_string(), CompoundItem::Stream(controls)),
    ];
    sample
}

#[test]
fn objects_of_other_applications_keep_their_data() {
    let converted = opened(&objects().file());
    let missing = "objects of other applications whose data are missing";
    assert_eq!(converted.left_out, [missing]);
    let sheet = part(&converted, "xl/worksheets/sheet2.xml");
    for piece in [
        r#"<oleObjects><oleObject progId="Word.Document.8" shapeId="2049" r:id="rId1"/></oleObjects>"#,
        r#"<controls><control shapeId="2051" r:id="rId2" name="Control 3"/></controls>"#,
    ] {
        assert_has(&sheet, piece);
    }
    let vml = part(&converted, "xl/drawings/vmlDrawing2.vml");
    assert_has(&vml, "<x:CF>Pict</x:CF></x:ClientData>");
    assert_has(&vml, "<x:CF>Pict</x:CF><x:MapOCX/></x:ClientData>");
    // The object without data is still a picture.
    let xml = part(&converted, "xl/drawings/drawing2.xml");
    assert_has(&xml, r#"<xdr:cNvPr id="2050" name="Picture 2"/>"#);

    let object = converted.package.part("xl/embeddings/oleObject1.bin");
    let object = CompoundFile::parse(&object.unwrap().bytes).unwrap();
    assert_eq!(object.stream("Data").unwrap().unwrap(), b"text");
    let control = part(&converted, "xl/activeX/activeX1.xml");
    let class = r#"ax:classid="{44434241-4645-4847-494A-4B4C4D4E4F50}""#;
    assert_has(&control, class);
    let data = converted.package.part("xl/activeX/activeX1.bin").unwrap();
    assert_eq!(data.bytes, [&CLASS[..], b"data"].concat());
}

#[test]
fn no_cut_or_changed_byte_of_a_drawing_makes_the_conversion_panic() {
    let samples = [
        with_drawing(sample_with_pictures(), &shapes()),
        with_drawing(OldSample::default(), &controls()),
        objects(),
    ];
    for sample in &samples {
        let sheet = &sample.sheets[1].0;
        let convert = |sheet: Vec<u8>| {
            let mut changed = OldSample {
                companions: sample.companions.clone(),
                ..sample_with_pictures()
            };
            changed.sheets[1] = OldRecords(sheet);
            if let Ok(Some(workbook)) = OldWorkbook::read(&changed.file()) {
                let _ = workbook.convert();
            }
        };
        for position in 0..sheet.len() {
            if position % 5 == 0 {
                convert(sheet[..position].to_vec());
            }
            for value in [0x7F, 0xFF] {
                let mut changed = sheet.clone();
                changed[position] = value;
                convert(changed);
            }
        }
    }
}
