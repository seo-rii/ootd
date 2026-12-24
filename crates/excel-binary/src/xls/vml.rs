//! Writes what Excel has no place for in DrawingML: the boxes of notes, controls, the pictures of
//! embedded objects, and those in headers and footers. They stand in VML, as in the files that
//! Excel 2007 writes.

use super::art::{Shape, property};
use super::colors::{Look, hexadecimal};
use super::embedded::{IS_CAMERA, IS_CONTROL};
use super::objects::{List, Object, TextBox, Tokens, object};
use super::sheet::Context;
use super::sizes::{Box, Corners};
use super::styles::{FontLook, Styles};
use crate::xml::Xml;
use std::collections::BTreeSet;

const CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.vmlDrawing";

/// The kinds of shapes that have a description of their own.
const PICTURE: u16 = 75;
const CONTROL: u16 = 201;
const TEXT_BOX: u16 = 202;

/// Where a shape stands, and how it follows its cells.
#[derive(Debug, Clone, Copy)]
pub(super) struct Spot {
    pub flags: u16,
    pub corners: Corners,
    pub place: Box,
    /// How many shapes are below it.
    pub layer: usize,
}

/// A note as its box shows it.
pub(super) struct NoteBox<'a> {
    /// The number of its shape.
    pub number: u32,
    pub cell: (u32, u32),
    pub is_shown: bool,
    pub shape: Option<&'a Shape>,
    pub text: Option<&'a TextBox>,
}

/// The part with such shapes, which is there once one is.
#[derive(Default)]
pub(super) struct Boxes {
    part: Option<usize>,
    shapes: Option<Xml>,
    kinds: BTreeSet<u16>,
}

/// A length in EMU as points.
fn points(length: i64) -> String {
    #[allow(clippy::cast_precision_loss)]
    let points = length as f64 / 12_700.0;
    format!("{points}pt")
}

/// A color as Excel writes it: what it is called, or what it is, and its number.
fn color_text(look: &Look<'_>, number: u16) -> Option<String> {
    let raw = look.raw_color(number);
    let color = look.color(number)?;
    let color = format!("#{}", hexadecimal(color).to_lowercase());
    if raw >> 24 & 0x08 == 0 {
        return Some(color);
    }
    let index = raw & 0xFFFF;
    let name = match index {
        0x40 => "windowText",
        0x41 => "window",
        0x43 => "buttonFace",
        0x50 => "infoBackground",
        _ => &color,
    };
    Some(format!("{name} [{index}]"))
}

fn object_type(kind: u16) -> &'static str {
    match kind {
        object::BUTTON => "Button",
        object::CHECK_BOX => "Checkbox",
        object::RADIO => "Radio",
        object::EDIT => "Edit",
        object::LABEL => "Label",
        object::DIALOG => "Dialog",
        object::SPINNER => "Spin",
        object::SCROLL_BAR => "Scroll",
        object::LIST => "List",
        object::GROUP_BOX => "GBox",
        object::DROP_DOWN => "Drop",
        _ => "Pict",
    }
}

/// An element that is there or not.
fn mark(name: &'static str, is_there: bool, out: &mut Xml) {
    if is_there {
        out.start(name).end();
    }
}

/// An element with a number.
fn number(name: &'static str, value: impl Into<i64>, out: &mut Xml) {
    let value: i64 = value.into();
    out.element(name, &value.to_string());
}

/// An element that says no. It is not there for yes.
fn unless(name: &'static str, answer: bool, out: &mut Xml) {
    if !answer {
        out.element(name, "False");
    }
}

fn formula(name: &'static str, tokens: Option<&Tokens>, context: &mut Context<'_>, out: &mut Xml) {
    let Some(tokens) = tokens else {
        return;
    };
    match context.formula(tokens) {
        Some(text) => {
            out.element(name, &text);
        }
        None => context.report.leave_out("cells of controls that are gone"),
    }
}

fn macro_of(object: &Object, context: &mut Context<'_>, out: &mut Xml) {
    if let Some(tokens) = &object.macro_name {
        match context.macro_name(tokens) {
            Some(name) => {
                out.element("x:FmlaMacro", &name);
            }
            None => context.report.leave_out("macros of controls that are gone"),
        }
    }
}

/// Where the text stands, if it is not at the left and at the top.
fn alignment(text: &TextBox, out: &mut Xml) {
    let of = |value: u16, names: [&'static str; 3]| match value {
        2 => Some(names[0]),
        3 => Some(names[1]),
        4 => Some("Justify"),
        7 => Some(names[2]),
        _ => None,
    };
    let across = of(text.horizontal(), ["Center", "Right", "Distributed"]);
    let down = of(text.vertical(), ["Center", "Bottom", "Distributed"]);
    for (name, value) in [("x:TextHAlign", across), ("x:TextVAlign", down)] {
        if let Some(value) = value {
            out.element(name, value);
        }
    }
}

fn font(font: &FontLook, part: &str, out: &mut Xml) {
    out.start("font").attribute("face", &font.name);
    out.attribute("size", font.height);
    let color = format!("#{}", hexadecimal(font.color).to_lowercase());
    out.attribute("color", color);
    let marks = [
        ("b", font.is_bold),
        ("i", font.is_italic),
        ("s", font.is_struck),
        ("u", font.underline != 0),
    ];
    let marks = marks.into_iter().filter(|(_, is_on)| *is_on);
    let mut count = 0;
    for (name, _) in marks {
        out.start(name);
        count += 1;
    }
    out.text(part);
    for _ in 0..=count {
        out.end();
    }
}

/// Writes the text of a control or a note. That of a note stands with the note.
fn text_box(text: &TextBox, shows_text: bool, look: &Look<'_>, styles: &Styles, out: &mut Xml) {
    let mut style = "mso-direction-alt:auto".to_string();
    style += match text.rotation {
        1 => ";layout-flow:vertical;mso-layout-flow-alt:top-to-bottom",
        2 => ";layout-flow:vertical;mso-layout-flow-alt:bottom-to-top",
        3 => ";layout-flow:vertical",
        _ => "",
    };
    if look.flag(property::TEXT_FLAGS, 1, false) {
        style += ";mso-fit-shape-to-text:t";
    }
    out.start("v:textbox").attribute("style", style);
    if shows_text {
        out.attribute("o:singleclick", "f");
    }
    let side = ["left", "left", "center", "right", "justify"];
    let side = side.get(usize::from(text.horizontal())).unwrap_or(&"left");
    out.start("div");
    out.attribute("style", format!("text-align:{side}"));
    if shows_text {
        for (index, line) in text.lines(styles).iter().enumerate() {
            if index > 0 {
                out.start("br").end();
            }
            for (look, part) in line {
                font(look, part, out);
            }
        }
    }
    out.end().end();
}

impl Boxes {
    fn part(&mut self, context: &mut Context<'_>) -> usize {
        *self.part.get_or_insert_with(|| {
            context.art.vml_count += 1;
            let name = format!("xl/drawings/vmlDrawing{}.vml", context.art.vml_count);
            context.package.add(name, CONTENT_TYPE, Vec::new())
        })
    }

    fn insert(&mut self, kind: u16, shape: Xml, context: &mut Context<'_>) {
        self.part(context);
        self.kinds.insert(kind);
        self.shapes.get_or_insert_with(Xml::piece).insert(shape);
    }

    /// Writes the attributes that all shapes have.
    fn start(shape: &Shape, kind: u16, spot: &Spot, context: &Context<'_>, out: &mut Xml) {
        out.start("v:shape");
        // Whoever looks for a control by its name finds it here.
        let id = format!("_x0000_s{}", shape.id);
        if let Some(name) = shape.properties.text(property::NAME) {
            out.attribute("id", name.replace(' ', "_x0020_"));
            out.attribute("o:spid", id);
        } else {
            out.attribute("id", id);
        }
        out.attribute("type", format!("#_x0000_t{kind}"));
        let look = context.look(shape);
        let mut style = format!(
            "position:absolute;margin-left:{};margin-top:{};width:{};height:{};z-index:{}",
            points(spot.place.x),
            points(spot.place.y),
            points(spot.place.width),
            points(spot.place.height),
            spot.layer + 1,
        );
        if look.flag(property::SHAPE_BOOLEANS, 1, false) {
            style += ";visibility:hidden";
        }
        out.attribute("style", style);
        out.optional("alt", shape.properties.text(property::DESCRIPTION));
    }

    fn colors(look: &Look<'_>, is_usual: bool, out: &mut Xml) -> bool {
        let is_filled = look.flag(property::FILL_BOOLEANS, 4, is_usual);
        let has_line = look.flag(property::LINE_BOOLEANS, 3, is_usual);
        out.attribute("filled", if is_filled { "t" } else { "f" });
        out.optional("fillcolor", color_text(look, property::FILL_COLOR));
        out.attribute("stroked", if has_line { "t" } else { "f" });
        out.optional("strokecolor", color_text(look, property::LINE_COLOR));
        out.attribute("o:insetmode", "auto");
        is_filled
    }

    /// Starts what Excel itself needs to know about a shape.
    fn start_data(kind: &str, flags: u16, corners: Option<&Corners>, out: &mut Xml) {
        out.start("x:ClientData").attribute("ObjectType", kind);
        // These are there for what does not happen.
        mark("x:MoveWithCells", flags & 1 != 0, out);
        mark("x:SizeWithCells", flags & 2 != 0, out);
        if let Some(corners) = corners {
            out.element("x:Anchor", &corners.map(|part| part.to_string()).join(", "));
        }
    }

    /// Adds one of the controls that Excel has itself.
    pub fn add_control(
        &mut self,
        shape: &Shape,
        object: &Object,
        spot: &Spot,
        context: &mut Context<'_>,
    ) {
        let mut out = Xml::piece();
        Self::start(shape, CONTROL, spot, context, &mut out);
        let kind = object.kind;
        if kind == object::BUTTON {
            out.attribute("o:button", "t");
        }
        let look = context.look(shape);
        let is_filled = Self::colors(&look, true, &mut out);
        if is_filled {
            out.start("v:fill");
            out.optional("color2", color_text(&look, property::FILL_BACK_COLOR));
            out.attribute("o:detectmouseclick", "t").end();
        }
        if matches!(kind, object::CHECK_BOX | object::RADIO) {
            out.start("v:path");
            for name in ["shadowok", "strokeok", "fillok"] {
                out.attribute(name, "t");
            }
            out.end();
        }
        out.start("o:lock").attribute("v:ext", "edit");
        out.attribute("rotation", "t");
        if matches!(kind, object::SPINNER..=object::LIST | object::DROP_DOWN) {
            out.attribute("text", "t");
        }
        out.end();
        if let Some(text) = &object.text {
            text_box(text, true, &look, context.styles, &mut out);
        }
        Self::start_data(object_type(kind), spot.flags, Some(&spot.corners), &mut out);
        unless("x:Locked", object.flags & 1 != 0, &mut out);
        unless("x:PrintObject", object.flags & 1 << 4 != 0, &mut out);
        mark("x:Disabled", object.flags & 1 << 7 != 0, &mut out);
        let has_look = !matches!(
            kind,
            object::DIALOG | object::SPINNER | object::SCROLL_BAR | object::LIST
        );
        unless("x:AutoFill", !has_look, &mut out);
        let has_line = matches!(kind, object::BUTTON | object::GROUP_BOX) || !has_look;
        unless("x:AutoLine", has_line, &mut out);
        macro_of(object, context, &mut out);
        if let Some(text) = &object.text {
            alignment(text, &mut out);
            unless("x:LockText", text.is_locked(), &mut out);
            if kind == object::BUTTON {
                let [does, key] = text.control;
                for (bit, name) in ["x:Default", "x:Help", "x:Cancel", "x:Dismiss"]
                    .into_iter()
                    .enumerate()
                {
                    mark(name, does >> bit & 1 != 0, &mut out);
                }
                if key != 0 {
                    number("x:Accel", key, &mut out);
                }
            }
            mark("x:SecretEdit", text.flags >> 15 != 0, &mut out);
        }
        if let Some((state, key, is_flat)) = object.check {
            if state != 0 {
                number("x:Checked", state, &mut out);
            }
            if key != 0 {
                number("x:Accel", key, &mut out);
            }
            mark("x:FirstButton", object.is_first_button, &mut out);
            formula("x:FmlaLink", object.linked_cell.as_ref(), context, &mut out);
            mark("x:NoThreeD", is_flat, &mut out);
        }
        if let Some((key, is_flat)) = object.group_box {
            if key != 0 {
                number("x:Accel", key, &mut out);
            }
            mark("x:NoThreeD", is_flat, &mut out);
        }
        if let Some([kind, has_lines, scrolls]) = object.edit {
            let kinds = ["Text", "Integer", "Number", "Reference", "Formula"];
            if let Some(kind) = kinds.get(usize::from(kind)).filter(|_| kind != 0) {
                out.element("x:VTEdit", kind);
            }
            mark("x:MultiLine", has_lines != 0, &mut out);
            mark("x:VScroll", scrolls != 0, &mut out);
        }
        if let Some(scroll) = &object.scroll {
            if object.check.is_none() {
                formula("x:FmlaLink", object.linked_cell.as_ref(), context, &mut out);
            }
            let names = ["x:Val", "x:Min", "x:Max", "x:Inc", "x:Page"];
            for (name, value) in names.into_iter().zip(scroll.values) {
                number(name, value, &mut out);
            }
            mark("x:Horiz", scroll.is_horizontal, &mut out);
            number("x:Dx", scroll.width, &mut out);
            mark("x:NoThreeD", scroll.flags & 8 != 0, &mut out);
        }
        if let Some(list) = &object.list {
            Self::list(list, context, &mut out);
        }
        out.end().end();
        self.insert(CONTROL, out, context);
    }

    fn list(list: &List, context: &mut Context<'_>, out: &mut Xml) {
        formula("x:FmlaRange", list.range.as_ref(), context, out);
        number("x:Sel", list.selected, out);
        mark("x:NoThreeD2", list.flags & 8 != 0, out);
        let kinds = ["Single", "Multi", "Extend", "Single"];
        let kind = usize::from(list.flags >> 4 & 3);
        out.element("x:SelType", kinds[kind]);
        let chosen = (1..)
            .zip(&list.choices)
            .filter(|(_, is_chosen)| **is_chosen);
        let chosen = chosen.map(|(number, _): (i32, _)| number.to_string());
        let chosen = chosen.collect::<Vec<_>>().join(", ");
        if !chosen.is_empty() {
            out.element("x:MultiSel", &chosen);
        }
        out.element("x:LCT", "Normal");
        for item in &list.items {
            out.element("x:ListItem", item);
        }
        if let Some((style, lines)) = list.drop {
            let styles = ["Combo", "ComboEdit", "Simple", "Combo"];
            out.element("x:DropStyle", styles[usize::from(style & 3)]);
            number("x:DropLines", lines, out);
        }
    }

    /// Writes which picture a shape shows.
    fn image(&mut self, shape: &Shape, title: &str, context: &mut Context<'_>, out: &mut Xml) {
        let number = shape.properties.get(property::BLIP).unwrap_or(0);
        let Some(picture) = context.picture(number) else {
            context.report.leave_out("pictures without their data");
            return;
        };
        let part = self.part(context);
        let id = context.package.relate(part, "image", picture);
        out.start("v:imagedata").attribute("o:relid", id);
        out.attribute("o:title", title);
        let look = context.look(shape);
        let names = ["croptop", "cropbottom", "cropleft", "cropright"];
        for (number, name) in (property::CROP_TOP..).zip(names) {
            let part = look.number(number, 0);
            if part != 0 {
                out.attribute(name, format!("{part}f"));
            }
        }
        for (number, name, usual) in [
            (property::CONTRAST, "gain", 1 << 16),
            (property::BRIGHTNESS, "blacklevel", 0),
        ] {
            let value = look.number(number, usual);
            if value != usual {
                out.attribute(name, format!("{value}f"));
            }
        }
        for (bit, name) in [(2, "grayscale"), (1, "bilevel")] {
            if look.flag(property::BLIP_BOOLEANS, bit, false) {
                out.attribute(name, "t");
            }
        }
        out.end();
    }

    /// Adds the picture of an embedded object, of an ActiveX control, or of cells.
    pub fn add_picture(
        &mut self,
        shape: &Shape,
        object: &Object,
        spot: &Spot,
        context: &mut Context<'_>,
    ) {
        let is_control = object.picture_flags & IS_CONTROL != 0;
        let kind = if is_control { CONTROL } else { PICTURE };
        let mut out = Xml::piece();
        Self::start(shape, kind, spot, context, &mut out);
        let look = context.look(shape);
        if Self::colors(&look, false, &mut out) {
            out.start("v:fill");
            out.optional("color2", color_text(&look, property::FILL_BACK_COLOR));
            out.end();
        }
        self.image(shape, "", context, &mut out);
        if is_control {
            out.start("o:lock").attribute("v:ext", "edit");
            out.attribute("rotation", "t").end();
        }
        Self::start_data("Pict", spot.flags, Some(&spot.corners), &mut out);
        unless("x:Locked", object.flags & 1 != 0, &mut out);
        unless("x:PrintObject", object.flags & 1 << 4 != 0, &mut out);
        mark("x:Disabled", object.flags & 1 << 7 != 0, &mut out);
        out.element("x:CF", "Pict");
        mark("x:AutoPict", object.picture_flags & 1 != 0, &mut out);
        macro_of(object, context, &mut out);
        if let Some(embedded) = &object.embedded {
            if object.picture_flags & IS_CAMERA != 0 {
                formula("x:FmlaPict", embedded.formula.as_ref(), context, &mut out);
                mark("x:Camera", true, &mut out);
            }
            let (cell, range) = (&embedded.linked_cell, &embedded.list_range);
            formula("x:FmlaLink", cell.as_ref(), context, &mut out);
            formula("x:FmlaRange", range.as_ref(), context, &mut out);
        }
        mark("x:MapOCX", is_control, &mut out);
        out.end().end();
        self.insert(kind, out, context);
    }

    /// Adds the box of a note.
    pub fn add_note(&mut self, note: &NoteBox<'_>, spot: &Spot, context: &mut Context<'_>) {
        let nothing = Shape::default();
        let shape = note.shape.unwrap_or(&nothing);
        let mut out = Xml::piece();
        out.start("v:shape");
        out.attribute("id", format!("_x0000_s{}", note.number));
        out.attribute("type", format!("#_x0000_t{TEXT_BOX}"));
        let visibility = if note.is_shown { "visible" } else { "hidden" };
        let style = format!(
            "position:absolute;margin-left:{};margin-top:{};width:{};height:{};z-index:{};visibility:{visibility}",
            points(spot.place.x),
            points(spot.place.y),
            points(spot.place.width),
            points(spot.place.height),
            spot.layer + 1,
        );
        out.attribute("style", style);
        let look = context.look(shape);
        let has_color = shape.properties.get(property::FILL_COLOR).is_some();
        let color = |number| {
            let color = color_text(&look, number).filter(|_| has_color);
            color.unwrap_or_else(|| "infoBackground [80]".to_string())
        };
        out.attribute("fillcolor", color(property::FILL_COLOR));
        out.attribute("o:insetmode", "auto");
        out.start("v:fill");
        let back = shape.properties.get(property::FILL_BACK_COLOR);
        let back = back.map_or(property::FILL_COLOR, |_| property::FILL_BACK_COLOR);
        out.attribute("color2", color(back)).end();
        out.start("v:shadow").attribute("on", "t");
        out.attribute("color", "black")
            .attribute("obscured", "t")
            .end();
        out.start("v:path").attribute("o:connecttype", "none").end();
        let usual = TextBox::default();
        let text = note.text.unwrap_or(&usual);
        text_box(text, false, &look, context.styles, &mut out);
        Self::start_data("Note", spot.flags, Some(&spot.corners), &mut out);
        out.element("x:AutoFill", "False");
        alignment(text, &mut out);
        number("x:Row", note.cell.0, &mut out);
        number("x:Column", note.cell.1, &mut out);
        mark("x:Visible", note.is_shown, &mut out);
        out.end().end();
        self.insert(TEXT_BOX, out, context);
    }

    /// Adds a picture of a header or a footer. Its name says in which part of which it stands.
    pub fn add_head(&mut self, shape: &Shape, layer: usize, context: &mut Context<'_>) {
        let Some(name) = shape.properties.text(property::NAME) else {
            context.report.leave_out("pictures in headers and footers");
            return;
        };
        let mut out = Xml::piece();
        out.start("v:shape").attribute("id", name.trim());
        out.attribute("o:spid", format!("_x0000_s{}", shape.id));
        out.attribute("type", format!("#_x0000_t{PICTURE}"));
        let [width, height] = shape.size.unwrap_or([64, 64]);
        let size = |pixels: u32| points(i64::from(pixels) * super::sizes::PIXEL);
        let style = format!(
            "position:absolute;margin-left:0;margin-top:0;width:{};height:{};z-index:{}",
            size(width),
            size(height),
            layer + 1,
        );
        out.attribute("style", style);
        let title = shape.properties.text(property::BLIP + 1);
        self.image(shape, &title.unwrap_or_default(), context, &mut out);
        out.start("o:lock").attribute("v:ext", "edit");
        out.attribute("rotation", "t").end().end();
        self.insert(PICTURE, out, context);
    }

    /// Finishes the part and gives the name of the sheet's relationship to it. `blocks` are the
    /// blocks of 1,024 numbers that its shapes have.
    pub fn finish(
        self,
        blocks: std::ops::RangeInclusive<u32>,
        context: &mut Context<'_>,
    ) -> Option<String> {
        let (part, shapes) = (self.part?, self.shapes?);
        let mut out = Xml::new();
        out.start("xml");
        for (name, space) in [
            ("xmlns:v", "urn:schemas-microsoft-com:vml"),
            ("xmlns:o", "urn:schemas-microsoft-com:office:office"),
            ("xmlns:x", "urn:schemas-microsoft-com:office:excel"),
        ] {
            out.attribute(name, space);
        }
        out.start("o:shapelayout").attribute("v:ext", "edit");
        out.start("o:idmap").attribute("v:ext", "edit");
        let blocks = blocks.map(|block| block.to_string());
        let blocks = blocks.collect::<Vec<_>>().join(",");
        out.attribute("data", blocks).end().end();
        for kind in &self.kinds {
            write_kind(*kind, &mut out);
        }
        out.insert(shapes).end();
        context.package.set_bytes(part, out.into_bytes());
        let sheet = context.part;
        Some(context.package.relate(sheet, "vmlDrawing", part))
    }
}

/// Describes a kind of shapes, as Excel does.
fn write_kind(kind: u16, out: &mut Xml) {
    out.start("v:shapetype");
    out.attribute("id", format!("_x0000_t{kind}"));
    out.attribute("coordsize", "21600,21600");
    out.attribute("o:spt", kind);
    if kind != PICTURE {
        out.attribute("path", "m,l,21600r21600,l21600,xe");
        out.start("v:stroke").attribute("joinstyle", "miter").end();
        out.start("v:path");
        if kind == CONTROL {
            for name in ["shadowok", "o:extrusionok", "strokeok", "fillok"] {
                out.attribute(name, "f");
            }
        } else {
            out.attribute("gradientshapeok", "t");
        }
        out.attribute("o:connecttype", "rect").end();
        if kind == CONTROL {
            out.start("o:lock").attribute("v:ext", "edit");
            out.attribute("shapetype", "t").end();
        }
        out.end();
        return;
    }
    out.attribute("o:preferrelative", "t");
    out.attribute("path", "m@4@5l@4@11@9@11@9@5xe");
    out.attribute("filled", "f").attribute("stroked", "f");
    out.start("v:stroke").attribute("joinstyle", "miter").end();
    out.start("v:formulas");
    for formula in [
        "if lineDrawn pixelLineWidth 0",
        "sum @0 1 0",
        "sum 0 0 @1",
        "prod @2 1 2",
        "prod @3 21600 pixelWidth",
        "prod @3 21600 pixelHeight",
        "sum @0 0 1",
        "prod @6 1 2",
        "prod @7 21600 pixelWidth",
        "sum @8 21600 0",
        "prod @7 21600 pixelHeight",
        "sum @10 21600 0",
    ] {
        out.start("v:f").attribute("eqn", formula).end();
    }
    out.end();
    out.start("v:path").attribute("o:extrusionok", "f");
    out.attribute("gradientshapeok", "t");
    out.attribute("o:connecttype", "rect").end();
    out.start("o:lock").attribute("v:ext", "edit");
    out.attribute("aspectratio", "t").end().end();
}
