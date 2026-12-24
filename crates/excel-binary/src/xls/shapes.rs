//! Writes shapes, pictures, and groups as DrawingML.

use super::art::{Connection, Frame, Shape, property};
use super::charts::{CHART, chart};
use super::colors::{Look, Rgb, hexadecimal};
use super::forms::{TRAPEZOID, text_form, write_form};
use super::hyperlinks::link_of_shape;
use super::objects::{Object, TextBox, object};
use super::pictures::Picture;
use super::sheet::Context;
use super::sizes::{Box, Corners, PIXEL};
use super::stream::Substream;
use super::styles::FontLook;
use crate::records::Values;
use crate::xml::{RELATIONSHIPS, Xml, number};

const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const MAIN: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
const CHART_DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing";
const CHART_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml";

/// One in the fixed-point numbers of the old format.
const ONE: i64 = 1 << 16;

/// The part with the shapes of a sheet or a chart, which is there once a shape needs it.
pub(super) struct Canvas<'a, 'c> {
    pub context: &'a mut Context<'c>,
    pub objects: &'a [Object],
    pub connections: &'a [Connection],
    charts: &'a [(usize, &'a Substream<'a>)],
    /// The part of the chart that the shapes stand in.
    chart: Option<usize>,
    part: Option<usize>,
    out: Xml,
}

/// How a shape with a place in the sheet follows its cells.
fn edit_as(flags: u16) -> &'static str {
    match flags & 3 {
        0 => "twoCell",
        3 => "absolute",
        _ => "oneCell",
    }
}

/// An angle in 1/60,000 of a degree. Flips come after the rotation in the old format, and before
/// it in DrawingML, so a shape that is flipped once turns the other way.
fn angle(shape: &Shape) -> i64 {
    let rotation = shape.properties.get(property::ROTATION).unwrap_or(0);
    let rotation = i64::from(rotation.cast_signed());
    let turned = if shape.flips[0] == shape.flips[1] {
        rotation
    } else {
        -rotation
    };
    (turned * 60_000 / ONE).rem_euclid(21_600_000)
}

/// Where a shape would stand without its rotation. If that is closer to lying than to standing,
/// the old format has the place with its width and its height exchanged.
fn unturned(shape: &Shape, place: Box) -> Box {
    if (2_700_000..8_100_000).contains(&(angle(shape) % 10_800_000)) {
        place.turned()
    } else {
        place
    }
}

fn color(rgb: Rgb, opacity: i32, out: &mut Xml) {
    out.start("a:srgbClr").attribute("val", hexadecimal(rgb));
    let opacity = i64::from(opacity).clamp(0, ONE);
    if opacity < ONE {
        out.value("a:alpha", opacity * 100_000 / ONE);
    }
    out.end();
}

pub(super) fn solid(rgb: Rgb, opacity: i32, out: &mut Xml) {
    out.start("a:solidFill");
    color(rgb, opacity, out);
    out.end();
}

/// The place that a shape has in its group, on the sheet.
fn place_in_group(frame: Frame, group: Frame, place: &Box) -> Box {
    let frame = frame.map(i64::from);
    let [left, top, right, bottom] = group.map(i64::from);
    let across = |value: i64| {
        let part = i128::from(value - left) * i128::from(place.width);
        i64::try_from(part / i128::from((right - left).max(1))).unwrap_or(0)
    };
    let down = |value: i64| {
        let part = i128::from(value - top) * i128::from(place.height);
        i64::try_from(part / i128::from((bottom - top).max(1))).unwrap_or(0)
    };
    let (x, y) = (across(frame[0]), down(frame[1]));
    Box {
        x: place.x + x,
        y: place.y + y,
        width: (across(frame[2]) - x).max(0),
        height: (down(frame[3]) - y).max(0),
    }
}

/// The places of the shapes of a group.
pub(super) fn places<'s>(
    group: &'s Shape,
    place: Box,
) -> impl Iterator<Item = (&'s Shape, Box)> + 's {
    let frame = group.group_frame.unwrap_or([0, 0, 1, 1]);
    let place = unturned(group, place);
    group.children.iter().map(move |shape| {
        let child = shape.child_frame.unwrap_or(frame);
        (shape, place_in_group(child, frame, &place))
    })
}

impl<'a, 'c> Canvas<'a, 'c> {
    pub fn new(
        context: &'a mut Context<'c>,
        objects: &'a [Object],
        connections: &'a [Connection],
        charts: &'a [(usize, &'a Substream<'a>)],
    ) -> Self {
        let mut out = Xml::new();
        out.start("xdr:wsDr").attribute("xmlns:xdr", DRAWING);
        Self {
            context,
            objects,
            connections,
            charts,
            chart: None,
            part: None,
            out,
        }
        .with_names()
    }

    /// The shapes in a chart.
    pub fn in_chart(
        context: &'a mut Context<'c>,
        chart: usize,
        objects: &'a [Object],
        connections: &'a [Connection],
    ) -> Self {
        let mut out = Xml::new();
        out.start("c:userShapes").attribute("xmlns:c", CHART);
        out.attribute("xmlns:cdr", CHART_DRAWING);
        Self {
            context,
            objects,
            connections,
            charts: &[],
            chart: Some(chart),
            part: None,
            out,
        }
        .with_names()
    }

    fn with_names(mut self) -> Self {
        self.out
            .attribute("xmlns:a", MAIN)
            .attribute("xmlns:r", RELATIONSHIPS);
        self
    }

    fn part(&mut self) -> usize {
        if let Some(part) = self.part {
            return part;
        }
        // Those of charts stand behind those of all sheets.
        let (number, content_type) = match self.chart {
            None => (self.context.number + 1, CONTENT_TYPE),
            Some(_) => {
                let sheets = self.context.globals.sheets.len();
                (sheets + self.context.art.chart_count, CHART_CONTENT_TYPE)
            }
        };
        let name = format!("xl/drawings/drawing{number}.xml");
        let part = self.context.package.add(name, content_type, Vec::new());
        self.part = Some(part);
        part
    }

    /// Finishes the part and gives the name of the relationship to it.
    pub fn finish(mut self) -> Option<String> {
        let part = self.part?;
        self.out.end();
        let mut out = std::mem::replace(&mut self.out, Xml::new());
        if self.chart.is_some() {
            out = out.with_prefix("xdr", "cdr");
        }
        let package = &mut *self.context.package;
        package.set_bytes(part, out.into_bytes());
        Some(match self.chart {
            None => package.relate(self.context.part, "drawing", part),
            Some(chart) => package.relate(chart, "chartUserShapes", part),
        })
    }

    fn object(&self, shape: &Shape) -> Option<&'a Object> {
        self.objects.get(shape.object?)
    }

    /// Adds a shape that stands between two corners.
    pub fn add(&mut self, shape: &Shape, flags: u16, corners: &Corners, place: Box) {
        let mut piece = Xml::piece();
        self.write(shape, place, &mut piece);
        if piece.is_empty() {
            return;
        }
        self.part();
        let object = self.object(shape);
        let out = &mut self.out;
        out.start("xdr:twoCellAnchor");
        if flags & 3 != 0 {
            out.attribute("editAs", edit_as(flags));
        }
        for (name, corner) in [("xdr:from", &corners[..4]), ("xdr:to", &corners[4..])] {
            out.start(name);
            for (name, value) in [
                ("xdr:col", i64::from(corner[0])),
                ("xdr:colOff", i64::from(corner[1]) * PIXEL),
                ("xdr:row", i64::from(corner[2])),
                ("xdr:rowOff", i64::from(corner[3]) * PIXEL),
            ] {
                out.element(name, &value.to_string());
            }
            out.end();
        }
        out.insert(piece);
        let has = |bit: u16| object.is_none_or(|object| object.flags & bit != 0);
        out.start("xdr:clientData")
            .flag("fLocksWithSheet", has(1), true)
            .flag("fPrintsWithSheet", has(1 << 4), true)
            .end()
            .end();
    }

    /// Adds a shape to a chart with this size.
    pub fn add_in_chart(&mut self, shape: &Shape, size: Box) {
        let Some((_, anchor)) = &shape.anchor else {
            self.context.report.leave_out("shapes without a place");
            return;
        };
        let part = |(low, high): (u16, i16)| {
            let value = i32::from(high) << 16 | i32::from(low);
            f64::from(value) / 4_000.0
        };
        let [left, top, right, bottom] = anchor.map(part);
        #[expect(
            clippy::cast_possible_truncation,
            reason = "it is not larger than a sheet"
        )]
        let at = |share: f64, whole: i64| {
            (share.clamp(-1_000.0, 1_000.0) * f64::from(i32::try_from(whole).unwrap_or(0))) as i64
        };
        let (x, y) = (at(left, size.width), at(top, size.height));
        let place = Box {
            x,
            y,
            width: (at(right, size.width) - x).max(0),
            height: (at(bottom, size.height) - y).max(0),
        };
        let mut piece = Xml::piece();
        self.write(shape, place, &mut piece);
        if piece.is_empty() {
            return;
        }
        self.part();
        let out = &mut self.out;
        out.start("cdr:relSizeAnchor");
        for (name, corner) in [("cdr:from", [left, top]), ("cdr:to", [right, bottom])] {
            out.start(name);
            for (name, value) in ["cdr:x", "cdr:y"].into_iter().zip(corner) {
                out.element(name, &number(value.clamp(0.0, 1.0)));
            }
            out.end();
        }
        out.insert(piece).end();
    }

    /// Adds the chart that a sheet consists of.
    pub fn add_chart_alone(&mut self, stream: &Substream<'_>, place: Box) {
        let mut names = Xml::piece();
        names.start("xdr:cNvPr").attribute("id", 2);
        names.attribute("name", "Chart 1").end();
        let mut piece = Xml::piece();
        if !self.write_chart(stream, names, place, &mut piece) {
            return;
        }
        let out = &mut self.out;
        out.start("xdr:absoluteAnchor");
        out.start("xdr:pos")
            .attribute("x", 0)
            .attribute("y", 0)
            .end();
        out.start("xdr:ext").attribute("cx", place.width);
        out.attribute("cy", place.height).end();
        out.insert(piece).start("xdr:clientData").end().end();
    }

    /// Writes the frame of a chart and the part with the chart itself, if there is one.
    fn write_chart(
        &mut self,
        stream: &Substream<'_>,
        names: Xml,
        place: Box,
        out: &mut Xml,
    ) -> bool {
        let Some(chart) = chart(stream, place, self.context) else {
            return false;
        };
        let part = self.part();
        let id = self.context.package.relate(part, "chart", chart);
        out.start("xdr:graphicFrame").attribute("macro", "");
        out.start("xdr:nvGraphicFramePr").insert(names);
        out.start("xdr:cNvGraphicFramePr").end().end();
        out.start("xdr:xfrm");
        out.start("a:off").attribute("x", place.x);
        out.attribute("y", place.y).end();
        out.start("a:ext").attribute("cx", place.width);
        out.attribute("cy", place.height).end().end();
        out.start("a:graphic")
            .start("a:graphicData")
            .attribute("uri", CHART);
        out.start("c:chart").attribute("xmlns:c", CHART);
        out.attribute("r:id", id).end().end().end().end();
        true
    }

    /// Writes the frame of a chart that a shape stands for.
    fn write_chart_of(&mut self, shape: &Shape, place: Box, out: &mut Xml) {
        let mut charts = self.charts.iter();
        let chart = charts.find(|(object, _)| Some(*object) == shape.object);
        let mut names = Xml::piece();
        self.write_names(shape, "Chart", &mut names);
        if !chart.is_some_and(|(_, chart)| self.write_chart(chart, names, place, out)) {
            self.context.report.leave_out("charts without their data");
        }
    }

    /// Writes a shape into an anchor or into a group.
    fn write(&mut self, shape: &Shape, place: Box, out: &mut Xml) {
        let object = self.object(shape);
        if object.is_some_and(|object| object.kind == object::CHART) {
            self.write_chart_of(shape, place, out);
        } else if shape.is_group {
            self.write_group(shape, place, out);
        } else if shape.form == 75 {
            self.write_picture(shape, place, out);
        } else if matches!(shape.form, 32..=40) {
            self.write_connector(shape, place, out);
        } else {
            self.write_shape(shape, place, out);
        }
    }

    fn look<'s>(&'s self, shape: &'s Shape) -> Look<'s> {
        self.context.look(shape)
    }

    fn write_group(&mut self, shape: &Shape, place: Box, out: &mut Xml) {
        let mut inside = Xml::piece();
        for (child, place) in places(shape, place) {
            if !super::drawn::stands_elsewhere(child, self.objects) {
                self.write(child, place, &mut inside);
            }
        }
        if inside.is_empty() {
            return;
        }
        out.start("xdr:grpSp").start("xdr:nvGrpSpPr");
        self.write_names(shape, "Group", out);
        out.start("xdr:cNvGrpSpPr").end().end();
        out.start("xdr:grpSpPr").attribute("bwMode", "auto");
        Self::write_place(shape, place, out);
        out.end().insert(inside).end();
    }

    /// The number, the name, and what stands behind the shape.
    fn write_names(&mut self, shape: &Shape, kind: &str, out: &mut Xml) {
        let text = |number: u16| shape.properties.text(number);
        let name = text(property::NAME);
        out.start("xdr:cNvPr").attribute("id", shape.id);
        out.attribute("name", name.unwrap_or_else(|| shape.usual_name(kind)));
        out.optional("descr", text(property::DESCRIPTION));
        let is_hidden = self.look(shape).flag(property::SHAPE_BOOLEANS, 1, false);
        out.flag("hidden", is_hidden, false);
        let link = shape.properties.data(property::LINK).map(link_of_shape);
        match link {
            Some(Ok(link)) => {
                let part = self.part();
                let package = &mut *self.context.package;
                let id = if link.is_inside {
                    package.relate_place(part, "hyperlink", &link.target)
                } else {
                    package.relate_out(part, "hyperlink", &link.target)
                };
                out.start("a:hlinkClick").attribute("r:id", id);
                out.optional("tooltip", text(property::TIP)).end();
            }
            Some(Err(_)) => self
                .context
                .report
                .leave_out("links of shapes that are not readable"),
            None => {}
        }
        out.end();
    }

    fn write_place(shape: &Shape, place: Box, out: &mut Xml) {
        let angle = angle(shape);
        let place = unturned(shape, place);
        out.start("a:xfrm");
        if angle != 0 {
            out.attribute("rot", angle);
        }
        out.flag("flipH", shape.flips[0], false);
        out.flag("flipV", shape.flips[1] && shape.form != TRAPEZOID, false);
        for (place_name, size_name) in [("a:off", "a:ext"), ("a:chOff", "a:chExt")] {
            out.start(place_name).attribute("x", place.x);
            out.attribute("y", place.y).end();
            out.start(size_name).attribute("cx", place.width);
            out.attribute("cy", place.height).end();
            if !shape.is_group {
                break;
            }
        }
        out.end();
    }

    fn start(&self, name: &'static str, object: Option<&Object>, out: &mut Xml) {
        let of = |tokens: Option<&Vec<u8>>| {
            let text = tokens.and_then(|tokens| self.context.formula(tokens));
            text.unwrap_or_default()
        };
        let macro_name = object.and_then(|object| object.macro_name.as_ref());
        let macro_name = macro_name.and_then(|tokens| self.context.macro_name(tokens));
        out.start(name)
            .attribute("macro", macro_name.unwrap_or_default());
        if name == "xdr:sp" {
            let text = object.and_then(|object| object.text.as_ref());
            out.attribute("textlink", of(text.and_then(|text| text.cell.as_ref())));
            let is_open = text.is_some_and(|text| !text.is_locked());
            out.flag("fLocksText", !is_open, true);
        }
    }

    fn write_shape(&mut self, shape: &Shape, place: Box, out: &mut Xml) {
        let object = self.object(shape);
        let kind = kind_name(object, shape);
        self.start("xdr:sp", object, out);
        out.start("xdr:nvSpPr");
        self.write_names(shape, kind, out);
        out.start("xdr:cNvSpPr");
        let is_text_box = shape.form == 202;
        out.flag("txBox", is_text_box, false);
        self.write_locks("a:spLocks", shape, out);
        out.end().end();
        let letters = text_form(shape.form);
        self.write_properties(shape, place, letters.is_some(), out);
        if let Some(form) = letters {
            self.write_letters(shape, form, out);
        } else if let Some(text) = object.and_then(|object| object.text.as_ref())
            && !text.rich.text.is_empty()
        {
            self.write_text(shape, text, out);
        }
        out.end();
    }

    fn write_locks(&self, name: &'static str, shape: &Shape, out: &mut Xml) {
        let keeps_aspect = self.look(shape).flag(property::LOCKS, 7, false);
        out.start(name).flag("noChangeAspect", keeps_aspect, false);
        let has_arrows = !matches!(shape.form, 20 | 32..=40) && !shape.is_drawn();
        out.flag("noChangeArrowheads", has_arrows, false).end();
    }

    fn write_connector(&mut self, shape: &Shape, place: Box, out: &mut Xml) {
        self.start("xdr:cxnSp", self.object(shape), out);
        out.start("xdr:nvCxnSpPr");
        self.write_names(shape, "AutoShape", out);
        out.start("xdr:cNvCxnSpPr");
        self.write_locks("a:cxnSpLocks", shape, out);
        let mut connections = self.connections.iter();
        if let Some(connection) = connections.find(|other| other.connector == shape.id) {
            for (name, (other, place)) in ["a:stCxn", "a:endCxn"].into_iter().zip(connection.ends) {
                if other != 0 && place < 0xFFFF {
                    out.start(name).attribute("id", other);
                    out.attribute("idx", place).end();
                }
            }
        }
        out.end().end();
        self.write_properties(shape, place, false, out);
        out.end();
    }

    fn write_picture(&mut self, shape: &Shape, place: Box, out: &mut Xml) {
        let mut fill = Xml::piece();
        let number = shape.properties.get(property::BLIP).unwrap_or(0);
        if !self.write_blip(shape, number, &mut fill) {
            self.context.report.leave_out("pictures without their data");
            return;
        }
        self.start("xdr:pic", self.object(shape), out);
        out.start("xdr:nvPicPr");
        self.write_names(shape, "Picture", out);
        out.start("xdr:cNvPicPr");
        self.write_locks("a:picLocks", shape, out);
        out.end().end();
        out.start("xdr:blipFill").insert(fill);
        let look = self.look(shape);
        // Top, bottom, left, and right in the old format.
        let crop = |index: u16| {
            let part = look.number(property::CROP_TOP + index, 0);
            i64::from(part) * 100_000 / ONE
        };
        out.start("a:srcRect");
        for (name, index) in [("l", 2), ("t", 0), ("r", 3), ("b", 1)] {
            if crop(index) != 0 {
                out.attribute(name, crop(index));
            }
        }
        out.end();
        out.start("a:stretch").start("a:fillRect").end().end();
        out.end();
        self.write_properties(shape, place, false, out);
        out.end();
    }

    /// Writes a picture that is in the workbook or outside of it, and says whether there is one.
    fn write_blip(&mut self, shape: &Shape, number: u32, out: &mut Xml) -> bool {
        let inside = self.context.picture(number);
        let flags = shape.properties.get(property::BLIP_FLAGS).unwrap_or(0);
        // The name says where it came from, or where it is still.
        let outside = shape.properties.text(property::BLIP + 1);
        let outside = outside.filter(|_| flags & 8 != 0 || flags & 3 != 0 && inside.is_none());
        if inside.is_none() && outside.is_none() {
            return false;
        }
        let part = self.part();
        out.start("a:blip");
        if let Some(inside) = inside {
            let id = self.context.package.relate(part, "image", inside);
            out.attribute("r:embed", id);
        }
        if let Some(outside) = outside {
            let address = super::hyperlinks::address_of_path(&outside);
            let id = self.context.package.relate_out(part, "image", &address);
            out.attribute("r:link", id);
        }
        let look = self.look(shape);
        if let Some(transparent) = look.color(property::TRANSPARENT) {
            out.start("a:clrChange");
            for (name, opacity) in [("a:clrFrom", 1 << 16), ("a:clrTo", 0)] {
                out.start(name);
                color(transparent, opacity, out);
                out.end();
            }
            out.end();
        }
        let light = i64::from(look.number(property::BRIGHTNESS, 0)) * 100_000 / 0x8000;
        let contrast = i64::from(look.number(property::CONTRAST, 1 << 16));
        let contrast = if contrast <= ONE {
            (contrast - ONE) * 100_000 / ONE
        } else {
            100_000 - ONE * 100_000 / contrast
        };
        if light != 0 || contrast != 0 {
            out.start("a:lum");
            for (name, value) in [("bright", light), ("contrast", contrast)] {
                if value != 0 {
                    out.attribute(name, value);
                }
            }
            out.end();
        }
        if look.flag(property::BLIP_BOOLEANS, 2, false) {
            out.start("a:grayscl").end();
        }
        if look.flag(property::BLIP_BOOLEANS, 1, false) {
            out.start("a:biLevel").attribute("thresh", 50_000).end();
        }
        out.end();
        true
    }

    /// The place, the form, the fill, the line, and the shadow.
    fn write_properties(&mut self, shape: &Shape, place: Box, is_text: bool, out: &mut Xml) {
        out.start("xdr:spPr").attribute("bwMode", "auto");
        Self::write_place(shape, place, out);
        let form = if is_text { 1 } else { shape.form };
        let place = unturned(shape, place);
        if !write_form(form, &shape.properties, &place, shape.flips[1], out) {
            self.context.report.leave_out("the exact forms of shapes");
        }
        if is_text {
            out.start("a:noFill").end();
        } else {
            self.write_fill(shape, out);
            self.write_line(shape, out);
            self.write_shadow(shape, out);
        }
        out.end();
    }

    fn write_fill(&mut self, shape: &Shape, out: &mut Xml) {
        let fill = Fill::of(&self.look(shape), shape.has_usual_fill());
        let number = shape.properties.get(property::FILL_BLIP).unwrap_or(0);
        let (inside, is_tiled, instead) = match fill {
            Fill::None => {
                out.start("a:noFill").end();
                return;
            }
            Fill::Solid(rgb, opacity) => {
                solid(rgb, opacity, out);
                return;
            }
            Fill::Gradient(xml) => {
                out.insert(xml);
                return;
            }
            Fill::Pattern { front, back } => {
                let art = &mut *self.context.art;
                let blip = art.pictures.blip(number);
                let picture = blip.and_then(|blip| Picture::pattern(blip, front, back));
                let inside = picture.map(|picture| art.media.add(picture, self.context.package));
                (inside, true, front)
            }
            Fill::Picture { is_tiled, instead } => {
                (self.context.picture(number), is_tiled, instead)
            }
        };
        if let Some(inside) = inside {
            let part = self.part();
            let id = self.context.package.relate(part, "image", inside);
            write_picture_fill(&id, is_tiled, out);
        } else {
            solid(instead, 1 << 16, out);
        }
    }

    fn write_line(&self, shape: &Shape, out: &mut Xml) {
        write_line(&self.look(shape), shape.form != 75, "a:ln", out);
    }

    fn write_shadow(&self, shape: &Shape, out: &mut Xml) {
        let look = self.look(shape);
        if !look.flag(property::SHADOW_BOOLEANS, 1, false) {
            return;
        }
        let Some(rgb) = look.color(property::SHADOW_COLOR) else {
            return;
        };
        let [x, y] = [property::SHADOW_X, property::SHADOW_Y]
            .map(|number| f64::from(look.number(number, 0x6338)));
        out.start("a:effectLst").start("a:outerShdw");
        out.attribute("dist", whole(x.hypot(y)));
        let direction = y.atan2(x).to_degrees().rem_euclid(360.0) * 60_000.0;
        out.attribute("dir", whole(direction) % 21_600_000);
        out.attribute("algn", "ctr").attribute("rotWithShape", 0);
        color(rgb, look.number(property::SHADOW_OPACITY, 1 << 16), out);
        out.end().end();
    }

    /// Writes the letters that a shape consists of.
    fn write_letters(&mut self, shape: &Shape, form: &str, out: &mut Xml) {
        let text = shape.properties.text(property::ART_TEXT);
        let font = shape.properties.text(property::ART_TEXT_FONT);
        out.start("xdr:txBody").start("a:bodyPr");
        out.attribute("wrap", "none").attribute("fromWordArt", 1);
        out.start("a:prstTxWarp").attribute("prst", form);
        out.start("a:avLst").end().end().end();
        out.start("a:lstStyle").end();
        let look = self.look(shape);
        let size = i64::from(look.number(property::ART_TEXT_SIZE, 36 << 16)) * 100 / ONE;
        let marks = [("b", 5), ("i", 4)].map(|(name, bit)| {
            let is_on = look.flag(property::ART_TEXT_FLAGS, bit, false);
            (name, u8::from(is_on))
        });
        // The line comes before the fill, and the shadow after it.
        let mut colors = Xml::piece();
        write_line(&look, true, "a:ln", &mut colors);
        self.write_fill(shape, &mut colors);
        self.write_shadow(shape, &mut colors);
        for line in text.unwrap_or_default().split(['\r', '\n']) {
            out.start("a:p").start("a:pPr").attribute("algn", "ctr");
            out.attribute("rtl", 0).end();
            out.start("a:r").start("a:rPr");
            out.attribute("sz", size.clamp(100, 400_000));
            for (name, value) in marks {
                out.attribute(name, value);
            }
            out.insert(colors.clone());
            for name in ["a:latin", "a:ea", "a:cs"] {
                let font = font.as_deref().unwrap_or("Arial");
                out.start(name).attribute("typeface", font).end();
            }
            out.end().element("a:t", line).end().end();
        }
        out.end();
    }

    fn write_text(&self, shape: &Shape, text: &TextBox, out: &mut Xml) {
        let look = self.look(shape);
        out.start("xdr:txBody").start("a:bodyPr");
        match text.rotation {
            1 => {
                out.attribute("vert", "wordArtVert");
            }
            2 => {
                out.attribute("vert", "vert270");
            }
            3 => {
                out.attribute("vert", "vert");
            }
            _ => {}
        }
        out.attribute("vertOverflow", "clip");
        let wraps = look.number(property::WRAP, 0) != 2;
        out.attribute("wrap", if wraps { "square" } else { "none" });
        let (horizontal, vertical) = (text.horizontal(), text.vertical());
        let has_own_margins = !look.flag(property::TEXT_FLAGS, 3, false);
        for (index, (name, usual)) in [("lIns", 91_440), ("tIns", 45_720), ("rIns", 91_440)]
            .into_iter()
            .chain([("bIns", 45_720)])
            .enumerate()
        {
            let number = property::TEXT_LEFT + u16::try_from(index).expect("four sides");
            let margin = if has_own_margins {
                look.number(number, usual)
            } else {
                // What Excel makes of margins that it chooses itself.
                match index {
                    0 => 27_432,
                    1 => 22_860,
                    2 if horizontal != 1 => 27_432,
                    3 if vertical != 1 => 22_860,
                    _ => 0,
                }
            };
            out.attribute(name, margin);
        }
        out.attribute(
            "anchor",
            ["t", "t", "ctr", "b", "just", "t", "t", "dist"][usize::from(vertical)],
        );
        out.attribute("upright", 1);
        if look.flag(property::TEXT_FLAGS, 1, false) {
            out.start("a:spAutoFit").end();
        }
        out.end().start("a:lstStyle").end();
        let alignment = ["l", "l", "ctr", "r", "just", "l", "l", "dist"][usize::from(horizontal)];
        for line in text.lines(self.context.styles) {
            out.start("a:p").start("a:pPr").attribute("algn", alignment);
            out.attribute("rtl", 0).start("a:defRPr");
            out.attribute("sz", 1_000).end().end();
            for (font, part) in line {
                out.start("a:r");
                write_font("a:rPr", &font, out);
                out.element("a:t", &part).end();
            }
            out.end();
        }
        out.end();
    }
}

fn whole(value: f64) -> i64 {
    // Such values are small, and what is behind the point does not matter.
    #[allow(clippy::cast_possible_truncation)]
    {
        value.round() as i64
    }
}

/// What is in an area, once its colors are known.
pub(super) enum Fill {
    None,
    /// A color with its opacity.
    Solid(Rgb, i32),
    Gradient(Xml),
    Pattern {
        front: Rgb,
        back: Rgb,
    },
    /// A picture, or a color where that is missing.
    Picture {
        is_tiled: bool,
        instead: Rgb,
    },
}

impl Fill {
    pub fn of(look: &Look<'_>, is_usual: bool) -> Self {
        let kind = look.number(property::FILL_KIND, 0);
        if !look.flag(property::FILL_BOOLEANS, 4, is_usual) || kind == 9 {
            return Self::None;
        }
        let front = look.color(property::FILL_COLOR).unwrap_or([0xFF; 3]);
        let back = look.color(property::FILL_BACK_COLOR).unwrap_or([0xFF; 3]);
        let opacity = look.number(property::FILL_OPACITY, 1 << 16);
        match kind {
            1 => Self::Pattern { front, back },
            2 | 3 => Self::Picture {
                is_tiled: kind == 2,
                instead: front,
            },
            4..=8 => {
                let back_opacity = look.number(property::FILL_BACK_OPACITY, 1 << 16);
                let mut xml = Xml::piece();
                write_gradient(
                    look,
                    kind,
                    [(front, opacity), (back, back_opacity)],
                    &mut xml,
                );
                Self::Gradient(xml)
            }
            _ => Self::Solid(front, opacity),
        }
    }
}

/// Writes a fill with the picture that a relationship leads to.
pub(super) fn write_picture_fill(id: &str, is_tiled: bool, out: &mut Xml) {
    out.start("a:blipFill").attribute("dpi", 0);
    out.attribute("rotWithShape", 0);
    out.start("a:blip").attribute("r:embed", id).end();
    out.start("a:srcRect").end();
    if is_tiled {
        write_tile(out);
    } else {
        out.start("a:stretch").start("a:fillRect").end().end();
    }
    out.end();
}

fn write_tile(out: &mut Xml) {
    out.start("a:tile");
    for (name, value) in [("tx", 0), ("ty", 0), ("sx", 100_000), ("sy", 100_000)] {
        out.attribute(name, value);
    }
    out.attribute("flip", "none").attribute("algn", "tl").end();
}

/// Writes the letters of a text into an element with this name.
pub(super) fn write_font(name: &'static str, font: &FontLook, out: &mut Xml) {
    out.start(name).attribute("sz", u32::from(font.height) * 5);
    out.attribute("b", u8::from(font.is_bold));
    out.attribute("i", u8::from(font.is_italic));
    let underline = match font.underline & 3 {
        0 => "none",
        2 => "dbl",
        _ => "sng",
    };
    out.attribute("u", underline);
    let strike = if font.is_struck {
        "sngStrike"
    } else {
        "noStrike"
    };
    out.attribute("strike", strike);
    let baseline = match font.script {
        1 => 30_000,
        2 => -25_000,
        _ => 0,
    };
    out.attribute("baseline", baseline);
    solid(font.color, 1 << 16, out);
    let names = if font.is_east_asian {
        ["a:latin", "a:ea"]
    } else {
        ["a:latin", "a:cs"]
    };
    for name in names {
        out.start(name).attribute("typeface", &font.name).end();
    }
    out.end();
}

pub(super) fn write_line(look: &Look<'_>, is_usual: bool, name: &'static str, out: &mut Xml) {
    let width = look.number(property::LINE_WIDTH, 9_525).max(0);
    out.start(name).attribute("w", width);
    let cap = match look.number(property::LINE_CAP, 2) {
        0 => Some("rnd"),
        1 => Some("sq"),
        _ => None,
    };
    out.optional("cap", cap);
    let compound = match look.number(property::LINE_STYLE, 0) {
        1 => Some("dbl"),
        2 => Some("thickThin"),
        3 => Some("thinThick"),
        4 => Some("tri"),
        _ => None,
    };
    out.optional("cmpd", compound);
    let rgb = look.color(property::LINE_COLOR);
    let Some(rgb) = rgb.filter(|_| look.flag(property::LINE_BOOLEANS, 3, is_usual)) else {
        out.start("a:noFill").end().end();
        return;
    };
    solid(rgb, look.number(property::LINE_OPACITY, 1 << 16), out);
    let dashes = match look.number(property::LINE_DASHING, 0) {
        1 => "sysDash",
        2 => "sysDot",
        3 => "sysDashDot",
        4 => "sysDashDotDot",
        5 => "dot",
        6 => "dash",
        7 => "lgDash",
        8 => "dashDot",
        9 => "lgDashDot",
        10 => "lgDashDotDot",
        _ => "",
    };
    if !dashes.is_empty() {
        out.value("a:prstDash", dashes);
    }
    match look.number(property::LINE_JOIN, 2) {
        0 => out.start("a:bevel").end(),
        1 => out.start("a:miter").attribute("lim", 800_000).end(),
        _ => out.start("a:round").end(),
    };
    for (name, kind, size) in [
        (
            "a:headEnd",
            property::LINE_START,
            property::LINE_START_WIDTH,
        ),
        ("a:tailEnd", property::LINE_END, property::LINE_END_WIDTH),
    ] {
        let kind = match look.number(kind, 0) {
            1 => "triangle",
            2 => "stealth",
            3 => "diamond",
            4 => "oval",
            5 => "arrow",
            _ => "none",
        };
        out.start(name);
        if kind != "none" {
            out.attribute("type", kind);
            for (name, number) in [("w", size), ("len", size + 1)] {
                let value = match look.number(number, 1) {
                    0 => "sm",
                    2 => "lg",
                    _ => "med",
                };
                out.attribute(name, value);
            }
        }
        out.end();
    }
    out.end();
}

/// A color with its opacity, and where it is in a gradient, in 1/65,536.
type Stop = (i64, Rgb, i32);

/// The stops of a gradient from its first color to its second one.
fn stops(look: &Look<'_>, colors: [(Rgb, i32); 2]) -> Vec<Stop> {
    let [first, second] = colors;
    let usual = vec![(0, first.0, first.1), (ONE, second.0, second.1)];
    let Some(data) = look.properties.data(property::FILL_SHADES) else {
        return usual;
    };
    let mut values = Values::new(data);
    let count = values.u16().unwrap_or(0);
    let mut stops = Vec::new();
    if values.skip(4).is_ok() {
        for _ in 0..count {
            let (Ok(color), Ok(place)) = (values.u32(), values.u32()) else {
                break;
            };
            if let Some(rgb) = look.resolve(color, 0) {
                stops.push((i64::from(place).min(ONE), rgb, first.1));
            }
        }
    }
    if stops.len() < 2 { usual } else { stops }
}

fn write_gradient(look: &Look<'_>, kind: i32, colors: [(Rgb, i32); 2], out: &mut Xml) {
    let stops = stops(look, colors);
    let focus = i64::from(look.number(property::FILL_FOCUS, 0)).clamp(-100, 100) * ONE / 100;
    let is_linear = !matches!(kind, 5 | 6);
    // The second color is at the focus, and the first one at both ends. It is the other way
    // around where the focus is negative.
    let middle = focus.abs();
    let mut list = Vec::new();
    for (place, rgb, opacity) in stops {
        let place = if focus < 0 { ONE - place } else { place };
        if is_linear {
            if middle > 0 {
                list.push((place * middle / ONE, rgb, opacity));
            }
            if middle < ONE {
                list.push((ONE - place * (ONE - middle) / ONE, rgb, opacity));
            }
        } else {
            // Here the first color of DrawingML is in the middle.
            let place = if middle > 0 { ONE - place } else { place };
            list.push((place, rgb, opacity));
        }
    }
    list.sort_by_key(|(place, ..)| *place);
    list.dedup();
    out.start("a:gradFill").attribute("rotWithShape", 1);
    out.start("a:gsLst");
    for (place, rgb, opacity) in list {
        out.start("a:gs").attribute("pos", place * 100_000 / ONE);
        color(rgb, opacity, out);
        out.end();
    }
    out.end();
    if is_linear {
        let angle = i64::from(look.number(property::FILL_ANGLE, 0));
        let angle = (90 * ONE - angle) * 60_000 / ONE;
        out.start("a:lin")
            .attribute("ang", angle.rem_euclid(21_600_000));
        out.attribute("scaled", 1).end();
    } else {
        let part = |index: u16| {
            let part = look.number(property::FILL_TO_LEFT + index, 0);
            i64::from(part) * 100_000 / ONE
        };
        out.start("a:path").attribute("path", "rect");
        out.start("a:fillToRect").attribute("l", part(0));
        out.attribute("t", part(1));
        out.attribute("r", 100_000 - part(2));
        out.attribute("b", 100_000 - part(3)).end().end();
    }
    out.end();
}

/// What Excel calls a shape that has no name of its own.
fn kind_name(object: Option<&Object>, shape: &Shape) -> &'static str {
    match object.map(|object| object.kind) {
        Some(object::LINE) => "Line",
        Some(object::RECTANGLE) => "Rectangle",
        Some(object::OVAL) => "Oval",
        Some(object::ARC) => "Arc",
        Some(object::TEXT) => "Text Box",
        Some(object::POLYGON) => "Freeform",
        Some(object::PICTURE) => "Picture",
        _ if shape.form == 202 => "Text Box",
        _ => "AutoShape",
    }
}
