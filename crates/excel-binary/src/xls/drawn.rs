//! Everything that is drawn on a sheet, and where the new format has it: shapes and pictures in
//! DrawingML, controls and the pictures of embedded objects in VML.

use super::art::{Drawing, DrawingGroup, Shape, property};
use super::build::{Bytes, Records};
use super::embedded::{Content, Counts, IS_CAMERA, Lists, Source, shows_something_else};
use super::notes::Notes;
use super::objects::{Object, TextBox, object};
use super::pictures::{Media, Picture, Pictures, bitmap_file};
use super::shapes::{Canvas, places};
use super::sheet::Context;
use super::sizes::{Box, Sizes};
use super::stream::{Biff, Substream};
use super::vml::{Boxes, Spot};
use super::{Report, kind};
use crate::xlsb::kind as new;
use office_common::OmResult;

/// Shapes have their numbers in blocks of this size.
const BLOCK: u32 = 1_024;

/// What the drawings of all sheets share.
pub(super) struct Art {
    pub pictures: Pictures,
    /// The pictures of headers and footers.
    heads: Pictures,
    pub media: Media,
    counts: Counts,
    pub vml_count: usize,
    pub chart_count: usize,
    /// How many blocks of numbers are taken.
    blocks: u32,
    pub is_head: bool,
}

impl Art {
    pub fn new(workbook: &Substream<'_>) -> Self {
        let mut heads = Vec::new();
        for record in &workbook.records {
            if record.kind == kind::HF_PICTURE {
                heads.extend_from_slice(record.data.get(14..).unwrap_or_default());
            }
        }
        Self {
            pictures: Pictures::new(DrawingGroup::read(&workbook.drawing)),
            heads: Pictures::new(DrawingGroup::read(&heads)),
            media: Media::default(),
            counts: Counts::default(),
            vml_count: 0,
            chart_count: 0,
            blocks: 0,
            is_head: false,
        }
    }

    /// The store of the pictures that are written now.
    pub fn store(&mut self) -> (&mut Pictures, &mut Media) {
        if self.is_head {
            (&mut self.heads, &mut self.media)
        } else {
            (&mut self.pictures, &mut self.media)
        }
    }

    pub fn group(&self) -> &DrawingGroup {
        if self.is_head {
            &self.heads.group
        } else {
            &self.pictures.group
        }
    }

    /// The number of the next chart.
    pub fn next_chart(&mut self) -> usize {
        self.chart_count += 1;
        self.chart_count
    }

    /// The first number that no shape has yet.
    fn next_number(&self) -> u32 {
        (self.blocks + 1) * BLOCK + 1
    }

    /// Takes the blocks of the numbers up to one that is still free, and gives which they are.
    fn take_blocks(&mut self, next: u32) -> std::ops::RangeInclusive<u32> {
        let first = self.blocks + 1;
        self.blocks = (next - 1) / BLOCK;
        first..=self.blocks.max(first)
    }
}

/// What a shape is for the new format.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Way {
    /// It becomes DrawingML.
    Drawn,
    /// It is written elsewhere, or not at all.
    Skipped,
    Control,
    /// The picture of something else.
    Shown,
}

fn way(shape: &Shape, objects: &[Object]) -> Way {
    let object = shape.object.and_then(|index| objects.get(index));
    let Some(object) = object else {
        return Way::Drawn;
    };
    match object.kind {
        object::NOTE => Way::Skipped,
        // The buttons of filters and lists are there whenever these are.
        object::DROP_DOWN if object.is_automatic() => Way::Skipped,
        _ if object.is_control() => Way::Control,
        _ if shows_something_else(object) => Way::Shown,
        _ => Way::Drawn,
    }
}

/// Whether a shape of a group is not written with the group.
pub(super) fn stands_elsewhere(shape: &Shape, objects: &[Object]) -> bool {
    way(shape, objects) != Way::Drawn
}

#[derive(Default)]
pub(super) struct Drawn<'c> {
    objects: Vec<Object>,
    /// The charts, with the numbers of the objects that show them.
    charts: Vec<(usize, &'c Substream<'c>)>,
    notes: Notes,
    /// The drawing with the pictures of the header and the footer.
    head: Vec<u8>,
    background: Option<Vec<u8>>,
}

impl<'c> Drawn<'c> {
    /// Says which chart the last object shows, if there is one.
    pub fn add_chart(&mut self, chart: Option<&'c Substream<'c>>) {
        if let (Some(chart), Some(object)) = (chart, self.objects.len().checked_sub(1)) {
            self.charts.push((object, chart));
        }
    }

    /// Takes a record, if it is about something drawn.
    pub fn take(&mut self, record: &Biff<'_>, report: &mut Report) -> OmResult<bool> {
        match record.kind {
            kind::OBJ => self.objects.push(Object::read(record.pieces())),
            kind::TX_O => {
                if let Some(object) = self.objects.last_mut() {
                    object.text = Some(TextBox::read(record.pieces(), object.has_control_info())?);
                }
            }
            kind::NOTE => self.notes.add(record.pieces())?,
            kind::HF_PICTURE => {
                let data = record.data.get(14..).unwrap_or_default();
                self.head.extend_from_slice(data);
            }
            kind::BK_HIM | kind::IM_DATA => {
                let mut values = record.pieces();
                let format = values.u16()?;
                values.skip(2)?;
                let size = values.u32()? as usize;
                let bitmap = values.take(size)?;
                match bitmap_file(bitmap).filter(|_| format == 9) {
                    Some(file) => self.background = Some(file),
                    None => report.leave_out("pictures behind the cells"),
                }
            }
            _ => return Ok(false),
        }
        Ok(true)
    }

    /// Writes the parts and what the sheet says about them.
    pub fn write(
        self,
        out: &mut Records,
        drawing: &[u8],
        sizes: impl FnOnce() -> Sizes,
        context: &mut Context<'_>,
    ) {
        let mut lists = Lists::default();
        if !drawing.is_empty() || !self.objects.is_empty() || !self.notes.is_empty() {
            let mut drawing = Drawing::read(drawing);
            let sizes = sizes();
            self.write_drawing(&mut drawing, &sizes, &mut lists, out, context);
        }
        if !self.head.is_empty() {
            let mut drawing = Drawing::read(&self.head);
            let first = context.art.next_number();
            let next = first + drawing.renumber(first);
            context.art.is_head = true;
            let mut boxes = Boxes::default();
            for (layer, shape) in drawing.shapes.iter().enumerate() {
                boxes.add_head(shape, layer, context);
            }
            context.art.is_head = false;
            let blocks = context.art.take_blocks(next);
            if let Some(id) = boxes.finish(blocks, context) {
                out.add(new::LEGACY_DRAWING_HF, &Bytes::default().text(&id));
            }
        }
        if let Some(bytes) = self.background {
            let picture = Picture {
                ending: "bmp",
                content_type: "image/bmp",
                bytes,
            };
            let part = context.art.media.add(picture, context.package);
            let id = context.package.relate(context.part, "image", part);
            out.add(new::BK_HIM, &Bytes::default().text(&id));
        }
        lists.write(out);
    }

    fn write_drawing(
        &self,
        drawing: &mut Drawing,
        sizes: &Sizes,
        lists: &mut Lists,
        out: &mut Records,
        context: &mut Context<'_>,
    ) {
        let first = context.art.next_number();
        let mut next = first + drawing.renumber(first);
        for (index, object) in self.objects.iter().enumerate() {
            let is_needed = !object.is_automatic() && object.kind != object::NOTE;
            if is_needed && drawing.shape_of(index).is_none() {
                context.report.leave_out("shapes without a place");
            }
        }
        let mut boxes = Boxes::default();
        let mut canvas = Canvas::new(context, &self.objects, &drawing.connections, &self.charts);
        for (layer, shape) in drawing.shapes.iter().enumerate() {
            let Some((flags, anchor)) = &shape.anchor else {
                canvas.context.report.leave_out("shapes without a place");
                continue;
            };
            let corners = sizes.in_pixels(anchor);
            let spot = Spot {
                flags: *flags,
                corners,
                place: sizes.place(&corners),
                layer,
            };
            let mut stays = way(shape, &self.objects) == Way::Drawn;
            if !stays {
                stays = !self.add_box(shape, &spot, &mut boxes, lists, canvas.context);
            }
            if stays {
                canvas.add(shape, spot.flags, &spot.corners, spot.place);
                let mut inner = Vec::new();
                self.taken_out(shape, spot.place, &mut inner);
                for (shape, place) in inner {
                    let spot = Spot {
                        corners: sizes.corners(&place),
                        place,
                        ..spot
                    };
                    if self.add_box(shape, &spot, &mut boxes, lists, canvas.context) {
                        let what = "groups that controls and objects belong to";
                        canvas.context.report.leave_out(what);
                    }
                }
            }
        }
        let id = canvas.finish();
        if let Some(id) = id {
            out.add(new::DRAWING, &Bytes::default().text(&id));
        }
        let layers = drawing.shapes.len();
        self.notes.write(
            &self.objects,
            drawing,
            sizes,
            layers,
            &mut next,
            &mut boxes,
            context,
        );
        let blocks = context.art.take_blocks(next);
        if let Some(id) = boxes.finish(blocks, context) {
            out.add(new::LEGACY_DRAWING, &Bytes::default().text(&id));
        }
    }

    /// The shapes in a group that cannot be in one any more, with their places.
    fn taken_out<'s>(&self, group: &'s Shape, place: Box, list: &mut Vec<(&'s Shape, Box)>) {
        for (shape, place) in places(group, place) {
            if way(shape, &self.objects) == Way::Drawn {
                self.taken_out(shape, place, list);
            } else {
                list.push((shape, place));
            }
        }
    }

    /// Adds a control or the picture of an object. It says whether nothing is left to do for
    /// this shape: where the data of an object are missing, its picture still is there.
    fn add_box(
        &self,
        shape: &Shape,
        spot: &Spot,
        boxes: &mut Boxes,
        lists: &mut Lists,
        context: &mut Context<'_>,
    ) -> bool {
        let object = shape.object.and_then(|index| self.objects.get(index));
        let Some(object) = object else {
            return true;
        };
        match way(shape, &self.objects) {
            Way::Drawn | Way::Skipped => true,
            Way::Control => {
                boxes.add_control(shape, object, spot, context);
                true
            }
            Way::Shown => {
                if object.picture_flags & IS_CAMERA != 0 {
                    boxes.add_picture(shape, object, spot, context);
                    return true;
                }
                let is_there = list_content(shape, object, lists, context);
                if is_there {
                    boxes.add_picture(shape, object, spot, context);
                } else {
                    let what = "objects of other applications whose data are missing";
                    context.report.leave_out(what);
                }
                is_there
            }
        }
    }
}

/// Writes the part with the shapes in a chart and gives the name of the relationship to it.
pub(super) fn write_shapes_of_chart(
    stream: &Substream<'_>,
    size: Box,
    part: usize,
    context: &mut Context<'_>,
) -> Option<String> {
    if stream.drawing.is_empty() {
        return None;
    }
    let mut drawn = Drawn::default();
    for record in &stream.records {
        if matches!(record.kind, kind::OBJ | kind::TX_O) {
            // A text that is damaged is one that is not there.
            let _ = drawn.take(record, context.report);
        }
    }
    let mut drawing = Drawing::read(&stream.drawing);
    let first = context.art.next_number();
    let next = first + drawing.renumber(first);
    context.art.take_blocks(next);
    let mut canvas = Canvas::in_chart(context, part, &drawn.objects, &drawing.connections);
    for shape in &drawing.shapes {
        if way(shape, &drawn.objects) == Way::Drawn {
            canvas.add_in_chart(shape, size);
        } else {
            canvas
                .context
                .report
                .leave_out("controls and objects in charts");
        }
    }
    canvas.finish()
}

/// Writes the drawing of a sheet that only has a chart, and gives the name of the relationship.
pub(super) fn write_chart_alone(
    stream: &Substream<'_>,
    place: Box,
    context: &mut Context<'_>,
) -> Option<String> {
    let mut canvas = Canvas::new(context, &[], &[], &[]);
    canvas.add_chart_alone(stream, place);
    canvas.finish()
}

/// Lists what an object is besides its picture, if that is there.
fn list_content(
    shape: &Shape,
    object: &Object,
    lists: &mut Lists,
    context: &mut Context<'_>,
) -> bool {
    let sheet = context.part;
    let art = &mut *context.art;
    match art
        .counts
        .content(object, context.companions, context.package)
    {
        Some(Content::Object { program, part }) => {
            let id = context.package.relate(sheet, "oleObject", part);
            lists.add_object(shape.id, object, &program, &Source::Part(&id));
            true
        }
        Some(Content::Control(part)) => {
            let id = context.package.relate(sheet, "control", part);
            let name = shape.properties.text(property::NAME);
            let name = name.unwrap_or_else(|| shape.usual_name("Control"));
            lists.add_control(shape.id, &id, &name);
            true
        }
        None => {
            let embedded = object.embedded.as_ref();
            let Some(tokens) = embedded.and_then(|embedded| embedded.formula.as_ref()) else {
                return false;
            };
            let Some((program, is_automatic)) = context.globals.links.linked_object(tokens) else {
                return false;
            };
            let Some(link) = context.widened(tokens) else {
                return false;
            };
            let source = Source::Link(&link, is_automatic);
            lists.add_object(shape.id, object, program, &source);
            true
        }
    }
}
