//! Notes of cells. Each has its text in an object of the drawing, which names no cell itself.

use super::build::{Bytes, Records};
use super::drawing::{Anchor, Sizes, anchors};
use super::sheet::Context;
use super::stream::{Biff, Pieces};
use super::strings::RichText;
use super::{Report, kind};
use crate::records::Range;
use crate::xlsb::kind as new;
use office_common::OmResult;
use std::collections::BTreeMap;

/// An object of the drawing.
struct Object {
    kind: u16,
    id: u16,
    text: Option<RichText>,
}

struct Note {
    is_shown: bool,
    object: u16,
    author: String,
}

#[derive(Default)]
pub(super) struct Notes {
    objects: Vec<Object>,
    notes: BTreeMap<(u16, u16), Note>,
}

const NOTE: u16 = 0x19;
const CHART: u16 = 0x05;
const DROP_DOWN: u16 = 0x14;

impl Notes {
    /// Takes a record, if it is about a note or an object of the drawing.
    pub fn take(&mut self, record: &Biff<'_>, report: &mut Report) -> OmResult<bool> {
        let mut values = record.pieces();
        match record.kind {
            kind::OBJ => {
                let mut object = Object {
                    kind: u16::MAX,
                    id: 0,
                    text: None,
                };
                // Even one that is damaged has a shape.
                if values.skip(4).is_ok() {
                    object.kind = values.u16().unwrap_or(object.kind);
                    object.id = values.u16().unwrap_or(object.id);
                    let is_own = values.u16().unwrap_or(0) >> 8 & 1 != 0;
                    match object.kind {
                        NOTE | CHART => {}
                        // The buttons of filters and lists are there whenever these are.
                        DROP_DOWN if is_own => {}
                        _ => report.leave_out("pictures, shapes, and controls"),
                    }
                }
                self.objects.push(object);
            }
            kind::TX_O => {
                if let Some(object) = self.objects.last_mut() {
                    object.text = Some(text(values)?);
                }
            }
            kind::NOTE => {
                let cell = (values.u16()?, values.u16()?);
                let is_shown = values.u16()? & 2 != 0;
                let object = values.u16()?;
                let author = values.text().unwrap_or_default();
                let note = Note {
                    is_shown,
                    object,
                    author,
                };
                self.notes.insert(cell, note);
            }
            _ => return Ok(false),
        }
        Ok(true)
    }

    pub fn is_empty(&self) -> bool {
        self.notes.is_empty()
    }

    /// Adds the parts with the notes and with their boxes.
    pub fn write(
        self,
        out: &mut Records,
        drawing: &[u8],
        sizes: &Sizes,
        context: &mut Context<'_>,
    ) {
        if self.notes.is_empty() {
            return;
        }
        let anchors = anchors(drawing);
        let mut authors = Vec::<&str>::new();
        let mut list = Records::default();
        let mut boxes = String::new();
        for ((row, column), note) in &self.notes {
            let mut objects = self.objects.iter().enumerate();
            let object = objects.find(|(_, object)| {
                object.kind == NOTE && object.id == note.object && object.text.is_some()
            });
            let known = authors.iter().position(|author| *author == note.author);
            let author = known.unwrap_or_else(|| {
                authors.push(&note.author);
                authors.len() - 1
            });
            let (row, column) = (u32::from(*row), u32::from(*column));
            let Some(cell) = Range::try_new(row, row, column, column) else {
                continue;
            };
            let data = Bytes::default().count(author).range(cell);
            list.add(new::BEGIN_COMMENT, &data.bytes(&[0; 16]));
            let text = object.and_then(|(_, object)| object.text.as_ref());
            let text = text.map_or_else(RichText::default, Clone::clone);
            list.add(new::COMMENT_TEXT, &text.bytes(context.styles));
            list.mark(new::END_COMMENT);
            let anchor = object.and_then(|(place, _)| anchors.get(place).copied().flatten());
            let number = context.number * 1024 + 1025 + boxes.matches("<v:shape ").count();
            boxes += &note_box(number, (row, column), note.is_shown, anchor, sizes);
        }
        let mut comments = Records::default();
        comments
            .mark(new::BEGIN_COMMENTS)
            .mark(new::BEGIN_COMMENT_AUTHORS);
        for author in authors {
            comments.add(new::COMMENT_AUTHOR, &Bytes::default().text(author));
        }
        comments.mark(new::END_COMMENT_AUTHORS);
        comments.mark(new::BEGIN_COMMENT_LIST).append(list);
        comments.mark(new::END_COMMENT_LIST).mark(new::END_COMMENTS);
        let number = context.number + 1;
        let package = &mut *context.package;
        let part = package.add(
            format!("xl/comments{number}.bin"),
            "application/vnd.ms-excel.comments",
            comments.into_bytes(),
        );
        package.relate(context.part, "comments", part);
        let part = package.add(
            format!("xl/drawings/vmlDrawing{number}.vml"),
            "application/vnd.openxmlformats-officedocument.vmlDrawing",
            drawing_of(number, &boxes).into_bytes(),
        );
        let id = package.relate(context.part, "vmlDrawing", part);
        out.add(new::LEGACY_DRAWING, &Bytes::default().text(&id));
    }
}

/// The text of an object. It stands in records that continue the first one.
fn text(mut values: Pieces<'_>) -> OmResult<RichText> {
    values.skip(10)?;
    let (length, size) = (values.u16()?, values.u16()?);
    values.skip(2)?;
    let formula = values.u16().unwrap_or(0);
    values.skip(formula.into())?;
    let mut rich = RichText::plain(values.text_of(length.into())?);
    // The last run only says where the text ends.
    for _ in 1..size / 8 {
        rich.add_run((values.u16()?, values.u16()?));
        values.skip(4)?;
    }
    Ok(rich)
}

fn note_box(
    number: usize,
    (row, column): (u32, u32),
    is_shown: bool,
    anchor: Option<Anchor>,
    sizes: &Sizes,
) -> String {
    let anchor = match anchor {
        Some(anchor) => sizes.in_pixels(&anchor),
        // Where Excel puts a new one.
        None => {
            let top = row.saturating_sub(1);
            [column + 1, 15, top, 2, column + 3, 15, top + 4, 1]
        }
    };
    let anchor = anchor.map(|number| number.to_string()).join(", ");
    let (visibility, visible) = if is_shown {
        ("visible", "<x:Visible/>")
    } else {
        ("hidden", "")
    };
    format!(
        concat!(
            r##"<v:shape id="_x0000_s{number}" type="#_x0000_t202" "##,
            r##"style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;"##,
            r##"width:108pt;height:59.25pt;z-index:1;visibility:{visibility}" "##,
            r##"fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/>"##,
            r##"<v:shadow on="t" color="black" obscured="t"/>"##,
            r##"<v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto">"##,
            r##"<div style="text-align:left"></div></v:textbox>"##,
            r##"<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>"##,
            r##"<x:Anchor>{anchor}</x:Anchor><x:AutoFill>False</x:AutoFill>"##,
            r##"<x:Row>{row}</x:Row><x:Column>{column}</x:Column>{visible}"##,
            r##"</x:ClientData></v:shape>"##,
        ),
        number = number,
        visibility = visibility,
        anchor = anchor,
        row = row,
        column = column,
        visible = visible,
    )
}

fn drawing_of(number: usize, boxes: &str) -> String {
    format!(
        concat!(
            r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" "##,
            r##"xmlns:o="urn:schemas-microsoft-com:office:office" "##,
            r##"xmlns:x="urn:schemas-microsoft-com:office:excel">"##,
            r##"<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="{number}"/>"##,
            r##"</o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" "##,
            r##"o:spt="202" path="m,l,21600r21600,l21600,xe">"##,
            r##"<v:stroke joinstyle="miter"/>"##,
            r##"<v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>{boxes}</xml>"##,
        ),
        number = number,
        boxes = boxes,
    )
}
