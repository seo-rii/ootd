//! Notes of cells. Each has its text in an object of the drawing, which names no cell itself.

use super::art::Drawing;
use super::build::{Bytes, Records};
use super::objects::{Object, object};
use super::sheet::Context;
use super::sizes::Sizes;
use super::stream::Pieces;
use super::strings::RichText;
use super::vml::{Boxes, NoteBox, Spot};
use crate::records::Range;
use crate::xlsb::kind as new;
use office_common::OmResult;
use std::collections::BTreeMap;

struct Note {
    is_shown: bool,
    object: u16,
    author: String,
}

#[derive(Default)]
pub(super) struct Notes(BTreeMap<(u16, u16), Note>);

impl Notes {
    pub fn add(&mut self, mut values: Pieces<'_>) -> OmResult<()> {
        let cell = (values.u16()?, values.u16()?);
        let is_shown = values.u16()? & 2 != 0;
        let object = values.u16()?;
        let author = values.text().unwrap_or_default();
        let note = Note {
            is_shown,
            object,
            author,
        };
        self.0.insert(cell, note);
        Ok(())
    }

    pub fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    /// Adds the part with the notes, and their boxes, which stand above `layers` other shapes.
    /// Boxes that are not in the drawing get the numbers from `next` on.
    #[allow(clippy::too_many_arguments)]
    pub fn write(
        &self,
        objects: &[Object],
        drawing: &Drawing,
        sizes: &Sizes,
        layers: usize,
        next: &mut u32,
        boxes: &mut Boxes,
        context: &mut Context<'_>,
    ) {
        if self.0.is_empty() {
            return;
        }
        let mut authors = Vec::<&str>::new();
        let mut list = Records::default();
        for (index, ((row, column), note)) in self.0.iter().enumerate() {
            let mut all = objects.iter().enumerate();
            let object = all.find(|(_, object)| {
                object.kind == object::NOTE && object.id == note.object && object.text.is_some()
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
            let rich = text.map_or_else(RichText::default, |text| text.rich.clone());
            list.add(new::COMMENT_TEXT, &rich.bytes(context.styles));
            list.mark(new::END_COMMENT);

            let shape = object.and_then(|(place, _)| drawing.shape_of(place));
            let anchor = shape.and_then(|shape| shape.anchor);
            let corners = match anchor {
                Some((_, anchor)) => sizes.in_pixels(&anchor),
                // Where Excel puts a new one.
                None => {
                    let top = row.saturating_sub(1);
                    [column + 1, 15, top, 2, column + 3, 15, top + 4, 1]
                }
            };
            let spot = Spot {
                flags: anchor.map_or(3, |(flags, _)| flags),
                corners,
                place: sizes.place(&corners),
                layer: layers + index,
            };
            let number = shape.map_or(*next, |shape| shape.id);
            if shape.is_none() {
                *next += 1;
            }
            let note = NoteBox {
                number,
                cell: (row, column),
                is_shown: note.is_shown,
                shape,
                text,
            };
            boxes.add_note(&note, &spot, context);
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
        let part = context.package.add(
            format!("xl/comments{}.bin", context.number + 1),
            "application/vnd.ms-excel.comments",
            comments.into_bytes(),
        );
        context.package.relate(context.part, "comments", part);
    }
}
