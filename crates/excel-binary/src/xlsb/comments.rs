//! `comments1.bin`: notes of cells. Their boxes are in a drawing, which is no binary part.

use super::strings::rich_text;
use super::{children, kind, records_of};
use crate::records::damaged;
use crate::xml::{MAIN, Xml, xstring};
use office_common::OmResult;

pub(super) fn comments(part: &[u8], fonts: &[&[u8]]) -> OmResult<Vec<u8>> {
    let records = records_of(part)?;
    let mut authors = Xml::piece();
    let mut list = Xml::piece();
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        let mut values = record.values();
        match record.kind {
            kind::COMMENT_AUTHOR => {
                authors.element("author", &xstring(&values.text()?));
            }
            kind::BEGIN_COMMENT => {
                let (author, range) = (values.u32()?, values.range()?);
                list.start("comment").attribute("ref", range);
                list.attribute("authorId", author);
                let inner = children(&records, &mut position, kind::END_COMMENT).iter();
                let mut inner = inner.filter(|record| record.kind == kind::COMMENT_TEXT);
                let text = inner.next().ok_or_else(|| damaged("a note has no text"))?;
                list.start("text");
                rich_text(&mut list, &mut text.values(), fonts)?;
                list.end().end();
            }
            _ => {}
        }
    }
    let mut xml = Xml::new();
    xml.start("comments").attribute("xmlns", MAIN);
    xml.start("authors").insert(authors).end();
    xml.start("commentList").insert(list).end();
    xml.end();
    Ok(xml.into_bytes())
}
