//! Elements of an XML part as spans of its bytes, for edits that keep everything else.

use super::{xml_error, xml_local_name};
use office_common::OmResult;
use quick_xml::Reader;
use quick_xml::events::Event;
use std::ops::Range;

pub(crate) struct Element {
    pub(crate) local_name: Vec<u8>,
    pub(crate) span: Range<usize>,
    /// The start tag.
    pub(crate) open: Range<usize>,
    pub(crate) children: Vec<Element>,
    pub(crate) has_text: bool,
}

impl Element {
    fn new(local_name: &[u8], open: Range<usize>) -> Self {
        Self {
            local_name: local_name.to_vec(),
            span: open.clone(),
            open,
            children: Vec::new(),
            has_text: false,
        }
    }

    pub(crate) fn child(&self, local_name: &[u8]) -> Option<&Element> {
        self.children
            .iter()
            .find(|child| child.local_name == local_name)
    }
}

/// The root element, with only the wanted ones among its children.
pub(crate) fn parse_root(xml: &[u8], wanted: impl Fn(&[u8]) -> bool) -> OmResult<Option<Element>> {
    let mut reader = Reader::from_reader(xml);
    let position =
        |reader: &Reader<&[u8]>| usize::try_from(reader.buffer_position()).unwrap_or(xml.len());
    let mut root = None;
    let mut open = Vec::<Element>::new();
    loop {
        let start = position(&reader);
        match reader.read_event().map_err(xml_error)? {
            Event::Start(element) => {
                if open.len() == 1 && !wanted(xml_local_name(element.name().as_ref())) {
                    reader.read_to_end(element.name()).map_err(xml_error)?;
                    continue;
                }
                let end = position(&reader);
                open.push(Element::new(
                    xml_local_name(element.name().as_ref()),
                    start..end,
                ));
            }
            Event::Empty(element) => {
                let end = position(&reader);
                let element = Element::new(xml_local_name(element.name().as_ref()), start..end);
                match open.last_mut() {
                    Some(parent) => parent.children.push(element),
                    None => root = Some(element),
                }
            }
            Event::End(_) => {
                let Some(mut element) = open.pop() else {
                    continue;
                };
                element.span.end = position(&reader);
                match open.last_mut() {
                    Some(parent) => parent.children.push(element),
                    None => root = Some(element),
                }
            }
            Event::Text(text) => {
                if let Some(element) = open.last_mut() {
                    element.has_text |= !text.iter().all(u8::is_ascii_whitespace);
                }
            }
            Event::CData(_) | Event::GeneralRef(_) => {
                if let Some(element) = open.last_mut() {
                    element.has_text = true;
                }
            }
            Event::Eof => return Ok(root),
            _ => {}
        }
    }
}

/// Replaces spans, which must not overlap.
pub(crate) fn replace_spans(xml: &[u8], mut edits: Vec<(Range<usize>, Vec<u8>)>) -> Vec<u8> {
    edits.sort_by_key(|(span, _)| span.start);
    let mut output = Vec::with_capacity(xml.len());
    let mut copied = 0;
    for (span, replacement) in edits {
        output.extend_from_slice(&xml[copied..span.start]);
        output.extend_from_slice(&replacement);
        copied = span.end;
    }
    output.extend_from_slice(&xml[copied..]);
    output
}
