//! Elements of an XML part as spans of its bytes, for edits that keep everything else.

use super::{xml_error, xml_local_name};
use office_common::{OmError, OmResult};
use quick_xml::Reader;
use quick_xml::events::Event;
use std::borrow::Cow;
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

/// A start or empty tag with some attributes set, or taken out where the new value is `None`. The
/// others keep their spelling and place.
pub(crate) fn with_attributes(
    tag: &[u8],
    changes: &[(&'static str, Option<String>)],
) -> OmResult<Vec<u8>> {
    let mut reader = Reader::from_reader(tag);
    let event = reader.read_event().map_err(xml_error)?;
    let (Event::Start(element) | Event::Empty(element)) = &event else {
        return Err(OmError::parse("an XML start tag was expected"));
    };
    let mut changes = changes.iter().map(Some).collect::<Vec<_>>();
    let mut output = vec![b'<'];
    output.extend_from_slice(element.name().as_ref());
    let mut write = |name: &[u8], value: &[u8]| {
        output.push(b' ');
        output.extend_from_slice(name);
        output.extend_from_slice(b"=\"");
        output.extend_from_slice(value);
        output.push(b'"');
    };
    for attribute in element.attributes() {
        let attribute = attribute.map_err(xml_error)?;
        let change = changes.iter_mut().find(|change| {
            change.is_some_and(|(name, _)| name.as_bytes() == attribute.key.as_ref())
        });
        match change.and_then(Option::take) {
            Some((_, None)) => {}
            Some((name, Some(value))) => write(
                name.as_bytes(),
                quick_xml::escape::escape(value.as_str()).as_bytes(),
            ),
            // A value in single quotes may hold double ones.
            None => write(
                attribute.key.as_ref(),
                String::from_utf8_lossy(&attribute.value)
                    .replace('"', "&quot;")
                    .as_bytes(),
            ),
        }
    }
    for (name, value) in changes.into_iter().flatten() {
        if let Some(value) = value {
            write(
                name.as_bytes(),
                quick_xml::escape::escape(value.as_str()).as_bytes(),
            );
        }
    }
    output.extend_from_slice(if matches!(event, Event::Empty(_)) {
        b"/>"
    } else {
        b">"
    });
    Ok(output)
}

/// The XML that a reader without any extension sees: each `mc:AlternateContent` gives way to what
/// is in its `Fallback`, or to nothing.
pub(crate) fn with_fallback_content(xml: &[u8]) -> OmResult<Cow<'_, [u8]>> {
    const NAME: &[u8] = b"AlternateContent";
    let mut xml = Cow::Borrowed(xml);
    // Content that was in a fallback can hold alternatives of its own.
    while xml.windows(NAME.len()).any(|name| name == NAME) {
        let Some(root) = parse_root(&xml, |_| true)? else {
            break;
        };
        let mut edits = Vec::new();
        collect_fallbacks(&xml, &root, &mut edits);
        if edits.is_empty() {
            break;
        }
        xml = Cow::Owned(replace_spans(&xml, edits));
    }
    Ok(xml)
}

fn collect_fallbacks(xml: &[u8], element: &Element, edits: &mut Vec<(Range<usize>, Vec<u8>)>) {
    for child in &element.children {
        if child.local_name != b"AlternateContent" {
            collect_fallbacks(xml, child, edits);
            continue;
        }
        let content = child
            .child(b"Fallback")
            .and_then(|fallback| {
                Some(fallback.children.first()?.span.start..fallback.children.last()?.span.end)
            })
            .map_or(Vec::new(), |content| xml[content].to_vec());
        edits.push((child.span.clone(), content));
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn attributes_change_where_they_are_and_new_ones_come_last() {
        let changed = with_attributes(
            br#"<a:col  min='1' x:note='say "hi"' width="3"></a:col>"#,
            &[
                ("min", Some("2".to_string())),
                ("width", None),
                ("name", Some("<&>".to_string())),
                ("absent", None),
            ],
        )
        .unwrap();
        assert_eq!(
            String::from_utf8(changed).unwrap(),
            r#"<a:col min="2" x:note="say &quot;hi&quot;" name="&lt;&amp;&gt;">"#
        );
    }

    #[test]
    fn alternatives_give_way_to_their_fallback() {
        let read = |xml: &str| {
            String::from_utf8(with_fallback_content(xml.as_bytes()).unwrap().into_owned()).unwrap()
        };
        assert_eq!(
            read(
                r#"<fonts><font/><mc:AlternateContent><mc:Choice Requires="hs"><font hs:x="1"/></mc:Choice><mc:Fallback><font><b/></font></mc:Fallback></mc:AlternateContent><mc:AlternateContent><mc:Choice Requires="x"><font/></mc:Choice></mc:AlternateContent></fonts>"#
            ),
            "<fonts><font/><font><b/></font></fonts>"
        );
        assert_eq!(read("<fonts><font/></fonts>"), "<fonts><font/></fonts>");
    }
}
