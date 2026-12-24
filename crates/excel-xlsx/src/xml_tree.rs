//! Elements of an XML part as spans of its bytes, for edits that keep everything else.

use super::{xml_error, xml_local_name};
use crate::dialect::{STRICT_SPREADSHEETML_NAMESPACE, TRANSITIONAL_SPREADSHEETML_NAMESPACE};
use crate::xml::decode_general_reference;
use office_common::{OmError, OmResult};
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::ResolveResult;
use quick_xml::{NsReader, Reader};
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

/// The namespace of the names that Excel 2010 added to worksheets.
pub(crate) const X14_NAMESPACE: &str =
    "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
/// The namespace of the formulas and ranges in extensions.
pub(crate) const XM_NAMESPACE: &str = "http://schemas.microsoft.com/office/excel/2006/main";

/// The namespaces that worksheets have rules in.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Space {
    /// SpreadsheetML, transitional or strict.
    Main,
    X14,
    Xm,
    Other,
}

impl Space {
    fn of(namespace: &ResolveResult<'_>) -> Self {
        let ResolveResult::Bound(namespace) = namespace else {
            return Self::Other;
        };
        match std::str::from_utf8(namespace.as_ref()) {
            Ok(TRANSITIONAL_SPREADSHEETML_NAMESPACE | STRICT_SPREADSHEETML_NAMESPACE) => Self::Main,
            Ok(X14_NAMESPACE) => Self::X14,
            Ok(XM_NAMESPACE) => Self::Xm,
            _ => Self::Other,
        }
    }
}

/// An element with its attributes and its text decoded, for elements that are read as a whole.
pub(crate) struct Node {
    pub(crate) local_name: Vec<u8>,
    space: Space,
    /// Whether the element is in the namespace that was asked for.
    pub(crate) is_known: bool,
    /// The attributes with their prefixes, without the declarations of namespaces.
    attributes: Vec<(String, String)>,
    pub(crate) text: String,
    pub(crate) children: Vec<Node>,
    pub(crate) span: Range<usize>,
    /// The start tag.
    pub(crate) open: Range<usize>,
}

impl Node {
    fn new(
        element: &BytesStart<'_>,
        namespace: &ResolveResult<'_>,
        wanted: Option<&str>,
        open: Range<usize>,
    ) -> OmResult<Self> {
        let mut attributes = Vec::new();
        for attribute in element.attributes() {
            let attribute = attribute.map_err(xml_error)?;
            let name = String::from_utf8_lossy(attribute.key.as_ref()).into_owned();
            if !name.starts_with("xmlns") {
                let value = attribute.unescape_value().map_err(xml_error)?;
                attributes.push((name, value.into_owned()));
            }
        }
        Ok(Self {
            local_name: element.local_name().as_ref().to_vec(),
            space: Space::of(namespace),
            is_known: wanted.is_none_or(|wanted| {
                matches!(namespace, ResolveResult::Bound(found) if found.as_ref() == wanted.as_bytes())
            }),
            attributes,
            text: String::new(),
            children: Vec::new(),
            span: open.clone(),
            open,
        })
    }

    pub(crate) fn is(&self, local_name: &str) -> bool {
        self.is_known && self.local_name == local_name.as_bytes()
    }

    /// Whether the element has this name in one of the namespaces that rules are in, for documents
    /// that declare their prefixes.
    pub(crate) fn is_in(&self, space: Space, local_name: &str) -> bool {
        self.space == space && self.local_name == local_name.as_bytes()
    }

    pub(crate) fn child(&self, local_name: &str) -> Option<&Node> {
        self.children.iter().find(|child| child.is(local_name))
    }

    pub(crate) fn attribute(&self, name: &str) -> Option<&str> {
        self.attributes
            .iter()
            .find(|(found, _)| found == name)
            .map(|(_, value)| value.as_str())
    }

    /// The attributes that belong to the element itself.
    pub(crate) fn own_attributes(&self) -> impl Iterator<Item = &(String, String)> {
        self.attributes
            .iter()
            .filter(|(name, _)| !name.contains(':'))
    }

    /// The attribute that names a relationship, as in `r:id`, with the prefix that it has here.
    pub(crate) fn relationship(&self) -> Option<(&str, &str)> {
        self.prefixed_attribute(":id")
    }

    /// The first attribute with this name after its prefix, and the prefix that it has here.
    pub(crate) fn prefixed_attribute(&self, colon_and_name: &str) -> Option<(&str, &str)> {
        self.attributes
            .iter()
            .find(|(name, _)| name.ends_with(colon_and_name))
            .map(|(name, value)| (name.as_str(), value.as_str()))
    }

    /// An attribute that is `0`, `1`, `true`, or `false`.
    pub(crate) fn flag(&self, name: &str, default: bool) -> bool {
        self.attribute(name)
            .map_or(default, |value| matches!(value.trim(), "1" | "true" | "on"))
    }

    pub(crate) fn number<T: std::str::FromStr>(&self, name: &str) -> Option<T> {
        self.attribute(name)?.trim().parse().ok()
    }
}

/// Reads a document or a fragment with one root. Elements are looked up in `namespace`, or in any
/// when a fragment does not have the declarations of its prefixes.
pub(crate) fn parse_node(xml: &[u8], namespace: Option<&str>) -> OmResult<Node> {
    parse_node_without(xml, namespace, b"")
}

/// `parse_node` that leaves out what is inside the root's children with a certain name.
pub(crate) fn parse_node_without(
    xml: &[u8],
    namespace: Option<&str>,
    skipped: &[u8],
) -> OmResult<Node> {
    let mut reader = NsReader::from_reader(xml);
    let mut root = None;
    let mut open = Vec::<Node>::new();
    let misplaced = || OmError::parse("an XML part has content outside its root element");
    loop {
        let start = usize::try_from(reader.buffer_position()).unwrap_or(xml.len());
        let (found, event) = reader.read_resolved_event().map_err(xml_error)?;
        let is_empty = matches!(event, Event::Empty(_));
        let mut closed = None;
        match event {
            Event::Start(element) | Event::Empty(element) => {
                if open.is_empty() && root.is_some() {
                    return Err(misplaced());
                }
                let mut node = Node::new(&element, &found, namespace, start..start)?;
                node.open.end = usize::try_from(reader.buffer_position()).unwrap_or(xml.len());
                node.span.end = node.open.end;
                if !is_empty && open.len() == 1 && node.local_name == skipped {
                    let name = element.name().as_ref().to_vec();
                    reader
                        .read_to_end(quick_xml::name::QName(&name))
                        .map_err(xml_error)?;
                    node.span.end = usize::try_from(reader.buffer_position()).unwrap_or(xml.len());
                    closed = Some(node);
                } else if is_empty {
                    closed = Some(node);
                } else {
                    open.push(node);
                }
            }
            Event::End(_) => {
                closed = open.pop();
                if let Some(node) = &mut closed {
                    node.span.end = usize::try_from(reader.buffer_position()).unwrap_or(xml.len());
                }
            }
            Event::Text(_) | Event::CData(_) | Event::GeneralRef(_) => {
                let text = match &event {
                    Event::Text(text) => text.xml_content().map_err(xml_error)?.into_owned(),
                    Event::CData(text) => text.xml_content().map_err(xml_error)?.into_owned(),
                    Event::GeneralRef(reference) => decode_general_reference(reference, "XML")?,
                    _ => String::new(),
                };
                match open.last_mut() {
                    Some(node) => node.text.push_str(&text),
                    None if text
                        .trim_matches(['\u{feff}', ' ', '\t', '\r', '\n'])
                        .is_empty() => {}
                    None => return Err(misplaced()),
                }
            }
            Event::Eof => {
                return match root {
                    Some(root) if open.is_empty() => Ok(root),
                    _ => Err(OmError::parse(
                        "an XML part ends before its root element does",
                    )),
                };
            }
            _ => {}
        }
        if let Some(node) = closed {
            match open.last_mut() {
                Some(parent) => parent.children.push(node),
                None => root = Some(node),
            }
        }
    }
}

/// Where the start tag that a fragment begins with ends.
pub(crate) fn start_tag_end(xml: &[u8]) -> OmResult<usize> {
    let mut reader = Reader::from_reader(xml);
    match reader.read_event().map_err(xml_error)? {
        Event::Start(_) | Event::Empty(_) => {
            Ok(usize::try_from(reader.buffer_position()).unwrap_or(xml.len()))
        }
        _ => Err(OmError::parse("an XML start tag was expected")),
    }
}

/// The edit that puts content at the end of an element, which may be an empty one.
pub(crate) fn appended(
    xml: &[u8],
    element: &Node,
    content: Vec<u8>,
) -> OmResult<(Range<usize>, Vec<u8>)> {
    if element.open != element.span {
        let end = xml[element.span.clone()]
            .iter()
            .rposition(|byte| *byte == b'<')
            .ok_or_else(|| OmError::parse("an XML end tag was expected"))?;
        let end = element.span.start + end;
        return Ok((end..end, content));
    }
    let tag = String::from_utf8_lossy(&xml[element.open.clone()]);
    let tag = tag.trim_end_matches('>').trim_end_matches('/').trim_end();
    let name = tag
        .trim_start_matches('<')
        .split(|ch: char| ch.is_ascii_whitespace())
        .next()
        .unwrap_or_default();
    let mut output = format!("{tag}>").into_bytes();
    output.extend(content);
    output.extend(format!("</{name}>").bytes());
    Ok((element.span.clone(), output))
}

/// Replaces spans, which must not overlap.
pub(crate) fn replace_spans(xml: &[u8], mut edits: Vec<(Range<usize>, Vec<u8>)>) -> Vec<u8> {
    // What is put in at a place comes before what replaces the element there.
    edits.sort_by_key(|(span, _)| (span.start, span.end));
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

/// The spelling of an attribute's value. Readers take a line break that stands for itself for a
/// space.
pub(crate) fn attribute_value(value: &str) -> String {
    let escaped = quick_xml::escape::escape(value);
    escaped
        .replace('\t', "&#x9;")
        .replace('\n', "&#xA;")
        .replace('\r', "&#xD;")
}

/// A start or empty tag with some attributes set, or taken out where the new value is `None`. The
/// others keep their spelling and place.
pub(crate) fn with_attributes(tag: &[u8], changes: &[(&str, Option<String>)]) -> OmResult<Vec<u8>> {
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
            Some((name, Some(value))) => write(name.as_bytes(), attribute_value(value).as_bytes()),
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
            write(name.as_bytes(), attribute_value(value).as_bytes());
        }
    }
    output.extend_from_slice(if matches!(event, Event::Empty(_)) {
        b"/>"
    } else {
        b">"
    });
    Ok(output)
}

pub(crate) const COMPATIBILITY_NAMESPACE: &str =
    "http://schemas.openxmlformats.org/markup-compatibility/2006";

/// The document with a namespace that programs without it are to ignore, and the prefix that it has
/// there: the one that is wanted, unless the document has another one or uses that for something
/// else.
pub(crate) fn with_ignorable_namespace(
    xml: &[u8],
    namespace: &str,
    wanted: &str,
) -> OmResult<(Vec<u8>, String)> {
    let root = parse_root(xml, |_| false)?
        .ok_or_else(|| OmError::parse("an XML part has no root element"))?;
    let tag = &xml[root.open.clone()];
    let mut declared = Vec::new();
    let mut ignored = Vec::new();
    let mut reader = Reader::from_reader(tag);
    if let Event::Start(element) | Event::Empty(element) = reader.read_event().map_err(xml_error)? {
        for attribute in element.attributes() {
            let attribute = attribute.map_err(xml_error)?;
            let name = String::from_utf8_lossy(attribute.key.as_ref()).into_owned();
            let value = attribute.unescape_value().map_err(xml_error)?.into_owned();
            if let Some(prefix) = name.strip_prefix("xmlns:") {
                declared.push((prefix.to_string(), value));
            } else if name.ends_with(":Ignorable") {
                ignored.push((name, value));
            }
        }
    }
    let mut changes = Vec::new();
    let mut prefix_of = |namespace: &str, wanted: &str| {
        if let Some((prefix, _)) = declared.iter().find(|(_, value)| value == namespace) {
            return prefix.clone();
        }
        let is_free = |prefix: &String| declared.iter().all(|(other, _)| other != prefix);
        let prefix = std::iter::once(wanted.to_string())
            .chain((1..).map(|number| format!("{wanted}{number}")))
            .find(is_free)
            .expect("the search for a prefix is unbounded");
        changes.push((format!("xmlns:{prefix}"), Some(namespace.to_string())));
        prefix
    };
    let prefix = prefix_of(namespace, wanted);
    let compatibility = prefix_of(COMPATIBILITY_NAMESPACE, "mc");
    let name = format!("{compatibility}:Ignorable");
    let old = ignored.into_iter().find(|(other, _)| *other == name);
    let mut list = old.map(|(_, value)| value).unwrap_or_default();
    if !list.split_ascii_whitespace().any(|other| other == prefix) {
        if !list.is_empty() {
            list.push(' ');
        }
        list.push_str(&prefix);
        changes.push((name, Some(list)));
    }
    let changes = changes
        .iter()
        .map(|(name, value)| (name.as_str(), value.clone()))
        .collect::<Vec<_>>();
    let tag = with_attributes(tag, &changes)?;
    Ok((replace_spans(xml, vec![(root.open, tag)]), prefix))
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
    fn content_goes_at_the_end_of_an_element() {
        for (xml, expected) in [
            ("<a b='1'><c/></a>", "<a b='1'><c/>+</a>"),
            ("<x:a b='1' />", "<x:a b='1'>+</x:a>"),
            ("<a/>", "<a>+</a>"),
        ] {
            let node = parse_node(xml.as_bytes(), None).unwrap();
            let edit = appended(xml.as_bytes(), &node, b"+".to_vec()).unwrap();
            let changed = replace_spans(xml.as_bytes(), vec![edit]);
            assert_eq!(String::from_utf8(changed).unwrap(), expected);
        }
    }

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
