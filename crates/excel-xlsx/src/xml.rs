use office_common::{OmError, OmResult};
use quick_xml::Reader;
use quick_xml::events::{BytesRef, BytesText, Event};
use quick_xml::name::{LocalName, NamespaceResolver, QName, ResolveResult};

/// The namespace prefix of the root element, with its colon, or nothing when it has none.
pub(crate) fn root_element_prefix(xml: &[u8]) -> Vec<u8> {
    let mut reader = Reader::from_reader(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(element) | Event::Empty(element)) => {
                let mut prefix = element
                    .name()
                    .prefix()
                    .map_or_else(Vec::new, |prefix| prefix.as_ref().to_vec());
                if !prefix.is_empty() {
                    prefix.push(b':');
                }
                return prefix;
            }
            Ok(Event::Eof) | Err(_) => return Vec::new(),
            Ok(_) => {}
        }
    }
}

/// An entity or character reference as the text event of its spelling, such as `&amp;`. The reader
/// reports references apart from the text around them, so a parser that only handles text events
/// would lose them. Other events stay as they are.
pub(crate) fn reference_as_text(event: Event<'_>) -> Event<'_> {
    match event {
        Event::GeneralRef(reference) => Event::Text(BytesText::from_escaped(format!(
            "&{};",
            String::from_utf8_lossy(&reference)
        ))),
        event => event,
    }
}

/// `reference_as_text` for an event with its resolved namespace.
pub(crate) fn resolved_reference_as_text<'n, 'e>(
    (namespace, event): (ResolveResult<'n>, Event<'e>),
) -> (ResolveResult<'n>, Event<'e>) {
    (namespace, reference_as_text(event))
}

/// The content of a text event that may come from `reference_as_text`.
pub(crate) fn text_content(text: &BytesText<'_>) -> OmResult<String> {
    let content = text
        .xml_content()
        .map_err(|error| OmError::parse(error.to_string()))?;
    quick_xml::escape::unescape(&content)
        .map(|content| content.into_owned())
        .map_err(|error| OmError::parse(error.to_string()))
}

pub(crate) fn decode_general_reference(
    reference: &BytesRef<'_>,
    context: &str,
) -> OmResult<String> {
    let reference = reference
        .decode()
        .map_err(|error| OmError::parse(error.to_string()))?;
    let value = if let Some(number) = reference.strip_prefix("#x") {
        let codepoint = u32::from_str_radix(number, 16).map_err(|_| {
            OmError::parse(format!(
                "{context}: invalid XML character reference: &{reference};"
            ))
        })?;
        char::from_u32(codepoint)
            .ok_or_else(|| {
                OmError::parse(format!(
                    "{context}: invalid XML character reference: &{reference};"
                ))
            })?
            .to_string()
    } else if let Some(number) = reference.strip_prefix("#X") {
        let codepoint = u32::from_str_radix(number, 16).map_err(|_| {
            OmError::parse(format!(
                "{context}: invalid XML character reference: &{reference};"
            ))
        })?;
        char::from_u32(codepoint)
            .ok_or_else(|| {
                OmError::parse(format!(
                    "{context}: invalid XML character reference: &{reference};"
                ))
            })?
            .to_string()
    } else if let Some(number) = reference.strip_prefix('#') {
        let codepoint = number.parse::<u32>().map_err(|_| {
            OmError::parse(format!(
                "{context}: invalid XML character reference: &{reference};"
            ))
        })?;
        char::from_u32(codepoint)
            .ok_or_else(|| {
                OmError::parse(format!(
                    "{context}: invalid XML character reference: &{reference};"
                ))
            })?
            .to_string()
    } else {
        match reference.as_ref() {
            "amp" => "&",
            "lt" => "<",
            "gt" => ">",
            "quot" => "\"",
            "apos" => "'",
            _ => {
                return Err(OmError::parse(format!(
                    "{context}: unknown XML entity reference: &{reference};"
                )));
            }
        }
        .to_string()
    };
    Ok(value)
}

pub(crate) fn resolved_element_is(
    namespace: &ResolveResult<'_>,
    local_name: LocalName<'_>,
    expected_namespace: &[u8],
    expected_local_name: &[u8],
) -> bool {
    local_name.as_ref() == expected_local_name
        && matches!(
            namespace,
            ResolveResult::Bound(namespace) if namespace.as_ref() == expected_namespace
        )
}

pub(crate) fn expanded_name_is(
    namespace: Option<&[u8]>,
    local_name: LocalName<'_>,
    expected_namespace: &[u8],
    expected_local_name: &[u8],
) -> bool {
    namespace == Some(expected_namespace) && local_name.as_ref() == expected_local_name
}

/// Whether an attribute has the name and no namespace, which is so for each one without a prefix.
pub(crate) fn unqualified_attribute_is(name: QName<'_>, expected_name: &[u8]) -> bool {
    name.as_ref() == expected_name
}

pub(crate) fn namespaced_attribute_is(
    resolver: &NamespaceResolver,
    name: QName<'_>,
    expected_namespace: &[u8],
    expected_local_name: &[u8],
) -> bool {
    let (namespace, local_name) = resolver.resolve_attribute(name);
    local_name.as_ref() == expected_local_name
        && matches!(
            namespace,
            ResolveResult::Bound(namespace) if namespace.as_ref() == expected_namespace
        )
}

/// How long the name at the start of the content of a tag is.
pub(crate) fn xml_name_length(content: &[u8]) -> usize {
    content
        .iter()
        .position(u8::is_ascii_whitespace)
        .unwrap_or(content.len())
}

pub(crate) fn qualified_name_like(reference: &[u8], local_name: &str) -> String {
    let Some(separator) = reference.iter().position(|byte| *byte == b':') else {
        return local_name.to_string();
    };
    format!(
        "{}:{local_name}",
        String::from_utf8_lossy(&reference[..separator])
    )
}
