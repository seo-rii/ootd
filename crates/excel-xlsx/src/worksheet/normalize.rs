//! Rewrites worksheet spellings that spreadsheet applications accept, but that the strict cell
//! parser rejects, into the canonical form with the same meaning.

use std::io::Cursor;
use std::ops::Range;

use office_common::{IsoDateTime, OmResult};
use quick_xml::NsReader;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::NamespaceResolver;

use super::cells::{cell_reference, parse_cell_reference};
use crate::xml::{resolved_element_is, unqualified_attribute_is};
use crate::xml_error;

/// One start tag, kept so that it can be written again with changed attributes.
struct StartTag {
    span: Range<usize>,
    name: Vec<u8>,
    /// Attribute names and values as spelled in the source.
    attributes: Vec<(Vec<u8>, Vec<u8>)>,
    self_closing: bool,
    changed: bool,
}

impl StartTag {
    fn read(element: &BytesStart<'_>, span: Range<usize>, self_closing: bool) -> OmResult<Self> {
        let attributes = element
            .attributes()
            .map(|attribute| {
                attribute
                    .map(|attribute| (attribute.key.as_ref().to_vec(), attribute.value.to_vec()))
                    .map_err(xml_error)
            })
            .collect::<OmResult<_>>()?;
        Ok(Self {
            span,
            name: element.name().as_ref().to_vec(),
            attributes,
            self_closing,
            changed: false,
        })
    }

    fn value(&self, resolver: &NamespaceResolver, name: &[u8]) -> Option<String> {
        self.attributes
            .iter()
            .find(|(key, _)| {
                unqualified_attribute_is(resolver, quick_xml::name::QName(key.as_slice()), name)
            })
            .map(|(_, value)| String::from_utf8_lossy(value).into_owned())
    }

    fn set(&mut self, name: &[u8], value: &str) {
        self.changed = true;
        match self.attributes.iter_mut().find(|(key, _)| key == name) {
            Some((_, existing)) => *existing = value.as_bytes().to_vec(),
            None => self
                .attributes
                .insert(0, (name.to_vec(), value.as_bytes().to_vec())),
        }
    }

    fn remove(&mut self, name: &[u8]) {
        self.changed = true;
        self.attributes.retain(|(key, _)| key != name);
    }

    fn to_bytes(&self) -> Vec<u8> {
        let mut bytes = vec![b'<'];
        bytes.extend_from_slice(&self.name);
        for (key, value) in &self.attributes {
            let quote = if value.contains(&b'"') { b'\'' } else { b'"' };
            bytes.push(b' ');
            bytes.extend_from_slice(key);
            bytes.push(b'=');
            bytes.push(quote);
            bytes.extend_from_slice(value);
            bytes.push(quote);
        }
        bytes.extend_from_slice(if self.self_closing { b"/>" } else { b">" });
        bytes
    }
}

struct OpenCell {
    tag: StartTag,
    cell_type: Option<String>,
    /// The `v` element and the text inside it.
    value: Option<(Range<usize>, Range<usize>)>,
    has_inline_item: bool,
}

/// Returns the worksheet with its cell records in canonical form, or `None` when it already is:
///
/// - a `row` or `c` without a coordinate takes the one after its predecessor;
/// - an empty `s` attribute and an empty `v` element are absent;
/// - whitespace around a typed value is not part of it, and `TRUE`/`FALSE` are booleans;
/// - an `inlineStr` cell that has only a `v` holds that text, and one that has both holds its item;
/// - a time without a date is the matching day fraction.
pub(crate) fn normalize_worksheet_cell_records(
    xml: &[u8],
    spreadsheet_namespace: &str,
) -> OmResult<Option<Vec<u8>>> {
    let mut reader = NsReader::from_reader(Cursor::new(xml));
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    let mut edits = Vec::<(Range<usize>, Vec<u8>)>::new();
    let mut in_sheet_data = false;
    let mut previous_row = 0u32;
    let mut previous_col = 0u32;
    // The row number, once known, and the start tag to number when the source leaves it out.
    let mut current_row = None::<u32>;
    let mut unnumbered_row = None::<StartTag>;
    let mut open_cell = None::<OpenCell>;
    let mut value_start = None::<(usize, usize)>;

    loop {
        let start = reader.buffer_position() as usize;
        let (namespace, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(xml_error)?;
        let is_main = |name: quick_xml::name::LocalName<'_>, expected: &[u8]| {
            resolved_element_is(&namespace, name, spreadsheet_namespace.as_bytes(), expected)
        };
        match event {
            Event::Eof => break,
            Event::Start(element) if is_main(element.local_name(), b"sheetData") => {
                in_sheet_data = true;
            }
            Event::End(element) if is_main(element.local_name(), b"sheetData") => {
                in_sheet_data = false;
            }
            Event::Start(ref element) | Event::Empty(ref element)
                if in_sheet_data && is_main(element.local_name(), b"row") =>
            {
                let end = reader.buffer_position() as usize;
                let self_closing = matches!(event, Event::Empty(_));
                let tag = StartTag::read(element, start..end, self_closing)?;
                previous_col = 0;
                match tag.value(reader.resolver(), b"r") {
                    Some(value) => {
                        let Ok(row) = value.trim().parse::<u32>() else {
                            return Ok(None);
                        };
                        previous_row = row;
                        current_row = Some(row);
                        unnumbered_row = None;
                    }
                    None => {
                        current_row = None;
                        unnumbered_row = Some(tag);
                    }
                }
                if self_closing {
                    if let Some(tag) = unnumbered_row.take() {
                        number_row(tag, previous_row + 1, &mut edits);
                        previous_row += 1;
                    }
                    current_row = None;
                }
            }
            Event::End(element) if in_sheet_data && is_main(element.local_name(), b"row") => {
                if let Some(tag) = unnumbered_row.take() {
                    number_row(tag, previous_row + 1, &mut edits);
                    previous_row += 1;
                }
                current_row = None;
            }
            Event::Start(ref element) | Event::Empty(ref element)
                if in_sheet_data && open_cell.is_none() && is_main(element.local_name(), b"c") =>
            {
                let end = reader.buffer_position() as usize;
                let self_closing = matches!(event, Event::Empty(_));
                let mut tag = StartTag::read(element, start..end, self_closing)?;
                let reference = tag.value(reader.resolver(), b"r");
                let row = match (current_row, reference.as_deref()) {
                    (Some(row), _) => row,
                    (None, Some(reference)) => match parse_cell_reference(reference, None) {
                        Ok((row, _)) => row,
                        Err(_) => return Ok(None),
                    },
                    (None, None) => previous_row + 1,
                };
                if let Some(tag) = unnumbered_row.take() {
                    number_row(tag, row, &mut edits);
                }
                current_row = Some(row);
                previous_row = row;
                previous_col = match reference.as_deref() {
                    Some(reference) => match parse_cell_reference(reference, Some(row)) {
                        Ok((_, col)) => col,
                        Err(_) => return Ok(None),
                    },
                    None => {
                        tag.set(b"r", &cell_reference(row, previous_col + 1));
                        previous_col + 1
                    }
                };
                if tag.value(reader.resolver(), b"s").as_deref() == Some("") {
                    tag.remove(b"s");
                }
                let cell = OpenCell {
                    cell_type: tag.value(reader.resolver(), b"t"),
                    tag,
                    value: None,
                    has_inline_item: false,
                };
                if self_closing {
                    close_cell(cell, xml, &mut edits);
                } else {
                    open_cell = Some(cell);
                }
            }
            Event::End(element) if is_main(element.local_name(), b"c") => {
                if let Some(cell) = open_cell.take() {
                    close_cell(cell, xml, &mut edits);
                }
            }
            Event::Start(element) if is_main(element.local_name(), b"is") => {
                if let Some(cell) = open_cell.as_mut() {
                    cell.has_inline_item = true;
                }
            }
            Event::Start(element) if is_main(element.local_name(), b"v") => {
                value_start = Some((start, reader.buffer_position() as usize));
            }
            Event::Empty(element) if is_main(element.local_name(), b"v") => {
                let end = reader.buffer_position() as usize;
                if let Some(cell) = open_cell.as_mut() {
                    cell.value.get_or_insert((start..end, end..end));
                }
            }
            Event::End(element) if is_main(element.local_name(), b"v") => {
                let end = reader.buffer_position() as usize;
                if let (Some((outer, inner)), Some(cell)) = (value_start.take(), open_cell.as_mut())
                {
                    cell.value.get_or_insert((outer..end, inner..start));
                }
            }
            _ => {}
        }
        buffer.clear();
    }

    if edits.is_empty() {
        return Ok(None);
    }
    edits.sort_by_key(|(range, _)| range.start);
    let mut normalized = Vec::with_capacity(xml.len() + edits.len() * 8);
    let mut cursor = 0;
    for (range, replacement) in edits {
        normalized.extend_from_slice(&xml[cursor..range.start]);
        normalized.extend_from_slice(&replacement);
        cursor = range.end;
    }
    normalized.extend_from_slice(&xml[cursor..]);
    Ok(Some(normalized))
}

fn number_row(mut tag: StartTag, row: u32, edits: &mut Vec<(Range<usize>, Vec<u8>)>) {
    tag.set(b"r", &row.to_string());
    edits.push((tag.span.clone(), tag.to_bytes()));
}

fn close_cell(mut cell: OpenCell, xml: &[u8], edits: &mut Vec<(Range<usize>, Vec<u8>)>) {
    if let Some((outer, inner)) = cell.value.take() {
        let cell_type = cell.cell_type.as_deref().unwrap_or("n");
        let source = String::from_utf8_lossy(&xml[inner.clone()]).into_owned();
        let value = source.trim_matches([' ', '\t', '\r', '\n']);
        match cell_type {
            "str" => {}
            "inlineStr" if cell.has_inline_item => edits.push((outer, Vec::new())),
            "inlineStr" => cell.tag.set(b"t", "str"),
            _ if value.is_empty() => edits.push((outer, Vec::new())),
            _ => {
                let value = match cell_type {
                    "b" if value.eq_ignore_ascii_case("true") => "1".to_string(),
                    "b" if value.eq_ignore_ascii_case("false") => "0".to_string(),
                    "d" => match day_fraction(value) {
                        Some(fraction) => {
                            cell.tag.set(b"t", "n");
                            fraction.to_string()
                        }
                        None => value.to_string(),
                    },
                    _ => value.to_string(),
                };
                if value != source {
                    edits.push((inner, value.into_bytes()));
                }
            }
        }
    }
    if cell.tag.changed {
        edits.push((cell.tag.span.clone(), cell.tag.to_bytes()));
    }
}

/// The day fraction of a time that is written without a date.
fn day_fraction(value: &str) -> Option<f64> {
    if value.contains(['-', 'T']) || IsoDateTime::parse(&format!("2000-01-01T{value}")).is_err() {
        return None;
    }
    let mut seconds = 0.0;
    for (part, scale) in value
        .trim_end_matches('Z')
        .split(':')
        .zip([3600.0, 60.0, 1.0])
    {
        seconds += part.parse::<f64>().ok()? * scale;
    }
    Some(seconds / 86_400.0)
}
