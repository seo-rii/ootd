//! Replaying structural shifts onto the references that parts outside the edited cells hold:
//! chart sources, sparklines, text links, form controls, and pivot tables.
//!
//! Only the references change. Every other byte of a part stays as it is.

use super::relationships::parse_relationship_entries_for_part;
use super::{
    encode_chart_model_xml, parse_bounded_a1_rect, parse_chart_part_summary,
    relationships_part_uri_for_part, replay_shifts_on_ref, xml_error, xml_local_name,
};
use crate::chart_type_from_summary;
use crate::worksheet::rect_reference;
use crate::xml_tree::{parse_node, replace_spans, with_attributes};
use excel_model::{ReferenceShift, TableSource, WorkbookState, table_text_key};
use office_common::{OmError, OmResult, Rect, SheetId, SheetMatch, retarget_formula_references};
use office_opc::OpcPackage;
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use std::collections::BTreeMap;

const CHART_CONTENT_TYPES: [&str; 2] = [
    "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
    "application/vnd.ms-office.chartex+xml",
];
const DRAWING_CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
const PIVOT_CACHE_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml";
const CONNECTIONS_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml";

/// Rewrites attribute values and element text in place. `attribute` sees the element's local name
/// and its attributes, and `text` the local name and content of each element of `text_elements`.
fn edit_xml(
    xml: &[u8],
    text_elements: &[&[u8]],
    attribute: impl Fn(&[u8], &[(String, String)], &str, &str) -> OmResult<Option<String>>,
    text: impl Fn(&[u8], &str) -> OmResult<Option<String>>,
) -> OmResult<Vec<u8>> {
    let mut reader = Reader::from_reader(xml);
    let mut output = Vec::with_capacity(xml.len());
    let mut copied = 0usize;
    let position =
        |reader: &Reader<&[u8]>| usize::try_from(reader.buffer_position()).unwrap_or(xml.len());
    loop {
        let start = position(&reader);
        let event = reader.read_event().map_err(xml_error)?;
        let (element, empty) = match &event {
            Event::Start(element) => (element, false),
            Event::Empty(element) => (element, true),
            Event::Eof => break,
            _ => continue,
        };
        let end = position(&reader);
        let name = element.name();
        let local_name = xml_local_name(name.as_ref());
        let mut attributes = Vec::new();
        for attribute in element.attributes() {
            let attribute = attribute.map_err(xml_error)?;
            attributes.push((
                String::from_utf8_lossy(attribute.key.as_ref()).into_owned(),
                attribute.unescape_value().map_err(xml_error)?.into_owned(),
            ));
        }
        let mut changed = false;
        let mut edited = BytesStart::new(String::from_utf8_lossy(name.as_ref()).into_owned());
        for (key, value) in &attributes {
            let replacement = attribute(local_name, &attributes, key, value)?
                .filter(|replacement| replacement != value);
            changed |= replacement.is_some();
            edited.push_attribute((
                key.as_str(),
                replacement.as_deref().unwrap_or(value.as_str()),
            ));
        }
        if changed {
            output.extend_from_slice(&xml[copied..start]);
            output.push(b'<');
            output.extend_from_slice(edited.as_ref());
            output.extend_from_slice(if empty { b"/>" } else { b">" });
            copied = end;
        }
        if !empty && text_elements.contains(&local_name) {
            let content = reader.read_text(name).map_err(xml_error)?;
            if content.contains('<') {
                continue;
            }
            let value = quick_xml::escape::unescape(&content).map_err(xml_error)?;
            if let Some(replacement) = text(local_name, &value)?.filter(|new| *new != value) {
                output.extend_from_slice(&xml[copied..end]);
                output.extend_from_slice(
                    quick_xml::escape::partial_escape(replacement.as_str()).as_bytes(),
                );
                copied = end + content.len();
            }
        }
    }
    output.extend_from_slice(&xml[copied..]);
    Ok(output)
}

/// The recorded shifts, applied to one reference at a time.
struct Shifts<'a>(&'a [ReferenceShift]);

impl Shifts<'_> {
    /// Moves a formula, whose unqualified references read `host`. What cannot be moved stays.
    fn formula(&self, host: Option<SheetId>, formula: &str) -> String {
        self.0.iter().fold(formula.to_string(), |formula, record| {
            retarget_formula_references(&formula, record.shift, false, |qualifier| {
                let edited = match qualifier {
                    Some(name) => name.to_lowercase() == record.sheet_name.to_lowercase(),
                    None => host == Some(record.sheet_id),
                };
                if edited {
                    SheetMatch::Edited
                } else {
                    SheetMatch::Other
                }
            })
            .unwrap_or(formula)
        })
    }

    /// Moves a range of a named sheet. A deleted range stays, as a source to choose anew.
    fn range(&self, sheet_name: &str, reference: &str) -> OmResult<String> {
        let mut moved = reference.to_string();
        for record in self.0 {
            if record.sheet_name.to_lowercase() == sheet_name.to_lowercase()
                && let Some(next) = replay_shifts_on_ref(&[record.shift], &moved)?
            {
                moved = next;
            }
        }
        Ok(moved)
    }
}

fn local(key: &str) -> &str {
    key.rsplit(':').next().unwrap_or(key)
}

fn unchanged(_: &[u8], _: &[(String, String)], _: &str, _: &str) -> OmResult<Option<String>> {
    Ok(None)
}

fn no_text(_: &[u8], _: &str) -> OmResult<Option<String>> {
    Ok(None)
}

/// Moves the references of every chart part, and then writes the charts whose own content
/// changed from the model.
pub(crate) fn save_chart_parts(package: &mut OpcPackage, state: &WorkbookState) -> OmResult<()> {
    let shifts = Shifts(&state.reference_shifts);
    if !shifts.0.is_empty() {
        let known = state
            .charts
            .values()
            .filter_map(|chart| chart.raw_part_uri.as_deref())
            .collect::<Vec<_>>();
        edit_parts(package, &CHART_CONTENT_TYPES, &known, |xml| {
            edit_xml(xml, &[b"f", b"sqref"], unchanged, |_, formula| {
                Ok(Some(shifts.formula(None, formula)))
            })
        })?;
    }
    for chart in state.charts.values().filter(|chart| chart.dirty) {
        let part_uri = chart.raw_part_uri.as_deref().ok_or_else(|| {
            OmError::invalid_state(
                "dirty state-only charts require package graph materialization before save",
            )
        })?;
        let source_xml = package
            .part(part_uri)
            .ok_or_else(|| {
                OmError::invalid_state(format!("dirty chart part is missing: {part_uri}"))
            })?
            .bytes
            .clone();
        let encoded_xml = encode_chart_model_xml(Some(source_xml.as_slice()), chart)?;
        let encoded_summary = parse_chart_part_summary(encoded_xml.as_slice())?;
        let encoded_chart_type = chart_type_from_summary(Some(&encoded_summary));
        if encoded_chart_type != chart.chart_type {
            return Err(OmError::invalid_state(format!(
                "chart XML encoder produced {:?} for {:?}: {part_uri}",
                encoded_chart_type, chart.chart_type
            )));
        }
        package.replace_part_bytes(part_uri, encoded_xml)?;
    }
    Ok(())
}

/// Moves the references of the parts that no typed model covers.
pub(crate) fn shift_opaque_references(
    package: &mut OpcPackage,
    state: &WorkbookState,
) -> OmResult<()> {
    let shifts = Shifts(&state.reference_shifts);
    if !shifts.0.is_empty() {
        shift_opaque_ranges(package, state, &shifts)?;
    }
    if !state.table_source_changes.is_empty() {
        edit_parts(package, &[PIVOT_CACHE_CONTENT_TYPE], &[], |xml| {
            follow_source_tables(xml, state)
        })?;
        edit_parts(package, &[CONNECTIONS_CONTENT_TYPE], &[], |xml| {
            edit_xml(
                xml,
                &[],
                |element, _, key, value| {
                    // A connection to a table of the workbook, which the data model reads.
                    Ok((element == b"rangePr" && key == "sourceName")
                        .then(|| source_of_table(state, value))
                        .flatten()
                        .and_then(|(source, _)| match source {
                            TableSource::Table(name) => Some(name),
                            TableSource::Cells(..) => None,
                        }))
                },
                no_text,
            )
        })?;
    }
    Ok(())
}

/// What became of the table with this name, and how many shifts came before.
fn source_of_table(state: &WorkbookState, name: &str) -> Option<(TableSource, usize)> {
    let mut current = None;
    for change in &state.table_source_changes {
        let name = match &current {
            None => name,
            Some((TableSource::Table(name), _)) => name,
            Some((TableSource::Cells(..), _)) => break,
        };
        if table_text_key(&change.table) == table_text_key(name) {
            current = Some((change.source.clone(), change.shifts_before));
        }
    }
    current
}

/// Changes a pivot cache whose source is a table that has another name or is no table any more.
fn follow_source_tables(xml: &[u8], state: &WorkbookState) -> OmResult<Vec<u8>> {
    let root = parse_node(xml, None)?;
    let source = root
        .child("cacheSource")
        .and_then(|source| source.child("worksheetSource"));
    let Some((source, name)) = source.and_then(|source| Some((source, source.attribute("name")?)))
    else {
        return Ok(xml.to_vec());
    };
    let attributes = match source_of_table(state, name) {
        None => return Ok(xml.to_vec()),
        Some((TableSource::Table(name), _)) => vec![("name", Some(name))],
        Some((TableSource::Cells(sheet_name, range), shifts_before)) => {
            let later = Shifts(&state.reference_shifts[shifts_before..]);
            let range = later.range(&sheet_name, &rect_reference(&range))?;
            vec![
                ("name", None),
                ("ref", Some(range)),
                ("sheet", Some(sheet_name)),
            ]
        }
    };
    let tag = with_attributes(&xml[source.open.clone()], &attributes)?;
    Ok(replace_spans(xml, vec![(source.open.clone(), tag)]))
}

fn shift_opaque_ranges(
    package: &mut OpcPackage,
    state: &WorkbookState,
    shifts: &Shifts<'_>,
) -> OmResult<()> {
    edit_parts(package, &[DRAWING_CONTENT_TYPE], &[], |xml| {
        edit_xml(
            xml,
            &[],
            |_, _, key, value| {
                Ok((local(key) == "textlink" && !value.is_empty())
                    .then(|| shifts.formula(None, value)))
            },
            no_text,
        )
    })?;
    edit_parts(package, &[PIVOT_CACHE_CONTENT_TYPE], &[], |xml| {
        edit_xml(
            xml,
            &[],
            |element, attributes, key, value| {
                move_sheet_range(shifts, element, attributes, key, value)
            },
            no_text,
        )
    })?;
    for worksheet in state.worksheets() {
        let Some(part_uri) = worksheet.part_uri.as_deref() else {
            continue;
        };
        let host = Some(worksheet.id);
        if let Some(part) = package.part(part_uri)
            && [
                b"sparkline".as_slice(),
                b"linkedCell",
                b"listFillRange",
                b"dataRef",
            ]
            .iter()
            .any(|needle| {
                part.bytes
                    .windows(needle.len())
                    .any(|window| window == *needle)
            })
        {
            // Sparklines name their data by sheet. The rewriter moved the ranges of rules, whose
            // formulas are in the same `f` elements, so unqualified references stay.
            let edited = edit_xml(
                &part.bytes,
                &[b"f"],
                |element, attributes, key, value| match local(key) {
                    "linkedCell" | "listFillRange" => Ok(Some(shifts.formula(host, value))),
                    _ => move_sheet_range(shifts, element, attributes, key, value),
                },
                |_, formula| Ok(formula.contains('!').then(|| shifts.formula(None, formula))),
            )?;
            package.replace_part_bytes(part_uri, edited)?;
        }
        for (relationship_type, target) in targets(package, part_uri)? {
            let Some(part) = package.part(&target) else {
                continue;
            };
            let edited = match relationship_type.as_str() {
                "ctrlProp" => edit_xml(
                    &part.bytes,
                    &[],
                    |_, _, key, value| {
                        Ok(matches!(
                            local(key),
                            "fmlaLink" | "fmlaRange" | "fmlaTxbx" | "fmlaGroup"
                        )
                        .then(|| shifts.formula(host, value)))
                    },
                    no_text,
                )?,
                // Legacy drawings need not be well-formed XML. One that is not stays as it is.
                "vmlDrawing" => edit_xml(
                    &part.bytes,
                    &[b"FmlaLink", b"FmlaRange", b"FmlaTxbx", b"FmlaGroup"],
                    unchanged,
                    |_, formula| Ok(Some(shifts.formula(host, formula))),
                )
                .unwrap_or_else(|_| part.bytes.clone()),
                "pivotTable" | "tableSingleCells" => {
                    let own = shifts
                        .0
                        .iter()
                        .filter(|record| Some(record.sheet_id) == host)
                        .map(|record| record.shift)
                        .collect::<Vec<_>>();
                    edit_xml(
                        &part.bytes,
                        &[],
                        |element, _, key, value| {
                            if (element == b"location" && key == "ref")
                                || (element == b"singleXmlCell" && key == "r")
                            {
                                replay_shifts_on_ref(&own, value)
                            } else {
                                Ok(None)
                            }
                        },
                        no_text,
                    )?
                }
                _ => continue,
            };
            package.replace_part_bytes(&target, edited)?;
        }
    }
    Ok(())
}

/// The `ref` of an element that names its sheet in a `sheet` attribute.
fn move_sheet_range(
    shifts: &Shifts<'_>,
    element: &[u8],
    attributes: &[(String, String)],
    key: &str,
    value: &str,
) -> OmResult<Option<String>> {
    if !matches!(element, b"worksheetSource" | b"dataRef") || key != "ref" {
        return Ok(None);
    }
    let attribute = |name: &str| {
        attributes
            .iter()
            .find(|(key, _)| local(key) == name)
            .map(|(_, value)| value.as_str())
    };
    // A source with a relationship is in another workbook.
    match attribute("sheet") {
        Some(sheet_name) if attribute("id").is_none() => shifts.range(sheet_name, value).map(Some),
        _ => Ok(None),
    }
}

/// Edits the parts of the content types, and those named.
fn edit_parts(
    package: &mut OpcPackage,
    content_types: &[&str],
    names: &[&str],
    edit: impl Fn(&[u8]) -> OmResult<Vec<u8>>,
) -> OmResult<()> {
    let edited = package
        .parts()
        .iter()
        .filter(|part| {
            part.content_type
                .as_deref()
                .is_some_and(|content_type| content_types.contains(&content_type))
                || names.contains(&part.name.as_str())
        })
        .map(|part| Ok((part.name.clone(), edit(&part.bytes)?)))
        .collect::<OmResult<Vec<_>>>()?;
    for (name, bytes) in edited {
        package.replace_part_bytes(&name, bytes)?;
    }
    Ok(())
}

/// The internal relationships of a part, as the last segment of their type and their target.
fn targets(package: &OpcPackage, part_uri: &str) -> OmResult<Vec<(String, String)>> {
    let Some(relationships) = relationships_part_uri_for_part(part_uri)
        .and_then(|relationships_uri| package.part(&relationships_uri))
    else {
        return Ok(Vec::new());
    };
    Ok(
        parse_relationship_entries_for_part(&relationships.bytes, part_uri)?
            .into_iter()
            .map(|relationship| {
                let kind = relationship.relationship_type;
                (
                    kind.rsplit('/').next().unwrap_or_default().to_string(),
                    relationship.target,
                )
            })
            .collect(),
    )
}

/// Records where each worksheet's pivot tables are, page fields included, so that the model can
/// move them and refuse to cut them.
pub(crate) fn inventory_pivot_tables(
    state: &mut WorkbookState,
    package: &OpcPackage,
) -> OmResult<()> {
    let mut ranges = BTreeMap::<SheetId, Vec<Rect>>::new();
    for worksheet in state.worksheets() {
        let Some(part_uri) = worksheet.part_uri.as_deref() else {
            continue;
        };
        for (kind, target) in targets(package, part_uri).unwrap_or_default() {
            if kind == "pivotTable"
                && let Some(range) = package
                    .part(&target)
                    .and_then(|part| pivot_range(&part.bytes))
            {
                ranges.entry(worksheet.id).or_default().push(range);
            }
        }
    }
    for (sheet_id, ranges) in ranges {
        state
            .worksheet_data_for_sheet_mut(sheet_id)?
            .structural_owners
            .pivot_table_ranges = ranges;
    }
    Ok(())
}

fn pivot_range(xml: &[u8]) -> Option<Rect> {
    let mut reader = Reader::from_reader(xml);
    loop {
        match reader.read_event().ok()? {
            Event::Start(element) | Event::Empty(element)
                if xml_local_name(element.name().as_ref()) == b"location" =>
            {
                let value = |name: &str| {
                    let attribute = element.try_get_attribute(name).ok()??;
                    attribute
                        .unescape_value()
                        .ok()
                        .map(|value| value.into_owned())
                };
                let mut range =
                    parse_bounded_a1_rect(&value("ref")?, "pivot table", "location").ok()?;
                // Page fields are above the location, with an empty row between.
                let page_rows = value("rowPageCount")
                    .and_then(|count| count.parse::<u32>().ok())
                    .unwrap_or(0);
                if page_rows > 0 {
                    range.row_first = range.row_first.saturating_sub(page_rows + 1).max(1);
                }
                return Some(range);
            }
            Event::Eof => return None,
            _ => {}
        }
    }
}
