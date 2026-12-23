//! Replaying shifts, cuts, and new sheet names onto the references that parts outside the edited
//! cells hold: chart sources, sparklines, text links, form controls, and pivot tables.
//!
//! Only the references change. Every other byte of a part stays as it is.

use super::relationships::parse_relationship_entries_for_part;
use super::{
    LoadedXlsxWorkbook, encode_chart_model_xml, parse_bounded_a1_rect, parse_chart_part_summary,
    relationships_part_uri_for_part, replay_shifts_on_ref, xml_error, xml_local_name,
};
use crate::chart_type_from_summary;
use crate::pivot_caches::{follow_cache_sources, follow_pivot_table};
use crate::worksheet::rect_reference;
use excel_model::{
    DrawingObjectModel, ReferenceChange, TableSource, WorkbookState, table_text_key,
};
use office_common::{
    FormulaReader, MoveSide, MovedRange, OmError, OmResult, Rect, SheetId, SheetMatch,
    copy_sheets_in_formula, remove_sheet_from_formula, rename_sheet_in_formula,
    retarget_formula_references,
};
use office_opc::OpcPackage;
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use std::cell::RefCell;
use std::collections::BTreeMap;

const REF_ERROR: &str = "#REF!";
const CHART_CONTENT_TYPES: [&str; 2] = [
    "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
    "application/vnd.ms-office.chartex+xml",
];
const DRAWING_CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
const CONNECTIONS_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml";

/// Rewrites attribute values and element text in place. `attribute` sees the element's local name
/// and its attributes, and `text` the local name of the parent and the content of each element of
/// `text_elements`.
pub(crate) fn edit_xml(
    xml: &[u8],
    text_elements: &[&[u8]],
    attribute: impl Fn(&[u8], &[(String, String)], &str, &str) -> OmResult<Option<String>>,
    text: impl Fn(&[u8], &str) -> OmResult<Option<String>>,
) -> OmResult<Vec<u8>> {
    let mut reader = Reader::from_reader(xml);
    let mut output = Vec::with_capacity(xml.len());
    let mut copied = 0usize;
    let mut parents = Vec::<Vec<u8>>::new();
    let position =
        |reader: &Reader<&[u8]>| usize::try_from(reader.buffer_position()).unwrap_or(xml.len());
    loop {
        let start = position(&reader);
        let event = reader.read_event().map_err(xml_error)?;
        let (element, empty) = match &event {
            Event::Start(element) => (element, false),
            Event::Empty(element) => (element, true),
            Event::End(_) => {
                parents.pop();
                continue;
            }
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
        let mut edited_attributes = attributes.clone();
        for (index, (key, value)) in attributes.iter().enumerate() {
            let replacement = attribute(local_name, &attributes, key, value)?;
            let Some(replacement) = replacement.filter(|replacement| replacement != value) else {
                continue;
            };
            // An input cell of a data table that is gone keeps its address and gets a mark.
            let mark = match (local_name, key.as_str(), replacement.as_str()) {
                (b"f", "r1", REF_ERROR) => "del1",
                (b"f", "r2", REF_ERROR) => "del2",
                _ => {
                    edited_attributes[index].1 = replacement;
                    continue;
                }
            };
            edited_attributes.retain(|(key, _)| key != mark);
            edited_attributes.push((mark.to_string(), "1".to_string()));
        }
        if edited_attributes != attributes {
            let mut edited = BytesStart::new(String::from_utf8_lossy(name.as_ref()).into_owned());
            for (key, value) in &edited_attributes {
                edited.push_attribute((key.as_str(), value.as_str()));
            }
            output.extend_from_slice(&xml[copied..start]);
            output.push(b'<');
            output.extend_from_slice(edited.as_ref());
            output.extend_from_slice(if empty { b"/>" } else { b">" });
            copied = end;
        }
        if !empty && text_elements.contains(&local_name) {
            // This reads the end of the element as well.
            let content = reader.read_text(name).map_err(xml_error)?;
            if content.contains('<') {
                continue;
            }
            let value = quick_xml::escape::unescape(&content).map_err(xml_error)?;
            let parent = parents.last().map_or(b"".as_slice(), Vec::as_slice);
            if let Some(replacement) = text(parent, &value)?.filter(|new| *new != value) {
                output.extend_from_slice(&xml[copied..end]);
                output.extend_from_slice(
                    quick_xml::escape::partial_escape(replacement.as_str()).as_bytes(),
                );
                copied = end + content.len();
            }
        } else if !empty {
            parents.push(local_name.to_vec());
        }
    }
    output.extend_from_slice(&xml[copied..]);
    Ok(output)
}

/// The formulas that were changed, with their parts and with the worksheets that these are for.
pub(crate) type FormulaLog = RefCell<Vec<(String, Option<SheetId>, String)>>;

/// The recorded changes, applied to one reference at a time.
pub(crate) struct Changes<'a> {
    changes: &'a [ReferenceChange],
    log: Option<(&'a FormulaLog, &'a str)>,
}

impl<'a> Changes<'a> {
    /// The changes since a part is in the package.
    pub(crate) fn of_part(
        state: &'a WorkbookState,
        part_uri: &'a str,
        log: Option<&'a FormulaLog>,
    ) -> Self {
        let before = state.later_parts.get(part_uri).copied().unwrap_or(0);
        Self {
            changes: state.reference_changes.get(before..).unwrap_or_default(),
            log: log.map(|log| (log, part_uri)),
        }
    }

    /// The changes after so many of them.
    pub(crate) fn since(state: &'a WorkbookState, before: usize) -> Self {
        Self {
            changes: state.reference_changes.get(before..).unwrap_or_default(),
            log: None,
        }
    }
}

fn is_same_sheet(left: &str, right: &str) -> bool {
    left.to_lowercase() == right.to_lowercase()
}

impl Changes<'_> {
    /// Changes a formula, whose unqualified references read `host`. What cannot be moved stays.
    fn formula(&self, host: Option<SheetId>, formula: &str) -> String {
        let formula = self.changed_formula(host, formula);
        if let Some((log, part_uri)) = self.log {
            let entry = (part_uri.to_string(), host, formula.clone());
            log.borrow_mut().push(entry);
        }
        formula
    }

    fn changed_formula(&self, host: Option<SheetId>, formula: &str) -> String {
        self.changes
            .iter()
            .fold(formula.to_string(), |formula, change| match change {
                ReferenceChange::Shifted {
                    sheet_id,
                    sheet_name,
                    shift,
                } => retarget_formula_references(&formula, *shift, false, |qualifier| {
                    let edited = match qualifier {
                        Some(name) => is_same_sheet(name, sheet_name),
                        None => host == Some(*sheet_id),
                    };
                    if edited {
                        SheetMatch::Edited
                    } else {
                        SheetMatch::Other
                    }
                })
                .unwrap_or(formula),
                ReferenceChange::Renamed { old, new } => {
                    rename_sheet_in_formula(&formula, old, new).into_owned()
                }
                ReferenceChange::Cut(cut) => cut
                    .rewrite(&formula, host, false, FormulaReader::Cell, &|_| false)
                    .into_owned(),
                ReferenceChange::Removed { name, sheets } => {
                    remove_sheet_from_formula(&formula, name, sheets).into_owned()
                }
                ReferenceChange::Copied { copies } => {
                    copy_sheets_in_formula(&formula, copies).into_owned()
                }
                ReferenceChange::Departed { departure, .. } => {
                    departure.rewrite(&formula).into_owned()
                }
            })
    }

    /// Changes a range of a named sheet. A range that is gone stays, as a source to choose anew.
    pub(crate) fn range(&self, sheet_name: &str, reference: Option<&str>) -> OmResult<SheetRange> {
        let mut current = SheetRange {
            sheet_name: sheet_name.to_string(),
            reference: reference.map(str::to_string),
            elsewhere: None,
        };
        for change in self.changes {
            match change {
                ReferenceChange::Shifted {
                    sheet_name, shift, ..
                } if is_same_sheet(sheet_name, &current.sheet_name) => {
                    if let Some(reference) = &current.reference
                        && let Some(next) = replay_shifts_on_ref(&[*shift], reference)?
                    {
                        current.reference = Some(next);
                    }
                }
                ReferenceChange::Renamed { old, new }
                    if is_same_sheet(old, &current.sheet_name) =>
                {
                    current.sheet_name.clone_from(new);
                }
                ReferenceChange::Cut(cut) => {
                    let Some(rect) = current
                        .reference
                        .as_deref()
                        .and_then(|text| parse_bounded_a1_rect(text, "source", "range").ok())
                    else {
                        continue;
                    };
                    let side = if is_same_sheet(&cut.source_name, &current.sheet_name) {
                        MoveSide::Source
                    } else if is_same_sheet(&cut.target_name, &current.sheet_name) {
                        MoveSide::Target
                    } else {
                        continue;
                    };
                    match cut.cells.range(side, rect) {
                        MovedRange::Unchanged | MovedRange::Gone => {}
                        MovedRange::Resized(rect) => {
                            current.reference = Some(rect_reference(&rect));
                        }
                        MovedRange::Moved(rect) => {
                            current.reference = Some(rect_reference(&rect));
                            current.sheet_name.clone_from(&cut.target_name);
                        }
                    }
                }
                // What comes later is about another worksheet with this name.
                ReferenceChange::Removed { name, .. }
                    if is_same_sheet(name, &current.sheet_name) =>
                {
                    break;
                }
                ReferenceChange::Copied { copies } => {
                    let copy = copies
                        .iter()
                        .find(|(source, _)| is_same_sheet(source, &current.sheet_name));
                    if let Some((_, copy)) = copy {
                        current.sheet_name.clone_from(copy);
                    }
                }
                ReferenceChange::Departed { departure, target } => {
                    let place = departure
                        .sheets
                        .iter()
                        .find(|place| is_same_sheet(&place.name, &current.sheet_name));
                    let Some(place) = place else {
                        continue;
                    };
                    // `Data!A1` means the worksheet of the other workbook from now on.
                    if place.is_elsewhere {
                        current.elsewhere = Some(target.clone());
                    }
                    current.sheet_name.clone_from(&place.new_name);
                    if place.is_elsewhere {
                        break;
                    }
                }
                ReferenceChange::Shifted { .. }
                | ReferenceChange::Renamed { .. }
                | ReferenceChange::Removed { .. } => {}
            }
        }
        Ok(current)
    }

    /// What a sheet is called now, if it is in the workbook.
    pub(crate) fn sheet(&self, name: &str) -> Option<String> {
        let mut current = name.to_string();
        for change in self.changes {
            let new = match change {
                ReferenceChange::Renamed { old, new } if is_same_sheet(old, &current) => new,
                ReferenceChange::Removed { name, .. } if is_same_sheet(name, &current) => {
                    return None;
                }
                ReferenceChange::Copied { copies } => {
                    let mut copies = copies.iter();
                    let copy = copies.find(|(source, _)| is_same_sheet(source, &current));
                    let Some((_, copy)) = copy else {
                        continue;
                    };
                    copy
                }
                ReferenceChange::Departed { departure, .. } => {
                    let mut places = departure.sheets.iter();
                    match places.find(|place| is_same_sheet(&place.name, &current)) {
                        Some(place) if place.is_elsewhere => return None,
                        Some(place) => &place.new_name,
                        None => continue,
                    }
                }
                _ => continue,
            };
            current.clone_from(new);
        }
        Some(current)
    }
}

/// A range as an element with a `sheet` and a `ref` states it.
pub(crate) struct SheetRange {
    pub(crate) sheet_name: String,
    pub(crate) reference: Option<String>,
    /// The file of the workbook with this sheet, as a relationship has it, if it is another one.
    pub(crate) elsewhere: Option<String>,
}

fn local(key: &str) -> &str {
    key.rsplit(':').next().unwrap_or(key)
}

pub(crate) fn unchanged(
    _: &[u8],
    _: &[(String, String)],
    _: &str,
    _: &str,
) -> OmResult<Option<String>> {
    Ok(None)
}

fn no_text(_: &[u8], _: &str) -> OmResult<Option<String>> {
    Ok(None)
}

/// Moves the references of every chart part.
fn shift_chart_references(
    package: &mut OpcPackage,
    state: &WorkbookState,
    log: Option<&FormulaLog>,
) -> OmResult<()> {
    let known = state
        .charts
        .values()
        .filter_map(|chart| chart.raw_part_uri.as_deref())
        .collect::<Vec<_>>();
    edit_parts(package, &CHART_CONTENT_TYPES, &known, |part_uri, xml| {
        let changes = Changes::of_part(state, part_uri, log);
        let xml = follow_pivot_table(xml, &changes)?;
        edit_xml(&xml, &[b"f", b"sqref"], unchanged, |_, formula| {
            Ok(Some(changes.formula(None, formula)))
        })
    })
}

/// Moves the references of every chart part, and then writes the charts whose own content
/// changed from the model.
pub(crate) fn save_chart_parts(package: &mut OpcPackage, state: &WorkbookState) -> OmResult<()> {
    if !state.reference_changes.is_empty() {
        shift_chart_references(package, state, None)?;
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
    if !state.reference_changes.is_empty() {
        shift_opaque_ranges(package, state, None)?;
    }
    if !state.reference_changes.is_empty() || !state.table_source_changes.is_empty() {
        follow_cache_sources(package, state)?;
    }
    if !state.table_source_changes.is_empty() {
        edit_parts(package, &[CONNECTIONS_CONTENT_TYPE], &[], |_, xml| {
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
                            TableSource::Cells(..) | TableSource::Elsewhere { .. } => None,
                        }))
                },
                no_text,
            )
        })?;
    }
    Ok(())
}

/// What became of the table with this name, and how many changes came before.
pub(crate) fn source_of_table(state: &WorkbookState, name: &str) -> Option<(TableSource, usize)> {
    let mut current = None;
    for change in &state.table_source_changes {
        let name = match &current {
            None => name,
            Some((TableSource::Table(name), _)) => name,
            Some((TableSource::Cells(..) | TableSource::Elsewhere { .. }, _)) => break,
        };
        if table_text_key(&change.table) == table_text_key(name) {
            current = Some((change.source.clone(), change.changes_before));
        }
    }
    current
}

fn shift_opaque_ranges(
    package: &mut OpcPackage,
    state: &WorkbookState,
    log: Option<&FormulaLog>,
) -> OmResult<()> {
    edit_parts(package, &[DRAWING_CONTENT_TYPE], &[], |part_uri, xml| {
        let changes = Changes::of_part(state, part_uri, log);
        edit_xml(
            xml,
            &[],
            |_, _, key, value| {
                Ok((local(key) == "textlink" && !value.is_empty())
                    .then(|| changes.formula(None, value)))
            },
            no_text,
        )
    })?;
    edit_parts(
        package,
        &[CONNECTIONS_CONTENT_TYPE],
        &[],
        |part_uri, xml| {
            let changes = Changes::of_part(state, part_uri, log);
            edit_xml(
                xml,
                &[],
                |element, _, key, value| {
                    // The cell that a query takes a parameter from.
                    Ok((element == b"parameter" && key == "cell")
                        .then(|| changes.formula(None, value)))
                },
                no_text,
            )
        },
    )?;
    for worksheet in state.worksheets() {
        let Some(part_uri) = worksheet.part_uri.as_deref() else {
            continue;
        };
        let host = Some(worksheet.id);
        let changes = &Changes::of_part(state, part_uri, log);
        if let Some(part) = package.part(part_uri)
            && [
                b"sparkline".as_slice(),
                b"linkedCell",
                b"listFillRange",
                b"dataRef",
                b"dataTable",
            ]
            .iter()
            .any(|needle| {
                part.bytes
                    .windows(needle.len())
                    .any(|window| window == *needle)
            })
        {
            // The formulas of cells and rules, which have the same name as those of sparklines,
            // come from the model and have been moved.
            let edited = edit_xml(
                &part.bytes,
                &[b"f"],
                |element, attributes, key, value| match local(key) {
                    "linkedCell" | "listFillRange" => Ok(Some(changes.formula(host, value))),
                    // The cells whose values a data table replaces.
                    "r1" | "r2" if element == b"f" => {
                        let mark = if key == "r1" { "del1" } else { "del2" };
                        let is_gone = attributes.iter().any(|(key, value)| {
                            key == mark && matches!(value.as_str(), "1" | "true")
                        });
                        Ok((!is_gone).then(|| changes.formula(host, value)))
                    }
                    _ => move_sheet_range(changes, element, attributes, key),
                },
                |parent, formula| {
                    // The data of a sparkline, and the dates of a group of them.
                    Ok(matches!(parent, b"sparkline" | b"sparklineGroup")
                        .then(|| changes.formula(host, formula)))
                },
            )?;
            package.replace_part_bytes(part_uri, edited)?;
        }
        for (relationship_type, target) in targets(package, part_uri)? {
            let Some(part) = package.part(&target) else {
                continue;
            };
            let changes = &Changes::of_part(state, &part.name, log);
            let edited = match relationship_type.as_str() {
                "ctrlProp" => edit_xml(
                    &part.bytes,
                    &[],
                    |_, _, key, value| {
                        Ok(matches!(
                            local(key),
                            "fmlaLink" | "fmlaRange" | "fmlaTxbx" | "fmlaGroup"
                        )
                        .then(|| changes.formula(host, value)))
                    },
                    no_text,
                )?,
                // Legacy drawings need not be well-formed XML. One that is not stays as it is.
                "vmlDrawing" => edit_xml(
                    &part.bytes,
                    &[b"FmlaLink", b"FmlaRange", b"FmlaTxbx", b"FmlaGroup"],
                    unchanged,
                    |_, formula| Ok(Some(changes.formula(host, formula))),
                )
                .unwrap_or_else(|_| part.bytes.clone()),
                "pivotTable" | "tableSingleCells" => {
                    let own = changes
                        .changes
                        .iter()
                        .filter_map(|change| match change {
                            ReferenceChange::Shifted {
                                sheet_id, shift, ..
                            } if Some(*sheet_id) == host => Some(*shift),
                            _ => None,
                        })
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

impl LoadedXlsxWorkbook {
    /// The formulas in parts that keep their source text, as a save would write them, and the
    /// sheets that these parts are for, as far as that is known.
    pub fn preserved_formulas(&self) -> OmResult<Vec<(Option<SheetId>, String)>> {
        let (mut package, state) = (self.package.clone(), &self.state);
        let log = FormulaLog::default();
        shift_chart_references(&mut package, state, Some(&log))?;
        shift_opaque_ranges(&mut package, state, Some(&log))?;
        let mut hosts = BTreeMap::new();
        for drawing in state.drawings.values() {
            let host = drawing.host_sheet_id;
            let charts = drawing.objects.iter().filter_map(|object| match object {
                DrawingObjectModel::ChartFrame(frame) => state.charts.get(&frame.chart_id),
                DrawingObjectModel::UnsupportedRaw { .. } => None,
            });
            let charts = charts.map(|chart| chart.raw_part_uri.as_deref());
            let parts = charts.chain([drawing.raw_part_uri.as_deref()]);
            hosts.extend(parts.flatten().map(|part_uri| (part_uri, host)));
        }
        let formulas = log.into_inner().into_iter();
        let formulas = formulas.map(|(part_uri, host, formula)| {
            let host = host.or_else(|| hosts.get(part_uri.as_str()).copied());
            (host, formula)
        });
        Ok(formulas.collect())
    }
}

/// The `ref` and the `sheet` of an element that names its sheet.
fn move_sheet_range(
    changes: &Changes<'_>,
    element: &[u8],
    attributes: &[(String, String)],
    key: &str,
) -> OmResult<Option<String>> {
    if element != b"dataRef" || !matches!(key, "ref" | "sheet") {
        return Ok(None);
    }
    let attribute = |name: &str| {
        attributes
            .iter()
            .find(|(key, _)| local(key) == name)
            .map(|(_, value)| value.as_str())
    };
    // A source with a relationship is in another workbook.
    let Some(sheet_name) = attribute("sheet").filter(|_| attribute("id").is_none()) else {
        return Ok(None);
    };
    let source = changes.range(sheet_name, attribute("ref"))?;
    Ok(if key == "ref" {
        source.reference
    } else {
        // Another workbook has no place in such an element.
        let is_here = source.elsewhere.is_none();
        is_here.then_some(source.sheet_name)
    })
}

/// Edits the parts of the content types, and those named. `edit` gets the name of a part and what
/// is in it.
fn edit_parts(
    package: &mut OpcPackage,
    content_types: &[&str],
    names: &[&str],
    edit: impl Fn(&str, &[u8]) -> OmResult<Vec<u8>>,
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
        .map(|part| Ok((part.name.clone(), edit(&part.name, &part.bytes)?)))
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
        if let Some(part_uri) = worksheet.part_uri.as_deref() {
            ranges.insert(worksheet.id, pivot_table_ranges(package, part_uri));
        }
    }
    ranges.retain(|_, ranges| !ranges.is_empty());
    for (sheet_id, ranges) in ranges {
        state
            .worksheet_data_for_sheet_mut(sheet_id)?
            .structural_owners
            .pivot_table_ranges = ranges;
    }
    Ok(())
}

/// Where the pivot tables of a worksheet are, page fields included.
pub(crate) fn pivot_table_ranges(package: &OpcPackage, part_uri: &str) -> Vec<Rect> {
    let targets = targets(package, part_uri).unwrap_or_default().into_iter();
    let pivot_tables = targets.filter(|(kind, _)| kind == "pivotTable");
    let parts = pivot_tables.filter_map(|(_, target)| package.part(&target));
    parts.filter_map(|part| pivot_range(&part.bytes)).collect()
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
