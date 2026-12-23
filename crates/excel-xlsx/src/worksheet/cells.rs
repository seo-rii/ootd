use super::super::{
    WorksheetSupportParts,
    dialect::{
        STRICT_OFFICE_DOCUMENT_RELATIONSHIPS_NAMESPACE, STRICT_SPREADSHEETML_NAMESPACE,
        TRANSITIONAL_OFFICE_DOCUMENT_RELATIONSHIPS_NAMESPACE,
    },
    io_error,
    shared_strings::parse_preserved_text_item,
    xml::{
        decode_general_reference, expanded_name_is, namespaced_attribute_is, qualified_name_like,
        resolved_element_is, unqualified_attribute_is,
    },
    xml_error,
};

use super::cell_metadata::WorkbookCellMetadata;
use super::cell_text::{decode_cell_text, encode_cell_text, text_needs_space_preserved};
use super::filters::read_worksheet_filters;
use super::formula_grammar::{file_formula_to_model, model_formula_to_file};
use super::prune::prune_emptied_containers;
use excel_model::{
    CellData, ColumnLayout, ConditionalFormatOwner, DEFAULT_STYLE, FormulaGroup, FormulaGroupKind,
    RowLayout, SheetFormat, WorksheetData, WorksheetStructuralOwners,
};
use office_common::{
    CellError, CellValue, ExcelLimits, FormulaSource, IsoDateTime, OmError, OmErrorCode, OmResult,
    Rect, RichTextSource, RichTextValue, StructuralAxis, StructuralShift, StyleId,
    retarget_unqualified_references,
};
use quick_xml::escape::partial_escape;
use quick_xml::events::{BytesEnd, BytesStart, BytesText, Event};
use quick_xml::name::NamespaceResolver;
use quick_xml::{NsReader, Writer};
use std::collections::{BTreeMap, BTreeSet};
use std::io::{Cursor, Write};

const EXCEL_MAX_ROW_INDEX: u32 = ExcelLimits::MAX_ROW_INDEX;
const EXCEL_MAX_COLUMN_INDEX: u32 = ExcelLimits::MAX_COLUMN_INDEX;
const SPREADSHEET_DRAWING_NAMESPACE: &[u8] =
    b"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const EXCEL_2010_SPREADSHEET_NAMESPACE: &[u8] =
    b"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const EXCEL_MAIN_NAMESPACE: &[u8] = b"http://schemas.microsoft.com/office/excel/2006/main";

#[derive(Debug, Clone)]
enum RowContentSegment {
    Opaque(Vec<u8>),
    Cell((u32, u32)),
}

#[derive(Debug, Clone, Copy)]
enum CellContentSegment {
    Opaque,
    Formula,
    Value,
    InlineString,
}

struct CurrentInlineStringItem {
    item_start: usize,
    inner_start: Option<usize>,
    preserve_raw_hint: bool,
    root_attributes: Vec<(String, String)>,
    namespace_declarations: Vec<(String, String)>,
}

struct PendingInlineStringItem {
    item: CurrentInlineStringItem,
    inner_end: Option<usize>,
}

pub(crate) fn collect_support_part_dimension_coords(
    support_parts: Option<&WorksheetSupportParts>,
) -> BTreeSet<(u32, u32)> {
    let mut coordinates = BTreeSet::new();
    let Some(support_parts) = support_parts else {
        return coordinates;
    };

    if support_parts.hyperlink_summaries.is_empty() {
        for hyperlink_ref in &support_parts.hyperlink_refs {
            extend_dimension_coords_from_reference(&mut coordinates, hyperlink_ref);
        }
    } else {
        for hyperlink_summary in &support_parts.hyperlink_summaries {
            extend_dimension_coords_from_reference(&mut coordinates, &hyperlink_summary.reference);
        }
    }

    if support_parts.comment_summaries.is_empty() {
        for anchor_refs in support_parts.comment_anchor_refs.values() {
            for anchor_ref in anchor_refs {
                extend_dimension_coords_from_reference(&mut coordinates, anchor_ref);
            }
        }
    } else {
        for comment_summary in support_parts.comment_summaries.values() {
            for comment in &comment_summary.comments {
                extend_dimension_coords_from_reference(&mut coordinates, &comment.reference);
            }
        }
    }

    coordinates
}

pub(crate) fn extend_dimension_coords_from_reference(
    coordinates: &mut BTreeSet<(u32, u32)>,
    reference: &str,
) {
    for component in reference.split(',') {
        let normalized = component.trim().replace('$', "");
        let trimmed = normalized.trim();
        if trimmed.is_empty() {
            continue;
        }
        if let Some((start, end)) = trimmed.split_once(':') {
            if let Ok(start_coordinates) = parse_cell_reference(start.trim(), None) {
                coordinates.insert(start_coordinates);
            }
            if let Ok(end_coordinates) = parse_cell_reference(end.trim(), None) {
                coordinates.insert(end_coordinates);
            }
            continue;
        }
        if let Ok(single_coordinates) = parse_cell_reference(trimmed, None) {
            coordinates.insert(single_coordinates);
        }
    }
}

pub(crate) fn parse_cell_reference(
    reference: &str,
    current_row: Option<u32>,
) -> OmResult<(u32, u32)> {
    let bytes = reference.as_bytes();
    let mut index = 0usize;
    if bytes.get(index) == Some(&b'$') {
        index += 1;
    }

    let column_start = index;
    let mut col = 0u32;
    while let Some(byte) = bytes.get(index).copied()
        && byte.is_ascii_alphabetic()
    {
        let value = u32::from(byte.to_ascii_uppercase() - b'A' + 1);
        col = col
            .checked_mul(26)
            .and_then(|current| current.checked_add(value))
            .ok_or_else(|| {
                OmError::parse(format!(
                    "worksheet cell reference exceeds Excel grid XFD1048576: {reference}"
                ))
            })?;
        if col > EXCEL_MAX_COLUMN_INDEX {
            return Err(OmError::parse(format!(
                "worksheet cell reference exceeds Excel grid XFD1048576: {reference}"
            )));
        }
        index += 1;
    }
    if index == column_start {
        return Err(OmError::new(
            OmErrorCode::Parse,
            format!("invalid worksheet cell reference: {reference}"),
        ));
    }

    if index == bytes.len() {
        let row = current_row.ok_or_else(|| {
            OmError::parse(format!("invalid worksheet cell reference: {reference}"))
        })?;
        if row == 0 || row > EXCEL_MAX_ROW_INDEX {
            return Err(OmError::parse(format!(
                "worksheet cell reference exceeds Excel grid XFD1048576: {reference}"
            )));
        }
        return Ok((row, col));
    }

    if bytes.get(index) == Some(&b'$') {
        index += 1;
    }
    let row_start = index;
    let mut row = 0u32;
    while let Some(byte) = bytes.get(index).copied()
        && byte.is_ascii_digit()
    {
        row = row
            .checked_mul(10)
            .and_then(|current| current.checked_add(u32::from(byte - b'0')))
            .ok_or_else(|| {
                OmError::parse(format!(
                    "worksheet cell reference exceeds Excel grid XFD1048576: {reference}"
                ))
            })?;
        if row > EXCEL_MAX_ROW_INDEX {
            return Err(OmError::parse(format!(
                "worksheet cell reference exceeds Excel grid XFD1048576: {reference}"
            )));
        }
        index += 1;
    }
    if index == row_start || index != bytes.len() || row == 0 {
        return Err(OmError::new(
            OmErrorCode::Parse,
            format!("invalid worksheet cell reference: {reference}"),
        ));
    }

    Ok((row, col))
}

pub(crate) fn parse_bounded_a1_rect(
    reference: &str,
    part_uri: &str,
    owner: &str,
) -> OmResult<Rect> {
    let (first, last) = reference
        .split_once(':')
        .map_or((reference, reference), |(first, last)| (first, last));
    let (row_first, col_first) = parse_cell_reference(first, None)
        .map_err(|error| OmError::new(error.code, format!("{part_uri}: {}", error.message)))?;
    let (row_last, col_last) = parse_cell_reference(last, None)
        .map_err(|error| OmError::new(error.code, format!("{part_uri}: {}", error.message)))?;
    if row_first > row_last || col_first > col_last {
        return Err(OmError::parse(format!(
            "{part_uri}: invalid {owner} range: {reference}"
        )));
    }
    Ok(Rect {
        row_first,
        row_last,
        col_first,
        col_last,
    })
}

#[derive(Debug)]
struct PendingFormulaGroup {
    kind: FormulaGroupKind,
    reference: Option<String>,
    shared_index: Option<String>,
}

fn rect_contains(rect: &Rect, (row, col): (u32, u32)) -> bool {
    row >= rect.row_first && row <= rect.row_last && col >= rect.col_first && col <= rect.col_last
}

fn rects_overlap(left: &Rect, right: &Rect) -> bool {
    left.row_first <= right.row_last
        && right.row_first <= left.row_last
        && left.col_first <= right.col_last
        && right.col_first <= left.col_last
}

fn replay_shifts_on_cell(shifts: &[StructuralShift], key: (u32, u32)) -> Option<(u32, u32)> {
    shifts
        .iter()
        .try_fold(key, |key, shift| shift.shift_cell(key))
}

fn remap_shifted_cells<T>(shifts: &[StructuralShift], map: &mut BTreeMap<(u32, u32), T>) {
    *map = std::mem::take(map)
        .into_iter()
        .filter_map(|(key, value)| replay_shifts_on_cell(shifts, key).map(|key| (key, value)))
        .collect();
}

fn replay_shifts_on_rect(shifts: &[StructuralShift], rect: Rect) -> Option<Rect> {
    shifts
        .iter()
        .try_fold(rect, |rect, shift| shift.shift_rect(rect))
}

/// Replays structural shifts onto a space-separated `sqref`, dropping deleted ranges and
/// splitting ranges a banded shift cuts through. `None` means every range was deleted.
pub(crate) fn replay_shifts_on_sqref(
    shifts: &[StructuralShift],
    sqref: &str,
) -> OmResult<Option<String>> {
    let mut kept = Vec::new();
    for part in sqref.split_whitespace() {
        let rect = parse_bounded_a1_rect(&part.replace('$', ""), "worksheet", "range")?;
        let mut rects = vec![rect];
        for shift in shifts {
            rects = rects
                .into_iter()
                .flat_map(|rect| shift.shift_rule_rect_split(rect))
                .collect();
        }
        kept.extend(rects.iter().map(rect_reference));
    }
    Ok((!kept.is_empty()).then(|| kept.join(" ")))
}

/// Replays structural shifts onto a single-range `ref`. A banded shift that cuts through the
/// range would split it, which a single range cannot hold, so it is refused.
pub(crate) fn replay_shifts_on_ref(
    shifts: &[StructuralShift],
    reference: &str,
) -> OmResult<Option<String>> {
    let moved = replay_shifts_on_sqref(shifts, reference)?;
    if moved.as_deref().is_some_and(|moved| moved.contains(' ')) {
        return Err(OmError::unsupported(format!(
            "structural shift through part of range {reference} is not implemented"
        )));
    }
    Ok(moved)
}

/// Rewrites the range attributes of a worksheet element through recorded structural shifts.
/// `None` means the element's whole range was deleted and the element is removed.
fn shift_worksheet_element(
    element: &BytesStart<'_>,
    local_name: Option<&[u8]>,
    worksheet: &WorksheetData,
) -> OmResult<Option<BytesStart<'static>>> {
    let shifts = worksheet.structural_shifts.as_slice();
    let Some(local_name) = local_name.filter(|_| !shifts.is_empty()) else {
        return Ok(Some(element.to_owned()));
    };
    if local_name == b"mergeCells" {
        // Merges on deleted rows or columns are removed; the container needs at least one.
        let remaining = worksheet.structural_owners.merged_ranges.len();
        if remaining == 0 {
            return Ok(None);
        }
        let mut shifted =
            BytesStart::new(String::from_utf8_lossy(element.name().as_ref()).into_owned());
        for attribute in element.attributes() {
            let attribute = attribute.map_err(xml_error)?;
            if attribute.key.as_ref() == b"count" {
                shifted.push_attribute(("count", remaining.to_string().as_str()));
            } else {
                shifted.push_attribute(attribute);
            }
        }
        return Ok(Some(shifted));
    }
    let range_attributes: &[&[u8]] = match local_name {
        b"mergeCell" | b"hyperlink" | b"autoFilter" | b"sortState" | b"sortCondition" => &[b"ref"],
        b"dataValidation"
        | b"conditionalFormatting"
        | b"protectedRange"
        | b"ignoredError"
        | b"scenarios" => &[b"sqref"],
        b"inputCells" | b"cellWatch" => &[b"r"],
        b"selection" => &[b"sqref", b"activeCell"],
        b"pane" => &[b"topLeftCell"],
        b"col" => &[b"min", b"max"],
        b"cfvo" => &[b"val"],
        _ => return Ok(Some(element.to_owned())),
    };
    let mut attributes = Vec::new();
    for attribute in element.attributes() {
        let attribute = attribute.map_err(xml_error)?;
        let value = attribute.unescape_value().map_err(xml_error)?.into_owned();
        attributes.push((attribute.key.as_ref().to_vec(), value));
    }
    let value_of = |name: &[u8]| {
        attributes
            .iter()
            .find(|(key, _)| key.as_slice() == name)
            .map(|(_, value)| value.clone())
    };
    let mut replacements = Vec::<(&[u8], String)>::new();
    match local_name {
        b"col" => {
            let (Some(min), Some(max)) = (value_of(b"min"), value_of(b"max")) else {
                return Ok(Some(element.to_owned()));
            };
            let parse = |value: &str| {
                value.parse::<u32>().map_err(|_| {
                    OmError::parse(format!("worksheet col has invalid bound: {value}"))
                })
            };
            let rect = Rect {
                row_first: 1,
                row_last: 1,
                col_first: parse(&min)?,
                col_last: parse(&max)?,
            };
            let column_shifts = shifts
                .iter()
                .copied()
                .filter(|shift| shift.axis == StructuralAxis::Columns && shift.is_whole())
                .collect::<Vec<_>>();
            let Some(rect) = replay_shifts_on_rect(&column_shifts, rect) else {
                return Ok(None);
            };
            replacements.push((b"min", rect.col_first.to_string()));
            replacements.push((b"max", rect.col_last.to_string()));
        }
        b"cfvo" => {
            // A threshold value may be a formula on the edited sheet.
            if let Some(value) = value_of(b"val") {
                let moved = shifts.iter().fold(value, |formula, shift| {
                    retarget_unqualified_references(&formula, *shift)
                });
                replacements.push((b"val", moved));
            }
        }
        b"selection" | b"pane" => {
            for &name in range_attributes {
                let Some(value) = value_of(name) else {
                    continue;
                };
                // Some writers leave `#REF!` in a selection. A place that is not one is dropped.
                let places = value
                    .split_whitespace()
                    .filter(|place| {
                        parse_bounded_a1_rect(&place.replace('$', ""), "worksheet", "cell").is_ok()
                    })
                    .collect::<Vec<_>>()
                    .join(" ");
                let moved = replay_shifts_on_sqref(shifts, &places)?;
                // A selection or pane origin on deleted cells returns to A1, as Excel does.
                replacements.push((name, moved.unwrap_or_else(|| "A1".to_string())));
            }
        }
        _ => {
            let name = range_attributes[0];
            let Some(value) = value_of(name) else {
                return Ok(Some(element.to_owned()));
            };
            let moved = if name == b"sqref" {
                replay_shifts_on_sqref(shifts, &value)?
            } else {
                replay_shifts_on_ref(shifts, &value)?
            };
            match moved {
                // A merge that shrinks to one cell is no merge.
                Some(moved) if local_name == b"mergeCell" && !moved.contains(':') => {
                    return Ok(None);
                }
                Some(moved) => replacements.push((name, moved)),
                // The result cells of the scenarios are optional.
                None if local_name == b"scenarios" => attributes.retain(|(key, _)| key != name),
                None => return Ok(None),
            }
        }
    }
    let mut shifted =
        BytesStart::new(String::from_utf8_lossy(element.name().as_ref()).into_owned());
    for (key, value) in &attributes {
        let value = replacements
            .iter()
            .find(|(name, _)| *name == key.as_slice())
            .map_or(value.as_str(), |(_, replacement)| replacement.as_str());
        // The text form escapes the value again, which the byte form would not.
        shifted.push_attribute((String::from_utf8_lossy(key).as_ref(), value));
    }
    Ok(Some(shifted))
}

/// Moves a manual or automatic page break with the row or column after it. `None` means that row or
/// column was deleted.
fn shift_page_break(
    element: &BytesStart<'_>,
    axis: StructuralAxis,
    shifts: &[StructuralShift],
) -> OmResult<Option<BytesStart<'static>>> {
    let mut shifted =
        BytesStart::new(String::from_utf8_lossy(element.name().as_ref()).into_owned());
    for attribute in element.attributes() {
        let attribute = attribute.map_err(xml_error)?;
        let id = (attribute.key.as_ref() == b"id")
            .then(|| {
                std::str::from_utf8(&attribute.value)
                    .ok()?
                    .trim()
                    .parse::<u32>()
                    .ok()
            })
            .flatten();
        let Some(id) = id else {
            shifted.push_attribute(attribute);
            continue;
        };
        let moved = shifts
            .iter()
            .filter(|shift| shift.axis == axis && shift.is_whole())
            .try_fold(id.saturating_add(1), |next, shift| shift.shift_index(next));
        let Some(moved) = moved else {
            return Ok(None);
        };
        shifted.push_attribute(("id", (moved - 1).to_string().as_str()));
    }
    Ok(Some(shifted))
}

/// The cell anchor of a form control or embedded object, which the rewriter moves with its cells.
#[derive(Default)]
struct ObjectAnchor {
    moves: bool,
    resizes: bool,
    /// How far the first corner went, by row and by column. An object that does not resize takes
    /// its second corner along.
    moved_by: [i64; 2],
}

impl ObjectAnchor {
    fn new(element: &BytesStart<'_>) -> OmResult<Self> {
        let flag = |name: &str| -> OmResult<bool> {
            Ok(element
                .try_get_attribute(name)
                .map_err(xml_error)?
                .is_some_and(|value| matches!(value.value.as_ref(), b"1" | b"true")))
        };
        Ok(Self {
            moves: flag("moveWithCells")?,
            resizes: flag("sizeWithCells")?,
            moved_by: [0; 2],
        })
    }

    fn shift(
        &mut self,
        axis: StructuralAxis,
        second: bool,
        value: &str,
        shifts: &[StructuralShift],
    ) -> String {
        let Ok(index) = value.trim().parse::<u32>() else {
            return value.to_string();
        };
        let slot = usize::from(axis == StructuralAxis::Columns);
        let moved = if !self.moves && !self.resizes {
            index
        } else if second && !self.resizes {
            u32::try_from(i64::from(index) + self.moved_by[slot]).unwrap_or(index)
        } else {
            shifts
                .iter()
                .filter(|shift| shift.axis == axis && shift.is_whole())
                .fold(index, |index, shift| match shift.shift_index(index + 1) {
                    Some(moved) => moved - 1,
                    // An edge on a deleted row or column goes to the first one after it.
                    None if shift.insert => index,
                    None => shift.first - 1,
                })
        };
        if !second {
            self.moved_by[slot] = i64::from(moved) - i64::from(index);
        }
        moved.to_string()
    }
}

/// Worksheet element text the rewriter moves through recorded structural shifts.
#[derive(Clone, Copy)]
enum StructuralText {
    /// The row or column of an object anchor's first or second corner.
    Anchor { axis: StructuralAxis, second: bool },
    /// A validation or conditional-format formula on the edited sheet.
    Formula,
    /// An x14 `xm:sqref` range list.
    Sqref,
}

pub(crate) fn rect_reference(rect: &Rect) -> String {
    let first = cell_reference(rect.row_first, rect.col_first);
    let last = cell_reference(rect.row_last, rect.col_last);
    if first == last {
        first
    } else {
        format!("{first}:{last}")
    }
}

/// Reads one `<f>` element's group attributes. Array formulas record their spill range on the
/// owning cell immediately; shared and data-table formulas are recorded when the cell closes.
fn begin_formula_element(
    element: &BytesStart<'_>,
    resolver: &NamespaceResolver,
    decoder: quick_xml::encoding::Decoder,
    cell: Option<(u32, u32, &mut Option<Rect>)>,
    is_dynamic_array_cell: bool,
    pending_group: &mut Option<PendingFormulaGroup>,
    worksheet_part_uri: &str,
) -> OmResult<()> {
    let mut formula_type = None;
    let mut formula_reference = None;
    let mut shared_index = None;
    for attr in element.attributes() {
        let attr = attr.map_err(xml_error)?;
        let value = attr
            .decode_and_unescape_value(decoder)
            .map_err(xml_error)?
            .into_owned();
        if unqualified_attribute_is(resolver, attr.key, b"t") {
            formula_type = Some(value);
        } else if unqualified_attribute_is(resolver, attr.key, b"ref") {
            formula_reference = Some(value);
        } else if unqualified_attribute_is(resolver, attr.key, b"si") {
            shared_index = Some(value);
        }
    }
    let group_kind = match formula_type.as_deref() {
        None | Some("normal") => return Ok(()),
        Some("array") if is_dynamic_array_cell => None,
        Some("array") => Some(FormulaGroupKind::LegacyArray),
        Some("shared") => Some(FormulaGroupKind::Shared),
        Some("dataTable") => Some(FormulaGroupKind::DataTable),
        Some(other) => {
            return Err(OmError::parse(format!(
                "{worksheet_part_uri}: unsupported formula type {other}"
            )));
        }
    };
    let Some((row, col, current_spill_range)) = cell else {
        return Err(OmError::parse(format!(
            "{worksheet_part_uri}: {} formula is not contained by a worksheet cell",
            formula_type.as_deref().unwrap_or_default()
        )));
    };
    if let Some(kind) = group_kind {
        *pending_group = Some(PendingFormulaGroup {
            kind,
            reference: formula_reference,
            shared_index,
        });
        return Ok(());
    }

    let formula_reference = formula_reference.ok_or_else(|| {
        OmError::new(
            OmErrorCode::Parse,
            "array formula is missing its spill range reference",
        )
    })?;
    let normalized = formula_reference.replace('$', "");
    let (first, last) = normalized.split_once(':').map_or(
        (normalized.as_str(), normalized.as_str()),
        |(first, last)| (first, last),
    );
    let (row_first, col_first) = parse_cell_reference(first, None).map_err(|error| {
        OmError::new(
            error.code,
            format!("{worksheet_part_uri}: {}", error.message),
        )
    })?;
    let (row_last, col_last) = parse_cell_reference(last, None).map_err(|error| {
        OmError::new(
            error.code,
            format!("{worksheet_part_uri}: {}", error.message),
        )
    })?;
    if row_first > row_last || col_first > col_last {
        return Err(OmError::new(
            OmErrorCode::Parse,
            format!("invalid array formula spill range: {formula_reference}"),
        ));
    }
    if (row, col) != (row_first, col_first) {
        return Err(OmError::new(
            OmErrorCode::Parse,
            format!(
                "array formula anchor {} is not the top-left of {formula_reference}",
                cell_reference(row, col),
            ),
        ));
    }
    *current_spill_range = Some(Rect {
        row_first,
        row_last,
        col_first,
        col_last,
    });
    Ok(())
}

fn record_formula_group(
    anchor: (u32, u32),
    pending: PendingFormulaGroup,
    has_formula_text: bool,
    formula_groups: &mut BTreeMap<(u32, u32), FormulaGroup>,
    shared_formula_masters: &mut BTreeMap<u32, (u32, u32)>,
    shared_formula_children: &mut Vec<((u32, u32), u32)>,
    worksheet_part_uri: &str,
) -> OmResult<()> {
    let reference = cell_reference(anchor.0, anchor.1);
    let parse_range = |value: &str, owner: &str| {
        parse_bounded_a1_rect(&value.replace('$', ""), worksheet_part_uri, owner)
    };
    match pending.kind {
        FormulaGroupKind::Shared => {
            let shared_index = pending.shared_index.ok_or_else(|| {
                OmError::parse(format!(
                    "{worksheet_part_uri}: shared formula at {reference} is missing its shared index"
                ))
            })?;
            let shared_index = shared_index.parse::<u32>().map_err(|_| {
                OmError::parse(format!(
                    "{worksheet_part_uri}: invalid shared formula index at {reference}: {shared_index}"
                ))
            })?;
            let Some(range_reference) = pending.reference else {
                shared_formula_children.push((anchor, shared_index));
                return Ok(());
            };
            let range = parse_range(&range_reference, "shared formula")?;
            if !rect_contains(&range, anchor) {
                return Err(OmError::parse(format!(
                    "{worksheet_part_uri}: shared formula master {reference} is outside shared formula range {range_reference}"
                )));
            }
            if !has_formula_text {
                return Err(OmError::parse(format!(
                    "{worksheet_part_uri}: shared formula master {reference} has no formula text"
                )));
            }
            if shared_formula_masters
                .insert(shared_index, anchor)
                .is_some()
            {
                return Err(OmError::parse(format!(
                    "{worksheet_part_uri}: duplicate shared formula index {shared_index} at {reference}"
                )));
            }
            formula_groups.insert(
                anchor,
                FormulaGroup {
                    kind: FormulaGroupKind::Shared,
                    range,
                    shared_index: Some(shared_index),
                    members: BTreeSet::new(),
                },
            );
        }
        FormulaGroupKind::DataTable | FormulaGroupKind::LegacyArray => {
            let (label, owner) = if pending.kind == FormulaGroupKind::DataTable {
                ("data table formula", "data table")
            } else {
                ("array formula", "array formula")
            };
            let range_reference = pending.reference.ok_or_else(|| {
                OmError::parse(format!(
                    "{worksheet_part_uri}: {label} at {reference} is missing its range reference"
                ))
            })?;
            let range = parse_range(&range_reference, owner)?;
            if (range.row_first, range.col_first) != anchor {
                return Err(OmError::parse(format!(
                    "{worksheet_part_uri}: {label} anchor {reference} is not the top-left of {range_reference}"
                )));
            }
            if pending.kind == FormulaGroupKind::LegacyArray && !has_formula_text {
                return Err(OmError::parse(format!(
                    "{worksheet_part_uri}: array formula anchor {reference} has no formula text"
                )));
            }
            formula_groups.insert(
                anchor,
                FormulaGroup {
                    kind: pending.kind,
                    range,
                    shared_index: None,
                    members: BTreeSet::new(),
                },
            );
        }
    }
    Ok(())
}

/// Attaches shared children to their masters and rejects cells owned by more than one formula
/// group or array spill range.
fn resolve_formula_groups(
    formula_groups: &mut BTreeMap<(u32, u32), FormulaGroup>,
    shared_formula_masters: &BTreeMap<u32, (u32, u32)>,
    shared_formula_children: Vec<((u32, u32), u32)>,
    spill_ranges: &BTreeMap<(u32, u32), Rect>,
    worksheet_part_uri: &str,
) -> OmResult<()> {
    for (child, shared_index) in shared_formula_children {
        let reference = cell_reference(child.0, child.1);
        let anchor = shared_formula_masters.get(&shared_index).ok_or_else(|| {
            OmError::parse(format!(
                "{worksheet_part_uri}: shared formula index {shared_index} at {reference} has no master formula"
            ))
        })?;
        let group = formula_groups
            .get_mut(anchor)
            .expect("shared formula master is recorded as a group");
        if !rect_contains(&group.range, child) {
            return Err(OmError::parse(format!(
                "{worksheet_part_uri}: shared formula child {reference} is outside shared formula range {}",
                rect_reference(&group.range)
            )));
        }
        group.members.insert(child);
    }

    let data_table_overlaps = |anchor: (u32, u32), owns: &dyn Fn(&Rect) -> bool| {
        formula_groups.iter().any(|(other_anchor, other)| {
            *other_anchor != anchor && other.kind != FormulaGroupKind::Shared && owns(&other.range)
        })
    };
    for (&anchor, group) in formula_groups.iter() {
        let conflict = match group.kind {
            FormulaGroupKind::Shared => std::iter::once(anchor)
                .chain(group.members.iter().copied())
                .find(|&key| {
                    spill_ranges.values().any(|range| rect_contains(range, key))
                        || data_table_overlaps(anchor, &|range| rect_contains(range, key))
                }),
            FormulaGroupKind::DataTable | FormulaGroupKind::LegacyArray => (spill_ranges
                .values()
                .any(|range| rects_overlap(range, &group.range))
                || data_table_overlaps(anchor, &|range| rects_overlap(range, &group.range)))
            .then_some(anchor),
        };
        if let Some(key) = conflict {
            return Err(OmError::parse(format!(
                "{worksheet_part_uri}: overlapping formula group at {}",
                cell_reference(key.0, key.1)
            )));
        }
    }
    Ok(())
}

#[cfg(test)]
pub(crate) fn parse_worksheet_cells(
    worksheet_xml: &[u8],
    shared_strings: &[CellValue],
    spreadsheet_namespace: &str,
    worksheet_part_uri: &str,
) -> OmResult<ParsedWorksheetCells> {
    parse_worksheet_cells_with_cell_metadata(
        worksheet_xml,
        shared_strings,
        spreadsheet_namespace,
        worksheet_part_uri,
        &BTreeSet::new(),
    )
}

/// Parses worksheet cells, classifying each `t="array"` formula as a dynamic array when its cell
/// `cm` is one of `dynamic_array_cell_metadata` and as a fixed-size legacy array otherwise.
pub(crate) fn parse_worksheet_cells_with_cell_metadata(
    worksheet_xml: &[u8],
    shared_strings: &[CellValue],
    spreadsheet_namespace: &str,
    worksheet_part_uri: &str,
    dynamic_array_cell_metadata: &BTreeSet<u32>,
) -> OmResult<ParsedWorksheetCells> {
    let mut current_cell_is_dynamic_array = false;
    let mut reader = NsReader::from_reader(Cursor::new(worksheet_xml));
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    let mut cells = BTreeMap::new();
    let mut dynamic_array_formulas = BTreeSet::new();
    let mut spill_ranges = BTreeMap::new();
    let mut formula_groups = BTreeMap::new();
    let mut shared_formula_masters = BTreeMap::new();
    let mut shared_formula_children = Vec::new();
    let mut current_formula_group = None::<PendingFormulaGroup>;
    let mut seen_cells = BTreeSet::new();
    let mut current_row = None;
    let mut current_field = None;
    let mut current_inline_item = None::<CurrentInlineStringItem>;
    let mut pending_inline_item = None::<PendingInlineStringItem>;
    let mut current_cell: Option<(
        u32,
        u32,
        Option<String>,
        Option<StyleId>,
        String,
        Option<String>,
        Option<CellValue>,
        Option<Rect>,
    )> = None;

    loop {
        let event_start = reader.buffer_position() as usize;
        if let Some(item) = current_inline_item.as_mut()
            && item.inner_start.is_none()
        {
            item.inner_start = Some(event_start);
        }
        if let Some(pending) = pending_inline_item.take() {
            let raw_item_xml = worksheet_xml[pending.item.item_start..event_start].to_vec();
            let (inner_start, inner_end) = match pending.inner_end {
                Some(inner_end) => (
                    pending.item.inner_start.ok_or_else(|| {
                        OmError::parse(format!(
                            "{worksheet_part_uri}: inline string start tag is incomplete"
                        ))
                    })? - pending.item.item_start,
                    inner_end - pending.item.item_start,
                ),
                None => (raw_item_xml.len(), raw_item_xml.len()),
            };
            let parsed = parse_preserved_text_item(
                raw_item_xml,
                inner_start,
                inner_end,
                pending.item.root_attributes,
                pending.item.namespace_declarations,
                pending.item.preserve_raw_hint,
                RichTextSource::InlineString,
                spreadsheet_namespace,
            )?;
            let cell = current_cell.as_mut().ok_or_else(|| {
                OmError::parse(format!(
                    "{worksheet_part_uri}: inline string is not contained by a worksheet cell"
                ))
            })?;
            cell.6 = Some(parsed);
        }
        match reader.read_resolved_event_into(&mut buffer) {
            Ok((namespace, Event::Start(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"row",
                ) =>
            {
                let mut row_index = None;
                for attr in element.attributes() {
                    let attr = attr.map_err(xml_error)?;
                    let value = attr
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(xml_error)?
                        .into_owned();
                    if unqualified_attribute_is(reader.resolver(), attr.key, b"r") {
                        let parsed = value.parse::<u32>().map_err(|_| {
                            OmError::parse(format!(
                                "{worksheet_part_uri}: invalid worksheet row index: {value}"
                            ))
                        })?;
                        if parsed == 0 || parsed > EXCEL_MAX_ROW_INDEX {
                            return Err(OmError::parse(format!(
                                "{worksheet_part_uri}: invalid worksheet row index: {value}"
                            )));
                        }
                        row_index = Some(parsed);
                    }
                }
                current_row = row_index;
            }
            Ok((namespace, Event::End(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"row",
                ) =>
            {
                current_row = None;
            }
            Ok((namespace, Event::Start(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"c",
                ) =>
            {
                let mut reference = None;
                let mut cell_type = None;
                let mut style_index = None;
                let mut cell_metadata = None;
                for attr in element.attributes() {
                    let attr = attr.map_err(xml_error)?;
                    let value = attr
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(xml_error)?
                        .into_owned();
                    if unqualified_attribute_is(reader.resolver(), attr.key, b"r") {
                        reference = Some(value);
                    } else if unqualified_attribute_is(reader.resolver(), attr.key, b"t") {
                        cell_type = Some(value);
                    } else if unqualified_attribute_is(reader.resolver(), attr.key, b"s") {
                        style_index = Some(value);
                    } else if unqualified_attribute_is(reader.resolver(), attr.key, b"cm") {
                        cell_metadata = Some(value);
                    }
                }
                let reference = reference.ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::Parse,
                        format!("{worksheet_part_uri}: worksheet cell is missing an A1 reference"),
                    )
                })?;
                validate_cell_type(cell_type.as_deref(), worksheet_part_uri, reference.as_str())?;
                let (row, col) =
                    parse_cell_reference(reference.as_str(), current_row).map_err(|error| {
                        OmError::new(
                            error.code,
                            format!("{worksheet_part_uri}: {}", error.message),
                        )
                    })?;
                if let Some(row_index) = current_row
                    && row != row_index
                {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: cell {reference} is contained by row {row_index}"
                    )));
                }
                let style_id = style_index
                    .map(|value| {
                        value.parse::<u64>().map(StyleId).map_err(|_| {
                            OmError::parse(format!(
                                "{worksheet_part_uri}: cell {reference} has invalid style index: {value}"
                            ))
                        })
                    })
                    .transpose()?;
                let cell_metadata = cell_metadata
                    .map(|value| {
                        value.parse::<u32>().map_err(|_| {
                            OmError::parse(format!(
                                "{worksheet_part_uri}: cell {reference} has invalid cell metadata index: {value}"
                            ))
                        })
                    })
                    .transpose()?;
                current_cell_is_dynamic_array =
                    cell_metadata.is_some_and(|index| dynamic_array_cell_metadata.contains(&index));
                if !seen_cells.insert((row, col)) {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: duplicate worksheet cell coordinate: {reference}"
                    )));
                }
                current_formula_group = None;
                current_cell = Some((
                    row,
                    col,
                    cell_type,
                    style_id,
                    String::new(),
                    None,
                    None,
                    None,
                ));
            }
            Ok((namespace, Event::Empty(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"c",
                ) =>
            {
                let mut reference = None;
                let mut cell_type = None;
                let mut style_index = None;
                for attr in element.attributes() {
                    let attr = attr.map_err(xml_error)?;
                    let value = attr
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(xml_error)?
                        .into_owned();
                    if unqualified_attribute_is(reader.resolver(), attr.key, b"r") {
                        reference = Some(value);
                    } else if unqualified_attribute_is(reader.resolver(), attr.key, b"t") {
                        cell_type = Some(value);
                    } else if unqualified_attribute_is(reader.resolver(), attr.key, b"s") {
                        style_index = Some(value);
                    }
                }
                let reference = reference.ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::Parse,
                        format!("{worksheet_part_uri}: worksheet cell is missing an A1 reference"),
                    )
                })?;
                validate_cell_type(cell_type.as_deref(), worksheet_part_uri, reference.as_str())?;
                let (row, col) =
                    parse_cell_reference(reference.as_str(), current_row).map_err(|error| {
                        OmError::new(
                            error.code,
                            format!("{worksheet_part_uri}: {}", error.message),
                        )
                    })?;
                if let Some(row_index) = current_row
                    && row != row_index
                {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: cell {reference} is contained by row {row_index}"
                    )));
                }
                let style_id = style_index
                    .map(|value| {
                        value.parse::<u64>().map(StyleId).map_err(|_| {
                            OmError::parse(format!(
                                "{worksheet_part_uri}: cell {reference} has invalid style index: {value}"
                            ))
                        })
                    })
                    .transpose()?;
                if !seen_cells.insert((row, col)) {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: duplicate worksheet cell coordinate: {reference}"
                    )));
                }
                if style_id.is_some() {
                    cells.insert(
                        (row, col),
                        CellData {
                            value: CellValue::Blank,
                            formula: None,
                            style_id,
                        },
                    );
                }
            }
            Ok((namespace, Event::Start(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"f",
                ) =>
            {
                begin_formula_element(
                    &element,
                    reader.resolver(),
                    reader.decoder(),
                    current_cell
                        .as_mut()
                        .map(|cell| (cell.0, cell.1, &mut cell.7)),
                    current_cell_is_dynamic_array,
                    &mut current_formula_group,
                    worksheet_part_uri,
                )?;
                current_field = Some("formula");
            }
            Ok((namespace, Event::Empty(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"f",
                ) =>
            {
                begin_formula_element(
                    &element,
                    reader.resolver(),
                    reader.decoder(),
                    current_cell
                        .as_mut()
                        .map(|cell| (cell.0, cell.1, &mut cell.7)),
                    current_cell_is_dynamic_array,
                    &mut current_formula_group,
                    worksheet_part_uri,
                )?;
            }
            Ok((namespace, Event::Start(element)))
                if current_inline_item.is_none()
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"v",
                    ) =>
            {
                if let Some(cell) = current_cell.as_mut() {
                    begin_cell_value_element(cell.0, cell.1, &mut cell.5, worksheet_part_uri)?;
                }
                current_field = Some("value");
            }
            Ok((namespace, Event::Empty(element)))
                if current_inline_item.is_none()
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"v",
                    ) =>
            {
                if let Some(cell) = current_cell.as_mut() {
                    begin_cell_value_element(cell.0, cell.1, &mut cell.5, worksheet_part_uri)?;
                }
            }
            Ok((namespace, Event::Start(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"is",
                ) =>
            {
                if current_inline_item.is_some() || pending_inline_item.is_some() {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: inline string items cannot be nested"
                    )));
                }
                if current_cell
                    .as_ref()
                    .is_none_or(|cell| cell.2.as_deref() != Some("inlineStr"))
                {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: inline string item is not owned by an inlineStr cell"
                    )));
                }
                let mut root_attributes = Vec::new();
                let mut preserve_raw_hint = false;
                for attribute in element.attributes() {
                    let attribute = attribute.map_err(xml_error)?;
                    let name = String::from_utf8_lossy(attribute.key.as_ref()).into_owned();
                    let value = attribute
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(xml_error)?
                        .into_owned();
                    if name == "xmlns" || name.starts_with("xmlns:") {
                        preserve_raw_hint = true;
                    } else {
                        root_attributes.push((name, value));
                    }
                }
                let namespace_declarations = reader
                    .resolver()
                    .bindings()
                    .map(|(prefix, namespace)| {
                        let name = match prefix {
                            quick_xml::name::PrefixDeclaration::Default => "xmlns".to_string(),
                            quick_xml::name::PrefixDeclaration::Named(prefix) => {
                                format!("xmlns:{}", String::from_utf8_lossy(prefix))
                            }
                        };
                        (
                            name,
                            String::from_utf8_lossy(namespace.as_ref()).into_owned(),
                        )
                    })
                    .collect();
                current_inline_item = Some(CurrentInlineStringItem {
                    item_start: event_start,
                    inner_start: None,
                    preserve_raw_hint: preserve_raw_hint || !root_attributes.is_empty(),
                    root_attributes,
                    namespace_declarations,
                });
            }
            Ok((namespace, Event::Empty(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"is",
                ) =>
            {
                if current_inline_item.is_some() || pending_inline_item.is_some() {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: inline string items cannot be nested"
                    )));
                }
                if current_cell
                    .as_ref()
                    .is_none_or(|cell| cell.2.as_deref() != Some("inlineStr"))
                {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: inline string item is not owned by an inlineStr cell"
                    )));
                }
                let mut root_attributes = Vec::new();
                let mut preserve_raw_hint = false;
                for attribute in element.attributes() {
                    let attribute = attribute.map_err(xml_error)?;
                    let name = String::from_utf8_lossy(attribute.key.as_ref()).into_owned();
                    let value = attribute
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(xml_error)?
                        .into_owned();
                    if name == "xmlns" || name.starts_with("xmlns:") {
                        preserve_raw_hint = true;
                    } else {
                        root_attributes.push((name, value));
                    }
                }
                let namespace_declarations = reader
                    .resolver()
                    .bindings()
                    .map(|(prefix, namespace)| {
                        let name = match prefix {
                            quick_xml::name::PrefixDeclaration::Default => "xmlns".to_string(),
                            quick_xml::name::PrefixDeclaration::Named(prefix) => {
                                format!("xmlns:{}", String::from_utf8_lossy(prefix))
                            }
                        };
                        (
                            name,
                            String::from_utf8_lossy(namespace.as_ref()).into_owned(),
                        )
                    })
                    .collect();
                pending_inline_item = Some(PendingInlineStringItem {
                    item: CurrentInlineStringItem {
                        item_start: event_start,
                        inner_start: None,
                        preserve_raw_hint: preserve_raw_hint || !root_attributes.is_empty(),
                        root_attributes,
                        namespace_declarations,
                    },
                    inner_end: None,
                });
            }
            Ok((namespace, Event::End(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"is",
                ) =>
            {
                let item = current_inline_item.take().ok_or_else(|| {
                    OmError::parse(format!(
                        "{worksheet_part_uri}: inline string end tag has no start tag"
                    ))
                })?;
                pending_inline_item = Some(PendingInlineStringItem {
                    item,
                    inner_end: Some(event_start),
                });
            }
            Ok((namespace, Event::End(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"f",
                ) || resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"v",
                ) =>
            {
                current_field = None;
            }
            Ok((_, Event::Text(text))) => {
                if let Some(field) = current_field {
                    if let Some(cell) = current_cell.as_mut() {
                        match field {
                            "formula" => cell.4.push_str(&text.xml_content().map_err(xml_error)?),
                            "value" => cell
                                .5
                                .get_or_insert_with(String::new)
                                .push_str(&text.xml_content().map_err(xml_error)?),
                            _ => {}
                        }
                    }
                }
            }
            Ok((_, Event::GeneralRef(reference))) => {
                if let Some(field) = current_field
                    && let Some(cell) = current_cell.as_mut()
                {
                    let value = decode_general_reference(&reference, worksheet_part_uri)?;
                    match field {
                        "formula" => cell.4.push_str(&value),
                        "value" => cell.5.get_or_insert_with(String::new).push_str(&value),
                        _ => {}
                    }
                }
            }
            Ok((_, Event::CData(text))) => {
                if let Some(field) = current_field {
                    if let Some(cell) = current_cell.as_mut() {
                        match field {
                            "formula" => cell.4.push_str(&text.xml_content().map_err(xml_error)?),
                            "value" => cell
                                .5
                                .get_or_insert_with(String::new)
                                .push_str(&text.xml_content().map_err(xml_error)?),
                            _ => {}
                        }
                    }
                }
            }
            Ok((namespace, Event::End(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"c",
                ) =>
            {
                if let Some((row, col, cell_type, style_id, formula, value, inline, spill_range)) =
                    current_cell.take()
                {
                    let cell_value = resolve_cell_value(
                        cell_type.as_deref(),
                        value,
                        inline,
                        shared_strings,
                        worksheet_part_uri,
                        row,
                        col,
                    )?;
                    if let Some(pending_group) = current_formula_group.take() {
                        record_formula_group(
                            (row, col),
                            pending_group,
                            !formula.is_empty(),
                            &mut formula_groups,
                            &mut shared_formula_masters,
                            &mut shared_formula_children,
                            worksheet_part_uri,
                        )?;
                    }
                    if !matches!(cell_value, CellValue::Blank)
                        || !formula.is_empty()
                        || style_id.is_some()
                    {
                        cells.insert(
                            (row, col),
                            CellData {
                                value: cell_value,
                                formula: if formula.is_empty() {
                                    None
                                } else {
                                    Some(FormulaSource {
                                        text: file_formula_to_model(&formula),
                                        is_r1c1: false,
                                    })
                                },
                                style_id,
                            },
                        );
                    }
                    if let Some(spill_range) = spill_range {
                        let anchor = (row, col);
                        if spill_ranges.values().any(|existing: &Rect| {
                            existing.row_first <= spill_range.row_last
                                && spill_range.row_first <= existing.row_last
                                && existing.col_first <= spill_range.col_last
                                && spill_range.col_first <= existing.col_last
                        }) {
                            return Err(OmError::new(
                                OmErrorCode::Parse,
                                format!(
                                    "overlapping array formula spill range at {}",
                                    cell_reference(row, col),
                                ),
                            ));
                        }
                        dynamic_array_formulas.insert(anchor);
                        spill_ranges.insert(anchor, spill_range);
                    }
                }
            }
            Ok((_, Event::Eof)) => break,
            Ok(_) => {}
            Err(error) => return Err(xml_error(error)),
        }
        buffer.clear();
    }

    resolve_formula_groups(
        &mut formula_groups,
        &shared_formula_masters,
        shared_formula_children,
        &spill_ranges,
        worksheet_part_uri,
    )?;

    let mut spill_owners = BTreeMap::new();
    for &cell in cells.keys() {
        for (&anchor, spill_range) in &spill_ranges {
            if cell != anchor
                && cell.0 >= spill_range.row_first
                && cell.0 <= spill_range.row_last
                && cell.1 >= spill_range.col_first
                && cell.1 <= spill_range.col_last
            {
                spill_owners.insert(cell, anchor);
                break;
            }
        }
    }

    let parse_merged_range =
        |element: &BytesStart<'_>, decoder: quick_xml::encoding::Decoder| -> OmResult<Rect> {
            let mut reference = None;
            for attr in element.attributes() {
                let attr = attr.map_err(xml_error)?;
                if attr.key.as_ref() == b"ref" {
                    reference = Some(
                        attr.decode_and_unescape_value(decoder)
                            .map_err(xml_error)?
                            .into_owned(),
                    );
                }
            }
            let reference = reference.ok_or_else(|| {
                OmError::parse(format!(
                    "{worksheet_part_uri}: worksheet mergeCell is missing an A1 range reference"
                ))
            })?;
            parse_bounded_a1_rect(&reference, worksheet_part_uri, "merged-cell")
        };
    let parse_sqref_ranges = |sqref: &str, owner: &str| -> OmResult<Vec<Rect>> {
        let ranges = sqref
            .split_ascii_whitespace()
            .map(|reference| {
                parse_bounded_a1_rect(reference, worksheet_part_uri, "data-validation")
            })
            .collect::<OmResult<Vec<_>>>()?;
        if ranges.is_empty() {
            return Err(OmError::parse(format!(
                "{worksheet_part_uri}: {owner} has an empty sqref range list"
            )));
        }
        Ok(ranges)
    };
    let parse_data_validation_ranges =
        |element: &BytesStart<'_>, decoder: quick_xml::encoding::Decoder| -> OmResult<Vec<Rect>> {
            let mut sqref = None;
            for attr in element.attributes() {
                let attr = attr.map_err(xml_error)?;
                if attr.key.as_ref() == b"sqref" {
                    sqref = Some(
                        attr.decode_and_unescape_value(decoder)
                            .map_err(xml_error)?
                            .into_owned(),
                    );
                }
            }
            let sqref = sqref.ok_or_else(|| {
                OmError::parse(format!(
                    "{worksheet_part_uri}: worksheet dataValidation is missing an sqref range list"
                ))
            })?;
            parse_sqref_ranges(&sqref, "worksheet dataValidation")
        };
    let office_document_relationships_namespace =
        if spreadsheet_namespace == STRICT_SPREADSHEETML_NAMESPACE {
            STRICT_OFFICE_DOCUMENT_RELATIONSHIPS_NAMESPACE
        } else {
            TRANSITIONAL_OFFICE_DOCUMENT_RELATIONSHIPS_NAMESPACE
        };
    let parse_table_relationship_id = |element: &BytesStart<'_>,
                                       resolver: &NamespaceResolver,
                                       decoder: quick_xml::encoding::Decoder|
     -> OmResult<String> {
        let mut relationship_id = None;
        for attr in element.attributes() {
            let attr = attr.map_err(xml_error)?;
            if namespaced_attribute_is(
                resolver,
                attr.key,
                office_document_relationships_namespace.as_bytes(),
                b"id",
            ) {
                if relationship_id.is_some() {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: worksheet tablePart has duplicate relationship IDs"
                    )));
                }
                relationship_id = Some(
                    attr.decode_and_unescape_value(decoder)
                        .map_err(xml_error)?
                        .into_owned(),
                );
            }
        }
        let relationship_id = relationship_id.ok_or_else(|| {
            OmError::parse(format!(
                "{worksheet_part_uri}: worksheet tablePart is missing a relationship ID"
            ))
        })?;
        if relationship_id.trim().is_empty() {
            return Err(OmError::parse(format!(
                "{worksheet_part_uri}: worksheet tablePart relationship ID cannot be empty"
            )));
        }
        Ok(relationship_id)
    };
    let parse_row_metadata = |element: &BytesStart<'_>,
                              resolver: &NamespaceResolver,
                              decoder: quick_xml::encoding::Decoder|
     -> OmResult<(u32, bool, Option<StyleId>, RowLayout)> {
        let mut row_index = None;
        let mut has_metadata = false;
        let mut style = None;
        let mut layout = RowLayout::default();
        let mut has_custom_format = false;
        for attr in element.attributes() {
            let attr = attr.map_err(xml_error)?;
            if unqualified_attribute_is(resolver, attr.key, b"r") {
                if row_index.is_some() {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: worksheet row has duplicate r attributes"
                    )));
                }
                let value = attr
                    .decode_and_unescape_value(decoder)
                    .map_err(xml_error)?
                    .into_owned();
                let parsed = value.parse::<u32>().map_err(|_| {
                    OmError::parse(format!(
                        "{worksheet_part_uri}: invalid worksheet row index: {value}"
                    ))
                })?;
                if parsed == 0 || parsed > EXCEL_MAX_ROW_INDEX {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: worksheet row index exceeds Excel grid: {value}"
                    )));
                }
                row_index = Some(parsed);
            } else {
                has_metadata = true;
                if unqualified_attribute_is(resolver, attr.key, b"s") {
                    style = style_attribute(&attr.value);
                } else if unqualified_attribute_is(resolver, attr.key, b"customFormat") {
                    has_custom_format = is_true(&attr.value);
                } else if unqualified_attribute_is(resolver, attr.key, b"ht") {
                    layout.height = number_attribute(&attr.value);
                } else if unqualified_attribute_is(resolver, attr.key, b"customHeight") {
                    layout.custom_height = is_true(&attr.value);
                } else if unqualified_attribute_is(resolver, attr.key, b"hidden") {
                    layout.hidden = is_true(&attr.value);
                }
            }
        }
        let row_index = row_index.ok_or_else(|| {
            OmError::parse(format!(
                "{worksheet_part_uri}: worksheet row is missing an r attribute"
            ))
        })?;
        Ok((
            row_index,
            has_metadata,
            style.filter(|_| has_custom_format),
            layout,
        ))
    };
    let parse_column_metadata_range = |element: &BytesStart<'_>,
                                       resolver: &NamespaceResolver,
                                       decoder: quick_xml::encoding::Decoder|
     -> OmResult<(Rect, Option<StyleId>, ColumnLayout)> {
        let mut first = None;
        let mut last = None;
        let mut style = None;
        let mut layout = ColumnLayout::default();
        for attr in element.attributes() {
            let attr = attr.map_err(xml_error)?;
            let target = if unqualified_attribute_is(resolver, attr.key, b"min") {
                &mut first
            } else if unqualified_attribute_is(resolver, attr.key, b"max") {
                &mut last
            } else {
                if unqualified_attribute_is(resolver, attr.key, b"style") {
                    style = style_attribute(&attr.value);
                } else if unqualified_attribute_is(resolver, attr.key, b"width") {
                    layout.width = number_attribute(&attr.value);
                } else if unqualified_attribute_is(resolver, attr.key, b"customWidth") {
                    layout.custom_width = is_true(&attr.value);
                } else if unqualified_attribute_is(resolver, attr.key, b"hidden") {
                    layout.hidden = is_true(&attr.value);
                }
                continue;
            };
            if target.is_some() {
                return Err(OmError::parse(format!(
                    "{worksheet_part_uri}: worksheet column metadata has a duplicate range attribute"
                )));
            }
            let value = attr
                .decode_and_unescape_value(decoder)
                .map_err(xml_error)?
                .into_owned();
            *target = Some(value.parse::<u32>().map_err(|_| {
                OmError::parse(format!(
                    "{worksheet_part_uri}: invalid worksheet column metadata range: {value}"
                ))
            })?);
        }
        let first = first.ok_or_else(|| {
            OmError::parse(format!(
                "{worksheet_part_uri}: worksheet column metadata is missing min"
            ))
        })?;
        let last = last.ok_or_else(|| {
            OmError::parse(format!(
                "{worksheet_part_uri}: worksheet column metadata is missing max"
            ))
        })?;
        if first == 0 || first > last || last > EXCEL_MAX_COLUMN_INDEX {
            return Err(OmError::parse(format!(
                "{worksheet_part_uri}: invalid worksheet column metadata range: {first}:{last}"
            )));
        }
        let range = Rect {
            row_first: 1,
            row_last: EXCEL_MAX_ROW_INDEX,
            col_first: first,
            col_last: last,
        };
        Ok((range, style, layout))
    };
    let mut metadata_reader = NsReader::from_reader(Cursor::new(worksheet_xml));
    metadata_reader.config_mut().trim_text(false);
    let mut metadata_buffer = Vec::new();
    let mut element_depth = 0usize;
    let mut sheet_data_depth = None;
    let mut row_depth = None;
    let mut current_row_metadata = None::<(u32, bool)>;
    let mut cols_depth = None;
    let mut merge_cells_depth = None;
    let mut table_parts_depth = None;
    let mut data_validations_depth = None;
    let mut data_validation_depth = None;
    let mut data_validation_formula_depth = None;
    let mut current_data_validation_formula = None;
    let mut worksheet_ext_lst_depth = None;
    let mut worksheet_ext_depth = None;
    let mut x14_data_validations_depth = None;
    let mut x14_data_validation_depth = None;
    let mut x14_formula_wrapper_depth = None;
    let mut x14_formula_value_depth = None;
    let mut x14_sqref_depth = None;
    let mut current_x14_formula = None;
    let mut current_x14_sqref = None;
    let mut x14_data_validations_has_owner = false;
    let mut x14_formula_has_value = false;
    let mut x14_data_validation_has_sqref = false;
    let mut merged_ranges = Vec::new();
    let mut data_validation_ranges = Vec::new();
    let mut data_validation_formulas = Vec::new();
    let mut table_relationship_ids = Vec::new();
    let mut seen_table_relationship_ids = BTreeSet::new();
    let mut seen_row_indices = BTreeSet::new();
    let mut row_metadata_ranges = Vec::new();
    let mut column_metadata_ranges = Vec::new();
    let mut row_styles = BTreeMap::new();
    let mut column_styles = Vec::new();
    let mut row_layouts = BTreeMap::new();
    let mut column_layouts = Vec::new();
    let mut sheet_format = SheetFormat::default();
    let mut conditional_format_depth = None;
    let mut conditional_format_text_depth = None;
    let mut current_conditional_format: Option<ConditionalFormatOwner> = None;
    let mut current_conditional_format_text = String::new();
    let mut conditional_formats = Vec::new();
    loop {
        match metadata_reader.read_resolved_event_into(&mut metadata_buffer) {
            Ok((namespace, Event::Start(element))) => {
                let is_standard_conditional_format = resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"conditionalFormatting",
                );
                let is_conditional_format = is_standard_conditional_format
                    || resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_2010_SPREADSHEET_NAMESPACE,
                        b"conditionalFormatting",
                    );
                let is_conditional_format_sqref = resolved_element_is(
                    &namespace,
                    element.local_name(),
                    EXCEL_MAIN_NAMESPACE,
                    b"sqref",
                );
                let is_conditional_format_text = is_conditional_format_sqref
                    || resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"formula",
                    )
                    || resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_MAIN_NAMESPACE,
                        b"f",
                    );
                let is_merge_cells = resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"mergeCells",
                );
                let is_data_validations = resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"dataValidations",
                );
                let is_table_parts = resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"tableParts",
                );
                let is_ext_lst = resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"extLst",
                );
                let is_sheet_data = resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"sheetData",
                );
                let is_cols = resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"cols",
                );
                if element_depth == 1 && element.local_name().as_ref() == b"sheetFormatPr" {
                    sheet_format = parse_sheet_format(&element)?;
                }
                if element_depth == 1 && is_sheet_data {
                    sheet_data_depth = Some(element_depth + 1);
                } else if element_depth == 1 && is_cols {
                    cols_depth = Some(element_depth + 1);
                } else if sheet_data_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"row",
                    )
                {
                    let (row_index, has_metadata, style, layout) = parse_row_metadata(
                        &element,
                        metadata_reader.resolver(),
                        metadata_reader.decoder(),
                    )?;
                    row_styles.extend(style.map(|style| (row_index, style)));
                    if layout != RowLayout::default() || sheet_format.rows_hidden {
                        row_layouts.insert(row_index, layout);
                    }
                    if !seen_row_indices.insert(row_index) {
                        return Err(OmError::parse(format!(
                            "{worksheet_part_uri}: duplicate worksheet row index: {row_index}"
                        )));
                    }
                    row_depth = Some(element_depth + 1);
                    current_row_metadata = Some((row_index, has_metadata));
                } else if row_depth == Some(element_depth) {
                    if !resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"c",
                    ) && let Some((_, has_metadata)) = current_row_metadata.as_mut()
                    {
                        *has_metadata = true;
                    }
                } else if cols_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"col",
                    )
                {
                    let (range, style, layout) = parse_column_metadata_range(
                        &element,
                        metadata_reader.resolver(),
                        metadata_reader.decoder(),
                    )?;
                    column_metadata_ranges.push(range);
                    column_styles.extend(style.map(|style| (range, style)));
                    if layout != ColumnLayout::default() {
                        column_layouts.push((range, layout));
                    }
                } else if element_depth == 1 && is_merge_cells {
                    merge_cells_depth = Some(element_depth + 1);
                } else if element_depth == 1 && is_data_validations {
                    data_validations_depth = Some(element_depth + 1);
                } else if element_depth == 1 && is_table_parts {
                    table_parts_depth = Some(element_depth + 1);
                } else if element_depth == 1 && is_ext_lst {
                    worksheet_ext_lst_depth = Some(element_depth + 1);
                } else if worksheet_ext_lst_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"ext",
                    )
                {
                    worksheet_ext_depth = Some(element_depth + 1);
                } else if worksheet_ext_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_2010_SPREADSHEET_NAMESPACE,
                        b"dataValidations",
                    )
                {
                    x14_data_validations_depth = Some(element_depth + 1);
                    x14_data_validations_has_owner = false;
                } else if x14_data_validations_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_2010_SPREADSHEET_NAMESPACE,
                        b"dataValidation",
                    )
                {
                    x14_data_validation_depth = Some(element_depth + 1);
                    x14_data_validations_has_owner = true;
                    x14_data_validation_has_sqref = false;
                } else if x14_data_validation_depth == Some(element_depth)
                    && (resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_2010_SPREADSHEET_NAMESPACE,
                        b"formula1",
                    ) || resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_2010_SPREADSHEET_NAMESPACE,
                        b"formula2",
                    ))
                {
                    x14_formula_wrapper_depth = Some(element_depth + 1);
                    x14_formula_has_value = false;
                } else if x14_formula_wrapper_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_MAIN_NAMESPACE,
                        b"f",
                    )
                {
                    if x14_formula_has_value {
                        return Err(OmError::parse(format!(
                            "{worksheet_part_uri}: worksheet x14:dataValidation formula has duplicate xm:f values"
                        )));
                    }
                    x14_formula_value_depth = Some(element_depth + 1);
                    current_x14_formula = Some(String::new());
                } else if x14_data_validation_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_MAIN_NAMESPACE,
                        b"sqref",
                    )
                {
                    if x14_data_validation_has_sqref {
                        return Err(OmError::parse(format!(
                            "{worksheet_part_uri}: worksheet x14:dataValidation has duplicate xm:sqref values"
                        )));
                    }
                    x14_sqref_depth = Some(element_depth + 1);
                    current_x14_sqref = Some(String::new());
                } else if x14_formula_value_depth == Some(element_depth)
                    || x14_sqref_depth == Some(element_depth)
                {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: worksheet x14:dataValidation value contains nested XML"
                    )));
                } else if x14_formula_wrapper_depth == Some(element_depth) {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: worksheet x14:dataValidation formula contains a non-xm:f child"
                    )));
                } else if table_parts_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"tablePart",
                    )
                {
                    let relationship_id = parse_table_relationship_id(
                        &element,
                        metadata_reader.resolver(),
                        metadata_reader.decoder(),
                    )?;
                    if !seen_table_relationship_ids.insert(relationship_id.clone()) {
                        return Err(OmError::parse(format!(
                            "{worksheet_part_uri}: duplicate worksheet tablePart relationship ID: {relationship_id}"
                        )));
                    }
                    table_relationship_ids.push(relationship_id);
                } else if merge_cells_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"mergeCell",
                    )
                {
                    merged_ranges.push(parse_merged_range(&element, metadata_reader.decoder())?);
                } else if data_validations_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"dataValidation",
                    )
                {
                    data_validation_ranges.extend(parse_data_validation_ranges(
                        &element,
                        metadata_reader.decoder(),
                    )?);
                    data_validation_depth = Some(element_depth + 1);
                } else if data_validation_depth == Some(element_depth)
                    && (resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"formula1",
                    ) || resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"formula2",
                    ))
                {
                    data_validation_formula_depth = Some(element_depth + 1);
                    current_data_validation_formula = Some(String::new());
                } else if data_validation_formula_depth == Some(element_depth) {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: worksheet dataValidation formula contains nested XML"
                    )));
                }
                // Conditional formats, standard or x14, keep their ranges and rule formulas.
                if conditional_format_depth.is_none() && is_conditional_format {
                    let mut ranges = Vec::new();
                    for attr in element.attributes() {
                        let attr = attr.map_err(xml_error)?;
                        if attr.key.as_ref() == b"sqref" {
                            let sqref = attr
                                .decode_and_unescape_value(metadata_reader.decoder())
                                .map_err(xml_error)?;
                            for reference in sqref.split_ascii_whitespace() {
                                ranges.push(parse_bounded_a1_rect(
                                    reference,
                                    worksheet_part_uri,
                                    "conditional-format",
                                )?);
                            }
                        }
                    }
                    current_conditional_format = Some(ConditionalFormatOwner {
                        ranges,
                        formulas: Vec::new(),
                        extension: !is_standard_conditional_format,
                    });
                    conditional_format_depth = Some(element_depth + 1);
                } else if conditional_format_depth.is_some()
                    && conditional_format_text_depth.is_none()
                    && is_conditional_format_text
                {
                    conditional_format_text_depth =
                        Some((element_depth + 1, is_conditional_format_sqref));
                    current_conditional_format_text.clear();
                }
                element_depth += 1;
            }
            Ok((namespace, Event::Empty(element))) => {
                // Threshold values of colour scales, data bars, and icon sets may be formulas.
                let is_conditional_format_threshold = conditional_format_depth.is_some()
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"cfvo",
                    );
                if element_depth == 1 && element.local_name().as_ref() == b"sheetFormatPr" {
                    sheet_format = parse_sheet_format(&element)?;
                }
                if sheet_data_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"row",
                    )
                {
                    let (row_index, has_metadata, style, layout) = parse_row_metadata(
                        &element,
                        metadata_reader.resolver(),
                        metadata_reader.decoder(),
                    )?;
                    row_styles.extend(style.map(|style| (row_index, style)));
                    if layout != RowLayout::default() || sheet_format.rows_hidden {
                        row_layouts.insert(row_index, layout);
                    }
                    if !seen_row_indices.insert(row_index) {
                        return Err(OmError::parse(format!(
                            "{worksheet_part_uri}: duplicate worksheet row index: {row_index}"
                        )));
                    }
                    if has_metadata {
                        row_metadata_ranges.push(Rect {
                            row_first: row_index,
                            row_last: row_index,
                            col_first: 1,
                            col_last: EXCEL_MAX_COLUMN_INDEX,
                        });
                    }
                } else if row_depth == Some(element_depth) {
                    if !resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"c",
                    ) && let Some((_, has_metadata)) = current_row_metadata.as_mut()
                    {
                        *has_metadata = true;
                    }
                } else if cols_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"col",
                    )
                {
                    let (range, style, layout) = parse_column_metadata_range(
                        &element,
                        metadata_reader.resolver(),
                        metadata_reader.decoder(),
                    )?;
                    column_metadata_ranges.push(range);
                    column_styles.extend(style.map(|style| (range, style)));
                    if layout != ColumnLayout::default() {
                        column_layouts.push((range, layout));
                    }
                } else if worksheet_ext_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_2010_SPREADSHEET_NAMESPACE,
                        b"dataValidations",
                    )
                {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: worksheet x14:dataValidations has no dataValidation owners"
                    )));
                } else if x14_data_validations_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_2010_SPREADSHEET_NAMESPACE,
                        b"dataValidation",
                    )
                {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: worksheet x14:dataValidation is missing an xm:sqref range list"
                    )));
                } else if x14_data_validation_depth == Some(element_depth)
                    && (resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_2010_SPREADSHEET_NAMESPACE,
                        b"formula1",
                    ) || resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_2010_SPREADSHEET_NAMESPACE,
                        b"formula2",
                    ))
                {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: worksheet x14:dataValidation formula is missing an xm:f value"
                    )));
                } else if x14_formula_wrapper_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_MAIN_NAMESPACE,
                        b"f",
                    )
                {
                    if x14_formula_has_value {
                        return Err(OmError::parse(format!(
                            "{worksheet_part_uri}: worksheet x14:dataValidation formula has duplicate xm:f values"
                        )));
                    }
                    data_validation_formulas.push(String::new());
                    x14_formula_has_value = true;
                } else if x14_data_validation_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_MAIN_NAMESPACE,
                        b"sqref",
                    )
                {
                    if x14_data_validation_has_sqref {
                        return Err(OmError::parse(format!(
                            "{worksheet_part_uri}: worksheet x14:dataValidation has duplicate xm:sqref values"
                        )));
                    }
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: worksheet x14:dataValidation has an empty sqref range list"
                    )));
                } else if x14_formula_value_depth == Some(element_depth)
                    || x14_sqref_depth == Some(element_depth)
                {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: worksheet x14:dataValidation value contains nested XML"
                    )));
                } else if x14_formula_wrapper_depth == Some(element_depth) {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: worksheet x14:dataValidation formula contains a non-xm:f child"
                    )));
                } else if table_parts_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"tablePart",
                    )
                {
                    let relationship_id = parse_table_relationship_id(
                        &element,
                        metadata_reader.resolver(),
                        metadata_reader.decoder(),
                    )?;
                    if !seen_table_relationship_ids.insert(relationship_id.clone()) {
                        return Err(OmError::parse(format!(
                            "{worksheet_part_uri}: duplicate worksheet tablePart relationship ID: {relationship_id}"
                        )));
                    }
                    table_relationship_ids.push(relationship_id);
                } else if merge_cells_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"mergeCell",
                    )
                {
                    merged_ranges.push(parse_merged_range(&element, metadata_reader.decoder())?);
                } else if data_validations_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"dataValidation",
                    )
                {
                    data_validation_ranges.extend(parse_data_validation_ranges(
                        &element,
                        metadata_reader.decoder(),
                    )?);
                } else if data_validation_depth == Some(element_depth)
                    && (resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"formula1",
                    ) || resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"formula2",
                    ))
                {
                    data_validation_formulas.push(String::new());
                } else if data_validation_formula_depth == Some(element_depth) {
                    return Err(OmError::parse(format!(
                        "{worksheet_part_uri}: worksheet dataValidation formula contains nested XML"
                    )));
                }
                if is_conditional_format_threshold
                    && let Some(format) = current_conditional_format.as_mut()
                {
                    for attr in element.attributes() {
                        let attr = attr.map_err(xml_error)?;
                        if attr.key.as_ref() == b"val" {
                            format.formulas.push(
                                attr.decode_and_unescape_value(metadata_reader.decoder())
                                    .map_err(xml_error)?
                                    .into_owned(),
                            );
                        }
                    }
                }
            }
            Ok((_, Event::Text(text))) => {
                if conditional_format_text_depth.is_some_and(|(depth, _)| depth == element_depth) {
                    current_conditional_format_text
                        .push_str(&text.xml_content().map_err(xml_error)?);
                }
                if x14_formula_value_depth == Some(element_depth)
                    && let Some(formula) = current_x14_formula.as_mut()
                {
                    formula.push_str(&text.xml_content().map_err(xml_error)?);
                } else if x14_sqref_depth == Some(element_depth)
                    && let Some(sqref) = current_x14_sqref.as_mut()
                {
                    sqref.push_str(&text.xml_content().map_err(xml_error)?);
                } else if data_validation_formula_depth == Some(element_depth)
                    && let Some(formula) = current_data_validation_formula.as_mut()
                {
                    formula.push_str(&text.xml_content().map_err(xml_error)?);
                } else if row_depth == Some(element_depth)
                    && let Some((_, has_metadata)) = current_row_metadata.as_mut()
                    && !text.xml_content().map_err(xml_error)?.trim().is_empty()
                {
                    *has_metadata = true;
                }
            }
            Ok((_, Event::CData(text))) => {
                if conditional_format_text_depth.is_some_and(|(depth, _)| depth == element_depth) {
                    current_conditional_format_text
                        .push_str(&text.xml_content().map_err(xml_error)?);
                }
                if x14_formula_value_depth == Some(element_depth)
                    && let Some(formula) = current_x14_formula.as_mut()
                {
                    formula.push_str(&text.xml_content().map_err(xml_error)?);
                } else if x14_sqref_depth == Some(element_depth)
                    && let Some(sqref) = current_x14_sqref.as_mut()
                {
                    sqref.push_str(&text.xml_content().map_err(xml_error)?);
                } else if data_validation_formula_depth == Some(element_depth)
                    && let Some(formula) = current_data_validation_formula.as_mut()
                {
                    formula.push_str(&text.xml_content().map_err(xml_error)?);
                } else if row_depth == Some(element_depth)
                    && let Some((_, has_metadata)) = current_row_metadata.as_mut()
                    && !text.xml_content().map_err(xml_error)?.trim().is_empty()
                {
                    *has_metadata = true;
                }
            }
            Ok((_, Event::GeneralRef(reference))) => {
                let value = decode_general_reference(&reference, worksheet_part_uri)?;
                if conditional_format_text_depth.is_some_and(|(depth, _)| depth == element_depth) {
                    current_conditional_format_text.push_str(&value);
                }
                if x14_formula_value_depth == Some(element_depth)
                    && let Some(formula) = current_x14_formula.as_mut()
                {
                    formula.push_str(&value);
                } else if x14_sqref_depth == Some(element_depth)
                    && let Some(sqref) = current_x14_sqref.as_mut()
                {
                    sqref.push_str(&value);
                } else if data_validation_formula_depth == Some(element_depth)
                    && let Some(formula) = current_data_validation_formula.as_mut()
                {
                    formula.push_str(&value);
                } else if row_depth == Some(element_depth)
                    && let Some((_, has_metadata)) = current_row_metadata.as_mut()
                {
                    *has_metadata = true;
                }
            }
            Ok((namespace, Event::End(element))) => {
                if row_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"row",
                    )
                {
                    let (row_index, has_metadata) =
                        current_row_metadata.take().ok_or_else(|| {
                            OmError::parse(format!(
                                "{worksheet_part_uri}: worksheet row metadata state is incomplete"
                            ))
                        })?;
                    if has_metadata {
                        row_metadata_ranges.push(Rect {
                            row_first: row_index,
                            row_last: row_index,
                            col_first: 1,
                            col_last: EXCEL_MAX_COLUMN_INDEX,
                        });
                    }
                    row_depth = None;
                }
                if sheet_data_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"sheetData",
                    )
                {
                    sheet_data_depth = None;
                }
                if cols_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"cols",
                    )
                {
                    cols_depth = None;
                }
                if x14_formula_value_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_MAIN_NAMESPACE,
                        b"f",
                    )
                {
                    data_validation_formulas.push(current_x14_formula.take().unwrap_or_default());
                    x14_formula_value_depth = None;
                    x14_formula_has_value = true;
                }
                if x14_sqref_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_MAIN_NAMESPACE,
                        b"sqref",
                    )
                {
                    let sqref = current_x14_sqref.take().unwrap_or_default();
                    data_validation_ranges
                        .extend(parse_sqref_ranges(&sqref, "worksheet x14:dataValidation")?);
                    x14_sqref_depth = None;
                    x14_data_validation_has_sqref = true;
                }
                if x14_formula_wrapper_depth == Some(element_depth)
                    && (resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_2010_SPREADSHEET_NAMESPACE,
                        b"formula1",
                    ) || resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_2010_SPREADSHEET_NAMESPACE,
                        b"formula2",
                    ))
                {
                    if !x14_formula_has_value {
                        return Err(OmError::parse(format!(
                            "{worksheet_part_uri}: worksheet x14:dataValidation formula is missing an xm:f value"
                        )));
                    }
                    x14_formula_wrapper_depth = None;
                    x14_formula_has_value = false;
                }
                if x14_data_validation_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_2010_SPREADSHEET_NAMESPACE,
                        b"dataValidation",
                    )
                {
                    if !x14_data_validation_has_sqref {
                        return Err(OmError::parse(format!(
                            "{worksheet_part_uri}: worksheet x14:dataValidation is missing an xm:sqref range list"
                        )));
                    }
                    x14_data_validation_depth = None;
                    x14_data_validation_has_sqref = false;
                }
                if x14_data_validations_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        EXCEL_2010_SPREADSHEET_NAMESPACE,
                        b"dataValidations",
                    )
                {
                    if !x14_data_validations_has_owner {
                        return Err(OmError::parse(format!(
                            "{worksheet_part_uri}: worksheet x14:dataValidations has no dataValidation owners"
                        )));
                    }
                    x14_data_validations_depth = None;
                    x14_data_validations_has_owner = false;
                }
                if worksheet_ext_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"ext",
                    )
                {
                    worksheet_ext_depth = None;
                }
                if worksheet_ext_lst_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"extLst",
                    )
                {
                    worksheet_ext_lst_depth = None;
                }
                if data_validation_formula_depth == Some(element_depth)
                    && (resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"formula1",
                    ) || resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"formula2",
                    ))
                {
                    data_validation_formulas
                        .push(current_data_validation_formula.take().unwrap_or_default());
                    data_validation_formula_depth = None;
                }
                if data_validation_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"dataValidation",
                    )
                {
                    data_validation_depth = None;
                }
                if merge_cells_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"mergeCells",
                    )
                {
                    merge_cells_depth = None;
                }
                if data_validations_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"dataValidations",
                    )
                {
                    data_validations_depth = None;
                }
                if table_parts_depth == Some(element_depth)
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"tableParts",
                    )
                {
                    table_parts_depth = None;
                }
                if let Some((depth, is_sqref)) = conditional_format_text_depth
                    && depth == element_depth
                {
                    let value = std::mem::take(&mut current_conditional_format_text);
                    if let Some(format) = current_conditional_format.as_mut() {
                        if is_sqref {
                            for reference in value.split_ascii_whitespace() {
                                format.ranges.push(parse_bounded_a1_rect(
                                    reference,
                                    worksheet_part_uri,
                                    "conditional-format",
                                )?);
                            }
                        } else {
                            format.formulas.push(value);
                        }
                    }
                    conditional_format_text_depth = None;
                }
                if conditional_format_depth == Some(element_depth) {
                    conditional_formats.extend(current_conditional_format.take());
                    conditional_format_depth = None;
                }
                element_depth = element_depth.saturating_sub(1);
            }
            Ok((_, Event::Eof)) => break,
            Ok(_) => {
                if row_depth == Some(element_depth)
                    && let Some((_, has_metadata)) = current_row_metadata.as_mut()
                {
                    *has_metadata = true;
                }
            }
            Err(error) => return Err(xml_error(error)),
        }
        metadata_buffer.clear();
    }

    // An empty cell that names no style says something after all where its row or column has one:
    // that it has the default format.
    for key in seen_cells {
        let inherited = row_styles.get(&key.0).or_else(|| {
            column_styles
                .iter()
                .find(|(range, _): &&(Rect, StyleId)| {
                    (range.col_first..=range.col_last).contains(&key.1)
                })
                .map(|(_, style)| style)
        });
        let is_spilled = || {
            spill_ranges.values().any(|range| {
                (range.row_first..=range.row_last).contains(&key.0)
                    && (range.col_first..=range.col_last).contains(&key.1)
            })
        };
        if inherited.is_some_and(|style| *style != DEFAULT_STYLE)
            && !cells.contains_key(&key)
            && !is_spilled()
        {
            cells.insert(
                key,
                CellData {
                    value: CellValue::Blank,
                    formula: None,
                    style_id: Some(DEFAULT_STYLE),
                },
            );
        }
    }

    let mut structural_owners = WorksheetStructuralOwners {
        merged_ranges,
        data_validation_ranges,
        data_validation_formulas,
        row_metadata_ranges,
        column_metadata_ranges,
        row_styles,
        column_styles,
        row_layouts,
        column_layouts,
        sheet_format,
        table_relationship_ids,
        conditional_formats,
        ..WorksheetStructuralOwners::default()
    };
    read_worksheet_filters(worksheet_xml, &mut structural_owners);
    Ok(ParsedWorksheetCells {
        cells,
        dynamic_array_formulas,
        spill_ranges,
        spill_owners,
        formula_groups,
        structural_owners,
    })
}

/// The style that a row or column names, unless it is no style number.
fn style_attribute(value: &[u8]) -> Option<StyleId> {
    std::str::from_utf8(value)
        .ok()?
        .trim()
        .parse()
        .ok()
        .map(StyleId)
}

fn number_attribute(value: &[u8]) -> Option<f64> {
    std::str::from_utf8(value)
        .ok()?
        .trim()
        .parse()
        .ok()
        .filter(|value: &f64| value.is_finite())
}

fn is_true(value: &[u8]) -> bool {
    matches!(value, b"1" | b"true")
}

/// The padding a stored column width includes, in characters of the default font.
pub(crate) const COLUMN_PADDING: f64 = 5.0 / 7.0;

/// The width of a column in a sheet that states one for all, padding included.
pub(super) fn default_column_width(format: &SheetFormat) -> Option<f64> {
    format.column_width.or(format
        .base_column_characters
        .map(|characters| characters + COLUMN_PADDING))
}

fn parse_sheet_format(element: &BytesStart<'_>) -> OmResult<SheetFormat> {
    let mut format = SheetFormat::default();
    for attr in element.attributes() {
        let attr = attr.map_err(xml_error)?;
        match attr.key.as_ref() {
            b"baseColWidth" => format.base_column_characters = number_attribute(&attr.value),
            b"defaultColWidth" => format.column_width = number_attribute(&attr.value),
            b"defaultRowHeight" => format.row_height = number_attribute(&attr.value),
            b"customHeight" => format.custom_height = is_true(&attr.value),
            b"zeroHeight" => format.rows_hidden = is_true(&attr.value),
            _ => {}
        }
    }
    Ok(format)
}

#[derive(Debug)]
pub(crate) struct ParsedWorksheetCells {
    pub(crate) cells: BTreeMap<(u32, u32), CellData>,
    pub(crate) dynamic_array_formulas: BTreeSet<(u32, u32)>,
    pub(crate) spill_ranges: BTreeMap<(u32, u32), Rect>,
    pub(crate) spill_owners: BTreeMap<(u32, u32), (u32, u32)>,
    pub(crate) formula_groups: BTreeMap<(u32, u32), FormulaGroup>,
    pub(crate) structural_owners: WorksheetStructuralOwners,
}

#[cfg(test)]
pub(crate) fn rewrite_worksheet_xml(
    worksheet: &WorksheetData,
    support_parts: Option<&WorksheetSupportParts>,
    spreadsheet_namespace: &str,
) -> OmResult<Vec<u8>> {
    rewrite_worksheet_xml_with_cell_metadata(
        worksheet,
        support_parts,
        spreadsheet_namespace,
        &WorkbookCellMetadata::default(),
    )
}

/// Rewrites a worksheet, marking every dynamic-array anchor with the workbook's dynamic-array
/// `cm` index and dropping that index from cells that are no longer dynamic-array anchors.
pub(crate) fn rewrite_worksheet_xml_with_cell_metadata(
    worksheet: &WorksheetData,
    support_parts: Option<&WorksheetSupportParts>,
    spreadsheet_namespace: &str,
    cell_metadata: &WorkbookCellMetadata,
) -> OmResult<Vec<u8>> {
    let dynamic_array_cm = cell_metadata
        .dynamic_array_index()
        .map(|index| index.to_string());
    let is_stale_dynamic_array_cm = |value: &str| {
        value
            .parse::<u32>()
            .is_ok_and(|index| cell_metadata.dynamic_array_indices.contains(&index))
    };
    if worksheet.source_xml.is_empty() {
        return Err(OmError::new(
            OmErrorCode::InvalidState,
            "worksheet source xml is missing",
        ));
    }
    for (&(row, col), cell) in &worksheet.cells {
        if let Some(detail) = cell.value.validation_detail() {
            return Err(OmError::invalid_state(format!(
                "worksheet cell {} {detail}",
                cell_reference(row, col)
            )));
        }
    }

    let mut row_templates = BTreeMap::<u32, Vec<(String, String)>>::new();
    let mut cell_templates = BTreeMap::<(u32, u32), Vec<(String, String)>>::new();
    let mut formula_templates = BTreeMap::<(u32, u32), Vec<(String, String)>>::new();
    let mut row_element_names = BTreeMap::<u32, Vec<u8>>::new();
    let mut cell_element_names = BTreeMap::<(u32, u32), Vec<u8>>::new();
    let mut worksheet_element_name = None::<Vec<u8>>;
    let mut raw_row_fragments = BTreeMap::<u32, Vec<u8>>::new();
    let mut raw_cell_fragments = BTreeMap::<(u32, u32), Vec<u8>>::new();
    let mut row_content_segments = BTreeMap::<u32, Vec<RowContentSegment>>::new();
    let mut cell_content_segments =
        BTreeMap::<(u32, u32), Vec<(CellContentSegment, Vec<u8>)>>::new();
    let mut template_reader = NsReader::from_reader(Cursor::new(worksheet.source_xml.as_slice()));
    template_reader.config_mut().trim_text(false);
    let mut template_buffer = Vec::new();
    let mut current_template_row = None;
    let mut current_template_cell = None;
    let mut current_raw_row = None;
    let mut current_raw_cell = None;
    let mut current_row_content_cursor = None;
    let mut current_row_opaque = None::<(u32, usize, usize)>;
    let mut current_row_segment_cell = None::<(u32, u32)>;
    let mut current_cell_content_cursor = None;
    let mut current_cell_segment = None::<((u32, u32), CellContentSegment, usize, usize)>;
    let collect_attributes =
        |element: &BytesStart<'_>, decoder| -> OmResult<Vec<(String, String)>> {
            let mut attributes = Vec::new();
            for attr in element.attributes() {
                let attr = attr.map_err(xml_error)?;
                let value = attr
                    .decode_and_unescape_value(decoder)
                    .map_err(xml_error)?
                    .into_owned();
                attributes.push((
                    String::from_utf8_lossy(attr.key.as_ref()).into_owned(),
                    value,
                ));
            }
            Ok(attributes)
        };

    loop {
        let start = template_reader.buffer_position() as usize;
        let decoder = template_reader.decoder();
        let event = template_reader
            .read_resolved_event_into(&mut template_buffer)
            .map(|(namespace, event)| {
                let namespace = match namespace {
                    quick_xml::name::ResolveResult::Bound(namespace) => {
                        Some(namespace.as_ref().to_vec())
                    }
                    quick_xml::name::ResolveResult::Unbound
                    | quick_xml::name::ResolveResult::Unknown(_) => None,
                };
                (namespace, event)
            });
        let end = template_reader.buffer_position() as usize;
        let raw_event = &worksheet.source_xml[start..end];

        match event {
            Ok((namespace, Event::Start(element))) => {
                let local_name = element.local_name();
                match if expanded_name_is(
                    namespace.as_deref(),
                    local_name,
                    spreadsheet_namespace.as_bytes(),
                    local_name.as_ref(),
                ) {
                    local_name.as_ref()
                } else {
                    b""
                } {
                    b"worksheet" => {
                        worksheet_element_name = Some(element.name().as_ref().to_vec());
                    }
                    b"row" => {
                        let attributes = collect_attributes(&element, decoder)?;
                        current_template_row = attributes
                            .iter()
                            .find(|(key, _)| key == "r")
                            .and_then(|(_, value)| value.parse::<u32>().ok());
                        if let Some(row_index) = current_template_row {
                            row_element_names.insert(row_index, element.name().as_ref().to_vec());
                            current_raw_row = Some((row_index, raw_event.to_vec()));
                            current_row_content_cursor = Some((row_index, end));
                            row_content_segments.entry(row_index).or_default();
                            row_templates.insert(row_index, attributes);
                        }
                    }
                    b"c" => {
                        let attributes = collect_attributes(&element, decoder)?;
                        let reference = attributes
                            .iter()
                            .find(|(key, _)| key == "r")
                            .map(|(_, value)| value.clone())
                            .ok_or_else(|| {
                                OmError::new(
                                    OmErrorCode::Parse,
                                    "worksheet cell is missing an A1 reference",
                                )
                            })?;
                        let coordinates =
                            parse_cell_reference(reference.as_str(), current_template_row)?;
                        current_template_cell = Some(coordinates);
                        cell_element_names.insert(coordinates, element.name().as_ref().to_vec());
                        current_raw_cell = Some((coordinates, raw_event.to_vec()));
                        current_cell_content_cursor = Some((coordinates, end));
                        cell_content_segments.entry(coordinates).or_default();
                        if let Some((row_index, cursor)) = current_row_content_cursor {
                            if current_row_opaque.is_none() && current_row_segment_cell.is_none() {
                                if cursor < start {
                                    row_content_segments.entry(row_index).or_default().push(
                                        RowContentSegment::Opaque(
                                            worksheet.source_xml[cursor..start].to_vec(),
                                        ),
                                    );
                                }
                                current_row_segment_cell = Some(coordinates);
                            }
                        }
                        if let Some((_, raw_row)) = current_raw_row.as_mut() {
                            raw_row.extend_from_slice(raw_event);
                        }
                        cell_templates.insert(coordinates, attributes);
                    }
                    b"f" => {
                        if let Some(coordinates) = current_template_cell {
                            formula_templates
                                .insert(coordinates, collect_attributes(&element, decoder)?);
                            if current_cell_segment.is_none()
                                && let Some((segment_coordinates, cursor)) =
                                    current_cell_content_cursor
                                && segment_coordinates == coordinates
                            {
                                if cursor < start {
                                    cell_content_segments.entry(coordinates).or_default().push((
                                        CellContentSegment::Opaque,
                                        worksheet.source_xml[cursor..start].to_vec(),
                                    ));
                                }
                                current_cell_segment =
                                    Some((coordinates, CellContentSegment::Formula, start, 1));
                            } else if let Some((_, _, _, depth)) = current_cell_segment.as_mut() {
                                *depth += 1;
                            }
                        } else if let Some((row_index, _, depth)) = current_row_opaque.as_mut() {
                            if Some(*row_index) == current_template_row {
                                *depth += 1;
                            }
                        }
                        if let Some((_, raw_row)) = current_raw_row.as_mut() {
                            raw_row.extend_from_slice(raw_event);
                        }
                        if let Some((_, raw_cell)) = current_raw_cell.as_mut() {
                            raw_cell.extend_from_slice(raw_event);
                        }
                    }
                    b"v" => {
                        if let Some(coordinates) = current_template_cell {
                            if current_cell_segment.is_none()
                                && let Some((segment_coordinates, cursor)) =
                                    current_cell_content_cursor
                                && segment_coordinates == coordinates
                            {
                                if cursor < start {
                                    cell_content_segments.entry(coordinates).or_default().push((
                                        CellContentSegment::Opaque,
                                        worksheet.source_xml[cursor..start].to_vec(),
                                    ));
                                }
                                current_cell_segment =
                                    Some((coordinates, CellContentSegment::Value, start, 1));
                            } else if let Some((_, _, _, depth)) = current_cell_segment.as_mut() {
                                *depth += 1;
                            }
                        }
                        if let Some((_, raw_row)) = current_raw_row.as_mut() {
                            raw_row.extend_from_slice(raw_event);
                        }
                        if let Some((_, raw_cell)) = current_raw_cell.as_mut() {
                            raw_cell.extend_from_slice(raw_event);
                        }
                    }
                    b"is" => {
                        if let Some(coordinates) = current_template_cell {
                            if current_cell_segment.is_none()
                                && let Some((segment_coordinates, cursor)) =
                                    current_cell_content_cursor
                                && segment_coordinates == coordinates
                            {
                                if cursor < start {
                                    cell_content_segments.entry(coordinates).or_default().push((
                                        CellContentSegment::Opaque,
                                        worksheet.source_xml[cursor..start].to_vec(),
                                    ));
                                }
                                current_cell_segment =
                                    Some((coordinates, CellContentSegment::InlineString, start, 1));
                            } else if let Some((_, _, _, depth)) = current_cell_segment.as_mut() {
                                *depth += 1;
                            }
                        }
                        if let Some((_, raw_row)) = current_raw_row.as_mut() {
                            raw_row.extend_from_slice(raw_event);
                        }
                        if let Some((_, raw_cell)) = current_raw_cell.as_mut() {
                            raw_cell.extend_from_slice(raw_event);
                        }
                    }
                    _ => {
                        if let Some((coordinates, _, _, depth)) = current_cell_segment.as_mut() {
                            if Some(*coordinates) == current_template_cell {
                                *depth += 1;
                            }
                        } else if let Some(coordinates) = current_template_cell {
                            if let Some((segment_coordinates, cursor)) = current_cell_content_cursor
                                && segment_coordinates == coordinates
                            {
                                current_cell_segment =
                                    Some((coordinates, CellContentSegment::Opaque, cursor, 1));
                            }
                        } else if let Some(row_index) = current_template_row {
                            if let Some((opaque_row_index, _, depth)) = current_row_opaque.as_mut()
                            {
                                if *opaque_row_index == row_index {
                                    *depth += 1;
                                }
                            } else if let Some((cursor_row_index, cursor)) =
                                current_row_content_cursor
                                && cursor_row_index == row_index
                            {
                                current_row_opaque = Some((row_index, cursor, 1));
                            }
                        }
                        if let Some((_, raw_row)) = current_raw_row.as_mut() {
                            raw_row.extend_from_slice(raw_event);
                        }
                        if let Some((_, raw_cell)) = current_raw_cell.as_mut() {
                            raw_cell.extend_from_slice(raw_event);
                        }
                    }
                }
            }
            Ok((namespace, Event::Empty(element))) => {
                let local_name = element.local_name();
                match if expanded_name_is(
                    namespace.as_deref(),
                    local_name,
                    spreadsheet_namespace.as_bytes(),
                    local_name.as_ref(),
                ) {
                    local_name.as_ref()
                } else {
                    b""
                } {
                    b"row" => {
                        let attributes = collect_attributes(&element, decoder)?;
                        if let Some(row_index) = attributes
                            .iter()
                            .find(|(key, _)| key == "r")
                            .and_then(|(_, value)| value.parse::<u32>().ok())
                        {
                            row_element_names.insert(row_index, element.name().as_ref().to_vec());
                            raw_row_fragments.insert(row_index, raw_event.to_vec());
                            row_content_segments.entry(row_index).or_default();
                            row_templates.insert(row_index, attributes);
                        }
                    }
                    b"c" => {
                        let attributes = collect_attributes(&element, decoder)?;
                        let reference = attributes
                            .iter()
                            .find(|(key, _)| key == "r")
                            .map(|(_, value)| value.clone())
                            .ok_or_else(|| {
                                OmError::new(
                                    OmErrorCode::Parse,
                                    "worksheet cell is missing an A1 reference",
                                )
                            })?;
                        let coordinates =
                            parse_cell_reference(reference.as_str(), current_template_row)?;
                        cell_element_names.insert(coordinates, element.name().as_ref().to_vec());
                        if let Some((_, raw_row)) = current_raw_row.as_mut() {
                            raw_row.extend_from_slice(raw_event);
                        }
                        if let Some((row_index, cursor)) = current_row_content_cursor
                            && current_row_opaque.is_none()
                            && current_row_segment_cell.is_none()
                        {
                            if cursor < start {
                                row_content_segments.entry(row_index).or_default().push(
                                    RowContentSegment::Opaque(
                                        worksheet.source_xml[cursor..start].to_vec(),
                                    ),
                                );
                            }
                            row_content_segments
                                .entry(row_index)
                                .or_default()
                                .push(RowContentSegment::Cell(coordinates));
                            current_row_content_cursor = Some((row_index, end));
                        }
                        cell_templates.insert(coordinates, attributes);
                        raw_cell_fragments.insert(coordinates, raw_event.to_vec());
                        cell_content_segments.entry(coordinates).or_default();
                        current_template_cell = None;
                    }
                    b"f" => {
                        if let Some(coordinates) = current_template_cell {
                            if current_cell_segment.is_none() {
                                formula_templates
                                    .insert(coordinates, collect_attributes(&element, decoder)?);
                                if let Some((segment_coordinates, cursor)) =
                                    current_cell_content_cursor
                                    && segment_coordinates == coordinates
                                {
                                    if cursor < start {
                                        cell_content_segments.entry(coordinates).or_default().push(
                                            (
                                                CellContentSegment::Opaque,
                                                worksheet.source_xml[cursor..start].to_vec(),
                                            ),
                                        );
                                    }
                                    cell_content_segments
                                        .entry(coordinates)
                                        .or_default()
                                        .push((CellContentSegment::Formula, raw_event.to_vec()));
                                    current_cell_content_cursor = Some((coordinates, end));
                                }
                            }
                        }
                        if let Some((_, raw_row)) = current_raw_row.as_mut() {
                            raw_row.extend_from_slice(raw_event);
                        }
                        if let Some((_, raw_cell)) = current_raw_cell.as_mut() {
                            raw_cell.extend_from_slice(raw_event);
                        }
                    }
                    b"v" => {
                        if current_cell_segment.is_none()
                            && let Some(coordinates) = current_template_cell
                            && let Some((segment_coordinates, cursor)) = current_cell_content_cursor
                            && segment_coordinates == coordinates
                        {
                            if cursor < start {
                                cell_content_segments.entry(coordinates).or_default().push((
                                    CellContentSegment::Opaque,
                                    worksheet.source_xml[cursor..start].to_vec(),
                                ));
                            }
                            cell_content_segments
                                .entry(coordinates)
                                .or_default()
                                .push((CellContentSegment::Value, raw_event.to_vec()));
                            current_cell_content_cursor = Some((coordinates, end));
                        }
                        if let Some((_, raw_row)) = current_raw_row.as_mut() {
                            raw_row.extend_from_slice(raw_event);
                        }
                        if let Some((_, raw_cell)) = current_raw_cell.as_mut() {
                            raw_cell.extend_from_slice(raw_event);
                        }
                    }
                    b"is" => {
                        if current_cell_segment.is_none()
                            && let Some(coordinates) = current_template_cell
                            && let Some((segment_coordinates, cursor)) = current_cell_content_cursor
                            && segment_coordinates == coordinates
                        {
                            if cursor < start {
                                cell_content_segments.entry(coordinates).or_default().push((
                                    CellContentSegment::Opaque,
                                    worksheet.source_xml[cursor..start].to_vec(),
                                ));
                            }
                            cell_content_segments
                                .entry(coordinates)
                                .or_default()
                                .push((CellContentSegment::InlineString, raw_event.to_vec()));
                            current_cell_content_cursor = Some((coordinates, end));
                        }
                        if let Some((_, raw_row)) = current_raw_row.as_mut() {
                            raw_row.extend_from_slice(raw_event);
                        }
                        if let Some((_, raw_cell)) = current_raw_cell.as_mut() {
                            raw_cell.extend_from_slice(raw_event);
                        }
                    }
                    _ => {
                        if current_cell_segment.is_none()
                            && let Some((coordinates, cursor)) = current_cell_content_cursor
                            && Some(coordinates) == current_template_cell
                        {
                            cell_content_segments.entry(coordinates).or_default().push((
                                CellContentSegment::Opaque,
                                worksheet.source_xml[cursor..end].to_vec(),
                            ));
                            current_cell_content_cursor = Some((coordinates, end));
                        } else if current_template_cell.is_none()
                            && current_row_opaque.is_none()
                            && let Some((row_index, cursor)) = current_row_content_cursor
                            && Some(row_index) == current_template_row
                        {
                            row_content_segments.entry(row_index).or_default().push(
                                RowContentSegment::Opaque(
                                    worksheet.source_xml[cursor..end].to_vec(),
                                ),
                            );
                            current_row_content_cursor = Some((row_index, end));
                        }
                        if let Some((_, raw_row)) = current_raw_row.as_mut() {
                            raw_row.extend_from_slice(raw_event);
                        }
                        if let Some((_, raw_cell)) = current_raw_cell.as_mut() {
                            raw_cell.extend_from_slice(raw_event);
                        }
                    }
                }
            }
            Ok((namespace, Event::End(element))) => {
                let local_name = element.local_name();
                match if expanded_name_is(
                    namespace.as_deref(),
                    local_name,
                    spreadsheet_namespace.as_bytes(),
                    local_name.as_ref(),
                ) {
                    local_name.as_ref()
                } else {
                    b""
                } {
                    b"row" => {
                        if let Some((row_index, cursor)) = current_row_content_cursor
                            && cursor < start
                        {
                            row_content_segments.entry(row_index).or_default().push(
                                RowContentSegment::Opaque(
                                    worksheet.source_xml[cursor..start].to_vec(),
                                ),
                            );
                        }
                        if let Some((row_index, mut raw_row)) = current_raw_row.take() {
                            raw_row.extend_from_slice(raw_event);
                            raw_row_fragments.insert(row_index, raw_row);
                        }
                        current_row_content_cursor = None;
                        current_row_opaque = None;
                        current_row_segment_cell = None;
                        current_template_row = None;
                    }
                    b"c" => {
                        if let Some((coordinates, cursor)) = current_cell_content_cursor
                            && cursor < start
                        {
                            cell_content_segments.entry(coordinates).or_default().push((
                                CellContentSegment::Opaque,
                                worksheet.source_xml[cursor..start].to_vec(),
                            ));
                        }
                        if let Some((_, raw_row)) = current_raw_row.as_mut() {
                            raw_row.extend_from_slice(raw_event);
                        }
                        if let Some((coordinates, mut raw_cell)) = current_raw_cell.take() {
                            raw_cell.extend_from_slice(raw_event);
                            raw_cell_fragments.insert(coordinates, raw_cell);
                        }
                        if let Some(coordinates) = current_row_segment_cell.take()
                            && let Some((row_index, _)) = current_row_content_cursor
                        {
                            row_content_segments
                                .entry(row_index)
                                .or_default()
                                .push(RowContentSegment::Cell(coordinates));
                            current_row_content_cursor = Some((row_index, end));
                        }
                        current_cell_content_cursor = None;
                        current_cell_segment = None;
                        current_template_cell = None;
                    }
                    _ => {
                        if let Some((coordinates, segment_kind, segment_start, depth)) =
                            current_cell_segment.as_mut()
                        {
                            *depth -= 1;
                            if *depth == 0 {
                                cell_content_segments
                                    .entry(*coordinates)
                                    .or_default()
                                    .push((
                                        *segment_kind,
                                        worksheet.source_xml[*segment_start..end].to_vec(),
                                    ));
                                current_cell_content_cursor = Some((*coordinates, end));
                                current_cell_segment = None;
                            }
                        } else if let Some((row_index, opaque_start, depth)) =
                            current_row_opaque.as_mut()
                        {
                            *depth -= 1;
                            if *depth == 0 {
                                row_content_segments.entry(*row_index).or_default().push(
                                    RowContentSegment::Opaque(
                                        worksheet.source_xml[*opaque_start..end].to_vec(),
                                    ),
                                );
                                current_row_content_cursor = Some((*row_index, end));
                                current_row_opaque = None;
                            }
                        }
                        if let Some((_, raw_row)) = current_raw_row.as_mut() {
                            raw_row.extend_from_slice(raw_event);
                        }
                        if let Some((_, raw_cell)) = current_raw_cell.as_mut() {
                            raw_cell.extend_from_slice(raw_event);
                        }
                    }
                }
            }
            Ok((_, Event::Eof)) => break,
            Ok(_) => {
                if let Some((_, raw_row)) = current_raw_row.as_mut() {
                    raw_row.extend_from_slice(raw_event);
                }
                if let Some((_, raw_cell)) = current_raw_cell.as_mut() {
                    raw_cell.extend_from_slice(raw_event);
                }
            }
            Err(error) => return Err(xml_error(error)),
        }
        template_buffer.clear();
    }

    let worksheet_element_name = worksheet_element_name.ok_or_else(|| {
        OmError::new(
            OmErrorCode::Parse,
            "worksheet source XML does not contain a SpreadsheetML worksheet root",
        )
    })?;
    if !worksheet.structural_shifts.is_empty() {
        let shifts = worksheet.structural_shifts.as_slice();
        remap_shifted_cells(shifts, &mut cell_templates);
        remap_shifted_cells(shifts, &mut cell_element_names);
        remap_shifted_cells(shifts, &mut cell_content_segments);
        remap_shifted_cells(shifts, &mut formula_templates);
        // A raw fragment carries its source `r`, so a moved cell is always rewritten.
        raw_cell_fragments.retain(|key, _| replay_shifts_on_cell(shifts, *key) == Some(*key));
        row_templates = std::mem::take(&mut row_templates)
            .into_iter()
            .filter_map(|(row, mut attributes)| {
                let mut moved = Some(row);
                for shift in shifts {
                    if shift.axis == StructuralAxis::Rows && shift.is_whole() {
                        moved = moved.and_then(|row| shift.shift_index(row));
                    } else {
                        // Rows stay put, but their cells move, so the optional `spans` hint is
                        // stale.
                        attributes.retain(|(key, _)| key != "spans");
                    }
                }
                moved.map(|row| (row, attributes))
            })
            .collect();
    }
    let mut reader = NsReader::from_reader(Cursor::new(worksheet.source_xml.as_slice()));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();
    let mut skipping_sheet_data = 0usize;
    let mut skipping_dimension = false;
    let mut skipping_moved_away = 0usize;
    // Validation and conditional-format formula text, and x14 range text, buffered until the
    // element closes so it can be rewritten through the recorded structural shifts.
    let mut structural_text: Option<(StructuralText, String)> = None;
    let mut x14_range_owner_depth = None;
    let mut page_break_axis = StructuralAxis::Rows;
    let mut object_anchor = ObjectAnchor::default();
    let mut in_second_corner = false;
    let support_part_dimension_coords = collect_support_part_dimension_coords(support_parts);
    let anchored_dirty_cells = support_part_dimension_coords
        .iter()
        .copied()
        .filter(|coordinates| {
            worksheet.dirty_cells.contains(coordinates)
                && !worksheet.cells.contains_key(coordinates)
        })
        .collect::<BTreeSet<_>>();
    let dimension_ref = compute_dimension_ref_with_preserved(
        &worksheet.cells,
        raw_cell_fragments
            .keys()
            .copied()
            .filter(|coordinates| !worksheet.dirty_cells.contains(coordinates))
            .chain(
                support_part_dimension_coords
                    .into_iter()
                    .filter(|coordinates| {
                        !worksheet.dirty_cells.contains(coordinates)
                            || anchored_dirty_cells.contains(coordinates)
                    }),
            ),
    );
    let mut depth = 0usize;
    let mut has_sheet_data = false;
    let mut inserted_dimension = false;
    let mut inserted_sheet_data = false;
    let worksheet_dimension_name = qualified_name_like(&worksheet_element_name, "dimension");
    let worksheet_sheet_data_name = qualified_name_like(&worksheet_element_name, "sheetData");
    // Some writers leave a stray element, such as a `row`, before the cells they do have.
    let has_element = |name: &str| {
        let start_tag = format!("<{name}");
        worksheet
            .source_xml
            .windows(start_tag.len())
            .any(|window| window == start_tag.as_bytes())
    };
    let sheet_data_follows = has_element(&worksheet_sheet_data_name);
    let dimension_follows = has_element(&worksheet_dimension_name);
    let missing_dimension = || {
        let mut dimension = BytesStart::new(worksheet_dimension_name.as_str());
        dimension.push_attribute(("ref", dimension_ref.as_str()));
        Event::Empty(dimension)
    };
    let mut rows = BTreeMap::<u32, BTreeMap<u32, Option<&CellData>>>::new();
    let dirty_rows = worksheet
        .dirty_cells
        .iter()
        .map(|(row, _)| *row)
        .collect::<std::collections::BTreeSet<_>>();

    for (&(row, col), cell) in &worksheet.cells {
        rows.entry(row).or_default().insert(col, Some(cell));
    }
    for (&(row, col), _) in &raw_cell_fragments {
        if worksheet.dirty_cells.contains(&(row, col)) {
            continue;
        }
        rows.entry(row).or_default().entry(col).or_insert(None);
    }
    for &(row, col) in &anchored_dirty_cells {
        rows.entry(row).or_default().entry(col).or_insert(None);
    }
    for (&row_index, attributes) in &row_templates {
        if attributes.iter().any(|(key, _)| key != "r") {
            rows.entry(row_index).or_default();
        }
    }

    let write_placeholder_cell = |writer: &mut Writer<Cursor<Vec<u8>>>,
                                  row_index: u32,
                                  col_index: u32,
                                  element_name_reference: &[u8]|
     -> OmResult<()> {
        let reference = cell_reference(row_index, col_index);
        let cell_name = qualified_name_like(element_name_reference, "c");
        let mut cell_tag = BytesStart::new(cell_name.as_str());
        let mut wrote_reference = false;
        if let Some(attributes) = cell_templates.get(&(row_index, col_index)) {
            for (key, value) in attributes {
                match key.as_str() {
                    "r" => {
                        cell_tag.push_attribute(("r", reference.as_str()));
                        wrote_reference = true;
                    }
                    "t" => {}
                    "cm" if is_stale_dynamic_array_cm(value) => {}
                    _ => cell_tag.push_attribute((key.as_str(), value.as_str())),
                }
            }
        }
        if !wrote_reference {
            cell_tag.push_attribute(("r", reference.as_str()));
        }
        let opaque_segments = cell_content_segments
            .get(&(row_index, col_index))
            .map(|segments| {
                segments
                    .iter()
                    .filter_map(|(segment_kind, raw_bytes)| {
                        matches!(segment_kind, CellContentSegment::Opaque)
                            .then_some(raw_bytes.as_slice())
                    })
                    .filter(|raw_bytes| raw_bytes.iter().any(|byte| !byte.is_ascii_whitespace()))
                    .collect::<Vec<_>>()
            })
            .unwrap_or_default();
        if opaque_segments.is_empty() {
            writer
                .write_event(Event::Empty(cell_tag))
                .map_err(xml_error)?;
            return Ok(());
        }
        writer
            .write_event(Event::Start(cell_tag))
            .map_err(xml_error)?;
        for raw_bytes in opaque_segments {
            writer.get_mut().write_all(raw_bytes).map_err(io_error)?;
        }
        writer
            .write_event(Event::End(BytesEnd::new(cell_name.as_str())))
            .map_err(xml_error)?;
        Ok(())
    };

    let write_cell = |writer: &mut Writer<Cursor<Vec<u8>>>,
                      row_index: u32,
                      col_index: u32,
                      cell: &CellData,
                      element_name_reference: &[u8]|
     -> OmResult<()> {
        let reference = cell_reference(row_index, col_index);
        let cell_name = qualified_name_like(element_name_reference, "c");
        let formula_name = qualified_name_like(element_name_reference, "f");
        let value_name = qualified_name_like(element_name_reference, "v");
        let inline_string_name = qualified_name_like(element_name_reference, "is");
        let text_name = qualified_name_like(element_name_reference, "t");
        let style = cell.style_id.map(|style_id| style_id.0.to_string());
        // Excel writes the text that an array formula put in another cell as a formula result.
        let is_array_result = worksheet.spill_owners.contains_key(&(row_index, col_index))
            || worksheet
                .formula_group_owner_for_key((row_index, col_index))
                .is_some_and(|(_, group)| group.kind == FormulaGroupKind::LegacyArray);
        if cell.formula.is_some() && matches!(cell.value, CellValue::RichText(_)) {
            return Err(OmError::invalid_state(format!(
                "worksheet cell {reference} cannot use rich text as a formula cache"
            )));
        }
        let cell_type = if cell.formula.is_some() {
            match cell.value {
                CellValue::Bool(_) => Some("b"),
                CellValue::Text(_) => Some("str"),
                CellValue::Error(_) => Some("e"),
                CellValue::IsoDateTime(_) => Some("d"),
                CellValue::RichText(_) => None,
                _ => None,
            }
        } else {
            match cell.value {
                CellValue::Bool(_) => Some("b"),
                CellValue::Text(_) if is_array_result => Some("str"),
                CellValue::Text(_) => Some("inlineStr"),
                CellValue::Error(_) => Some("e"),
                CellValue::IsoDateTime(_) => Some("d"),
                CellValue::RichText(_) => Some("inlineStr"),
                _ => None,
            }
        };
        let mut cell_tag = BytesStart::new(cell_name.as_str());
        let mut wrote_reference = false;
        let mut wrote_style = false;
        let mut wrote_type = false;
        let mut wrote_cell_metadata = false;
        let dynamic_anchor_cm = worksheet
            .dynamic_array_formulas
            .contains(&(row_index, col_index))
            .then_some(dynamic_array_cm.as_deref())
            .flatten();
        if let Some(attributes) = cell_templates.get(&(row_index, col_index)) {
            for (key, value) in attributes {
                match key.as_str() {
                    "r" => {
                        cell_tag.push_attribute(("r", reference.as_str()));
                        wrote_reference = true;
                    }
                    "cm" => {
                        if let Some(cm) = dynamic_anchor_cm {
                            cell_tag.push_attribute(("cm", cm));
                            wrote_cell_metadata = true;
                        } else if !is_stale_dynamic_array_cm(value) {
                            cell_tag.push_attribute(("cm", value.as_str()));
                        }
                    }
                    "s" => {
                        if let Some(style) = style.as_deref() {
                            cell_tag.push_attribute(("s", style));
                            wrote_style = true;
                        }
                    }
                    "t" => {
                        if let Some(cell_type) = cell_type {
                            cell_tag.push_attribute(("t", cell_type));
                            wrote_type = true;
                        }
                    }
                    _ => cell_tag.push_attribute((key.as_str(), value.as_str())),
                }
            }
        }
        if !wrote_reference {
            cell_tag.push_attribute(("r", reference.as_str()));
        }
        if !wrote_style && let Some(style) = style.as_deref() {
            cell_tag.push_attribute(("s", style));
        }
        if !wrote_type && let Some(cell_type) = cell_type {
            cell_tag.push_attribute(("t", cell_type));
        }
        if !wrote_cell_metadata && let Some(cm) = dynamic_anchor_cm {
            cell_tag.push_attribute(("cm", cm));
        }

        let coordinates = (row_index, col_index);
        // Shared children and data-table anchors carry their group definition in an `<f>` element
        // without formula text, so a rewrite keeps that element and all of its group attributes.
        let formula_group_owner = worksheet.formula_group_owner_for_key(coordinates);
        let is_formula_group_cell = formula_group_owner.is_some();
        // A runtime may give a shared child its translated formula text; the child's source
        // `<f t="shared" si="N"/>` stays authoritative on save.
        let is_shared_formula_child = formula_group_owner.is_some_and(|(anchor, group)| {
            group.kind == FormulaGroupKind::Shared && anchor != coordinates
        });
        let is_empty_cell = cell.formula.is_none()
            && !is_formula_group_cell
            && matches!(cell.value, CellValue::Blank)
            && cell.style_id.is_some();
        if is_empty_cell {
            writer
                .write_event(Event::Empty(cell_tag))
                .map_err(xml_error)?;
            return Ok(());
        }

        writer
            .write_event(Event::Start(cell_tag))
            .map_err(xml_error)?;

        let is_dynamic_array_formula = worksheet.dynamic_array_formulas.contains(&coordinates);
        let spill_reference = is_dynamic_array_formula.then(|| {
            let spill_range = worksheet
                .spill_ranges
                .get(&coordinates)
                .copied()
                .unwrap_or(Rect::single_cell(row_index, col_index));
            let first = cell_reference(spill_range.row_first, spill_range.col_first);
            let last = cell_reference(spill_range.row_last, spill_range.col_last);
            if first == last {
                first
            } else {
                format!("{first}:{last}")
            }
        });
        // A fixed-size array names its range on its anchor.
        let legacy_array_reference = formula_group_owner
            .filter(|(anchor, group)| {
                group.kind == FormulaGroupKind::LegacyArray && *anchor == coordinates
            })
            .map(|(_, group)| rect_reference(&group.range));
        // The cell that took over the text of a shared formula did not name the range before.
        let shared_formula = formula_group_owner
            .filter(|(anchor, group)| {
                group.kind == FormulaGroupKind::Shared && *anchor == coordinates
            })
            .and_then(|(_, group)| {
                Some([
                    ("t", "shared".to_string()),
                    ("ref", rect_reference(&group.range)),
                    ("si", group.shared_index?.to_string()),
                ])
            });
        let write_formula_xml =
            |writer: &mut Writer<Cursor<Vec<u8>>>, formula: &FormulaSource| -> OmResult<()> {
                let mut formula_tag = BytesStart::new(formula_name.as_str());
                let template = formula_templates.get(&coordinates);
                if let Some(attributes) = template {
                    for (key, value) in attributes {
                        if (is_dynamic_array_formula || legacy_array_reference.is_some())
                            && matches!(key.as_str(), "t" | "ref" | "si")
                        {
                            continue;
                        }
                        if !is_dynamic_array_formula
                            && !is_formula_group_cell
                            && worksheet.dirty_cells.contains(&coordinates)
                            && matches!(key.as_str(), "t" | "ref" | "si" | "aca")
                        {
                            continue;
                        }
                        formula_tag.push_attribute((key.as_str(), value.as_str()));
                    }
                }
                if let Some(array_reference) = spill_reference
                    .as_deref()
                    .or(legacy_array_reference.as_deref())
                {
                    formula_tag.push_attribute(("t", "array"));
                    formula_tag.push_attribute(("ref", array_reference));
                }
                for (name, value) in shared_formula.iter().flatten() {
                    if template.is_none_or(|kept| kept.iter().all(|(key, _)| key != name)) {
                        formula_tag.push_attribute((*name, value.as_str()));
                    }
                }
                writer
                    .write_event(Event::Start(formula_tag))
                    .map_err(xml_error)?;
                writer
                    .write_event(Event::Text(BytesText::from_escaped(partial_escape(
                        model_formula_to_file(
                            &formula.text,
                            worksheet
                                .table_over(Rect::single_cell(row_index, col_index))
                                .map_or("", |table| &table.name),
                        )
                        .as_str(),
                    ))))
                    .map_err(xml_error)?;
                writer
                    .write_event(Event::End(BytesEnd::new(formula_name.as_str())))
                    .map_err(xml_error)?;
                Ok(())
            };
        let write_rich_text_inline = |writer: &mut Writer<Cursor<Vec<u8>>>,
                                      value: &RichTextValue,
                                      original_inline_xml: Option<&[u8]>|
         -> OmResult<()> {
            if value.spreadsheet_namespace() != spreadsheet_namespace {
                return Err(OmError::invalid_state(format!(
                    "worksheet cell {reference} rich-text dialect does not match the target workbook"
                )));
            }
            if value.source() == RichTextSource::InlineString
                && original_inline_xml == Some(value.raw_item_xml())
            {
                writer
                    .get_mut()
                    .write_all(value.raw_item_xml())
                    .map_err(io_error)?;
                return Ok(());
            }

            let default_namespace = value
                .namespace_declarations()
                .iter()
                .find_map(|(name, namespace)| (name == "xmlns").then_some(namespace.as_str()));
            let inline_name = if default_namespace
                .is_some_and(|namespace| namespace != spreadsheet_namespace)
            {
                let prefix = value
                    .namespace_declarations()
                    .iter()
                    .find_map(|(name, namespace)| {
                        (namespace == spreadsheet_namespace)
                            .then(|| name.strip_prefix("xmlns:"))
                            .flatten()
                    })
                    .ok_or_else(|| {
                        OmError::invalid_state(format!(
                            "worksheet cell {reference} rich text has no prefix for its SpreadsheetML namespace"
                        ))
                    })?;
                format!("{prefix}:is")
            } else {
                "is".to_string()
            };
            let mut inline_tag = BytesStart::new(inline_name.as_str());
            if default_namespace.is_none() {
                inline_tag.push_attribute(("xmlns", spreadsheet_namespace));
            }
            for (name, namespace) in value.namespace_declarations() {
                if name != "xmlns:xml" {
                    inline_tag.push_attribute((name.as_str(), namespace.as_str()));
                }
            }
            for (name, attribute_value) in value.root_attributes() {
                inline_tag.push_attribute((name.as_str(), attribute_value.as_str()));
            }
            writer
                .write_event(Event::Start(inline_tag))
                .map_err(xml_error)?;
            writer
                .get_mut()
                .write_all(value.raw_inner_xml())
                .map_err(io_error)?;
            writer
                .write_event(Event::End(BytesEnd::new(inline_name.as_str())))
                .map_err(xml_error)?;
            Ok(())
        };

        let mut wrote_formula = false;
        let mut wrote_value = false;
        let mut wrote_inline_string = false;
        let segments = cell_content_segments.get(&(row_index, col_index));
        // A formula comes before the value, also in a cell that had only a value.
        let has_formula_segment = segments.is_some_and(|segments| {
            segments
                .iter()
                .any(|(kind, _)| matches!(kind, CellContentSegment::Formula))
        });
        if !has_formula_segment && let Some(formula) = &cell.formula {
            write_formula_xml(writer, formula)?;
            wrote_formula = true;
        }
        if let Some(segments) = segments {
            for (segment_kind, raw_bytes) in segments {
                match segment_kind {
                    CellContentSegment::Opaque => {
                        writer.get_mut().write_all(raw_bytes).map_err(io_error)?;
                    }
                    CellContentSegment::Formula => {
                        if is_shared_formula_child
                            || (cell.formula.is_none() && is_formula_group_cell)
                        {
                            writer.get_mut().write_all(raw_bytes).map_err(io_error)?;
                            wrote_formula = true;
                        } else if let Some(formula) = &cell.formula {
                            write_formula_xml(writer, formula)?;
                            wrote_formula = true;
                        }
                    }
                    CellContentSegment::Value => match &cell.value {
                        CellValue::Blank => {}
                        CellValue::Bool(value) => {
                            writer
                                .write_event(Event::Start(BytesStart::new(value_name.as_str())))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::Text(BytesText::from_escaped(partial_escape(
                                    CellValue::boolean_lexical(*value),
                                ))))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::End(BytesEnd::new(value_name.as_str())))
                                .map_err(xml_error)?;
                            wrote_value = true;
                        }
                        CellValue::Number(value) => {
                            let value_string = CellValue::number_lexical(*value);
                            writer
                                .write_event(Event::Start(BytesStart::new(value_name.as_str())))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::Text(BytesText::from_escaped(partial_escape(
                                    value_string.as_str(),
                                ))))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::End(BytesEnd::new(value_name.as_str())))
                                .map_err(xml_error)?;
                            wrote_value = true;
                        }
                        CellValue::Text(value) if cell.formula.is_some() || is_array_result => {
                            writer
                                .write_event(Event::Start(BytesStart::new(value_name.as_str())))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::Text(BytesText::from_escaped(
                                    encode_cell_text(value),
                                )))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::End(BytesEnd::new(value_name.as_str())))
                                .map_err(xml_error)?;
                            wrote_value = true;
                        }
                        CellValue::Text(value) => {
                            writer
                                .write_event(Event::Start(BytesStart::new(
                                    inline_string_name.as_str(),
                                )))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::Start(text_tag(text_name.as_str(), value)))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::Text(BytesText::from_escaped(
                                    encode_cell_text(value),
                                )))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::End(BytesEnd::new(text_name.as_str())))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::End(BytesEnd::new(inline_string_name.as_str())))
                                .map_err(xml_error)?;
                            wrote_inline_string = true;
                        }
                        CellValue::Error(error) => {
                            let value = format_cell_error(error);
                            writer
                                .write_event(Event::Start(BytesStart::new(value_name.as_str())))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::Text(BytesText::from_escaped(partial_escape(
                                    value,
                                ))))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::End(BytesEnd::new(value_name.as_str())))
                                .map_err(xml_error)?;
                            wrote_value = true;
                        }
                        CellValue::IsoDateTime(value) => {
                            writer
                                .write_event(Event::Start(BytesStart::new(value_name.as_str())))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::Text(BytesText::from_escaped(partial_escape(
                                    value.as_str(),
                                ))))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::End(BytesEnd::new(value_name.as_str())))
                                .map_err(xml_error)?;
                            wrote_value = true;
                        }
                        CellValue::RichText(value) => {
                            write_rich_text_inline(writer, value, None)?;
                            wrote_inline_string = true;
                        }
                    },
                    CellContentSegment::InlineString => {
                        if let CellValue::Text(value) = &cell.value
                            && cell.formula.is_none()
                            && !is_array_result
                        {
                            writer
                                .write_event(Event::Start(BytesStart::new(
                                    inline_string_name.as_str(),
                                )))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::Start(text_tag(text_name.as_str(), value)))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::Text(BytesText::from_escaped(
                                    encode_cell_text(value),
                                )))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::End(BytesEnd::new(text_name.as_str())))
                                .map_err(xml_error)?;
                            writer
                                .write_event(Event::End(BytesEnd::new(inline_string_name.as_str())))
                                .map_err(xml_error)?;
                            wrote_inline_string = true;
                        } else if let CellValue::RichText(value) = &cell.value
                            && cell.formula.is_none()
                        {
                            write_rich_text_inline(writer, value, Some(raw_bytes.as_slice()))?;
                            wrote_inline_string = true;
                        }
                    }
                }
            }
        }

        if !wrote_formula && let Some(formula) = &cell.formula {
            write_formula_xml(writer, formula)?;
        }
        if !wrote_value && !wrote_inline_string {
            match &cell.value {
                CellValue::Blank => {}
                CellValue::Bool(value) => {
                    writer
                        .write_event(Event::Start(BytesStart::new(value_name.as_str())))
                        .map_err(xml_error)?;
                    writer
                        .write_event(Event::Text(BytesText::from_escaped(partial_escape(
                            CellValue::boolean_lexical(*value),
                        ))))
                        .map_err(xml_error)?;
                    writer
                        .write_event(Event::End(BytesEnd::new(value_name.as_str())))
                        .map_err(xml_error)?;
                }
                CellValue::Number(value) => {
                    let value_string = CellValue::number_lexical(*value);
                    writer
                        .write_event(Event::Start(BytesStart::new(value_name.as_str())))
                        .map_err(xml_error)?;
                    writer
                        .write_event(Event::Text(BytesText::from_escaped(partial_escape(
                            value_string.as_str(),
                        ))))
                        .map_err(xml_error)?;
                    writer
                        .write_event(Event::End(BytesEnd::new(value_name.as_str())))
                        .map_err(xml_error)?;
                }
                CellValue::Text(value) if cell.formula.is_some() || is_array_result => {
                    writer
                        .write_event(Event::Start(BytesStart::new(value_name.as_str())))
                        .map_err(xml_error)?;
                    writer
                        .write_event(Event::Text(BytesText::from_escaped(encode_cell_text(
                            value,
                        ))))
                        .map_err(xml_error)?;
                    writer
                        .write_event(Event::End(BytesEnd::new(value_name.as_str())))
                        .map_err(xml_error)?;
                }
                CellValue::Text(value) => {
                    writer
                        .write_event(Event::Start(BytesStart::new(inline_string_name.as_str())))
                        .map_err(xml_error)?;
                    writer
                        .write_event(Event::Start(text_tag(text_name.as_str(), value)))
                        .map_err(xml_error)?;
                    writer
                        .write_event(Event::Text(BytesText::from_escaped(encode_cell_text(
                            value,
                        ))))
                        .map_err(xml_error)?;
                    writer
                        .write_event(Event::End(BytesEnd::new(text_name.as_str())))
                        .map_err(xml_error)?;
                    writer
                        .write_event(Event::End(BytesEnd::new(inline_string_name.as_str())))
                        .map_err(xml_error)?;
                }
                CellValue::Error(error) => {
                    let value = format_cell_error(error);
                    writer
                        .write_event(Event::Start(BytesStart::new(value_name.as_str())))
                        .map_err(xml_error)?;
                    writer
                        .write_event(Event::Text(BytesText::from_escaped(partial_escape(value))))
                        .map_err(xml_error)?;
                    writer
                        .write_event(Event::End(BytesEnd::new(value_name.as_str())))
                        .map_err(xml_error)?;
                }
                CellValue::IsoDateTime(value) => {
                    writer
                        .write_event(Event::Start(BytesStart::new(value_name.as_str())))
                        .map_err(xml_error)?;
                    writer
                        .write_event(Event::Text(BytesText::from_escaped(partial_escape(
                            value.as_str(),
                        ))))
                        .map_err(xml_error)?;
                    writer
                        .write_event(Event::End(BytesEnd::new(value_name.as_str())))
                        .map_err(xml_error)?;
                }
                CellValue::RichText(value) => {
                    write_rich_text_inline(writer, value, None)?;
                }
            }
        }

        writer
            .write_event(Event::End(BytesEnd::new(cell_name.as_str())))
            .map_err(xml_error)?;
        Ok(())
    };

    let write_sheet_data = |writer: &mut Writer<Cursor<Vec<u8>>>,
                            element: BytesStart<'static>|
     -> OmResult<()> {
        let sheet_data_element_name = element.name().as_ref().to_vec();
        let sheet_data_name = qualified_name_like(&sheet_data_element_name, "sheetData");
        writer
            .write_event(Event::Start(element))
            .map_err(xml_error)?;

        for (&row_index, cells_in_row) in &rows {
            if !dirty_rows.contains(&row_index) {
                if let Some(raw_row) = raw_row_fragments.get(&row_index) {
                    writer.get_mut().write_all(raw_row).map_err(io_error)?;
                    continue;
                }
            }

            let row_index_string = row_index.to_string();
            let row_element_name = row_element_names
                .get(&row_index)
                .map(Vec::as_slice)
                .unwrap_or(sheet_data_element_name.as_slice());
            let row_name = qualified_name_like(row_element_name, "row");
            let mut row = BytesStart::new(row_name.as_str());
            let mut wrote_row_reference = false;
            if let Some(attributes) = row_templates.get(&row_index) {
                for (key, value) in attributes {
                    if key == "r" {
                        row.push_attribute(("r", row_index_string.as_str()));
                        wrote_row_reference = true;
                        continue;
                    }
                    row.push_attribute((key.as_str(), value.as_str()));
                }
            }
            if !wrote_row_reference {
                row.push_attribute(("r", row_index_string.as_str()));
            }
            writer.write_event(Event::Start(row)).map_err(xml_error)?;

            let mut wrote_existing_cells = std::collections::BTreeSet::new();
            let row_has_original_cells =
                row_content_segments
                    .get(&row_index)
                    .is_some_and(|segments| {
                        segments
                            .iter()
                            .any(|segment| matches!(segment, RowContentSegment::Cell(_)))
                    });
            let original_segment_columns = row_content_segments
                .get(&row_index)
                .map(|segments| {
                    segments
                        .iter()
                        .filter_map(|segment| match segment {
                            RowContentSegment::Opaque(_) => None,
                            RowContentSegment::Cell((_, col_index)) => Some(*col_index),
                        })
                        .collect::<std::collections::BTreeSet<_>>()
                })
                .unwrap_or_default();
            let pending_new_cells = cells_in_row
                .iter()
                .filter_map(|(&col_index, cell)| {
                    if original_segment_columns.contains(&col_index) {
                        return None;
                    }
                    match cell {
                        Some(cell) => Some((col_index, Some(*cell))),
                        None if anchored_dirty_cells.contains(&(row_index, col_index)) => {
                            Some((col_index, None))
                        }
                        None => None,
                    }
                })
                .collect::<Vec<_>>();
            let mut wrote_pending_cells = std::collections::BTreeSet::new();
            let mut next_pending_cell = 0usize;
            let mut write_pending_cells = |writer: &mut Writer<Cursor<Vec<u8>>>,
                                           before_col: Option<u32>|
             -> OmResult<()> {
                while let Some((col_index, cell)) =
                    pending_new_cells.get(next_pending_cell).copied()
                {
                    if let Some(before_col) = before_col
                        && col_index >= before_col
                    {
                        break;
                    }
                    wrote_pending_cells.insert(col_index);
                    let cell_element_name = cell_element_names
                        .get(&(row_index, col_index))
                        .map(Vec::as_slice)
                        .unwrap_or(row_element_name);
                    if let Some(cell) = cell {
                        write_cell(writer, row_index, col_index, cell, cell_element_name)?;
                    } else {
                        write_placeholder_cell(writer, row_index, col_index, cell_element_name)?;
                    }
                    next_pending_cell += 1;
                }
                Ok(())
            };
            let mut saw_original_row_cell = false;
            if let Some(segments) = row_content_segments.get(&row_index) {
                for (segment_index, segment) in segments.iter().enumerate() {
                    match segment {
                        RowContentSegment::Opaque(raw_bytes) => {
                            if saw_original_row_cell || !row_has_original_cells {
                                let next_original_col = segments[segment_index + 1..]
                                    .iter()
                                    .find_map(|segment| match segment {
                                        RowContentSegment::Opaque(_) => None,
                                        RowContentSegment::Cell((_, col_index)) => Some(*col_index),
                                    });
                                write_pending_cells(writer, next_original_col)?;
                            }
                            writer.get_mut().write_all(raw_bytes).map_err(io_error)?;
                        }
                        RowContentSegment::Cell((_, col_index)) => {
                            write_pending_cells(writer, Some(*col_index))?;
                            let key = (row_index, *col_index);
                            wrote_existing_cells.insert(key);
                            if !worksheet.dirty_cells.contains(&key)
                                && let Some(raw_cell) = raw_cell_fragments.get(&key)
                            {
                                writer.get_mut().write_all(raw_cell).map_err(io_error)?;
                                saw_original_row_cell = true;
                                continue;
                            }
                            let Some(cell) = cells_in_row.get(col_index).and_then(|cell| *cell)
                            else {
                                if anchored_dirty_cells.contains(&key) {
                                    let cell_element_name = cell_element_names
                                        .get(&key)
                                        .map(Vec::as_slice)
                                        .unwrap_or(row_element_name);
                                    write_placeholder_cell(
                                        writer,
                                        row_index,
                                        *col_index,
                                        cell_element_name,
                                    )?;
                                }
                                saw_original_row_cell = true;
                                continue;
                            };
                            let cell_element_name = cell_element_names
                                .get(&key)
                                .map(Vec::as_slice)
                                .unwrap_or(row_element_name);
                            write_cell(writer, row_index, *col_index, cell, cell_element_name)?;
                            saw_original_row_cell = true;
                        }
                    }
                }
            }
            write_pending_cells(writer, None)?;
            drop(write_pending_cells);

            for (&col_index, cell) in cells_in_row {
                let key = (row_index, col_index);
                if wrote_existing_cells.contains(&key) || wrote_pending_cells.contains(&col_index) {
                    continue;
                }
                if !worksheet.dirty_cells.contains(&key)
                    && let Some(raw_cell) = raw_cell_fragments.get(&key)
                {
                    writer.get_mut().write_all(raw_cell).map_err(io_error)?;
                    continue;
                }
                let Some(cell) = *cell else {
                    if anchored_dirty_cells.contains(&key) {
                        let cell_element_name = cell_element_names
                            .get(&key)
                            .map(Vec::as_slice)
                            .unwrap_or(row_element_name);
                        write_placeholder_cell(writer, row_index, col_index, cell_element_name)?;
                    }
                    continue;
                };
                let cell_element_name = cell_element_names
                    .get(&key)
                    .map(Vec::as_slice)
                    .unwrap_or(row_element_name);
                write_cell(writer, row_index, col_index, cell, cell_element_name)?;
            }

            writer
                .write_event(Event::End(BytesEnd::new(row_name.as_str())))
                .map_err(xml_error)?;
        }

        writer
            .write_event(Event::End(BytesEnd::new(sheet_data_name.as_str())))
            .map_err(xml_error)?;
        Ok(())
    };

    loop {
        match reader.read_resolved_event_into(&mut buffer) {
            Ok((_, Event::Start(_))) if skipping_moved_away > 0 => skipping_moved_away += 1,
            Ok((_, Event::End(_))) if skipping_moved_away > 0 => skipping_moved_away -= 1,
            Ok((_, Event::Eof)) if skipping_moved_away > 0 => {
                return Err(OmError::parse("worksheet ended inside a removed element"));
            }
            Ok(_) if skipping_moved_away > 0 => {}
            Ok((namespace, Event::Start(element)))
                if skipping_sheet_data > 0
                    || (skipping_dimension
                        && resolved_element_is(
                            &namespace,
                            element.local_name(),
                            spreadsheet_namespace.as_bytes(),
                            b"dimension",
                        )) =>
            {
                if skipping_sheet_data > 0 {
                    skipping_sheet_data += 1;
                }
                depth += 1;
            }
            Ok((_, Event::Empty(_))) if skipping_sheet_data > 0 || skipping_dimension => {}
            Ok((namespace, Event::End(element))) if skipping_sheet_data > 0 => {
                if skipping_sheet_data == 1
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"sheetData",
                    )
                {
                    skipping_sheet_data = 0;
                } else {
                    skipping_sheet_data -= 1;
                }
                depth -= 1;
            }
            Ok((namespace, Event::End(element)))
                if skipping_dimension
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"dimension",
                    ) =>
            {
                skipping_dimension = false;
                depth -= 1;
            }
            Ok(_) if skipping_sheet_data > 0 || skipping_dimension => {}
            Ok((namespace, Event::Empty(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"dimension",
                ) =>
            {
                inserted_dimension = true;
                let dimension_name = qualified_name_like(element.name().as_ref(), "dimension");
                let mut dimension = BytesStart::new(dimension_name.as_str());
                dimension.push_attribute(("ref", dimension_ref.as_str()));
                writer
                    .write_event(Event::Empty(dimension))
                    .map_err(xml_error)?;
            }
            Ok((namespace, Event::Start(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"dimension",
                ) =>
            {
                inserted_dimension = true;
                let dimension_name = qualified_name_like(element.name().as_ref(), "dimension");
                let mut dimension = BytesStart::new(dimension_name.as_str());
                dimension.push_attribute(("ref", dimension_ref.as_str()));
                writer
                    .write_event(Event::Empty(dimension))
                    .map_err(xml_error)?;
                skipping_dimension = true;
                depth += 1;
            }
            Ok((namespace, Event::Empty(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"sheetData",
                ) =>
            {
                has_sheet_data = true;
                inserted_sheet_data = true;
                if !inserted_dimension && !dimension_follows {
                    writer.write_event(missing_dimension()).map_err(xml_error)?;
                    inserted_dimension = true;
                }
                write_sheet_data(&mut writer, element.into_owned())?;
            }
            Ok((namespace, Event::Start(element)))
                if resolved_element_is(
                    &namespace,
                    element.local_name(),
                    spreadsheet_namespace.as_bytes(),
                    b"sheetData",
                ) =>
            {
                has_sheet_data = true;
                inserted_sheet_data = true;
                if !inserted_dimension && !dimension_follows {
                    writer.write_event(missing_dimension()).map_err(xml_error)?;
                    inserted_dimension = true;
                }
                write_sheet_data(&mut writer, element.to_owned())?;
                skipping_sheet_data = 1;
                depth += 1;
            }
            // Rows outside the cells were read as rows, which the cells now hold.
            Ok((_, Event::Empty(element)))
                if depth == 1 && element.local_name().as_ref() == b"row" => {}
            Ok((_, Event::Start(element)))
                if depth == 1 && element.local_name().as_ref() == b"row" =>
            {
                skipping_moved_away = 1;
            }
            Ok((namespace, Event::Empty(element))) => {
                let element_namespace_is_spreadsheet = matches!(
                    namespace,
                    quick_xml::name::ResolveResult::Bound(namespace)
                        if namespace.as_ref() == spreadsheet_namespace.as_bytes()
                );
                let local_name = element.local_name();
                let local_name = element_namespace_is_spreadsheet.then_some(local_name.as_ref());
                if depth == 1
                    && !inserted_dimension
                    && !dimension_follows
                    && !matches!(local_name, Some(b"sheetPr" | b"dimension"))
                {
                    writer.write_event(missing_dimension()).map_err(xml_error)?;
                    inserted_dimension = true;
                }
                if depth == 1
                    && !inserted_sheet_data
                    && !sheet_data_follows
                    && local_name != Some(b"sheetData".as_slice())
                    && !matches!(
                        local_name,
                        Some(
                            b"sheetPr" | b"dimension" | b"sheetViews" | b"sheetFormatPr" | b"cols"
                        )
                    )
                {
                    write_sheet_data(
                        &mut writer,
                        BytesStart::new(worksheet_sheet_data_name.clone()),
                    )?;
                    inserted_sheet_data = true;
                }
                let shifted = if local_name == Some(b"brk") {
                    shift_page_break(&element, page_break_axis, &worksheet.structural_shifts)?
                } else {
                    shift_worksheet_element(&element, local_name, worksheet)?
                };
                if let Some(element) = shifted {
                    writer
                        .write_event(Event::Empty(element))
                        .map_err(xml_error)?;
                }
            }
            Ok((namespace, Event::Start(element))) => {
                let element_namespace_is_spreadsheet = matches!(
                    namespace,
                    quick_xml::name::ResolveResult::Bound(namespace)
                        if namespace.as_ref() == spreadsheet_namespace.as_bytes()
                );
                let local_name = element.local_name();
                let local_name = element_namespace_is_spreadsheet.then_some(local_name.as_ref());
                if depth == 1
                    && !inserted_dimension
                    && !dimension_follows
                    && !matches!(local_name, Some(b"sheetPr" | b"dimension"))
                {
                    writer.write_event(missing_dimension()).map_err(xml_error)?;
                    inserted_dimension = true;
                }
                if depth == 1
                    && !inserted_sheet_data
                    && !sheet_data_follows
                    && local_name != Some(b"sheetData".as_slice())
                    && !matches!(
                        local_name,
                        Some(
                            b"sheetPr" | b"dimension" | b"sheetViews" | b"sheetFormatPr" | b"cols"
                        )
                    )
                {
                    write_sheet_data(
                        &mut writer,
                        BytesStart::new(worksheet_sheet_data_name.clone()),
                    )?;
                    inserted_sheet_data = true;
                }
                let in_main_namespace = matches!(
                    namespace,
                    quick_xml::name::ResolveResult::Bound(namespace)
                        if namespace.as_ref() == EXCEL_MAIN_NAMESPACE
                );
                match local_name {
                    Some(b"rowBreaks") => page_break_axis = StructuralAxis::Rows,
                    Some(b"colBreaks") => page_break_axis = StructuralAxis::Columns,
                    Some(b"anchor") => {
                        object_anchor = ObjectAnchor::new(&element)?;
                    }
                    _ => {}
                }
                match element.local_name().as_ref() {
                    b"from" => in_second_corner = false,
                    b"to" => in_second_corner = true,
                    _ => {}
                }
                let anchor_axis = matches!(
                    namespace,
                    quick_xml::name::ResolveResult::Bound(namespace)
                        if namespace.as_ref() == SPREADSHEET_DRAWING_NAMESPACE
                )
                .then(|| match element.local_name().as_ref() {
                    b"row" => Some(StructuralAxis::Rows),
                    b"col" => Some(StructuralAxis::Columns),
                    _ => None,
                })
                .flatten();
                let text_kind = if worksheet.structural_shifts.is_empty() {
                    None
                } else if let Some(axis) = anchor_axis {
                    Some(StructuralText::Anchor {
                        axis,
                        second: in_second_corner,
                    })
                } else if matches!(local_name, Some(b"formula" | b"formula1" | b"formula2"))
                    || (x14_range_owner_depth.is_some()
                        && in_main_namespace
                        && element.local_name().as_ref() == b"f")
                {
                    Some(StructuralText::Formula)
                } else if x14_range_owner_depth.is_some()
                    && in_main_namespace
                    && element.local_name().as_ref() == b"sqref"
                {
                    Some(StructuralText::Sqref)
                } else {
                    None
                };
                let opens_x14_range_owner = matches!(
                    namespace,
                    quick_xml::name::ResolveResult::Bound(namespace)
                        if namespace.as_ref() == EXCEL_2010_SPREADSHEET_NAMESPACE
                ) && matches!(
                    element.local_name().as_ref(),
                    b"dataValidation" | b"conditionalFormatting" | b"sparkline" | b"ignoredError"
                );
                match shift_worksheet_element(&element, local_name, worksheet)? {
                    Some(element) => {
                        writer
                            .write_event(Event::Start(element))
                            .map_err(xml_error)?;
                        depth += 1;
                        if opens_x14_range_owner {
                            x14_range_owner_depth = Some(depth);
                        }
                        structural_text = text_kind.map(|kind| (kind, String::new()));
                    }
                    None => skipping_moved_away = 1,
                }
            }
            Ok((_, Event::Text(text))) if structural_text.is_some() => {
                if let Some((_, value)) = structural_text.as_mut() {
                    value.push_str(&text.xml_content().map_err(xml_error)?);
                }
            }
            Ok((_, Event::CData(text))) if structural_text.is_some() => {
                if let Some((_, value)) = structural_text.as_mut() {
                    value.push_str(&text.xml_content().map_err(xml_error)?);
                }
            }
            Ok((_, Event::GeneralRef(reference))) if structural_text.is_some() => {
                let decoded = decode_general_reference(&reference, "worksheet")?;
                if let Some((_, value)) = structural_text.as_mut() {
                    value.push_str(&decoded);
                }
            }
            Ok((namespace, Event::End(element))) => {
                if let Some((kind, value)) = structural_text.take() {
                    let shifts = worksheet.structural_shifts.as_slice();
                    let rewritten = match kind {
                        StructuralText::Anchor { axis, second } => {
                            object_anchor.shift(axis, second, &value, shifts)
                        }
                        StructuralText::Formula => shifts.iter().fold(value, |formula, shift| {
                            retarget_unqualified_references(&formula, *shift)
                        }),
                        // A rule left without ranges is taken out once the worksheet is written.
                        StructuralText::Sqref => {
                            replay_shifts_on_sqref(shifts, &value)?.unwrap_or_default()
                        }
                    };
                    writer
                        .write_event(Event::Text(BytesText::from_escaped(partial_escape(
                            &rewritten,
                        ))))
                        .map_err(xml_error)?;
                }
                if x14_range_owner_depth == Some(depth) {
                    x14_range_owner_depth = None;
                }
                if depth == 1
                    && resolved_element_is(
                        &namespace,
                        element.local_name(),
                        spreadsheet_namespace.as_bytes(),
                        b"worksheet",
                    )
                {
                    if !inserted_dimension {
                        writer.write_event(missing_dimension()).map_err(xml_error)?;
                        inserted_dimension = true;
                    }
                    if !has_sheet_data && !inserted_sheet_data {
                        write_sheet_data(
                            &mut writer,
                            BytesStart::new(worksheet_sheet_data_name.clone()),
                        )?;
                        inserted_sheet_data = true;
                    }
                }
                writer
                    .write_event(Event::End(element.to_owned()))
                    .map_err(xml_error)?;
                depth -= 1;
            }
            Ok((_, Event::Eof)) => {
                writer.write_event(Event::Eof).map_err(xml_error)?;
                break;
            }
            Err(error) => return Err(xml_error(error)),
            Ok((_, event)) => writer.write_event(event.into_owned()).map_err(xml_error)?,
        }
        buffer.clear();
    }

    let xml = writer.into_inner().into_inner();
    if worksheet
        .structural_shifts
        .iter()
        .any(|shift| !shift.insert)
    {
        prune_emptied_containers(xml)
    } else {
        Ok(xml)
    }
}

#[cfg_attr(not(test), allow(dead_code))]
pub(crate) fn compute_dimension_ref(cells: &BTreeMap<(u32, u32), CellData>) -> String {
    compute_dimension_ref_with_preserved(cells, std::iter::empty())
}

pub(crate) fn compute_dimension_ref_with_preserved(
    cells: &BTreeMap<(u32, u32), CellData>,
    preserved_coords: impl IntoIterator<Item = (u32, u32)>,
) -> String {
    let mut coordinates = cells.keys().copied().collect::<Vec<_>>();
    coordinates.extend(preserved_coords);

    let Some(&(mut min_row, mut min_col)) = coordinates.first() else {
        return "A1".to_string();
    };
    let (mut max_row, mut max_col) = (min_row, min_col);

    for (row, col) in coordinates {
        min_row = min_row.min(row);
        min_col = min_col.min(col);
        max_row = max_row.max(row);
        max_col = max_col.max(col);
    }

    if min_row == max_row && min_col == max_col {
        return cell_reference(min_row, min_col);
    }

    format!(
        "{}:{}",
        cell_reference(min_row, min_col),
        cell_reference(max_row, max_col)
    )
}

pub(crate) fn cell_reference(row: u32, col: u32) -> String {
    let mut col_index = col;
    let mut label = String::new();
    while col_index > 0 {
        let remainder = ((col_index - 1) % 26) as u8;
        label.insert(0, (b'A' + remainder) as char);
        col_index = (col_index - 1) / 26;
    }
    format!("{label}{row}")
}

/// The start of a cell's `<t>` element.
fn text_tag<'a>(name: &'a str, text: &str) -> BytesStart<'a> {
    let mut tag = BytesStart::new(name);
    if text_needs_space_preserved(text) {
        tag.push_attribute(("xml:space", "preserve"));
    }
    tag
}

const KNOWN_CELL_TYPES: [&str; 7] = ["b", "d", "e", "inlineStr", "n", "s", "str"];

fn validate_cell_type(
    cell_type: Option<&str>,
    worksheet_part_uri: &str,
    reference: &str,
) -> OmResult<()> {
    match cell_type {
        None => Ok(()),
        Some(cell_type) if KNOWN_CELL_TYPES.contains(&cell_type) => Ok(()),
        Some(cell_type) => Err(OmError::parse(format!(
            "{worksheet_part_uri}: cell {reference} has unknown cell type: {cell_type}"
        ))),
    }
}

fn begin_cell_value_element(
    row: u32,
    col: u32,
    value: &mut Option<String>,
    worksheet_part_uri: &str,
) -> OmResult<()> {
    if value.is_some() {
        return Err(OmError::parse(format!(
            "{worksheet_part_uri}: cell {} declares more than one value element",
            cell_reference(row, col)
        )));
    }
    *value = Some(String::new());
    Ok(())
}

/// Maps one parsed `c` element onto the typed value channel.
///
/// A cell without a `v`/`is` child has no value regardless of its `t` attribute. A present `v`
/// element is interpreted by the declared type, every lexical failure carries worksheet-part and
/// cell context, and `str` is the only type whose empty lexical is itself a value.
fn resolve_cell_value(
    cell_type: Option<&str>,
    value: Option<String>,
    inline: Option<CellValue>,
    shared_strings: &[CellValue],
    worksheet_part_uri: &str,
    row: u32,
    col: u32,
) -> OmResult<CellValue> {
    let context = || format!("{worksheet_part_uri}: cell {}", cell_reference(row, col));
    if cell_type == Some("inlineStr") {
        if value.is_some() {
            return Err(OmError::parse(format!(
                "{} is an inline string cell but declares a value element",
                context()
            )));
        }
        return Ok(inline.unwrap_or(CellValue::Blank));
    }
    let Some(lexical) = value else {
        return Ok(CellValue::Blank);
    };
    if lexical.is_empty() && cell_type != Some("str") {
        return Err(OmError::parse(format!(
            "{} has an empty value lexical for cell type {}",
            context(),
            cell_type.unwrap_or("n")
        )));
    }
    match cell_type {
        Some("b") => CellValue::parse_boolean_lexical(&lexical)
            .map(CellValue::Bool)
            .ok_or_else(|| {
                OmError::parse(format!(
                    "{} has invalid boolean value lexical: {lexical}",
                    context()
                ))
            }),
        Some("e") => Ok(CellValue::Error(parse_cell_error(&lexical))),
        Some("d") => IsoDateTime::parse(&lexical)
            .map(CellValue::IsoDateTime)
            .map_err(|error| OmError::parse(format!("{} {}", context(), error.message))),
        Some("s") => {
            let index = lexical.parse::<usize>().map_err(|_| {
                OmError::parse(format!(
                    "{} has invalid shared string index: {lexical}",
                    context()
                ))
            })?;
            shared_strings.get(index).cloned().ok_or_else(|| {
                OmError::parse(format!(
                    "{} shared string index out of range: {index}",
                    context()
                ))
            })
        }
        Some("str") => Ok(CellValue::Text(decode_cell_text(lexical))),
        None | Some("n") => CellValue::parse_number_lexical(&lexical)
            .map(CellValue::Number)
            .map_err(|error| OmError::parse(format!("{} {}", context(), error.message))),
        Some(other) => Err(OmError::parse(format!(
            "{} has unknown cell type: {other}",
            context()
        ))),
    }
}

pub(crate) fn parse_cell_error(value: &str) -> CellError {
    CellError::from_lexical(value)
}

pub(crate) fn format_cell_error(value: &CellError) -> &str {
    value.as_lexical_str()
}
