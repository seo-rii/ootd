//! What a worksheet part says besides its cells: rows and columns with their formats, merged cells,
//! and the tables it names.

use std::collections::BTreeSet;

use excel_model::{ColumnLayout, RowLayout, SheetFormat, WorksheetStructuralOwners};
use office_common::{OmError, OmResult, Rect, StyleId};
use quick_xml::encoding::Decoder;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{NamespaceResolver, ResolveResult};

use super::cells::{EXCEL_MAX_COLUMN_INDEX, EXCEL_MAX_ROW_INDEX, is_true, parse_bounded_a1_rect};
use crate::dialect::{
    STRICT_OFFICE_DOCUMENT_RELATIONSHIPS_NAMESPACE, STRICT_SPREADSHEETML_NAMESPACE,
    TRANSITIONAL_OFFICE_DOCUMENT_RELATIONSHIPS_NAMESPACE,
};
use crate::xml::{decode_general_reference, namespaced_attribute_is, unqualified_attribute_is};
use crate::xml_error;

/// Takes in the events of a worksheet part, which has far more cells than anything else, while the
/// same events give the cells.
pub(super) struct StructureReader<'a> {
    spreadsheet_namespace: &'a str,
    part_uri: &'a str,
    owners: WorksheetStructuralOwners,
    element_depth: usize,
    sheet_data_depth: Option<usize>,
    row_depth: Option<usize>,
    current_row_metadata: Option<(u32, bool)>,
    cols_depth: Option<usize>,
    merge_cells_depth: Option<usize>,
    table_parts_depth: Option<usize>,
    seen_table_relationship_ids: BTreeSet<String>,
    seen_row_indices: BTreeSet<u32>,
}

impl<'a> StructureReader<'a> {
    pub(super) fn new(spreadsheet_namespace: &'a str, part_uri: &'a str) -> Self {
        Self {
            spreadsheet_namespace,
            part_uri,
            owners: WorksheetStructuralOwners::default(),
            element_depth: 0,
            sheet_data_depth: None,
            row_depth: None,
            current_row_metadata: None,
            cols_depth: None,
            merge_cells_depth: None,
            table_parts_depth: None,
            seen_table_relationship_ids: BTreeSet::new(),
            seen_row_indices: BTreeSet::new(),
        }
    }

    /// The row that the events are in.
    pub(super) fn row(&self) -> Option<u32> {
        self.current_row_metadata.map(|(row, _)| row)
    }

    pub(super) fn finish(self) -> WorksheetStructuralOwners {
        self.owners
    }

    pub(super) fn read(
        &mut self,
        namespace: &ResolveResult<'_>,
        event: &Event<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
    ) -> OmResult<()> {
        let part_uri = self.part_uri;
        // What is inside of a cell is for the reader of the cells.
        if self
            .row_depth
            .is_some_and(|depth| self.element_depth > depth)
        {
            match event {
                Event::Start(_) => self.element_depth += 1,
                Event::End(_) => self.element_depth -= 1,
                Event::GeneralRef(reference) => {
                    decode_general_reference(reference, part_uri)?;
                }
                _ => {}
            }
            return Ok(());
        }
        let has_namespace = matches!(
            namespace,
            ResolveResult::Bound(found) if found.as_ref() == self.spreadsheet_namespace.as_bytes()
        );
        match event {
            Event::Start(element) => {
                let is = |name: &[u8]| has_namespace && element.local_name().as_ref() == name;
                let is_merge_cells = is(b"mergeCells");
                let is_table_parts = is(b"tableParts");
                let is_sheet_data = is(b"sheetData");
                let is_cols = is(b"cols");
                if self.element_depth == 1 && element.local_name().as_ref() == b"sheetFormatPr" {
                    self.owners.sheet_format = parse_sheet_format(element)?;
                }
                if self.element_depth == 1 && is_sheet_data {
                    self.sheet_data_depth = Some(self.element_depth + 1);
                } else if self.element_depth == 1 && is_cols {
                    self.cols_depth = Some(self.element_depth + 1);
                } else if self.sheet_data_depth == Some(self.element_depth) && is(b"row") {
                    let (row_index, has_metadata, style, layout) =
                        self.parse_row_metadata(element, decoder)?;
                    self.owners
                        .row_styles
                        .extend(style.map(|style| (row_index, style)));
                    if layout != RowLayout::default() || self.owners.sheet_format.rows_hidden {
                        self.owners.row_layouts.insert(row_index, layout);
                    }
                    if !self.seen_row_indices.insert(row_index) {
                        return Err(OmError::parse(format!(
                            "{part_uri}: duplicate worksheet row index: {row_index}"
                        )));
                    }
                    self.row_depth = Some(self.element_depth + 1);
                    self.current_row_metadata = Some((row_index, has_metadata));
                } else if self.row_depth == Some(self.element_depth) {
                    if !is(b"c")
                        && let Some((_, has_metadata)) = self.current_row_metadata.as_mut()
                    {
                        *has_metadata = true;
                    }
                } else if self.cols_depth == Some(self.element_depth) && is(b"col") {
                    let (range, style, layout) =
                        self.parse_column_metadata_range(element, decoder)?;
                    self.owners.column_metadata_ranges.push(range);
                    self.owners
                        .column_styles
                        .extend(style.map(|style| (range, style)));
                    if layout != ColumnLayout::default() {
                        self.owners.column_layouts.push((range, layout));
                    }
                } else if self.element_depth == 1 && is_merge_cells {
                    self.merge_cells_depth = Some(self.element_depth + 1);
                } else if self.element_depth == 1 && is_table_parts {
                    self.table_parts_depth = Some(self.element_depth + 1);
                } else if self.table_parts_depth == Some(self.element_depth) && is(b"tablePart") {
                    let relationship_id =
                        self.parse_table_relationship_id(element, resolver, decoder)?;
                    if !self
                        .seen_table_relationship_ids
                        .insert(relationship_id.clone())
                    {
                        return Err(OmError::parse(format!(
                            "{part_uri}: duplicate worksheet tablePart relationship ID: {relationship_id}"
                        )));
                    }
                    self.owners.table_relationship_ids.push(relationship_id);
                } else if self.merge_cells_depth == Some(self.element_depth) && is(b"mergeCell") {
                    self.owners
                        .merged_ranges
                        .push(self.parse_merged_range(element, decoder)?);
                }
                self.element_depth += 1;
            }
            Event::Empty(element) => {
                let is = |name: &[u8]| has_namespace && element.local_name().as_ref() == name;
                if self.element_depth == 1 && element.local_name().as_ref() == b"sheetFormatPr" {
                    self.owners.sheet_format = parse_sheet_format(element)?;
                }
                if self.sheet_data_depth == Some(self.element_depth) && is(b"row") {
                    let (row_index, has_metadata, style, layout) =
                        self.parse_row_metadata(element, decoder)?;
                    self.owners
                        .row_styles
                        .extend(style.map(|style| (row_index, style)));
                    if layout != RowLayout::default() || self.owners.sheet_format.rows_hidden {
                        self.owners.row_layouts.insert(row_index, layout);
                    }
                    if !self.seen_row_indices.insert(row_index) {
                        return Err(OmError::parse(format!(
                            "{part_uri}: duplicate worksheet row index: {row_index}"
                        )));
                    }
                    if has_metadata {
                        self.owners.row_metadata_ranges.push(Rect {
                            row_first: row_index,
                            row_last: row_index,
                            col_first: 1,
                            col_last: EXCEL_MAX_COLUMN_INDEX,
                        });
                    }
                } else if self.row_depth == Some(self.element_depth) {
                    if !is(b"c")
                        && let Some((_, has_metadata)) = self.current_row_metadata.as_mut()
                    {
                        *has_metadata = true;
                    }
                } else if self.cols_depth == Some(self.element_depth) && is(b"col") {
                    let (range, style, layout) =
                        self.parse_column_metadata_range(element, decoder)?;
                    self.owners.column_metadata_ranges.push(range);
                    self.owners
                        .column_styles
                        .extend(style.map(|style| (range, style)));
                    if layout != ColumnLayout::default() {
                        self.owners.column_layouts.push((range, layout));
                    }
                } else if self.table_parts_depth == Some(self.element_depth) && is(b"tablePart") {
                    let relationship_id =
                        self.parse_table_relationship_id(element, resolver, decoder)?;
                    if !self
                        .seen_table_relationship_ids
                        .insert(relationship_id.clone())
                    {
                        return Err(OmError::parse(format!(
                            "{part_uri}: duplicate worksheet tablePart relationship ID: {relationship_id}"
                        )));
                    }
                    self.owners.table_relationship_ids.push(relationship_id);
                } else if self.merge_cells_depth == Some(self.element_depth) && is(b"mergeCell") {
                    self.owners
                        .merged_ranges
                        .push(self.parse_merged_range(element, decoder)?);
                }
            }
            Event::Text(text) => {
                if self.row_depth == Some(self.element_depth)
                    && let Some((_, has_metadata)) = self.current_row_metadata.as_mut()
                    && !text.xml_content().map_err(xml_error)?.trim().is_empty()
                {
                    *has_metadata = true;
                }
            }
            Event::CData(text) => {
                if self.row_depth == Some(self.element_depth)
                    && let Some((_, has_metadata)) = self.current_row_metadata.as_mut()
                    && !text.xml_content().map_err(xml_error)?.trim().is_empty()
                {
                    *has_metadata = true;
                }
            }
            Event::GeneralRef(reference) => {
                decode_general_reference(reference, part_uri)?;
                if self.row_depth == Some(self.element_depth)
                    && let Some((_, has_metadata)) = self.current_row_metadata.as_mut()
                {
                    *has_metadata = true;
                }
            }
            Event::End(element) => {
                let is = |name: &[u8]| has_namespace && element.local_name().as_ref() == name;
                if self.row_depth == Some(self.element_depth) && is(b"row") {
                    let (row_index, has_metadata) =
                        self.current_row_metadata.take().ok_or_else(|| {
                            OmError::parse(format!(
                                "{part_uri}: worksheet row metadata state is incomplete"
                            ))
                        })?;
                    if has_metadata {
                        self.owners.row_metadata_ranges.push(Rect {
                            row_first: row_index,
                            row_last: row_index,
                            col_first: 1,
                            col_last: EXCEL_MAX_COLUMN_INDEX,
                        });
                    }
                    self.row_depth = None;
                }
                if self.sheet_data_depth == Some(self.element_depth) && is(b"sheetData") {
                    self.sheet_data_depth = None;
                }
                if self.cols_depth == Some(self.element_depth) && is(b"cols") {
                    self.cols_depth = None;
                }
                if self.merge_cells_depth == Some(self.element_depth) && is(b"mergeCells") {
                    self.merge_cells_depth = None;
                }
                if self.table_parts_depth == Some(self.element_depth) && is(b"tableParts") {
                    self.table_parts_depth = None;
                }
                self.element_depth = self.element_depth.saturating_sub(1);
            }
            _ => {
                if self.row_depth == Some(self.element_depth)
                    && let Some((_, has_metadata)) = self.current_row_metadata.as_mut()
                {
                    *has_metadata = true;
                }
            }
        }
        Ok(())
    }

    fn parse_merged_range(&self, element: &BytesStart<'_>, decoder: Decoder) -> OmResult<Rect> {
        let part_uri = self.part_uri;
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
                "{part_uri}: worksheet mergeCell is missing an A1 range reference"
            ))
        })?;
        parse_bounded_a1_rect(&reference, part_uri, "merged-cell")
    }

    fn parse_table_relationship_id(
        &self,
        element: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
    ) -> OmResult<String> {
        let part_uri = self.part_uri;
        let relationships_namespace =
            if self.spreadsheet_namespace == STRICT_SPREADSHEETML_NAMESPACE {
                STRICT_OFFICE_DOCUMENT_RELATIONSHIPS_NAMESPACE
            } else {
                TRANSITIONAL_OFFICE_DOCUMENT_RELATIONSHIPS_NAMESPACE
            };
        let mut relationship_id = None;
        for attr in element.attributes() {
            let attr = attr.map_err(xml_error)?;
            if namespaced_attribute_is(
                resolver,
                attr.key,
                relationships_namespace.as_bytes(),
                b"id",
            ) {
                if relationship_id.is_some() {
                    return Err(OmError::parse(format!(
                        "{part_uri}: worksheet tablePart has duplicate relationship IDs"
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
                "{part_uri}: worksheet tablePart is missing a relationship ID"
            ))
        })?;
        if relationship_id.trim().is_empty() {
            return Err(OmError::parse(format!(
                "{part_uri}: worksheet tablePart relationship ID cannot be empty"
            )));
        }
        Ok(relationship_id)
    }

    fn parse_row_metadata(
        &self,
        element: &BytesStart<'_>,
        decoder: Decoder,
    ) -> OmResult<(u32, bool, Option<StyleId>, RowLayout)> {
        let part_uri = self.part_uri;
        let mut row_index = None;
        let mut has_metadata = false;
        let mut style = None;
        let mut layout = RowLayout::default();
        let mut has_custom_format = false;
        for attr in element.attributes() {
            let attr = attr.map_err(xml_error)?;
            if unqualified_attribute_is(attr.key, b"r") {
                if row_index.is_some() {
                    return Err(OmError::parse(format!(
                        "{part_uri}: worksheet row has duplicate r attributes"
                    )));
                }
                let value = attr
                    .decode_and_unescape_value(decoder)
                    .map_err(xml_error)?
                    .into_owned();
                let parsed = value.parse::<u32>().map_err(|_| {
                    OmError::parse(format!("{part_uri}: invalid worksheet row index: {value}"))
                })?;
                if parsed == 0 || parsed > EXCEL_MAX_ROW_INDEX {
                    return Err(OmError::parse(format!(
                        "{part_uri}: invalid worksheet row index: {value}"
                    )));
                }
                row_index = Some(parsed);
            } else {
                has_metadata = true;
                if unqualified_attribute_is(attr.key, b"s") {
                    style = style_attribute(&attr.value);
                } else if unqualified_attribute_is(attr.key, b"customFormat") {
                    has_custom_format = is_true(&attr.value);
                } else if unqualified_attribute_is(attr.key, b"ht") {
                    layout.height = number_attribute(&attr.value);
                } else if unqualified_attribute_is(attr.key, b"customHeight") {
                    layout.custom_height = is_true(&attr.value);
                } else if unqualified_attribute_is(attr.key, b"hidden") {
                    layout.hidden = is_true(&attr.value);
                }
            }
        }
        let row_index = row_index.ok_or_else(|| {
            OmError::parse(format!(
                "{part_uri}: worksheet row is missing an r attribute"
            ))
        })?;
        Ok((
            row_index,
            has_metadata,
            style.filter(|_| has_custom_format),
            layout,
        ))
    }

    fn parse_column_metadata_range(
        &self,
        element: &BytesStart<'_>,
        decoder: Decoder,
    ) -> OmResult<(Rect, Option<StyleId>, ColumnLayout)> {
        let part_uri = self.part_uri;
        let mut first = None;
        let mut last = None;
        let mut style = None;
        let mut layout = ColumnLayout::default();
        for attr in element.attributes() {
            let attr = attr.map_err(xml_error)?;
            let target = if unqualified_attribute_is(attr.key, b"min") {
                &mut first
            } else if unqualified_attribute_is(attr.key, b"max") {
                &mut last
            } else {
                if unqualified_attribute_is(attr.key, b"style") {
                    style = style_attribute(&attr.value);
                } else if unqualified_attribute_is(attr.key, b"width") {
                    layout.width = number_attribute(&attr.value);
                } else if unqualified_attribute_is(attr.key, b"customWidth") {
                    layout.custom_width = is_true(&attr.value);
                } else if unqualified_attribute_is(attr.key, b"bestFit") {
                    layout.best_fit = is_true(&attr.value);
                } else if unqualified_attribute_is(attr.key, b"hidden") {
                    layout.hidden = is_true(&attr.value);
                }
                continue;
            };
            if target.is_some() {
                return Err(OmError::parse(format!(
                    "{part_uri}: worksheet column metadata has a duplicate range attribute"
                )));
            }
            let value = attr
                .decode_and_unescape_value(decoder)
                .map_err(xml_error)?
                .into_owned();
            *target = Some(value.parse::<u32>().map_err(|_| {
                OmError::parse(format!(
                    "{part_uri}: invalid worksheet column metadata range: {value}"
                ))
            })?);
        }
        let first = first.ok_or_else(|| {
            OmError::parse(format!(
                "{part_uri}: worksheet column metadata is missing min"
            ))
        })?;
        let last = last.ok_or_else(|| {
            OmError::parse(format!(
                "{part_uri}: worksheet column metadata is missing max"
            ))
        })?;
        if first == 0 || first > last || last > EXCEL_MAX_COLUMN_INDEX {
            return Err(OmError::parse(format!(
                "{part_uri}: invalid worksheet column metadata range: {first}:{last}"
            )));
        }
        let range = Rect {
            row_first: 1,
            row_last: EXCEL_MAX_ROW_INDEX,
            col_first: first,
            col_last: last,
        };
        Ok((range, style, layout))
    }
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
