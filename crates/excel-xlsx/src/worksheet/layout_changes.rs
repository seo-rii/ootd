//! Writes the rows, columns, merges, and filters that a worksheet's model changed into its XML.
//!
//! The cell rewriter leaves these as the source has them, moved by structural edits. This pass runs
//! on its output and touches only what the model marks as changed.

use super::super::xml_error;
use super::super::xml_tree::{parse_root, replace_spans, with_attributes};
use super::cells::{default_column_width, rect_reference};
use super::conditional_formats::write_conditional_formats;
use super::extensions::extension_edit;
use super::filters::write_worksheet_filters;
use super::sparklines::write_sparklines;
use super::validations::write_validations;
use excel_model::{ColumnLayout, WorksheetData};
use office_common::{ExcelLimits, OmError, OmResult, StyleId};
use quick_xml::Reader;
use quick_xml::events::Event;
use std::collections::BTreeSet;
use std::ops::Range;

/// The width of a column in a sheet that states none, in characters with padding.
const DEFAULT_COLUMN_WIDTH: f64 = 9.140625;

/// The height of a row in a sheet that states none, in points.
pub const DEFAULT_ROW_HEIGHT: f64 = 15.0;

/// The elements that come before `mergeCells` in a worksheet.
const BEFORE_MERGES: [&[u8]; 9] = [
    b"sheetData",
    b"sheetCalcPr",
    b"sheetProtection",
    b"protectedRanges",
    b"scenarios",
    b"autoFilter",
    b"sortState",
    b"dataConsolidate",
    b"customSheetViews",
];

/// Spans of the source and what replaces them.
pub(super) type Edits = Vec<(Range<usize>, Vec<u8>)>;

pub(crate) struct Child {
    pub(crate) local_name: Vec<u8>,
    pub(crate) open: Range<usize>,
    pub(crate) span: Range<usize>,
}

/// The edit that puts an element in the place of the old one, or after the elements that come
/// before it. An empty `element` takes the old one out.
pub(super) fn child_edit(
    children: &[Child],
    name: &[u8],
    before: &[&[u8]],
    element: Vec<u8>,
) -> Option<(Range<usize>, Vec<u8>)> {
    let old = children.iter().find(|child| child.local_name == name);
    let span = match old {
        Some(old) => old.span.clone(),
        None if element.is_empty() => return None,
        None => {
            let end = children
                .iter()
                .filter(|child| before.contains(&child.local_name.as_slice()))
                .map(|child| child.span.end)
                .max()?;
            end..end
        }
    };
    Some((span, element))
}

/// The children of the root element.
pub(crate) fn worksheet_children(xml: &[u8]) -> OmResult<Vec<Child>> {
    let mut reader = Reader::from_reader(xml);
    let mut children = Vec::new();
    let mut is_inside = false;
    loop {
        let start = position(&reader);
        match reader.read_event().map_err(xml_error)? {
            Event::Start(_) if !is_inside => is_inside = true,
            Event::Start(element) => {
                let open = start..position(&reader);
                reader.read_to_end(element.name()).map_err(xml_error)?;
                children.push(Child {
                    local_name: element.local_name().as_ref().to_vec(),
                    open,
                    span: start..position(&reader),
                });
            }
            Event::Empty(element) if is_inside => children.push(Child {
                local_name: element.local_name().as_ref().to_vec(),
                open: start..position(&reader),
                span: start..position(&reader),
            }),
            Event::End(_) | Event::Eof => return Ok(children),
            _ => {}
        }
    }
}

fn position(reader: &Reader<&[u8]>) -> usize {
    usize::try_from(reader.buffer_position()).unwrap_or(usize::MAX)
}

/// The worksheet XML with the model's changes to rows, columns, and merges.
pub(crate) fn write_layout_changes(xml: Vec<u8>, worksheet: &WorksheetData) -> OmResult<Vec<u8>> {
    let changes = &worksheet.layout_changes;
    if changes.is_empty() {
        return Ok(xml);
    }
    let children = worksheet_children(&xml)?;
    let sheet_data = children
        .iter()
        .find(|child| child.local_name == b"sheetData")
        .ok_or_else(|| OmError::invalid_state("worksheet XML has no sheetData"))?;
    // The names of new elements take the prefix that `sheetData` has.
    let name = &xml[sheet_data.open.start + 1..sheet_data.open.end];
    let prefix = name
        .windows(b"sheetData".len())
        .position(|part| part == b"sheetData")
        .map_or("", |end| std::str::from_utf8(&name[..end]).unwrap_or(""));
    let mut edits = Vec::new();
    if changes.sheet_format {
        let format = worksheet.structural_owners.sheet_format;
        let old = children
            .iter()
            .find(|child| child.local_name == b"sheetFormatPr");
        let new = format!("<{prefix}sheetFormatPr/>");
        let (span, tag) = match old {
            Some(old) => (old.open.clone(), &xml[old.open.clone()]),
            None => {
                let start = children
                    .iter()
                    .find(|child| child.local_name == b"cols")
                    .unwrap_or(sheet_data)
                    .span
                    .start;
                (start..start, new.as_bytes())
            }
        };
        let height = format.row_height.unwrap_or(DEFAULT_ROW_HEIGHT);
        let tag = with_attributes(
            tag,
            &[
                ("defaultRowHeight", Some(height.to_string())),
                ("customHeight", flag(format.custom_height)),
                ("zeroHeight", flag(format.rows_hidden)),
            ],
        )?;
        edits.push((span, tag));
    }
    if changes.columns {
        let old = children.iter().find(|child| child.local_name == b"cols");
        let columns = columns_xml(&xml, old, worksheet, prefix)?;
        let span = old.map_or(sheet_data.open.start..sheet_data.open.start, |old| {
            old.span.clone()
        });
        edits.push((span, columns));
    }
    if !changes.rows.is_empty() {
        change_rows(&xml, sheet_data, worksheet, prefix, &mut edits)?;
    }
    // An element that is added goes before the merges, which come later in the worksheet.
    write_worksheet_filters(&xml, &children, worksheet, prefix, &mut edits)?;
    if changes.merges {
        let merges = &worksheet.structural_owners.merged_ranges;
        let mut element = Vec::new();
        if !merges.is_empty() {
            element.extend(format!("<{prefix}mergeCells count=\"{}\">", merges.len()).bytes());
            for merge in merges {
                element.extend(
                    format!("<{prefix}mergeCell ref=\"{}\"/>", rect_reference(merge)).bytes(),
                );
            }
            element.extend(format!("</{prefix}mergeCells>").bytes());
        }
        edits.extend(child_edit(
            &children,
            b"mergeCells",
            &BEFORE_MERGES,
            element,
        ));
    }
    // Extensions that are added keep this order. New elements that go to the same place do, too.
    let extensions = [
        write_conditional_formats(&children, worksheet, prefix, &mut edits)?,
        write_validations(&xml, &children, worksheet, prefix, &mut edits)?,
        write_sparklines(&xml, &children, worksheet),
    ];
    let extensions = extensions.into_iter().flatten().collect::<Vec<_>>();
    if !extensions.is_empty() {
        edits.extend(extension_edit(&xml, &children, prefix, &extensions)?);
    }
    Ok(replace_spans(&xml, edits))
}

/// The declaration that a new element with an `r:id` needs, or nothing where the worksheet has it.
pub(super) fn relationships_declaration(
    xml: &[u8],
    children: &[Child],
    relationships_namespace: &str,
) -> String {
    let declaration = format!(" xmlns:r=\"{relationships_namespace}\"");
    let root = &xml[..children.first().map_or(xml.len(), |first| first.span.start)];
    if String::from_utf8_lossy(root).contains(&declaration) {
        String::new()
    } else {
        declaration
    }
}

/// The worksheet XML with these relationships as its list of tables.
pub(super) fn replace_table_parts(
    xml: &[u8],
    ids: &[String],
    relationships_namespace: &str,
) -> OmResult<Vec<u8>> {
    let children = worksheet_children(xml)?;
    let old = children
        .iter()
        .find(|child| child.local_name == b"tableParts");
    let last = children
        .last()
        .ok_or_else(|| OmError::invalid_state("worksheet XML has no sheetData"))?;
    let span = match old {
        Some(old) => old.span.clone(),
        // Only extensions come after the list of tables.
        None => {
            let place = children
                .iter()
                .find(|child| child.local_name == b"extLst")
                .map_or(last.span.end, |extensions| extensions.span.start);
            place..place
        }
    };
    let mut element = Vec::new();
    if !ids.is_empty() {
        let prefix = String::from_utf8_lossy(&crate::xml::root_element_prefix(xml)).into_owned();
        let declaration = relationships_declaration(xml, &children, relationships_namespace);
        element
            .extend(format!("<{prefix}tableParts{declaration} count=\"{}\">", ids.len()).bytes());
        for id in ids {
            let id = quick_xml::escape::escape(id.as_str());
            element.extend(format!("<{prefix}tablePart r:id=\"{id}\"/>").bytes());
        }
        element.extend(format!("</{prefix}tableParts>").bytes());
    }
    Ok(replace_spans(xml, vec![(span, element)]))
}

/// Changes the start tags of changed rows and adds the rows that the sheet does not have.
fn change_rows(
    xml: &[u8],
    sheet_data: &Child,
    worksheet: &WorksheetData,
    prefix: &str,
    edits: &mut Edits,
) -> OmResult<()> {
    let mut changed = worksheet.layout_changes.rows.iter().copied().peekable();
    let rows_hidden = worksheet.structural_owners.sheet_format.rows_hidden;
    let new_row = |row: u32| -> OmResult<Vec<u8>> {
        let attributes = row_attributes(worksheet, row);
        // A row that states nothing needs no element, unless rows without one are hidden.
        if attributes.iter().all(|(_, value)| value.is_none()) && !rows_hidden {
            return Ok(Vec::new());
        }
        with_attributes(
            format!("<{prefix}row r=\"{row}\"/>").as_bytes(),
            &attributes,
        )
    };
    let is_empty = sheet_data.open == sheet_data.span;
    if !is_empty {
        let content = &xml[sheet_data.open.end..sheet_data.span.end];
        let mut reader = Reader::from_reader(content);
        reader.config_mut().allow_unmatched_ends = true;
        loop {
            let start = sheet_data.open.end + position(&reader);
            let (element, is_open) = match reader.read_event().map_err(xml_error)? {
                Event::Start(element) => (element, true),
                Event::Empty(element) => (element, false),
                Event::End(_) => {
                    let mut added = Vec::new();
                    for row in changed.by_ref() {
                        added.extend(new_row(row)?);
                    }
                    edits.push((start..start, added));
                    return Ok(());
                }
                Event::Eof => return Ok(()),
                _ => continue,
            };
            let end = sheet_data.open.end + position(&reader);
            let row = element
                .try_get_attribute("r")
                .map_err(xml_error)?
                .and_then(|value| std::str::from_utf8(&value.value).ok()?.parse::<u32>().ok())
                .ok_or_else(|| OmError::invalid_state("a worksheet row has no number"))?;
            let mut added = Vec::new();
            while let Some(missing) = changed.next_if(|changed| *changed < row) {
                added.extend(new_row(missing)?);
            }
            if !added.is_empty() {
                edits.push((start..start, added));
            }
            if changed.next_if_eq(&row).is_some() {
                let tag = with_attributes(&xml[start..end], &row_attributes(worksheet, row))?;
                edits.push((start..end, tag));
            }
            if is_open {
                reader.read_to_end(element.name()).map_err(xml_error)?;
            }
        }
    }
    let mut element = xml[sheet_data.open.start..sheet_data.open.end - 1].to_vec();
    while element
        .last()
        .is_some_and(|byte| matches!(byte, b'/' | b' '))
    {
        element.pop();
    }
    element.push(b'>');
    for row in changed {
        element.extend(new_row(row)?);
    }
    element.extend(format!("</{prefix}sheetData>").bytes());
    edits.push((sheet_data.open.clone(), element));
    Ok(())
}

fn flag(value: bool) -> Option<String> {
    value.then(|| "1".to_string())
}

/// The attributes of a row that the model decides, absent ones included.
fn row_attributes(worksheet: &WorksheetData, row: u32) -> [(&'static str, Option<String>); 5] {
    let owners = &worksheet.structural_owners;
    let style = owners.row_styles.get(&row);
    let layout = owners.row_layouts.get(&row).copied().unwrap_or_default();
    [
        ("s", style.map(|style| style.0.to_string())),
        ("customFormat", flag(style.is_some())),
        ("ht", layout.height.map(|height| height.to_string())),
        ("hidden", flag(layout.hidden)),
        ("customHeight", flag(layout.custom_height)),
    ]
}

/// The `cols` element: what the source says about each column, with the model's style, width, and
/// visibility.
fn columns_xml(
    xml: &[u8],
    old: Option<&Child>,
    worksheet: &WorksheetData,
    prefix: &str,
) -> OmResult<Vec<u8>> {
    let owners = &worksheet.structural_owners;
    let mut sources = Vec::new();
    if let Some(old) = old {
        let content = &xml[old.span.clone()];
        let root = parse_root(content, |name| name == b"col")?;
        for column in root.into_iter().flat_map(|root| root.children) {
            let tag = &content[column.span];
            let bound = |name: &str| -> OmResult<Option<u32>> {
                let mut reader = Reader::from_reader(tag);
                let (Event::Start(element) | Event::Empty(element)) =
                    reader.read_event().map_err(xml_error)?
                else {
                    return Ok(None);
                };
                Ok(element
                    .try_get_attribute(name)
                    .map_err(xml_error)?
                    .and_then(|value| std::str::from_utf8(&value.value).ok()?.parse().ok()))
            };
            if let (Some(first), Some(last)) = (bound("min")?, bound("max")?) {
                sources.push((first, last, tag));
            }
        }
    }
    let mut starts = BTreeSet::new();
    let ranges = sources
        .iter()
        .map(|(first, last, _)| (*first, *last))
        .chain(
            owners
                .column_styles
                .iter()
                .map(|(range, _)| (range.col_first, range.col_last)),
        )
        .chain(
            owners
                .column_layouts
                .iter()
                .map(|(range, _)| (range.col_first, range.col_last)),
        );
    for (first, last) in ranges {
        starts.extend([first, last.saturating_add(1)]);
    }
    let starts = starts.into_iter().collect::<Vec<_>>();
    // Each span of columns with what the source, the style, and the layout say about it.
    type Column<'a> = (Option<&'a [u8]>, Option<StyleId>, Option<ColumnLayout>);
    let mut spans = Vec::<(u32, u32, Column<'_>)>::new();
    for (index, &first) in starts.iter().enumerate() {
        let last = starts
            .get(index + 1)
            .map_or(first, |next| next - 1)
            .min(ExcelLimits::MAX_COLUMN_INDEX);
        if first > last {
            continue;
        }
        let covers = |range: (u32, u32)| (range.0..=range.1).contains(&first);
        let column = (
            sources
                .iter()
                .find(|(first, last, _)| covers((*first, *last)))
                .map(|(_, _, tag)| *tag),
            owners
                .column_styles
                .iter()
                .find(|(range, _)| covers((range.col_first, range.col_last)))
                .map(|(_, style)| *style),
            owners
                .column_layouts
                .iter()
                .find(|(range, _)| covers((range.col_first, range.col_last)))
                .map(|(_, layout)| *layout),
        );
        if column == (None, None, None) {
            continue;
        }
        match spans.last_mut() {
            Some((_, end, previous)) if *end + 1 == first && *previous == column => *end = last,
            _ => spans.push((first, last, column)),
        }
    }
    if spans.is_empty() {
        return Ok(Vec::new());
    }
    let mut output = format!("<{prefix}cols>").into_bytes();
    for (first, last, (source, style, layout)) in spans {
        let layout = layout.unwrap_or_default();
        let new = format!("<{prefix}col min=\"{first}\" max=\"{last}\"/>");
        // A column that states anything needs a width, or readers take it for none.
        let width = layout
            .width
            .or(default_column_width(&owners.sheet_format))
            .unwrap_or(DEFAULT_COLUMN_WIDTH);
        let mut column = with_attributes(
            source.unwrap_or(new.as_bytes()),
            &[
                ("min", Some(first.to_string())),
                ("max", Some(last.to_string())),
                ("width", Some(width.to_string())),
                ("style", style.map(|style| style.0.to_string())),
                ("hidden", flag(layout.hidden)),
                ("bestFit", flag(layout.best_fit)),
                ("customWidth", flag(layout.custom_width)),
            ],
        )?;
        // The source may close a column with an end tag.
        if !column.ends_with(b"/>") {
            column.insert(column.len() - 1, b'/');
        }
        output.extend(column);
    }
    output.extend(format!("</{prefix}cols>").bytes());
    Ok(output)
}

#[cfg(test)]
mod tests {
    use super::*;
    use excel_model::{RowLayout, SheetFormat};
    use office_common::Rect;
    use std::collections::BTreeMap;

    fn columns(first: u32, last: u32) -> Rect {
        Rect {
            row_first: 1,
            row_last: ExcelLimits::MAX_ROW_INDEX,
            col_first: first,
            col_last: last,
        }
    }

    fn write(xml: &str, worksheet: &WorksheetData) -> String {
        String::from_utf8(write_layout_changes(xml.as_bytes().to_vec(), worksheet).unwrap())
            .unwrap()
    }

    #[test]
    fn only_changed_rows_are_written_and_missing_ones_are_added_in_order() {
        let mut worksheet = WorksheetData::default();
        worksheet.structural_owners.row_styles = BTreeMap::from([(2, StyleId(3)), (9, StyleId(4))]);
        worksheet.structural_owners.row_layouts = BTreeMap::from([
            (
                4,
                RowLayout {
                    height: Some(20.5),
                    custom_height: true,
                    hidden: true,
                },
            ),
            (
                5,
                RowLayout {
                    height: Some(1.0),
                    ..RowLayout::default()
                },
            ),
        ]);
        worksheet.layout_changes.rows = BTreeSet::from([1, 2, 4, 9]);
        assert_eq!(
            write(
                r#"<x:worksheet><x:sheetData><x:row r="1" ht="9" x:q="a&amp;b" hidden="1"><x:c r="A1"/></x:row><x:row r="5" ht="7"/></x:sheetData></x:worksheet>"#,
                &worksheet
            ),
            r#"<x:worksheet><x:sheetData><x:row r="1" x:q="a&amp;b"><x:c r="A1"/></x:row><x:row r="2" s="3" customFormat="1"/><x:row r="4" ht="20.5" hidden="1" customHeight="1"/><x:row r="5" ht="7"/><x:row r="9" s="4" customFormat="1"/></x:sheetData></x:worksheet>"#
        );
        worksheet.layout_changes.rows = BTreeSet::from([1, 2]);
        assert_eq!(
            write("<worksheet><sheetData/></worksheet>", &worksheet),
            r#"<worksheet><sheetData><row r="2" s="3" customFormat="1"/></sheetData></worksheet>"#
        );
        // Where rows start hidden, a row shows by having an element.
        worksheet.structural_owners.sheet_format = SheetFormat {
            rows_hidden: true,
            ..SheetFormat::default()
        };
        worksheet.layout_changes.rows = BTreeSet::from([1]);
        assert_eq!(
            write("<worksheet><sheetData/></worksheet>", &worksheet),
            r#"<worksheet><sheetData><row r="1"/></sheetData></worksheet>"#
        );
    }

    #[test]
    fn the_format_of_every_row_is_written_before_the_columns() {
        let mut worksheet = WorksheetData::default();
        worksheet
            .change_row_layouts(1, ExcelLimits::MAX_ROW_INDEX, |layout| {
                layout.height = Some(30.0);
                layout.custom_height = true;
            })
            .expect("row heights");
        assert_eq!(
            write("<worksheet><cols/><sheetData/></worksheet>", &worksheet),
            r#"<worksheet><sheetFormatPr defaultRowHeight="30" customHeight="1"/><cols/><sheetData/></worksheet>"#
        );
        assert_eq!(
            write(
                r#"<worksheet><sheetFormatPr baseColWidth="9" defaultRowHeight="15" zeroHeight="1"/><sheetData/></worksheet>"#,
                &worksheet
            ),
            r#"<worksheet><sheetFormatPr baseColWidth="9" defaultRowHeight="30" customHeight="1"/><sheetData/></worksheet>"#
        );
    }

    #[test]
    fn changed_columns_split_the_source_ones_and_keep_what_they_say() {
        let mut worksheet = WorksheetData::default();
        worksheet.structural_owners.column_styles = vec![(columns(3, 6), StyleId(2))];
        worksheet.structural_owners.column_layouts = vec![(
            columns(2, 4),
            ColumnLayout {
                width: Some(12.5),
                custom_width: true,
                ..ColumnLayout::default()
            },
        )];
        worksheet.layout_changes.columns = true;
        assert_eq!(
            write(
                r#"<worksheet><cols><col min="2" max="4" width="12.5" customWidth="1" outlineLevel="1"></col></cols><sheetData/></worksheet>"#,
                &worksheet
            ),
            concat!(
                r#"<worksheet><cols><col min="2" max="2" width="12.5" customWidth="1" outlineLevel="1"/>"#,
                r#"<col min="3" max="4" width="12.5" customWidth="1" outlineLevel="1" style="2"/>"#,
                r#"<col min="5" max="6" width="9.140625" style="2"/></cols><sheetData/></worksheet>"#
            )
        );
        let empty = WorksheetData {
            layout_changes: worksheet.layout_changes.clone(),
            ..WorksheetData::default()
        };
        assert_eq!(
            write("<worksheet><sheetData/></worksheet>", &empty),
            "<worksheet><sheetData/></worksheet>"
        );
    }

    #[test]
    fn merges_are_written_from_the_model_in_schema_order() {
        let mut worksheet = WorksheetData::default();
        worksheet.structural_owners.merged_ranges = vec![Rect {
            row_first: 1,
            row_last: 2,
            col_first: 1,
            col_last: 3,
        }];
        worksheet.layout_changes.merges = true;
        assert_eq!(
            write(
                r#"<worksheet><sheetData/><autoFilter ref="A9:B9"/><pageMargins left="1"/></worksheet>"#,
                &worksheet
            ),
            r#"<worksheet><sheetData/><autoFilter ref="A9:B9"/><mergeCells count="1"><mergeCell ref="A1:C2"/></mergeCells><pageMargins left="1"/></worksheet>"#
        );
        worksheet.structural_owners.merged_ranges.clear();
        assert_eq!(
            write(
                r#"<worksheet><sheetData/><mergeCells count="1"><mergeCell ref="A1:C2"/></mergeCells></worksheet>"#,
                &worksheet
            ),
            "<worksheet><sheetData/></worksheet>"
        );
    }
}
