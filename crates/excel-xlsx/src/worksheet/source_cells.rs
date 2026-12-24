//! Where a worksheet part has its rows and cells, so that a save keeps what it does not change.

use std::borrow::Cow;
use std::collections::BTreeMap;
use std::ops::Range;

use office_common::{OmError, OmResult, StructuralAxis, StructuralShift};
use quick_xml::NsReader;
use quick_xml::events::attributes::{Attribute, Attributes};
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::ResolveResult;

use super::cell_moves::CellMoves;
use super::cells::parse_cell_reference;
use crate::xml::xml_name_length;
use crate::xml_error;

pub(super) type CellKey = (u32, u32);

/// An element of the part.
#[derive(Debug, Clone, Copy)]
pub(super) struct Element<'a> {
    /// All of it, with its tags.
    pub(super) raw: &'a [u8],
    /// The start tag without its brackets.
    tag: &'a str,
}

impl<'a> Element<'a> {
    /// The namespace prefix of the name with its colon, or nothing.
    pub(super) fn prefix(&self) -> &'a str {
        prefix(self.tag)
    }

    pub(super) fn attributes(&self) -> impl Iterator<Item = OmResult<(&'a str, Cow<'a, str>)>> {
        let attributes = Attributes::new(self.tag, xml_name_length(self.tag.as_bytes()));
        attributes.map(|attribute| {
            let attribute = attribute.map_err(xml_error)?;
            let name = std::str::from_utf8(attribute.key.into_inner()).map_err(not_utf8)?;
            Ok((name, attribute_value(attribute)?))
        })
    }
}

/// The namespace prefix of a tag or a name with its colon, or nothing.
pub(super) fn prefix(tag: &str) -> &str {
    let name = &tag[..xml_name_length(tag.as_bytes())];
    &name[..name.find(':').map_or(0, |colon| colon + 1)]
}

fn attribute_value(attribute: Attribute<'_>) -> OmResult<Cow<'_, str>> {
    let text = match attribute.value {
        Cow::Borrowed(value) => Cow::Borrowed(std::str::from_utf8(value).map_err(not_utf8)?),
        Cow::Owned(value) => Cow::Owned(String::from_utf8(value).map_err(not_utf8)?),
    };
    if !text.contains('&') {
        return Ok(text);
    }
    let unescaped = quick_xml::escape::unescape(&text).map_err(xml_error)?;
    Ok(Cow::Owned(unescaped.into_owned()))
}

fn not_utf8(error: impl std::fmt::Display) -> OmError {
    OmError::parse(format!("worksheet source XML is not UTF-8: {error}"))
}

/// What a row has, in the order of the part.
#[derive(Debug, Clone, Copy)]
pub(super) enum RowContent<'a> {
    Cell(CellKey),
    Other(&'a [u8]),
}

/// What a cell has, in the order of the part.
#[derive(Debug, Clone, Copy)]
pub(super) enum CellContent<'a> {
    Formula(Element<'a>),
    Value,
    InlineString(&'a [u8]),
    Other(&'a [u8]),
}

#[derive(Debug, Clone)]
pub(super) struct SourceRow<'a> {
    pub(super) element: Element<'a>,
    /// Whether neither the row nor one of its cells was moved.
    pub(super) is_in_place: bool,
    /// The first and the last column that has a cell.
    pub(super) columns: Option<(u32, u32)>,
    content: Range<usize>,
}

#[derive(Debug, Clone)]
pub(super) struct SourceCell<'a> {
    pub(super) element: Element<'a>,
    /// Whether the cell was not moved, so that the element names the right cell.
    pub(super) is_in_place: bool,
    content: Range<usize>,
}

/// The rows of a worksheet part, and the cells of those rows that are not written as they are.
#[derive(Debug)]
pub(super) struct SourceCells<'a> {
    /// The name of the root with its namespace prefix.
    pub(super) worksheet_name: String,
    pub(super) rows: BTreeMap<u32, SourceRow<'a>>,
    pub(super) cells: BTreeMap<CellKey, SourceCell<'a>>,
    /// Whether cells moved within their rows, whose `spans` no longer hold.
    pub(super) has_stale_spans: bool,
    row_content: Vec<RowContent<'a>>,
    cell_content: Vec<CellContent<'a>>,
}

/// A row or a cell whose end the reader has not come to.
struct Open<'a, K> {
    key: K,
    start: usize,
    tag: &'a str,
    /// How many elements are open around its content.
    depth: usize,
    /// Up to where its content was taken in.
    cursor: usize,
    first_content: usize,
}

#[derive(Clone, Copy, PartialEq)]
enum ChildKind {
    Formula,
    Value,
    InlineString,
    Other,
}

impl<'a> SourceCells<'a> {
    /// Reads the part. `is_written_anew` tells for a row whether its cells matter, too.
    pub(super) fn read(
        xml: &'a [u8],
        spreadsheet_namespace: &str,
        is_written_anew: impl Fn(u32) -> bool,
    ) -> OmResult<Self> {
        let mut worksheet_name = None;
        let mut rows = Vec::new();
        let mut cells = Vec::new();
        let mut row_content = Vec::new();
        let mut cell_content = Vec::new();
        let mut open_row = None::<Open<'a, u32>>;
        let mut open_cell = None::<Open<'a, CellKey>>;
        let mut open_child = None::<(ChildKind, usize, &'a str)>;
        let mut columns = None::<(u32, u32)>;
        let mut has_cells_of_row = false;
        let mut depth = 0;
        let mut reader = NsReader::from_reader(xml);
        reader.config_mut().trim_text(false);
        loop {
            let start = reader.buffer_position() as usize;
            let (namespace, event) = reader.read_resolved_event().map_err(xml_error)?;
            let is_spreadsheet = matches!(
                namespace,
                ResolveResult::Bound(namespace)
                    if namespace.as_ref() == spreadsheet_namespace.as_bytes()
            );
            let end = reader.buffer_position() as usize;
            let is_empty = matches!(event, Event::Empty(_));
            // What closes here: a child of a row or of a cell, or one of these.
            let mut closes_child = false;
            match &event {
                Event::Start(element) | Event::Empty(element) => {
                    let name = element.local_name();
                    let name = if is_spreadsheet { name.as_ref() } else { b"" };
                    let tag = &xml[start + 1..start + 1 + element.len()];
                    let tag = || std::str::from_utf8(tag).map_err(not_utf8);
                    if let Some(cell) = &mut open_cell {
                        if depth == cell.depth {
                            let kind = match name {
                                b"f" => ChildKind::Formula,
                                b"v" => ChildKind::Value,
                                b"is" => ChildKind::InlineString,
                                _ => ChildKind::Other,
                            };
                            if kind != ChildKind::Other && cell.cursor < start {
                                cell_content.push(CellContent::Other(&xml[cell.cursor..start]));
                                cell.cursor = start;
                            }
                            open_child = Some((kind, cell.cursor, tag()?));
                            closes_child = is_empty;
                        }
                    } else if name == b"c" && open_row.as_ref().is_none_or(|row| depth == row.depth)
                    {
                        let row = open_row.as_ref().map(|row| row.key);
                        let key = cell_key(element, row)?;
                        columns = Some(columns.map_or((key.1, key.1), |(first, last)| {
                            (first.min(key.1), last.max(key.1))
                        }));
                        if has_cells_of_row || row.is_none() {
                            if let Some(row) = &mut open_row
                                && row.cursor < start
                            {
                                row_content.push(RowContent::Other(&xml[row.cursor..start]));
                            }
                            let cell = Open {
                                key,
                                start,
                                tag: tag()?,
                                depth: depth + 1,
                                cursor: end,
                                first_content: cell_content.len(),
                            };
                            if is_empty {
                                cells.push((key, cell.close(xml, end, cell_content.len())));
                                if let Some(row) = &mut open_row {
                                    row_content.push(RowContent::Cell(key));
                                    row.cursor = end;
                                }
                            } else {
                                open_cell = Some(cell);
                            }
                        }
                    } else if let Some(row) = &open_row {
                        if has_cells_of_row && depth == row.depth {
                            open_child = Some((ChildKind::Other, row.cursor, ""));
                            closes_child = is_empty;
                        }
                    } else if name == b"row"
                        && let Some(key) = row_index(element)?
                    {
                        let row = Open {
                            key,
                            start,
                            tag: tag()?,
                            depth: depth + 1,
                            cursor: end,
                            first_content: row_content.len(),
                        };
                        columns = None;
                        if is_empty {
                            rows.push((key, row.close_row(xml, end, row_content.len(), None)));
                        } else {
                            has_cells_of_row = is_written_anew(key);
                            open_row = Some(row);
                        }
                    } else if name == b"worksheet" {
                        let name = element.name();
                        let name = std::str::from_utf8(name.as_ref()).map_err(not_utf8)?;
                        worksheet_name = Some(name.to_owned());
                    }
                    if !is_empty {
                        depth += 1;
                    }
                }
                Event::End(_) => {
                    depth -= 1;
                    if let Some(cell) = open_cell.take_if(|cell| depth + 1 == cell.depth) {
                        if cell.cursor < start {
                            cell_content.push(CellContent::Other(&xml[cell.cursor..start]));
                        }
                        cells.push((cell.key, cell.close(xml, end, cell_content.len())));
                        if let Some(row) = &mut open_row {
                            row_content.push(RowContent::Cell(cell.key));
                            row.cursor = end;
                        }
                    } else if let Some(row) = open_row.take_if(|row| depth + 1 == row.depth) {
                        if has_cells_of_row && row.cursor < start {
                            row_content.push(RowContent::Other(&xml[row.cursor..start]));
                        }
                        let row_end = row_content.len();
                        rows.push((row.key, row.close_row(xml, end, row_end, columns)));
                    } else {
                        let parent = open_cell.as_ref().map(|cell| cell.depth);
                        let parent = parent.or_else(|| open_row.as_ref().map(|row| row.depth));
                        closes_child = parent == Some(depth);
                    }
                }
                Event::Eof => break,
                _ => {}
            }
            if closes_child && let Some((kind, child_start, tag)) = open_child.take() {
                let raw = &xml[child_start..end];
                if let Some(cell) = &mut open_cell {
                    cell_content.push(match kind {
                        ChildKind::Formula => CellContent::Formula(Element { raw, tag }),
                        ChildKind::Value => CellContent::Value,
                        ChildKind::InlineString => CellContent::InlineString(raw),
                        ChildKind::Other => CellContent::Other(raw),
                    });
                    cell.cursor = end;
                } else if let Some(row) = &mut open_row {
                    row_content.push(RowContent::Other(raw));
                    row.cursor = end;
                }
            }
        }
        Ok(Self {
            worksheet_name: worksheet_name.ok_or_else(|| {
                OmError::parse(
                    "worksheet source XML does not contain a SpreadsheetML worksheet root",
                )
            })?,
            rows: rows.into_iter().collect(),
            cells: cells.into_iter().collect(),
            has_stale_spans: false,
            row_content,
            cell_content,
        })
    }

    pub(super) fn row_content(&self, row: &SourceRow<'a>) -> &[RowContent<'a>] {
        &self.row_content[row.content.clone()]
    }

    pub(super) fn cell_content(&self, cell: &SourceCell<'a>) -> &[CellContent<'a>] {
        &self.cell_content[cell.content.clone()]
    }

    /// The first row that a shift can change. Those above it stay as they are.
    pub(super) fn first_moved_row(shifts: &[StructuralShift]) -> Option<u32> {
        let first = shifts.iter().map(|shift| match shift.axis {
            StructuralAxis::Rows => shift.first,
            StructuralAxis::Columns => shift.band.map_or(1, |(first, _)| first),
        });
        first.min()
    }

    /// Puts the rows and cells where the shifts put them. What was deleted goes.
    pub(super) fn follow(&mut self, shifts: &[StructuralShift]) {
        if shifts.is_empty() {
            return;
        }
        let moves = CellMoves::of(shifts);
        let is_whole_rows =
            |shift: &&StructuralShift| shift.axis == StructuralAxis::Rows && shift.is_whole();
        let row_shifts = shifts.iter().filter(is_whole_rows).copied();
        let row_shifts = row_shifts.collect::<Vec<_>>();
        self.has_stale_spans = row_shifts.len() < shifts.len();
        let row_moves = CellMoves::of(&row_shifts);
        let rows = std::mem::take(&mut self.rows);
        let moved = rows.into_iter().filter_map(|(row, mut source)| {
            let (place, _) = row_moves.cell((row, 1))?;
            source.is_in_place = place == row;
            for content in &mut self.row_content[source.content.clone()] {
                let RowContent::Cell(key) = content else {
                    continue;
                };
                let moved = moves.cell(*key);
                source.is_in_place &= moved == Some(*key);
                *content = match moved {
                    Some(key) if key.0 == place => RowContent::Cell(key),
                    // Deleted, or now in another row.
                    _ => RowContent::Other(b""),
                };
            }
            Some((place, source))
        });
        self.rows = moved.collect();
        let cells = std::mem::take(&mut self.cells);
        let moved = cells.into_iter().filter_map(|(key, mut source)| {
            let place = moves.cell(key)?;
            source.is_in_place = place == key;
            Some((place, source))
        });
        self.cells = moved.collect();
    }
}

impl<'a, K> Open<'a, K> {
    fn element(&self, xml: &'a [u8], end: usize) -> Element<'a> {
        Element {
            raw: &xml[self.start..end],
            tag: self.tag,
        }
    }

    fn close(&self, xml: &'a [u8], end: usize, content_end: usize) -> SourceCell<'a> {
        SourceCell {
            element: self.element(xml, end),
            is_in_place: true,
            content: self.first_content..content_end,
        }
    }

    fn close_row(
        &self,
        xml: &'a [u8],
        end: usize,
        content_end: usize,
        columns: Option<(u32, u32)>,
    ) -> SourceRow<'a> {
        SourceRow {
            element: self.element(xml, end),
            is_in_place: true,
            columns,
            content: self.first_content..content_end,
        }
    }
}

fn reference<'a>(element: &'a BytesStart<'_>) -> OmResult<Option<Cow<'a, str>>> {
    for attribute in element.attributes().with_checks(false) {
        let attribute = attribute.map_err(xml_error)?;
        if attribute.key.as_ref() == b"r" {
            return attribute_value(attribute).map(Some);
        }
    }
    Ok(None)
}

fn row_index(element: &BytesStart<'_>) -> OmResult<Option<u32>> {
    Ok(reference(element)?.and_then(|row| row.parse().ok()))
}

fn cell_key(element: &BytesStart<'_>, row: Option<u32>) -> OmResult<CellKey> {
    let reference = reference(element)?
        .ok_or_else(|| OmError::parse("worksheet cell is missing an A1 reference"))?;
    parse_cell_reference(&reference, row)
}
