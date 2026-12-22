//! Row and column layout that calculation reads: hidden rows, active filters, column widths.

use super::super::xml_error;
use super::cells::parse_bounded_a1_rect;
use excel_model::WorksheetData;
use office_common::{OmResult, Rect, StructuralAxis};
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use std::collections::BTreeSet;

/// The default column width of a sheet that does not state one, in characters.
const DEFAULT_COLUMN_CHARACTERS: f64 = 8.0;
/// The padding a stored column width includes, in characters of the default font.
const COLUMN_PADDING: f64 = 5.0 / 7.0;

/// What a worksheet's source says about its rows and columns, moved by later structural edits.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct WorksheetLayout {
    pub hidden_rows: BTreeSet<u32>,
    /// The ranges, headers included, whose filter hides rows now.
    pub filtered_ranges: Vec<Rect>,
    columns: Vec<(u32, u32, f64)>,
    default_width: Option<f64>,
}

impl WorksheetLayout {
    /// Reads the layout of a worksheet from its source XML and its recorded structural edits.
    pub fn read(worksheet: &WorksheetData) -> OmResult<Self> {
        let mut layout = Self::parse(&worksheet.source_xml)?;
        for shift in &worksheet.structural_shifts {
            layout.filtered_ranges = layout
                .filtered_ranges
                .iter()
                .filter_map(|range| shift.shift_rect(*range))
                .collect();
            if !shift.is_whole() {
                continue;
            }
            match shift.axis {
                StructuralAxis::Rows => {
                    layout.hidden_rows = layout
                        .hidden_rows
                        .iter()
                        .filter_map(|row| shift.shift_index(*row))
                        .collect();
                }
                StructuralAxis::Columns => {
                    layout.columns = layout
                        .columns
                        .iter()
                        .filter_map(|(first, last, width)| {
                            let span = shift.shift_rect(Rect {
                                row_first: 1,
                                row_last: 1,
                                col_first: *first,
                                col_last: *last,
                            })?;
                            Some((span.col_first, span.col_last, *width))
                        })
                        .collect();
                }
            }
        }
        Ok(layout)
    }

    fn parse(xml: &[u8]) -> OmResult<Self> {
        let mut layout = Self::default();
        let mut reader = Reader::from_reader(xml);
        let attribute = |element: &BytesStart<'_>, name: &[u8]| -> OmResult<Option<String>> {
            Ok(element
                .try_get_attribute(name)
                .map_err(xml_error)?
                .map(|value| String::from_utf8_lossy(&value.value).into_owned()))
        };
        let number = |value: Option<String>| value.and_then(|value| value.trim().parse().ok());
        let is_true =
            |value: Option<String>| value.is_some_and(|value| value == "1" || value == "true");
        let mut row = 0_u32;
        let mut filter = None::<Rect>;
        loop {
            match reader.read_event().map_err(xml_error)? {
                Event::Start(element) | Event::Empty(element) => {
                    match element.local_name().as_ref() {
                        b"row" => {
                            row = attribute(&element, b"r")?
                                .and_then(|value| value.trim().parse().ok())
                                .unwrap_or(row.saturating_add(1));
                            if is_true(attribute(&element, b"hidden")?) {
                                layout.hidden_rows.insert(row);
                            }
                        }
                        b"col" => {
                            let first = number(attribute(&element, b"min")?);
                            let last = number(attribute(&element, b"max")?);
                            let width = number(attribute(&element, b"width")?);
                            let hidden = is_true(attribute(&element, b"hidden")?);
                            if let (Some(first), Some(last)) = (first, last)
                                && let Some(width) = if hidden { Some(0.0) } else { width }
                            {
                                layout.columns.push((first as u32, last as u32, width));
                            }
                        }
                        b"sheetFormatPr" => {
                            let base = number(attribute(&element, b"baseColWidth")?);
                            let stored = number(attribute(&element, b"defaultColWidth")?);
                            layout.default_width =
                                stored.or(base.map(|base: f64| base + COLUMN_PADDING));
                        }
                        b"autoFilter" => {
                            filter = attribute(&element, b"ref")?.and_then(|reference| {
                                parse_bounded_a1_rect(
                                    &reference.replace('$', ""),
                                    "worksheet",
                                    "range",
                                )
                                .ok()
                            });
                        }
                        b"filterColumn" => layout.filtered_ranges.extend(filter.take()),
                        _ => {}
                    }
                }
                Event::Eof => return Ok(layout),
                _ => {}
            }
        }
    }

    /// The whole characters a column shows, as `CELL("width")` reports them.
    pub fn column_characters(&self, column: u32) -> f64 {
        self.columns
            .iter()
            .find(|(first, last, _)| (*first..=*last).contains(&column))
            .map(|(_, _, width)| *width)
            .or(self.default_width)
            .map_or(DEFAULT_COLUMN_CHARACTERS, |width| {
                (width - COLUMN_PADDING).max(0.0).round()
            })
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use office_common::StructuralShift;

    #[test]
    fn layout_is_read_from_the_source_and_follows_structural_edits() {
        let mut worksheet = WorksheetData {
            source_xml: br#"<worksheet><sheetFormatPr baseColWidth="10"/><cols><col min="2" max="3" width="12"/><col min="5" max="5" width="9" hidden="1"/></cols><sheetData><row r="2" hidden="1"/><row/><row hidden="true"><c r="A4"/></row></sheetData><autoFilter ref="A1:B9"><filterColumn colId="0"/></autoFilter></worksheet>"#
                .to_vec(),
            ..WorksheetData::default()
        };
        let layout = WorksheetLayout::read(&worksheet).expect("layout");
        assert_eq!(layout.hidden_rows, BTreeSet::from([2, 4]));
        assert_eq!(
            [1, 2, 3, 4, 5].map(|column| layout.column_characters(column)),
            [10.0, 11.0, 11.0, 10.0, 0.0]
        );
        assert_eq!(layout.filtered_ranges.len(), 1);

        worksheet.structural_shifts = vec![
            StructuralShift {
                axis: StructuralAxis::Rows,
                first: 3,
                count: 2,
                insert: true,
                band: None,
            },
            StructuralShift {
                axis: StructuralAxis::Columns,
                first: 1,
                count: 1,
                insert: false,
                band: None,
            },
        ];
        let layout = WorksheetLayout::read(&worksheet).expect("shifted layout");
        assert_eq!(layout.hidden_rows, BTreeSet::from([2, 6]));
        assert_eq!(layout.column_characters(1), 11.0);
        assert_eq!(layout.column_characters(4), 0.0);
        assert_eq!(layout.filtered_ranges[0].row_last, 11);
        assert_eq!(layout.filtered_ranges[0].col_last, 1);
    }
}
