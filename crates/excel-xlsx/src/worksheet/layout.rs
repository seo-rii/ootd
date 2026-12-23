//! Row and column layout that calculation reads: hidden rows, active filters, column widths.

use super::super::xml_error;
use super::cells::{COLUMN_PADDING, default_column_width, parse_bounded_a1_rect};
use super::frame::outside_sheet_data;
use excel_model::{ColumnLayout, WorksheetData};
use office_common::{OmResult, Rect};
use quick_xml::Reader;
use quick_xml::events::Event;
use std::collections::BTreeSet;

/// The default column width of a sheet that does not state one, in characters.
const DEFAULT_COLUMN_CHARACTERS: f64 = 8.0;

/// What a worksheet says about its rows and columns, changes and structural edits included.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct WorksheetLayout {
    pub hidden_rows: BTreeSet<u32>,
    /// The ranges, headers included, whose filter hides rows now.
    pub filtered_ranges: Vec<Rect>,
    columns: Vec<(Rect, ColumnLayout)>,
    default_width: Option<f64>,
}

impl WorksheetLayout {
    pub fn read(worksheet: &WorksheetData) -> OmResult<Self> {
        let owners = &worksheet.structural_owners;
        let mut filtered_ranges = filtered_ranges(&worksheet.source_xml)?;
        for shift in &worksheet.structural_shifts {
            filtered_ranges = filtered_ranges
                .into_iter()
                .filter_map(|range| shift.shift_rect(range))
                .collect();
        }
        Ok(Self {
            hidden_rows: owners
                .row_layouts
                .iter()
                .filter(|(_, layout)| layout.hidden)
                .map(|(row, _)| *row)
                .collect(),
            filtered_ranges,
            columns: owners.column_layouts.clone(),
            default_width: default_column_width(&owners.sheet_format),
        })
    }

    /// The whole characters a column shows, as `CELL("width")` reports them.
    pub fn column_characters(&self, column: u32) -> f64 {
        let layout = self
            .columns
            .iter()
            .find(|(range, _)| (range.col_first..=range.col_last).contains(&column))
            .map(|(_, layout)| *layout)
            .unwrap_or_default();
        if layout.hidden {
            return 0.0;
        }
        layout
            .width
            .or(self.default_width)
            .map_or(DEFAULT_COLUMN_CHARACTERS, |width| {
                (width - COLUMN_PADDING).max(0.0).round()
            })
    }
}

/// The ranges of the worksheet's own filter that hide rows.
fn filtered_ranges(xml: &[u8]) -> OmResult<Vec<Rect>> {
    let mut ranges = Vec::new();
    let mut filter = None::<Rect>;
    let xml = outside_sheet_data(xml);
    let mut reader = Reader::from_reader(&xml[..]);
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(element) | Event::Empty(element) => match element.local_name().as_ref() {
                b"autoFilter" => {
                    filter = element
                        .try_get_attribute("ref")
                        .map_err(xml_error)?
                        .and_then(|value| {
                            let reference = String::from_utf8_lossy(&value.value).replace('$', "");
                            parse_bounded_a1_rect(&reference, "worksheet", "range").ok()
                        });
                }
                b"filterColumn" => ranges.extend(filter.take()),
                _ => {}
            },
            Event::Eof => return Ok(ranges),
            _ => {}
        }
    }
}

#[cfg(test)]
mod tests {
    use super::super::cells::parse_worksheet_cells;
    use super::*;
    use office_common::{StructuralAxis, StructuralShift};

    #[test]
    fn layout_comes_from_the_model_and_filters_from_the_source() {
        let xml = br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetFormatPr baseColWidth="10"/><cols><col min="2" max="3" width="12"/><col min="5" max="5" width="9" hidden="1"/></cols><sheetData><row r="2" hidden="1"/><row r="3"/><row r="4" hidden="true"><c r="A4"/></row></sheetData><autoFilter ref="A1:B9"><filterColumn colId="0"/></autoFilter></worksheet>"#;
        let mut worksheet = WorksheetData {
            structural_owners: parse_worksheet_cells(
                xml,
                &[],
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                "sheet",
            )
            .expect("cells")
            .structural_owners,
            source_xml: xml.to_vec(),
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
                until: None,
                grows_from: None,
            },
            StructuralShift {
                axis: StructuralAxis::Columns,
                first: 1,
                count: 1,
                insert: false,
                band: None,
                until: None,
                grows_from: None,
            },
        ];
        worksheet
            .change_row_layouts(6, 6, |layout| layout.hidden = true)
            .expect("hide a row");
        worksheet.change_column_layouts(1, 1, |layout| layout.width = Some(20.0));
        let layout = WorksheetLayout::read(&worksheet).expect("changed layout");
        assert_eq!(layout.hidden_rows, BTreeSet::from([2, 4, 6]));
        assert_eq!(layout.column_characters(1), 19.0);
        assert_eq!(layout.filtered_ranges[0].row_last, 11);
        assert_eq!(layout.filtered_ranges[0].col_last, 1);
    }
}
