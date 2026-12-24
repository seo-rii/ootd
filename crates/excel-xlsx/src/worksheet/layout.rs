//! Row and column layout that calculation reads: hidden rows, active filters, column widths.

use super::cells::{COLUMN_PADDING, default_column_width};
use excel_model::{ColumnLayout, WorksheetData};
use office_common::Rect;
use std::collections::BTreeSet;

/// The default column width of a sheet that does not state one, in characters.
const DEFAULT_COLUMN_CHARACTERS: f64 = 8.0;

/// What a worksheet says about its rows and columns, changes and structural edits included.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct WorksheetLayout {
    pub hidden_rows: BTreeSet<u32>,
    /// The range, headers included, of the worksheet's own filter when it hides rows now.
    pub filtered_range: Option<Rect>,
    columns: Vec<(Rect, ColumnLayout)>,
    default_width: Option<f64>,
}

impl WorksheetLayout {
    pub fn of(worksheet: &WorksheetData) -> Self {
        let owners = &worksheet.structural_owners;
        Self {
            hidden_rows: owners
                .row_layouts
                .iter()
                .filter(|(_, layout)| layout.hidden)
                .map(|(row, _)| *row)
                .collect(),
            filtered_range: worksheet
                .auto_filter()
                .filter(|filter| filter.is_active())
                .map(|filter| filter.range),
            columns: owners.column_layouts.clone(),
            default_width: default_column_width(&owners.sheet_format),
        }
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

#[cfg(test)]
mod tests {
    use super::super::cells::parse_worksheet_cells;
    use super::*;

    #[test]
    fn layout_comes_from_the_model() {
        let xml = br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetFormatPr baseColWidth="10"/><cols><col min="2" max="3" width="12"/><col min="5" max="5" width="9" hidden="1"/></cols><sheetData><row r="2" hidden="1"/><row r="3"/><row r="4" hidden="true"><c r="A4"/></row></sheetData><autoFilter ref="A1:B9"><filterColumn colId="0"><filters blank="1"/></filterColumn></autoFilter></worksheet>"#;
        let mut worksheet = WorksheetData {
            structural_owners: parse_worksheet_cells(
                xml,
                &[],
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                "sheet",
            )
            .expect("cells")
            .structural_owners,
            source_xml: xml.to_vec().into(),
            ..WorksheetData::default()
        };
        let layout = WorksheetLayout::of(&worksheet);
        assert_eq!(layout.hidden_rows, BTreeSet::from([2, 4]));
        assert_eq!(
            [1, 2, 3, 4, 5].map(|column| layout.column_characters(column)),
            [10.0, 11.0, 11.0, 10.0, 0.0]
        );
        assert_eq!(layout.filtered_range.map(|range| range.row_last), Some(9));

        worksheet.set_auto_filter(None);
        worksheet
            .change_row_layouts(6, 6, |layout| layout.hidden = true)
            .expect("hide a row");
        worksheet.change_column_layouts(1, 1, |layout| layout.width = Some(20.0));
        let layout = WorksheetLayout::of(&worksheet);
        assert_eq!(layout.hidden_rows, BTreeSet::from([2, 4, 6]));
        assert_eq!(layout.column_characters(1), 19.0);
        assert_eq!(layout.filtered_range, None);
    }
}
