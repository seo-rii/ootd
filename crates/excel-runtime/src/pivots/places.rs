//! Which cells of a worksheet belong to the fields and items of a pivot table.

use excel_model::{PIVOT_VALUES_FIELD, PivotLine, PivotLineKind, PivotTable};
use office_common::Rect;

use super::labels::{Extent, label_columns, repeats_items, shown_depths};

/// A cell with the name of an item.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct ItemLabel {
    pub(crate) row: u32,
    pub(crate) column: u32,
    /// The field, or `PIVOT_VALUES_FIELD` for the names of the data fields.
    pub(crate) field: i64,
    pub(crate) item: usize,
}

/// The areas of a pivot table without its page fields.
pub(crate) struct Areas<'t> {
    table: &'t PivotTable,
    /// The first row and column with values.
    first: (u32, u32),
}

impl<'t> Areas<'t> {
    pub(crate) fn of(table: &'t PivotTable) -> Self {
        let extent = Extent::stored(table);
        let range = table.location.range;
        let first = (
            range.row_first + extent.header_rows as u32,
            range.col_first + extent.label_columns as u32,
        );
        Self { table, first }
    }

    fn rect(rows: (u32, u32), columns: (u32, u32)) -> Option<Rect> {
        (rows.0 <= rows.1 && columns.0 <= columns.1).then_some(Rect {
            row_first: rows.0,
            col_first: columns.0,
            row_last: rows.1,
            col_last: columns.1,
        })
    }

    /// The cells with values, those of totals included.
    pub(crate) fn body(&self) -> Option<Rect> {
        let range = self.table.location.range;
        if self.table.data_fields.is_empty() {
            return None;
        }
        Self::rect(
            (self.first.0, range.row_last),
            (self.first.1, range.col_last),
        )
    }

    /// An area without the rows and columns of the grand totals, which come last.
    pub(crate) fn without_grand_totals(&self, area: Rect) -> Rect {
        let count = |lines: &[PivotLine]| {
            let lines = lines.iter().rev();
            lines
                .take_while(|line| line.kind == PivotLineKind::Grand)
                .count() as u32
        };
        Rect {
            row_last: area.row_last - count(&self.table.row_lines),
            col_last: area.col_last - count(&self.table.column_lines),
            ..area
        }
    }

    /// The cell with the name of the only data field.
    pub(crate) fn only_data_label(&self) -> Option<(u32, u32)> {
        let range = self.table.location.range;
        let headers = self.first.0 - range.row_first;
        let labels = self.first.1 - range.col_first;
        if self.table.data_fields.len() != 1 || headers == 0 {
            return None;
        }
        if self.table.column_fields.is_empty() {
            let column = range.col_first + if headers > 1 { 0 } else { labels };
            return (column <= range.col_last).then_some((range.row_first, column));
        }
        if self.table.row_fields.is_empty() {
            return (labels > 0).then_some((self.first.0, range.col_first));
        }
        let row = self.first_column_labels()?.checked_sub(1)?;
        (row >= range.row_first).then_some((row, range.col_first))
    }

    /// The labels of the rows with the captions above them.
    pub(crate) fn rows(&self) -> Option<Rect> {
        let range = self.table.location.range;
        if self.table.row_fields.is_empty() {
            return None;
        }
        let first = (self.first.0 - 1).max(range.row_first);
        Self::rect(
            (first, range.row_last),
            (range.col_first, self.first.1.checked_sub(1)?),
        )
    }

    /// The labels of the columns with the captions above them.
    pub(crate) fn columns(&self) -> Option<Rect> {
        let range = self.table.location.range;
        if self.table.column_fields.is_empty() {
            return None;
        }
        Self::rect(
            (range.row_first, self.first.0.checked_sub(1)?),
            (self.first.1, range.col_last),
        )
    }

    /// The row with the labels of the first column field.
    fn first_column_labels(&self) -> Option<u32> {
        let fields = u32::try_from(self.table.column_fields.len()).ok()?;
        let row = self.first.0.checked_sub(fields)?;
        (row >= self.table.location.range.row_first).then_some(row)
    }

    /// The cell with the name of a field on an axis.
    pub(crate) fn caption(&self, field: i64) -> Option<(u32, u32)> {
        let range = self.table.location.range;
        let options = &self.table.options;
        if !options.show_headers {
            return None;
        }
        let mut rows = self.table.row_fields.iter();
        if let Some(place) = rows.position(|own| *own == field) {
            let columns = label_columns(self.table);
            let column = if options.compact { 0 } else { columns[place] };
            let row = self.first.0.checked_sub(1)?;
            return (row >= range.row_first).then_some((row, range.col_first + column as u32));
        }
        let mut columns = self.table.column_fields.iter();
        let place = columns.position(|own| *own == field)?;
        let row = self.first_column_labels()?.checked_sub(1)?;
        let place = if options.compact { 0 } else { place as u32 };
        (row >= range.row_first).then_some((row, self.first.1 + place))
    }

    /// The cells with the names of items, row by row and then column by column.
    pub(crate) fn item_labels(&self) -> Vec<ItemLabel> {
        let table = self.table;
        let range = table.location.range;
        let mut labels = Vec::new();
        let columns = label_columns(table);
        for (place, line) in table.row_lines.iter().enumerate() {
            if line.kind != PivotLineKind::Data {
                continue;
            }
            let before = place.checked_sub(1).map(|before| &table.row_lines[before]);
            let repeats = |depth: usize| repeats_items(table, &table.row_fields, depth);
            for depth in shown_depths(line, before, &repeats) {
                if let (Some(field), Some(column)) =
                    (table.row_fields.get(depth), columns.get(depth))
                {
                    labels.push(ItemLabel {
                        row: self.first.0 + place as u32,
                        column: range.col_first + *column as u32,
                        field: *field,
                        item: line.items[depth],
                    });
                }
            }
        }
        let Some(first) = self.first_column_labels() else {
            return labels;
        };
        for (place, line) in table.column_lines.iter().enumerate() {
            if line.kind != PivotLineKind::Data {
                continue;
            }
            let before = place
                .checked_sub(1)
                .map(|before| &table.column_lines[before]);
            let repeats = |depth: usize| repeats_items(table, &table.column_fields, depth);
            for depth in shown_depths(line, before, &repeats) {
                if let Some(field) = table.column_fields.get(depth) {
                    labels.push(ItemLabel {
                        row: first + depth as u32,
                        column: self.first.1 + place as u32,
                        field: *field,
                        item: line.items[depth],
                    });
                }
            }
        }
        labels
    }

    /// The rows or columns of the values that belong to an item of a field, or to a data field.
    pub(crate) fn lines_with(&self, is_rows: bool, field: i64, item: usize) -> Vec<u32> {
        let (fields, lines, first) = if is_rows {
            (&self.table.row_fields, &self.table.row_lines, self.first.0)
        } else {
            (
                &self.table.column_fields,
                &self.table.column_lines,
                self.first.1,
            )
        };
        let Some(depth) = fields.iter().position(|own| *own == field) else {
            return Vec::new();
        };
        let lines = lines.iter().enumerate().filter(|(_, line)| {
            if line.kind == PivotLineKind::Grand {
                return field == PIVOT_VALUES_FIELD && line.data_field == item;
            }
            match line.items.get(depth) {
                Some(own) => *own == item,
                None => field == PIVOT_VALUES_FIELD && line.data_field == item,
            }
        });
        lines.map(|(place, _)| first + place as u32).collect()
    }
}

/// Puts rows or columns that follow each other together.
pub(crate) fn runs(places: &[u32]) -> Vec<(u32, u32)> {
    let mut runs = Vec::<(u32, u32)>::new();
    for place in places {
        match runs.last_mut() {
            Some((_, last)) if *last + 1 == *place => *last = *place,
            _ => runs.push((*place, *place)),
        }
    }
    runs
}
