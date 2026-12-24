//! What charts of a pivot table show: a series for each column and a category for each row that
//! is no total.

use excel_model::{PIVOT_VALUES_FIELD, PivotCache, PivotChanges, PivotLine, PivotTable};
use excel_xlsx::{PivotChartCategories, PivotChartData, PivotChartSeries};
use office_common::{CellValue, OmResult, Rect};
use std::collections::BTreeSet;

use super::PivotTexts;
use super::labels::{Captions, Labels};
use super::lines::charted_lines;

/// The cells of a sheet with the pivot table on it.
pub(crate) trait ChartedCells {
    fn value(&self, row: u32, column: u32) -> Option<&CellValue>;

    /// The code of the number format of a cell.
    fn number_format(&self, row: u32, column: u32) -> String;
}

/// The items that a line is for, with their fields. The values are among them, unless the other
/// axis has them.
fn items_of(fields: &[i64], other: &[i64], line: &PivotLine) -> BTreeSet<(i64, usize)> {
    let items = fields.iter().copied().zip(line.items.iter().copied());
    let mut items = items.collect::<BTreeSet<_>>();
    if !fields.contains(&PIVOT_VALUES_FIELD) && !other.contains(&PIVOT_VALUES_FIELD) {
        items.insert((PIVOT_VALUES_FIELD, 0));
    }
    items
}

/// The items that the lines with some places have after a change.
fn items_after(
    (fields, other): (&[i64], &[i64]),
    lines: &[PivotLine],
    places: &[usize],
    changes: &PivotChanges,
) -> Vec<Option<BTreeSet<(i64, usize)>>> {
    let items = places.iter().map(|place| {
        let items = items_of(fields, other, &lines[*place]).into_iter();
        let items = items.map(|(field, item)| match usize::try_from(field) {
            Ok(number) => {
                let new = i64::try_from(changes.field(number)?).ok()?;
                Some((new, changes.item(number, item)?))
            }
            Err(_) => Some((field, changes.data_fields.get(item).copied().flatten()?)),
        });
        items.collect::<Option<_>>()
    });
    items.collect()
}

fn text_of(value: Option<&CellValue>) -> Option<String> {
    match value? {
        CellValue::Text(text) => Some(text.clone()),
        CellValue::RichText(text) => Some(text.as_str().to_string()),
        _ => None,
    }
}

/// What a chart of a pivot table shows, whose cells are on its sheet. `old` is the table before
/// some changes.
pub(crate) fn chart_data(
    (old, changes): (&PivotTable, &PivotChanges),
    table: &PivotTable,
    cache: &PivotCache,
    texts: &dyn PivotTexts,
    cells: &dyn ChartedCells,
) -> OmResult<PivotChartData> {
    let place = table.location.range;
    let first_row = place.row_first + table.location.first_data_row;
    let first_column = place.col_first + table.location.first_data_column;
    let at = |row: i64, column: i64| {
        let row = u32::try_from(i64::from(place.row_first) + row).ok()?;
        let column = u32::try_from(i64::from(place.col_first) + column).ok()?;
        text_of(cells.value(row, column))
    };
    let captions = Captions::of(table, cache, texts, &at);
    let labels = Labels {
        table,
        cache,
        texts,
        captions: &captions,
    };
    // Without data fields there is nothing to show.
    let (rows, columns) = if table.data_fields.is_empty() {
        (Vec::new(), Vec::new())
    } else {
        (charted_lines(table, true)?, charted_lines(table, false)?)
    };
    let old_axes = (old.row_fields.as_slice(), old.column_fields.as_slice());
    let rows_before = items_after(
        old_axes,
        &old.row_lines,
        &charted_lines(old, true)?,
        changes,
    );
    let old_axes = (old_axes.1, old_axes.0);
    let old_columns = charted_lines(old, false)?;
    let columns_before = items_after(old_axes, &old.column_lines, &old_columns, changes);
    let row_items = rows.iter().map(|row| {
        let line = &table.row_lines[*row];
        items_of(&table.row_fields, &table.column_fields, line)
    });
    let row_items = row_items.collect::<Vec<_>>();
    let number = |place: usize| u32::try_from(place).unwrap_or(u32::MAX);
    let points_before = rows_before.iter().map(|before| {
        let before = before.as_ref()?;
        let place = row_items.iter().position(|items| items == before);
        place.map(number)
    });

    let depth = table.row_fields.len().max(1);
    let mut levels = vec![Vec::new(); depth];
    let mut before = None::<&PivotLine>;
    for (point, row) in rows.iter().enumerate() {
        let line = &table.row_lines[*row];
        let known = before.map_or(&[][..], |before| &before.items);
        let same = known.iter().zip(&line.items);
        let same = same.take_while(|(left, right)| left == right).count();
        let labelled = table.row_fields.iter().zip(&line.items);
        for ((field, item), level) in labelled.zip(&mut levels).skip(same) {
            level.push((number(point), labels.item_text(*field, *item)));
        }
        if table.row_fields.is_empty() {
            levels[0].push((number(point), captions.total.clone()));
        }
        before = Some(line);
    }
    levels.reverse();
    let has_labels = table.location.first_data_column > 0 && place.row_last >= first_row;
    let categories = has_labels.then(|| PivotChartCategories {
        cells: Rect {
            row_first: first_row,
            col_last: first_column - 1,
            ..place
        },
        levels,
    });

    let series = columns.iter().map(|column| {
        let line = &table.column_lines[*column];
        let column = first_column + number(*column);
        let items = items_of(&table.column_fields, &table.row_fields, line);
        let names = table.column_fields.iter().zip(&line.items);
        let names = names.map(|(field, item)| labels.item_text(*field, *item));
        let name = names.collect::<Vec<_>>().join(" - ");
        let values = rows.iter().enumerate().filter_map(|(point, row)| {
            let row = first_row + number(*row);
            let value = cells.value(row, column)?;
            let is_shown = matches!(
                value,
                CellValue::Number(_) | CellValue::Bool(_) | CellValue::Error(_)
            );
            is_shown.then(|| {
                (
                    number(point),
                    value.clone(),
                    cells.number_format(row, column),
                )
            })
        });
        let before = columns_before.iter();
        let mut before = before.zip(&old_columns);
        let before = before.find(|(before, _)| before.as_ref() == Some(&items));
        PivotChartSeries {
            name_cells: Rect {
                row_first: place.row_first,
                row_last: first_row.saturating_sub(1).max(place.row_first),
                col_first: column,
                col_last: column,
            },
            name: if name.is_empty() {
                captions.total.clone()
            } else {
                name
            },
            values_cells: Rect {
                row_first: first_row,
                row_last: place.row_last.max(first_row),
                col_first: column,
                col_last: column,
            },
            values: values.collect(),
            items,
            column_before: before.map(|(_, column)| {
                let first = old.location.range.col_first + old.location.first_data_column;
                first + number(*column)
            }),
        }
    });
    Ok(PivotChartData {
        sheet_id: table.sheet_id,
        table_name: table.name.clone(),
        table_part_uri: table.part_uri.clone(),
        categories,
        series: series.collect(),
        point_count: number(rows.len()),
        cells_before: old.location.range,
        points_before: points_before.collect(),
    })
}
