//! The cell of a pivot table that shows a data field for given items, as `GETPIVOTDATA` finds it.

use excel_model::{
    PivotCache, PivotGroupUnit, PivotGrouping, PivotItem, PivotItemKind, PivotTable, PivotValue,
};
use office_common::{CellValue, OmResult};
use std::collections::BTreeMap;

use super::cells::AxisField;
use super::labels::{Extent, data_field_name, field_name};
use super::lines::stored_places;
use super::parts::PivotReport;
use super::{cells::axis_fields, item_value};

fn is_same(left: &str, right: &str) -> bool {
    left.to_lowercase() == right.to_lowercase()
}

/// The number of the data field with a name: its own, or that of its source.
pub(crate) fn data_field_named(
    table: &PivotTable,
    cache: &PivotCache,
    name: &str,
) -> Option<usize> {
    let mut own = table.data_fields.iter();
    let own = own.position(|data| is_same(&data_field_name(data, cache), name));
    own.or_else(|| {
        let mut fields = table.data_fields.iter();
        fields.position(|data| {
            let source = cache.fields.get(data.field);
            source.is_some_and(|field| is_same(&field.name, name))
        })
    })
}

/// The number of the field with a name, as the pivot table shows it or as the source has it.
pub(crate) fn field_named(table: &PivotTable, cache: &PivotCache, name: &str) -> Option<usize> {
    let mut fields = 0..table.fields.len();
    let shown = fields.find(|field| {
        let field = i64::try_from(*field).unwrap_or(i64::MAX);
        is_same(&field_name(table, cache, field), name)
    });
    shown.or_else(|| {
        let mut fields = cache.fields.iter().take(table.fields.len());
        fields.position(|field| is_same(&field.name, name))
    })
}

/// Tells whether an argument names an item. `number_of` reads a text as a number or a date.
fn names_item(
    item: &PivotItem,
    value: &PivotValue,
    step: Option<usize>,
    named: &CellValue,
    number_of: &dyn Fn(&str) -> Option<f64>,
) -> bool {
    let text = match named {
        CellValue::Text(text) => Some(text.clone()),
        CellValue::RichText(text) => Some(text.as_str().to_string()),
        CellValue::Number(number) => Some(number.to_string()),
        CellValue::Bool(flag) => Some(if *flag { "TRUE" } else { "FALSE" }.to_string()),
        CellValue::Blank => Some(String::new()),
        _ => None,
    };
    let Some(text) = text else {
        return false;
    };
    if item.caption.as_ref().is_some_and(|own| is_same(own, &text)) {
        return true;
    }
    let number = match named {
        CellValue::Number(number) => Some(*number),
        _ => number_of(&text),
    };
    // The parts of a day or of a year have numbers, such as 3 for March.
    if let (Some(step), CellValue::Number(number)) = (step, named)
        && *number == step as f64
    {
        return true;
    }
    match value {
        PivotValue::Missing => text.is_empty() || is_same(&text, "(blank)"),
        PivotValue::Number(own) | PivotValue::Date(own) => {
            number.is_some_and(|number| (number - own).abs() <= own.abs() * 1e-14)
        }
        PivotValue::Text(own) => is_same(own, &text),
        PivotValue::Bool(own) => is_same(if *own { "TRUE" } else { "FALSE" }, &text),
        PivotValue::Error(own) => is_same(own.as_lexical_str(), &text),
    }
}

/// The place of the item of a field that an argument names.
pub(crate) fn item_named(
    report: &PivotReport,
    field: usize,
    named: &CellValue,
    number_of: &dyn Fn(&str) -> Option<f64>,
) -> Option<usize> {
    let PivotReport { table, cache } = report;
    let group = cache.fields.get(field)?.group.as_ref();
    let has_steps = matches!(
        group.and_then(|group| group.grouping.as_ref()),
        Some(PivotGrouping::Steps {
            unit: PivotGroupUnit::Seconds
                | PivotGroupUnit::Minutes
                | PivotGroupUnit::Hours
                | PivotGroupUnit::Days
                | PivotGroupUnit::Months
                | PivotGroupUnit::Quarters,
            ..
        })
    );
    let mut items = table.fields.get(field)?.items.iter().enumerate();
    let found = items.find(|(place, item)| {
        let PivotItemKind::Data(number) = item.kind else {
            return false;
        };
        let value = item_value(table, cache, field, *place);
        let step = has_steps.then_some(number);
        value.is_some_and(|value| names_item(item, value, step, named, number_of))
    });
    found.map(|(place, _)| place)
}

/// The cell with the value of a data field for the items of some fields, by the numbers of the
/// fields and the places of the items. Fields that are not named stand for all of their items.
pub(crate) fn cell_of(
    table: &PivotTable,
    data_field: usize,
    items: &BTreeMap<usize, usize>,
) -> OmResult<Option<(u32, u32)>> {
    let mut left = items.clone();
    for page in &table.page_fields {
        if let Some(item) = left.remove(&page.field)
            && page.item != Some(item)
        {
            return Ok(None);
        }
    }
    let mut line_of = |is_rows: bool| -> OmResult<Option<usize>> {
        let mut wanted = Vec::new();
        let mut is_over = false;
        for field in axis_fields(table, is_rows)? {
            let AxisField::Items(field) = field else {
                continue;
            };
            match left.remove(&field) {
                Some(_) if is_over => return Ok(None),
                Some(item) => wanted.push(item),
                None => is_over = true,
            }
        }
        let places = stored_places(table, is_rows)?;
        Ok(places.iter().position(|place| {
            place.as_ref().is_some_and(|place| {
                place.items == wanted
                    && place.function.is_none()
                    && place.data_field.is_none_or(|own| own == data_field)
            })
        }))
    };
    let (Some(row), Some(column)) = (line_of(true)?, line_of(false)?) else {
        return Ok(None);
    };
    if !left.is_empty() {
        return Ok(None);
    }
    let extent = Extent::stored(table);
    let range = table.location.range;
    let at = |first: u32, labels: usize, line: usize| {
        u32::try_from(labels + line).ok().map(|place| first + place)
    };
    let row = at(range.row_first, extent.header_rows, row);
    let column = at(range.col_first, extent.label_columns, column);
    let cell = row.zip(column);
    Ok(cell.filter(|(row, column)| *row <= range.row_last && *column <= range.col_last))
}

/// The cell with the value of a data field for the items that pairs of a field and an item name.
/// `item_of` gives the place of the item of a field that has a name.
pub(crate) fn value_cell(
    report: &PivotReport,
    data_field: &str,
    pairs: &[(String, CellValue)],
    item_of: &dyn Fn(usize, &CellValue) -> Option<usize>,
) -> OmResult<Option<(u32, u32)>> {
    let is_only = data_field.is_empty() && report.table.data_fields.len() == 1;
    let data_field = if is_only {
        Some(0)
    } else {
        data_field_named(&report.table, &report.cache, data_field)
    };
    let Some(data_field) = data_field else {
        return Ok(None);
    };
    let mut items = BTreeMap::new();
    for (field, item) in pairs {
        let Some(field) = field_named(&report.table, &report.cache, field) else {
            return Ok(None);
        };
        let Some(item) = item_of(field, item) else {
            return Ok(None);
        };
        if items
            .insert(field, item)
            .is_some_and(|before| before != item)
        {
            return Ok(None);
        }
    }
    cell_of(&report.table, data_field, &items)
}
