//! `PivotItems` and `PivotItem`.

use super::super::arguments::{no_arguments, number, position, refused};
use super::fields::{FieldRef, field_of, joined, name_of};
use super::{
    Areas, FieldKey, ItemKey, ItemSet, PIVOT_VALUES_FIELD, PivotPart, PivotReport, TablePlace,
    index_of, is_same, not_found,
};
use crate::ExcelRuntime;
use crate::pivots::{item_named, item_text, item_value, records_of_item, runs};
use excel_model::PivotItemKind;
use office_common::{CellValue, OmError, OmResult, OmValue, Rect, WorkbookHandle};

/// The name of the item that stands for all items of a page field.
pub(super) const EVERYTHING: &str = "(All)";

/// What an item object needs to find its item again.
pub(super) fn key_of(report: &PivotReport, field: FieldRef, item: usize) -> Option<ItemKey> {
    match field {
        FieldRef::Source(field) => {
            let value = item_value(&report.table, &report.cache, field, item)?;
            Some(ItemKey::Value(value.clone()))
        }
        FieldRef::Values => Some(ItemKey::Data(item)),
        FieldRef::Data(_) => None,
    }
}

/// The places of the items of a field that a collection has.
pub(super) fn items_in(report: &PivotReport, field: FieldRef, set: ItemSet) -> Vec<usize> {
    let table = &report.table;
    match field {
        FieldRef::Values if set != ItemSet::Hidden => (0..table.data_fields.len()).collect(),
        FieldRef::Values | FieldRef::Data(_) => Vec::new(),
        FieldRef::Source(field) => {
            let items = table.fields[field].items.iter().enumerate();
            let items = items.filter(|(_, item)| match (item.kind, set) {
                (PivotItemKind::Data(_), ItemSet::All) => true,
                (PivotItemKind::Data(_), ItemSet::Visible) => !item.is_hidden,
                (PivotItemKind::Data(_), ItemSet::Hidden) => item.is_hidden,
                _ => false,
            });
            items.map(|(place, _)| place).collect()
        }
    }
}

/// The place of the item that an object stands for.
pub(super) fn place_of(report: &PivotReport, field: FieldRef, item: &ItemKey) -> OmResult<usize> {
    let found = match item {
        ItemKey::Everything => None,
        ItemKey::Data(place) => (*place < report.table.data_fields.len()).then_some(*place),
        ItemKey::Value(value) => {
            let mut places = items_in(report, field, ItemSet::All).into_iter();
            let FieldRef::Source(field) = field else {
                return Err(not_found("the field has no items"));
            };
            places.find(|place| {
                item_value(&report.table, &report.cache, field, *place) == Some(value)
            })
        }
    };
    found.ok_or_else(|| not_found("the pivot field does not have the item any more"))
}

type Items<'a> = (&'a TablePlace, &'a FieldKey, ItemSet);

impl ExcelRuntime {
    /// The name of an item as the pivot table shows it.
    fn pivot_item_name(
        &self,
        workbook: WorkbookHandle,
        report: &PivotReport,
        field: FieldRef,
        item: usize,
    ) -> OmResult<String> {
        let PivotReport { table, cache } = report;
        match field {
            FieldRef::Source(field) => self.with_pivot_texts(workbook, table.sheet_id, |texts| {
                Ok(item_text(table, cache, texts, field, item))
            }),
            _ => Ok(name_of(report, FieldRef::Data(item))),
        }
    }

    /// The item with a name among some items of a field: the name that the pivot table shows, or
    /// the same number or date in another format than that of the field.
    pub(super) fn named_pivot_item(
        &self,
        workbook: WorkbookHandle,
        report: &PivotReport,
        (field, items): (FieldRef, &[usize]),
        name: &str,
    ) -> OmResult<Option<usize>> {
        for item in items {
            if is_same(&self.pivot_item_name(workbook, report, field, *item)?, name) {
                return Ok(Some(*item));
            }
        }
        let FieldRef::Source(field) = field else {
            return Ok(None);
        };
        let number_of = self.numbers_in_text(workbook)?;
        let found = item_named(
            report,
            field,
            &CellValue::Text(name.to_string()),
            &number_of,
        );
        Ok(found.filter(|item| items.contains(item)))
    }

    pub(super) fn pivot_item_item(
        &mut self,
        workbook: WorkbookHandle,
        (place, key, set): Items<'_>,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        const LABEL: &str = "PivotItems.Item";
        let index = index_of(args, LABEL)?;
        let report = self.open_pivot_report(workbook, place)?;
        let field = field_of(&report, key)?;
        let items = items_in(&report, field, set);
        let item = match index {
            OmValue::Text(name) => {
                let mut found = None;
                for item in &items {
                    if is_same(
                        &self.pivot_item_name(workbook, &report, field, *item)?,
                        name,
                    ) {
                        found = Some(*item);
                        break;
                    }
                }
                // A number or a date in another format than that of the field.
                if let (None, FieldRef::Source(field)) = (found, field) {
                    let number_of = self.numbers_in_text(workbook)?;
                    let name = CellValue::Text(name.clone());
                    found = item_named(&report, field, &name, &number_of);
                    found = found.filter(|item| items.contains(item));
                }
                let missing = || not_found(format!("the pivot field has no item '{name}'"));
                found.ok_or_else(missing)?
            }
            _ => items[position(index, LABEL, items.len())?],
        };
        let item = key_of(&report, field, item);
        let item = item.ok_or_else(|| not_found("the pivot field does not have the item"))?;
        Ok(self.pivot_object(workbook, PivotPart::Item(place.clone(), key.clone(), item)))
    }

    pub(super) fn pivot_items_member(
        &mut self,
        workbook: WorkbookHandle,
        items: Items<'_>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let (place, key, set) = items;
        match member {
            "Item" | "_Default" => self.pivot_item_item(workbook, items, args),
            "Count" => {
                no_arguments("PivotItems.Count", args)?;
                let report = self.open_pivot_report(workbook, place)?;
                let field = field_of(&report, key)?;
                Ok(number(items_in(&report, field, set).len() as u32))
            }
            "Parent" => {
                no_arguments("PivotItems.Parent", args)?;
                let part = PivotPart::Field(place.clone(), key.clone());
                Ok(self.pivot_object(workbook, part))
            }
            _ => Err(OmError::unsupported(format!(
                "PivotItems.{member} is not implemented"
            ))),
        }
    }

    pub(super) fn pivot_item_member(
        &mut self,
        workbook: WorkbookHandle,
        (place, key, item): (&TablePlace, &FieldKey, &ItemKey),
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("PivotItem.{member}");
        no_arguments(&label, args)?;
        if member == "Parent" {
            let part = PivotPart::Field(place.clone(), key.clone());
            return Ok(self.pivot_object(workbook, part));
        }
        if *item == ItemKey::Everything {
            return match member {
                "Name" | "Caption" | "Value" | "SourceName" | "_Default" => {
                    Ok(OmValue::Text(EVERYTHING.to_string()))
                }
                _ => Err(refused(
                    &label,
                    "is not for the item that stands for all items",
                )),
            };
        }
        let report = self.open_pivot_report(workbook, place)?;
        let field = field_of(&report, key)?;
        let item = place_of(&report, field, item)?;
        let on_axis = field.on_axis().unwrap_or(PIVOT_VALUES_FIELD);
        let definition = match field {
            FieldRef::Source(field) => Some(&report.table.fields[field].items[item]),
            _ => None,
        };
        Ok(match member {
            "Name" | "Caption" | "Value" | "_Default" => {
                OmValue::Text(self.pivot_item_name(workbook, &report, field, item)?)
            }
            "SourceName" => match field {
                FieldRef::Source(field) => {
                    let value = item_value(&report.table, &report.cache, field, item);
                    value.map_or(OmValue::Empty, super::fields::shown_value)
                }
                _ => OmValue::Text(name_of(&report, FieldRef::Data(item))),
            },
            "Visible" => OmValue::Bool(definition.is_none_or(|item| !item.is_hidden)),
            "ShowDetail" | "DrilledDown" => {
                OmValue::Bool(definition.is_none_or(|item| item.is_expanded))
            }
            "IsCalculated" => OmValue::Bool(definition.is_some_and(|item| item.is_calculated)),
            "Position" => {
                let mut items = items_in(&report, field, ItemSet::All).into_iter();
                let position = items.position(|own| own == item);
                number(position.map_or(1, |place| place as u32 + 1))
            }
            "RecordCount" => {
                let FieldRef::Source(field) = field else {
                    return Err(refused(
                        &label,
                        "is only for items of a field of the source",
                    ));
                };
                let loaded = &self.runtime_workbook(workbook)?.loaded;
                let cache = loaded.read_pivot_cache(&report.cache.part_uri)?;
                let is_1904 = loaded.state.model().date1904;
                number(records_of_item(
                    &report.table,
                    &cache,
                    (field, item),
                    is_1904,
                )?)
            }
            "LabelRange" => {
                let labels = Areas::of(&report.table).item_labels();
                let own = labels
                    .iter()
                    .filter(|cell| cell.field == on_axis && cell.item == item);
                let cells = joined(own.map(|cell| (cell.row, cell.column)));
                return self.pivot_range(workbook, place.sheet_id, cells, &label);
            }
            "DataRange" => {
                let cells = values_of(&report, on_axis, item);
                return self.pivot_range(workbook, place.sheet_id, cells, &label);
            }
            _ => {
                return Err(OmError::unsupported(format!("{label} is not implemented")));
            }
        })
    }
}

/// The cells with the values that belong to an item. Those of the grand totals do not.
fn values_of(report: &PivotReport, field: i64, item: usize) -> Vec<Rect> {
    let table = &report.table;
    let areas = Areas::of(table);
    let Some(body) = areas.body() else {
        return Vec::new();
    };
    let without_totals = areas.without_grand_totals(body);
    let rows = runs(&areas.lines_with(true, field, item)).into_iter();
    let rows = rows.map(|(row_first, row_last)| Rect {
        row_first,
        row_last,
        ..without_totals
    });
    let columns = runs(&areas.lines_with(false, field, item)).into_iter();
    let columns = columns.map(|(col_first, col_last)| Rect {
        col_first,
        col_last,
        ..without_totals
    });
    rows.chain(columns).collect()
}
