//! `PivotFields` and `PivotField`.

use super::super::arguments::{argument, at_most, no_arguments, number, position, refused};
use super::{
    Areas, FieldKey, FieldSet, ItemKey, ItemSet, PIVOT_VALUES_FIELD, PivotPart, PivotReport,
    TablePlace, data_field_name, field_name, field_named, index_of, is_same, not_found,
};
use crate::ExcelRuntime;
use crate::calc::CellFormats;
use crate::pivots::{cell_value, data_field_named, item_text, runs};
use excel_model::{
    PivotAxis, PivotBaseItem, PivotField, PivotFunction, PivotShowAs, PivotSort, PivotSubtotal,
    PivotValue,
};
use office_common::{OmArray, OmError, OmResult, OmValue, Rect, WorkbookHandle};

pub(super) const XL_MANUAL: i32 = -4135;
pub(super) const XL_AUTOMATIC: i32 = -4105;
const XL_ASCENDING: i32 = 1;
const XL_DESCENDING: i32 = 2;
pub(super) const XL_TOP: i32 = -4160;
pub(super) const XL_BOTTOM: i32 = -4107;
pub(super) const XL_AT_TOP: i32 = 1;
pub(super) const XL_AT_BOTTOM: i32 = 2;
pub(super) const XL_TABULAR: i32 = 0;
pub(super) const XL_OUTLINE: i32 = 1;
const XL_DATE: i32 = 2;
const XL_NUMBER: i32 = -4145;
const XL_TEXT: i32 = -4158;

/// `XlConsolidationFunction`, in the order that `PivotField.Subtotals` has the functions in.
pub(super) const FUNCTIONS: [(PivotFunction, i32); 11] = [
    (PivotFunction::Sum, -4157),
    (PivotFunction::Count, -4112),
    (PivotFunction::Average, -4106),
    (PivotFunction::Max, -4136),
    (PivotFunction::Min, -4139),
    (PivotFunction::Product, -4149),
    (PivotFunction::CountNumbers, -4113),
    (PivotFunction::StdDev, -4155),
    (PivotFunction::StdDevP, -4156),
    (PivotFunction::Var, -4164),
    (PivotFunction::VarP, -4165),
];

pub(super) const SORT_ORDERS: [(PivotSort, i32); 3] = [
    (PivotSort::Manual, XL_MANUAL),
    (PivotSort::Ascending, XL_ASCENDING),
    (PivotSort::Descending, XL_DESCENDING),
];

/// `XlPivotFieldCalculation`.
pub(super) const CALCULATIONS: [(PivotShowAs, i32); 15] = [
    (PivotShowAs::Normal, -4143),
    (PivotShowAs::Difference, 2),
    (PivotShowAs::Percent, 3),
    (PivotShowAs::PercentDifference, 4),
    (PivotShowAs::RunningTotal, 5),
    (PivotShowAs::PercentOfRow, 6),
    (PivotShowAs::PercentOfColumn, 7),
    (PivotShowAs::PercentOfTotal, 8),
    (PivotShowAs::Index, 9),
    (PivotShowAs::PercentOfParentRow, 10),
    (PivotShowAs::PercentOfParentColumn, 11),
    (PivotShowAs::PercentOfParent, 12),
    (PivotShowAs::PercentOfRunningTotal, 13),
    (PivotShowAs::RankAscending, 14),
    (PivotShowAs::RankDescending, 15),
];

fn number_of<T: PartialEq>(names: &[(T, i32)], value: &T) -> OmValue {
    let mut names = names.iter();
    let found = names.find(|(own, _)| own == value);
    number(found.map_or(0, |(_, number)| *number))
}

/// A field of a pivot table as it is now.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum FieldRef {
    Source(usize),
    Data(usize),
    Values,
}

impl FieldRef {
    pub(super) fn of_axis(field: i64) -> Self {
        usize::try_from(field).map_or(Self::Values, Self::Source)
    }

    /// The number that an axis has for the field.
    pub(super) fn on_axis(self) -> Option<i64> {
        match self {
            Self::Source(field) => i64::try_from(field).ok(),
            Self::Data(_) => None,
            Self::Values => Some(PIVOT_VALUES_FIELD),
        }
    }
}

pub(super) fn key_of(report: &PivotReport, field: FieldRef) -> FieldKey {
    match field {
        FieldRef::Source(field) => {
            let field = report.cache.fields.get(field);
            FieldKey::Source(field.map_or_else(String::new, |field| field.name.clone()))
        }
        FieldRef::Data(place) => FieldKey::Data(place),
        FieldRef::Values => FieldKey::Values,
    }
}

pub(super) fn field_of(report: &PivotReport, key: &FieldKey) -> OmResult<FieldRef> {
    let missing = || not_found("the pivot table does not have the field any more");
    match key {
        FieldKey::Source(name) => {
            let mut fields = report.cache.fields.iter().take(report.table.fields.len());
            let place = fields.position(|field| field.name == *name);
            place.map(FieldRef::Source).ok_or_else(missing)
        }
        FieldKey::Data(place) if *place < report.table.data_fields.len() => {
            Ok(FieldRef::Data(*place))
        }
        FieldKey::Data(_) => Err(missing()),
        FieldKey::Values => Ok(FieldRef::Values),
    }
}

/// The name of a field as the pivot table shows it.
pub(super) fn name_of(report: &PivotReport, field: FieldRef) -> String {
    let PivotReport { table, cache } = report;
    match field {
        FieldRef::Source(field) => {
            field_name(table, cache, i64::try_from(field).unwrap_or(i64::MAX))
        }
        FieldRef::Data(place) => data_field_name(&table.data_fields[place], cache),
        FieldRef::Values => field_name(table, cache, PIVOT_VALUES_FIELD),
    }
}

/// The fields of a collection in their order.
pub(super) fn fields_in(report: &PivotReport, set: FieldSet) -> Vec<FieldRef> {
    let table = &report.table;
    let on_axis = |fields: &[i64]| {
        let shows_values = table.data_fields.len() > 1;
        let fields = fields.iter().map(|field| FieldRef::of_axis(*field));
        let fields = fields.filter(move |field| shows_values || *field != FieldRef::Values);
        fields.collect::<Vec<_>>()
    };
    let sources = || (0..table.fields.len()).map(FieldRef::Source);
    let data = || (0..table.data_fields.len()).map(FieldRef::Data);
    let pages = || {
        table
            .page_fields
            .iter()
            .map(|page| FieldRef::Source(page.field))
    };
    match set {
        FieldSet::All => sources().collect(),
        FieldSet::Row => on_axis(&table.row_fields),
        FieldSet::Column => on_axis(&table.column_fields),
        FieldSet::Page => pages().collect(),
        FieldSet::Data => data().collect(),
        FieldSet::Visible => {
            let mut fields = on_axis(&table.row_fields);
            fields.extend(on_axis(&table.column_fields));
            fields.extend(pages());
            fields.extend(data());
            fields
        }
        FieldSet::Hidden => {
            let shown = fields_in(report, FieldSet::Visible);
            let is_shown = |field: &FieldRef| {
                let FieldRef::Source(number) = field else {
                    return false;
                };
                let mut data = table.data_fields.iter();
                shown.contains(field) || data.any(|data| data.field == *number)
            };
            sources().filter(|field| !is_shown(field)).collect()
        }
        FieldSet::Calculated => {
            let fields = report.cache.fields.iter().take(table.fields.len());
            let fields = fields.enumerate();
            let calculated = fields.filter(|(_, field)| field.formula.is_some());
            calculated
                .map(|(field, _)| FieldRef::Source(field))
                .collect()
        }
    }
}

fn single(cell: Option<(u32, u32)>) -> Vec<Rect> {
    let cell = cell.map(|(row, column)| Rect::single_cell(row, column));
    cell.into_iter().collect()
}

/// The cells with the names of a field.
pub(super) fn label_cells(report: &PivotReport, field: FieldRef) -> OmResult<Vec<Rect>> {
    let table = &report.table;
    let areas = Areas::of(table);
    Ok(match field {
        FieldRef::Data(place) if table.data_fields.len() > 1 => {
            let labels = areas.item_labels().into_iter();
            let own = labels.filter(|cell| cell.field == PIVOT_VALUES_FIELD && cell.item == place);
            own.map(|cell| Rect::single_cell(cell.row, cell.column))
                .collect()
        }
        FieldRef::Data(_) => single(areas.only_data_label()),
        _ => {
            let page = match field {
                FieldRef::Source(field) => {
                    let mut pages = table.page_fields.iter();
                    pages.position(|page| page.field == field)
                }
                _ => None,
            };
            let on_axis = field.on_axis().unwrap_or(i64::MAX);
            single(match page {
                Some(page) => table.page_cell(page),
                None => areas.caption(on_axis),
            })
        }
    })
}

/// The cells of the items of a field, or those with the values of a data field.
fn data_cells(report: &PivotReport, field: FieldRef) -> Vec<Rect> {
    let table = &report.table;
    let areas = Areas::of(table);
    match field {
        FieldRef::Data(place) => {
            let Some(body) = areas.body() else {
                return Vec::new();
            };
            if table.data_fields.len() == 1 {
                return vec![body];
            }
            let lines = |is_rows| runs(&areas.lines_with(is_rows, PIVOT_VALUES_FIELD, place));
            let rows = lines(true).into_iter().map(|(row_first, row_last)| Rect {
                row_first,
                row_last,
                ..body
            });
            let columns = lines(false).into_iter().map(|(col_first, col_last)| Rect {
                col_first,
                col_last,
                ..body
            });
            rows.chain(columns).collect()
        }
        _ => {
            let page = match field {
                FieldRef::Source(field) => {
                    let mut pages = table.page_fields.iter();
                    pages.position(|page| page.field == field)
                }
                _ => None,
            };
            if let Some(page) = page {
                let cell = table.page_cell(page);
                return single(cell.map(|(row, column)| (row, column + 1)));
            }
            let on_axis = field.on_axis().unwrap_or(i64::MAX);
            let labels = areas.item_labels();
            let own = labels.iter().filter(|cell| cell.field == on_axis);
            joined(own.map(|cell| (cell.row, cell.column)))
        }
    }
}

/// Cells as areas, with those that are one above another or side by side in one.
pub(super) fn joined(cells: impl Iterator<Item = (u32, u32)>) -> Vec<Rect> {
    let mut areas = Vec::<Rect>::new();
    for (row, column) in cells {
        match areas.last_mut() {
            Some(last)
                if last.col_first == column
                    && last.col_last == column
                    && last.row_last + 1 == row =>
            {
                last.row_last = row;
            }
            Some(last)
                if last.row_first == row && last.row_last == row && last.col_last + 1 == column =>
            {
                last.col_last = column;
            }
            _ => areas.push(Rect::single_cell(row, column)),
        }
    }
    areas
}

/// The field that a cell of a pivot table belongs to.
pub(super) fn field_at(report: &PivotReport, row: u32, column: u32) -> OmResult<Option<FieldRef>> {
    let table = &report.table;
    let has = |rect: &Rect| {
        (rect.row_first..=rect.row_last).contains(&row)
            && (rect.col_first..=rect.col_last).contains(&column)
    };
    let areas = Areas::of(table);
    let labels = areas.item_labels();
    if let Some(cell) = labels
        .iter()
        .find(|cell| (cell.row, cell.column) == (row, column))
    {
        return Ok(Some(match cell.field {
            PIVOT_VALUES_FIELD => FieldRef::Data(cell.item),
            field => FieldRef::of_axis(field),
        }));
    }
    let mut fields = fields_in(report, FieldSet::Visible);
    // The cells of page fields and of captions, and then those with values.
    fields.sort_by_key(|field| matches!(field, FieldRef::Data(_)));
    for field in fields {
        if label_cells(report, field)?.iter().any(has) || data_cells(report, field).iter().any(has)
        {
            return Ok(Some(field));
        }
    }
    Ok(None)
}

fn data_type(field: &excel_model::PivotCacheField) -> i32 {
    let group = field.group.as_ref();
    let own = group.filter(|group| group.grouping.is_some());
    let items = own.map_or(&field.shared_items, |group| &group.items);
    let has = |kind: fn(&PivotValue) -> bool| items.iter().any(kind);
    if has(|value| matches!(value, PivotValue::Text(_))) {
        XL_TEXT
    } else if has(|value| matches!(value, PivotValue::Date(_))) {
        XL_DATE
    } else if has(|value| matches!(value, PivotValue::Number(_))) {
        XL_NUMBER
    } else {
        XL_TEXT
    }
}

/// Whether a field has the subtotals that `PivotField.Subtotals` has at a place.
fn has_subtotal(field: &PivotField, place: usize) -> bool {
    match place.checked_sub(1).and_then(|place| FUNCTIONS.get(place)) {
        None => field.subtotals.contains(&PivotSubtotal::Default),
        Some((function, _)) => field
            .subtotals
            .contains(&PivotSubtotal::Function(*function)),
    }
}

impl ExcelRuntime {
    pub(super) fn pivot_field_object(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        report: &PivotReport,
        field: FieldRef,
    ) -> OmValue {
        let part = PivotPart::Field(place.clone(), key_of(report, field));
        self.pivot_object(workbook, part)
    }

    /// The field that an index or a name is for in a collection. `PivotFields` knows the names of
    /// data fields too.
    fn field_in(&self, report: &PivotReport, set: FieldSet, index: &OmValue) -> OmResult<FieldRef> {
        let fields = fields_in(report, set);
        let OmValue::Text(name) = index else {
            return Ok(fields[position(index, "PivotFields.Item Index", fields.len())?]);
        };
        let own = fields
            .iter()
            .find(|field| is_same(&name_of(report, **field), name));
        let source = || {
            let field = FieldRef::Source(field_named(&report.table, &report.cache, name)?);
            fields.contains(&field).then_some(field)
        };
        let data = || {
            let is_values = is_same(&name_of(report, FieldRef::Values), name);
            let data = data_field_named(&report.table, &report.cache, name).map(FieldRef::Data);
            let field = data.or(is_values.then_some(FieldRef::Values));
            field.filter(|_| set == FieldSet::All)
        };
        own.copied()
            .or_else(source)
            .or_else(data)
            .ok_or_else(|| not_found(format!("the pivot table has no field '{name}'")))
    }

    pub(super) fn pivot_field_item(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        set: FieldSet,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let index = index_of(args, "PivotFields.Item")?;
        let report = self.open_pivot_report(workbook, place)?;
        let field = self.field_in(&report, set, index)?;
        Ok(self.pivot_field_object(workbook, place, &report, field))
    }

    pub(super) fn pivot_fields_member(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        set: FieldSet,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Item" | "_Default" => self.pivot_field_item(workbook, place, set, args),
            "Count" => {
                no_arguments("PivotFields.Count", args)?;
                let report = self.open_pivot_report(workbook, place)?;
                Ok(number(fields_in(&report, set).len() as u32))
            }
            "Parent" => {
                no_arguments("PivotFields.Parent", args)?;
                Ok(self.pivot_object(workbook, PivotPart::Table(place.clone())))
            }
            _ => Err(OmError::unsupported(format!(
                "PivotFields.{member} is not implemented"
            ))),
        }
    }

    pub(super) fn pivot_field_member(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        key: &FieldKey,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("PivotField.{member}");
        let report = self.open_pivot_report(workbook, place)?;
        let field = field_of(&report, key)?;
        let items = match member {
            "PivotItems" => Some(ItemSet::All),
            "VisibleItems" => Some(ItemSet::Visible),
            "HiddenItems" => Some(ItemSet::Hidden),
            _ => None,
        };
        if member == "PivotFilters" {
            if !matches!(field, FieldRef::Source(_)) {
                return Err(refused(&label, "is only for fields of the source"));
            }
            if !args.is_empty() {
                return self.pivot_filter_item(workbook, (place, Some(key)), args);
            }
            let part = PivotPart::Filters(place.clone(), Some(key.clone()));
            return Ok(self.pivot_object(workbook, part));
        }
        if let Some(result) = self.pivot_field_method(workbook, (place, field), member, args) {
            return result;
        }
        if let Some(set) = items {
            let items = (place, key, set);
            if !args.is_empty() {
                return self.pivot_item_item(workbook, items, args);
            }
            let part = PivotPart::Items(place.clone(), key.clone(), set);
            return Ok(self.pivot_object(workbook, part));
        }
        if member == "Subtotals" {
            at_most(&label, args, 1)?;
            let FieldRef::Source(field) = field else {
                return Err(refused(&label, "is only for fields of the source"));
            };
            let field = &report.table.fields[field];
            if let Some(index) = argument(args, 0) {
                let place = position(index, &label, FUNCTIONS.len() + 1)?;
                return Ok(OmValue::Bool(has_subtotal(field, place)));
            }
            let places = 0..=FUNCTIONS.len();
            let subtotals = places.map(|place| OmValue::Bool(has_subtotal(field, place)));
            let subtotals = OmArray::new(1, FUNCTIONS.len() + 1, subtotals.collect())?;
            return Ok(OmValue::Array(subtotals));
        }
        no_arguments(&label, args)?;
        match member {
            "Name" | "Caption" | "Value" | "_Default" => {
                return Ok(OmValue::Text(name_of(&report, field)));
            }
            "Parent" => return Ok(self.pivot_object(workbook, PivotPart::Table(place.clone()))),
            "Orientation" => return Ok(number(orientation(&report, field))),
            "Position" => {
                let set = match orientation(&report, field) {
                    1 => FieldSet::Row,
                    2 => FieldSet::Column,
                    3 => FieldSet::Page,
                    4 => FieldSet::Data,
                    _ => return Err(refused(&label, "is only for fields that are shown")),
                };
                let mut fields = fields_in(&report, set).into_iter();
                let position = fields.position(|own| own == field);
                return Ok(number(position.map_or(1, |place| place as u32 + 1)));
            }
            "DataRange" => {
                let cells = data_cells(&report, field);
                return self.pivot_range(workbook, place.sheet_id, cells, &label);
            }
            "LabelRange" => {
                let cells = label_cells(&report, field)?;
                return self.pivot_range(workbook, place.sheet_id, cells, &label);
            }
            _ => {}
        }
        match field {
            FieldRef::Data(data) => self.data_field_member(workbook, &report, data, member),
            FieldRef::Source(source) => {
                self.source_field_member(workbook, place, (&report, source), member)
            }
            FieldRef::Values => match member {
                "SourceName" => Ok(OmValue::Text("Data".to_string())),
                "IsCalculated" => Ok(OmValue::Bool(false)),
                _ => Err(OmError::unsupported(format!(
                    "{label} is not implemented for the field with the names of the data fields"
                ))),
            },
        }
    }

    /// The members of a field of the source on any axis.
    fn source_field_member(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        (report, field): (&PivotReport, usize),
        member: &str,
    ) -> OmResult<OmValue> {
        let label = format!("PivotField.{member}");
        let PivotReport { table, cache } = report;
        let definition = &table.fields[field];
        let source = cache.fields.get(field);
        let source = source.ok_or_else(|| not_found("the pivot cache does not have the field"))?;
        let any_hidden = definition.items.iter().any(|item| item.is_hidden);
        Ok(match member {
            "SourceName" => OmValue::Text(source.name.clone()),
            "IsCalculated" => OmValue::Bool(source.formula.is_some()),
            "Formula" => match &source.formula {
                Some(formula) => OmValue::Text(format!("={formula}")),
                None => return Err(refused(&label, "is only for calculated fields")),
            },
            "CurrentPage" => {
                let mut pages = table.page_fields.iter();
                let page = pages.find(|page| page.field == field);
                let page = page.ok_or_else(|| refused(&label, "is only for page fields"))?;
                let item = page
                    .item
                    .and_then(|item| super::items::key_of(report, FieldRef::Source(field), item));
                let item = item.unwrap_or(ItemKey::Everything);
                let key = key_of(report, FieldRef::Source(field));
                self.pivot_object(workbook, PivotPart::Item(place.clone(), key, item))
            }
            "ShowAllItems" => OmValue::Bool(definition.show_all),
            "LayoutForm" => number(if definition.is_outline {
                XL_OUTLINE
            } else {
                XL_TABULAR
            }),
            "LayoutCompactRow" => OmValue::Bool(definition.is_compact),
            "LayoutBlankLine" => OmValue::Bool(definition.insert_blank_row),
            "LayoutPageBreak" => OmValue::Bool(definition.insert_page_break),
            "LayoutSubtotalLocation" => number(if definition.subtotal_on_top {
                XL_AT_TOP
            } else {
                XL_AT_BOTTOM
            }),
            "RepeatLabels" => OmValue::Bool(definition.repeats_items),
            "SubtotalName" => {
                let own = definition.subtotal_caption.clone();
                OmValue::Text(own.unwrap_or_else(|| "? Total".to_string()))
            }
            "AutoSortOrder" => number_of(&SORT_ORDERS, &definition.sort),
            "AutoShowType" | "AutoShowRange" | "AutoShowCount" | "AutoShowField" => {
                Self::auto_show_member(report, field, member).unwrap_or(OmValue::Empty)
            }
            "AutoSortField" => {
                let data = definition
                    .sort_by
                    .filter(|data| *data < table.data_fields.len());
                let field = data.map_or(FieldRef::Source(field), FieldRef::Data);
                OmValue::Text(name_of(report, field))
            }
            "EnableMultiplePageItems" => OmValue::Bool(definition.multiple_items_selected),
            "IncludeNewItemsInFilter" => OmValue::Bool(definition.includes_new_items),
            "AllItemsVisible" => {
                let mut filters = table.filters.iter();
                let is_filtered = filters.any(|filter| filter.field == field);
                let mut pages = table.page_fields.iter();
                let has_page = pages.any(|page| page.field == field && page.item.is_some());
                OmValue::Bool(!any_hidden && !is_filtered && !has_page)
            }
            "DataType" => number(data_type(source)),
            _ => {
                return Err(OmError::unsupported(format!(
                    "{label} is not implemented for a field that is no data field"
                )));
            }
        })
    }

    fn number_format_code(&self, workbook: WorkbookHandle, number: u64) -> OmResult<String> {
        let loaded = &self.runtime_workbook(workbook)?.loaded;
        let styles = loaded.support_parts.styles_summary.as_ref();
        let formats = CellFormats::new(styles, self.calc_context(workbook)?);
        Ok(formats.code(number).to_string())
    }

    fn data_field_member(
        &mut self,
        workbook: WorkbookHandle,
        report: &PivotReport,
        place: usize,
        member: &str,
    ) -> OmResult<OmValue> {
        let label = format!("PivotField.{member}");
        let PivotReport { table, cache } = report;
        let data = &table.data_fields[place];
        let source = cache.fields.get(data.field);
        Ok(match member {
            "SourceName" => {
                OmValue::Text(source.map_or_else(String::new, |field| field.name.clone()))
            }
            "IsCalculated" => OmValue::Bool(source.is_some_and(|source| source.formula.is_some())),
            "Function" => number_of(&FUNCTIONS, &data.function),
            "Calculation" => number_of(&CALCULATIONS, &data.show_as),
            "BaseField" => {
                let base = data.base_field.filter(|base| *base < table.fields.len());
                let base = base.map(|base| name_of(report, FieldRef::Source(base)));
                OmValue::Text(base.unwrap_or_default())
            }
            "BaseItem" => OmValue::Text(match (data.base_item, data.base_field) {
                (PivotBaseItem::Previous, _) => "(previous)".to_string(),
                (PivotBaseItem::Next, _) => "(next)".to_string(),
                (PivotBaseItem::Item(item), Some(base)) if base < table.fields.len() => self
                    .with_pivot_texts(workbook, table.sheet_id, |texts| {
                        Ok(item_text(table, cache, texts, base, item))
                    })?,
                _ => String::new(),
            }),
            "NumberFormat" => {
                let format = u64::from(data.number_format_id.unwrap_or(0));
                OmValue::Text(self.number_format_code(workbook, format)?)
            }
            _ => {
                return Err(OmError::unsupported(format!(
                    "{label} is not implemented for data fields"
                )));
            }
        })
    }
}

/// `XlPivotFieldOrientation`.
pub(super) fn orientation(report: &PivotReport, field: FieldRef) -> i32 {
    let table = &report.table;
    match field {
        FieldRef::Data(_) => 4,
        FieldRef::Source(field) => match table.fields[field].axis {
            Some(PivotAxis::Row) => 1,
            Some(PivotAxis::Column) => 2,
            Some(PivotAxis::Page) => 3,
            _ => 0,
        },
        FieldRef::Values if table.data_fields.len() < 2 => 0,
        FieldRef::Values if table.row_fields.contains(&PIVOT_VALUES_FIELD) => 1,
        FieldRef::Values => 2,
    }
}

/// The value of an item as an object model value.
pub(super) fn shown_value(value: &PivotValue) -> OmValue {
    OmValue::from(cell_value(value))
}
