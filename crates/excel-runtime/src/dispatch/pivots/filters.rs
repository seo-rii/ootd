//! `PivotFilters` and `PivotFilter`: the filters of a field by its labels, dates, or values.

use super::super::super::pivots::item_value;
use super::super::super::{ExcelRuntime, RuntimeObjectKind};
use super::super::arguments::{
    argument, at_most, bool_arg, no_arguments, number, number_arg, position, refused, text_arg,
};
use super::changes::any_text;
use super::fields::{FieldRef, field_of, key_of, name_of};
use super::{FieldKey, PivotPart, PivotReport, TablePlace, index_of, not_found, text_or_empty};
use excel_model::{PivotFilter, PivotTop, PivotTopKind, PivotValue};
use office_common::{CellValue, OmError, OmResult, OmValue, WorkbookHandle};

/// The kinds of filters as files name them, in the order of `XlPivotFilterType`, which starts at 1.
/// Those for the highest and lowest values are the same in files, so they have their own table.
const KINDS: [&str; 62] = [
    "valueEqual",
    "valueNotEqual",
    "valueGreaterThan",
    "valueGreaterThanOrEqual",
    "valueLessThan",
    "valueLessThanOrEqual",
    "valueBetween",
    "valueNotBetween",
    "captionEqual",
    "captionNotEqual",
    "captionBeginsWith",
    "captionNotBeginsWith",
    "captionEndsWith",
    "captionNotEndsWith",
    "captionContains",
    "captionNotContains",
    "captionGreaterThan",
    "captionGreaterThanOrEqual",
    "captionLessThan",
    "captionLessThanOrEqual",
    "captionBetween",
    "captionNotBetween",
    "dateEqual",
    "dateNotEqual",
    "dateOlderThan",
    "dateOlderThanOrEqual",
    "dateNewerThan",
    "dateNewerThanOrEqual",
    "dateBetween",
    "dateNotBetween",
    "tomorrow",
    "today",
    "yesterday",
    "nextWeek",
    "thisWeek",
    "lastWeek",
    "nextMonth",
    "thisMonth",
    "lastMonth",
    "nextQuarter",
    "thisQuarter",
    "lastQuarter",
    "nextYear",
    "thisYear",
    "lastYear",
    "yearToDate",
    "Q1",
    "Q2",
    "Q3",
    "Q4",
    "M1",
    "M2",
    "M3",
    "M4",
    "M5",
    "M6",
    "M7",
    "M8",
    "M9",
    "M10",
    "M11",
    "M12",
];

/// The first kinds of `XlPivotFilterType`.
const TOP_KINDS: [(PivotTopKind, bool, &str); 6] = [
    (PivotTopKind::Items, true, "count"),
    (PivotTopKind::Items, false, "count"),
    (PivotTopKind::Percent, true, "percent"),
    (PivotTopKind::Percent, false, "percent"),
    (PivotTopKind::Sum, true, "sum"),
    (PivotTopKind::Sum, false, "sum"),
];

/// How a condition is written that a kind of filter states: the operator, and what comes around
/// the value.
fn conditions(kind: &str, values: &[String]) -> Vec<(String, String)> {
    let first = values.first().cloned().unwrap_or_default();
    let second = values.get(1).cloned().unwrap_or_default();
    let of = |operator: &str, value: String| (operator.to_string(), value);
    let plain = kind
        .trim_start_matches("value")
        .trim_start_matches("caption")
        .trim_start_matches("date");
    match plain {
        "Equal" => vec![of("equal", first)],
        "NotEqual" => vec![of("notEqual", first)],
        "BeginsWith" => vec![of("equal", format!("{first}*"))],
        "NotBeginsWith" => vec![of("notEqual", format!("{first}*"))],
        "EndsWith" => vec![of("equal", format!("*{first}"))],
        "NotEndsWith" => vec![of("notEqual", format!("*{first}"))],
        "Contains" => vec![of("equal", format!("*{first}*"))],
        "NotContains" => vec![of("notEqual", format!("*{first}*"))],
        "GreaterThan" | "NewerThan" => vec![of("greaterThan", first)],
        "GreaterThanOrEqual" | "NewerThanOrEqual" => vec![of("greaterThanOrEqual", first)],
        "LessThan" | "OlderThan" => vec![of("lessThan", first)],
        "LessThanOrEqual" | "OlderThanOrEqual" => vec![of("lessThanOrEqual", first)],
        "Between" => vec![
            of("greaterThanOrEqual", first),
            of("lessThanOrEqual", second),
        ],
        "NotBetween" => vec![of("lessThan", first), of("greaterThan", second)],
        _ => Vec::new(),
    }
}

/// `XlPivotFilterType`.
fn type_of(filter: &PivotFilter) -> Option<u32> {
    let place = match filter.top {
        Some(top) => TOP_KINDS
            .iter()
            .position(|(kind, is_highest, _)| (*kind, *is_highest) == (top.kind, top.is_highest)),
        None => {
            let place = KINDS.iter().position(|kind| *kind == filter.kind);
            place.map(|place| place + TOP_KINDS.len())
        }
    };
    u32::try_from(place? + 1).ok()
}

/// The filters of one field, or of all.
fn filters_of(report: &PivotReport, field: Option<FieldRef>) -> Vec<&PivotFilter> {
    let filters = report.table.filters.iter();
    let own =
        filters.filter(|filter| field.is_none_or(|field| field == FieldRef::Source(filter.field)));
    own.collect()
}

impl ExcelRuntime {
    fn pivot_filter_object(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        id: u32,
    ) -> OmValue {
        self.pivot_object(workbook, PivotPart::Filter(place.clone(), id))
    }

    pub(super) fn pivot_filter_item(
        &mut self,
        workbook: WorkbookHandle,
        (place, key): (&TablePlace, Option<&FieldKey>),
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        const LABEL: &str = "PivotFilters.Item";
        let index = index_of(args, LABEL)?;
        let report = self.open_pivot_report(workbook, place)?;
        let field = key.map(|key| field_of(&report, key)).transpose()?;
        let filters = filters_of(&report, field);
        let id = filters[position(index, LABEL, filters.len())?].id;
        Ok(self.pivot_filter_object(workbook, place, id))
    }

    pub(super) fn pivot_filters_member(
        &mut self,
        workbook: WorkbookHandle,
        (place, key): (&TablePlace, Option<&FieldKey>),
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("PivotFilters.{member}");
        match member {
            "Item" | "_Default" => self.pivot_filter_item(workbook, (place, key), args),
            "Count" => {
                no_arguments(&label, args)?;
                let report = self.open_pivot_report(workbook, place)?;
                let field = key.map(|key| field_of(&report, key)).transpose()?;
                Ok(number(filters_of(&report, field).len() as u32))
            }
            "Parent" => {
                no_arguments(&label, args)?;
                let part = match key {
                    Some(key) => PivotPart::Field(place.clone(), key.clone()),
                    None => PivotPart::Table(place.clone()),
                };
                Ok(self.pivot_object(workbook, part))
            }
            "Add" | "Add2" => match key {
                Some(key) => self.add_pivot_filter(workbook, (place, key), &label, args),
                None => Err(refused(&label, "is only for the filters of a field")),
            },
            _ => Err(OmError::unsupported(format!("{label} is not implemented"))),
        }
    }

    /// `PivotFilters.Add(Type, DataField, Value1, Value2, Order, Name, Description,
    /// MemberPropertyField, WholeDayFilter)`.
    fn add_pivot_filter(
        &mut self,
        workbook: WorkbookHandle,
        (place, key): (&TablePlace, &FieldKey),
        label: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        at_most(label, args, 9)?;
        if argument(args, 4).is_some() || argument(args, 7).is_some() {
            return Err(OmError::unsupported(format!(
                "{label} with an order or a member property is not implemented"
            )));
        }
        let report = self.open_pivot_report(workbook, place)?;
        let FieldRef::Source(field) = field_of(&report, key)? else {
            return Err(refused(label, "is only for fields of the source"));
        };
        let kind = argument(args, 0).ok_or_else(|| refused(label, "needs a type"))?;
        let kind = position(kind, label, TOP_KINDS.len() + KINDS.len())?;
        let (top, kind) = match TOP_KINDS.get(kind) {
            Some((top, is_highest, name)) => (Some((*top, *is_highest)), *name),
            None => (None, KINDS[kind - TOP_KINDS.len()]),
        };
        let is_about_values = top.is_some() || kind.starts_with("value");
        let data_field = if is_about_values {
            let field = argument(args, 1).ok_or_else(|| refused(label, "needs a data field"))?;
            Some(self.data_field_argument(workbook, place, (&report, field), label)?)
        } else {
            None
        };
        let value = |place: usize| {
            argument(args, place).ok_or_else(|| refused(label, "needs a value to compare with"))
        };
        let count = match kind {
            _ if top.is_some() => 1,
            _ if kind.ends_with("Between") => 2,
            _ if ["value", "caption", "date"]
                .iter()
                .any(|own| kind.starts_with(own)) =>
            {
                1
            }
            _ => 0,
        };
        let is_date = kind.starts_with("date");
        let numbers = self.numbers_in_text(workbook)?;
        let date = |value: &OmValue| match value {
            OmValue::Text(text) => {
                numbers(text).ok_or_else(|| OmError::type_mismatch(format!("{label} needs a date")))
            }
            value => number_arg(value, label),
        };
        let values = (2..2 + count).map(|place| {
            let value = value(place)?;
            if kind.starts_with("caption") {
                return any_text(value, label);
            }
            let number = if is_date {
                date(value)?
            } else {
                number_arg(value, label)?
            };
            Ok(CellValue::number_lexical(number))
        });
        let values = values.collect::<OmResult<Vec<_>>>()?;
        let is_whole = argument(args, 8).map(|value| bool_arg(value, label));
        if is_whole.transpose()? == Some(true) && has_times(&report, field) {
            return Err(OmError::unsupported(format!(
                "{label} with whole days for dates with times is not implemented"
            )));
        }
        let text = |place: usize| argument(args, place).map(|text| text_arg(text, label));
        let texts = if kind.starts_with("caption") {
            [values.first().cloned(), values.get(1).cloned()]
        } else {
            [None, None]
        };
        let top = match (top, data_field) {
            (Some((kind, is_highest)), Some(data_field)) => Some(PivotTop {
                kind,
                amount: number_arg(value(2)?, label)?,
                is_highest,
                data_field,
            }),
            _ => None,
        };
        let filter = PivotFilter {
            id: 0,
            field,
            name: text(5).transpose()?,
            description: text(6).transpose()?,
            kind: kind.to_string(),
            data_field,
            top,
            conditions: match top {
                Some(_) => Vec::new(),
                None => conditions(kind, &values),
            },
            texts,
            has_whole_days: false,
        };
        let id = self.change_pivot_table(workbook, place, |editor| editor.add_filter(filter))?;
        Ok(self.pivot_filter_object(workbook, place, id))
    }

    /// The data field that an argument is for: an object for it, or its name.
    fn data_field_argument(
        &self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        (report, value): (&PivotReport, &OmValue),
        label: &str,
    ) -> OmResult<usize> {
        let missing = || refused(label, "needs a data field of the same pivot table");
        match value {
            OmValue::Object(handle) => match self.runtime_object(*handle)? {
                RuntimeObjectKind::Pivot {
                    workbook: own,
                    part: PivotPart::Field(table, key),
                } if own == workbook && table == *place => match field_of(report, &key)? {
                    FieldRef::Data(data) => Ok(data),
                    _ => Err(missing()),
                },
                _ => Err(missing()),
            },
            OmValue::Text(name) => {
                let PivotReport { table, cache } = report;
                super::data_field_named(table, cache, name).ok_or_else(missing)
            }
            _ => Err(missing()),
        }
    }

    pub(super) fn pivot_filter_member(
        &mut self,
        workbook: WorkbookHandle,
        (place, id): (&TablePlace, u32),
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("PivotFilter.{member}");
        no_arguments(&label, args)?;
        let report = self.open_pivot_report(workbook, place)?;
        let mut filters = report.table.filters.iter();
        let filter = filters.find(|filter| filter.id == id);
        let filter = filter.ok_or_else(|| not_found("the pivot filter does not exist any more"))?;
        let value = |place: usize| {
            let text = match (filter.top, &filter.texts[place]) {
                (Some(top), _) if place == 0 => return Some(number(top.amount)),
                (_, Some(text)) => return Some(OmValue::Text(text.clone())),
                _ => &filter.conditions.get(place)?.1,
            };
            let value = text.parse::<f64>().map(number);
            Some(value.unwrap_or_else(|_| OmValue::Text(text.clone())))
        };
        let nothing = || refused(&label, "is not for a filter of this kind");
        Ok(match member {
            "Parent" | "PivotField" => {
                let key = key_of(&report, FieldRef::Source(filter.field));
                self.pivot_object(workbook, PivotPart::Field(place.clone(), key))
            }
            "FilterType" => number(type_of(filter).ok_or_else(nothing)?),
            "DataField" => {
                let data = filter.data_field.ok_or_else(nothing)?;
                self.pivot_object(
                    workbook,
                    PivotPart::Field(place.clone(), FieldKey::Data(data)),
                )
            }
            "Value1" => value(0).ok_or_else(nothing)?,
            "Value2" => value(1).ok_or_else(nothing)?,
            "Active" => OmValue::Bool(true),
            "Order" => {
                let filters = filters_of(&report, Some(FieldRef::Source(filter.field)));
                let place = filters.iter().position(|own| own.id == id);
                number(place.map_or(1, |place| place as u32 + 1))
            }
            "Name" => text_or_empty(filter.name.as_ref()),
            "Description" => text_or_empty(filter.description.as_ref()),
            "Delete" => {
                self.change_pivot_table(workbook, place, |editor| {
                    editor.table.filters.retain(|filter| filter.id != id);
                    Ok(())
                })?;
                OmValue::Empty
            }
            _ => {
                return Err(OmError::unsupported(format!("{label} is not implemented")));
            }
        })
    }

    /// `PivotField.AutoShowType`, `AutoShowRange`, `AutoShowCount`, and `AutoShowField`.
    pub(super) fn auto_show_member(
        report: &PivotReport,
        field: usize,
        member: &str,
    ) -> Option<OmValue> {
        let table = &report.table;
        let mut filters = table.filters.iter().filter(|filter| filter.field == field);
        let of_filter = || {
            let top = filters.find_map(|filter| filter.top)?;
            (top.kind == PivotTopKind::Items).then_some(top)
        };
        let top = table.fields[field].automatic_show.or_else(of_filter);
        Some(match member {
            "AutoShowType" => number(match top {
                Some(_) => super::fields::XL_AUTOMATIC,
                None => super::fields::XL_MANUAL,
            }),
            "AutoShowRange" => number(match top {
                Some(top) if !top.is_highest => super::fields::XL_BOTTOM,
                _ => super::fields::XL_TOP,
            }),
            "AutoShowCount" => number(top.map_or(10.0, |top| top.amount)),
            "AutoShowField" => {
                let data = top.map(|top| top.data_field);
                let data = data.filter(|data| *data < table.data_fields.len());
                let name = data.map(|data| name_of(report, FieldRef::Data(data)));
                OmValue::Text(name.unwrap_or_default())
            }
            _ => return None,
        })
    }
}

/// Whether some items of a field are dates that are not whole days.
fn has_times(report: &PivotReport, field: usize) -> bool {
    let mut items = 0..report.table.fields[field].items.len();
    items.any(|item| {
        let value = item_value(&report.table, &report.cache, field, item);
        matches!(value, Some(PivotValue::Date(date)) if date.fract() != 0.0)
    })
}
