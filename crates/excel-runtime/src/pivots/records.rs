//! The records of a pivot cache as the items of a pivot table's fields.

use excel_model::{
    PivotCache, PivotGroupUnit, PivotGrouping, PivotItemKind, PivotRecordValue, PivotTable,
    PivotValue,
};
use office_common::{OmError, OmResult};
use std::collections::BTreeMap;

use crate::calc::date_time::civil_from_days;

/// The days from the first day of the 1900 date system to that of the 1904 date system.
const DAYS_TO_1904: f64 = 1462.0;
/// The serial number of 1970-01-01 in the 1900 date system.
const SERIAL_OF_1970: i64 = 25_569;

/// The records of a cache, with what is needed to look items up.
pub(super) struct Records<'c> {
    cache: &'c PivotCache,
    records: &'c [Vec<PivotRecordValue>],
    /// The place of each field's value in a record, if records have it.
    places: Vec<Option<usize>>,
    is_1904: bool,
}

/// The year, the month, and the day of a serial number.
pub(crate) fn date_of(serial: f64, is_1904: bool) -> (i64, u32, u32) {
    let serial = if is_1904 {
        serial + DAYS_TO_1904
    } else {
        serial
    };
    let day = serial.floor() as i64;
    // Excel has a day too many in 1900.
    match day {
        60 => (1900, 2, 29),
        day if day < 60 => civil_from_days(day - SERIAL_OF_1970 + 1),
        day => civil_from_days(day - SERIAL_OF_1970),
    }
}

/// The days before each month of a leap year, which the groups by days have.
const DAYS_BEFORE_MONTH: [usize; 12] = [0, 31, 60, 91, 121, 152, 182, 213, 244, 274, 305, 335];

/// The number of the group of a value. The first group is for what comes before the start and the
/// last one for what comes after the end.
pub(super) fn step_of(
    value: f64,
    unit: PivotGroupUnit,
    (start, end, interval): (f64, f64, f64),
    count: usize,
    is_1904: bool,
) -> usize {
    let last = count.saturating_sub(1);
    if value < start {
        return 0;
    }
    if value > end {
        return last;
    }
    let seconds = ((value - value.floor()) * 86_400.0).round() as usize % 86_400;
    let steps = || ((value - start) / interval.max(f64::MIN_POSITIVE)).floor() as usize;
    let step = match unit {
        PivotGroupUnit::Number => steps(),
        PivotGroupUnit::Days if interval > 1.0 => steps(),
        PivotGroupUnit::Seconds => seconds % 60,
        PivotGroupUnit::Minutes => seconds / 60 % 60,
        PivotGroupUnit::Hours => seconds / 3600,
        PivotGroupUnit::Days | PivotGroupUnit::Months | PivotGroupUnit::Quarters => {
            let (_, month, day) = date_of(value, is_1904);
            let month = month as usize - 1;
            match unit {
                PivotGroupUnit::Days => DAYS_BEFORE_MONTH[month] + day as usize - 1,
                PivotGroupUnit::Months => month,
                _ => month / 3,
            }
        }
        PivotGroupUnit::Years => {
            let years = date_of(value, is_1904).0 - date_of(start, is_1904).0;
            usize::try_from(years).unwrap_or(0)
        }
    };
    // The end belongs to the last step.
    (step + 1).min(last.saturating_sub(1)).max(1)
}

impl<'c> Records<'c> {
    pub(super) fn new(cache: &'c PivotCache, is_1904: bool) -> OmResult<Self> {
        let records = cache.records.as_deref().ok_or_else(|| {
            OmError::unsupported("the workbook does not keep the records of this pivot table")
        })?;
        let mut count = 0;
        let places = cache.fields.iter().map(|field| {
            field.is_in_records.then(|| {
                count += 1;
                count - 1
            })
        });
        let places = places.collect();
        Ok(Self {
            cache,
            records,
            places,
            is_1904,
        })
    }

    pub(super) fn cache(&self) -> &'c PivotCache {
        self.cache
    }

    pub(super) fn len(&self) -> usize {
        self.records.len()
    }

    /// The names of the fields.
    pub(super) fn names(&self) -> Vec<&'c str> {
        let fields = self.cache.fields.iter();
        fields.map(|field| field.name.as_str()).collect()
    }

    /// The formula of a calculated field.
    pub(super) fn formula(&self, field: usize) -> OmResult<Option<&'c str>> {
        let definition = self.cache.fields.get(field).ok_or_else(|| {
            OmError::invalid_state(format!("the pivot cache has no field {}", field + 1))
        })?;
        Ok(definition.formula.as_deref())
    }

    /// What a record has for a field: its own value, or the group that it belongs to where the
    /// field is made of groups of another one.
    pub(super) fn value(&self, record: usize, field: usize) -> &'c PivotValue {
        const MISSING: &PivotValue = &PivotValue::Missing;
        let Some(place) = self.places.get(field).copied().flatten() else {
            let definition = self.cache.fields.get(field);
            let group = definition.and_then(|definition| definition.group.as_ref());
            let item = group.and_then(|group| group.items.get(self.item(record, field)?));
            return item.unwrap_or(MISSING);
        };
        match self.records[record].get(place) {
            Some(PivotRecordValue::Shared(number)) => {
                let items = &self.cache.fields[field].shared_items;
                items.get(*number).unwrap_or(MISSING)
            }
            Some(PivotRecordValue::Own(value)) => value,
            None => MISSING,
        }
    }

    /// The number of the shared item or group of a field that a record belongs to.
    pub(super) fn item(&self, record: usize, field: usize) -> Option<usize> {
        self.item_within(record, field, self.cache.fields.len())
    }

    fn item_within(&self, record: usize, field: usize, depth: usize) -> Option<usize> {
        let definition = self.cache.fields.get(field)?;
        let grouping = definition.group.as_ref().and_then(|group| {
            let grouping = group.grouping.as_ref()?;
            Some((group, grouping))
        });
        let Some((group, grouping)) = grouping else {
            let place = self.places.get(field).copied().flatten()?;
            return match self.records[record].get(place)? {
                PivotRecordValue::Shared(number) => Some(*number),
                PivotRecordValue::Own(value) => {
                    let mut items = definition.shared_items.iter();
                    items.position(|item| item == value)
                }
            };
        };
        let base = group.base.unwrap_or(field);
        match grouping {
            PivotGrouping::ByHand(groups) => {
                // A field cannot be a group of itself by hand.
                let depth = depth.checked_sub(1).filter(|_| base != field)?;
                groups.get(self.item_within(record, base, depth)?).copied()
            }
            PivotGrouping::Steps {
                unit,
                start,
                end,
                interval,
                ..
            } => {
                let value = match self.value(record, base) {
                    PivotValue::Number(value) | PivotValue::Date(value) => *value,
                    _ => return Some(0),
                };
                let steps = (*start, *end, *interval);
                let count = group.items.len();
                Some(step_of(value, *unit, steps, count, self.is_1904))
            }
        }
    }
}

/// How many records belong to an item of a field.
pub(crate) fn records_of_item(
    table: &PivotTable,
    cache: &PivotCache,
    (field, item): (usize, usize),
    is_1904: bool,
) -> OmResult<u32> {
    let records = Records::new(cache, is_1904)?;
    let items = table.fields.get(field).map(|field| field.items.as_slice());
    let kind = items
        .and_then(|items| items.get(item))
        .map(|item| item.kind);
    let Some(PivotItemKind::Data(number)) = kind else {
        return Ok(0);
    };
    let all = 0..records.len();
    let own = all.filter(|record| records.item(*record, field) == Some(number));
    Ok(u32::try_from(own.count()).unwrap_or(u32::MAX))
}

/// The places of a field's items by the numbers of their shared items or groups.
pub(super) fn item_places(table: &PivotTable, field: usize) -> BTreeMap<usize, usize> {
    let items = table.fields.get(field).map(|field| field.items.as_slice());
    let items = items.unwrap_or_default().iter().enumerate();
    items
        .filter_map(|(place, item)| match item.kind {
            PivotItemKind::Data(number) => Some((number, place)),
            _ => None,
        })
        .collect()
}
