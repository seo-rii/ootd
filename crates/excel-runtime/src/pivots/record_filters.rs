//! The records of a pivot cache that a pivot table counts, whatever its rows and columns show.

use excel_model::{PivotCache, PivotFilter, PivotTable};
use office_common::OmResult;
use std::collections::{BTreeMap, BTreeSet};

use super::PivotTexts;
use super::filters::{is_about_labels, is_date_shown};
use super::records::{Records, item_places};

/// The items of a field that are shown.
struct Shown<'t> {
    field: usize,
    /// The page that is shown, if it is only one.
    page: Option<usize>,
    places: BTreeMap<usize, usize>,
    table: &'t PivotTable,
}

impl Shown<'_> {
    fn has(&self, records: &Records<'_>, record: usize) -> bool {
        let item = records.item(record, self.field);
        let place = item.and_then(|item| self.places.get(&item).copied());
        match (self.page, place) {
            (Some(page), place) => place == Some(page),
            (None, Some(place)) => !self.table.fields[self.field].items[place].is_hidden,
            (None, None) => true,
        }
    }
}

/// The filters that leave out whole records.
pub(super) struct RecordFilters<'t> {
    fields: Vec<Shown<'t>>,
    /// The dates that timelines show.
    timelines: Vec<&'t PivotFilter>,
    texts: &'t dyn PivotTexts,
}

/// The number of the field with a name in the source.
pub(crate) fn source_field(cache: &PivotCache, name: &str) -> Option<usize> {
    let name = name.to_lowercase();
    let mut fields = cache.fields.iter();
    fields.position(|field| field.name.to_lowercase() == name)
}

fn numbers_of(names: &[String], records: &Records<'_>) -> BTreeSet<usize> {
    let names = names.iter();
    names
        .filter_map(|name| source_field(records.cache(), name))
        .collect()
}

impl<'t> RecordFilters<'t> {
    fn of(
        table: &'t PivotTable,
        records: &Records<'_>,
        texts: &'t dyn PivotTexts,
        fields: impl IntoIterator<Item = usize>,
    ) -> Self {
        let fields = fields.into_iter().map(|field| {
            let mut pages = table.page_fields.iter();
            let page = pages.find(|page| page.field == field);
            Shown {
                field,
                page: page.and_then(|page| page.item),
                places: item_places(table, field),
                table,
            }
        });
        let timelines = numbers_of(&table.timelines, records);
        let filters = table.filters.iter();
        let is_of_timeline =
            |filter: &&PivotFilter| timelines.contains(&filter.field) && is_about_labels(filter);
        Self {
            fields: fields.collect(),
            timelines: filters.filter(is_of_timeline).collect(),
            texts,
        }
    }

    /// The filters that do not hide rows or columns: those of page fields, of slicers for fields
    /// that are on no axis, and of timelines.
    pub(super) fn besides_axes(
        table: &'t PivotTable,
        records: &Records<'_>,
        texts: &'t dyn PivotTexts,
    ) -> Self {
        let pages = table.page_fields.iter().map(|page| page.field);
        let slicers = numbers_of(&table.slicers, records).into_iter();
        let is_on_no_axis = |field: &usize| {
            let field = table.fields.get(*field);
            field.is_some_and(|field| field.axis.is_none())
        };
        let fields = pages.chain(slicers.filter(is_on_no_axis));
        Self::of(table, records, texts, fields)
    }

    pub(super) fn keep(&self, records: &Records<'_>, record: usize) -> OmResult<bool> {
        if !self.fields.iter().all(|field| field.has(records, record)) {
            return Ok(false);
        }
        for filter in &self.timelines {
            let value = records.value(record, filter.field);
            if !is_date_shown(filter, Some(value), self.texts)? {
                return Ok(false);
            }
        }
        Ok(true)
    }
}

/// The items of a field, by their numbers in the cache, that have records which the other fields
/// show: those of axes and slicers by their hidden items, and those of timelines.
pub(crate) fn items_with_data(
    table: &PivotTable,
    cache: &PivotCache,
    texts: &dyn PivotTexts,
    field: usize,
) -> OmResult<BTreeSet<usize>> {
    let records = Records::new(cache, texts.is_1904())?;
    let slicers = numbers_of(&table.slicers, &records);
    let fields = (0..table.fields.len()).filter(|other| {
        let is_counted = table.fields[*other].axis.is_some() || slicers.contains(other);
        *other != field && is_counted
    });
    let filters = RecordFilters::of(table, &records, texts, fields);
    let mut found = BTreeSet::new();
    for record in 0..records.len() {
        let Some(item) = records.item(record, field) else {
            continue;
        };
        if !found.contains(&item) && filters.keep(&records, record)? {
            found.insert(item);
        }
    }
    Ok(found)
}
