//! Slicers of pivot tables, and `Workbook.SlicerCaches` with its members.
//!
//! What a slicer selects is a manual filter of each pivot table that it belongs to. So a program
//! that selects an item changes one of them, and the others and the slicers follow.

use super::super::super::pivots::{
    PivotReport, TableEditor, item_text, item_value, items_with_data, sorted_places, source_field,
};
use super::super::arguments::{bool_arg, integer_arg, no_arguments, number, position, refused};
use super::fields::{FieldRef, shown_value};
use super::updates::TableChange;
use super::{PivotPart, TablePlace, index_of, is_same, not_found};
use crate::{ExcelRuntime, RuntimeObjectKind};
use excel_model::{
    PivotCache, PivotItemKind, PivotTable, PivotValue, SlicerCache, SlicerCacheKind,
    SlicerCrossFilter, SlicerItem, SlicerItems,
};
use office_common::{OmError, OmResult, OmValue, SheetId, WorkbookHandle};
use std::collections::{BTreeMap, BTreeSet};
use std::sync::Arc;

/// Whether slicers or timelines filter a pivot table.
pub(super) fn has_controls(table: &PivotTable) -> bool {
    !table.slicers.is_empty() || !table.timelines.is_empty()
}

fn has_items(table: &PivotTable, field: usize) -> bool {
    let items = table.fields.get(field).map(|field| field.items.as_slice());
    let mut items = items.unwrap_or_default().iter();
    items.any(|item| matches!(item.kind, PivotItemKind::Data(_)))
}

/// Refuses changes of a pivot table that its slicers and timelines could not show.
pub(super) fn ensure_controls_stay_right(
    old: &PivotTable,
    new: &PivotTable,
    cache: &PivotCache,
) -> OmResult<()> {
    for name in &new.slicers {
        let field = source_field(cache, name);
        if !field.is_some_and(|field| has_items(new, field)) {
            return Err(OmError::unsupported(format!(
                "a slicer of the pivot table '{}' is for the field '{name}', which has no items",
                new.name
            )));
        }
    }
    let of_timelines = |table: &PivotTable| {
        let fields = table.timelines.iter();
        let fields = fields.filter_map(|name| source_field(cache, name));
        let fields = fields.collect::<BTreeSet<_>>();
        let filters = table.filters.iter();
        let own = filters.filter(|filter| fields.contains(&filter.field));
        own.cloned().collect::<Vec<_>>()
    };
    if of_timelines(old) != of_timelines(new) {
        return Err(OmError::unsupported(format!(
            "the filter of a timeline of the pivot table '{}' cannot be changed yet",
            old.name
        )));
    }
    Ok(())
}

/// The numbers and names of XlSlicerCrossFilterType.
const CROSS_FILTERS: [(SlicerCrossFilter, i32); 4] = [
    (SlicerCrossFilter::None, 1),
    (SlicerCrossFilter::DataAtTop, 2),
    (SlicerCrossFilter::InPlace, 3),
    (SlicerCrossFilter::Hidden, 4),
];
const XL_SLICER_SORT_ASCENDING: i32 = 2;
const XL_SLICER_SORT_DESCENDING: i32 = 3;
const XL_SLICER: i32 = 1;
const XL_TIMELINE: i32 = 2;
const XL_DATABASE: i32 = 1;

impl ExcelRuntime {
    /// What a change of the items that a pivot table shows does to other pivot tables with the
    /// same slicers.
    pub(super) fn changes_by_slicers(
        &self,
        workbook: WorkbookHandle,
        (old, new): (&PivotTable, &PivotTable),
        cache: &PivotCache,
    ) -> OmResult<Vec<TableChange>> {
        let changed = new.slicers.iter().filter_map(|name| {
            let field = source_field(cache, name)?;
            let hidden = new.hidden_items(field);
            (hidden != old.hidden_items(field)).then_some((field, hidden))
        });
        let changed = changed.collect::<Vec<_>>();
        if changed.is_empty() {
            return Ok(Vec::new());
        }
        let runtime = self.runtime_workbook(workbook)?;
        let slicers = runtime.loaded.slicer_caches()?;
        // The tables that a slicer has in common with one that changes, change too.
        let mut follow = BTreeMap::<(SheetId, String), Vec<usize>>::new();
        for (place, (field, _)) in changed.iter().enumerate() {
            let own = (new.sheet_id, new.name.to_lowercase());
            let mut known = BTreeSet::from([own.clone()]);
            let mut waiting = vec![own];
            while let Some((sheet_id, name)) = waiting.pop() {
                let shared = slicers.iter().filter(|slicer| {
                    source_field(cache, &slicer.source_name) == Some(*field)
                        && slicer.is_for(sheet_id, &name)
                });
                for (sheet_id, name) in shared.flat_map(|slicer| &slicer.tables) {
                    let table = (*sheet_id, name.to_lowercase());
                    if known.insert(table.clone()) {
                        follow.entry(table.clone()).or_default().push(place);
                        waiting.push(table);
                    }
                }
            }
        }
        let mut changes = Vec::new();
        for ((sheet_id, name), places) in follow {
            let Some(table) = runtime.pivot_table_named(sheet_id, &name)? else {
                continue;
            };
            if table.cache_part_uri != new.cache_part_uri {
                return Err(OmError::unsupported(format!(
                    "a slicer is for the pivot tables '{}' and '{}', which have different data",
                    new.name, table.name
                )));
            }
            let edited = self.with_pivot_texts(workbook, sheet_id, |texts| {
                let mut editor = TableEditor::new(&table, cache, texts);
                for place in places {
                    let (field, hidden) = &changed[place];
                    editor.hide_items(*field, hidden);
                }
                Ok(editor.finish())
            })?;
            ensure_controls_stay_right(&table, &edited.table, cache)?;
            changes.push(TableChange {
                old: table,
                new: edited.table,
                changes: edited.changes,
            });
        }
        Ok(changes)
    }

    /// Refuses other data for a pivot table that shares slicers with others, which would keep
    /// theirs.
    pub(super) fn ensure_slicers_are_only_for(
        &self,
        workbook: WorkbookHandle,
        table: &PivotTable,
    ) -> OmResult<()> {
        if !table.timelines.is_empty() {
            return Err(OmError::unsupported(format!(
                "the pivot table '{}' has a timeline, which cannot show another cache yet",
                table.name
            )));
        }
        if table.slicers.is_empty() {
            return Ok(());
        }
        let slicers = self.runtime_workbook(workbook)?.loaded.slicer_caches()?;
        let mut own = slicers
            .iter()
            .filter(|slicer| slicer.is_for(table.sheet_id, &table.name));
        match own.find(|slicer| slicer.tables.len() > 1) {
            Some(slicer) => Err(OmError::invalid_state(format!(
                "the pivot table '{}' cannot get other data while its slicer '{}' is also for other pivot tables",
                table.name, slicer.name
            ))),
            None => Ok(()),
        }
    }

    /// Gives the slicers of some pivot tables of a cache the items that the tables have now.
    pub(super) fn write_pivot_slicers(
        &mut self,
        workbook: WorkbookHandle,
        tables: &[&PivotTable],
        cache: &PivotCache,
    ) -> OmResult<()> {
        if tables.iter().all(|table| table.slicers.is_empty()) {
            return Ok(());
        }
        for slicer in self.runtime_workbook(workbook)?.loaded.slicer_caches()? {
            let mut tables = tables.iter();
            let table = tables.find(|table| slicer.is_for(table.sheet_id, &table.name));
            if let (Some(table), SlicerCacheKind::Items(old)) = (table, &slicer.kind) {
                self.write_slicer(workbook, (&slicer, old), table, cache)?;
            }
        }
        Ok(())
    }

    /// Writes the items of a slicer as one of its pivot tables shows them.
    fn write_slicer(
        &mut self,
        workbook: WorkbookHandle,
        (slicer, settings): (&SlicerCache, &SlicerItems),
        table: &PivotTable,
        cache: &PivotCache,
    ) -> OmResult<()> {
        let Some(field) = source_field(cache, &slicer.source_name) else {
            return Err(OmError::invalid_state(format!(
                "the slicer '{}' is for a field that its pivot tables do not have",
                slicer.name
            )));
        };
        let runtime = self.runtime_workbook(workbook)?;
        let mut with_data = BTreeSet::new();
        for (sheet_id, name) in &slicer.tables {
            let Some(own) = runtime.pivot_table_named(*sheet_id, name)? else {
                continue;
            };
            with_data.extend(self.with_pivot_texts(workbook, *sheet_id, |texts| {
                items_with_data(&own, cache, texts, field)
            })?);
        }
        let hidden = table.hidden_items(field);
        let order = (settings.is_descending, settings.sorts_by_lists);
        let places = self.with_pivot_texts(workbook, table.sheet_id, |texts| {
            Ok(sorted_places(table, cache, texts, field, order))
        })?;
        let item = |place: usize| match table.fields[field].items[place].kind {
            PivotItemKind::Data(number) => Some(SlicerItem {
                number,
                is_selected: !hidden.contains(&number),
                has_data: settings.cross_filter == SlicerCrossFilter::None
                    || with_data.contains(&number),
            }),
            _ => None,
        };
        let mut items = places.into_iter().filter_map(item).collect::<Vec<_>>();
        if matches!(
            settings.cross_filter,
            SlicerCrossFilter::DataAtTop | SlicerCrossFilter::Hidden
        ) {
            items.sort_by_key(|item| !item.has_data);
        }
        let new = SlicerItems {
            items,
            ..settings.clone()
        };
        let loaded = &mut self.editable_workbook(workbook)?.loaded;
        loaded.write_slicer_items(&slicer.part_uri, &new)
    }

    // The objects.

    fn workbook_object(&mut self, workbook: WorkbookHandle) -> OmValue {
        let kind = RuntimeObjectKind::Workbook { workbook };
        OmValue::Object(self.register_object(kind))
    }

    fn open_slicer(&self, workbook: WorkbookHandle, part_uri: &str) -> OmResult<SlicerCache> {
        let loaded = &self.runtime_workbook(workbook)?.loaded;
        if !loaded.package.contains(part_uri) {
            return Err(not_found("the slicer cache does not exist any more"));
        }
        loaded.slicer_cache(part_uri)
    }

    /// The first pivot table that a slicer filters, with its cache and the field of the slicer.
    fn table_of_slicer(
        &self,
        workbook: WorkbookHandle,
        slicer: &SlicerCache,
    ) -> OmResult<(Arc<PivotTable>, Arc<PivotCache>, usize)> {
        let runtime = self.runtime_workbook(workbook)?;
        for (sheet_id, name) in &slicer.tables {
            let Some(table) = runtime.pivot_table_named(*sheet_id, name)? else {
                continue;
            };
            let Some(cache) = table.cache_part_uri.as_deref() else {
                continue;
            };
            let cache = runtime.pivot_cache(cache)?;
            if let Some(field) = source_field(&cache, &slicer.source_name) {
                return Ok((table, cache, field));
            }
        }
        Err(OmError::invalid_state(format!(
            "the slicer cache '{}' has no pivot table",
            slicer.name
        )))
    }

    /// The items of a slicer for pivot tables with data that have no hierarchies.
    fn items_of_slicer<'s>(slicer: &'s SlicerCache, label: &str) -> OmResult<&'s SlicerItems> {
        match &slicer.kind {
            SlicerCacheKind::Items(items) => Ok(items),
            SlicerCacheKind::Table => Err(OmError::unsupported(format!(
                "{label} is not implemented for slicers of tables"
            ))),
            SlicerCacheKind::Server | SlicerCacheKind::Timeline => Err(OmError::invalid_state(
                format!("{label} is not for timelines and data of a multidimensional server"),
            )),
        }
    }

    pub(super) fn slicer_cache_item(
        &mut self,
        workbook: WorkbookHandle,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        const LABEL: &str = "SlicerCaches.Item";
        let index = index_of(args, LABEL)?;
        let slicers = self.runtime_workbook(workbook)?.loaded.slicer_caches()?;
        let slicer = match index {
            OmValue::Text(name) => {
                let mut slicers = slicers.iter();
                let missing = || not_found(format!("the workbook has no slicer cache '{name}'"));
                let found = slicers.find(|slicer| is_same(&slicer.name, name));
                found.ok_or_else(missing)?
            }
            _ => &slicers[position(index, LABEL, slicers.len())?],
        };
        let part = PivotPart::SlicerCache(slicer.part_uri.as_str().into());
        Ok(self.pivot_object(workbook, part))
    }

    pub(super) fn slicer_caches_member(
        &mut self,
        workbook: WorkbookHandle,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("SlicerCaches.{member}");
        if matches!(member, "Item" | "_Default") {
            return self.slicer_cache_item(workbook, args);
        }
        no_arguments(&label, args)?;
        match member {
            "Count" => {
                let parts = self
                    .runtime_workbook(workbook)?
                    .loaded
                    .slicer_cache_parts()?;
                Ok(number(parts.len() as u32))
            }
            "Parent" => Ok(self.workbook_object(workbook)),
            _ => Err(OmError::unsupported(format!("{label} is not implemented"))),
        }
    }

    /// The numbers of the items that a collection has: all, or those that are selected.
    fn slicer_items_in(items: &SlicerItems, only_visible: bool) -> Vec<usize> {
        let items = items.items.iter();
        let items = items.filter(|item| !only_visible || item.is_selected);
        items.map(|item| item.number).collect()
    }

    pub(super) fn slicer_cache_member(
        &mut self,
        workbook: WorkbookHandle,
        part_uri: &Arc<str>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("SlicerCache.{member}");
        let slicer = self.open_slicer(workbook, part_uri)?;
        match member {
            "SlicerItems" | "VisibleSlicerItems" => {
                Self::items_of_slicer(&slicer, &label)?;
                let only_visible = member == "VisibleSlicerItems";
                if !args.is_empty() {
                    return self.slicer_item_item(workbook, (part_uri, only_visible), args);
                }
                let part = PivotPart::SlicerItems(part_uri.clone(), only_visible);
                return Ok(self.pivot_object(workbook, part));
            }
            "PivotTables" => {
                if !args.is_empty() {
                    return self.slicer_tables_member(workbook, part_uri, "Item", args);
                }
                let part = PivotPart::SlicerTables(part_uri.clone());
                return Ok(self.pivot_object(workbook, part));
            }
            _ => no_arguments(&label, args)?,
        }
        Ok(match member {
            "Name" | "_Default" => OmValue::Text(slicer.name),
            "SourceName" => OmValue::Text(slicer.source_name),
            "Index" => {
                let loaded = &self.runtime_workbook(workbook)?.loaded;
                let mut parts = loaded.slicer_cache_parts()?.into_iter();
                let place = parts.position(|part| *part == **part_uri).unwrap_or(0);
                number(place as u32 + 1)
            }
            "Parent" => self.workbook_object(workbook),
            "List" => OmValue::Bool(slicer.kind == SlicerCacheKind::Table),
            "OLAP" => OmValue::Bool(slicer.kind == SlicerCacheKind::Server),
            "SlicerCacheType" => match slicer.kind {
                SlicerCacheKind::Timeline => number(XL_TIMELINE),
                _ => number(XL_SLICER),
            },
            "SourceType" => {
                Self::items_of_slicer(&slicer, &label)?;
                number(XL_DATABASE)
            }
            "RequireManualUpdate" => OmValue::Bool(false),
            "FilterCleared" => {
                let items = Self::items_of_slicer(&slicer, &label)?;
                OmValue::Bool(items.items.iter().all(|item| item.is_selected))
            }
            "ClearManualFilter" | "ClearAllFilters" => {
                Self::items_of_slicer(&slicer, &label)?;
                let (table, _, field) = self.table_of_slicer(workbook, &slicer)?;
                let place = place_of(&table);
                self.change_pivot_table(workbook, &place, |editor| {
                    editor.clear_manual_filter(field);
                    Ok(())
                })?;
                OmValue::Empty
            }
            "CrossFilterType" => {
                let kind = Self::items_of_slicer(&slicer, &label)?.cross_filter;
                let mut names = CROSS_FILTERS.iter();
                let name = names.find(|(own, _)| *own == kind);
                number(name.map_or(0, |(_, name)| *name))
            }
            "SortItems" => match Self::items_of_slicer(&slicer, &label)?.is_descending {
                true => number(XL_SLICER_SORT_DESCENDING),
                false => number(XL_SLICER_SORT_ASCENDING),
            },
            "SortUsingCustomLists" => {
                OmValue::Bool(Self::items_of_slicer(&slicer, &label)?.sorts_by_lists)
            }
            "ShowAllItems" => OmValue::Bool(Self::items_of_slicer(&slicer, &label)?.shows_missing),
            _ => return Err(OmError::unsupported(format!("{label} is not implemented"))),
        })
    }

    pub(super) fn set_slicer_cache_member(
        &mut self,
        workbook: WorkbookHandle,
        part_uri: &str,
        member: &str,
        value: &OmValue,
    ) -> OmResult<()> {
        let label = format!("SlicerCache.{member}");
        self.editable_workbook(workbook)?;
        let slicer = self.open_slicer(workbook, part_uri)?;
        let mut settings = match member {
            "CrossFilterType" | "SortItems" | "SortUsingCustomLists" | "ShowAllItems" => {
                Self::items_of_slicer(&slicer, &label)?.clone()
            }
            _ => return Err(OmError::unsupported(format!("{label} is not writable"))),
        };
        let unknown = || refused(&label, "is out of range");
        match member {
            "CrossFilterType" => {
                let name = integer_arg(value, &label)?;
                let mut names = CROSS_FILTERS.iter();
                let (kind, _) = names.find(|(_, own)| *own == name).ok_or_else(unknown)?;
                let hides = |kind| kind == SlicerCrossFilter::Hidden;
                if hides(*kind) != hides(settings.cross_filter) {
                    return Err(OmError::unsupported(format!(
                        "{label} cannot be changed to or from xlSlicerCrossFilterHideButtonsWithNoData"
                    )));
                }
                settings.cross_filter = *kind;
            }
            "SortItems" => {
                settings.is_descending = match integer_arg(value, &label)? {
                    XL_SLICER_SORT_ASCENDING => false,
                    XL_SLICER_SORT_DESCENDING => true,
                    _ => return Err(unknown()),
                }
            }
            "SortUsingCustomLists" => settings.sorts_by_lists = bool_arg(value, &label)?,
            _ => settings.shows_missing = bool_arg(value, &label)?,
        }
        if Self::items_of_slicer(&slicer, &label)? == &settings {
            return Ok(());
        }
        let (table, cache, _) = self.table_of_slicer(workbook, &slicer)?;
        let runtime = self.runtime_workbook(workbook)?;
        let cache = runtime.pivot_cache_with_records(&cache.part_uri)?;
        self.in_one_edit(workbook, |runtime| {
            runtime.write_slicer(workbook, (&slicer, &settings), &table, &cache)?;
            runtime.finish_edit(workbook, true)
        })
    }

    fn slicer_item_item(
        &mut self,
        workbook: WorkbookHandle,
        (part_uri, only_visible): (&Arc<str>, bool),
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        const LABEL: &str = "SlicerItems.Item";
        let index = index_of(args, LABEL)?;
        let slicer = self.open_slicer(workbook, part_uri)?;
        let items = Self::items_of_slicer(&slicer, LABEL)?;
        let numbers = Self::slicer_items_in(items, only_visible);
        let (table, cache, field) = self.table_of_slicer(workbook, &slicer)?;
        let places = places_of_items(&table, field);
        let place = match index {
            OmValue::Text(name) => {
                let own = numbers
                    .iter()
                    .filter_map(|number| places.get(number).copied());
                let own = own.collect::<Vec<_>>();
                let report = PivotReport {
                    table: table.clone(),
                    cache: cache.clone(),
                };
                let field = FieldRef::Source(field);
                let found = self.named_pivot_item(workbook, &report, (field, &own), name)?;
                found.ok_or_else(|| not_found(format!("the slicer has no item '{name}'")))?
            }
            _ => {
                let number = numbers[position(index, LABEL, numbers.len())?];
                let missing = || not_found("the pivot table does not have the item of the slicer");
                places.get(&number).copied().ok_or_else(missing)?
            }
        };
        let value = item_value(&table, &cache, field, place);
        let value = value.cloned().unwrap_or(PivotValue::Missing);
        Ok(self.pivot_object(workbook, PivotPart::SlicerItem(part_uri.clone(), value)))
    }

    pub(super) fn slicer_items_member(
        &mut self,
        workbook: WorkbookHandle,
        (part_uri, only_visible): (&Arc<str>, bool),
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("SlicerItems.{member}");
        if matches!(member, "Item" | "_Default") {
            return self.slicer_item_item(workbook, (part_uri, only_visible), args);
        }
        no_arguments(&label, args)?;
        match member {
            "Count" => {
                let slicer = self.open_slicer(workbook, part_uri)?;
                let items = Self::items_of_slicer(&slicer, &label)?;
                Ok(number(
                    Self::slicer_items_in(items, only_visible).len() as u32
                ))
            }
            "Parent" => Ok(self.pivot_object(workbook, PivotPart::SlicerCache(part_uri.clone()))),
            _ => Err(OmError::unsupported(format!("{label} is not implemented"))),
        }
    }

    /// The pivot table of a slicer item, and the numbers of its field and its item there.
    fn place_of_slicer_item(
        &self,
        workbook: WorkbookHandle,
        slicer: &SlicerCache,
        value: &PivotValue,
    ) -> OmResult<(Arc<PivotTable>, Arc<PivotCache>, usize, usize)> {
        let (table, cache, field) = self.table_of_slicer(workbook, slicer)?;
        let mut places = places_of_items(&table, field).into_values();
        let place = places.find(|place| item_value(&table, &cache, field, *place) == Some(value));
        let place = place.ok_or_else(|| not_found("the slicer does not have the item any more"))?;
        Ok((table, cache, field, place))
    }

    pub(super) fn slicer_item_member(
        &mut self,
        workbook: WorkbookHandle,
        (part_uri, value): (&Arc<str>, &PivotValue),
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("SlicerItem.{member}");
        no_arguments(&label, args)?;
        if member == "Parent" {
            return Ok(self.pivot_object(workbook, PivotPart::SlicerCache(part_uri.clone())));
        }
        let slicer = self.open_slicer(workbook, part_uri)?;
        let items = Self::items_of_slicer(&slicer, &label)?;
        let (table, cache, field, place) = self.place_of_slicer_item(workbook, &slicer, value)?;
        let own = match table.fields[field].items[place].kind {
            PivotItemKind::Data(number) => items.items.iter().find(|item| item.number == number),
            _ => None,
        };
        Ok(match member {
            "Name" | "Caption" | "Value" | "_Default" => {
                self.with_pivot_texts(workbook, table.sheet_id, |texts| {
                    let text = item_text(&table, &cache, texts, field, place);
                    Ok(OmValue::Text(text))
                })?
            }
            "SourceName" => shown_value(value),
            "Selected" => OmValue::Bool(own.is_some_and(|item| item.is_selected)),
            "HasData" if items.cross_filter == SlicerCrossFilter::None => {
                return Err(OmError::invalid_state(format!(
                    "{label} is only known for slicers with cross filtering"
                )));
            }
            "HasData" => OmValue::Bool(own.is_some_and(|item| item.has_data)),
            _ => return Err(OmError::unsupported(format!("{label} is not implemented"))),
        })
    }

    pub(super) fn set_slicer_item_member(
        &mut self,
        workbook: WorkbookHandle,
        (part_uri, item): (&str, &PivotValue),
        member: &str,
        value: &OmValue,
    ) -> OmResult<()> {
        let label = format!("SlicerItem.{member}");
        if member != "Selected" {
            return Err(OmError::unsupported(format!("{label} is not writable")));
        }
        let is_selected = bool_arg(value, &label)?;
        self.editable_workbook(workbook)?;
        let slicer = self.open_slicer(workbook, part_uri)?;
        Self::items_of_slicer(&slicer, &label)?;
        let (table, _, field, place) = self.place_of_slicer_item(workbook, &slicer, item)?;
        self.change_pivot_table(workbook, &place_of(&table), |editor| {
            editor.show_item(field, place, is_selected)
        })
    }

    pub(super) fn slicer_tables_member(
        &mut self,
        workbook: WorkbookHandle,
        part_uri: &Arc<str>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("SlicerPivotTables.{member}");
        let slicer = self.open_slicer(workbook, part_uri)?;
        if matches!(member, "Item" | "_Default") {
            let index = index_of(args, &label)?;
            let (sheet_id, name) = match index {
                OmValue::Text(name) => {
                    let mut tables = slicer.tables.iter();
                    let found = tables.find(|(_, own)| is_same(own, name));
                    let missing = || not_found(format!("the slicer has no pivot table '{name}'"));
                    found.ok_or_else(missing)?
                }
                _ => &slicer.tables[position(index, &label, slicer.tables.len())?],
            };
            let runtime = self.runtime_workbook(workbook)?;
            let table = runtime.pivot_table_named(*sheet_id, name)?;
            let missing = || not_found(format!("the workbook has no pivot table '{name}'"));
            let part = PivotPart::Table(place_of(&*table.ok_or_else(missing)?));
            return Ok(self.pivot_object(workbook, part));
        }
        no_arguments(&label, args)?;
        match member {
            "Count" => Ok(number(slicer.tables.len() as u32)),
            "Parent" => Ok(self.pivot_object(workbook, PivotPart::SlicerCache(part_uri.clone()))),
            _ => Err(OmError::unsupported(format!("{label} is not implemented"))),
        }
    }
}

fn place_of(table: &PivotTable) -> TablePlace {
    TablePlace {
        sheet_id: table.sheet_id,
        part_uri: table.part_uri.as_str().into(),
    }
}

/// The places of the items of a field, by their numbers in the cache.
fn places_of_items(table: &PivotTable, field: usize) -> BTreeMap<usize, usize> {
    let items = table.fields.get(field).map(|field| field.items.as_slice());
    let items = items.unwrap_or_default().iter().enumerate();
    items
        .filter_map(|(place, item)| match item.kind {
            PivotItemKind::Data(number) => Some((number, place)),
            _ => None,
        })
        .collect()
}
