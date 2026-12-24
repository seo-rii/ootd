//! What programs change in a pivot table: where its fields are, which items they show, and in what
//! order.

use excel_model::{
    PIVOT_VALUES_FIELD, PivotAxis, PivotBaseItem, PivotCache, PivotChanges, PivotDataField,
    PivotField, PivotFilter, PivotFunction, PivotItem, PivotItemKind, PivotPageField,
    PivotRecordValue, PivotShowAs, PivotSort, PivotSubtotal, PivotTable, PivotTop, PivotValue,
};
use office_common::{OmError, OmResult};
use std::borrow::Cow;
use std::collections::BTreeSet;

use super::labels::{data_field_name, field_name};
use super::languages::Language;
use super::record_filters::source_field;
use super::refresh::{list_items, listed_items, places_by_label, with_order};
use super::{PivotTexts, data_field_named, field_named};

/// A field that a name can be for.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Named {
    Source(usize),
    Data(usize),
    Values,
    /// One that the table does not have yet.
    New,
}

/// A pivot table while a program changes it. Its rows, columns, and cells are made afterwards.
pub(crate) struct TableEditor<'e> {
    pub(crate) table: PivotTable,
    changes: PivotChanges,
    cache: Cow<'e, PivotCache>,
    texts: &'e dyn PivotTexts,
}

/// What an editor made of a pivot table.
pub(crate) struct EditedTable {
    pub(crate) table: PivotTable,
    pub(crate) changes: PivotChanges,
    /// The cache, if it changed too.
    pub(crate) cache: Option<PivotCache>,
}

fn refused(detail: impl Into<String>) -> OmError {
    OmError::invalid_state(detail)
}

fn is_data(item: &PivotItem) -> bool {
    matches!(item.kind, PivotItemKind::Data(_))
}

fn on_axis(field: usize) -> i64 {
    i64::try_from(field).unwrap_or(i64::MAX)
}

/// Whether a filter is about the values of the items and not about their labels.
fn is_about_values(filter: &PivotFilter) -> bool {
    filter.top.is_some() || filter.kind.starts_with("value")
}

impl<'e> TableEditor<'e> {
    pub(crate) fn new(
        table: &PivotTable,
        cache: &'e PivotCache,
        texts: &'e dyn PivotTexts,
    ) -> Self {
        Self {
            table: table.clone(),
            changes: PivotChanges::none(table),
            cache: Cow::Borrowed(cache),
            texts,
        }
    }

    pub(crate) fn finish(self) -> EditedTable {
        EditedTable {
            table: self.table,
            changes: self.changes,
            cache: match self.cache {
                Cow::Owned(cache) => Some(cache),
                Cow::Borrowed(_) => None,
            },
        }
    }

    pub(crate) fn cache(&self) -> &PivotCache {
        &self.cache
    }

    fn apply(&mut self, (table, changes): (PivotTable, PivotChanges)) {
        self.table = table;
        self.changes = self.changes.then(&changes);
    }

    // Names.

    /// Refuses a name that another field has. `own` is the field that is to have it.
    pub(crate) fn ensure_name_is_free(&self, name: &str, own: Named) -> OmResult<()> {
        let name = name.to_lowercase();
        let is_same = |other: &str| other.to_lowercase() == name;
        let (table, cache) = (&self.table, self.cache());
        let sources = (0..table.fields.len()).filter(|field| own != Named::Source(*field));
        let mut sources = sources.map(|field| {
            let source = cache.fields.get(field).map(|field| field.name.as_str());
            is_same(&field_name(table, cache, on_axis(field))) || source.is_some_and(is_same)
        });
        let data = table.data_fields.iter().enumerate();
        let mut data = data
            .filter(|(place, _)| own != Named::Data(*place))
            .map(|(_, data)| is_same(&data_field_name(data, cache)));
        if sources.any(|is_same| is_same) || data.any(|is_same| is_same) {
            return Err(refused(format!(
                "the pivot table already has a field with the name '{name}'"
            )));
        }
        Ok(())
    }

    /// The field with a name on an axis, by its number there.
    pub(crate) fn axis_field_named(&self, name: &str) -> Option<i64> {
        let values = field_name(&self.table, self.cache(), PIVOT_VALUES_FIELD);
        let is_values = values.to_lowercase() == name.to_lowercase();
        let is_values = is_values || ["data", "values"].contains(&name.to_lowercase().as_str());
        let source = field_named(&self.table, self.cache(), name).map(on_axis);
        source.or_else(|| (is_values).then_some(PIVOT_VALUES_FIELD))
    }

    /// The data field that shows a name.
    pub(crate) fn exact_data_field(&self, name: &str) -> Option<usize> {
        let mut fields = self.table.data_fields.iter();
        fields.position(|data| {
            data_field_name(data, self.cache()).to_lowercase() == name.to_lowercase()
        })
    }

    /// The data field that shows a name, or whose source has it.
    pub(crate) fn data_field_named(&self, name: &str) -> Option<usize> {
        data_field_named(&self.table, self.cache(), name)
    }

    // Items.

    fn set_items(&mut self, field: usize, items: Vec<PivotItem>, places: Vec<Option<usize>>) {
        let mut fields = self.table.fields.clone();
        fields[field].items = items;
        let changes = PivotChanges::of_items(&self.table, field, places);
        self.apply(self.table.renumbered(fields, changes));
    }

    fn order_items(&mut self, field: usize, order: &[usize]) {
        if !order.is_sorted() {
            self.apply(with_order(&self.table, field, order));
        }
    }

    fn sort_items(&mut self, field: usize) {
        let order = places_by_label(&self.table, &self.cache, self.texts, field);
        self.order_items(field, &order);
    }

    /// The places of the items of a field that are not subtotals.
    pub(crate) fn data_items(&self, field: usize) -> Vec<usize> {
        let items = self.table.fields[field].items.iter().enumerate();
        let items = items.filter(|(_, item)| is_data(item));
        items.map(|(place, _)| place).collect()
    }

    /// Gives a field its items in their order when it comes to an axis for the first time.
    fn ensure_items(&mut self, field: usize) -> OmResult<()> {
        if self.table.fields[field].items.iter().any(is_data) {
            return Ok(());
        }
        let count = match listed_items(&self.cache, field)? {
            Some(count) => count,
            None => list_items(self.cache.to_mut(), field)?,
        };
        let source = &self.cache.fields[field];
        let is_grouped = source.group.as_ref();
        let is_grouped = is_grouped.is_some_and(|group| group.grouping.is_some());
        let items = (0..count).map(|number| PivotItem {
            is_missing: !is_grouped && source.unused_items.contains(&number),
            ..PivotItem::new(PivotItemKind::Data(number))
        });
        let definition = &self.table.fields[field];
        let subtotals = definition.subtotals.iter();
        let subtotals = subtotals.map(|subtotal| PivotItem::new((*subtotal).into()));
        let items = items.chain(subtotals).collect();
        let places = vec![None; definition.items.len()];
        self.set_items(field, items, places);
        self.sort_items(field);
        Ok(())
    }

    /// Lets the items of a field have the order that values gave them, which was not their own.
    fn keep_shown_order(&mut self, field: usize) {
        let table = &self.table;
        if table.fields[field].sort_by.is_none() {
            return;
        }
        let number = on_axis(field);
        let axes = [
            (&table.row_fields, &table.row_lines),
            (&table.column_fields, &table.column_lines),
        ];
        let mut order = Vec::new();
        let mut known = BTreeSet::new();
        for (fields, lines) in axes {
            let Some(depth) = fields.iter().position(|own| *own == number) else {
                continue;
            };
            let items = lines.iter().filter_map(|line| line.items.get(depth));
            order.extend(items.copied().filter(|item| known.insert(*item)));
        }
        let count = table.fields[field].items.len();
        order.retain(|item| *item < count);
        order.extend((0..count).filter(|item| !known.contains(item)));
        self.order_items(field, &order);
    }

    /// Orders the items of a field by their labels, or by the values of a data field.
    pub(crate) fn sort_field(&mut self, field: usize, sort: PivotSort, by: Option<usize>) {
        if sort == PivotSort::Manual {
            self.keep_shown_order(field);
        }
        let definition = &mut self.table.fields[field];
        definition.sort = sort;
        definition.sort_by = by.filter(|_| sort != PivotSort::Manual);
        definition.sort_at.clear();
        if sort != PivotSort::Manual && by.is_none() {
            self.sort_items(field);
        }
    }

    /// Moves an item to a place among those of its field, which are not sorted from then on.
    pub(crate) fn move_item(&mut self, field: usize, item: usize, place: usize) {
        let data_items = self.data_items(field);
        let Some(from) = data_items.iter().position(|own| *own == item) else {
            return;
        };
        if from == place {
            return;
        }
        let kind = self.table.fields[field].items[item].kind;
        self.sort_field(field, PivotSort::Manual, None);
        let items = &self.table.fields[field].items;
        let mut order = self.data_items(field);
        // The item may have another place now.
        let Some(from) = order.iter().position(|own| items[*own].kind == kind) else {
            return;
        };
        let moved = order.remove(from);
        order.insert(place.min(order.len()), moved);
        order.extend((0..items.len()).filter(|place| !is_data(&items[*place])));
        self.order_items(field, &order);
    }

    /// Sets which subtotals a field has.
    pub(crate) fn set_subtotals(&mut self, field: usize, subtotals: Vec<PivotSubtotal>) {
        let definition = &mut self.table.fields[field];
        if definition.subtotals == subtotals {
            return;
        }
        definition.subtotals.clone_from(&subtotals);
        if !definition.items.iter().any(is_data) {
            return;
        }
        let old = definition.items.clone();
        let mut items = old
            .iter()
            .filter(|item| is_data(item))
            .cloned()
            .collect::<Vec<_>>();
        for subtotal in subtotals {
            let kind = subtotal.into();
            let known = old.iter().find(|item| item.kind == kind).cloned();
            items.push(known.unwrap_or_else(|| PivotItem::new(kind)));
        }
        let places = old.iter().map(|old| {
            let mut items = items.iter();
            items.position(|item| item.kind == old.kind)
        });
        let places = places.collect();
        self.set_items(field, items, places);
    }

    // Filters.

    fn page(&mut self, field: usize) -> Option<&mut PivotPageField> {
        let mut pages = self.table.page_fields.iter_mut();
        pages.find(|page| page.field == field)
    }

    /// Shows only one item of a field, or all.
    fn show_only(&mut self, field: usize, only: Option<usize>) {
        let items = self.table.fields[field].items.iter_mut().enumerate();
        for (place, item) in items.filter(|(_, item)| is_data(item)) {
            item.is_hidden = only.is_some_and(|only| only != place);
        }
    }

    /// The items that a manual filter shows.
    fn shown_items(&self, field: usize) -> Vec<usize> {
        let items = &self.table.fields[field].items;
        let places = self.data_items(field).into_iter();
        places.filter(|place| !items[*place].is_hidden).collect()
    }

    /// Whether a field is one of those with some names in the source.
    fn has_control(&self, names: &[String], field: usize) -> bool {
        let mut names = names.iter();
        names.any(|name| source_field(self.cache(), name) == Some(field))
    }

    /// Shows the items of a field that another pivot table with the same slicer shows. They go by
    /// their numbers in the cache.
    pub(crate) fn hide_items(&mut self, field: usize, hidden: &BTreeSet<usize>) {
        if self.table.hidden_items(field) == *hidden {
            return;
        }
        let items = self.table.fields[field].items.iter_mut().enumerate();
        let mut shown = Vec::new();
        for (place, item) in items {
            if let PivotItemKind::Data(number) = item.kind {
                item.is_hidden = hidden.contains(&number);
                if !item.is_hidden {
                    shown.push(place);
                }
            }
        }
        if self.page(field).is_some() {
            let is_one = shown.len() == 1 && !hidden.is_empty();
            if is_one {
                self.show_only(field, None);
            }
            self.table.fields[field].multiple_items_selected = !is_one && !hidden.is_empty();
            if let Some(page) = self.page(field) {
                page.item = shown.first().copied().filter(|_| is_one);
            }
        } else if !hidden.is_empty() && !self.table.options.multiple_field_filters {
            self.clear_label_filters(field);
            self.clear_value_filters(field);
        }
    }

    /// The filter of a page field, which is one item, becomes one that several items can have.
    fn hide_other_pages(&mut self, field: usize) {
        let item = self.page(field).and_then(|page| page.item.take());
        if item.is_some() {
            self.show_only(field, item);
        }
    }

    /// Whether several items of a page field can be shown.
    pub(crate) fn allow_multiple_pages(&mut self, field: usize, is_allowed: bool) {
        self.table.fields[field].multiple_items_selected = is_allowed;
        if is_allowed {
            self.hide_other_pages(field);
            return;
        }
        let shown = self.shown_items(field);
        if self.page(field).is_none() || shown.len() == self.data_items(field).len() {
            return;
        }
        self.show_only(field, None);
        let only = match shown[..] {
            [only] => Some(only),
            _ => None,
        };
        if let Some(page) = self.page(field) {
            page.item = only;
        }
    }

    /// Shows one page of a page field, or all.
    pub(crate) fn show_page(&mut self, field: usize, item: Option<usize>) -> OmResult<()> {
        let page = self.page(field);
        let page = page.ok_or_else(|| refused("only page fields have a current page"))?;
        page.item = item;
        self.show_only(field, None);
        self.table.fields[field].multiple_items_selected = false;
        Ok(())
    }

    /// Shows or hides an item. The last one that is shown stays.
    pub(crate) fn show_item(&mut self, field: usize, item: usize, is_shown: bool) -> OmResult<()> {
        let is_page = self.page(field).is_some();
        if is_page {
            self.hide_other_pages(field);
        }
        if self.table.fields[field].items[item].is_hidden != is_shown {
            return Ok(());
        }
        if !is_shown && self.shown_items(field) == [item] {
            return Err(refused("a pivot field must show at least one of its items"));
        }
        self.table.fields[field].items[item].is_hidden = !is_shown;
        if is_page {
            self.table.fields[field].multiple_items_selected = true;
        } else if !self.table.options.multiple_field_filters {
            self.clear_label_filters(field);
            self.clear_value_filters(field);
        }
        Ok(())
    }

    pub(crate) fn clear_label_filters(&mut self, field: usize) {
        let is_other = |filter: &PivotFilter| filter.field != field || is_about_values(filter);
        self.table.filters.retain(is_other);
    }

    pub(crate) fn clear_value_filters(&mut self, field: usize) {
        let is_other = |filter: &PivotFilter| filter.field != field || !is_about_values(filter);
        self.table.filters.retain(is_other);
        self.table.fields[field].automatic_show = None;
    }

    pub(crate) fn clear_manual_filter(&mut self, field: usize) {
        self.show_only(field, None);
        if let Some(page) = self.page(field) {
            page.item = None;
        }
    }

    pub(crate) fn clear_filters(&mut self, field: usize) {
        self.clear_label_filters(field);
        self.clear_value_filters(field);
        self.clear_manual_filter(field);
    }

    /// Adds a filter by labels or values, which gets a number of its own.
    pub(crate) fn add_filter(&mut self, mut filter: PivotFilter) -> OmResult<u32> {
        let field = filter.field;
        let shown = [&self.table.row_fields, &self.table.column_fields];
        if !shown.iter().any(|fields| fields.contains(&on_axis(field))) {
            return Err(refused("only row and column fields can have such a filter"));
        }
        let is_about = is_about_values(&filter);
        let mut own = self.table.filters.iter();
        let has_one = own.any(|own| own.field == field && is_about_values(own) == is_about);
        let has_older = is_about && self.table.fields[field].automatic_show.is_some();
        if has_one || has_older {
            return Err(refused("the pivot field already has a filter of this kind"));
        }
        // One that goes now does not give its number to the new one.
        let ids = self.table.filters.iter().map(|filter| filter.id);
        filter.id = ids.max().unwrap_or(0) + 1;
        if !self.table.options.multiple_field_filters {
            self.clear_filters(field);
        }
        let id = filter.id;
        self.table.filters.push(filter);
        Ok(id)
    }

    /// Shows the items with the highest or lowest values instead of those of another such filter.
    pub(crate) fn show_top(&mut self, field: usize, top: PivotTop) -> OmResult<()> {
        self.clear_value_filters(field);
        self.add_filter(PivotFilter {
            id: 0,
            field,
            name: None,
            description: None,
            kind: "count".to_string(),
            data_field: Some(top.data_field),
            top: Some(top),
            conditions: Vec::new(),
            texts: [None, None],
            has_whole_days: false,
        })?;
        Ok(())
    }

    // The places of fields.

    fn axis_of(&self, field: i64) -> Option<PivotAxis> {
        let table = &self.table;
        if table.row_fields.contains(&field) {
            Some(PivotAxis::Row)
        } else if table.column_fields.contains(&field) {
            Some(PivotAxis::Column)
        } else {
            let mut pages = table.page_fields.iter();
            let is_page = pages.any(|page| on_axis(page.field) == field);
            is_page.then_some(PivotAxis::Page)
        }
    }

    /// The place of a field among those of an axis.
    pub(crate) fn place_on(&self, field: i64, axis: PivotAxis) -> Option<usize> {
        let table = &self.table;
        match axis {
            PivotAxis::Row => table.row_fields.iter().position(|own| *own == field),
            PivotAxis::Column => table.column_fields.iter().position(|own| *own == field),
            PivotAxis::Page | PivotAxis::Values => {
                let mut pages = table.page_fields.iter();
                pages.position(|page| on_axis(page.field) == field)
            }
        }
    }

    /// The lines of an axis are for the fields that it had.
    fn forget_lines(&mut self, axis: PivotAxis) {
        match axis {
            PivotAxis::Row => self.table.row_lines.clear(),
            PivotAxis::Column => self.table.column_lines.clear(),
            PivotAxis::Page | PivotAxis::Values => {}
        }
    }

    /// Takes a field off its axis. It keeps its items and which of them are hidden.
    pub(crate) fn take_off(&mut self, field: i64) {
        let Some(axis) = self.axis_of(field) else {
            return;
        };
        let table = &mut self.table;
        table.row_fields.retain(|own| *own != field);
        table.column_fields.retain(|own| *own != field);
        table
            .page_fields
            .retain(|page| on_axis(page.field) != field);
        for definition in &mut table.fields {
            definition.sort_at.retain(|(own, _)| *own != field);
        }
        self.forget_lines(axis);
        if let Ok(number) = usize::try_from(field) {
            self.table.fields[number].axis = None;
            // A timeline filters a field that is on no axis too.
            if !self.has_control(&self.table.timelines, number) {
                self.clear_label_filters(number);
            }
            self.clear_value_filters(number);
        }
    }

    /// Puts a field on an axis, at a place among the fields there or after them. A field that is
    /// there already keeps its place if none is given.
    pub(crate) fn put_on(
        &mut self,
        field: i64,
        axis: PivotAxis,
        place: Option<usize>,
    ) -> OmResult<()> {
        let known = self.axis_of(field);
        if known == Some(axis) && place.is_none() {
            return Ok(());
        }
        let Ok(number) = usize::try_from(field) else {
            return self.put_values_on(axis, place);
        };
        if self
            .cache
            .fields
            .get(number)
            .is_some_and(|field| field.formula.is_some())
        {
            return Err(refused("a calculated field can only be a data field"));
        }
        self.ensure_items(number)?;
        // The filters of a field that stays among the rows and columns stay too.
        let filters = self.table.filters.clone();
        let top = self.table.fields[number].automatic_show;
        let page = self.page(number).cloned();
        let shows_items = |axis| matches!(axis, PivotAxis::Row | PivotAxis::Column);
        if known == Some(PivotAxis::Page) && axis != PivotAxis::Page {
            self.hide_other_pages(number);
        }
        self.take_off(field);
        if known.is_some_and(shows_items) && shows_items(axis) {
            self.table.filters = filters;
            self.table.fields[number].automatic_show = top;
        }
        self.table.fields[number].axis = Some(axis);
        let insert = |fields: &mut Vec<i64>| {
            let place = place.unwrap_or(fields.len()).min(fields.len());
            fields.insert(place, field);
        };
        match axis {
            PivotAxis::Row => insert(&mut self.table.row_fields),
            PivotAxis::Column => insert(&mut self.table.column_fields),
            PivotAxis::Page | PivotAxis::Values => {
                let page = page.unwrap_or(PivotPageField {
                    field: number,
                    item: None,
                    name: None,
                    caption: None,
                });
                let count = self.table.page_fields.len();
                let place = place.unwrap_or(count).min(count);
                self.table.page_fields.insert(place, page);
                if self.shown_items(number).len() < self.data_items(number).len() {
                    self.table.fields[number].multiple_items_selected = true;
                }
            }
        }
        self.forget_lines(axis);
        Ok(())
    }

    /// Puts the names of the data fields on the rows or columns. Where there are no several data
    /// fields that is for later.
    fn put_values_on(&mut self, axis: PivotAxis, place: Option<usize>) -> OmResult<()> {
        if !matches!(axis, PivotAxis::Row | PivotAxis::Column) {
            return Err(refused(
                "the names of the data fields can only be on the rows or the columns",
            ));
        }
        self.table.options.data_on_rows = axis == PivotAxis::Row;
        self.take_off(PIVOT_VALUES_FIELD);
        if self.table.data_fields.len() < 2 {
            return Ok(());
        }
        let fields = match axis {
            PivotAxis::Row => &mut self.table.row_fields,
            _ => &mut self.table.column_fields,
        };
        let place = place.unwrap_or(fields.len()).min(fields.len());
        fields.insert(place, PIVOT_VALUES_FIELD);
        self.forget_lines(axis);
        Ok(())
    }

    // Data fields.

    fn set_data_fields(&mut self, data_fields: Vec<PivotDataField>, places: Vec<Option<usize>>) {
        self.apply(self.table.with_data_fields(data_fields, places));
        let has_several = self.table.data_fields.len() > 1;
        match self.axis_of(PIVOT_VALUES_FIELD) {
            Some(_) if !has_several => self.take_off(PIVOT_VALUES_FIELD),
            None if has_several => {
                let axis = if self.table.options.data_on_rows {
                    PivotAxis::Row
                } else {
                    PivotAxis::Column
                };
                let fields = match axis {
                    PivotAxis::Row => &mut self.table.row_fields,
                    _ => &mut self.table.column_fields,
                };
                fields.push(PIVOT_VALUES_FIELD);
                self.forget_lines(axis);
            }
            _ => {}
        }
    }

    /// The sum where a field has only numbers, and the count where it has anything else.
    fn default_function(&self, field: usize) -> PivotFunction {
        let cache = self.cache();
        let definition = &cache.fields[field];
        if definition.formula.is_some() {
            return PivotFunction::Sum;
        }
        let is_number = |value: &PivotValue| matches!(value, PivotValue::Number(_));
        let before = cache.fields[..field].iter();
        let place = before.filter(|field| field.is_in_records).count();
        let shared = definition.shared_items.iter().map(is_number);
        let shared = shared.collect::<Vec<_>>();
        let mut records = cache.records.iter().flatten();
        let all_numbers = records.all(|record| match record.get(place) {
            Some(PivotRecordValue::Shared(number)) => shared.get(*number) == Some(&true),
            Some(PivotRecordValue::Own(value)) => is_number(value),
            None => false,
        });
        if all_numbers {
            PivotFunction::Sum
        } else {
            PivotFunction::Count
        }
    }

    /// Adds a data field after the others, and gives its place.
    pub(crate) fn add_data_field(
        &mut self,
        field: usize,
        name: Option<String>,
        function: Option<PivotFunction>,
    ) -> OmResult<usize> {
        let definition = self.cache.fields.get(field);
        let has_values = definition
            .is_some_and(|definition| definition.is_in_records || definition.formula.is_some());
        if !has_values {
            return Err(refused("the field has no values that could be data"));
        }
        let function = function.unwrap_or_else(|| self.default_function(field));
        let name = match name {
            Some(name) => {
                self.ensure_name_is_free(&name, Named::New)?;
                name
            }
            None => {
                let source = &self.cache.fields[field].name;
                let language = Language::of(self.table.options.data_caption.as_deref());
                let own = language.data_name(function, source);
                let numbered = (2..).map(|number| format!("{own}{number}"));
                let mut names = std::iter::once(own.clone()).chain(numbered);
                let free = names.find(|name| self.ensure_name_is_free(name, Named::New).is_ok());
                free.unwrap_or(own)
            }
        };
        let places = (0..self.table.data_fields.len()).map(Some).collect();
        let mut data_fields = self.table.data_fields.clone();
        data_fields.push(PivotDataField {
            field,
            name: Some(name),
            function,
            show_as: PivotShowAs::Normal,
            base_field: Some(0),
            base_item: PivotBaseItem::Item(0),
            number_format_id: None,
        });
        self.set_data_fields(data_fields, places);
        Ok(self.table.data_fields.len() - 1)
    }

    pub(crate) fn remove_data_field(&mut self, place: usize) {
        let mut data_fields = self.table.data_fields.clone();
        data_fields.remove(place);
        let places = (0..self.table.data_fields.len()).map(|old| match old.cmp(&place) {
            std::cmp::Ordering::Less => Some(old),
            std::cmp::Ordering::Equal => None,
            std::cmp::Ordering::Greater => Some(old - 1),
        });
        self.set_data_fields(data_fields, places.collect());
    }

    pub(crate) fn remove_data_fields(&mut self) {
        let places = vec![None; self.table.data_fields.len()];
        self.set_data_fields(Vec::new(), places);
    }

    pub(crate) fn move_data_field(&mut self, from: usize, to: usize) {
        let mut order = (0..self.table.data_fields.len()).collect::<Vec<_>>();
        let moved = order.remove(from);
        order.insert(to.min(order.len()), moved);
        let data_fields = order.iter();
        let data_fields = data_fields.map(|place| self.table.data_fields[*place].clone());
        let data_fields = data_fields.collect();
        let places = (0..order.len()).map(|old| order.iter().position(|own| *own == old));
        let places = places.collect();
        self.set_data_fields(data_fields, places);
    }

    // The whole table.

    /// Puts fields on the axes, instead of those that are there or after them. An axis without
    /// fields to put on it is left as it is only if fields are added.
    pub(crate) fn add_fields(
        &mut self,
        fields: [(PivotAxis, Vec<i64>); 3],
        replaces: bool,
    ) -> OmResult<()> {
        if replaces {
            let old = [
                self.table.row_fields.clone(),
                self.table.column_fields.clone(),
            ]
            .concat();
            let pages = self.table.page_fields.iter();
            let old = old.into_iter().chain(pages.map(|page| on_axis(page.field)));
            let listed = fields.iter().flat_map(|(_, fields)| fields);
            let listed = listed.copied().collect::<Vec<_>>();
            for field in old.collect::<Vec<_>>() {
                if field == PIVOT_VALUES_FIELD || !listed.contains(&field) {
                    self.take_off(field);
                }
            }
        }
        for (axis, fields) in fields {
            for (place, field) in fields.into_iter().enumerate() {
                self.put_on(field, axis, replaces.then_some(place))?;
            }
        }
        if self.table.data_fields.len() > 1 && self.axis_of(PIVOT_VALUES_FIELD).is_none() {
            let on_rows = self.table.options.data_on_rows;
            let axis = if on_rows {
                PivotAxis::Row
            } else {
                PivotAxis::Column
            };
            self.put_values_on(axis, None)?;
        }
        Ok(())
    }

    /// Takes everything out of the table: fields, filters, and orders.
    pub(crate) fn clear(&mut self) {
        self.remove_data_fields();
        let options = &self.table.options;
        let new = PivotField {
            is_compact: options.compact,
            is_outline: options.outline,
            ..PivotField::default()
        };
        let fields = self.table.fields.iter().enumerate().map(|(number, old)| {
            let mut field = PivotField {
                number_format_id: old.number_format_id,
                includes_new_items: old.includes_new_items,
                ..new.clone()
            };
            // A slicer keeps the items that it shows.
            if self.has_control(&self.table.slicers, number) {
                field.subtotals.clone_from(&old.subtotals);
                field.items.clone_from(&old.items);
                for item in &mut field.items {
                    item.is_hidden = false;
                }
            }
            field
        });
        let fields = fields.collect::<Vec<_>>();
        for (field, new) in fields.iter().enumerate() {
            if !new.items.is_empty() {
                continue;
            }
            let places = vec![None; self.table.fields[field].items.len()];
            self.set_items(field, Vec::new(), places);
        }
        let table = &mut self.table;
        table.fields = fields;
        table.row_fields.clear();
        table.column_fields.clear();
        table.page_fields.clear();
        table.filters.clear();
        table.row_lines.clear();
        table.column_lines.clear();
        table.options.data_on_rows = false;
    }
}
