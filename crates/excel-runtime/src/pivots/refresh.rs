//! A pivot cache made anew from its source, and what that does to the pivot tables that show it.

use excel_model::{
    PivotCache, PivotCacheField, PivotChanges, PivotField, PivotFieldGroup, PivotGrouping,
    PivotItem, PivotItemKind, PivotRecordValue, PivotSort, PivotTable, PivotValue, end_of_values,
};
use office_common::{OmError, OmErrorCode, OmResult};
use std::cmp::Ordering;
use std::collections::{BTreeSet, HashMap};

use super::groups::{Steps, renamed_groups};
use super::languages::Language;
use super::source::SourceColumn;
use super::{PivotTexts, item_value};
use crate::calc::TextKey;

/// What makes two values the same item. Texts are the same whatever their case.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
enum ValueKey {
    Missing,
    Number(u64),
    Seconds(i64),
    Text(String),
    Bool(bool),
    Error(String),
}

impl ValueKey {
    fn of(value: &PivotValue) -> Self {
        match value {
            PivotValue::Missing => Self::Missing,
            // Adding zero makes the two zeros one.
            PivotValue::Number(number) => Self::Number((number + 0.0).to_bits()),
            PivotValue::Date(serial) => Self::Seconds((serial * 86_400.0).round() as i64),
            PivotValue::Text(text) => Self::Text(text.to_lowercase()),
            PivotValue::Bool(flag) => Self::Bool(*flag),
            PivotValue::Error(error) => Self::Error(error.as_lexical_str().to_string()),
        }
    }
}

fn keys(values: &[PivotValue]) -> HashMap<ValueKey, usize> {
    let mut keys = HashMap::new();
    for (number, value) in values.iter().enumerate() {
        keys.entry(ValueKey::of(value)).or_insert(number);
    }
    keys
}

/// The values of a column as items.
struct Shared {
    items: Vec<PivotValue>,
    unused: BTreeSet<usize>,
    /// The number of the item of each record.
    numbers: Vec<usize>,
    /// The new numbers of the items that the field had.
    renumbered: Vec<Option<usize>>,
}

impl Shared {
    /// The items come in the order that the records have them in. Those that no record has any
    /// more come after them, as many as `limit` allows.
    fn new(values: &[PivotValue], known: &[PivotValue], limit: usize) -> Self {
        let known_keys = keys(known);
        let mut found = HashMap::<ValueKey, usize>::new();
        let mut items = Vec::new();
        let numbers = values.iter().map(|value| {
            let key = ValueKey::of(value);
            // An item keeps the spelling that it had.
            let spelled = known_keys.get(&key).map_or(value, |number| &known[*number]);
            *found.entry(key).or_insert_with(|| {
                items.push(spelled.clone());
                items.len() - 1
            })
        });
        let numbers = numbers.collect();
        let mut unused = BTreeSet::new();
        let renumbered = known.iter().map(|value| {
            let key = ValueKey::of(value);
            if let Some(number) = found.get(&key) {
                return Some(*number);
            }
            (unused.len() < limit).then(|| {
                items.push(value.clone());
                unused.insert(items.len() - 1);
                found.insert(key, items.len() - 1);
                items.len() - 1
            })
        });
        let renumbered = renumbered.collect();
        Self {
            items,
            unused,
            numbers,
            renumbered,
        }
    }
}

/// How many items a field has, if the cache lists them.
pub(super) fn listed_items(cache: &PivotCache, field: usize) -> OmResult<Option<usize>> {
    let definition = cache
        .fields
        .get(field)
        .ok_or_else(|| invalid("the pivot cache does not have the field"))?;
    if let Some((group, _)) = grouped(definition) {
        return Ok(Some(group.items.len()));
    }
    let count = definition.shared_items.len();
    Ok(Some(count).filter(|count| *count > 0))
}

/// Lists the values of a field in the cache, as fields on an axis have them. Gives how many items
/// there are.
pub(super) fn list_items(cache: &mut PivotCache, field: usize) -> OmResult<usize> {
    if !cache.fields[field].is_in_records {
        return Err(invalid("the field has no items that an axis could show"));
    }
    let before = cache.fields[..field].iter();
    let place = before.filter(|field| field.is_in_records).count();
    let records = cache.records.as_mut().ok_or_else(|| {
        OmError::unsupported("the workbook does not keep the records of this pivot table")
    })?;
    let values = records.iter().map(|record| match record.get(place) {
        Some(PivotRecordValue::Own(value)) => value.clone(),
        _ => PivotValue::Missing,
    });
    let shared = Shared::new(&values.collect::<Vec<_>>(), &[], 0);
    for (record, number) in records.iter_mut().zip(shared.numbers) {
        if let Some(value) = record.get_mut(place) {
            *value = PivotRecordValue::Shared(number);
        }
    }
    let count = shared.items.len();
    cache.fields[field].shared_items = shared.items;
    Ok(count)
}

/// A cache with the data that its source has now.
pub(crate) struct RefreshedCache {
    pub(crate) cache: PivotCache,
    /// The number that each field had, `None` for a new one.
    pub(crate) fields: Vec<Option<usize>>,
    /// For each field that there was, the new numbers of what its items are for.
    items: Vec<Vec<Option<usize>>>,
}

fn invalid(detail: &str) -> OmError {
    OmError::new(OmErrorCode::InvalidState, detail)
}

/// What the groups of a field are for, if it has groups.
fn grouped(field: &PivotCacheField) -> Option<(&PivotFieldGroup, &PivotGrouping)> {
    let group = field.group.as_ref()?;
    Some((group, group.grouping.as_ref()?))
}

fn has_blanks(field: &PivotCacheField) -> bool {
    let items = field.shared_items.iter().enumerate();
    let mut used = items.filter(|(number, _)| !field.unused_items.contains(number));
    used.any(|(_, value)| *value == PivotValue::Missing)
}

/// The groups by steps of a field for the values of another one, or of its own, and the new
/// numbers of the groups that it had.
fn groups_by_steps(
    field: &PivotCacheField,
    (before, after): (&PivotCacheField, &PivotCacheField),
    is_of_itself: bool,
    is_1904: bool,
) -> OmResult<(PivotFieldGroup, Vec<Option<usize>>)> {
    let (group, grouping) = grouped(field).ok_or_else(|| invalid("a field has no groups"))?;
    let PivotGrouping::Steps {
        unit,
        automatic_start,
        automatic_end,
        start,
        end,
        interval,
        is_date,
    } = grouping.clone()
    else {
        return Err(invalid("a field has other groups than those by steps"));
    };
    let used = after.shared_items.iter().enumerate();
    let used = used.filter(|(number, _)| !after.unused_items.contains(number));
    let mut numbers = Vec::new();
    for (_, value) in used {
        match value {
            PivotValue::Number(number) | PivotValue::Date(number) => numbers.push(*number),
            PivotValue::Missing => {}
            _ => {
                return Err(OmError::unsupported(
                    "a grouped field of a pivot table has text in its source now",
                ));
            }
        }
    }
    let mut steps = Steps {
        unit,
        start,
        end,
        interval,
        is_date,
        has_blanks: has_blanks(before),
        is_of_itself,
    };
    let known = steps;
    steps.has_blanks = has_blanks(after);
    let least = numbers.iter().copied().reduce(f64::min);
    let most = numbers.iter().copied().reduce(f64::max);
    if let Some(least) = least.filter(|_| automatic_start) {
        steps.start = least;
    }
    if let Some(most) = most.filter(|_| automatic_end) {
        steps.end = end_of_values(most, is_date);
    }
    let mut group = group.clone();
    let all = (0..group.items.len()).map(Some).collect();
    if steps == known {
        return Ok((group, all));
    }
    let names = renamed_groups(&group.items, &known, &steps, is_1904)?;
    let last = group.items.len().saturating_sub(1);
    let places = group.items.iter().enumerate().map(|(place, name)| {
        if place == 0 {
            return Some(0);
        }
        if place == last {
            return Some(names.len() - 1);
        }
        let PivotValue::Text(name) = name else {
            return None;
        };
        let inner = names.get(1..names.len() - 1)?;
        Some(inner.iter().position(|own| own == name)? + 1)
    });
    let renumbered = places.collect();
    group.items = names.into_iter().map(PivotValue::Text).collect();
    group.grouping = Some(PivotGrouping::Steps {
        unit,
        automatic_start,
        automatic_end,
        start: steps.start,
        end: steps.end,
        interval,
        is_date,
    });
    Ok((group, renumbered))
}

/// The groups by hand of a field for the items of another one, and the numbers of the groups that
/// it had, which all stay. A new item is a group of its own.
fn groups_by_hand(
    field: &PivotCacheField,
    base_items: &[PivotValue],
    renumbered: &[Option<usize>],
) -> OmResult<(PivotFieldGroup, Vec<Option<usize>>)> {
    let Some((group, PivotGrouping::ByHand(groups))) = grouped(field) else {
        return Err(invalid("a field has other groups than those by hand"));
    };
    let mut group = group.clone();
    let all = (0..group.items.len()).map(Some).collect();
    let mut own = vec![None; base_items.len()];
    for (item, number) in groups.iter().zip(renumbered) {
        if let Some(number) = number {
            own[*number] = Some(*item);
        }
    }
    let groups = own.into_iter().zip(base_items).map(|(item, value)| {
        item.unwrap_or_else(|| {
            group.items.push(value.clone());
            group.items.len() - 1
        })
    });
    let groups = groups.collect();
    group.grouping = Some(PivotGrouping::ByHand(groups));
    Ok((group, all))
}

/// Makes a cache anew from the columns of its source. `is_listed` tells whether a pivot table has
/// the items of a field.
pub(crate) fn refreshed_cache(
    old: &PivotCache,
    columns: Vec<SourceColumn>,
    is_listed: &dyn Fn(usize) -> bool,
    is_1904: bool,
) -> OmResult<RefreshedCache> {
    if old.has_calculated_items {
        return Err(OmError::unsupported(
            "a pivot table with calculated items cannot be refreshed",
        ));
    }
    let limit = old
        .missing_items_limit
        .map_or(usize::MAX, |limit| limit as usize);
    let by_name = old.fields.iter().enumerate();
    let by_name = by_name.filter(|(_, field)| field.is_in_records);
    let mut by_name = by_name
        .rev()
        .map(|(number, field)| (field.name.to_lowercase(), number))
        .collect::<HashMap<_, _>>();
    let mut fields = columns
        .iter()
        .map(|column| by_name.remove(&column.name.to_lowercase()))
        .collect::<Vec<_>>();
    // Fields that are made from others go with those.
    loop {
        let known = fields.len();
        for (number, field) in old.fields.iter().enumerate() {
            let base = grouped(field).and_then(|(group, _)| group.base);
            let is_kept = base.is_none_or(|base| fields.contains(&Some(base)));
            if !field.is_in_records && is_kept && !fields.contains(&Some(number)) {
                fields.push(Some(number));
            }
        }
        if fields.len() == known {
            break;
        }
    }
    let count = columns.len();
    fields[count..].sort_unstable();
    let new_number = |number: usize| fields.iter().position(|field| *field == Some(number));

    let mut items = vec![Vec::new(); old.fields.len()];
    let mut records =
        vec![Vec::with_capacity(count); columns.first().map_or(0, |c| c.values.len())];
    let mut made = Vec::<PivotCacheField>::with_capacity(fields.len());
    // The new numbers of the shared items, which groups are made of.
    let mut shared_numbers = vec![Vec::new(); old.fields.len()];
    for (column, number) in columns.into_iter().zip(&fields) {
        let known = number.map(|number| &old.fields[number]);
        // A field keeps the format that its first data had.
        let has_format = known.is_some() && old.record_count.is_some_and(|count| count > 0);
        let known_format = known.and_then(|field| field.number_format_id);
        let mut field = PivotCacheField {
            name: column.name,
            number_format_id: known_format
                .filter(|_| has_format)
                .or(Some(column.number_format)),
            is_in_records: true,
            ..known.cloned().unwrap_or_default()
        };
        let has_items = !field.shared_items.is_empty() || number.is_some_and(is_listed);
        if has_items {
            let shared = Shared::new(&column.values, &field.shared_items, limit);
            for (record, number) in records.iter_mut().zip(shared.numbers) {
                record.push(PivotRecordValue::Shared(number));
            }
            field.shared_items = shared.items;
            field.unused_items = shared.unused;
            if let Some(number) = *number {
                shared_numbers[number].clone_from(&shared.renumbered);
                items[number] = shared.renumbered;
            }
        } else {
            for (record, value) in records.iter_mut().zip(column.values) {
                record.push(PivotRecordValue::Own(value));
            }
        }
        made.push(field);
    }
    for number in &fields[count..] {
        let field = number.and_then(|number| old.fields.get(number));
        made.push(field.cloned().unwrap_or_default());
    }

    // Groups of groups come after those that they are made of.
    let mut waiting = (0..fields.len())
        .filter(|place| grouped(&made[*place]).is_some())
        .collect::<Vec<_>>();
    let mut settled = BTreeSet::new();
    while !waiting.is_empty() {
        let before = waiting.len();
        let mut later = Vec::new();
        for place in std::mem::take(&mut waiting) {
            let Some(number) = fields[place] else {
                continue;
            };
            let field = old.fields[number].clone();
            let Some((group, grouping)) = grouped(&field) else {
                continue;
            };
            let base = group.base.unwrap_or(number);
            let base_place = new_number(base).ok_or_else(|| invalid("a group has no field"))?;
            let is_made_of_groups = base != number && grouped(&old.fields[base]).is_some();
            if is_made_of_groups && !settled.contains(&base) {
                later.push(place);
                continue;
            }
            let (mut group, renumbered) = match grouping {
                PivotGrouping::Steps { .. } => {
                    let bases = (&old.fields[base], &made[base_place]);
                    groups_by_steps(&field, bases, base == number, is_1904)?
                }
                PivotGrouping::ByHand(_) => {
                    let made_base = &made[base_place];
                    let base_items = match grouped(made_base) {
                        Some((group, _)) if is_made_of_groups => &group.items,
                        _ => &made_base.shared_items,
                    };
                    let renumbered = if is_made_of_groups {
                        &items[base]
                    } else {
                        &shared_numbers[base]
                    };
                    groups_by_hand(&field, base_items, renumbered)?
                }
            };
            group.base = Some(base_place);
            made[place].group = Some(group);
            items[number] = renumbered;
            settled.insert(number);
        }
        if later.len() == before {
            return Err(invalid(
                "the groups of a pivot cache are made of each other",
            ));
        }
        waiting = later;
    }
    for field in &mut made {
        if let Some(group) = &mut field.group {
            let is_ungrouped = group.grouping.is_none();
            group.parent = group.parent.and_then(new_number);
            if is_ungrouped {
                group.base = group.base.and_then(new_number);
                if group.parent.is_none() {
                    field.group = None;
                }
            }
        }
    }
    let cache = PivotCache {
        fields: made,
        record_count: u32::try_from(records.len()).ok(),
        records: Some(records),
        ..old.clone()
    };
    Ok(RefreshedCache {
        cache,
        fields,
        items,
    })
}

/// A cache for a pivot table that showed another one until now. Its fields go by their names, and
/// their items by their values. `is_listed` tells whether the table has the items of a field.
pub(crate) fn other_cache(
    old: &PivotCache,
    new: &PivotCache,
    is_listed: &dyn Fn(usize) -> bool,
) -> OmResult<RefreshedCache> {
    let mut cache = new.clone();
    let is_same = |old: &PivotCacheField, new: &PivotCacheField| {
        old.name.to_lowercase() == new.name.to_lowercase()
            && old.is_in_records == new.is_in_records
            && old.formula.is_some() == new.formula.is_some()
    };
    let fields = new.fields.iter().map(|field| {
        let mut known = old.fields.iter();
        known.position(|known| is_same(known, field))
    });
    let fields = fields.collect::<Vec<_>>();
    let mut items = vec![Vec::new(); old.fields.len()];
    for (place, number) in fields.iter().enumerate() {
        let Some(number) = number.filter(|number| is_listed(*number)) else {
            continue;
        };
        if listed_items(&cache, place)?.is_none() {
            list_items(&mut cache, place)?;
        }
        let values = |field: &PivotCacheField| match grouped(field) {
            Some((group, _)) => group.items.clone(),
            None => field.shared_items.clone(),
        };
        let found = keys(&values(&cache.fields[place]));
        let known = values(&old.fields[number]).into_iter();
        items[number] = known
            .map(|value| found.get(&ValueKey::of(&value)).copied())
            .collect();
    }
    Ok(RefreshedCache {
        cache,
        fields,
        items,
    })
}

/// The kinds of values in the order that labels are sorted in.
fn rank(value: Option<&PivotValue>) -> u8 {
    match value {
        Some(PivotValue::Number(_) | PivotValue::Date(_)) => 0,
        Some(PivotValue::Text(_)) => 1,
        Some(PivotValue::Bool(_)) => 2,
        Some(PivotValue::Error(_)) => 3,
        Some(PivotValue::Missing) | None => 4,
    }
}

/// What the label of an item is sorted by.
struct LabelKey {
    rank: u8,
    /// Texts of lists come before others.
    listed: (usize, usize),
    number: f64,
    text: TextKey,
}

impl LabelKey {
    fn order(&self, other: &Self) -> Ordering {
        let ranks = (self.rank, self.listed).cmp(&(other.rank, other.listed));
        let numbers = || self.number.total_cmp(&other.number);
        ranks
            .then_with(numbers)
            .then_with(|| self.text.cmp(&other.text))
    }
}

/// The new places of a field's items when they are sorted by their labels. Subtotals stay last.
pub(crate) fn places_by_label(
    table: &PivotTable,
    cache: &PivotCache,
    texts: &dyn PivotTexts,
    field: usize,
) -> Vec<usize> {
    let is_descending = table.fields[field].sort == PivotSort::Descending;
    let has_lists = table.options.custom_list_sort;
    sorted_places(table, cache, texts, field, (is_descending, has_lists))
}

/// The places of a field's items when they are sorted by their labels, for a slicer that has an
/// order of its own. `has_lists` tells whether days and months have their own order.
pub(crate) fn sorted_places(
    table: &PivotTable,
    cache: &PivotCache,
    texts: &dyn PivotTexts,
    field: usize,
    (is_descending, has_lists): (bool, bool),
) -> Vec<usize> {
    let definition = &table.fields[field];
    let steps = cache.fields.get(field).and_then(grouped);
    let has_steps = matches!(steps, Some((_, PivotGrouping::Steps { .. })));
    let language = Language::of(table.options.data_caption.as_deref());
    let key = |place: usize| {
        let item = &definition.items[place];
        let value = item_value(table, cache, field, place);
        let caption = item.caption.clone().map(PivotValue::Text);
        let number = match (&item.kind, value) {
            // Groups by steps have an order of their own.
            (PivotItemKind::Data(number), _) if has_steps => *number as f64,
            (_, Some(PivotValue::Number(number) | PivotValue::Date(number)))
                if caption.is_none() =>
            {
                *number
            }
            _ => 0.0,
        };
        let shown = caption.as_ref().or(value);
        let text = match shown {
            _ if has_steps => String::new(),
            Some(PivotValue::Text(text)) => text.clone(),
            Some(value @ (PivotValue::Bool(_) | PivotValue::Error(_))) => texts.text(value, None),
            _ => String::new(),
        };
        LabelKey {
            rank: if has_steps { 0 } else { rank(shown) },
            listed: match has_lists {
                true => language.place_in_lists(&text),
                false => (0, 0),
            },
            number,
            text: TextKey::new(&text, false),
        }
    };
    let is_item = |place: &usize| matches!(definition.items[*place].kind, PivotItemKind::Data(_));
    let (data, others): (Vec<_>, Vec<_>) = (0..definition.items.len()).partition(is_item);
    let mut keyed = data
        .into_iter()
        .map(|place| (key(place), place))
        .collect::<Vec<_>>();
    keyed.sort_by(|(left, _), (right, _)| {
        let order = left.order(right);
        if is_descending {
            order.reverse()
        } else {
            order
        }
    });
    let places = keyed.into_iter().map(|(_, place)| place);
    places.chain(others).collect()
}

/// The table with the items of a field in another order, which has the places that they had.
pub(super) fn with_order(
    table: &PivotTable,
    field: usize,
    order: &[usize],
) -> (PivotTable, PivotChanges) {
    let mut places = vec![None; order.len()];
    for (new, old) in order.iter().enumerate() {
        places[*old] = Some(new);
    }
    let mut fields = table.fields.clone();
    let items = &table.fields[field].items;
    fields[field].items = order.iter().map(|place| items[*place].clone()).collect();
    table.renumbered(fields, PivotChanges::of_items(table, field, places))
}

/// The items of a field for a cache that was made anew, and the places that its earlier ones have
/// among them now.
fn refreshed_items(
    field: &PivotField,
    renumbered: &[Option<usize>],
    definition: &PivotCacheField,
) -> (Vec<PivotItem>, Vec<Option<usize>>) {
    let groups = grouped(definition);
    let count = groups.map_or(definition.shared_items.len(), |(group, _)| {
        group.items.len()
    });
    let is_unused = |number: usize| groups.is_none() && definition.unused_items.contains(&number);
    let mut items = Vec::with_capacity(field.items.len());
    let mut has_item = vec![false; count];
    let places = field.items.iter().map(|item| {
        let mut item = item.clone();
        if let PivotItemKind::Data(number) = item.kind {
            let number = renumbered.get(number).copied().flatten()?;
            if std::mem::replace(&mut has_item[number], true) {
                return None;
            }
            item.kind = PivotItemKind::Data(number);
            if groups.is_none() {
                item.is_missing = is_unused(number);
            }
        }
        items.push(item);
        Some(items.len() - 1)
    });
    let mut places = places.collect::<Vec<_>>();
    // A field that shows only some items does not show new ones, unless it says so.
    let hides_some = field.items.iter().any(|item| item.is_hidden);
    let is_hidden = hides_some && !field.includes_new_items;
    let new_items = (0..count)
        .filter(|number| !has_item[*number])
        .map(|number| PivotItem {
            kind: PivotItemKind::Data(number),
            is_hidden,
            is_expanded: true,
            is_missing: is_unused(number),
            is_calculated: false,
            caption: None,
        })
        .collect::<Vec<_>>();
    // They come after the others, but before the subtotals.
    let is_item = |item: &PivotItem| matches!(item.kind, PivotItemKind::Data(_));
    let end = items.iter().rposition(is_item).map_or(0, |place| place + 1);
    for place in places.iter_mut().flatten() {
        if *place >= end {
            *place += new_items.len();
        }
    }
    items.splice(end..end, new_items);
    // Where the last item that was shown is gone, all are.
    if hides_some && !items.iter().any(|item| is_item(item) && !item.is_hidden) {
        for item in &mut items {
            item.is_hidden = false;
        }
    }
    (items, places)
}

/// What a pivot table is with a cache that was made anew, without its rows, columns, and cells.
pub(crate) fn refreshed_table(
    old: &PivotTable,
    refreshed: &RefreshedCache,
    texts: &dyn PivotTexts,
) -> (PivotTable, PivotChanges) {
    let cache = &refreshed.cache;
    let mut items = vec![Vec::new(); old.fields.len()];
    let mut fields = Vec::with_capacity(refreshed.fields.len());
    for (place, number) in refreshed.fields.iter().enumerate() {
        let known = number.filter(|number| *number < old.fields.len());
        let Some(number) = known else {
            fields.push(PivotField {
                is_compact: old.options.compact,
                is_outline: old.options.outline,
                ..PivotField::default()
            });
            continue;
        };
        let mut field = old.fields[number].clone();
        if field.items.is_empty() {
            fields.push(field);
            continue;
        }
        let (own, places) = refreshed_items(&field, &refreshed.items[number], &cache.fields[place]);
        field.items = own;
        items[number] = places;
        fields.push(field);
    }
    let changes = PivotChanges {
        fields: refreshed.fields.clone(),
        items,
        data_fields: Vec::new(),
    };
    let (mut table, mut changes) = old.renumbered(fields, changes);
    let is_filled = |number: &Option<usize>| {
        let known = number.and_then(|number| old.fields.get(number));
        known.is_some_and(|field| {
            let mut items = field.items.iter();
            items.any(|item| matches!(item.kind, PivotItemKind::Data(_)))
        })
    };
    for (field, number) in refreshed.fields.iter().enumerate() {
        let definition = &table.fields[field];
        // A field that has its first items gets them sorted, whatever comes to it later.
        let is_manual = definition.sort == PivotSort::Manual && is_filled(number);
        if is_manual || definition.sort_by.is_some() {
            continue;
        }
        let order = places_by_label(&table, cache, texts, field);
        if order.is_sorted() {
            continue;
        }
        let (sorted_table, sorted) = with_order(&table, field, &order);
        table = sorted_table;
        changes = changes.then(&sorted);
    }
    (table, changes)
}
