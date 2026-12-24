//! The items that the filters of a pivot table hide.

use excel_model::{PivotCache, PivotFilter, PivotTop, PivotTopKind, PivotValue};
use office_common::{OmError, OmResult};

use super::PivotTexts;
use super::cells::{Cells, EVERYTHING, HiddenGroups};
use super::record_filters::source_field;

/// One rule for the items of a field.
enum Rule<'t> {
    Top(PivotTop),
    Filter(&'t PivotFilter),
}

/// The groups that the filters hide, `None` when they hide no more than what is known. The outer
/// fields come first, for the values that inner ones are compared by depend on them.
pub(super) fn hidden_by_filters(
    cells: &Cells<'_>,
    cache: &PivotCache,
    known: &HiddenGroups,
) -> OmResult<Option<HiddenGroups>> {
    let table = cells.table;
    for is_rows in [true, false] {
        let fields = cells.axis(is_rows).items().collect::<Vec<_>>();
        for (depth, field) in fields.iter().enumerate() {
            // Timelines leave out records and not items.
            let mut timelines = table.timelines.iter();
            let has_timeline = timelines.any(|name| source_field(cache, name) == Some(*field));
            let filters = table.filters.iter().filter(|filter| {
                filter.field == *field && !(has_timeline && is_about_labels(filter))
            });
            let mut rules = filters.map(Rule::Filter).collect::<Vec<_>>();
            rules.extend(table.fields[*field].automatic_show.map(Rule::Top));
            for rule in rules {
                let mut hidden = known.clone();
                let mut outer = Vec::new();
                hide(
                    cells,
                    cache,
                    is_rows,
                    (depth, *field),
                    EVERYTHING,
                    &mut outer,
                    &rule,
                    &mut hidden,
                )?;
                if hidden.len() > known.len() {
                    return Ok(Some(hidden));
                }
            }
        }
    }
    Ok(None)
}

#[expect(
    clippy::too_many_arguments,
    reason = "a recursion that keeps its state"
)]
fn hide(
    cells: &Cells<'_>,
    cache: &PivotCache,
    is_rows: bool,
    (depth, field): (usize, usize),
    group: usize,
    outer: &mut Vec<usize>,
    rule: &Rule<'_>,
    hidden: &mut HiddenGroups,
) -> OmResult<()> {
    let inner = cells.axis(is_rows).inner(group);
    if outer.len() < depth {
        for (item, group) in inner {
            outer.push(*item);
            hide(
                cells,
                cache,
                is_rows,
                (depth, field),
                *group,
                outer,
                rule,
                hidden,
            )?;
            outer.pop();
        }
        return Ok(());
    }
    let measure = |group: usize, data_field: usize| {
        let value = cells.measure_on(is_rows, (group, EVERYTHING), data_field, None);
        match value {
            Some(PivotValue::Number(number) | PivotValue::Date(number)) => number,
            _ => 0.0,
        }
    };
    let mut kept = Vec::new();
    match rule {
        Rule::Top(top) => kept.extend(top_items(
            inner
                .iter()
                .map(|(item, group)| (*item, measure(*group, top.data_field))),
            *top,
        )),
        Rule::Filter(filter) => match filter.top {
            Some(top) => kept.extend(top_items(
                inner
                    .iter()
                    .map(|(item, group)| (*item, measure(*group, top.data_field))),
                top,
            )),
            None => {
                for (item, group) in inner {
                    let value = |data_field| measure(*group, data_field);
                    if is_shown(cells, cache, filter, field, *item, &value)? {
                        kept.push(*item);
                    }
                }
            }
        },
    }
    for item in inner.keys() {
        if !kept.contains(item) {
            let mut items = outer.clone();
            items.push(*item);
            hidden.insert((is_rows, items));
        }
    }
    Ok(())
}

fn top_items(items: impl Iterator<Item = (usize, f64)>, top: PivotTop) -> Vec<usize> {
    let mut items = items.collect::<Vec<_>>();
    if top.is_highest {
        items.sort_by(|left, right| right.1.total_cmp(&left.1));
    } else {
        items.sort_by(|left, right| left.1.total_cmp(&right.1));
    }
    let total = items.iter().map(|(_, value)| value).sum::<f64>();
    let count = match top.kind {
        PivotTopKind::Items => top.amount.max(0.0) as usize,
        PivotTopKind::Percent | PivotTopKind::Sum => {
            let wanted = match top.kind {
                PivotTopKind::Percent => total * top.amount / 100.0,
                _ => top.amount,
            };
            let mut reached = 0.0;
            let enough = items.iter().position(|(_, value)| {
                reached += value;
                reached >= wanted
            });
            enough.map_or(items.len(), |place| place + 1)
        }
    };
    // Items with the same value as the last one that counts are shown too.
    let last = count.checked_sub(1).and_then(|last| items.get(last));
    let last = last.map(|(_, value)| *value);
    let shown = items
        .iter()
        .enumerate()
        .filter(|(place, (_, value))| *place < count || last == Some(*value));
    shown.map(|(_, (item, _))| *item).collect()
}

/// Whether a filter is about labels or dates and not about the values of data fields.
pub(super) fn is_about_labels(filter: &PivotFilter) -> bool {
    filter.top.is_none() && !filter.kind.starts_with("value")
}

/// The numbers that a condition compares with, if it has only such.
fn limits(filter: &PivotFilter) -> Option<Vec<f64>> {
    let limits = filter.conditions.iter();
    let limits = limits.map(|(_, value)| value.trim().parse::<f64>().ok());
    let limits = limits.collect::<Option<Vec<_>>>()?;
    Some(limits).filter(|limits| !limits.is_empty())
}

fn unknown(filter: &PivotFilter) -> OmError {
    OmError::unsupported(format!(
        "a pivot table with a filter of the kind {}",
        filter.kind
    ))
}

/// Whether a number meets a condition, `None` for one with a name that is not known.
fn compared(kind: &str, value: f64, limits: &[f64]) -> Option<bool> {
    let first = limits[0];
    let second = limits.get(1).copied().unwrap_or(first);
    Some(match kind {
        "Equal" => value == first,
        "NotEqual" => value != first,
        "GreaterThan" | "NewerThan" => value > first,
        "GreaterThanOrEqual" | "NewerThanOrEqual" => value >= first,
        "LessThan" | "OlderThan" => value < first,
        "LessThanOrEqual" | "OlderThanOrEqual" => value <= first,
        "Between" => (first..=second).contains(&value),
        "NotBetween" => !(first..=second).contains(&value),
        _ => return None,
    })
}

/// Whether a value meets a condition on dates. What is no date does not.
pub(super) fn is_date_shown(
    filter: &PivotFilter,
    value: Option<&PivotValue>,
    texts: &dyn PivotTexts,
) -> OmResult<bool> {
    let refused = || unknown(filter);
    let serial = match value {
        Some(PivotValue::Date(value) | PivotValue::Number(value)) => Some(*value),
        _ => None,
    };
    if let Some(kind) = filter.kind.strip_prefix("date") {
        let limits = limits(filter).ok_or_else(refused)?;
        let serial = serial.map(|serial| match filter.has_whole_days {
            true => serial.floor(),
            false => serial,
        });
        let is_met = serial.map(|serial| compared(kind, serial, &limits));
        return is_met.map_or(Ok(false), |is_met| is_met.ok_or_else(refused));
    }
    let is_in = |serial| texts.is_in_period(&filter.kind, serial);
    // The name is looked at even if there is no date.
    let of_none = is_in(0.0).ok_or_else(refused)?;
    Ok(serial.is_some_and(|serial| is_in(serial).unwrap_or(of_none)))
}

/// Whether an item meets a condition on its label or on its value.
fn is_shown(
    cells: &Cells<'_>,
    cache: &PivotCache,
    filter: &PivotFilter,
    field: usize,
    item: usize,
    value: &dyn Fn(usize) -> f64,
) -> OmResult<bool> {
    let refused = || unknown(filter);
    if let Some(kind) = filter.kind.strip_prefix("value") {
        let limits = limits(filter).ok_or_else(refused)?;
        let value = value(filter.data_field.unwrap_or(0));
        return compared(kind, value, &limits).ok_or_else(refused);
    }
    let Some(kind) = filter.kind.strip_prefix("caption") else {
        let value = super::item_value(cells.table, cache, field, item);
        return is_date_shown(filter, value, cells.texts());
    };
    let label = cells.item_text(cache, field, item).to_lowercase();
    let texts = filter
        .texts
        .each_ref()
        .map(|text| text.as_deref().map(str::to_lowercase));
    let first = texts[0].as_deref().ok_or_else(refused)?;
    let second = texts[1].as_deref().unwrap_or(first);
    let numbers = (
        label.trim().parse::<f64>(),
        first.parse::<f64>(),
        second.parse::<f64>(),
    );
    if let (Ok(label), Ok(first), Ok(second)) = numbers
        && let Some(is_shown) = compared(kind, label, &[first, second])
    {
        return Ok(is_shown);
    }
    let is_like = |pattern: &str| cells.texts().is_like(&label, pattern);
    Ok(match kind {
        "Equal" => is_like(first),
        "NotEqual" => !is_like(first),
        "BeginsWith" => is_like(&format!("{first}*")),
        "NotBeginsWith" => !is_like(&format!("{first}*")),
        "EndsWith" => is_like(&format!("*{first}")),
        "NotEndsWith" => !is_like(&format!("*{first}")),
        "Contains" => is_like(&format!("*{first}*")),
        "NotContains" => !is_like(&format!("*{first}*")),
        "GreaterThan" => label.as_str() > first,
        "GreaterThanOrEqual" => label.as_str() >= first,
        "LessThan" => label.as_str() < first,
        "LessThanOrEqual" => label.as_str() <= first,
        "Between" => (first..=second).contains(&label.as_str()),
        "NotBetween" => !(first..=second).contains(&label.as_str()),
        _ => return Err(refused()),
    })
}
