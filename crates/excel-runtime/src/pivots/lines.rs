//! The rows and columns of a pivot table and the values where they meet.

use excel_model::{
    PivotCache, PivotFunction, PivotItemKind, PivotLine, PivotLineKind, PivotSort, PivotSubtotal,
    PivotTable, PivotValue,
};
use office_common::{OmError, OmResult};
use std::cmp::Ordering;

use super::PivotTexts;
use super::cells::{Axis, AxisField, Cells, EVERYTHING, HiddenGroups, axis_fields};
use super::filters::hidden_by_filters;
use super::records::Records;
use super::shown_as::ShownAs;

/// What a pivot table shows.
#[derive(Debug, Clone, PartialEq)]
pub struct PivotLayout {
    pub rows: Vec<PivotLine>,
    pub columns: Vec<PivotLine>,
    /// The values by rows, `None` where no value belongs and `Missing` where there is none.
    pub values: Vec<Vec<Option<PivotValue>>>,
}

/// The order of values, with nothing before everything.
fn value_order(left: &Option<PivotValue>, right: &Option<PivotValue>) -> Ordering {
    let number = |value: &Option<PivotValue>| match value {
        Some(PivotValue::Number(number) | PivotValue::Date(number)) => *number,
        _ => f64::NEG_INFINITY,
    };
    number(left).total_cmp(&number(right))
}

impl Cells<'_> {
    pub(super) fn axis(&self, is_rows: bool) -> &Axis {
        if is_rows { &self.rows } else { &self.columns }
    }

    /// What a data field is where a group of one axis meets one of the other.
    pub(super) fn measure_on(
        &self,
        is_rows: bool,
        (own, other): (usize, usize),
        data_field: usize,
        function: Option<PivotFunction>,
    ) -> Option<PivotValue> {
        let (row, column) = if is_rows { (own, other) } else { (other, own) };
        self.measure(row, column, data_field, function)
    }

    /// The items of a field inside a group in the order that they are shown in, each with its
    /// group. One without a group has no records there.
    pub(super) fn ordered_items(
        &self,
        is_rows: bool,
        field: usize,
        group: Option<usize>,
    ) -> Vec<(usize, Option<usize>)> {
        let axis = self.axis(is_rows);
        let definition = &self.table.fields[field];
        let inner = group.map(|group| axis.inner(group));
        let places = 0..definition.items.len();
        let shown = places.filter_map(|place| {
            let found = inner.and_then(|inner| inner.get(&place).copied());
            let item = &definition.items[place];
            let is_item = matches!(item.kind, PivotItemKind::Data(_));
            let is_shown = found.is_some() || definition.show_all && !item.is_hidden;
            (is_item && is_shown).then_some((place, found))
        });
        let mut items = shown.collect::<Vec<_>>();
        let Some(data_field) = definition.sort_by else {
            return items;
        };
        let other = self.axis(!is_rows);
        let at = other.items().map_while(|field| {
            let mut places = definition.sort_at.iter();
            let place = places.find(|(at, _)| usize::try_from(*at) == Ok(field));
            place.map(|(_, place)| *place)
        });
        let at = other.group(&at.collect::<Vec<_>>());
        let value =
            |group: Option<usize>| self.measure_on(is_rows, (group?, at?), data_field, None);
        // Items with the same value stay in the order that they were in.
        let before = |item: usize| {
            let place = group.and_then(|group| axis.place_before(group, item));
            (place.is_none(), place)
        };
        let is_descending = match definition.sort {
            PivotSort::Manual => return items,
            PivotSort::Ascending => false,
            PivotSort::Descending => true,
        };
        let mut keyed = items
            .drain(..)
            .map(|(item, group)| (value(group), before(item), (item, group)))
            .collect::<Vec<_>>();
        keyed.sort_by(|left, right| {
            let order = value_order(&left.0, &right.0);
            let order = if is_descending {
                order.reverse()
            } else {
                order
            };
            order.then(left.1.cmp(&right.1))
        });
        items.extend(keyed.into_iter().map(|(_, _, item)| item));
        items
    }
}

/// The lines of an axis while they are made.
struct Lines<'a> {
    cells: &'a Cells<'a>,
    is_rows: bool,
    lines: Vec<PivotLine>,
}

impl Lines<'_> {
    fn push(&mut self, kind: PivotLineKind, data_field: usize, items: &[usize]) {
        self.lines.push(PivotLine {
            kind,
            data_field,
            items: items.to_vec(),
        });
    }

    fn fill(&mut self, depth: usize, group: Option<usize>, items: &mut Vec<usize>) {
        let (table, axis) = (self.cells.table, self.cells.axis(self.is_rows));
        let Some(field) = axis.fields.get(depth).copied() else {
            return;
        };
        let is_last = depth + 1 == axis.fields.len();
        let inner = match field {
            AxisField::Values => {
                let count = table.data_fields.len();
                (0..count).map(|item| (item, group)).collect()
            }
            AxisField::Items(field) => self.cells.ordered_items(self.is_rows, field, group),
        };
        for (item, group) in inner {
            items.push(item);
            let data_field = data_field_of(&axis.fields, items).unwrap_or(0);
            let shape = Shape::of(table, &axis.fields, self.is_rows, items);
            // An innermost field has no blank rows, whatever it says.
            let has_blank_row = self.is_rows
                && !is_last
                && matches!(field, AxisField::Items(field) if table.fields[field].insert_blank_row);
            if is_last || !shape.is_expanded {
                self.push(PivotLineKind::Data, data_field, items);
                if has_blank_row {
                    self.push(PivotLineKind::Blank, 0, items);
                }
                items.pop();
                continue;
            }
            if shape.has_own_line {
                self.push(PivotLineKind::Data, data_field, items);
            }
            self.fill(depth + 1, group, items);
            if let AxisField::Items(field) = field
                && shape.has_subtotals
                && !(shape.has_own_line && shape.has_subtotal_on_top)
            {
                let has_values_below = axis.fields[depth + 1..].contains(&AxisField::Values);
                let data_fields = if has_values_below {
                    0..table.data_fields.len()
                } else {
                    data_field..data_field + 1
                };
                for subtotal in &table.fields[field].subtotals {
                    let kind = match subtotal {
                        PivotSubtotal::Default => PivotLineKind::DefaultSubtotal,
                        PivotSubtotal::Function(function) => PivotLineKind::Subtotal(*function),
                    };
                    for data_field in data_fields.clone() {
                        self.push(kind, data_field, items);
                    }
                }
            }
            if has_blank_row {
                self.push(PivotLineKind::Blank, 0, items);
            }
            items.pop();
        }
    }
}

/// The data field that the items of a line name.
fn data_field_of(fields: &[AxisField], items: &[usize]) -> Option<usize> {
    let mut places = fields.iter().zip(items);
    let place = places.find(|(field, _)| **field == AxisField::Values);
    place.map(|(_, item)| *item)
}

/// How the last item of a line is laid out.
struct Shape {
    /// Whether the fields inside it are shown.
    is_expanded: bool,
    /// Whether it has a line before those of the items inside it.
    has_own_line: bool,
    /// Whether there are subtotals for it at all.
    has_subtotals: bool,
    /// Whether they are in the line of the item, if it has its own.
    has_subtotal_on_top: bool,
}

impl Shape {
    fn of(table: &PivotTable, fields: &[AxisField], is_rows: bool, items: &[usize]) -> Self {
        let depth = items.len() - 1;
        let deeper = &fields[depth + 1..];
        match fields[depth] {
            AxisField::Values => Self {
                is_expanded: true,
                has_own_line: is_rows && table.options.outline_data,
                has_subtotals: false,
                has_subtotal_on_top: false,
            },
            AxisField::Items(field) => {
                let definition = &table.fields[field];
                let is_split = deeper.contains(&AxisField::Values) && table.data_fields.len() > 1;
                Self {
                    is_expanded: definition.items[items[depth]].is_expanded,
                    has_own_line: is_rows && definition.is_outline,
                    has_subtotals: deeper.iter().any(|field| *field != AxisField::Values),
                    has_subtotal_on_top: definition.subtotal_on_top
                        && definition.subtotals == [PivotSubtotal::Default]
                        && !is_split,
                }
            }
        }
    }
}

fn lines_of(cells: &Cells<'_>, is_rows: bool) -> Vec<PivotLine> {
    let mut lines = Lines {
        cells,
        is_rows,
        lines: Vec::new(),
    };
    let (table, axis) = (cells.table, cells.axis(is_rows));
    if axis.fields.is_empty() {
        lines.push(PivotLineKind::Data, 0, &[]);
        return lines.lines;
    }
    lines.fill(0, Some(EVERYTHING), &mut Vec::new());
    let has_totals = if is_rows {
        table.options.has_total_row
    } else {
        table.options.has_total_column
    };
    if has_totals && axis.items().next().is_some() {
        let count = if axis.has_values() {
            table.data_fields.len()
        } else {
            1
        };
        for data_field in 0..count {
            lines.push(PivotLineKind::Grand, data_field, &[0]);
        }
    }
    lines.lines
}

/// What a line shows where it meets the lines of the other axis.
pub(super) struct LinePlace {
    /// The places of the items, without the values.
    pub(super) items: Vec<usize>,
    /// The data field that it is for, where its axis has the values.
    pub(super) data_field: Option<usize>,
    /// The function that it asks for, `None` for that of the data field.
    pub(super) function: Option<PivotFunction>,
}

/// `None` for a line that only has labels.
fn line_place(
    table: &PivotTable,
    fields: &[AxisField],
    is_rows: bool,
    line: &PivotLine,
) -> Option<LinePlace> {
    let has_values = fields.contains(&AxisField::Values);
    let own_data_field = has_values.then_some(line.data_field);
    let mut place = LinePlace {
        items: Vec::new(),
        data_field: own_data_field,
        function: None,
    };
    match line.kind {
        PivotLineKind::Grand => return Some(place),
        PivotLineKind::Blank => return None,
        PivotLineKind::DefaultSubtotal => {}
        PivotLineKind::Subtotal(function) => place.function = Some(function),
        PivotLineKind::Data if line.items.len() < fields.len() => {
            if line.items.is_empty() {
                return None;
            }
            let shape = Shape::of(table, fields, is_rows, &line.items);
            if shape.is_expanded && !(shape.has_subtotals && shape.has_subtotal_on_top) {
                return None;
            }
        }
        PivotLineKind::Data => {}
    }
    let items = fields.iter().zip(&line.items);
    let items = items.filter(|(field, _)| **field != AxisField::Values);
    place.items = items.map(|(_, item)| *item).collect();
    place.data_field = data_field_of(fields, &line.items).or(own_data_field);
    Some(place)
}

/// What the lines stand for that a pivot table has in its part.
pub(super) fn stored_places(table: &PivotTable, is_rows: bool) -> OmResult<Vec<Option<LinePlace>>> {
    let fields = axis_fields(table, is_rows)?;
    let lines = if is_rows {
        &table.row_lines
    } else {
        &table.column_lines
    };
    let is_known = |line: &&PivotLine| {
        let mut items = fields.iter().zip(&line.items);
        items.all(|(field, item)| match field {
            AxisField::Values => *item < table.data_fields.len(),
            AxisField::Items(field) => *item < table.fields[*field].items.len(),
        })
    };
    let place = |line| line_place(table, &fields, is_rows, line);
    let places = lines.iter().map(|line| {
        let is_total = line.kind == PivotLineKind::Grand;
        let line = Some(line).filter(|line| is_total || is_known(line));
        line.and_then(place)
    });
    Ok(places.collect())
}

/// The places of the lines of an axis that a chart shows: those of the innermost items that are
/// shown, without any totals.
pub(super) fn charted_lines(table: &PivotTable, is_rows: bool) -> OmResult<Vec<usize>> {
    let fields = axis_fields(table, is_rows)?;
    let lines = if is_rows {
        &table.row_lines
    } else {
        &table.column_lines
    };
    let is_charted = |line: &PivotLine| {
        let is_known = |depth: usize| match fields[depth] {
            AxisField::Values => line.items[depth] < table.data_fields.len(),
            AxisField::Items(field) => line.items[depth] < table.fields[field].items.len(),
        };
        let depth = line.items.len();
        line.kind == PivotLineKind::Data
            && depth <= fields.len()
            && (0..depth).all(is_known)
            && (depth == fields.len()
                || depth > 0 && !Shape::of(table, &fields, is_rows, &line.items).is_expanded)
    };
    let places = lines.iter().enumerate();
    let places = places.filter(|(_, line)| is_charted(line));
    Ok(places.map(|(place, _)| place).collect())
}

/// Makes the rows, columns, and values of a pivot table from its cache.
pub(super) fn pivot_layout(
    table: &PivotTable,
    cache: &PivotCache,
    texts: &dyn PivotTexts,
) -> OmResult<PivotLayout> {
    if cache.has_calculated_items {
        return Err(OmError::unsupported(
            "a pivot table with calculated items cannot be calculated",
        ));
    }
    let records = Records::new(cache, texts.is_1904())?;
    let mut hidden = HiddenGroups::new();
    let mut cells = Cells::new(table, &records, texts, &hidden)?;
    while let Some(more) = hidden_by_filters(&cells, cache, &hidden)? {
        hidden = more;
        cells = Cells::new(table, &records, texts, &hidden)?;
    }
    let rows = lines_of(&cells, true);
    let columns = lines_of(&cells, false);
    let places = |is_rows: bool, lines: &[PivotLine]| {
        let places = lines
            .iter()
            .map(|line| line_place(table, &cells.axis(is_rows).fields, is_rows, line));
        places.collect::<Vec<_>>()
    };
    let (row_places, column_places) = (places(true, &rows), places(false, &columns));
    let mut shown_as = ShownAs::new(&cells);
    let mut values = Vec::with_capacity(rows.len());
    for row in &row_places {
        let found = column_places.iter().map(|column| {
            let (row, column) = (row.as_ref()?, column.as_ref()?);
            let function = match (row.function, column.function) {
                (None, function) | (function, None) => function,
                (Some(row), Some(column)) if row == column => Some(row),
                _ => return Some(PivotValue::Missing),
            };
            let data_field = row.data_field.or(column.data_field).unwrap_or(0);
            let value = shown_as.value([&row.items, &column.items], data_field, function);
            Some(value.unwrap_or(PivotValue::Missing))
        });
        values.push(found.collect());
    }
    Ok(PivotLayout {
        rows,
        columns,
        values,
    })
}
