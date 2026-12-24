//! Values that are compared with others before a pivot table shows them.

use excel_model::{PivotBaseItem, PivotDataField, PivotFunction, PivotShowAs, PivotValue};
use office_common::CellError;
use std::collections::HashMap;

use super::cells::Cells;

/// The groups of the rows and of the columns that a value is for, by the places of their items.
type Place<'p> = [&'p [usize]; 2];

pub(super) struct ShownAs<'c> {
    cells: &'c Cells<'c>,
    /// The items of a field in a group of an axis, in the order that they are shown in.
    orders: HashMap<(bool, Vec<usize>), Vec<usize>>,
}

/// Something to compare with: a number, nothing, or an error.
fn number(value: Option<PivotValue>) -> Result<Option<f64>, PivotValue> {
    match value {
        None => Ok(None),
        Some(PivotValue::Number(number) | PivotValue::Date(number)) => Ok(Some(number)),
        Some(other) => Err(other),
    }
}

fn ratio(part: f64, whole: f64) -> PivotValue {
    if whole == 0.0 {
        return PivotValue::Error(CellError::Div0);
    }
    PivotValue::Number(part / whole)
}

impl<'c> ShownAs<'c> {
    pub(super) fn new(cells: &'c Cells<'c>) -> Self {
        Self {
            cells,
            orders: HashMap::new(),
        }
    }

    /// What a data field is at a place, before it is compared with anything.
    fn plain(
        &self,
        place: Place<'_>,
        data_field: usize,
        function: Option<PivotFunction>,
    ) -> Option<PivotValue> {
        let row = self.cells.rows.group(place[0])?;
        let column = self.cells.columns.group(place[1])?;
        self.cells.measure(row, column, data_field, function)
    }

    /// What a pivot table shows at a place.
    pub(super) fn value(
        &mut self,
        place: Place<'_>,
        data_field: usize,
        function: Option<PivotFunction>,
    ) -> Option<PivotValue> {
        let own = self.plain(place, data_field, function);
        let data = &self.cells.table.data_fields.get(data_field)?;
        if data.show_as == PivotShowAs::Normal {
            return own;
        }
        let at = |place: Place<'_>| number(self.plain(place, data_field, function));
        let result = match data.show_as {
            PivotShowAs::PercentOfRow
            | PivotShowAs::PercentOfColumn
            | PivotShowAs::PercentOfTotal
            | PivotShowAs::PercentOfParentRow
            | PivotShowAs::PercentOfParentColumn
            | PivotShowAs::Index => {
                let own = match number(own) {
                    Ok(own) => own.unwrap_or(0.0),
                    Err(error) => return Some(error),
                };
                let [rows, columns] = place;
                let outer = |items: &[usize]| items.len().saturating_sub(1);
                let of = |place: Place<'_>| at(place).map(|whole| ratio(own, whole.unwrap_or(0.0)));
                match data.show_as {
                    PivotShowAs::PercentOfRow => of([rows, &[]]),
                    PivotShowAs::PercentOfColumn => of([&[], columns]),
                    PivotShowAs::PercentOfTotal => of([&[], &[]]),
                    PivotShowAs::PercentOfParentRow => of([&rows[..outer(rows)], columns]),
                    PivotShowAs::PercentOfParentColumn => of([rows, &columns[..outer(columns)]]),
                    _ => {
                        let totals = [[rows, &[]], [&[], columns], [&[][..], &[]]].map(at);
                        let [row, column, all] = totals;
                        row.and_then(|row| {
                            let whole = row.unwrap_or(0.0) * column?.unwrap_or(0.0);
                            Ok(ratio(own * all?.unwrap_or(0.0), whole))
                        })
                    }
                }
            }
            _ => return self.compared(place, own, data, (data_field, function)),
        };
        Some(result.unwrap_or_else(|error| error))
    }

    /// What a pivot table shows at a place whose values are compared along a field.
    fn compared(
        &mut self,
        place: Place<'_>,
        own: Option<PivotValue>,
        data: &PivotDataField,
        (data_field, function): (usize, Option<PivotFunction>),
    ) -> Option<PivotValue> {
        let field = data.base_field?;
        let depth = |is_rows: bool| {
            let mut fields = self.cells.axis(is_rows).items();
            fields.position(|found| found == field)
        };
        let (is_rows, depth) = match (depth(true), depth(false)) {
            (Some(depth), _) => (true, depth),
            (None, Some(depth)) => (false, depth),
            (None, None) => return Some(PivotValue::Error(CellError::NA)),
        };
        let items = place[usize::from(!is_rows)];
        // The totals of all items of the field have nothing to be compared with.
        let own_item = *items.get(depth)?;
        let own = match number(own) {
            Ok(own) => own,
            Err(error) => return Some(error),
        };
        let at = |this: &Self, item: usize| {
            let mut items = items.to_vec();
            items[depth] = item;
            let place = if is_rows {
                [&items[..], place[1]]
            } else {
                [place[0], &items[..]]
            };
            number(this.plain(place, data_field, function))
        };
        if data.show_as == PivotShowAs::PercentOfParent {
            let items = &items[..=depth];
            let place = if is_rows {
                [items, place[1]]
            } else {
                [place[0], items]
            };
            let whole = number(self.plain(place, data_field, function));
            let shown = whole.map(|whole| ratio(own.unwrap_or(0.0), whole.unwrap_or(0.0)));
            return Some(shown.unwrap_or_else(|error| error));
        }
        let order = self.order(is_rows, field, &items[..depth]);
        let own_place = order.iter().position(|item| *item == own_item)?;
        let base = match data.show_as {
            PivotShowAs::Difference | PivotShowAs::Percent | PivotShowAs::PercentDifference => {
                match data.base_item {
                    PivotBaseItem::Item(item) => Some(item),
                    PivotBaseItem::Previous => own_place.checked_sub(1).map(|place| order[place]),
                    PivotBaseItem::Next => order.get(own_place + 1).copied(),
                    PivotBaseItem::None => None,
                }
            }
            PivotShowAs::RankAscending | PivotShowAs::RankDescending => {
                let own = own?;
                let mut values = Vec::new();
                for item in &order {
                    match at(self, *item) {
                        Ok(value) => values.extend(value),
                        Err(error) => return Some(error),
                    }
                }
                values.sort_by(f64::total_cmp);
                values.dedup();
                let before = |value: &&f64| match data.show_as {
                    PivotShowAs::RankAscending => **value < own,
                    _ => **value > own,
                };
                let rank = values.iter().filter(before).count() + 1;
                return Some(PivotValue::Number(rank as f64));
            }
            _ => {
                let (mut running, mut whole) = (0.0, 0.0);
                for (place, item) in order.iter().enumerate() {
                    match at(self, *item) {
                        Ok(value) => {
                            whole += value.unwrap_or(0.0);
                            if place <= own_place {
                                running = whole;
                            }
                        }
                        Err(error) if place <= own_place => return Some(error),
                        Err(_) => {}
                    }
                }
                return Some(match data.show_as {
                    PivotShowAs::RunningTotal => PivotValue::Number(running),
                    _ => ratio(running, whole),
                });
            }
        }?;
        let base_value = match at(self, base) {
            Ok(value) => value,
            Err(error) => return Some(error),
        };
        if data.show_as == PivotShowAs::Percent {
            return match (own, base_value) {
                (Some(own), Some(base)) => Some(ratio(own, base)),
                (Some(_), None) => None,
                (None, _) if base == own_item => None,
                (None, _) => Some(PivotValue::Error(CellError::Null)),
            };
        }
        if base == own_item {
            return None;
        }
        match (data.show_as, own, base_value) {
            (_, None, None) => None,
            (PivotShowAs::Difference, own, base) => {
                Some(PivotValue::Number(own.unwrap_or(0.0) - base.unwrap_or(0.0)))
            }
            (_, Some(own), Some(base)) => Some(ratio(own - base, base)),
            (_, Some(_), None) => None,
            (_, None, Some(_)) => Some(PivotValue::Error(CellError::Null)),
        }
    }

    /// The items of a field in a group, in the order that they are shown in.
    fn order(&mut self, is_rows: bool, field: usize, outer: &[usize]) -> Vec<usize> {
        let key = (is_rows, outer.to_vec());
        let cells = self.cells;
        let order = self.orders.entry(key).or_insert_with(|| {
            let group = cells.axis(is_rows).group(outer);
            let items = cells.ordered_items(is_rows, field, group);
            items.into_iter().map(|(item, _)| item).collect()
        });
        order.clone()
    }
}
