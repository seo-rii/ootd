//! The records of a pivot cache put into the groups that the axes of a pivot table have.

use excel_model::{
    PIVOT_VALUES_FIELD, PivotCache, PivotFunction, PivotLineKind, PivotTable, PivotValue,
};
use office_common::{OmError, OmResult};
use std::collections::{BTreeMap, BTreeSet, HashMap};

use super::PivotTexts;
use super::records::{Records, item_places};
use super::totals::Totals;

/// A field of an axis: one of the pivot table, or the values.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum AxisField {
    Items(usize),
    Values,
}

/// Records with the same items of the outer fields of an axis.
#[derive(Default)]
struct Group {
    /// The groups inside it, by the places of their items.
    inner: BTreeMap<usize, usize>,
    outer: usize,
    /// The places of its items.
    items: Vec<usize>,
}

pub(super) struct Axis {
    pub(super) fields: Vec<AxisField>,
    /// The groups of records. The first one has all records.
    groups: Vec<Group>,
    /// The order of the groups in the lines that the table had before.
    shown_before: HashMap<Vec<usize>, usize>,
}

/// The first group of an axis, which has all records.
pub(super) const EVERYTHING: usize = 0;

/// The fields of an axis from the outermost on.
pub(super) fn axis_fields(table: &PivotTable, is_rows: bool) -> OmResult<Vec<AxisField>> {
    let fields = if is_rows {
        &table.row_fields
    } else {
        &table.column_fields
    };
    let field = |field: &i64| {
        if *field == PIVOT_VALUES_FIELD {
            return Ok(AxisField::Values);
        }
        let number = usize::try_from(*field).ok();
        let number = number.filter(|number| *number < table.fields.len());
        number.map(AxisField::Items).ok_or_else(|| {
            OmError::invalid_state("an axis of a pivot table has a field that is not there")
        })
    };
    fields.iter().map(field).collect()
}

impl Axis {
    fn new(table: &PivotTable, is_rows: bool) -> OmResult<Self> {
        let fields = axis_fields(table, is_rows)?;
        let lines = if is_rows {
            &table.row_lines
        } else {
            &table.column_lines
        };
        let mut shown_before = HashMap::new();
        for line in lines.iter().filter(|line| line.kind == PivotLineKind::Data) {
            let items = fields.iter().zip(&line.items);
            let items = items.filter(|(field, _)| **field != AxisField::Values);
            let items = items.map(|(_, item)| *item).collect::<Vec<_>>();
            for depth in 1..=items.len() {
                let next = shown_before.len();
                shown_before.entry(items[..depth].to_vec()).or_insert(next);
            }
        }
        Ok(Self {
            fields,
            groups: vec![Group::default()],
            shown_before,
        })
    }

    /// The fields without the values.
    pub(super) fn items(&self) -> impl Iterator<Item = usize> {
        self.fields.iter().filter_map(|field| match field {
            AxisField::Items(field) => Some(*field),
            AxisField::Values => None,
        })
    }

    pub(super) fn has_values(&self) -> bool {
        self.fields.contains(&AxisField::Values)
    }

    /// The group for the items of all fields.
    fn enter(&mut self, items: &[usize]) -> usize {
        let mut group = EVERYTHING;
        for item in items {
            let next = self.groups.len();
            let outer = group;
            group = *self.groups[outer].inner.entry(*item).or_insert(next);
            if group == next {
                let items = [&self.groups[outer].items[..], &[*item]].concat();
                self.groups.push(Group {
                    inner: BTreeMap::new(),
                    outer,
                    items,
                });
            }
        }
        group
    }

    /// The groups in a group by the places of their items.
    pub(super) fn inner(&self, group: usize) -> &BTreeMap<usize, usize> {
        &self.groups[group].inner
    }

    /// Where an item of a group was among the lines before.
    pub(super) fn place_before(&self, group: usize, item: usize) -> Option<usize> {
        let items = [&self.groups[group].items[..], &[item]].concat();
        self.shown_before.get(&items).copied()
    }

    /// The group with these items of the outer fields, the values not counted.
    pub(super) fn group(&self, items: &[usize]) -> Option<usize> {
        let mut items = items.iter();
        items.try_fold(EVERYTHING, |group, item| {
            self.inner(group).get(item).copied()
        })
    }
}

/// What the items of fields that do not belong to an axis are hidden by.
struct Pages<'t> {
    field: usize,
    shown: Option<usize>,
    places: BTreeMap<usize, usize>,
    table: &'t PivotTable,
}

impl Pages<'_> {
    fn has(&self, records: &Records<'_>, record: usize) -> bool {
        let item = records.item(record, self.field);
        let place = item.and_then(|item| self.places.get(&item).copied());
        match (self.shown, place) {
            (Some(shown), place) => place == Some(shown),
            (None, Some(place)) => !self.table.fields[self.field].items[place].is_hidden,
            (None, None) => true,
        }
    }
}

/// Groups that a filter hides: whether they are of the rows, and their items.
pub(super) type HiddenGroups = BTreeSet<(bool, Vec<usize>)>;

/// The values that the data fields of a pivot table need, where the groups of both axes meet.
pub(super) struct Cells<'t> {
    pub(super) table: &'t PivotTable,
    pub(super) rows: Axis,
    pub(super) columns: Axis,
    /// The totals by the groups of the rows and those of the columns, for each measured field.
    totals: Vec<HashMap<usize, Vec<Totals>>>,
    measures: Vec<Measure>,
    texts: &'t dyn PivotTexts,
}

/// What a data field shows.
enum Measure {
    /// The values of a field, by its place among those that are measured.
    Field(usize),
    /// Nothing, as no record has a value for the field.
    Nothing,
    /// The result of a formula, whose parts are texts and the places of the fields between them.
    Formula(Vec<(String, Option<usize>)>),
}

/// The parts of a formula of a calculated field: texts, each with the field that comes after it.
fn formula_parts(formula: &str, names: &[&str]) -> Vec<(String, Option<usize>)> {
    let field = |name: &str| {
        let name = name.to_lowercase();
        names.iter().position(|field| field.to_lowercase() == name)
    };
    let mut parts = Vec::new();
    let mut text = String::new();
    let mut rest = formula;
    while let Some(first) = rest.chars().next() {
        let is_word = |ch: char| ch.is_alphanumeric() || matches!(ch, '_' | '.' | '\\' | '?');
        if first == '"' {
            let end = rest[1..].find('"').map_or(rest.len(), |end| end + 2);
            text.push_str(&rest[..end]);
            rest = &rest[end..];
        } else if first == '\'' {
            // An apostrophe in a name is written twice.
            let mut name = String::new();
            let mut chars = rest.char_indices().skip(1).peekable();
            let mut end = rest.len();
            while let Some((place, ch)) = chars.next() {
                if ch == '\'' && chars.next_if(|(_, next)| *next == '\'').is_none() {
                    end = place + 1;
                    break;
                }
                name.push(ch);
            }
            match field(&name) {
                Some(field) => parts.push((std::mem::take(&mut text), Some(field))),
                None => text.push_str(&rest[..end]),
            }
            rest = &rest[end..];
        } else if is_word(first) {
            let end = rest.find(|ch| !is_word(ch)).unwrap_or(rest.len());
            let word = &rest[..end];
            let is_function = rest[end..].trim_start().starts_with('(');
            match field(word).filter(|_| !is_function && !first.is_ascii_digit()) {
                Some(field) => parts.push((std::mem::take(&mut text), Some(field))),
                None => text.push_str(word),
            }
            rest = &rest[end..];
        } else {
            text.push(first);
            rest = &rest[first.len_utf8()..];
        }
    }
    parts.push((text, None));
    parts
}

impl<'t> Cells<'t> {
    pub(super) fn texts(&self) -> &'t dyn PivotTexts {
        self.texts
    }

    /// The label of an item.
    pub(super) fn item_text(&self, cache: &PivotCache, field: usize, item: usize) -> String {
        super::item_text(self.table, cache, self.texts, field, item)
    }

    pub(super) fn new(
        table: &'t PivotTable,
        records: &Records<'_>,
        texts: &'t dyn PivotTexts,
        hidden: &HiddenGroups,
    ) -> OmResult<Self> {
        let mut rows = Axis::new(table, true)?;
        let mut columns = Axis::new(table, false)?;
        let pages = table.page_fields.iter().map(|page| Pages {
            field: page.field,
            shown: page.item,
            places: item_places(table, page.field),
            table,
        });
        let pages = pages.collect::<Vec<_>>();
        let (measures, measured) = measures_of(table, records)?;
        let row_items = AxisItems::of(&rows, table);
        let column_items = AxisItems::of(&columns, table);
        let mut totals = Vec::<HashMap<usize, Vec<Totals>>>::new();
        for record in 0..records.len() {
            if !pages.iter().all(|page| page.has(records, record)) {
                continue;
            }
            let Some(row) = row_items.of_record(records, record)? else {
                continue;
            };
            let Some(column) = column_items.of_record(records, record)? else {
                continue;
            };
            let is_hidden = |is_rows: bool, items: &[usize]| {
                let mut depths = 1..=items.len();
                !hidden.is_empty()
                    && depths.any(|depth| hidden.contains(&(is_rows, items[..depth].to_vec())))
            };
            if is_hidden(true, &row) || is_hidden(false, &column) {
                continue;
            }
            let (row, column) = (rows.enter(&row), columns.enter(&column));
            if totals.len() < rows.groups.len() {
                totals.resize_with(rows.groups.len(), HashMap::new);
            }
            let cell = totals[row].entry(column);
            let cell = cell.or_insert_with(|| vec![Totals::default(); measured.len()]);
            for (total, field) in cell.iter_mut().zip(&measured) {
                total.add(records.value(record, *field));
            }
        }
        totals.resize_with(rows.groups.len(), HashMap::new);
        let mut cells = Self {
            table,
            rows,
            columns,
            totals,
            measures,
            texts,
        };
        cells.add_up();
        Ok(cells)
    }

    /// Makes the totals of the outer groups from those of the inner ones, in the order of the
    /// items, as Excel does. The last digits of a sum depend on it.
    fn add_up(&mut self) {
        let deepest = self.columns.items().count();
        for cells in &mut self.totals {
            for depth in (0..deepest).rev() {
                let mut found = cells
                    .keys()
                    .copied()
                    .filter(|column| self.columns.groups[*column].items.len() == depth + 1)
                    .map(|column| self.columns.groups[column].outer)
                    .collect::<Vec<_>>();
                found.sort_unstable();
                found.dedup();
                for outer in found {
                    let inner = self.columns.inner(outer).values();
                    let total = merged(inner.filter_map(|column| cells.get(column)));
                    cells.insert(outer, total);
                }
            }
        }
        // A group comes after those that it is in.
        for row in (0..self.rows.groups.len()).rev() {
            let mut cells = HashMap::<usize, Vec<Totals>>::new();
            for inner in self.rows.inner(row).values() {
                for (column, totals) in &self.totals[*inner] {
                    let cell = cells.entry(*column);
                    let cell = cell.or_insert_with(|| vec![Totals::default(); totals.len()]);
                    for (total, other) in cell.iter_mut().zip(totals) {
                        total.merge(other);
                    }
                }
            }
            if !cells.is_empty() {
                self.totals[row] = cells;
            }
        }
    }

    /// What a data field is where two groups meet, before it is compared with anything.
    pub(super) fn measure(
        &self,
        row: usize,
        column: usize,
        data_field: usize,
        function: Option<PivotFunction>,
    ) -> Option<PivotValue> {
        let totals = self.totals.get(row).and_then(|cells| cells.get(&column));
        match self.measures.get(data_field)? {
            Measure::Nothing => None,
            Measure::Field(field) => {
                let function = function.unwrap_or(self.table.data_fields[data_field].function);
                totals?[*field].result(function)
            }
            // A formula has a result even where no record is.
            Measure::Formula(parts) => {
                let mut formula = String::new();
                for (text, field) in parts {
                    formula.push_str(text);
                    let Some(field) = field else {
                        continue;
                    };
                    let sum = totals.map(|totals| totals[*field].sum());
                    match sum.unwrap_or(PivotValue::Number(0.0)) {
                        PivotValue::Number(sum) => formula.push_str(&format!("{sum:?}")),
                        other => return Some(other),
                    }
                }
                Some(self.texts.evaluate(&formula))
            }
        }
    }
}

fn merged<'a>(all: impl Iterator<Item = &'a Vec<Totals>>) -> Vec<Totals> {
    let mut total = Vec::<Totals>::new();
    for totals in all {
        if total.is_empty() {
            total = totals.clone();
        } else {
            for (total, other) in total.iter_mut().zip(totals) {
                total.merge(other);
            }
        }
    }
    total
}

/// What the data fields show, and the fields whose values are needed for that.
fn measures_of(table: &PivotTable, records: &Records<'_>) -> OmResult<(Vec<Measure>, Vec<usize>)> {
    let mut measured = Vec::new();
    let mut measures = Vec::new();
    for data in &table.data_fields {
        let has_values = |field| {
            let mut all = 0..records.len();
            all.any(|record| *records.value(record, field) != PivotValue::Missing)
        };
        let measure = if records.formula(data.field)?.is_none() {
            if !has_values(data.field) {
                measures.push(Measure::Nothing);
                continue;
            }
            Measure::Field(measured_place(&mut measured, data.field))
        } else {
            let mut parts = vec![String::new()];
            let mut fields = Vec::new();
            write_formula(records, data.field, 0, &mut parts, &mut fields)?;
            let places = fields
                .iter()
                .map(|field| Some(measured_place(&mut measured, *field)));
            Measure::Formula(parts.into_iter().zip(places.chain([None])).collect())
        };
        measures.push(measure);
    }
    Ok((measures, measured))
}

fn measured_place(measured: &mut Vec<usize>, field: usize) -> usize {
    let found = measured.iter().position(|known| *known == field);
    found.unwrap_or_else(|| {
        measured.push(field);
        measured.len() - 1
    })
}

/// Writes the formula of a calculated field with those of the calculated fields in it: the texts
/// around the names of fields, and the fields.
fn write_formula(
    records: &Records<'_>,
    field: usize,
    depth: usize,
    parts: &mut Vec<String>,
    fields: &mut Vec<usize>,
) -> OmResult<()> {
    const DEEPEST: usize = 16;
    let formula = records.formula(field)?.unwrap_or_default();
    let write = |parts: &mut Vec<String>, text: &str| {
        if let Some(part) = parts.last_mut() {
            part.push_str(text);
        }
    };
    if depth > DEEPEST || parts.iter().map(String::len).sum::<usize>() > 1 << 16 {
        return Err(OmError::unsupported(
            "calculated fields that use one another too often",
        ));
    }
    for (text, inner) in formula_parts(formula, &records.names()) {
        write(parts, &text);
        let Some(inner) = inner else {
            continue;
        };
        write(parts, "(");
        if records.formula(inner)?.is_some() {
            write_formula(records, inner, depth + 1, parts, fields)?;
        } else {
            fields.push(inner);
            parts.push(String::new());
        }
        write(parts, ")");
    }
    Ok(())
}

/// The fields of an axis with the places of their items.
struct AxisItems<'t> {
    table: &'t PivotTable,
    fields: Vec<(usize, BTreeMap<usize, usize>)>,
}

impl<'t> AxisItems<'t> {
    fn of(axis: &Axis, table: &'t PivotTable) -> Self {
        let fields = axis.items().map(|field| (field, item_places(table, field)));
        Self {
            table,
            fields: fields.collect(),
        }
    }

    /// The places of a record's items, or `None` if one of them is hidden.
    fn of_record(&self, records: &Records<'_>, record: usize) -> OmResult<Option<Vec<usize>>> {
        let mut found = Vec::with_capacity(self.fields.len());
        for (field, places) in &self.fields {
            let item = records.item(record, *field);
            let place = item.and_then(|item| places.get(&item)).ok_or_else(|| {
                OmError::invalid_state(
                    "the pivot cache has items that the pivot table does not know",
                )
            })?;
            let is_hidden = self.table.fields[*field].items[*place].is_hidden;
            if is_hidden && !self.table.options.subtotal_hidden_items {
                return Ok(None);
            }
            found.push(*place);
        }
        Ok(Some(found))
    }
}
