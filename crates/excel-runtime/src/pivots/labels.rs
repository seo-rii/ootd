//! What a pivot table writes into the cells of its sheet: captions, labels, and values.

use excel_model::{
    PIVOT_VALUES_FIELD, PivotCache, PivotDataField, PivotFunction, PivotItemKind, PivotLine,
    PivotLineKind, PivotTable, PivotValue,
};
use office_common::CellValue;

use super::languages::Language;
use super::{PivotLayout, PivotTexts, cell_value, item_text, item_value};

/// The texts of Excel's own that a pivot table has where it has none for them itself. They are in
/// the language of the Excel that made it.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Captions {
    pub(crate) row_labels: String,
    pub(crate) column_labels: String,
    pub(crate) grand_total: String,
    /// What comes after the name of an item in the line with its subtotal.
    pub(crate) subtotal: String,
    /// What comes before the name of a data field in the totals of all lines.
    pub(crate) total_of: String,
    pub(crate) total: String,
    pub(crate) blank: String,
    pub(crate) all_items: String,
    pub(crate) several_items: String,
    /// The names of functions in the lines with subtotals of several functions.
    functions: Vec<(PivotFunction, String)>,
}

impl From<&Language> for Captions {
    fn from(language: &Language) -> Self {
        Self {
            row_labels: language.row_labels.to_string(),
            column_labels: language.column_labels.to_string(),
            grand_total: language.grand_total.to_string(),
            subtotal: language.total.to_string(),
            total_of: language.total.to_string(),
            total: language.total.to_string(),
            blank: language.blank.to_string(),
            all_items: language.all_items.to_string(),
            several_items: language.several_items.to_string(),
            functions: Vec::new(),
        }
    }
}

impl Captions {
    /// Takes the texts that a pivot table has in its cells now. `at` gives the text of a cell by
    /// its place from the first cell of the table, whose rows and columns can be negative for the
    /// page fields.
    pub(crate) fn of(
        table: &PivotTable,
        cache: &PivotCache,
        texts: &dyn PivotTexts,
        at: &dyn Fn(i64, i64) -> Option<String>,
    ) -> Self {
        let start = Self::from(Language::of(table.options.data_caption.as_deref()));
        let mut captions = start.clone();
        let labels = Labels {
            table,
            cache,
            texts,
            captions: &start,
        };
        let extent = Extent::stored(table);
        let (header, label) = (extent.header_rows as i64, extent.label_columns as i64);
        let options = &table.options;
        let set = |caption: &mut String, text: Option<String>| {
            if let Some(text) = text.filter(|text| !text.is_empty()) {
                *caption = text;
            }
        };
        if options.show_headers && options.compact {
            if !table.row_fields.is_empty() && options.row_header_caption.is_none() {
                set(&mut captions.row_labels, at(header - 1, 0));
            }
            let first = header - table.column_fields.len() as i64;
            let has_items = table.column_fields.iter().any(|field| *field >= 0);
            if has_items && first > 0 && options.column_header_caption.is_none() {
                set(&mut captions.column_labels, at(first - 1, label));
            }
        }
        if table.column_fields.is_empty() && extent.header_rows > 1 {
            set(&mut captions.total, at(header - 1, label));
        }
        let rows = table.row_lines.iter().enumerate().map(|(place, line)| {
            let places = label_columns(table);
            let column = line
                .items
                .len()
                .checked_sub(1)
                .and_then(|depth| places.get(depth));
            let column = column.filter(|_| line.kind != PivotLineKind::Grand);
            let column = column.copied().unwrap_or(0) as i64;
            (&table.row_fields, line, (header + place as i64, column))
        });
        let columns = table.column_lines.iter().enumerate().map(|(place, line)| {
            let depth = match line.kind {
                PivotLineKind::Grand => 0,
                _ => line.items.len().saturating_sub(1),
            };
            let row = header - table.column_fields.len() as i64 + depth as i64;
            (&table.column_fields, line, (row, label + place as i64))
        });
        for (fields, line, (row, column)) in rows.chain(columns) {
            let shown = || at(row, column);
            let has_values = fields.contains(&PIVOT_VALUES_FIELD) && table.data_fields.len() > 1;
            let item = || {
                let depth = line.items.len().checked_sub(1)?;
                Some((*fields.get(depth)?, line.items[depth]))
            };
            // The text without the name that comes before it.
            let after = |(field, item): (i64, usize)| {
                let name = format!("{} ", labels.item_text(field, item));
                Some(shown()?.strip_prefix(&name)?.to_string())
            };
            match line.kind {
                PivotLineKind::Grand if has_values => {
                    let name = format!(" {}", labels.data_name(line.data_field));
                    let text = shown().and_then(|text| Some(text.strip_suffix(&name)?.to_string()));
                    set(&mut captions.total_of, text);
                }
                PivotLineKind::Grand if options.grand_total_caption.is_none() => {
                    set(&mut captions.grand_total, shown());
                }
                PivotLineKind::DefaultSubtotal if !has_values => {
                    let own = item().and_then(|(field, _)| usize::try_from(field).ok());
                    let own = own.and_then(|field| table.fields.get(field));
                    if own.is_some_and(|field| field.subtotal_caption.is_none()) {
                        set(&mut captions.subtotal, item().and_then(after));
                    }
                }
                PivotLineKind::Subtotal(function) => {
                    let known = captions
                        .functions
                        .iter()
                        .any(|(known, _)| *known == function);
                    if let Some(text) = item().and_then(after).filter(|_| !known) {
                        captions.functions.push((function, text));
                    }
                }
                PivotLineKind::Data => {
                    if item().is_some_and(|(field, item)| labels.is_blank_item(field, item)) {
                        set(&mut captions.blank, shown());
                    }
                }
                _ => {}
            }
        }
        for (place, page) in table.page_fields.iter().enumerate() {
            let hidden = table.fields.get(page.field);
            let hidden = hidden.map_or(0, |field| {
                field.items.iter().filter(|item| item.is_hidden).count()
            });
            let caption = match (page.item, hidden) {
                (None, 0) => &mut captions.all_items,
                (None, _) if labels.only_item(page.field).is_none() => &mut captions.several_items,
                _ => continue,
            };
            if let Some((row, column)) = table.page_cell(place) {
                let start = table.location.range;
                let row = i64::from(row) - i64::from(start.row_first);
                let column = i64::from(column) - i64::from(start.col_first);
                set(caption, at(row, column + 1));
            }
        }
        captions
    }

    fn function(&self, function: PivotFunction) -> String {
        let mut known = self.functions.iter();
        let known = known.find(|(known, _)| *known == function);
        known.map_or_else(
            || function_name(function).to_string(),
            |(_, text)| text.clone(),
        )
    }
}

/// The name of a data field. Excel shows the name of its source where it has none of its own.
pub(crate) fn data_field_name(data: &PivotDataField, cache: &PivotCache) -> String {
    data.name.clone().unwrap_or_else(|| {
        let field = cache.fields.get(data.field);
        field.map_or_else(String::new, |field| field.name.clone())
    })
}

/// The name of a field as a pivot table shows it.
pub(crate) fn field_name(table: &PivotTable, cache: &PivotCache, field: i64) -> String {
    if field == PIVOT_VALUES_FIELD {
        let caption = table.options.data_caption.clone();
        return caption.unwrap_or_else(|| "Values".to_string());
    }
    let number = usize::try_from(field).unwrap_or(usize::MAX);
    let shown = table
        .fields
        .get(number)
        .and_then(|field| field.name.clone());
    shown.unwrap_or_else(|| {
        let field = cache.fields.get(number);
        field.map_or_else(String::new, |field| {
            field.caption.clone().unwrap_or_else(|| field.name.clone())
        })
    })
}

/// The name of a function in the lines with subtotals of several functions.
fn function_name(function: PivotFunction) -> &'static str {
    match function {
        PivotFunction::Average => "Average",
        PivotFunction::Count | PivotFunction::CountNumbers => "Count",
        PivotFunction::Max => "Max",
        PivotFunction::Min => "Min",
        PivotFunction::Product => "Product",
        PivotFunction::StdDev => "StdDev",
        PivotFunction::StdDevP => "StdDevp",
        PivotFunction::Sum => "Sum",
        PivotFunction::Var => "Var",
        PivotFunction::VarP => "Varp",
    }
}

/// The cells of a pivot table without its page fields, by rows. `None` is a cell without
/// anything in it.
pub(crate) type Grid = Vec<Vec<Option<CellValue>>>;

/// A name in the header of a pivot table.
pub(crate) struct HeaderName {
    pub(crate) row: usize,
    pub(crate) column: usize,
    pub(crate) text: String,
    /// Whether the cell has the button of a field, which names over values do not have.
    pub(crate) has_button: bool,
}

/// The sizes of the area that a pivot table takes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Extent {
    pub(crate) header_rows: usize,
    pub(crate) label_columns: usize,
}

impl Extent {
    /// What a table needs with the fields that it has.
    pub(crate) fn of(table: &PivotTable) -> Self {
        if table.is_empty() && !table.page_fields.is_empty() {
            return Self {
                header_rows: 0,
                label_columns: 0,
            };
        }
        let only_values = table.column_fields == [PIVOT_VALUES_FIELD];
        let columns = table.column_fields.len();
        let header_rows = match columns {
            0 if table.options.grid_drop_zones
                && !table.row_fields.contains(&PIVOT_VALUES_FIELD) =>
            {
                2
            }
            0 => 1,
            _ if only_values
                && table.options.hides_values_row
                && !table.options.grid_drop_zones =>
            {
                1
            }
            columns => columns + 1,
        };
        let label_columns = match table.row_fields.last() {
            None => usize::from(columns > 0 && !only_values),
            Some(_) => {
                let last = table.row_fields.len() - 1;
                label_columns(table)[last] + 1
            }
        };
        Self {
            header_rows,
            label_columns,
        }
    }

    pub(crate) fn stored(table: &PivotTable) -> Self {
        Self {
            header_rows: table.location.first_data_row as usize,
            label_columns: table.location.first_data_column as usize,
        }
    }
}

/// The column of the labels of each row field. One in compact form shares it with the next.
pub(super) fn label_columns(table: &PivotTable) -> Vec<usize> {
    let mut next = 0;
    let fields = table.row_fields.iter().map(|field| {
        let column = next;
        let definition = usize::try_from(*field).ok();
        let is_compact = match definition.and_then(|field| table.fields.get(field)) {
            Some(field) => field.is_compact && field.is_outline,
            None => table.options.compact_data && table.options.outline_data,
        };
        next += usize::from(!is_compact);
        column
    });
    fields.collect()
}

/// The places of the items whose labels a line with items shows. An item that the line before has
/// too is not shown again, unless its field repeats its items.
pub(super) fn shown_depths(
    line: &PivotLine,
    before: Option<&PivotLine>,
    repeats: &dyn Fn(usize) -> bool,
) -> Vec<usize> {
    let known = before.filter(|before| before.kind != PivotLineKind::Grand);
    let known = known.map_or(&[][..], |before| &before.items);
    let same = known.iter().zip(&line.items);
    let same = same.take_while(|(left, right)| left == right).count();
    let depths = 0..line.items.len();
    depths
        .filter(|depth| *depth >= same || repeats(*depth))
        .collect()
}

/// Whether the field at a place among those of an axis has its items in every line.
pub(super) fn repeats_items(table: &PivotTable, fields: &[i64], depth: usize) -> bool {
    let field = fields.get(depth).copied();
    let field = field.and_then(|field| usize::try_from(field).ok());
    let field = field.and_then(|field| table.fields.get(field));
    field.is_some_and(|field| field.repeats_items)
}

pub(crate) struct Labels<'l> {
    pub(crate) table: &'l PivotTable,
    pub(crate) cache: &'l PivotCache,
    pub(crate) texts: &'l dyn PivotTexts,
    pub(crate) captions: &'l Captions,
}

impl Labels<'_> {
    /// The label of an item: a text, or the value itself where it is a number or a date.
    pub(crate) fn item(&self, field: i64, item: usize) -> CellValue {
        let Ok(field) = usize::try_from(field) else {
            let data = self.table.data_fields.get(item);
            let name = data.map(|data| data_field_name(data, self.cache));
            return CellValue::Text(name.unwrap_or_default());
        };
        let definition = self.table.fields.get(field);
        let definition = definition.and_then(|field| field.items.get(item));
        if let Some(caption) = definition.and_then(|item| item.caption.clone()) {
            return CellValue::Text(caption);
        }
        match item_value(self.table, self.cache, field, item) {
            None | Some(PivotValue::Missing) => CellValue::Text(self.captions.blank.clone()),
            // Neither is a value of its kind any more in a label.
            Some(value @ (PivotValue::Bool(_) | PivotValue::Error(_))) => {
                CellValue::Text(self.texts.text(value, None))
            }
            Some(value) => cell_value(value),
        }
    }

    fn is_blank_item(&self, field: i64, item: usize) -> bool {
        let Ok(field) = usize::try_from(field) else {
            return false;
        };
        let items = self.table.fields.get(field).map(|field| &field.items);
        let caption = items.and_then(|items| items.get(item)?.caption.as_ref());
        caption.is_none()
            && matches!(
                item_value(self.table, self.cache, field, item),
                Some(PivotValue::Missing)
            )
    }

    /// The only item of a field that is not hidden.
    fn only_item(&self, field: usize) -> Option<usize> {
        let items = self.table.fields.get(field)?.items.iter().enumerate();
        let mut shown = items.filter(|(_, item)| {
            matches!(item.kind, PivotItemKind::Data(_)) && !item.is_hidden && !item.is_missing
        });
        let (only, _) = shown.next()?;
        shown.next().is_none().then_some(only)
    }

    /// The label of an item within a longer text.
    pub(super) fn item_text(&self, field: i64, item: usize) -> String {
        match (self.item(field, item), usize::try_from(field)) {
            (CellValue::Text(text), _) => text,
            (_, Ok(field)) => item_text(self.table, self.cache, self.texts, field, item),
            (_, Err(_)) => String::new(),
        }
    }

    fn data_name(&self, data_field: usize) -> String {
        let data = self.table.data_fields.get(data_field);
        data.map_or_else(String::new, |data| data_field_name(data, self.cache))
    }

    fn grand_total(&self) -> String {
        let own = self.table.options.grand_total_caption.clone();
        own.unwrap_or_else(|| self.captions.grand_total.clone())
    }

    /// The labels of a line, each with the number of its field on the axis.
    fn of_line(
        &self,
        fields: &[i64],
        line: &PivotLine,
        before: Option<&PivotLine>,
        repeats: &dyn Fn(usize) -> bool,
    ) -> Vec<(usize, CellValue)> {
        let has_values = fields.contains(&PIVOT_VALUES_FIELD) && self.table.data_fields.len() > 1;
        match line.kind {
            PivotLineKind::Blank => Vec::new(),
            PivotLineKind::Grand => {
                let text = if has_values {
                    let name = self.data_name(line.data_field);
                    format!("{} {name}", self.captions.total_of)
                } else {
                    self.grand_total()
                };
                vec![(0, CellValue::Text(text))]
            }
            PivotLineKind::DefaultSubtotal | PivotLineKind::Subtotal(_) => {
                let Some((depth, item)) = line.items.iter().enumerate().next_back() else {
                    return Vec::new();
                };
                let field = fields.get(depth).copied().unwrap_or(PIVOT_VALUES_FIELD);
                let item = self.item_text(field, *item);
                let has_values = fields
                    .iter()
                    .skip(depth + 1)
                    .any(|f| *f == PIVOT_VALUES_FIELD)
                    && self.table.data_fields.len() > 1;
                let definition = usize::try_from(field).ok();
                let definition = definition.and_then(|field| self.table.fields.get(field));
                let own = definition.and_then(|field| field.subtotal_caption.clone());
                let text = match (line.kind, has_values) {
                    (PivotLineKind::Subtotal(function), _) => {
                        format!("{item} {}", self.captions.function(function))
                    }
                    (_, true) => format!("{item} {}", self.data_name(line.data_field)),
                    // Its own text has a `?` for the name of the item.
                    (_, false) => match own {
                        Some(own) => own.replace('?', &item),
                        None => format!("{item} {}", self.captions.subtotal),
                    },
                };
                vec![(depth, CellValue::Text(text))]
            }
            PivotLineKind::Data => {
                let depths = shown_depths(line, before, repeats).into_iter();
                let depths = depths.filter(|depth| *depth < fields.len());
                depths
                    .map(|depth| (depth, self.item(fields[depth], line.items[depth])))
                    .collect()
            }
        }
    }

    /// The names in the header of the table, which its axes and values have.
    pub(crate) fn header(&self, extent: Extent) -> Vec<HeaderName> {
        let Extent {
            header_rows,
            label_columns: labels,
        } = extent;
        let table = self.table;
        let mut names = Vec::new();
        let mut put = |row: usize, column: usize, text: String, has_button: bool| {
            names.push(HeaderName {
                row,
                column,
                text,
                has_button,
            });
        };
        let name = |field: &i64| field_name(table, self.cache, *field);
        let fields = &table.column_fields;
        let only_data = (table.data_fields.len() == 1).then(|| self.data_name(0));
        // The labels of the columns are in the last rows of the header.
        let first = header_rows.saturating_sub(fields.len());
        if fields.is_empty() {
            let last = header_rows.saturating_sub(1);
            let is_apart = header_rows > 1 || table.row_fields.contains(&PIVOT_VALUES_FIELD);
            if is_apart {
                put(last, labels, self.captions.total.clone(), false);
            }
            if let Some(name) = only_data {
                let is_corner = header_rows > 1;
                let column = if is_corner { 0 } else { labels };
                put(0, column, name, is_corner);
            }
        } else if first > 0 {
            if let Some(name) = only_data.filter(|_| !table.row_fields.is_empty()) {
                put(first - 1, 0, name, true);
            }
            let is_shown = table.options.show_headers;
            if table.options.compact {
                let caption = if fields[0] == PIVOT_VALUES_FIELD && fields.len() == 1 {
                    name(&fields[0])
                } else {
                    let own = table.options.column_header_caption.clone();
                    own.unwrap_or_else(|| self.captions.column_labels.clone())
                };
                if is_shown {
                    put(first - 1, labels, caption, true);
                }
            } else if is_shown {
                for (place, field) in fields.iter().enumerate() {
                    put(first - 1, labels + place, name(field), true);
                }
            }
        }
        if table.options.show_headers && !table.row_fields.is_empty() {
            let last = header_rows.saturating_sub(1);
            if table.options.compact {
                let own = table.options.row_header_caption.clone();
                let own = own.unwrap_or_else(|| self.captions.row_labels.clone());
                put(last, 0, own, true);
            } else {
                let columns = label_columns(table);
                for (field, column) in table.row_fields.iter().zip(columns) {
                    put(last, column, name(field), true);
                }
            }
        }
        names
    }

    /// The cells of the table.
    pub(crate) fn grid(&self, layout: &PivotLayout, extent: Extent) -> Grid {
        let Extent {
            header_rows,
            label_columns: labels,
        } = extent;
        let table = self.table;
        let fields = &table.column_fields;
        // Without data fields there is no place for values, unless other labels stand over it.
        let has_values = !table.data_fields.is_empty();
        let has_place = |fields: &[i64], count: usize| {
            if has_values || !fields.is_empty() {
                count
            } else {
                0
            }
        };
        let width = labels + has_place(fields, layout.columns.len());
        let height = header_rows + has_place(&table.row_fields, layout.rows.len());
        let mut grid = vec![vec![None; width]; height];
        let mut put = |row: usize, column: usize, value: CellValue| {
            if let Some(cell) = grid.get_mut(row).and_then(|row| row.get_mut(column)) {
                *cell = Some(value);
            }
        };
        for name in self.header(extent) {
            put(name.row, name.column, CellValue::Text(name.text));
        }
        let only_data = (table.data_fields.len() == 1).then(|| self.data_name(0));
        let first = header_rows.saturating_sub(fields.len());
        for (place, line) in layout.columns.iter().enumerate() {
            let before = place.checked_sub(1).map(|before| &layout.columns[before]);
            let repeats = |depth: usize| repeats_items(table, fields, depth);
            for (depth, label) in self.of_line(fields, line, before, &repeats) {
                put(first + depth, labels + place, label);
            }
        }
        let places = label_columns(table);
        let repeats = |depth: usize| repeats_items(table, &table.row_fields, depth);
        for (place, line) in layout.rows.iter().enumerate() {
            let row = header_rows + place;
            if table.row_fields.is_empty()
                && let Some(name) = only_data.clone().filter(|_| labels > 0)
            {
                put(row, 0, CellValue::Text(name));
            }
            let before = place.checked_sub(1).map(|before| &layout.rows[before]);
            for (depth, label) in self.of_line(&table.row_fields, line, before, &repeats) {
                put(row, places.get(depth).copied().unwrap_or(0), label);
            }
            for (column, value) in layout.values[place].iter().enumerate() {
                if let Some(value) = value.as_ref().filter(|_| has_values) {
                    put(row, labels + column, self.shown_value(value));
                }
            }
        }
        grid
    }

    /// The text for errors, if the table has one, or the value.
    fn shown_value(&self, value: &PivotValue) -> CellValue {
        match (value, &self.table.options.error_caption) {
            (PivotValue::Error(_), Some(text)) if self.table.options.show_error => {
                CellValue::Text(text.clone())
            }
            (PivotValue::Missing, _) => match &self.table.options.missing_caption {
                Some(text) if self.table.options.show_missing && !text.is_empty() => {
                    match text.trim().parse::<f64>() {
                        Ok(number) if number.is_finite() => CellValue::Number(number),
                        _ => CellValue::Text(text.clone()),
                    }
                }
                _ => CellValue::Blank,
            },
            _ => cell_value(value),
        }
    }

    /// The name and the shown item of each page field.
    pub(crate) fn pages(&self) -> Vec<[CellValue; 2]> {
        let pages = self.table.page_fields.iter().map(|page| {
            let field = i64::try_from(page.field).unwrap_or(i64::MAX);
            let name = field_name(self.table, self.cache, field);
            let definition = self.table.fields.get(page.field);
            let hides_items =
                definition.is_some_and(|field| field.items.iter().any(|item| item.is_hidden));
            let picks_items = definition.is_some_and(|field| field.multiple_items_selected);
            let shows_only = hides_items && picks_items;
            let only = shows_only.then(|| self.only_item(page.field)).flatten();
            let item = match page.item.or(only) {
                Some(item) => self.item(field, item),
                None if hides_items => CellValue::Text(self.captions.several_items.clone()),
                None => CellValue::Text(self.captions.all_items.clone()),
            };
            [CellValue::Text(name), item]
        });
        pages.collect()
    }
}
