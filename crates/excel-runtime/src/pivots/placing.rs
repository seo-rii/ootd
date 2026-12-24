//! A changed pivot table as it stands on its sheet: its cells, their styles, and its merges.

use excel_model::{
    DEFAULT_STYLE, PIVOT_VALUES_FIELD, PivotCache, PivotChanges, PivotLine, PivotLineKind,
    PivotTable, ranges_of_cells,
};
use office_common::{CellValue, ExcelLimits, OmError, OmErrorCode, OmResult, Rect, StyleId};
use std::collections::{BTreeSet, HashMap};
use std::hash::Hash;

use super::labels::{Captions, Extent, Grid, Labels, label_columns};
use super::{PivotLayout, PivotTexts, lines};

/// What a row or a column of a pivot table is, whatever item it is for.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
enum Role {
    /// One with captions or labels, by its place from the first one with labels.
    Labels(i64),
    Line {
        kind: PivotLineKind,
        depth: usize,
        data_field: usize,
    },
}

/// What a row or a column of a pivot table is for.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
enum Identity {
    Labels(i64),
    Line(PivotLine),
}

/// The rows or the columns of a pivot table, those with captions and labels included.
struct Side {
    roles: Vec<Role>,
    identities: Vec<Option<Identity>>,
}

impl Side {
    /// `kept` is how many of the outer fields the axis has before and after the change: only their
    /// items can be the same. `now` tells what a line is after the change.
    fn new(
        (fields, kept): (&[i64], usize),
        (labels, first): (usize, usize),
        lines: &[PivotLine],
        now: impl Fn(&PivotLine) -> Option<PivotLine>,
    ) -> Self {
        let places = (0..labels).map(|place| place as i64 - first as i64);
        let mut roles = places.clone().map(Role::Labels).collect::<Vec<_>>();
        let places = places.map(|place| Some(Identity::Labels(place)));
        let mut identities = places.collect::<Vec<_>>();
        for line in lines {
            // Lines with items name their data field among those.
            let named = fields.iter().position(|field| *field == PIVOT_VALUES_FIELD);
            let named = named.and_then(|place| line.items.get(place));
            let is_total = line.kind == PivotLineKind::Grand;
            let line = PivotLine {
                data_field: named
                    .filter(|_| !is_total)
                    .copied()
                    .unwrap_or(line.data_field),
                ..line.clone()
            };
            let now = now(&line).map(|mut now| {
                if is_total {
                    now.items.clear();
                }
                now
            });
            roles.push(Role::Line {
                kind: line.kind,
                depth: if is_total { 0 } else { line.items.len() },
                data_field: now.as_ref().unwrap_or(&line).data_field,
            });
            let now = now.filter(|now| now.items.len() <= kept);
            identities.push(now.map(Identity::Line));
        }
        Self { roles, identities }
    }

    fn rows(
        table: &PivotTable,
        kept: usize,
        extent: Extent,
        lines: &[PivotLine],
        now: impl Fn(&PivotLine) -> Option<PivotLine>,
    ) -> Self {
        let labels = extent.header_rows;
        let first = labels.saturating_sub(table.column_fields.len());
        Self::new((&table.row_fields, kept), (labels, first), lines, now)
    }

    fn columns(
        table: &PivotTable,
        kept: usize,
        extent: Extent,
        lines: &[PivotLine],
        now: impl Fn(&PivotLine) -> Option<PivotLine>,
    ) -> Self {
        let labels = (extent.label_columns, 0);
        Self::new((&table.column_fields, kept), labels, lines, now)
    }

    /// For each row or column of another side, the one here that is for the same.
    fn same_as(&self, other: &Self) -> Vec<Option<usize>> {
        let mut places = HashMap::new();
        for (place, identity) in self.identities.iter().enumerate() {
            if let Some(identity) = identity {
                places.entry(identity).or_insert(place);
            }
        }
        let others = other.identities.iter();
        let others = others.map(|identity| places.get(identity.as_ref()?).copied());
        others.collect()
    }
}

/// How often something about cells, such as a style, is found.
struct Counts<K, T>(HashMap<K, Vec<(T, usize)>>);

impl<K: Eq + Hash, T: Copy + PartialEq> Counts<K, T> {
    fn new() -> Self {
        Self(HashMap::new())
    }

    fn add(&mut self, key: K, style: T) {
        let styles = self.0.entry(key).or_default();
        match styles.iter_mut().find(|(known, _)| *known == style) {
            Some((_, count)) => *count += 1,
            None => styles.push((style, 1)),
        }
    }

    /// What is found most often, and the first one of several.
    fn most(&self, key: &K) -> Option<T> {
        let styles = self.0.get(key)?.iter();
        let most = styles.reduce(|most, next| if next.1 > most.1 { next } else { most });
        most.map(|(style, _)| *style)
    }
}

/// Where a label stands in its cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) enum LabelPlace {
    /// Where its value puts it.
    Usual,
    /// On the left, by so many characters further in.
    Left(u32),
}

/// How a cell is to look: a style, and what is not as there.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) struct CellLook {
    pub(crate) style: StyleId,
    pub(crate) number_format_id: Option<u32>,
    pub(crate) label: Option<LabelPlace>,
    pub(crate) has_button: Option<bool>,
}

impl CellLook {
    fn of(style: StyleId) -> Self {
        Self {
            style,
            number_format_id: None,
            label: None,
            has_button: None,
        }
    }

    /// The look of a cell for which there is no example.
    fn new(number_format_id: Option<u32>) -> Self {
        Self {
            number_format_id,
            ..Self::of(DEFAULT_STYLE)
        }
    }
}

/// Something about cells by rows. `None` is a cell for which there is no example.
type Carried<T> = Vec<Vec<Option<T>>>;

/// What a value is whatever fields the axes have: the kinds of its row and column, and its data
/// field.
fn value_role(row: Role, column: Role) -> Option<(PivotLineKind, PivotLineKind, usize)> {
    let of = |role| match role {
        Role::Line {
            kind, data_field, ..
        } => Some((kind, data_field)),
        Role::Labels(_) => None,
    };
    let ((row, by_row), (column, by_column)) = (of(row)?, of(column)?);
    Some((row, column, by_row.max(by_column)))
}

/// Gives each cell the style, or whatever else there is, that the cell for the same had. One that
/// is new gets what most cells like it had: those of its column, those of its row, or all.
fn carried<T: Copy + PartialEq>(
    (old_rows, old_columns): (&Side, &Side),
    (rows, columns): (&Side, &Side),
    old: &[Vec<T>],
) -> Carried<T> {
    let same_rows = old_rows.same_as(rows);
    let same_columns = old_columns.same_as(columns);
    let mut by_column = Counts::new();
    let mut by_row = Counts::new();
    let mut by_role = Counts::new();
    let mut by_value = Counts::new();
    for (row, styles) in old.iter().enumerate() {
        let Some(row_role) = old_rows.roles.get(row).copied() else {
            break;
        };
        for (column, style) in styles.iter().enumerate() {
            let Some(column_role) = old_columns.roles.get(column).copied() else {
                break;
            };
            by_column.add((row_role, column), *style);
            by_row.add((row, column_role), *style);
            by_role.add((row_role, column_role), *style);
            if let Some(role) = value_role(row_role, column_role) {
                by_value.add(role, *style);
            }
        }
    }
    let row = |(row_role, same_row): (&Role, Option<usize>)| {
        let columns = columns.roles.iter().zip(&same_columns).enumerate();
        // Captions are not about the lines that they stand over.
        let has_captions = matches!(row_role, Role::Labels(place) if *place < 0);
        let styles = columns.map(|(place, (column_role, same_column))| {
            let same_column = if has_captions {
                old_columns.roles.get(place).map(|_| place)
            } else {
                *same_column
            };
            let same = || old.get(same_row?)?.get(same_column?).copied();
            let in_column = || by_column.most(&(*row_role, same_column?));
            let in_row = || by_row.most(&(same_row?, *column_role));
            let like = || by_role.most(&(*row_role, *column_role));
            let like_value = || by_value.most(&value_role(*row_role, *column_role)?);
            let known = same().or_else(in_column).or_else(in_row).or_else(like);
            known.or_else(like_value)
        });
        styles.collect()
    };
    let rows = rows.roles.iter().zip(same_rows);
    rows.map(row).collect()
}

/// A changed table with what its cells need to look right.
struct Looks<'l> {
    table: &'l PivotTable,
    old: &'l PivotTable,
    changes: &'l PivotChanges,
    cache: &'l PivotCache,
    extent: Extent,
    layout: &'l PivotLayout,
    /// How many of the outer fields the rows and the columns had before too.
    kept: [usize; 2],
    /// The cells with the buttons of fields.
    buttons: BTreeSet<(usize, usize)>,
}

impl Looks<'_> {
    fn format_of(&self, field: i64) -> Option<u32> {
        let field = usize::try_from(field).ok()?;
        let own = self.table.fields.get(field)?.number_format_id;
        own.or(self.cache.fields.get(field)?.number_format_id)
    }

    /// The number format of a data field, and whether its cells had another one.
    fn value_format(&self, row: &PivotLine, column: &PivotLine) -> (Option<u32>, bool) {
        let values_on_rows = self.table.row_fields.contains(&PIVOT_VALUES_FIELD);
        let place = if values_on_rows { row } else { column }.data_field;
        let data = self.table.data_fields.get(place);
        let mut places = self.changes.data_fields.iter();
        let old = places.position(|new| *new == Some(place));
        let old = old.and_then(|old| self.old.data_fields.get(old));
        let own = data.and_then(|data| data.number_format_id);
        (own, old.is_none_or(|old| old.number_format_id != own))
    }

    /// The deepest level whose label is in a column of the labels of a row.
    fn level_in(&self, line: &PivotLine, column: usize) -> Option<usize> {
        let columns = label_columns(self.table);
        let is_total = line.kind == PivotLineKind::Grand;
        let levels = if is_total { 1 } else { line.items.len() };
        columns.iter().take(levels).rposition(|own| *own == column)
    }

    /// Where the label of a level is in its cell: in the compact form on the left, further in
    /// than the ones of the fields around it.
    fn label_place(table: &PivotTable, kind: PivotLineKind, level: usize) -> LabelPlace {
        let field = |level: usize| {
            let field = usize::try_from(*table.row_fields.get(level)?).ok()?;
            table.fields.get(field)
        };
        let is_compact = match field(level) {
            Some(field) => field.is_compact && field.is_outline,
            None => table.options.compact,
        };
        if !is_compact {
            return LabelPlace::Usual;
        }
        if kind != PivotLineKind::Data {
            return LabelPlace::Left(0);
        }
        let columns = label_columns(table);
        let first = columns.iter().position(|own| *own == columns[level]);
        let steps = u32::try_from(level - first.unwrap_or(level)).unwrap_or(0);
        LabelPlace::Left(steps * (table.options.indent + 1))
    }

    /// The look of a cell, for which `known` is the style of its example and whether that one had
    /// a button. A value without an example has the number format of its data field, and a label
    /// that of its field and the indent of its level.
    fn of(&self, (row, column): (usize, usize), known: Option<(StyleId, bool)>) -> CellLook {
        let extent = self.extent;
        let line = row.checked_sub(extent.header_rows);
        let line = line.and_then(|row| self.layout.rows.get(row));
        let value = column.checked_sub(extent.label_columns);
        let value = value.and_then(|column| self.layout.columns.get(column));
        let as_before = known.map(|(style, _)| CellLook::of(style));
        match (line, value) {
            (Some(row), Some(column)) => {
                let (format, is_other) = self.value_format(row, column);
                match as_before {
                    Some(look) if is_other => CellLook {
                        number_format_id: Some(format.unwrap_or(0)),
                        ..look
                    },
                    Some(look) => look,
                    None => CellLook::new(format),
                }
            }
            (Some(line), None) => {
                let Some(level) = self.level_in(line, column) else {
                    return as_before.unwrap_or(CellLook::new(None));
                };
                let place = |table| Self::label_place(table, line.kind, level);
                let label = place(self.table);
                let is_known = level < self.kept[0] || line.kind == PivotLineKind::Grand;
                if let Some(look) = as_before.filter(|_| is_known) {
                    return CellLook {
                        label: Some(label).filter(|label| *label != place(self.old)),
                        ..look
                    };
                }
                let own = self.table.row_fields.get(level);
                let own = own.filter(|_| line.kind == PivotLineKind::Data);
                CellLook {
                    label: Some(label).filter(|label| *label != LabelPlace::Usual),
                    ..CellLook::new(own.and_then(|field| self.format_of(*field)))
                }
            }
            (None, _) => {
                let has_button = self.buttons.contains(&(row, column));
                let first =
                    extent.header_rows - self.table.column_fields.len().min(extent.header_rows);
                let level = value.and(row.checked_sub(first));
                let field = level.and_then(|level| self.table.column_fields.get(level));
                let is_known = level.is_none_or(|level| level < self.kept[1]);
                let is_total = value.is_some_and(|line| line.kind == PivotLineKind::Grand);
                match (known.filter(|_| is_known || is_total), field) {
                    (Some((style, had_button)), _) => CellLook {
                        has_button: Some(has_button).filter(|_| had_button != has_button),
                        ..CellLook::of(style)
                    },
                    (None, Some(field)) => {
                        let is_item = value.is_some_and(|line| line.kind == PivotLineKind::Data);
                        CellLook::new(self.format_of(*field).filter(|_| is_item))
                    }
                    (None, None) => CellLook {
                        has_button: has_button.then_some(true),
                        ..CellLook::new(None)
                    },
                }
            }
        }
    }
}

/// The merges of the labels of an axis, as a row of labels sees them: how many lines and how many
/// levels further each label goes.
fn label_merges(table: &PivotTable, is_rows: bool, lines: &[PivotLine]) -> Vec<[usize; 4]> {
    let fields = if is_rows {
        &table.row_fields
    } else {
        &table.column_fields
    };
    let levels = fields.len();
    let mut merges = Vec::new();
    let has_own_lines = |depth: usize| {
        let field = usize::try_from(fields[depth]).ok();
        let field = field.and_then(|field| table.fields.get(field));
        is_rows && field.map_or(table.options.outline_data, |field| field.is_outline)
    };
    let mut before = &[][..];
    for (place, line) in lines.iter().enumerate() {
        if line.kind != PivotLineKind::Data {
            if line.kind != PivotLineKind::Blank && levels > 1 {
                let level = match line.kind {
                    PivotLineKind::Grand => 0,
                    _ => line.items.len().saturating_sub(1),
                };
                merges.push([place, level, place, levels - 1]);
            }
            before = &[];
            continue;
        }
        let same = before.iter().zip(&line.items);
        let same = same.take_while(|(left, right)| left == right).count();
        before = &line.items;
        for level in same..line.items.len().min(levels) {
            if has_own_lines(level) {
                continue;
            }
            let later = lines[place + 1..].iter().take_while(|later| {
                let is_total = later.kind == PivotLineKind::Grand;
                let is_own = later.kind != PivotLineKind::Data && later.items.len() == level + 1;
                !is_total && !is_own && later.items.starts_with(&line.items[..=level])
            });
            merges.push([place, level, place + later.count(), level]);
        }
    }
    merges.retain(|[first, level, last, end]| first < last || level < end);
    merges
}

/// The name and the shown item of a page field, and how their cells look.
pub(crate) struct PlacedPage {
    pub(crate) values: [CellValue; 2],
    pub(crate) looks: [CellLook; 2],
}

/// A pivot table with what it writes on its sheet.
pub(crate) struct PlacedTable {
    pub(crate) table: PivotTable,
    pub(crate) grid: Grid,
    pub(crate) looks: Vec<Vec<CellLook>>,
    pub(crate) pages: Vec<PlacedPage>,
    /// The merges of its labels, `None` where labels are not merged.
    pub(crate) merges: Option<Vec<Rect>>,
    /// The cells that are now for what each of the areas was for.
    pub(crate) areas: Vec<Vec<Rect>>,
}

/// The sheet of a pivot table as it is before a change of the table.
pub(crate) struct Before<'b> {
    pub(crate) table: &'b PivotTable,
    pub(crate) cache: &'b PivotCache,
    pub(crate) text: &'b dyn Fn(u32, u32) -> Option<String>,
    pub(crate) style: &'b dyn Fn(u32, u32) -> StyleId,
    /// Cells that a conditional format is for, or something else that goes with the table.
    pub(crate) areas: &'b [Vec<Rect>],
}

/// How many of the outer fields an axis has before and after a change.
fn kept_fields(old: &[i64], new: &[i64], changes: &PivotChanges) -> usize {
    let same = old.iter().zip(new).take_while(|(old, new)| {
        let now = match usize::try_from(**old) {
            Ok(number) => changes
                .field(number)
                .and_then(|now| i64::try_from(now).ok()),
            Err(_) => Some(**old),
        };
        now == Some(**new)
    });
    same.count()
}

/// The cells that Excel keeps free for a table without fields.
const EMPTY_HEIGHT: usize = 18;
const EMPTY_WIDTH: usize = 3;

/// The empty cells of a table without fields. Page fields alone leave one.
fn empty_grid(old: &PivotTable, table: &PivotTable) -> Grid {
    let has_pages = !table.page_fields.is_empty();
    if old.is_empty() && old.page_fields.is_empty() != has_pages {
        let range = old.location.range;
        return vec![vec![None; range.width() as usize]; range.height() as usize];
    }
    if has_pages {
        return vec![vec![None]];
    }
    vec![vec![None; EMPTY_WIDTH]; EMPTY_HEIGHT]
}

/// The page fields with their cells as they were, if the table had them already.
fn placed_pages(
    before: &Before<'_>,
    looks: &Looks<'_>,
    values: Vec<[CellValue; 2]>,
) -> Vec<PlacedPage> {
    let (old, changes) = (before.table, looks.changes);
    let pages = looks.table.page_fields.iter().zip(values);
    let pages = pages.map(|(page, values)| {
        let number = changes.fields.get(page.field).copied().flatten();
        let known = old.page_fields.iter().enumerate();
        let mut known = known.filter(|(_, own)| Some(own.field) == number);
        let known = known.next();
        let cell = known.and_then(|(place, _)| old.page_cell(place));
        let mut styles = match cell {
            Some((row, column)) => {
                [column, column + 1].map(|column| CellLook::of((before.style)(row, column)))
            }
            None => [
                CellLook {
                    has_button: Some(true),
                    ..CellLook::new(None)
                },
                CellLook::new(None),
            ],
        };
        // Another item may be of another kind than the text that was there.
        let item = known.and_then(|(_, own)| changes.item(own.field, own.item?));
        if matches!(values[1], CellValue::Number(_)) && (known.is_none() || item != page.item) {
            let field = i64::try_from(page.field).unwrap_or(i64::MAX);
            styles[1].number_format_id = looks.format_of(field);
        }
        PlacedPage {
            values,
            looks: styles,
        }
    });
    pages.collect()
}

/// Lays a changed table out from the first cell that it has. It moves down only where there is no
/// room for its page fields above it.
pub(crate) fn placed(
    before: &Before<'_>,
    mut table: PivotTable,
    changes: &PivotChanges,
    cache: &PivotCache,
    texts: &dyn PivotTexts,
) -> OmResult<PlacedTable> {
    let old = before.table;
    let old_range = old.location.range;
    let layout = if table.is_empty() {
        PivotLayout {
            rows: Vec::new(),
            columns: Vec::new(),
            values: Vec::new(),
        }
    } else {
        lines::pivot_layout(&table, cache, texts)?
    };
    let at = |row: i64, column: i64| {
        let row = u32::try_from(i64::from(old_range.row_first) + row).ok()?;
        let column = u32::try_from(i64::from(old_range.col_first) + column).ok()?;
        (before.text)(row, column)
    };
    let captions = Captions::of(old, before.cache, texts, &at);
    let old_extent = Extent::stored(old);
    let extent = Extent::of(&table);
    // A table that a program made without laying it out only has a place.
    let was_laid_out = !old.row_lines.is_empty() || old.is_empty();
    let keeps_extent = was_laid_out
        && Extent::of(old) == extent
        && old.column_fields.len() == table.column_fields.len();
    let extent = if keeps_extent { old_extent } else { extent };
    let labels = Labels {
        table: &table,
        cache,
        texts,
        captions: &captions,
    };
    let grid = if table.is_empty() {
        empty_grid(old, &table)
    } else {
        labels.grid(&layout, extent)
    };
    let (height, width) = (grid.len(), grid.first().map_or(0, Vec::len));
    let (page_rows, page_columns) = table.page_shape();
    let has_same_pages = old.page_shape() == (page_rows, page_columns);
    let row_first = match page_rows {
        0 => old_range.row_first,
        _ if has_same_pages => old_range.row_first,
        // There is an empty row between.
        rows => old_range.row_first.max(rows.saturating_add(2)),
    };
    let end = |first: u32, count: usize, most: u32| {
        let last = u32::try_from(count.max(1) - 1).ok();
        let last = last.and_then(|last| first.checked_add(last));
        last.filter(|last| *last <= most).ok_or_else(|| {
            OmError::new(
                OmErrorCode::InvalidState,
                "the pivot table does not fit on its sheet",
            )
        })
    };
    let range = Rect {
        row_first,
        row_last: end(row_first, height, ExcelLimits::MAX_ROW_INDEX)?,
        col_last: end(old_range.col_first, width, ExcelLimits::MAX_COLUMN_INDEX)?,
        ..old_range
    };

    let kept = [
        kept_fields(&old.row_fields, &table.row_fields, changes),
        kept_fields(&old.column_fields, &table.column_fields, changes),
    ];
    let now = |line: &PivotLine| Some(line.clone());
    let old_rows = |line: &PivotLine| changes.line(&old.row_fields, line);
    let old_columns = |line: &PivotLine| changes.line(&old.column_fields, line);
    let old_rows = Side::rows(old, kept[0], old_extent, &old.row_lines, old_rows);
    let old_columns = Side::columns(old, kept[1], old_extent, &old.column_lines, old_columns);
    let rows = Side::rows(&table, kept[0], extent, &layout.rows, now);
    let columns = Side::columns(&table, kept[1], extent, &layout.columns, now);
    let sides = ((&old_rows, &old_columns), (&rows, &columns));

    let buttons = |labels: &Labels<'_>, extent: Extent| {
        let names = labels.header(extent).into_iter();
        let names = names.filter(|name| name.has_button);
        names.map(|name| (name.row, name.column)).collect()
    };
    let old_labels = Labels {
        table: old,
        cache: before.cache,
        texts,
        captions: &captions,
    };
    let old_buttons: BTreeSet<_> = buttons(&old_labels, old_extent);
    let old_styles = (old_range.row_first..=old_range.row_last).enumerate();
    let old_styles = old_styles.map(|(place, row)| {
        let columns = (old_range.col_first..=old_range.col_last).enumerate();
        let columns = columns.map(|(column_place, column)| {
            let has_button = old_buttons.contains(&(place, column_place));
            ((before.style)(row, column), has_button)
        });
        columns.collect()
    });
    let styles = carried(sides.0, sides.1, &old_styles.collect::<Vec<_>>());
    let looks = Looks {
        table: &table,
        old,
        changes,
        cache,
        extent,
        layout: &layout,
        kept,
        buttons: buttons(&labels, extent),
    };
    let pages = placed_pages(before, &looks, labels.pages());
    let cells = grid.iter().enumerate().map(|(row, cells)| {
        let cells = (0..cells.len()).map(|column| {
            let known = styles.get(row).and_then(|styles| styles.get(column));
            looks.of((row, column), known.copied().flatten())
        });
        cells.collect()
    });
    let looks = cells.collect();
    let areas = before.areas.iter().map(|area| {
        let was_in = (old_range.row_first..=old_range.row_last).map(|row| {
            let columns = old_range.col_first..=old_range.col_last;
            let is_in = |column| area.iter().any(|part| part.contains(row, column));
            columns.map(is_in).collect()
        });
        let is_in = carried(sides.0, sides.1, &was_in.collect::<Vec<_>>());
        let cells = (range.row_first..).zip(&is_in).flat_map(|(row, is_in)| {
            let cells = (range.col_first..).zip(is_in);
            let cells = cells.filter(|(_, is_in)| **is_in == Some(true));
            cells.map(move |(column, _)| (row, column))
        });
        ranges_of_cells(cells)
    });
    let areas = areas.collect();
    let merges = table.options.merge_items.then(|| {
        let first_level = extent.header_rows.saturating_sub(table.column_fields.len());
        let rect = |row: usize, column: usize, last_row: usize, last_column: usize| Rect {
            row_first: range.row_first + row as u32,
            col_first: range.col_first + column as u32,
            row_last: range.row_first + last_row as u32,
            col_last: range.col_first + last_column as u32,
        };
        // Labels in compact form are all in one column.
        let columns = label_columns(&table);
        let rows = label_merges(&table, true, &layout.rows).into_iter();
        let rows = rows.map(|[first, level, last, end]| {
            let row = extent.header_rows;
            rect(row + first, columns[level], row + last, columns[end])
        });
        let columns = label_merges(&table, false, &layout.columns).into_iter();
        let columns = columns.map(|[first, level, last, end]| {
            let (row, column) = (first_level, extent.label_columns);
            rect(row + level, column + first, row + end, column + last)
        });
        let merges = rows.chain(columns);
        let is_several = |merge: &Rect| merge.height() > 1 || merge.width() > 1;
        merges.filter(is_several).collect()
    });

    table.location.range = range;
    if !keeps_extent {
        table.location.first_header_row = first_header_row(&table, extent);
    }
    if !has_same_pages {
        table.location.page_rows = page_rows;
        table.location.page_columns = page_columns;
    }
    table.location.first_data_row = extent.header_rows as u32;
    table.location.first_data_column = extent.label_columns as u32;
    table.row_lines = layout.rows;
    table.column_lines = layout.columns;
    Ok(PlacedTable {
        table,
        grid,
        looks,
        pages,
        merges,
        areas,
    })
}

/// The first row with labels of columns, or the first one after the captions if there are none.
fn first_header_row(table: &PivotTable, extent: Extent) -> u32 {
    let first = extent.header_rows.saturating_sub(table.column_fields.len());
    u32::try_from(first).unwrap_or(0)
}
