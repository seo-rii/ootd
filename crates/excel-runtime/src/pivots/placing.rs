//! A changed pivot table as it stands on its sheet: its cells, their styles, and its merges.

use excel_model::{
    PIVOT_VALUES_FIELD, PivotCache, PivotChanges, PivotLine, PivotLineKind, PivotTable,
    ranges_of_cells,
};
use office_common::{CellValue, ExcelLimits, OmError, OmErrorCode, OmResult, Rect, StyleId};
use std::collections::HashMap;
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
    /// `now` tells what a line is after the change.
    fn new(
        fields: &[i64],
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
            identities.push(now.map(Identity::Line));
        }
        Self { roles, identities }
    }

    fn rows(
        table: &PivotTable,
        extent: Extent,
        lines: &[PivotLine],
        now: impl Fn(&PivotLine) -> Option<PivotLine>,
    ) -> Self {
        let labels = extent.header_rows;
        let first = labels.saturating_sub(table.column_fields.len());
        Self::new(&table.row_fields, (labels, first), lines, now)
    }

    fn columns(
        table: &PivotTable,
        extent: Extent,
        lines: &[PivotLine],
        now: impl Fn(&PivotLine) -> Option<PivotLine>,
    ) -> Self {
        Self::new(&table.column_fields, (extent.label_columns, 0), lines, now)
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

/// How a cell is to look.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) enum CellLook {
    Style(StyleId),
    /// A cell for which there is no example, with a number format and an indent.
    New {
        number_format_id: Option<u32>,
        indent: u32,
    },
}

/// Something about cells by rows. `None` is a cell for which there is no example.
type Carried<T> = Vec<Vec<Option<T>>>;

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
            same().or_else(in_column).or_else(in_row).or_else(like)
        });
        styles.collect()
    };
    let rows = rows.roles.iter().zip(same_rows);
    rows.map(row).collect()
}

/// Completes the styles of the cells of a table. A value without an example has the number format
/// of its data field, and a label that of its field and the indent of its level.
fn looks(
    table: &PivotTable,
    cache: &PivotCache,
    extent: Extent,
    layout: &PivotLayout,
    styles: Carried<StyleId>,
) -> Vec<Vec<CellLook>> {
    let columns = label_columns(table);
    let step = table.options.indent + 1;
    let values_on_rows = table.row_fields.contains(&PIVOT_VALUES_FIELD);
    let new_value = |row: &PivotLine, column: &PivotLine| {
        let place = if values_on_rows { row } else { column }.data_field;
        let data = table.data_fields.get(place);
        CellLook::New {
            number_format_id: data.and_then(|data| data.number_format_id),
            indent: 0,
        }
    };
    let format_of = |field: i64| {
        let field = usize::try_from(field).ok()?;
        let own = table.fields.get(field)?.number_format_id;
        own.or(cache.fields.get(field)?.number_format_id)
    };
    // The deepest level whose label is in a column.
    let new_label = |line: &PivotLine, column: usize| {
        let is_total = line.kind == PivotLineKind::Grand;
        let levels = if is_total { 1 } else { line.items.len() };
        let levels = columns.iter().take(levels).enumerate();
        let own = levels.filter(|(_, own)| **own == column);
        let level = own.map(|(level, _)| level).next_back();
        let first = columns.iter().position(|own| *own == column);
        CellLook::New {
            number_format_id: level
                .filter(|_| line.kind == PivotLineKind::Data)
                .and_then(|level| format_of(table.row_fields[level])),
            indent: level.map_or(0, |level| level - first.unwrap_or(level)) as u32 * step,
        }
    };
    let rows = styles.into_iter().enumerate().map(|(row, styles)| {
        let line = row.checked_sub(extent.header_rows);
        let line = line.and_then(|row| layout.rows.get(row));
        let looks = styles.into_iter().enumerate().map(|(column, style)| {
            let value = column.checked_sub(extent.label_columns);
            let value = value.and_then(|column| layout.columns.get(column));
            match (style, line, value) {
                (Some(style), ..) => CellLook::Style(style),
                (None, Some(row), Some(column)) => new_value(row, column),
                (None, Some(row), None) => new_label(row, column),
                (None, None, _) => CellLook::New {
                    number_format_id: None,
                    indent: 0,
                },
            }
        });
        looks.collect()
    });
    rows.collect()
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

/// A pivot table with what it writes on its sheet.
pub(crate) struct PlacedTable {
    pub(crate) table: PivotTable,
    pub(crate) grid: Grid,
    pub(crate) looks: Vec<Vec<CellLook>>,
    pub(crate) pages: Vec<[CellValue; 2]>,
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

/// Whether a table has no field that it could show.
fn is_empty(table: &PivotTable) -> bool {
    table.row_fields.is_empty() && table.column_fields.is_empty() && table.data_fields.is_empty()
}

/// The cells that Excel keeps free for a table without fields.
const EMPTY_HEIGHT: usize = 18;
const EMPTY_WIDTH: usize = 3;

/// Lays a changed table out from the first cell that it has.
pub(crate) fn placed(
    before: &Before<'_>,
    mut table: PivotTable,
    changes: &PivotChanges,
    cache: &PivotCache,
    texts: &dyn PivotTexts,
) -> OmResult<PlacedTable> {
    let old = before.table;
    let old_range = old.location.range;
    let layout = if is_empty(&table) {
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
    let same_axes = old.row_fields.len() == table.row_fields.len()
        && old.column_fields.len() == table.column_fields.len();
    let old_extent = Extent::stored(old);
    // A table that a program made without laying it out only has a place.
    let was_laid_out = !old.row_lines.is_empty() || is_empty(old);
    let keeps_extent = same_axes && was_laid_out;
    let extent = if keeps_extent {
        old_extent
    } else {
        Extent::of(&table)
    };
    let labels = Labels {
        table: &table,
        cache,
        texts,
        captions: &captions,
    };
    let grid = match (is_empty(old), is_empty(&table)) {
        (true, true) => vec![vec![None; old_range.width() as usize]; old_range.height() as usize],
        (false, true) => vec![vec![None; EMPTY_WIDTH]; EMPTY_HEIGHT],
        _ => labels.grid(&layout, extent),
    };
    let pages = labels.pages();
    let (height, width) = (grid.len(), grid.first().map_or(0, Vec::len));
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
        row_last: end(old_range.row_first, height, ExcelLimits::MAX_ROW_INDEX)?,
        col_last: end(old_range.col_first, width, ExcelLimits::MAX_COLUMN_INDEX)?,
        ..old_range
    };

    let now = |line: &PivotLine| Some(line.clone());
    let old_rows = |line: &PivotLine| changes.line(&old.row_fields, line);
    let old_columns = |line: &PivotLine| changes.line(&old.column_fields, line);
    let old_rows = Side::rows(old, old_extent, &old.row_lines, old_rows);
    let old_columns = Side::columns(old, old_extent, &old.column_lines, old_columns);
    let rows = Side::rows(&table, extent, &layout.rows, now);
    let columns = Side::columns(&table, extent, &layout.columns, now);
    let sides = ((&old_rows, &old_columns), (&rows, &columns));

    let old_styles = (old_range.row_first..=old_range.row_last).map(|row| {
        let columns = old_range.col_first..=old_range.col_last;
        columns.map(|column| (before.style)(row, column)).collect()
    });
    let styles = carried(sides.0, sides.1, &old_styles.collect::<Vec<_>>());
    let looks = looks(&table, cache, extent, &layout, styles);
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
