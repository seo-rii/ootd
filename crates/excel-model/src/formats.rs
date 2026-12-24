//! Cell styles, row and column layout, and merges of a worksheet.
//!
//! A style reaches a cell through the cell itself, its row, or its column, in that order. Commands
//! here read and change what every cell of a range has without storing more cells than the result
//! needs: a whole column takes a new style through its column, a whole row through its row.

use crate::{CellData, FormulaGroupKind, ReplacedCells, WorksheetData};
use office_common::{
    CellValue, DeletedRows, ExcelLimits, OmError, OmErrorCode, OmResult, Rect, StructuralAxis,
    StructuralShift, StyleId,
};
use std::collections::{BTreeMap, BTreeSet};

/// The style of a cell that names none.
pub const DEFAULT_STYLE: StyleId = StyleId(0);

/// The most cells or rows that one change of format may store.
const MAX_STORED_CELLS: u64 = 1 << 21;

/// Ranges up to this many cells are looked up cell by cell instead of by their rows.
const LOOKUP_CELLS: u64 = 1 << 12;

/// What a row states about its height and visibility.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub struct RowLayout {
    /// In points.
    pub height: Option<f64>,
    /// Whether the height was chosen, rather than fitted to the cells.
    pub custom_height: bool,
    pub hidden: bool,
}

/// What a column states about its width and visibility.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub struct ColumnLayout {
    /// In characters of the default font, padding included.
    pub width: Option<f64>,
    /// Whether the width was chosen, rather than that of the worksheet.
    pub custom_width: bool,
    /// Whether the width was fitted to the cells.
    pub best_fit: bool,
    pub hidden: bool,
}

/// What a worksheet gives to rows and columns that state nothing.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub struct SheetFormat {
    pub row_height: Option<f64>,
    /// Whether the height was chosen, rather than that of the default font.
    pub custom_height: bool,
    pub column_width: Option<f64>,
    /// The characters that a column holds where no width is given.
    pub base_column_characters: Option<f64>,
    pub rows_hidden: bool,
}

/// The rows, columns, and merges that differ from the worksheet's source.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct WorksheetLayoutChanges {
    pub rows: BTreeSet<u32>,
    pub columns: bool,
    pub merges: bool,
    /// The list of tables.
    pub tables: bool,
    pub sheet_format: bool,
    /// The worksheet's own filter.
    pub filter: bool,
    /// The order in which cells were last sorted.
    pub sort: bool,
    pub validations: bool,
    pub conditional_formats: bool,
    pub sparklines: bool,
    pub hyperlinks: bool,
    pub notes: bool,
    /// What the window shows of the sheet.
    pub view: bool,
    pub page_setup: bool,
}

impl WorksheetLayoutChanges {
    /// Whether no change goes with the cells of the sheet.
    pub fn is_empty(&self) -> bool {
        self.rows.is_empty()
            && !self.columns
            && !self.merges
            && !self.tables
            && !self.sheet_format
            && !self.filter
            && !self.sort
            && !self.validations
            && !self.conditional_formats
            && !self.sparklines
            && !self.hyperlinks
            && !self.notes
    }

    /// Whether the way that the sheet is shown or printed changed, which its cells do not need.
    pub fn has_presentation(&self) -> bool {
        self.view || self.page_setup
    }
}

/// Where the cells of a range take their styles from.
struct RangeStyles {
    /// The styles of the stored cells.
    stored: BTreeSet<StyleId>,
    /// The styled rows of the range that have cells without a style of their own.
    rows: BTreeMap<u32, StyleId>,
    /// The columns of the range that show in rows without a style, as spans of one style.
    columns: Vec<(u32, u32, StyleId)>,
}

fn contains(rect: Rect, (row, col): (u32, u32)) -> bool {
    (rect.row_first..=rect.row_last).contains(&row)
        && (rect.col_first..=rect.col_last).contains(&col)
}

fn overlap(left: Rect, right: Rect) -> bool {
    left.row_first <= right.row_last
        && right.row_first <= left.row_last
        && left.col_first <= right.col_last
        && right.col_first <= left.col_last
}

fn encloses(outer: Rect, inner: Rect) -> bool {
    contains(outer, (inner.row_first, inner.col_first))
        && contains(outer, (inner.row_last, inner.col_last))
}

fn is_whole_rows(rect: Rect) -> bool {
    rect.col_first == 1 && rect.col_last == ExcelLimits::MAX_COLUMN_INDEX
}

fn is_whole_columns(rect: Rect) -> bool {
    rect.row_first == 1 && rect.row_last == ExcelLimits::MAX_ROW_INDEX
}

fn cell_count(rect: Rect) -> u64 {
    u64::from(rect.height()) * u64::from(rect.width())
}

fn columns_rect(first: u32, last: u32) -> Rect {
    Rect {
        row_first: 1,
        row_last: ExcelLimits::MAX_ROW_INDEX,
        col_first: first,
        col_last: last,
    }
}

fn row_rect(row: u32) -> Rect {
    Rect {
        row_first: row,
        row_last: row,
        col_first: 1,
        col_last: ExcelLimits::MAX_COLUMN_INDEX,
    }
}

/// The spans of `first..=last` that one entry covers, with the first entry that covers each.
fn column_spans<T: Copy + PartialEq>(
    entries: &[(Rect, T)],
    first: u32,
    last: u32,
) -> Vec<(u32, u32, Option<T>)> {
    let mut starts = BTreeSet::from([first]);
    for (range, _) in entries {
        starts.extend(
            [range.col_first, range.col_last.saturating_add(1)]
                .into_iter()
                .filter(|start| (first..=last).contains(start)),
        );
    }
    let starts = starts.into_iter().collect::<Vec<_>>();
    let mut spans = Vec::<(u32, u32, Option<T>)>::new();
    for (index, &start) in starts.iter().enumerate() {
        let end = starts.get(index + 1).map_or(last, |next| next - 1);
        let value = entries
            .iter()
            .find(|(range, _)| (range.col_first..=range.col_last).contains(&start))
            .map(|(_, value)| *value);
        match spans.last_mut() {
            Some(previous) if previous.2 == value => previous.1 = end,
            _ => spans.push((start, end, value)),
        }
    }
    spans
}

/// Gives the columns of each span a new entry, or none, and leaves the others as they are.
fn set_column_spans<T: Copy + PartialEq>(
    entries: &mut Vec<(Rect, T)>,
    spans: &[(u32, u32, Option<T>)],
) {
    let mut kept = Vec::new();
    for (first, last, value) in column_spans(entries, 1, ExcelLimits::MAX_COLUMN_INDEX) {
        let mut start = first;
        for &(span_first, span_last, _) in spans {
            if span_last < start || span_first > last {
                continue;
            }
            if span_first > start {
                kept.push((start, span_first - 1, value));
            }
            start = span_last + 1;
        }
        if start <= last {
            kept.push((start, last, value));
        }
    }
    kept.extend_from_slice(spans);
    kept.sort_by_key(|(first, _, _)| *first);
    *entries = kept
        .into_iter()
        .filter_map(|(first, last, value)| Some((columns_rect(first, last), value?)))
        .collect();
}

/// What is left from `first` to `last` without some rows, which come in order.
pub(crate) fn spans_between(
    left_out: impl IntoIterator<Item = u32>,
    first: u32,
    last: u32,
) -> Vec<(u32, u32)> {
    let mut spans = Vec::new();
    let mut next = first;
    for row in left_out {
        if next < row {
            spans.push((next, row - 1));
        }
        next = row + 1;
    }
    if next <= last {
        spans.push((next, last));
    }
    spans
}

impl WorksheetData {
    /// The style that a cell shows, stored or not.
    pub fn effective_style(&self, key: (u32, u32)) -> StyleId {
        match self.cells.get(&key) {
            Some(cell) => cell.style_id,
            None => self.inherited_style(key),
        }
        .unwrap_or(DEFAULT_STYLE)
    }

    /// The stored cells of a range, in row order.
    pub fn stored_cells(&self, rect: Rect) -> Vec<((u32, u32), &CellData)> {
        if cell_count(rect) <= LOOKUP_CELLS {
            return (rect.row_first..=rect.row_last)
                .flat_map(|row| (rect.col_first..=rect.col_last).map(move |col| (row, col)))
                .filter_map(|key| Some((key, self.cells.get(&key)?)))
                .collect();
        }
        self.cells
            .range((rect.row_first, 0)..=(rect.row_last, u32::MAX))
            .filter(|(key, _)| contains(rect, **key))
            .map(|(key, cell)| (*key, cell))
            .collect()
    }

    fn range_styles(&self, rect: Rect) -> RangeStyles {
        let owners = &self.structural_owners;
        let mut rows = owners
            .row_styles
            .range(rect.row_first..=rect.row_last)
            .map(|(row, style)| (*row, (*style, u64::from(rect.width()))))
            .collect::<BTreeMap<_, _>>();
        let plain_rows = u64::from(rect.height()) - rows.len() as u64;
        let mut columns = column_spans(&owners.column_styles, rect.col_first, rect.col_last)
            .into_iter()
            .map(|(first, last, style)| {
                let missing = plain_rows * u64::from(last - first + 1);
                (first, last, style.unwrap_or(DEFAULT_STYLE), missing)
            })
            .collect::<Vec<_>>();
        let mut stored = BTreeSet::new();
        for ((row, col), cell) in self.stored_cells(rect) {
            stored.insert(cell.style_id.unwrap_or(DEFAULT_STYLE));
            if let Some((_, missing)) = rows.get_mut(&row) {
                *missing -= 1;
            } else {
                let index = columns.partition_point(|(_, last, _, _)| *last < col);
                columns[index].3 -= 1;
            }
        }
        RangeStyles {
            stored,
            rows: rows
                .into_iter()
                .filter(|(_, (_, missing))| *missing > 0)
                .map(|(row, (style, _))| (row, style))
                .collect(),
            columns: columns
                .into_iter()
                .filter(|(_, _, _, missing)| *missing > 0)
                .map(|(first, last, style, _)| (first, last, style))
                .collect(),
        }
    }

    /// Every style that some cell of the range has, stored or not.
    pub fn styles_in(&self, rect: Rect) -> BTreeSet<StyleId> {
        let RangeStyles {
            mut stored,
            rows,
            columns,
        } = self.range_styles(rect);
        stored.extend(rows.into_values());
        stored.extend(columns.into_iter().map(|(_, _, style)| style));
        stored
    }

    /// Refuses a change of format that would have to store more cells than a worksheet can hold.
    pub fn ensure_restyle_fits(&self, rect: Rect) -> OmResult<()> {
        let RangeStyles { rows, columns, .. } = self.range_styles(rect);
        let width = u64::from(rect.width());
        let stored = if is_whole_columns(rect) {
            if is_whole_rows(rect) {
                0
            } else {
                rows.len() as u64 * width
            }
        } else if is_whole_rows(rect) {
            // A row takes one style. The columns with another store their cells.
            let widest = columns
                .iter()
                .map(|(first, last, _)| last - first + 1)
                .max()
                .unwrap_or(0);
            let others = columns
                .iter()
                .map(|(first, last, _)| u64::from(last - first + 1))
                .sum::<u64>()
                - u64::from(widest);
            u64::from(rect.height()) * (others + 1)
        } else {
            cell_count(rect)
        };
        if stored > MAX_STORED_CELLS {
            return Err(OmError::unsupported(format!(
                "formatting this range would store {stored} cells, more than the {MAX_STORED_CELLS} that one change may store"
            )));
        }
        Ok(())
    }

    /// Gives every cell of a range the style that `new_styles` maps its own to. A style that is
    /// not in the map stays.
    pub fn restyle(
        &mut self,
        rect: Rect,
        new_styles: &BTreeMap<StyleId, StyleId>,
    ) -> OmResult<bool> {
        self.ensure_restyle_fits(rect)?;
        let new_style = |style: StyleId| new_styles.get(&style).copied().unwrap_or(style);
        let is_changed = |style: StyleId| new_style(style) != style;
        let RangeStyles { rows, columns, .. } = self.range_styles(rect);

        let restyled = self
            .stored_cells(rect)
            .into_iter()
            .map(|(key, cell)| (key, cell.style_id.unwrap_or(DEFAULT_STYLE)))
            .filter(|(_, style)| is_changed(*style))
            .map(|(key, style)| (key, new_style(style)))
            .collect::<Vec<_>>();
        let mut added = Vec::new();
        let add_row = |added: &mut Vec<_>, row: u32, first: u32, last: u32, style: StyleId| {
            added.extend(
                (first..=last)
                    .map(|col| (row, col))
                    .filter(|key| !self.cells.contains_key(key))
                    .map(|key| (key, new_style(style))),
            );
        };
        let mut row_styles = BTreeMap::new();
        let mut column_styles = Vec::new();
        if is_whole_columns(rect) {
            column_styles = column_spans(
                &self.structural_owners.column_styles,
                rect.col_first,
                rect.col_last,
            )
            .into_iter()
            .map(|(first, last, style)| (first, last, style.unwrap_or(DEFAULT_STYLE)))
            .filter(|(_, _, style)| is_changed(*style))
            .map(|(first, last, style)| {
                let style = Some(new_style(style)).filter(|style| *style != DEFAULT_STYLE);
                (first, last, style)
            })
            .collect();
            // The style of a row comes before that of its columns.
            for (row, style) in &self.structural_owners.row_styles {
                if !is_changed(*style) {
                    continue;
                }
                if is_whole_rows(rect) {
                    row_styles.insert(*row, new_style(*style));
                } else {
                    add_row(&mut added, *row, rect.col_first, rect.col_last, *style);
                }
            }
        } else if is_whole_rows(rect) {
            let spans = column_spans(
                &self.structural_owners.column_styles,
                1,
                ExcelLimits::MAX_COLUMN_INDEX,
            );
            let widest = spans
                .iter()
                .max_by_key(|(first, last, _)| last - first)
                .and_then(|(_, _, style)| *style)
                .unwrap_or(DEFAULT_STYLE);
            for row in rect.row_first..=rect.row_last {
                if let Some(style) = self.structural_owners.row_styles.get(&row) {
                    if is_changed(*style) {
                        row_styles.insert(row, new_style(*style));
                    }
                    continue;
                }
                if is_changed(widest) {
                    row_styles.insert(row, new_style(widest));
                }
                for &(first, last, style) in &spans {
                    let style = style.unwrap_or(DEFAULT_STYLE);
                    let shown = if is_changed(widest) {
                        new_style(widest)
                    } else {
                        style
                    };
                    if new_style(style) != shown {
                        add_row(&mut added, row, first, last, style);
                    }
                }
            }
        } else {
            for (row, style) in rows {
                if is_changed(style) {
                    add_row(&mut added, row, rect.col_first, rect.col_last, style);
                }
            }
            let columns = columns
                .into_iter()
                .filter(|(_, _, style)| is_changed(*style))
                .collect::<Vec<_>>();
            if !columns.is_empty() {
                for row in rect.row_first..=rect.row_last {
                    if self.structural_owners.row_styles.contains_key(&row) {
                        continue;
                    }
                    for &(first, last, style) in &columns {
                        add_row(&mut added, row, first, last, style);
                    }
                }
            }
        }

        let changed = !(restyled.is_empty()
            && added.is_empty()
            && row_styles.is_empty()
            && column_styles.is_empty());
        for (key, style) in added {
            self.cells.insert(
                key,
                CellData {
                    value: CellValue::Blank,
                    formula: None,
                    style_id: Some(style),
                },
            );
            self.dirty_cells.insert(key);
        }
        let has_column_styles = !self.structural_owners.column_styles.is_empty();
        for (row, style) in row_styles {
            // A row in the default style only needs to say so where it covers a column's.
            if style == DEFAULT_STYLE && !has_column_styles {
                self.structural_owners.row_styles.remove(&row);
            } else {
                self.structural_owners.row_styles.insert(row, style);
            }
            self.mark_row_changed(row);
        }
        if !column_styles.is_empty() {
            set_column_spans(&mut self.structural_owners.column_styles, &column_styles);
            self.mark_columns_changed();
        }
        for (key, style) in restyled {
            self.set_stored_style(key, style);
        }
        self.dirty |= changed;
        Ok(changed)
    }

    /// Styles a stored cell. A cell in the default style names it only where its row or column has
    /// another, and an empty one is not stored at all.
    fn set_stored_style(&mut self, key: (u32, u32), style: StyleId) {
        let is_plain =
            style == DEFAULT_STYLE && self.inherited_style(key).unwrap_or(style) == style;
        let is_empty = self
            .cells
            .get(&key)
            .is_some_and(|cell| cell.formula.is_none() && matches!(cell.value, CellValue::Blank));
        if is_plain
            && is_empty
            && self.spill_owner_for_key(key).is_none()
            && !self.spill_ranges.contains_key(&key)
            && !self.dynamic_array_formulas.contains(&key)
        {
            self.cells.remove(&key);
        } else if let Some(cell) = self.cells.get_mut(&key) {
            cell.style_id = (!is_plain).then_some(style);
        }
        self.dirty_cells.insert(key);
    }

    /// Gives single cells a style each, or none of their own, so that they look like their row or
    /// column.
    pub fn set_cell_styles(&mut self, styles: &BTreeMap<(u32, u32), Option<StyleId>>) -> bool {
        let mut changed = false;
        for (key, style) in styles {
            let inherited = self.inherited_style(*key).unwrap_or(DEFAULT_STYLE);
            let style = style.unwrap_or(inherited);
            if self.effective_style(*key) == style {
                continue;
            }
            changed = true;
            if style != inherited {
                self.cells.entry(*key).or_insert(CellData {
                    value: CellValue::Blank,
                    formula: None,
                    style_id: None,
                });
            }
            self.set_stored_style(*key, style);
        }
        self.dirty |= changed;
        changed
    }

    /// Gives every cell of a range the default style and takes its merges apart.
    pub fn clear_formats(&mut self, rect: Rect) -> OmResult<bool> {
        let new_styles = self
            .styles_in(rect)
            .into_iter()
            .map(|style| (style, DEFAULT_STYLE))
            .collect();
        let mut changed = self.restyle(rect, &new_styles)?;
        // A cell may name the default style although it need not.
        let named = self
            .stored_cells(rect)
            .into_iter()
            .filter(|(key, cell)| {
                cell.style_id == Some(DEFAULT_STYLE)
                    && self.inherited_style(*key).unwrap_or(DEFAULT_STYLE) == DEFAULT_STYLE
            })
            .map(|(key, _)| key)
            .collect::<Vec<_>>();
        changed |= !named.is_empty();
        for key in named {
            self.set_stored_style(key, DEFAULT_STYLE);
        }
        if changed {
            self.refit_rows(rect.row_first, rect.row_last);
        }
        changed |= self.unmerge(rect);
        self.dirty |= changed;
        Ok(changed)
    }

    fn mark_row_changed(&mut self, row: u32) {
        self.layout_changes.rows.insert(row);
        let ranges = &mut self.structural_owners.row_metadata_ranges;
        let index = ranges.partition_point(|range| range.row_first < row);
        if ranges.get(index).is_none_or(|range| range.row_first != row) {
            ranges.insert(index, row_rect(row));
        }
        self.dirty = true;
    }

    fn mark_columns_changed(&mut self) {
        self.layout_changes.columns = true;
        let owners = &mut self.structural_owners;
        let covered = owners
            .column_metadata_ranges
            .iter()
            .copied()
            .chain(owners.column_styles.iter().map(|(range, _)| *range))
            .chain(owners.column_layouts.iter().map(|(range, _)| *range))
            .map(|range| (range, ()))
            .collect::<Vec<_>>();
        owners.column_metadata_ranges = column_spans(&covered, 1, ExcelLimits::MAX_COLUMN_INDEX)
            .into_iter()
            .filter(|(_, _, covered)| covered.is_some())
            .map(|(first, last, _)| columns_rect(first, last))
            .collect();
        self.dirty = true;
    }

    /// What a row states, or the worksheet's own format for a row that states nothing.
    pub fn row_layout(&self, row: u32) -> RowLayout {
        let owners = &self.structural_owners;
        let format = owners.sheet_format;
        let stated = owners.row_layouts.get(&row).copied();
        RowLayout {
            height: stated
                .and_then(|layout| layout.height)
                .or(format.row_height),
            custom_height: stated.is_some_and(|layout| layout.custom_height),
            // Where rows start hidden, the source states every row that is not.
            hidden: stated.map_or(format.rows_hidden, |layout| layout.hidden),
        }
    }

    /// The rows from `first` to `last` that are not hidden, as the first and last of those that
    /// follow each other.
    pub fn shown_rows(&self, first: u32, last: u32) -> Vec<(u32, u32)> {
        let owners = &self.structural_owners;
        let stated = owners.row_layouts.range(first..=last);
        if owners.sheet_format.rows_hidden {
            let shown = stated.filter(|(_, layout)| !layout.hidden);
            let mut spans = Vec::<(u32, u32)>::new();
            for (&row, _) in shown {
                match spans.last_mut() {
                    Some(span) if span.1 + 1 == row => span.1 = row,
                    _ => spans.push((row, row)),
                }
            }
            return spans;
        }
        let hidden = stated.filter(|(_, layout)| layout.hidden);
        spans_between(hidden.map(|(row, _)| *row), first, last)
    }

    /// The columns from `first` to `last` that are not hidden, as the first and last of those that
    /// follow each other.
    pub fn shown_columns(&self, first: u32, last: u32) -> Vec<(u32, u32)> {
        let mut spans = Vec::<(u32, u32)>::new();
        for (start, end, layout) in
            column_spans(&self.structural_owners.column_layouts, first, last)
        {
            match spans.last_mut() {
                _ if layout.is_some_and(|layout| layout.hidden) => {}
                Some(span) if span.1 + 1 == start => span.1 = end,
                _ => spans.push((start, end)),
            }
        }
        spans
    }

    pub fn column_layout(&self, column: u32) -> ColumnLayout {
        let owners = &self.structural_owners;
        let stated = owners
            .column_layouts
            .iter()
            .find(|(range, _)| (range.col_first..=range.col_last).contains(&column))
            .map(|(_, layout)| *layout)
            .unwrap_or_default();
        ColumnLayout {
            width: stated.width.or(owners.sheet_format.column_width),
            ..stated
        }
    }

    /// The layouts that rows of a span have, each once.
    pub fn row_layouts_in(&self, first: u32, last: u32) -> Vec<RowLayout> {
        let mut layouts = Vec::new();
        let stated = self.structural_owners.row_layouts.range(first..=last);
        let mut plain = u64::from(last - first + 1);
        for (row, _) in stated {
            plain -= 1;
            let layout = self.row_layout(*row);
            if !layouts.contains(&layout) {
                layouts.push(layout);
            }
        }
        if plain > 0
            && let Some(row) =
                (first..=last).find(|row| !self.structural_owners.row_layouts.contains_key(row))
        {
            let layout = self.row_layout(row);
            if !layouts.contains(&layout) {
                layouts.push(layout);
            }
        }
        layouts
    }

    /// The layouts that columns of a span have, each once.
    pub fn column_layouts_in(&self, first: u32, last: u32) -> Vec<ColumnLayout> {
        let mut layouts = Vec::new();
        for (start, _, _) in column_spans(&self.structural_owners.column_layouts, first, last) {
            let layout = self.column_layout(start);
            if !layouts.contains(&layout) {
                layouts.push(layout);
            }
        }
        layouts
    }

    /// Changes the layout of each row of a span. A change of every row also changes what rows
    /// that state nothing take.
    pub fn change_row_layouts(
        &mut self,
        first: u32,
        last: u32,
        change: impl Fn(&mut RowLayout),
    ) -> OmResult<bool> {
        let format = self.structural_owners.sheet_format;
        let unstated = RowLayout {
            hidden: format.rows_hidden,
            ..RowLayout::default()
        };
        let mut changed = false;
        let rows = if first == 1 && last == ExcelLimits::MAX_ROW_INDEX {
            let mut layout = RowLayout {
                height: format.row_height,
                custom_height: format.custom_height,
                hidden: format.rows_hidden,
            };
            change(&mut layout);
            let new = SheetFormat {
                row_height: layout.height,
                custom_height: layout.custom_height,
                rows_hidden: layout.hidden,
                ..format
            };
            if new != format {
                self.structural_owners.sheet_format = new;
                self.layout_changes.sheet_format = true;
                self.dirty = true;
                changed = true;
            }
            self.structural_owners.row_layouts.keys().copied().collect()
        } else if u64::from(last - first) >= MAX_STORED_CELLS / 4 {
            return Err(OmError::unsupported(
                "changing the layout of this many rows is not supported",
            ));
        } else {
            (first..=last).collect::<Vec<_>>()
        };
        for row in rows {
            let old = self
                .structural_owners
                .row_layouts
                .get(&row)
                .copied()
                .unwrap_or(unstated);
            let mut new = old;
            change(&mut new);
            if new != old {
                self.structural_owners.row_layouts.insert(row, new);
                self.mark_row_changed(row);
                changed = true;
            }
        }
        Ok(changed)
    }

    /// Lets a reader fit rows to their cells again, except those whose height was chosen.
    pub fn refit_rows(&mut self, first: u32, last: u32) {
        let mut refitted = Vec::new();
        for (row, layout) in self.structural_owners.row_layouts.range_mut(first..=last) {
            if layout.height.is_some() && !layout.custom_height {
                layout.height = None;
                refitted.push(*row);
            }
        }
        for row in refitted {
            self.mark_row_changed(row);
        }
    }

    /// Changes the layout of each column of a span.
    pub fn change_column_layouts(
        &mut self,
        first: u32,
        last: u32,
        change: impl Fn(&mut ColumnLayout),
    ) -> bool {
        let spans = column_spans(&self.structural_owners.column_layouts, first, last)
            .into_iter()
            .filter_map(|(first, last, layout)| {
                let old = layout.unwrap_or_default();
                let mut new = old;
                change(&mut new);
                (new != old).then_some((first, last, Some(new)))
            })
            .collect::<Vec<_>>();
        if spans.is_empty() {
            return false;
        }
        set_column_spans(&mut self.structural_owners.column_layouts, &spans);
        self.mark_columns_changed();
        true
    }

    /// The merges that share a cell with the range.
    pub fn merges_in(&self, rect: Rect) -> Vec<Rect> {
        self.structural_owners
            .merged_ranges
            .iter()
            .copied()
            .filter(|merge| overlap(*merge, rect))
            .collect()
    }

    /// Refuses a merge that Excel refuses or that would take cells from an array, a table, or
    /// another merge.
    pub fn ensure_mergeable(&self, rect: Rect) -> OmResult<()> {
        let refuse = |detail: &str| Err(OmError::new(OmErrorCode::InvalidState, detail));
        if self
            .structural_owners
            .tables
            .iter()
            .any(|table| overlap(table.range, rect))
        {
            return refuse("cells of a table cannot be merged");
        }
        if self
            .merges_in(rect)
            .into_iter()
            .any(|merge| !encloses(rect, merge))
        {
            return refuse("the range cuts through a merged cell");
        }
        let arrays = self
            .formula_groups
            .values()
            .filter(|group| group.kind != FormulaGroupKind::Shared)
            .map(|group| group.range)
            .chain(self.spill_ranges.values().copied())
            .chain(
                self.dynamic_array_formulas
                    .iter()
                    .map(|key| Rect::single_cell(key.0, key.1)),
            );
        for range in arrays {
            if overlap(range, rect) {
                return refuse("cells of an array or a data table cannot be merged");
            }
        }
        if self
            .stored_cells(rect)
            .into_iter()
            .any(|(key, _)| self.lacks_shared_formula_text(key))
        {
            return refuse("the range has shared formula cells without their formula text");
        }
        Ok(())
    }

    /// Merges a range into one cell, which keeps the first value of the range. Merges inside the
    /// range give way to it.
    pub fn merge(&mut self, rect: Rect) -> OmResult<bool> {
        self.ensure_mergeable(rect)?;
        if cell_count(rect) == 1 || self.structural_owners.merged_ranges.contains(&rect) {
            return Ok(false);
        }
        let anchor = (rect.row_first, rect.col_first);
        let filled = self
            .stored_cells(rect)
            .into_iter()
            .filter(|(_, cell)| cell.formula.is_some() || !matches!(cell.value, CellValue::Blank))
            .map(|(key, _)| key)
            .collect::<Vec<_>>();
        let kept = filled.first().copied().unwrap_or(anchor);
        self.leave_shared_formulas(ReplacedCells::Keys(
            &filled
                .iter()
                .copied()
                .filter(|&key| key != anchor || kept != anchor)
                .collect(),
        ));
        if let Some(&first) = filled.first()
            && first != anchor
        {
            let anchor_style = Some(self.effective_style(anchor));
            let source = self.cells[&first].clone();
            self.cells.insert(
                anchor,
                CellData {
                    style_id: anchor_style,
                    ..source
                },
            );
            self.dirty_cells.insert(anchor);
        }
        for key in filled.into_iter().filter(|key| *key != anchor) {
            if let Some(cell) = self.cells.get_mut(&key) {
                cell.value = CellValue::Blank;
                cell.formula = None;
            }
            self.dirty_cells.insert(key);
        }
        self.structural_owners
            .merged_ranges
            .retain(|merge| !overlap(*merge, rect));
        self.structural_owners.merged_ranges.push(rect);
        self.layout_changes.merges = true;
        self.dirty = true;
        Ok(true)
    }

    /// Takes every merge that shares a cell with the range apart.
    pub fn unmerge(&mut self, rect: Rect) -> bool {
        let merges = &mut self.structural_owners.merged_ranges;
        let count = merges.len();
        merges.retain(|merge| !overlap(*merge, rect));
        let changed = merges.len() != count;
        self.layout_changes.merges |= changed;
        self.dirty |= changed;
        changed
    }

    /// Refuses a paste over a part of a merge, or one that would merge cells of a table. The merges
    /// of a range that is `leaving` are gone by then.
    pub fn ensure_merges_replaceable(
        &self,
        target: Rect,
        merges: &[Rect],
        leaving: Option<Rect>,
    ) -> OmResult<()> {
        let refuse = |detail: &str| Err(OmError::new(OmErrorCode::InvalidState, detail));
        if cell_count(target) > 1
            && self
                .merges_in(target)
                .into_iter()
                .filter(|merge| !leaving.is_some_and(|leaving| encloses(leaving, *merge)))
                .any(|merge| !encloses(target, merge))
        {
            return refuse("the destination cuts through a merged cell");
        }
        let tables = &self.structural_owners.tables;
        if merges
            .iter()
            .any(|merge| tables.iter().any(|table| overlap(table.range, *merge)))
        {
            return refuse("cells of a table cannot be merged");
        }
        Ok(())
    }

    /// Takes the merges of a range apart and puts others in it.
    pub fn replace_merges(&mut self, target: Rect, merges: &[Rect]) -> bool {
        let mut old = self.merges_in(target);
        old.sort_unstable_by_key(|merge| (merge.row_first, merge.col_first));
        let mut new = merges.to_vec();
        new.sort_unstable_by_key(|merge| (merge.row_first, merge.col_first));
        if old == new {
            return false;
        }
        self.unmerge(target);
        self.structural_owners.merged_ranges.extend(new);
        self.layout_changes.merges = true;
        self.dirty = true;
        true
    }

    /// Gives a row another style, or none.
    pub fn set_row_style(&mut self, row: u32, style: Option<StyleId>) -> bool {
        let styles = &mut self.structural_owners.row_styles;
        let old = match style {
            Some(style) => styles.insert(row, style),
            None => styles.remove(&row),
        };
        if old == style {
            return false;
        }
        self.mark_row_changed(row);
        true
    }

    pub fn set_row_layout(&mut self, row: u32, layout: RowLayout) -> bool {
        let old = self.structural_owners.row_layouts.insert(row, layout);
        if old.unwrap_or_default() == layout {
            return false;
        }
        self.mark_row_changed(row);
        true
    }

    /// Gives a column another style, or none, and another layout.
    pub fn set_column(
        &mut self,
        column: u32,
        style: Option<StyleId>,
        layout: Option<ColumnLayout>,
    ) -> bool {
        let owners = &mut self.structural_owners;
        let old_style = column_spans(&owners.column_styles, column, column)[0].2;
        let old_layout = column_spans(&owners.column_layouts, column, column)[0].2;
        if old_style == style && old_layout == layout {
            return false;
        }
        set_column_spans(&mut owners.column_styles, &[(column, column, style)]);
        set_column_spans(&mut owners.column_layouts, &[(column, column, layout)]);
        self.mark_columns_changed();
        true
    }

    /// The style and the layout that a column states.
    pub fn column(&self, column: u32) -> (Option<StyleId>, Option<ColumnLayout>) {
        let owners = &self.structural_owners;
        (
            column_spans(&owners.column_styles, column, column)[0].2,
            column_spans(&owners.column_layouts, column, column)[0].2,
        )
    }

    /// Refuses an insertion whose new cells would take more styles than one change may store.
    pub(crate) fn ensure_inserted_format_fits(&self, shift: StructuralShift) -> OmResult<()> {
        if !shift.insert || shift.first == 1 {
            return Ok(());
        }
        let source = self.format_source(shift);
        let styled = match shift.band {
            Some((first, last)) => u64::from(last - first + 1),
            None => self.stored_cells(source).len() as u64,
        };
        if styled * u64::from(shift.count) > MAX_STORED_CELLS {
            return Err(OmError::unsupported(
                "inserting this many cells next to formatted ones is not supported",
            ));
        }
        Ok(())
    }

    /// The row above or the column to the left of inserted cells, within the band they are in.
    fn format_source(&self, shift: StructuralShift) -> Rect {
        let index = shift.first - 1;
        match shift.axis {
            StructuralAxis::Rows => {
                let (col_first, col_last) =
                    shift.band.unwrap_or((1, ExcelLimits::MAX_COLUMN_INDEX));
                Rect {
                    row_first: index,
                    row_last: index,
                    col_first,
                    col_last,
                }
            }
            StructuralAxis::Columns => {
                let (row_first, row_last) = shift.band.unwrap_or((1, ExcelLimits::MAX_ROW_INDEX));
                Rect {
                    row_first,
                    row_last,
                    col_first: index,
                    col_last: index,
                }
            }
        }
    }

    /// Moves the styles and layouts of rows when many are deleted.
    pub(crate) fn delete_row_formats(&mut self, deleted: &DeletedRows) {
        let owners = &mut self.structural_owners;
        delete_row_keys(&mut owners.row_styles, deleted);
        delete_row_keys(&mut owners.row_layouts, deleted);
        self.layout_changes.rows = std::mem::take(&mut self.layout_changes.rows)
            .into_iter()
            .filter_map(|row| deleted.row(row))
            .collect();
    }

    /// Moves row and column styles, layouts, and pending changes with a shift, then gives inserted
    /// cells the format of the row above or the column to the left, as Excel does.
    pub(crate) fn shift_formats(&mut self, shift: StructuralShift) {
        if shift.is_whole() {
            let owners = &mut self.structural_owners;
            match shift.axis {
                StructuralAxis::Rows => {
                    shift_row_keys(&mut owners.row_styles, shift);
                    shift_row_keys(&mut owners.row_layouts, shift);
                    self.layout_changes.rows = std::mem::take(&mut self.layout_changes.rows)
                        .into_iter()
                        .filter_map(|row| shift.shift_index(row))
                        .collect();
                }
                StructuralAxis::Columns => {
                    shift_columns(&mut owners.column_styles, shift);
                    shift_columns(&mut owners.column_layouts, shift);
                }
            }
        }
        if !shift.insert || shift.first == 1 {
            return;
        }
        let first = shift.first;
        let last = first.saturating_add(shift.count - 1).min(shift.axis_max());
        if shift.is_whole() {
            match shift.axis {
                StructuralAxis::Rows => self.continue_row(first, last),
                StructuralAxis::Columns => self.continue_column(first, last),
            }
        }
        let source = self.format_source(shift);
        let sources = if shift.is_whole() {
            self.stored_cells(source)
                .into_iter()
                .map(|(key, cell)| (key, cell.style_id.unwrap_or(DEFAULT_STYLE)))
                .collect::<Vec<_>>()
        } else {
            (source.row_first..=source.row_last)
                .flat_map(|row| (source.col_first..=source.col_last).map(move |col| (row, col)))
                .map(|key| (key, self.effective_style(key)))
                .collect()
        };
        for ((row, col), style) in sources {
            for index in first..=last {
                let key = match shift.axis {
                    StructuralAxis::Rows => (index, col),
                    StructuralAxis::Columns => (row, index),
                };
                if self.effective_style(key) == style {
                    continue;
                }
                self.cells
                    .entry(key)
                    .or_insert(CellData {
                        value: CellValue::Blank,
                        formula: None,
                        style_id: None,
                    })
                    .style_id = Some(style);
                self.dirty_cells.insert(key);
            }
        }
    }

    /// Gives rows the style and the chosen height of the row above them.
    fn continue_row(&mut self, first: u32, last: u32) {
        let owners = &self.structural_owners;
        let style = owners.row_styles.get(&(first - 1)).copied();
        let layout = owners
            .row_layouts
            .get(&(first - 1))
            .filter(|layout| layout.custom_height)
            .map(|layout| RowLayout {
                hidden: false,
                ..*layout
            });
        if style.is_none() && layout.is_none() {
            return;
        }
        for row in first..=last {
            let owners = &mut self.structural_owners;
            owners.row_styles.extend(style.map(|style| (row, style)));
            owners
                .row_layouts
                .extend(layout.map(|layout| (row, layout)));
            self.mark_row_changed(row);
        }
    }

    /// Gives columns the style and the width of the column to their left.
    fn continue_column(&mut self, first: u32, last: u32) {
        let owners = &mut self.structural_owners;
        let style = column_spans(&owners.column_styles, first - 1, first - 1)[0].2;
        let layout = column_spans(&owners.column_layouts, first - 1, first - 1)[0]
            .2
            .map(|layout| ColumnLayout {
                hidden: false,
                ..layout
            });
        if column_spans(&owners.column_styles, first, last) == [(first, last, style)]
            && column_spans(&owners.column_layouts, first, last) == [(first, last, layout)]
        {
            return;
        }
        set_column_spans(&mut owners.column_styles, &[(first, last, style)]);
        set_column_spans(&mut owners.column_layouts, &[(first, last, layout)]);
        self.mark_columns_changed();
    }
}

fn delete_row_keys<T>(rows: &mut BTreeMap<u32, T>, deleted: &DeletedRows) {
    *rows = std::mem::take(rows)
        .into_iter()
        .filter_map(|(row, value)| Some((deleted.row(row)?, value)))
        .collect();
}

fn shift_row_keys<T>(rows: &mut BTreeMap<u32, T>, shift: StructuralShift) {
    *rows = std::mem::take(rows)
        .into_iter()
        .filter_map(|(row, value)| Some((shift.shift_index(row)?, value)))
        .collect();
}

fn shift_columns<T>(columns: &mut Vec<(Rect, T)>, shift: StructuralShift) {
    *columns = std::mem::take(columns)
        .into_iter()
        .filter_map(|(range, value)| Some((shift.shift_rect(range)?, value)))
        .collect();
}
