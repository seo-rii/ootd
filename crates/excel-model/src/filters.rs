//! Filters and sort orders of worksheets and tables.

use std::collections::{BTreeMap, BTreeSet};

use office_common::{
    DefinedNameMetadata, FormulaSource, NameScope, NameValidationMode, OmError, OmResult, Rect,
    ReferenceShift, SheetId, StructuralAxis, StructuralShift,
    r1c1::{format_a1_column_axis, format_a1_row_axis},
};

use crate::formats::spans_between;
use crate::{Table, WorkbookState, WorksheetData};

/// The name that Excel gives the range of a worksheet's filter.
const FILTER_NAME: &str = "_xlnm._FilterDatabase";

/// A filter over a range whose first row has the headers.
#[derive(Debug, Clone, PartialEq)]
pub struct AutoFilter {
    pub range: Rect,
    /// The columns that state something, counted from zero at the first column of the range.
    pub columns: BTreeMap<u32, FilterColumn>,
    /// The order that the filter's own buttons sorted the rows in. A table keeps its order itself.
    pub sort_state: Option<SortState>,
}

/// What a filter states for one column.
#[derive(Debug, Clone, PartialEq)]
pub struct FilterColumn {
    /// The rows that stay visible. A column without criteria hides none.
    pub criteria: Option<FilterCriteria>,
    /// Whether the header cell has its drop-down button.
    pub shows_button: bool,
    /// The element that the file has for this column. A change to the criteria drops it.
    pub source: Option<Vec<u8>>,
}

#[derive(Debug, Clone, PartialEq)]
pub enum FilterCriteria {
    /// The rows with one of these texts or dates, and the empty ones if `blank` is set.
    Values {
        blank: bool,
        values: Vec<String>,
        dates: Vec<DateGroup>,
    },
    /// The rows that meet one or two conditions.
    Custom {
        first: FilterCondition,
        /// The second condition, and whether a row has to meet both.
        second: Option<(FilterCondition, bool)>,
    },
    /// The rows with the largest or smallest numbers. `limit` is the last number that is shown.
    Top {
        largest: bool,
        percent: bool,
        count: f64,
        limit: Option<f64>,
    },
    /// The rows with a date in a named period, or a number above or below the average. The
    /// bounds are those of the last time that the filter was applied.
    Dynamic {
        kind: String,
        low: Option<f64>,
        high: Option<f64>,
    },
    /// The rows whose cell or font has the color of a differential format.
    Color { format: Option<u32>, is_font: bool },
    /// The rows with an icon of a conditional format, or without one.
    Icon { set: String, icon: Option<u32> },
    /// Criteria that this version does not read.
    Unknown,
}

/// A comparison of a cell with a text, which may have the wildcards `*` and `?`, or a number.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FilterCondition {
    pub operator: FilterOperator,
    pub operand: String,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FilterOperator {
    Equal,
    NotEqual,
    Less,
    LessOrEqual,
    Greater,
    GreaterOrEqual,
}

/// A year, or a part of it down to a second: the fields after the first missing one do not count.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DateGroup {
    pub year: u32,
    pub month: Option<u32>,
    pub day: Option<u32>,
    pub hour: Option<u32>,
    pub minute: Option<u32>,
    pub second: Option<u32>,
}

/// The order in which the rows of a range were last sorted.
#[derive(Debug, Clone, PartialEq)]
pub struct SortState {
    pub range: Rect,
    pub conditions: Vec<SortCondition>,
    pub case_sensitive: bool,
    /// Whether columns are sorted instead of rows.
    pub sorts_columns: bool,
    /// Whether Chinese text is sorted by its strokes.
    pub by_stroke: bool,
}

/// One key of a sort order, the most significant one first.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SortCondition {
    pub range: Rect,
    pub descending: bool,
    pub by: SortBy,
    /// The values of a custom order, separated by commas.
    pub custom_list: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum SortBy {
    Value,
    CellColor(Option<u32>),
    FontColor(Option<u32>),
    Icon { set: String, icon: Option<u32> },
}

/// What a `Sort` object sorts: the cells it is told to, those of the worksheet's filter, or those
/// of the table with an id.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub enum SortPlace {
    Worksheet,
    Filter,
    Table(u32),
}

/// A sort order that is put together step by step. Files have only what was applied.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct SortDraft {
    pub range: Option<Rect>,
    pub keys: Vec<SortKey>,
    pub header: SortHeader,
    pub case_sensitive: bool,
    pub sorts_columns: bool,
    pub by_stroke: bool,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SortKey {
    pub condition: SortCondition,
    /// Whether text that reads as a number is sorted as that number.
    pub text_as_numbers: bool,
}

/// Whether the first row, or column, of what is sorted has headers.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum SortHeader {
    /// It depends on what the cells hold.
    Guess,
    Yes,
    #[default]
    No,
}

impl FilterColumn {
    pub fn new(criteria: Option<FilterCriteria>, shows_button: bool) -> Self {
        Self {
            criteria,
            shows_button,
            source: None,
        }
    }
}

impl SortKey {
    pub fn new(range: Rect, descending: bool) -> Self {
        Self {
            condition: SortCondition {
                range,
                descending,
                by: SortBy::Value,
                custom_list: None,
            },
            text_as_numbers: false,
        }
    }
}

impl SortDraft {
    /// The draft that an applied order leaves. A file's range starts below the headers.
    pub fn of(state: &SortState) -> Self {
        Self {
            range: Some(state.range),
            keys: state
                .conditions
                .iter()
                .map(|condition| SortKey {
                    condition: condition.clone(),
                    text_as_numbers: false,
                })
                .collect(),
            header: SortHeader::No,
            case_sensitive: state.case_sensitive,
            sorts_columns: state.sorts_columns,
            by_stroke: state.by_stroke,
        }
    }

    fn shift(&mut self, shift: StructuralShift) {
        self.range = self.range.and_then(|range| shift.shift_rect(range));
        self.keys
            .retain_mut(|key| match shift.shift_rect(key.condition.range) {
                Some(range) => {
                    key.condition.range = range;
                    true
                }
                None => false,
            });
    }
}

impl AutoFilter {
    pub fn new(range: Rect) -> Self {
        Self {
            range,
            columns: BTreeMap::new(),
            sort_state: None,
        }
    }

    /// The filter after a shift, or `None` when its headers or all its columns are gone.
    fn shifted(&self, shift: StructuralShift) -> Option<Self> {
        let headers = Rect {
            row_last: self.range.row_first,
            ..self.range
        };
        shift.shift_rect(headers)?;
        let range = shift.shift_rect(self.range)?;
        let columns = self
            .columns
            .iter()
            .filter_map(|(column, filter)| {
                let col = self.range.col_first + column;
                let moved = shift.shift_rect(Rect {
                    col_first: col,
                    col_last: col,
                    ..self.range
                })?;
                Some((
                    moved.col_first.checked_sub(range.col_first)?,
                    filter.clone(),
                ))
            })
            .collect();
        Some(Self {
            range,
            columns,
            sort_state: self
                .sort_state
                .as_ref()
                .and_then(|sort| sort.shifted(shift)),
        })
    }

    /// Whether the filter can hide rows.
    pub fn is_active(&self) -> bool {
        self.columns
            .values()
            .any(|column| column.criteria.is_some())
    }

    /// Gives the columns the places that `index` finds for them. One without a place is dropped.
    pub(crate) fn move_columns(&mut self, index: impl Fn(u32) -> Option<u32>) {
        self.columns = std::mem::take(&mut self.columns)
            .into_iter()
            .filter_map(|(column, filter)| index(column).map(|column| (column, filter)))
            .collect();
    }
}

impl SortState {
    /// The state after rows or columns were inserted or deleted, or `None` when nothing of it is
    /// left.
    pub(crate) fn shifted(&self, shift: StructuralShift) -> Option<Self> {
        let conditions = self
            .conditions
            .iter()
            .filter_map(|condition| {
                Some(SortCondition {
                    range: shift.shift_rect(condition.range)?,
                    ..condition.clone()
                })
            })
            .collect::<Vec<_>>();
        if conditions.is_empty() && !self.conditions.is_empty() {
            return None;
        }
        Some(Self {
            range: shift.shift_rect(self.range)?,
            conditions,
            ..self.clone()
        })
    }
}

impl WorksheetData {
    pub fn auto_filter(&self) -> Option<&AutoFilter> {
        self.structural_owners.auto_filter.as_ref()
    }

    /// Replaces the worksheet's own filter. The rows stay as they are.
    pub fn set_auto_filter(&mut self, filter: Option<AutoFilter>) {
        let owners = &mut self.structural_owners;
        if filter.is_none() {
            owners.sort_drafts.remove(&SortPlace::Filter);
        }
        owners.filter_mode = filter.as_ref().is_some_and(AutoFilter::is_active);
        owners.auto_filter = filter;
        self.layout_changes.filter = true;
        self.dirty = true;
    }

    /// Records the order in which cells of the worksheet were last sorted.
    pub fn set_sort_state(&mut self, sort: Option<SortState>) {
        self.structural_owners.sort_state = sort;
        self.layout_changes.sort = true;
        self.dirty = true;
    }

    /// The data rows of a filter's range that can be hidden: those down to the last cell.
    pub fn filterable_rows(&self, range: Rect) -> Option<(u32, u32)> {
        let last_cell = self.cells.last_key_value().map_or(0, |((row, _), _)| *row);
        let rows = (range.row_first + 1, range.row_last.min(last_cell));
        (rows.0 <= rows.1).then_some(rows)
    }

    /// Hides the data rows of a filter's range, except those that it shows.
    pub fn hide_filtered_rows(&mut self, range: Rect, shown: &BTreeSet<u32>) -> OmResult<bool> {
        let mut changed = self.show_chosen_rows(range.row_first + 1, range.row_last, |row| {
            shown.contains(&row)
        })?;
        let Some((first, last)) = self.filterable_rows(range) else {
            return Ok(changed);
        };
        for row in (first..=last).filter(|row| !shown.contains(row)) {
            changed |= self.change_row_layouts(row, row, |layout| layout.hidden = true)?;
        }
        Ok(changed)
    }

    /// Shows all data rows of a filter's range.
    pub fn show_filtered_rows(&mut self, range: Rect) -> OmResult<bool> {
        self.show_rows(range.row_first + 1, range.row_last)
    }

    /// The data of the filters that can hide rows, the worksheet's own and those of its tables.
    fn filtered_data(&self) -> Vec<Rect> {
        let owners = &self.structural_owners;
        let own = owners
            .auto_filter
            .iter()
            .filter(|filter| filter.is_active());
        let own = own.map(|filter| Rect {
            row_first: filter.range.row_first + 1,
            ..filter.range
        });
        let tables = owners.tables.iter().filter(|table| table.is_filtered());
        own.chain(tables.filter_map(Table::data_range))
            .filter(|data| data.row_first <= data.row_last)
            .collect()
    }

    /// The hidden rows of some data, in order.
    fn hidden_rows_of(&self, data: &[Rect]) -> BTreeSet<u32> {
        let layouts = &self.structural_owners.row_layouts;
        data.iter()
            .flat_map(|data| layouts.range(data.row_first..=data.row_last))
            .filter(|(_, layout)| layout.hidden)
            .map(|(row, _)| *row)
            .collect()
    }

    /// The rows from `first` to `last` that no filter hides, as the first and last of those that
    /// follow each other. A row that was hidden by hand is one of them, unless it is in the data of
    /// a filter that hides rows, where nothing tells the two apart.
    pub fn rows_that_filters_show(&self, first: u32, last: u32) -> Vec<(u32, u32)> {
        let hidden = self.hidden_rows_of(&self.filtered_data());
        spans_between(hidden.range(first..=last).copied(), first, last)
    }

    /// The rows from `first` to `last` that a filter hides.
    pub fn rows_that_filters_hide(&self, first: u32, last: u32) -> BTreeSet<u32> {
        let hidden = self.hidden_rows_of(&self.filtered_data());
        hidden.range(first..=last).copied().collect()
    }

    /// The rows that filters hide and that move with a shift of the cells of some columns.
    pub(crate) fn hidden_rows_that_move(&self, shift: &impl ReferenceShift) -> BTreeSet<u32> {
        let Some((first, last)) = shift.band() else {
            return BTreeSet::new();
        };
        if shift.axis() == StructuralAxis::Columns {
            return BTreeSet::new();
        }
        let mut data = self.filtered_data();
        data.retain(|data| first <= data.col_first && data.col_last <= last);
        self.hidden_rows_of(&data)
    }

    /// Hides the rows where a shift of the cells of some columns put data that a filter hides, in
    /// place of those where it was. The other cells of these rows stay where they are.
    pub(crate) fn move_hidden_rows(
        &mut self,
        old: &BTreeSet<u32>,
        shift: &impl ReferenceShift,
    ) -> OmResult<()> {
        let column = shift.band().map_or(1, |(first, _)| first);
        let data = self.filtered_data();
        let is_filtered = |row: &u32| {
            data.iter()
                .any(|data| (data.row_first..=data.row_last).contains(row))
        };
        let new = old
            .iter()
            .filter_map(|row| shift.cell((*row, column)))
            .map(|(row, _)| row)
            .filter(is_filtered)
            .collect::<BTreeSet<_>>();
        for row in old.difference(&new) {
            self.change_row_layouts(*row, *row, |layout| layout.hidden = false)?;
        }
        for row in new.difference(old) {
            self.change_row_layouts(*row, *row, |layout| layout.hidden = true)?;
        }
        Ok(())
    }

    /// Shows the hidden rows from `first` to `last`.
    pub(crate) fn show_rows(&mut self, first: u32, last: u32) -> OmResult<bool> {
        self.show_chosen_rows(first, last, |_| true)
    }

    fn show_chosen_rows(
        &mut self,
        first: u32,
        last: u32,
        is_chosen: impl Fn(u32) -> bool,
    ) -> OmResult<bool> {
        if first > last {
            return Ok(false);
        }
        let hidden = self
            .structural_owners
            .row_layouts
            .range(first..=last)
            .filter(|(row, layout)| layout.hidden && is_chosen(**row))
            .map(|(row, _)| *row)
            .collect::<Vec<_>>();
        for row in &hidden {
            self.change_row_layouts(*row, *row, |layout| layout.hidden = false)?;
        }
        Ok(!hidden.is_empty())
    }

    /// Moves the worksheet's filter and its sort orders with a shift. A filter goes with its
    /// headers. The result is the first and last of the rows that it hid until then.
    pub(crate) fn shift_filters(&mut self, shift: StructuralShift) -> Option<(u32, u32)> {
        let owners = &mut self.structural_owners;
        owners.sort_state = owners
            .sort_state
            .take()
            .and_then(|sort| sort.shifted(shift));
        for draft in owners.sort_drafts.values_mut() {
            draft.shift(shift);
        }
        let old = owners.auto_filter.take()?;
        let new = old.shifted(shift);
        let is_active = new.as_ref().is_some_and(AutoFilter::is_active);
        // The XML of a filter that keeps its columns moves with the cells.
        let is_rewritten = new
            .as_ref()
            .is_none_or(|new| !new.columns.keys().eq(old.columns.keys()));
        let has_headers = new.is_some();
        owners.auto_filter = new;
        if is_rewritten {
            owners.filter_mode &= is_active;
            self.layout_changes.filter = true;
        }
        if !old.is_active() || is_active {
            return None;
        }
        let rows = match shift.axis {
            StructuralAxis::Rows => shift.shift_rect(old.range)?,
            StructuralAxis::Columns => old.range,
        };
        Some((rows.row_first + u32::from(has_headers), rows.row_last))
    }
}

impl WorkbookState {
    /// Gives the range of a worksheet's filter the hidden name that Excel gives it. The name stays
    /// when the filter goes.
    pub fn name_filter_range(&mut self, sheet_id: SheetId) -> OmResult<()> {
        let Some(range) = self
            .worksheet_data_for_sheet(sheet_id)?
            .auto_filter()
            .map(|filter| filter.range)
        else {
            return Ok(());
        };
        let sheet = self
            .worksheets()
            .iter()
            .find(|sheet| sheet.id == sheet_id)
            .ok_or_else(|| OmError::invalid_state("the worksheet of a filter is missing"))?;
        let cell = |row: u32, col: u32| {
            [
                format_a1_column_axis(i64::from(col), true),
                format_a1_row_axis(i64::from(row), true),
            ]
            .map(Option::unwrap_or_default)
            .concat()
        };
        let refers_to = FormulaSource {
            text: format!(
                "'{}'!{}:{}",
                sheet.name.replace('\'', "''"),
                cell(range.row_first, range.col_first),
                cell(range.row_last, range.col_last)
            ),
            is_r1c1: false,
        };
        let scope = NameScope::Worksheet(sheet_id);
        let old = self
            .defined_names
            .lookup_in_scope(scope, FILTER_NAME)
            .map(|name| name.id);
        match old {
            Some(id) => {
                self.defined_names.set_refers_to_by_id(id, refers_to)?;
            }
            None => {
                let metadata = DefinedNameMetadata {
                    hidden: true,
                    ..DefinedNameMetadata::default()
                };
                self.defined_names.add_with_metadata(
                    scope,
                    FILTER_NAME,
                    refers_to,
                    metadata,
                    NameValidationMode::PreserveLoadedInvalid,
                )?;
            }
        }
        Ok(())
    }
}
