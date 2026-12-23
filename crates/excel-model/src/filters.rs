//! Filters and sort orders of worksheets and tables.

use std::collections::BTreeMap;

use office_common::{Rect, StructuralShift};

/// A filter over a range whose first row has the headers.
#[derive(Debug, Clone, PartialEq)]
pub struct AutoFilter {
    pub range: Rect,
    /// The columns that state something, counted from zero at the first column of the range.
    pub columns: BTreeMap<u32, FilterColumn>,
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

impl AutoFilter {
    pub fn new(range: Rect) -> Self {
        Self {
            range,
            columns: BTreeMap::new(),
        }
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
