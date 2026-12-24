//! Pivot tables and the caches that they show, as their parts state them.

use office_common::{CellError, Rect, SheetId};

/// The place of the values among the fields of an axis when a pivot table has several of them.
pub const PIVOT_VALUES_FIELD: i64 = -2;

/// A value that a pivot cache holds.
#[derive(Debug, Clone, PartialEq)]
pub enum PivotValue {
    Missing,
    Number(f64),
    /// A date or a time, as a serial number of the workbook's date system.
    Date(f64),
    Text(String),
    Bool(bool),
    Error(CellError),
}

/// Where the data of a pivot cache comes from.
#[derive(Debug, Clone, PartialEq)]
pub enum PivotSource {
    /// Cells of a worksheet, by the name of the sheet and the reference as the part has them.
    Cells {
        sheet: String,
        reference: String,
    },
    /// A table or a defined name, with the sheet that the name belongs to, if to one.
    Name {
        name: String,
        sheet: Option<String>,
    },
    /// Cells of another workbook.
    OtherWorkbook,
    /// A connection to a database, the data model, or an OLAP cube.
    External,
    /// Several ranges in one.
    Consolidation,
    Scenario,
    Unknown,
}

/// The step from one group to the next.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub enum PivotGroupUnit {
    Number,
    Seconds,
    Minutes,
    Hours,
    Days,
    Months,
    Quarters,
    Years,
}

/// How the items of a field are put into groups.
#[derive(Debug, Clone, PartialEq)]
pub enum PivotGrouping {
    /// By steps from a start to an end, which can follow the data.
    Steps {
        unit: PivotGroupUnit,
        automatic_start: bool,
        automatic_end: bool,
        start: f64,
        end: f64,
        interval: f64,
        /// Whether the ends are dates.
        is_date: bool,
    },
    /// By hand: the group of each item of the field below.
    ByHand(Vec<usize>),
}

/// The groups that a field shows in place of its own items, or of those of another field.
#[derive(Debug, Clone, PartialEq)]
pub struct PivotFieldGroup {
    /// The field with the groups of these groups.
    pub parent: Option<usize>,
    /// The field whose items are grouped.
    pub base: Option<usize>,
    pub grouping: Option<PivotGrouping>,
    pub items: Vec<PivotValue>,
}

/// One column of the source, a calculated field, or a field with groups.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct PivotCacheField {
    pub name: String,
    pub caption: Option<String>,
    pub number_format_id: Option<u32>,
    /// The different values, where the records name them by number or an axis shows them.
    pub shared_items: Vec<PivotValue>,
    /// Whether the records have a value for this field.
    pub is_in_records: bool,
    /// The formula of a calculated field.
    pub formula: Option<String>,
    pub group: Option<PivotFieldGroup>,
}

/// What a record holds for a field.
#[derive(Debug, Clone, PartialEq)]
pub enum PivotRecordValue {
    /// The number of a shared item.
    Shared(usize),
    Own(PivotValue),
}

/// A pivot cache: a copy of the source data.
#[derive(Debug, Clone, PartialEq)]
pub struct PivotCache {
    pub part_uri: String,
    /// The part with the records, if the workbook keeps them.
    pub records_part_uri: Option<String>,
    /// The number that the workbook has for it.
    pub cache_id: Option<u32>,
    pub source: PivotSource,
    pub fields: Vec<PivotCacheField>,
    /// The records, each with the values of the fields that are in records.
    pub records: Option<Vec<Vec<PivotRecordValue>>>,
    pub refreshed_by: Option<String>,
    /// When it was refreshed, as a serial number.
    pub refreshed_date: Option<f64>,
    pub refresh_on_load: bool,
    pub enable_refresh: bool,
    pub save_data: bool,
    pub record_count: Option<u32>,
    /// How many items stay that the source no longer has: `None` leaves that to Excel.
    pub missing_items_limit: Option<u32>,
    pub has_calculated_items: bool,
}

/// How the values of several records become one.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Default)]
pub enum PivotFunction {
    #[default]
    Sum,
    /// Everything that is not blank.
    Count,
    Average,
    Max,
    Min,
    Product,
    CountNumbers,
    StdDev,
    StdDevP,
    Var,
    VarP,
}

/// What an item of a pivot field stands for.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PivotItemKind {
    /// A shared item or a group of the cache field, by its number.
    Data(usize),
    /// The subtotal with the function of the values.
    DefaultSubtotal,
    Subtotal(PivotFunction),
    /// A grand total, a blank line, or an item that names nothing.
    Other,
}

#[derive(Debug, Clone, PartialEq)]
pub struct PivotItem {
    pub kind: PivotItemKind,
    pub is_hidden: bool,
    /// Whether the fields inside it are shown.
    pub is_expanded: bool,
    /// Whether the source no longer has it.
    pub is_missing: bool,
    pub is_calculated: bool,
    /// The name that it has here, if it has another one than in the cache.
    pub caption: Option<String>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum PivotSort {
    #[default]
    Manual,
    Ascending,
    Descending,
}

/// The axis that a field is on.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PivotAxis {
    Row,
    Column,
    Page,
    Values,
}

#[derive(Debug, Clone, PartialEq)]
pub struct PivotField {
    pub name: Option<String>,
    pub axis: Option<PivotAxis>,
    pub is_data_field: bool,
    pub items: Vec<PivotItem>,
    pub sort: PivotSort,
    /// The number of the data field whose values are the order of the items.
    pub sort_by: Option<usize>,
    /// The fields and the places of their items that the values of `sort_by` are taken at. Those
    /// of the grand totals are where there are none.
    pub sort_at: Vec<(i64, usize)>,
    pub subtotals: Vec<PivotSubtotal>,
    pub subtotal_caption: Option<String>,
    pub is_compact: bool,
    pub is_outline: bool,
    pub subtotal_on_top: bool,
    pub show_all: bool,
    pub insert_blank_row: bool,
    pub insert_page_break: bool,
    pub multiple_items_selected: bool,
    pub includes_new_items: bool,
    pub hides_new_items: bool,
    pub number_format_id: Option<u32>,
    /// Whether every row has the item, and not only the first one of it.
    pub repeats_items: bool,
    /// Which items are shown by their values, as Excel 2003 has it.
    pub automatic_show: Option<PivotTop>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PivotSubtotal {
    /// The functions of the values.
    Default,
    Function(PivotFunction),
}

#[derive(Debug, Clone, PartialEq)]
pub struct PivotPageField {
    pub field: usize,
    /// The item that is shown, by its place among those of the field, or all.
    pub item: Option<usize>,
    pub name: Option<String>,
    pub caption: Option<String>,
}

/// What the values are compared with before they are shown.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Default)]
pub enum PivotShowAs {
    #[default]
    Normal,
    Difference,
    Percent,
    PercentDifference,
    RunningTotal,
    PercentOfRow,
    PercentOfColumn,
    PercentOfTotal,
    Index,
    PercentOfParentRow,
    PercentOfParentColumn,
    PercentOfParent,
    PercentOfRunningTotal,
    RankAscending,
    RankDescending,
}

/// The item that values are compared with.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum PivotBaseItem {
    #[default]
    None,
    Item(usize),
    Previous,
    Next,
}

#[derive(Debug, Clone, PartialEq)]
pub struct PivotDataField {
    pub field: usize,
    pub name: Option<String>,
    pub function: PivotFunction,
    pub show_as: PivotShowAs,
    pub base_field: Option<usize>,
    pub base_item: PivotBaseItem,
    pub number_format_id: Option<u32>,
}

/// What a row or column of a pivot table stands for.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub enum PivotLineKind {
    Data,
    /// The subtotals of an item.
    DefaultSubtotal,
    Subtotal(PivotFunction),
    Grand,
    Blank,
}

/// One row or column of a pivot table.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PivotLine {
    pub kind: PivotLineKind,
    /// The number of the data field that it shows where the values are on this axis.
    pub data_field: usize,
    /// The items from the outermost field on, by their places among those of their fields. For
    /// the values among the fields it is the number of the data field.
    pub items: Vec<usize>,
}

/// The items of a field with the highest or lowest values.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct PivotTop {
    pub kind: PivotTopKind,
    pub amount: f64,
    pub is_highest: bool,
    pub data_field: usize,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PivotTopKind {
    /// So many items.
    Items,
    /// As many as are needed for a share of the total.
    Percent,
    /// As many as are needed for a total.
    Sum,
}

/// A filter by labels, dates, or values. The items that it hides are not marked as hidden.
#[derive(Debug, Clone, PartialEq)]
pub struct PivotFilter {
    pub field: usize,
    /// The kind as the file names it.
    pub kind: String,
    pub data_field: Option<usize>,
    pub top: Option<PivotTop>,
    /// The operators and values of its conditions, by the names of the file.
    pub conditions: Vec<(String, String)>,
    /// What labels are compared with.
    pub texts: [Option<String>; 2],
}

/// Where a pivot table is.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PivotLocation {
    /// The cells without those of the page fields.
    pub range: Rect,
    pub first_header_row: u32,
    pub first_data_row: u32,
    pub first_data_column: u32,
    pub page_rows: u32,
    pub page_columns: u32,
}

#[derive(Debug, Clone, PartialEq)]
pub struct PivotTable {
    pub part_uri: String,
    pub sheet_id: SheetId,
    pub name: String,
    pub cache_id: Option<u32>,
    /// The part of the cache that it shows.
    pub cache_part_uri: Option<String>,
    pub location: PivotLocation,
    pub options: PivotOptions,
    pub fields: Vec<PivotField>,
    /// The fields on the axes from the outermost on, `PIVOT_VALUES_FIELD` for the values.
    pub row_fields: Vec<i64>,
    pub column_fields: Vec<i64>,
    pub page_fields: Vec<PivotPageField>,
    pub data_fields: Vec<PivotDataField>,
    pub row_lines: Vec<PivotLine>,
    pub column_lines: Vec<PivotLine>,
    pub filters: Vec<PivotFilter>,
    pub style: Option<String>,
}

#[derive(Debug, Clone, PartialEq)]
pub struct PivotOptions {
    pub data_on_rows: bool,
    pub data_caption: Option<String>,
    pub row_header_caption: Option<String>,
    pub column_header_caption: Option<String>,
    pub grand_total_caption: Option<String>,
    /// What is shown for errors, if that is to be something else.
    pub error_caption: Option<String>,
    /// What is shown where no record is.
    pub missing_caption: Option<String>,
    pub show_error: bool,
    pub show_missing: bool,
    pub show_headers: bool,
    /// Whether the last row has the totals of all others.
    pub has_total_row: bool,
    /// Whether the last column has the totals of all others.
    pub has_total_column: bool,
    pub merge_items: bool,
    pub page_over_then_down: bool,
    pub page_wrap: u32,
    pub subtotal_hidden_items: bool,
    pub show_empty_rows: bool,
    pub show_empty_columns: bool,
    pub compact: bool,
    pub outline: bool,
    pub compact_data: bool,
    pub outline_data: bool,
    /// The layout with places to drop fields, as Excel 2003 has it.
    pub grid_drop_zones: bool,
    /// Whether the row with the caption of several data fields side by side is left out.
    pub hides_values_row: bool,
    pub preserve_formatting: bool,
    pub adjusts_columns: bool,
    pub indent: u32,
    pub multiple_field_filters: bool,
    pub custom_list_sort: bool,
    pub field_list_ascending: bool,
    pub enable_drill: bool,
    pub created_version: u32,
    pub updated_version: u32,
}

impl PivotTable {
    /// The cell with the name of a page field. Its item is in the next column.
    pub fn page_cell(&self, place: usize) -> Option<(u32, u32)> {
        let place = u32::try_from(place).ok()?;
        let (wrap, over) = (self.options.page_wrap, self.options.page_over_then_down);
        let (row, column) = match (wrap, over) {
            (0, false) => (place, 0),
            (0, true) => (0, place),
            (wrap, false) => (place % wrap, place / wrap),
            (wrap, true) => (place / wrap, place % wrap),
        };
        let pages = self.page_range()?;
        // Each page field has its name and its item, and there is a column between two.
        let cell = (pages.row_first + row, pages.col_first + column * 3);
        (cell.0 <= pages.row_last && cell.1 < pages.col_last).then_some(cell)
    }

    /// The cells of the page fields, if there are any.
    pub fn page_range(&self) -> Option<Rect> {
        let place = &self.location;
        if self.page_fields.is_empty() || place.page_rows == 0 {
            return None;
        }
        let row_last = place.range.row_first.checked_sub(2)?;
        let row_first = place.range.row_first.checked_sub(place.page_rows + 1)?;
        if row_first == 0 {
            return None;
        }
        // Each page field has its name and its item, and there is a column between two.
        let width = place.page_columns.max(1) * 3 - 1;
        Some(Rect {
            row_first,
            col_first: place.range.col_first,
            row_last,
            col_last: place.range.col_first + width - 1,
        })
    }
}
