//! Pivot tables and the caches that they show, as their parts state them.

use office_common::{CellError, Rect, SheetId};
use std::collections::BTreeSet;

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

/// Where values end as caches and groups have it: with the last one, or with the day after it if
/// that is a whole day.
pub fn end_of_values(last: f64, is_date: bool) -> f64 {
    if is_date && last.fract() == 0.0 {
        last + 1.0
    } else {
        last
    }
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
    /// The numbers of the shared items that no record has any more.
    pub unused_items: BTreeSet<usize>,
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

/// The rows and columns that Excel keeps free for a pivot table without fields.
pub const EMPTY_PIVOT_ROWS: u32 = 18;
pub const EMPTY_PIVOT_COLUMNS: u32 = 3;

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
    /// The number that Excel has for its version of pivot caches.
    pub created_version: u32,
    pub has_calculated_items: bool,
}

/// How the values of several records become one.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Default)]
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

impl PivotItem {
    /// An item that is shown with the fields inside it.
    pub fn new(kind: PivotItemKind) -> Self {
        Self {
            kind,
            is_hidden: false,
            is_expanded: true,
            is_missing: false,
            is_calculated: false,
            caption: None,
        }
    }
}

impl From<PivotSubtotal> for PivotItemKind {
    fn from(subtotal: PivotSubtotal) -> Self {
        match subtotal {
            PivotSubtotal::Default => Self::DefaultSubtotal,
            PivotSubtotal::Function(function) => Self::Subtotal(function),
        }
    }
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

impl Default for PivotField {
    /// A field that is on no axis.
    fn default() -> Self {
        Self {
            name: None,
            axis: None,
            is_data_field: false,
            items: Vec::new(),
            sort: PivotSort::Manual,
            sort_by: None,
            sort_at: Vec::new(),
            subtotals: vec![PivotSubtotal::Default],
            subtotal_caption: None,
            is_compact: true,
            is_outline: true,
            subtotal_on_top: true,
            show_all: false,
            insert_blank_row: false,
            insert_page_break: false,
            multiple_items_selected: false,
            includes_new_items: false,
            hides_new_items: false,
            number_format_id: None,
            repeats_items: false,
            automatic_show: None,
        }
    }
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
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub enum PivotLineKind {
    Data,
    /// The subtotals of an item.
    DefaultSubtotal,
    Subtotal(PivotFunction),
    Grand,
    Blank,
}

/// One row or column of a pivot table.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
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
    /// The number that no other filter of the pivot table has.
    pub id: u32,
    pub field: usize,
    pub name: Option<String>,
    pub description: Option<String>,
    /// The kind as the file names it.
    pub kind: String,
    pub data_field: Option<usize>,
    pub top: Option<PivotTop>,
    /// The operators and values of its conditions, by the names of the file.
    pub conditions: Vec<(String, String)>,
    /// What labels are compared with.
    pub texts: [Option<String>; 2],
    /// Whether a date with a time counts as its day.
    pub has_whole_days: bool,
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
    pub style: PivotStyle,
    /// The names in the source of the fields that slicers filter. The items that they hide count
    /// even where the field is on no axis.
    pub slicers: Vec<String>,
    /// The names in the source of the fields that timelines filter.
    pub timelines: Vec<String>,
}

/// An item of a slicer for pivot tables.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SlicerItem {
    /// The number of the item among those that the cache of the pivot tables shares.
    pub number: usize,
    pub is_selected: bool,
    /// Whether the other filters of the pivot tables leave records of the item.
    pub has_data: bool,
}

/// How a slicer shows items without data.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SlicerCrossFilter {
    /// Like the others.
    None,
    /// After those with data.
    DataAtTop,
    /// In their places, but they look different.
    InPlace,
    /// Not at all.
    Hidden,
}

/// What a slicer for pivot tables shows.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SlicerItems {
    pub is_descending: bool,
    pub sorts_by_lists: bool,
    /// Whether items are shown that the source does not have any more.
    pub shows_missing: bool,
    pub cross_filter: SlicerCrossFilter,
    /// The items in the order that the slicer has them in.
    pub items: Vec<SlicerItem>,
}

/// What a slicer cache is for.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum SlicerCacheKind {
    /// Pivot tables with data of the workbook or a relational source.
    Items(SlicerItems),
    /// Data of a multidimensional server.
    Server,
    /// A table.
    Table,
    /// A timeline, which is for dates.
    Timeline,
}

/// The state of slicers or timelines, without their boxes on worksheets.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SlicerCache {
    pub part_uri: String,
    pub name: String,
    /// The name of the field in the source of the pivot tables.
    pub source_name: String,
    /// The worksheets and names of the pivot tables that it filters.
    pub tables: Vec<(SheetId, String)>,
    pub kind: SlicerCacheKind,
}

impl SlicerCache {
    /// Whether it filters a pivot table.
    pub fn is_for(&self, sheet_id: SheetId, name: &str) -> bool {
        let name = name.to_lowercase();
        let mut tables = self.tables.iter();
        tables.any(|(sheet, own)| *sheet == sheet_id && own.to_lowercase() == name)
    }
}

/// Where the labels of the row fields are.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PivotReportForm {
    /// In one column, each item above those of the fields inside it.
    Compact,
    /// In a column for each field, each item above those of the fields inside it.
    Outline,
    /// In a column for each field, side by side.
    Tabular,
}

/// The style of a pivot table and the parts of it that are shown.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PivotStyle {
    pub name: Option<String>,
    pub shows_row_headers: bool,
    pub shows_column_headers: bool,
    pub shows_row_stripes: bool,
    pub shows_column_stripes: bool,
    pub shows_last_column: bool,
}

impl Default for PivotStyle {
    /// What Excel gives a new pivot table.
    fn default() -> Self {
        Self {
            name: Some("PivotStyleLight16".to_string()),
            shows_row_headers: true,
            shows_column_headers: true,
            shows_row_stripes: false,
            shows_column_stripes: false,
            shows_last_column: true,
        }
    }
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

/// The cells of a pivot table with those of its page fields, which are above it with an empty row
/// between. `rows` and `columns` say how many page fields there are.
pub fn range_with_page_fields(range: Rect, rows: u32, columns: u32) -> Rect {
    if rows == 0 {
        return range;
    }
    // Each page field has its name and its item, and there is a column between two.
    let width = columns.max(1).saturating_mul(3) - 1;
    Rect {
        row_first: range
            .row_first
            .saturating_sub(rows.saturating_add(1))
            .max(1),
        col_last: range
            .col_last
            .max(range.col_first.saturating_add(width - 1)),
        ..range
    }
}

impl PivotTable {
    /// Whether it has no field that its rows, columns, or cells could show.
    pub fn is_empty(&self) -> bool {
        self.row_fields.is_empty() && self.column_fields.is_empty() && self.data_fields.is_empty()
    }

    /// Lays out all its fields in one form, and those that come to it later.
    pub fn set_form(&mut self, form: PivotReportForm) {
        let (is_compact, is_outline) = match form {
            PivotReportForm::Compact => (true, true),
            PivotReportForm::Outline => (false, true),
            PivotReportForm::Tabular => (false, false),
        };
        for field in &mut self.fields {
            field.is_compact = is_compact;
            field.is_outline = is_outline;
        }
        let options = &mut self.options;
        (options.compact, options.compact_data) = (is_compact, is_compact);
        (options.outline, options.outline_data) = (is_outline, is_outline);
    }

    /// The row and the column of a page field among the page fields.
    fn page_place(&self, place: u32) -> (u32, u32) {
        let (wrap, over) = (self.options.page_wrap, self.options.page_over_then_down);
        match (wrap, over) {
            (0, false) => (place, 0),
            (0, true) => (0, place),
            (wrap, false) => (place % wrap, place / wrap),
            (wrap, true) => (place / wrap, place % wrap),
        }
    }

    /// The numbers of the items of a field that a manual filter hides, that for one page included.
    pub fn hidden_items(&self, field: usize) -> BTreeSet<usize> {
        let mut pages = self.page_fields.iter();
        let page = pages.find(|page| page.field == field);
        let page = page.and_then(|page| page.item);
        let items = self.fields.get(field).map(|field| field.items.as_slice());
        let items = items.unwrap_or_default().iter().enumerate();
        items
            .filter_map(|(place, item)| {
                let is_hidden = page.map_or(item.is_hidden, |page| page != place);
                match item.kind {
                    PivotItemKind::Data(number) if is_hidden => Some(number),
                    _ => None,
                }
            })
            .collect()
    }

    /// How many rows and columns of page fields there are.
    pub fn page_shape(&self) -> (u32, u32) {
        let count = u32::try_from(self.page_fields.len()).unwrap_or(u32::MAX);
        let places = (0..count).map(|place| self.page_place(place));
        places.fold((0, 0), |(rows, columns), (row, column)| {
            (rows.max(row + 1), columns.max(column + 1))
        })
    }

    /// The cell with the name of a page field. Its item is in the next column.
    pub fn page_cell(&self, place: usize) -> Option<(u32, u32)> {
        let (row, column) = self.page_place(u32::try_from(place).ok()?);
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

    /// The table with other data fields. `places` has the new place of each one that there was.
    /// What was about one that is gone goes with it.
    pub fn with_data_fields(
        &self,
        data_fields: Vec<PivotDataField>,
        places: Vec<Option<usize>>,
    ) -> (Self, PivotChanges) {
        let changes = PivotChanges {
            data_fields: places,
            ..PivotChanges::none(self)
        };
        let place = |place: usize| changes.data_fields.get(place).copied().flatten();
        let top = |top: PivotTop| {
            let data_field = place(top.data_field)?;
            Some(PivotTop { data_field, ..top })
        };
        let mut fields = self.fields.clone();
        for (number, field) in fields.iter_mut().enumerate() {
            field.is_data_field = data_fields.iter().any(|data| data.field == number);
            field.sort_by = field.sort_by.and_then(place);
            field.automatic_show = field.automatic_show.and_then(top);
        }
        let filters = self.filters.iter().filter_map(|filter| {
            Some(PivotFilter {
                data_field: match filter.data_field {
                    Some(data_field) => Some(place(data_field)?),
                    None => None,
                },
                top: filter.top.and_then(top),
                ..filter.clone()
            })
        });
        let lines = |fields: &[i64], lines: &[PivotLine]| {
            let lines = lines.iter();
            lines
                .filter_map(|line| changes.line(fields, line))
                .collect()
        };
        let table = Self {
            fields,
            data_fields,
            filters: filters.collect(),
            row_lines: lines(&self.row_fields, &self.row_lines),
            column_lines: lines(&self.column_fields, &self.column_lines),
            ..self.clone()
        };
        (table, changes)
    }

    /// The table with other fields, whose numbers and items changed. What was about a field or an
    /// item that is gone goes with it. `changes` does not need to name the data fields.
    pub fn renumbered(
        &self,
        fields: Vec<PivotField>,
        changes: PivotChanges,
    ) -> (Self, PivotChanges) {
        let mut count = 0;
        let kept = |data: &PivotDataField| {
            changes.field(data.field).map(|_| {
                count += 1;
                count - 1
            })
        };
        let data_fields = self.data_fields.iter().map(kept).collect();
        let changes = PivotChanges {
            data_fields,
            ..changes
        };
        let data_field = |place: usize| changes.data_fields.get(place).copied().flatten();
        let has_values = count > 1;
        let axis = |fields: &[i64]| {
            let fields = fields
                .iter()
                .filter_map(|field| match usize::try_from(*field) {
                    Ok(number) => i64::try_from(changes.field(number)?).ok(),
                    Err(_) => has_values.then_some(*field),
                });
            fields.collect::<Vec<_>>()
        };
        let lines = |fields: &[i64], lines: &[PivotLine]| {
            if axis(fields).len() != fields.len() {
                return Vec::new();
            }
            let lines = lines.iter();
            lines
                .filter_map(|line| changes.line(fields, line))
                .collect()
        };
        let top = |top: PivotTop| {
            let data_field = data_field(top.data_field)?;
            Some(PivotTop { data_field, ..top })
        };
        let mut fields = fields;
        for (field, number) in fields.iter_mut().zip(&changes.fields) {
            if number.is_none() {
                continue;
            }
            field.sort_by = field.sort_by.and_then(data_field);
            let places = field.sort_at.iter().filter_map(|(field, place)| {
                let number = usize::try_from(*field).ok()?;
                let field = i64::try_from(changes.field(number)?).ok()?;
                Some((field, changes.item(number, *place)?))
            });
            field.sort_at = places.collect();
            field.automatic_show = field.automatic_show.and_then(top);
        }
        let pages = self.page_fields.iter().filter_map(|page| {
            Some(PivotPageField {
                field: changes.field(page.field)?,
                item: page.item.and_then(|item| changes.item(page.field, item)),
                ..page.clone()
            })
        });
        let values = self.data_fields.iter().filter_map(|data| {
            let base_field = data.base_field.and_then(|field| changes.field(field));
            // Where nothing is compared with it, the item only fills its place.
            let gone = match data.show_as {
                PivotShowAs::Normal => data.base_item,
                _ => PivotBaseItem::None,
            };
            let base_item = match (data.base_item, data.base_field) {
                (PivotBaseItem::Item(item), Some(field)) => {
                    changes.item(field, item).map_or(gone, PivotBaseItem::Item)
                }
                (item, _) => item,
            };
            Some(PivotDataField {
                field: changes.field(data.field)?,
                base_field,
                base_item,
                ..data.clone()
            })
        });
        let filters = self.filters.iter().filter_map(|filter| {
            Some(PivotFilter {
                field: changes.field(filter.field)?,
                data_field: match filter.data_field {
                    Some(place) => Some(data_field(place)?),
                    None => None,
                },
                top: filter.top.and_then(top),
                ..filter.clone()
            })
        });
        let table = Self {
            fields,
            row_fields: axis(&self.row_fields),
            column_fields: axis(&self.column_fields),
            page_fields: pages.collect(),
            data_fields: values.collect(),
            row_lines: lines(&self.row_fields, &self.row_lines),
            column_lines: lines(&self.column_fields, &self.column_lines),
            filters: filters.collect(),
            ..self.clone()
        };
        (table, changes)
    }
}

/// What became of the fields, items, and data fields of a pivot table.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct PivotChanges {
    /// The number that each field had, `None` for a new one.
    pub fields: Vec<Option<usize>>,
    /// The new places of the items of each field that there was, `None` for one that is gone.
    pub items: Vec<Vec<Option<usize>>>,
    /// The new places of the data fields that there were.
    pub data_fields: Vec<Option<usize>>,
}

impl PivotChanges {
    /// Everything stays where it is.
    pub fn none(table: &PivotTable) -> Self {
        let all = |count: usize| (0..count).map(Some).collect::<Vec<_>>();
        let items = table.fields.iter().map(|field| all(field.items.len()));
        Self {
            fields: all(table.fields.len()),
            items: items.collect(),
            data_fields: all(table.data_fields.len()),
        }
    }

    /// The items of one field have other places.
    pub fn of_items(table: &PivotTable, field: usize, places: Vec<Option<usize>>) -> Self {
        let mut changes = Self::none(table);
        changes.items[field] = places;
        changes
    }

    /// The new number of a field.
    pub fn field(&self, number: usize) -> Option<usize> {
        let mut fields = self.fields.iter();
        fields.position(|field| *field == Some(number))
    }

    /// The new place of an item of a field that had a number.
    pub fn item(&self, field: usize, place: usize) -> Option<usize> {
        self.items.get(field)?.get(place).copied().flatten()
    }

    /// What a line of an axis is now, or nothing if one of its items is gone. `fields` are the
    /// fields that the axis had.
    pub fn line(&self, fields: &[i64], line: &PivotLine) -> Option<PivotLine> {
        let place = |data: usize| self.data_fields.get(data).copied().flatten();
        let data_field = place(line.data_field).unwrap_or(0);
        let mut line = line.clone();
        line.data_field = data_field;
        if line.kind == PivotLineKind::Grand {
            return Some(line);
        }
        for (item, field) in line.items.iter_mut().zip(fields) {
            *item = match usize::try_from(*field) {
                Ok(number) => self.item(number, *item)?,
                Err(_) => place(*item)?,
            };
        }
        Some(line)
    }

    /// These changes and then others.
    pub fn then(&self, next: &Self) -> Self {
        let fields = next.fields.iter();
        let fields = fields.map(|field| self.fields.get((*field)?).copied().flatten());
        let items = self.items.iter().enumerate().map(|(number, places)| {
            let between = self.field(number);
            places
                .iter()
                .map(|place| next.item(between?, (*place)?))
                .collect()
        });
        let data_fields = self.data_fields.iter();
        let data_fields =
            data_fields.map(|place| next.data_fields.get((*place)?).copied().flatten());
        Self {
            fields: fields.collect(),
            items: items.collect(),
            data_fields: data_fields.collect(),
        }
    }
}
