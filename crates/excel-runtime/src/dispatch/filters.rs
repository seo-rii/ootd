//! Filters: `Range.AutoFilter`, `Worksheet.AutoFilter`, and `ListObject.AutoFilter` with their
//! columns.
//!
//! A change to the criteria of one column applies those of all columns again. When one of them
//! cannot be applied, the change is refused and nothing is hidden.

use super::super::calc::CellFormats;
use super::super::{ExcelRuntime, RuntimeObjectKind, RuntimeWorkbook, XL_CREATOR_CODE};
use super::arguments::{
    Place, argument, at_most, bool_arg, integer_arg, no_arguments, number, position, refused,
};
use super::looks::{Look, LookPart};
use super::sorting::SortPart;
use excel_model::{
    AutoFilter, DateGroup, FilterColumn, FilterCondition, FilterCriteria, FilterOperator,
    IconChoice, SortPlace, WorksheetData,
};
use excel_xlsx::SoughtColor;
use office_common::{
    OmArray, OmError, OmErrorCode, OmResult, OmValue, Rect, SheetId, WorkbookHandle,
};
use std::collections::{BTreeMap, BTreeSet};

/// `XlAutoFilterOperator`.
const XL_AND: i32 = 1;
const XL_OR: i32 = 2;
const XL_TOP_ITEMS: i32 = 3;
const XL_BOTTOM_ITEMS: i32 = 4;
const XL_TOP_PERCENT: i32 = 5;
const XL_BOTTOM_PERCENT: i32 = 6;
const XL_FILTER_VALUES: i32 = 7;
const XL_FILTER_CELL_COLOR: i32 = 8;
const XL_FILTER_FONT_COLOR: i32 = 9;
const XL_FILTER_ICON: i32 = 10;
const XL_FILTER_DYNAMIC: i32 = 11;
const XL_FILTER_NO_FILL: i32 = 12;
const XL_FILTER_AUTOMATIC_FONT_COLOR: i32 = 13;
const XL_FILTER_NO_ICON: i32 = 14;

/// The periods and averages that a filter can be about, in the order of
/// `XlDynamicFilterCriteria`, which starts at 1.
const DYNAMIC_KINDS: [&str; 34] = [
    "today",
    "yesterday",
    "tomorrow",
    "thisWeek",
    "lastWeek",
    "nextWeek",
    "thisMonth",
    "lastMonth",
    "nextMonth",
    "thisQuarter",
    "lastQuarter",
    "nextQuarter",
    "thisYear",
    "lastYear",
    "nextYear",
    "yearToDate",
    "Q1",
    "Q2",
    "Q3",
    "Q4",
    "M1",
    "M2",
    "M3",
    "M4",
    "M5",
    "M6",
    "M7",
    "M8",
    "M9",
    "M10",
    "M11",
    "M12",
    "aboveAverage",
    "belowAverage",
];

/// The operand that stands for an empty cell in a comparison of a file.
const BLANK_OPERAND: &str = " ";

/// The members of a worksheet that are about its tables, its filter, or its order.
pub(crate) const WORKSHEET_LIST_MEMBERS: [&str; 6] = [
    "AutoFilter",
    "AutoFilterMode",
    "FilterMode",
    "ListObjects",
    "ShowAllData",
    "Sort",
];

/// Which filter of a worksheet an object is about.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum FilterPlace {
    Worksheet,
    Table(u32),
}

/// What an object stands for in a filter. A column is counted from zero in its range.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum FilterPart {
    Filter(FilterPlace),
    Columns(FilterPlace),
    Column(FilterPlace, u32),
}

impl FilterPart {
    pub(crate) fn name(self) -> &'static str {
        match self {
            Self::Filter(_) => "AutoFilter",
            Self::Columns(_) => "Filters",
            Self::Column(..) => "Filter",
        }
    }

    fn place(self) -> FilterPlace {
        match self {
            Self::Filter(place) | Self::Columns(place) | Self::Column(place, _) => place,
        }
    }
}

impl From<FilterPlace> for SortPlace {
    fn from(place: FilterPlace) -> Self {
        match place {
            FilterPlace::Worksheet => Self::Filter,
            FilterPlace::Table(table) => Self::Table(table),
        }
    }
}

fn no_filter() -> OmError {
    OmError::new(OmErrorCode::NotFound, "there is no filter any more")
}

impl RuntimeWorkbook {
    fn filter(&self, sheet_id: SheetId, place: FilterPlace) -> OmResult<Option<&AutoFilter>> {
        let worksheet = self.worksheet(sheet_id)?;
        Ok(match place {
            FilterPlace::Worksheet => worksheet.auto_filter(),
            FilterPlace::Table(table) => self
                .loaded
                .state
                .table(sheet_id, table)?
                .auto_filter
                .as_ref(),
        })
    }

    fn ensure_table_has_headers(&self, sheet_id: SheetId, table: u32) -> OmResult<()> {
        if self.loaded.state.table(sheet_id, table)?.header_row {
            return Ok(());
        }
        Err(OmError::invalid_state(
            "a table without a header row cannot have a filter",
        ))
    }
}

/// One condition of a criterion's text, such as `>5`, `<>`, or `North*`.
struct Criterion {
    operator: FilterOperator,
    operand: String,
    /// The number that the operand reads as.
    number: Option<f64>,
}

impl Criterion {
    fn new(text: &str, formats: &CellFormats<'_>) -> Self {
        let (operator, operand) = [
            ("<>", FilterOperator::NotEqual),
            ("<=", FilterOperator::LessOrEqual),
            (">=", FilterOperator::GreaterOrEqual),
            ("=", FilterOperator::Equal),
            ("<", FilterOperator::Less),
            (">", FilterOperator::Greater),
        ]
        .into_iter()
        .find_map(|(prefix, operator)| Some((operator, text.strip_prefix(prefix)?)))
        .unwrap_or((FilterOperator::Equal, text));
        Self {
            operator,
            operand: operand.to_string(),
            number: formats.criterion_number(operand),
        }
    }

    /// The text of cells that the condition selects one by one, as a list of values does.
    fn listed(&self) -> Option<&str> {
        let is_plain =
            self.operator == FilterOperator::Equal && !self.operand.contains(['*', '?', '~']);
        is_plain.then_some(self.operand.as_str())
    }

    fn condition(&self) -> FilterCondition {
        FilterCondition {
            operator: self.operator,
            operand: match self.number {
                _ if self.operand.trim().is_empty() => BLANK_OPERAND.to_string(),
                Some(number) => number.to_string(),
                None => self.operand.clone(),
            },
        }
    }
}

/// The text of a criterion argument.
fn criterion_text(value: &OmValue, label: &str) -> OmResult<String> {
    match value {
        OmValue::Text(text) => Ok(text.clone()),
        OmValue::Number(number) => Ok(number.to_string()),
        OmValue::Bool(value) => Ok(if *value { "TRUE" } else { "FALSE" }.to_string()),
        _ => Err(OmError::type_mismatch(format!(
            "{label} must be text or a number"
        ))),
    }
}

fn list_items(value: &OmValue) -> &[OmValue] {
    match value {
        OmValue::Array(array) => &array.values,
        value => std::slice::from_ref(value),
    }
}

/// Adds what an equality selects to a list of values. Nothing after `=` is the empty cells.
fn add_listed(text: &str, blank: &mut bool, values: &mut Vec<String>) {
    if text.trim().is_empty() {
        *blank = true;
    } else {
        values.push(text.to_string());
    }
}

/// The criteria that `Criteria1`, `Operator`, and `Criteria2` ask for.
fn criteria(
    first: &OmValue,
    operator: i32,
    second: Option<&OmValue>,
    formats: &CellFormats<'_>,
) -> OmResult<FilterCriteria> {
    const FIRST: &str = "Range.AutoFilter Criteria1";
    const SECOND: &str = "Range.AutoFilter Criteria2";
    match operator {
        XL_AND | XL_OR => {
            let first = Criterion::new(&criterion_text(first, FIRST)?, formats);
            let second = second
                .map(|second| Ok(Criterion::new(&criterion_text(second, SECOND)?, formats)))
                .transpose()?;
            // Excel keeps plain equalities as a list, which compares what the cells show.
            let listed = match &second {
                None => first.listed().map(|text| vec![text]),
                Some(second) if operator == XL_OR => first
                    .listed()
                    .zip(second.listed())
                    .map(|(first, second)| vec![first, second]),
                Some(_) => None,
            };
            if let Some(listed) = listed {
                let (mut blank, mut values) = (false, Vec::new());
                for text in listed {
                    add_listed(text, &mut blank, &mut values);
                }
                return Ok(FilterCriteria::Values {
                    blank,
                    values,
                    dates: Vec::new(),
                });
            }
            Ok(FilterCriteria::Custom {
                first: first.condition(),
                second: second.map(|second| (second.condition(), operator == XL_AND)),
            })
        }
        XL_TOP_ITEMS | XL_BOTTOM_ITEMS | XL_TOP_PERCENT | XL_BOTTOM_PERCENT => {
            let count = integer_arg(first, FIRST)?;
            let percent = matches!(operator, XL_TOP_PERCENT | XL_BOTTOM_PERCENT);
            if !(1..=if percent { 100 } else { 500 }).contains(&count) {
                return Err(refused(FIRST, "is out of range"));
            }
            Ok(FilterCriteria::Top {
                largest: matches!(operator, XL_TOP_ITEMS | XL_TOP_PERCENT),
                percent,
                count: f64::from(count),
                limit: None,
            })
        }
        XL_FILTER_VALUES => {
            let (mut blank, mut values) = (false, Vec::new());
            for value in list_items(first).iter().filter(|value| {
                // `Criteria1` is left out when `Criteria2` lists dates.
                !matches!(value, OmValue::Missing | OmValue::Empty | OmValue::Null)
            }) {
                let text = criterion_text(value, FIRST)?;
                add_listed(
                    text.strip_prefix('=').unwrap_or(&text),
                    &mut blank,
                    &mut values,
                );
            }
            let dates = second
                .map(|second| date_groups(second, formats, SECOND))
                .transpose()?
                .unwrap_or_default();
            if !blank && values.is_empty() && dates.is_empty() {
                return Err(refused(FIRST, "lists no values"));
            }
            Ok(FilterCriteria::Values {
                blank,
                values,
                dates,
            })
        }
        XL_FILTER_DYNAMIC => {
            let kind = usize::try_from(integer_arg(first, FIRST)?)
                .ok()
                .and_then(|kind| DYNAMIC_KINDS.get(kind.checked_sub(1)?))
                .ok_or_else(|| refused(FIRST, "is not an XlDynamicFilterCriteria value"))?;
            Ok(FilterCriteria::Dynamic {
                kind: (*kind).to_string(),
                low: None,
                high: None,
            })
        }
        _ => Err(refused(
            "Range.AutoFilter Operator",
            "is not an XlAutoFilterOperator value",
        )),
    }
}

/// `Criteria2` of a list of values: pairs of what is selected, from a year (0) to a second (5),
/// and a date in it.
fn date_groups(
    value: &OmValue,
    formats: &CellFormats<'_>,
    label: &str,
) -> OmResult<Vec<DateGroup>> {
    let items = list_items(value);
    if items.is_empty() || !items.len().is_multiple_of(2) {
        return Err(refused(label, "must have pairs of a level and a date"));
    }
    items
        .chunks_exact(2)
        .map(|pair| {
            let level = usize::try_from(integer_arg(&pair[0], label)?)
                .ok()
                .filter(|level| *level <= 5)
                .ok_or_else(|| refused(label, "has a level that is not from 0 to 5"))?;
            let serial = match &pair[1] {
                OmValue::Number(serial) => Some(*serial),
                OmValue::Text(text) => formats.criterion_number(text),
                _ => None,
            };
            serial
                .and_then(|serial| formats.date_group(serial, level))
                .ok_or_else(|| refused(label, "has a date that cannot be read"))
        })
        .collect()
}

/// The members of a `Filter` that say what it selects: `Operator`, `Criteria1`, and `Criteria2`.
struct StatedCriteria {
    operator: i32,
    first: OmValue,
    second: Option<OmValue>,
}

fn stated_criteria(criteria: &FilterCriteria) -> OmResult<StatedCriteria> {
    let text = |text: String| OmValue::Text(text);
    let equals = |value: &str| text(format!("={value}"));
    let array = |values: Vec<OmValue>| -> OmResult<OmValue> {
        Ok(OmValue::Array(OmArray::new(1, values.len(), values)?))
    };
    let condition = |condition: &FilterCondition| {
        let operator = match condition.operator {
            FilterOperator::Equal => "=",
            FilterOperator::NotEqual => "<>",
            FilterOperator::Less => "<",
            FilterOperator::LessOrEqual => "<=",
            FilterOperator::Greater => ">",
            FilterOperator::GreaterOrEqual => ">=",
        };
        text(format!("{operator}{}", condition.operand.trim()))
    };
    Ok(match criteria {
        FilterCriteria::Values {
            blank,
            values,
            dates,
        } => {
            let mut listed = values.iter().map(|value| equals(value)).collect::<Vec<_>>();
            if *blank {
                listed.push(equals(""));
            }
            if dates.is_empty() && listed.len() <= 2 {
                let mut listed = listed.into_iter();
                let first = listed.next().unwrap_or(OmValue::Empty);
                let second = listed.next();
                return Ok(StatedCriteria {
                    operator: if second.is_some() { XL_OR } else { 0 },
                    first,
                    second,
                });
            }
            let dates = dates
                .iter()
                .flat_map(|date| {
                    let parts = [date.month, date.day, date.hour, date.minute, date.second];
                    let level = parts.iter().take_while(|part| part.is_some()).count();
                    let [month, day, hour, minute, second] = parts.map(Option::unwrap_or_default);
                    let mut shown = format!("{}/{}/{}", month.max(1), day.max(1), date.year);
                    if level > 2 {
                        shown += &format!(" {hour}:{minute:02}:{second:02}");
                    }
                    [number(level as u32), text(shown)]
                })
                .collect::<Vec<_>>();
            StatedCriteria {
                operator: XL_FILTER_VALUES,
                first: if listed.is_empty() {
                    OmValue::Empty
                } else {
                    array(listed)?
                },
                second: (!dates.is_empty()).then(|| array(dates)).transpose()?,
            }
        }
        FilterCriteria::Custom { first, second } => StatedCriteria {
            operator: match second {
                None => 0,
                Some((_, true)) => XL_AND,
                Some((_, false)) => XL_OR,
            },
            first: condition(first),
            second: second.as_ref().map(|(second, _)| condition(second)),
        },
        FilterCriteria::Top {
            largest,
            percent,
            count,
            limit,
        } => StatedCriteria {
            operator: match (largest, percent) {
                (true, false) => XL_TOP_ITEMS,
                (false, false) => XL_BOTTOM_ITEMS,
                (true, true) => XL_TOP_PERCENT,
                (false, true) => XL_BOTTOM_PERCENT,
            },
            first: match limit {
                Some(limit) => text(format!("{}{limit}", if *largest { ">=" } else { "<=" })),
                None => text(count.to_string()),
            },
            second: None,
        },
        FilterCriteria::Dynamic { kind, .. } => StatedCriteria {
            operator: XL_FILTER_DYNAMIC,
            first: DYNAMIC_KINDS
                .iter()
                .position(|known| known == kind)
                .map_or(OmValue::Empty, |index| number(index as u32 + 1)),
            second: None,
        },
        FilterCriteria::Color { .. } | FilterCriteria::Icon(_) | FilterCriteria::Unknown => {
            return Err(OmError::unsupported(
                "the filter has criteria that were not read",
            ));
        }
    })
}

impl ExcelRuntime {
    pub(super) fn filter_object(&mut self, place: Place, part: FilterPart) -> OmValue {
        OmValue::Object(self.register_object(RuntimeObjectKind::Filter {
            workbook: place.workbook,
            sheet_id: place.sheet_id,
            part,
        }))
    }

    /// `ListObject.AutoFilter`, or `Worksheet.AutoFilter`, which is nothing without a filter.
    pub(super) fn filter_or_nothing(
        &mut self,
        place: Place,
        owner: FilterPlace,
    ) -> OmResult<OmValue> {
        let filter = self
            .runtime_workbook(place.workbook)?
            .filter(place.sheet_id, owner)?;
        Ok(match filter {
            Some(_) => self.filter_object(place, FilterPart::Filter(owner)),
            None => OmValue::Empty,
        })
    }

    /// The criteria of a column, counted from zero in the filter's range.
    pub(super) fn criteria_of_column(
        &self,
        place: Place,
        owner: FilterPlace,
        index: u32,
    ) -> OmResult<FilterCriteria> {
        let filter = self
            .runtime_workbook(place.workbook)?
            .filter(place.sheet_id, owner)?;
        let column = filter.ok_or_else(no_filter)?.columns.get(&index);
        column
            .and_then(|column| column.criteria.clone())
            .ok_or_else(|| OmError::invalid_state("the filter has no criteria for the column"))
    }

    /// The rows with the color or the icon that a column of a filter looks for, for each column
    /// that does.
    fn rows_with_looks(
        &self,
        place: Place,
        filter: &AutoFilter,
    ) -> OmResult<BTreeMap<u32, BTreeSet<u32>>> {
        let worksheet = self
            .runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?;
        let mut found = BTreeMap::new();
        let Some((row_first, row_last)) = worksheet.filterable_rows(filter.range) else {
            return Ok(found);
        };
        for (index, column) in &filter.columns {
            let criteria = column.criteria.as_ref();
            let look = criteria
                .map(|criteria| self.look_of_criteria(place.workbook, criteria))
                .transpose()?;
            if let Some(look) = look.flatten() {
                let col = filter.range.col_first + index;
                let cells = Rect {
                    row_first,
                    row_last,
                    col_first: col,
                    col_last: col,
                };
                found.insert(*index, self.lines_with_look(place, cells, false, look)?);
            }
        }
        Ok(found)
    }

    /// What `Operator` and `Criteria1` look for, or `None` where they are about values.
    fn stated_look(
        &self,
        workbook: WorkbookHandle,
        operator: i32,
        criterion: Option<&OmValue>,
    ) -> OmResult<Option<Look>> {
        const LABEL: &str = "Range.AutoFilter Criteria1";
        let needed = || criterion.ok_or_else(|| refused(LABEL, "is needed"));
        let color = || self.sought_rgb(workbook, "Color", needed()?, LABEL);
        Ok(Some(match operator {
            XL_FILTER_CELL_COLOR => Look::Fill(SoughtColor::Rgb(color()?)),
            XL_FILTER_FONT_COLOR => Look::Font(color()?),
            XL_FILTER_ICON => Look::Icon(self.icon_arg(needed()?, LABEL)?),
            XL_FILTER_NO_FILL => Look::Fill(SoughtColor::None),
            XL_FILTER_NO_ICON => Look::Icon(IconChoice::NONE),
            // How a file states this is not known.
            XL_FILTER_AUTOMATIC_FONT_COLOR => {
                return Err(OmError::unsupported(
                    "Range.AutoFilter by the automatic font color is not supported",
                ));
            }
            _ => return Ok(None),
        }))
    }

    /// The members of a `Filter` whose criteria look for something.
    fn look_member(
        &mut self,
        place: Place,
        (owner, index): (FilterPlace, u32),
        look: Look,
        member: &str,
    ) -> OmResult<OmValue> {
        let part = match (member, look) {
            ("Count", _) => return Ok(number(1)),
            ("Operator", look) => {
                return Ok(number(match look {
                    Look::Fill(SoughtColor::None) => XL_FILTER_NO_FILL,
                    Look::Fill(_) => XL_FILTER_CELL_COLOR,
                    Look::Font(_) => XL_FILTER_FONT_COLOR,
                    Look::Icon(IconChoice::NONE) => XL_FILTER_NO_ICON,
                    Look::Icon(_) => XL_FILTER_ICON,
                }));
            }
            ("Criteria1", Look::Icon(icon)) => LookPart::Icon(icon),
            ("Criteria1", _) => LookPart::FilterColor(place.sheet_id, owner, index),
            _ => {
                return Err(OmError::invalid_state(format!(
                    "Filter.{member} needs a second criterion"
                )));
            }
        };
        if matches!(look, Look::Font(_)) {
            return self.dispatch_get_look(place.workbook, part, "Color", &[]);
        }
        Ok(self.look_object(place.workbook, part))
    }

    /// Puts a filter in the place of the one that is there, and hides the rows that it does not
    /// show. A filter that hides nothing leaves rows that were hidden by hand alone.
    pub(super) fn put_filter(
        &mut self,
        place: Place,
        owner: FilterPlace,
        mut filter: Option<AutoFilter>,
    ) -> OmResult<()> {
        let context = self.calc_context(place.workbook)?;
        let with_looks = match &filter {
            Some(filter) => self.rows_with_looks(place, filter)?,
            None => BTreeMap::new(),
        };
        let runtime = self.editable_workbook(place.workbook)?;
        let old = runtime.filter(place.sheet_id, owner)?.cloned();
        let shown = match &mut filter {
            Some(filter) if filter.is_active() => {
                let styles = runtime.loaded.support_parts.styles_summary.as_ref();
                let formats = CellFormats::new(styles, context);
                Some(formats.rows_shown(runtime.worksheet(place.sheet_id)?, filter, &with_looks)?)
            }
            _ => None,
        };
        let hides = shown.is_some();
        let range = filter.as_ref().or(old.as_ref()).map(|filter| filter.range);
        let has_filter = filter.is_some();
        let state = &mut runtime.loaded.state;
        match owner {
            FilterPlace::Worksheet => {
                state
                    .worksheet_data_for_sheet_mut(place.sheet_id)?
                    .set_auto_filter(filter);
                if has_filter {
                    state.name_filter_range(place.sheet_id)?;
                }
            }
            FilterPlace::Table(table) => {
                state.table_mut(place.sheet_id, table)?.auto_filter = filter;
            }
        }
        let worksheet = state.worksheet_data_for_sheet_mut(place.sheet_id)?;
        if old.as_ref().is_some_and(AutoFilter::is_active)
            && let Some(old) = old
            && (!hides || range != Some(old.range))
        {
            worksheet.show_filtered_rows(old.range)?;
        }
        if let (Some(shown), Some(range)) = (shown, range) {
            worksheet.hide_filtered_rows(range, &shown)?;
        }
        self.finish_edit(place.workbook, true)
    }

    fn change_filter(
        &mut self,
        place: Place,
        owner: FilterPlace,
        change: impl FnOnce(&mut AutoFilter) -> OmResult<()>,
    ) -> OmResult<()> {
        let mut filter = self
            .runtime_workbook(place.workbook)?
            .filter(place.sheet_id, owner)?
            .cloned()
            .ok_or_else(no_filter)?;
        change(&mut filter)?;
        self.put_filter(place, owner, Some(filter))
    }

    /// Takes the criteria off all columns.
    fn show_all_data(&mut self, place: Place, owner: FilterPlace) -> OmResult<()> {
        self.change_filter(place, owner, |filter| {
            for column in filter.columns.values_mut() {
                if column.criteria.take().is_some() {
                    column.source = None;
                }
            }
            filter
                .columns
                .retain(|_, column| column.source.is_some() || !column.shows_button);
            Ok(())
        })
    }

    /// The members of a worksheet that are about its tables, its filter, or its order.
    pub(crate) fn worksheet_list_member(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("Worksheet.{member}");
        if member == "ListObjects" {
            return self.worksheet_tables(workbook, sheet_id, args);
        }
        self.ensure_grid_worksheet(workbook, sheet_id, &label)?;
        no_arguments(&label, args)?;
        let place = Place { workbook, sheet_id };
        let worksheet = self.runtime_workbook(workbook)?.worksheet(sheet_id)?;
        match member {
            "AutoFilter" => self.filter_or_nothing(place, FilterPlace::Worksheet),
            "AutoFilterMode" => Ok(OmValue::Bool(worksheet.auto_filter().is_some())),
            "FilterMode" => Ok(OmValue::Bool(worksheet.structural_owners.filter_mode)),
            "Sort" => Ok(self.sort_object(place, SortPart::Sort(SortPlace::Worksheet))),
            _ => {
                if worksheet.auto_filter().is_some_and(AutoFilter::is_active) {
                    self.show_all_data(place, FilterPlace::Worksheet)?;
                } else if worksheet.structural_owners.filter_mode {
                    return Err(OmError::unsupported(
                        "Worksheet.ShowAllData of an advanced filter is not supported",
                    ));
                } else {
                    return Err(OmError::invalid_state(
                        "Worksheet.ShowAllData needs a filter that hides rows",
                    ));
                }
                Ok(OmValue::Empty)
            }
        }
    }

    /// `Worksheet.AutoFilterMode = False` takes the filter away. It cannot be set to true.
    pub(crate) fn set_auto_filter_mode(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        value: &OmValue,
    ) -> OmResult<()> {
        const LABEL: &str = "Worksheet.AutoFilterMode";
        let has_filter = self
            .runtime_workbook(workbook)?
            .worksheet(sheet_id)?
            .auto_filter()
            .is_some();
        match (bool_arg(value, LABEL)?, has_filter) {
            (false, true) => {
                self.put_filter(Place { workbook, sheet_id }, FilterPlace::Worksheet, None)
            }
            (true, false) => Err(refused(LABEL, "can only be set to False")),
            _ => Ok(()),
        }
    }

    /// The range of a new filter over some cells: the cells around a single one, and what is below
    /// a single row of headers.
    fn new_filter_range(&self, place: Place, rect: Rect) -> OmResult<Rect> {
        let worksheet = self
            .runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?;
        let is_single = rect.width() == 1 && rect.height() == 1;
        let range = if rect.height() == 1 {
            let region = self.current_region_rect(place.workbook, place.sheet_id, rect)?;
            if is_single {
                region
            } else {
                Rect {
                    row_last: region.row_last,
                    ..rect
                }
            }
        } else {
            rect
        };
        let (last_row, last_col) = last_content(worksheet, range)
            .ok_or_else(|| refused("Range.AutoFilter", "needs cells with content"))?;
        // Whole columns and rows end where their content does.
        let range = Rect {
            row_last: if range.height() == office_common::ExcelLimits::MAX_ROW_INDEX {
                last_row
            } else {
                range.row_last
            },
            col_last: if range.width() == office_common::ExcelLimits::MAX_COLUMN_INDEX {
                last_col
            } else {
                range.col_last
            },
            ..range
        };
        if worksheet.table_over(range).is_some() {
            return Err(OmError::unsupported(
                "Range.AutoFilter of a table together with cells around it is not supported",
            ));
        }
        Ok(range)
    }

    /// `Range.AutoFilter(Field, Criteria1, Operator, Criteria2, VisibleDropDown)`. Without
    /// arguments it adds a filter, or takes the one away that is there.
    pub(crate) fn filter_range(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        rect: Rect,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        const LABEL: &str = "Range.AutoFilter";
        at_most(LABEL, args, 6)?;
        self.ensure_grid_worksheet(workbook, sheet_id, LABEL)?;
        let place = Place { workbook, sheet_id };
        let field = argument(args, 0)
            .map(|value| integer_arg(value, "Range.AutoFilter Field"))
            .transpose()?;
        if argument(args, 5).is_some() {
            return Err(OmError::unsupported(
                "Range.AutoFilter SubField is not supported",
            ));
        }
        let runtime = self.runtime_workbook(workbook)?;
        let worksheet = runtime.worksheet(sheet_id)?;
        let corner = Rect::single_cell(rect.row_first, rect.col_first);
        let owner = match worksheet.table_over(corner) {
            Some(table) => FilterPlace::Table(table.id),
            None => FilterPlace::Worksheet,
        };
        if let FilterPlace::Table(table) = owner {
            runtime.ensure_table_has_headers(sheet_id, table)?;
        }
        let old = runtime.filter(sheet_id, owner)?.cloned();
        let Some(field) = field else {
            if (1..5).any(|index| argument(args, index).is_some()) {
                return Err(refused("Range.AutoFilter Criteria1", "requires Field"));
            }
            let new = match (&old, owner) {
                (Some(_), _) => None,
                (None, FilterPlace::Table(table)) => {
                    let table = runtime.loaded.state.table(sheet_id, table)?;
                    Some(AutoFilter::new(table.filter_range()))
                }
                (None, FilterPlace::Worksheet) => {
                    Some(AutoFilter::new(self.new_filter_range(place, rect)?))
                }
            };
            self.put_filter(place, owner, new)?;
            return Ok(OmValue::Bool(true));
        };
        let mut filter = match (old, owner) {
            (Some(filter), FilterPlace::Table(_)) => filter,
            (Some(filter), FilterPlace::Worksheet) => {
                if !filter.range.overlaps(&rect) {
                    return Err(OmError::invalid_state(
                        "the worksheet has a filter for other cells, which has to go first",
                    ));
                }
                filter
            }
            (None, FilterPlace::Table(table)) => {
                AutoFilter::new(runtime.loaded.state.table(sheet_id, table)?.filter_range())
            }
            (None, FilterPlace::Worksheet) => AutoFilter::new(self.new_filter_range(place, rect)?),
        };
        let index = position(
            &number(field),
            "Range.AutoFilter Field",
            filter.range.width() as usize,
        )? as u32;
        let operator = argument(args, 2)
            .map(|value| integer_arg(value, "Range.AutoFilter Operator"))
            .transpose()?
            .unwrap_or(XL_AND);
        let second = argument(args, 3);
        let look = self.stated_look(workbook, operator, argument(args, 1))?;
        let criteria = match argument(args, 1) {
            _ if look.is_some() => None,
            None if second.is_none() => None,
            first => {
                let formats = CellFormats::new(
                    self.runtime_workbook(workbook)?
                        .loaded
                        .support_parts
                        .styles_summary
                        .as_ref(),
                    self.calc_context(workbook)?,
                );
                let first = first.unwrap_or(&OmValue::Missing);
                Some(criteria(first, operator, second, &formats)?)
            }
        };
        let shows_button = argument(args, 4)
            .map(|value| bool_arg(value, "Range.AutoFilter VisibleDropDown"))
            .transpose()?
            .or_else(|| Some(filter.columns.get(&index)?.shows_button))
            .unwrap_or(true);
        if let Some(look) = look {
            self.in_one_edit(workbook, |runtime| {
                let criteria = Some(runtime.criteria_of_look(workbook, look)?);
                filter
                    .columns
                    .insert(index, FilterColumn::new(criteria, shows_button));
                runtime.put_filter(place, owner, Some(filter))
            })?;
            return Ok(OmValue::Bool(true));
        }
        if criteria.is_none() && shows_button {
            filter.columns.remove(&index);
        } else {
            filter
                .columns
                .insert(index, FilterColumn::new(criteria, shows_button));
        }
        self.put_filter(place, owner, Some(filter))?;
        Ok(OmValue::Bool(true))
    }

    pub(crate) fn dispatch_get_filter(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        part: FilterPart,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let place = Place { workbook, sheet_id };
        let label = format!("{}.{member}", part.name());
        let owner = part.place();
        let filter = self
            .runtime_workbook(workbook)?
            .filter(sheet_id, owner)?
            .ok_or_else(no_filter)?;
        let range = filter.range;
        let is_item =
            matches!(part, FilterPart::Columns(_)) && matches!(member, "Item" | "_Default");
        let is_indexed = matches!(part, FilterPart::Filter(_)) && member == "Filters";
        if is_item || (is_indexed && !args.is_empty()) {
            let [index] = args else {
                return Err(OmError::invalid_argument(
                    "Filters.Item takes one Index argument",
                ));
            };
            let index = position(index, "Filters.Item Index", range.width() as usize)?;
            return Ok(self.filter_object(place, FilterPart::Column(owner, index as u32)));
        }
        no_arguments(&label, args)?;
        match member {
            "Application" => return Ok(OmValue::Object(self.root_application())),
            "Creator" => return Ok(number(XL_CREATOR_CODE)),
            _ => {}
        }
        let unknown = || OmError::unsupported(format!("{label} is not implemented"));
        match part {
            FilterPart::Filter(_) => match member {
                "Range" => Ok(OmValue::Object(
                    self.register_range_handle(workbook, sheet_id, range).0,
                )),
                "FilterMode" => Ok(OmValue::Bool(filter.is_active())),
                "Filters" => Ok(self.filter_object(place, FilterPart::Columns(owner))),
                "Sort" => Ok(self.sort_object(place, SortPart::Sort(owner.into()))),
                "Parent" => match owner {
                    FilterPlace::Table(table) => Ok(self.table_object_of(place, table)),
                    FilterPlace::Worksheet => Ok(OmValue::Object(
                        self.register_worksheet_handle(workbook, sheet_id).0,
                    )),
                },
                _ => Err(unknown()),
            },
            FilterPart::Columns(_) => match member {
                "Count" => Ok(number(range.width())),
                "Parent" => Ok(self.filter_object(place, FilterPart::Filter(owner))),
                _ => Err(unknown()),
            },
            FilterPart::Column(_, index) => {
                let criteria = filter
                    .columns
                    .get(&index)
                    .and_then(|column| column.criteria.clone());
                match member {
                    "On" => return Ok(OmValue::Bool(criteria.is_some())),
                    "Parent" => return Ok(self.filter_object(place, FilterPart::Columns(owner))),
                    "Operator" | "Criteria1" | "Criteria2" | "Count" => {}
                    _ => return Err(unknown()),
                }
                let Some(criteria) = criteria else {
                    return if member == "Operator" {
                        Ok(number(0))
                    } else {
                        Err(OmError::invalid_state(format!(
                            "{label} needs a column with criteria"
                        )))
                    };
                };
                if let Some(look) = self.look_of_criteria(workbook, &criteria)? {
                    return self.look_member(place, (owner, index), look, member);
                }
                let stated = stated_criteria(&criteria)?;
                match member {
                    "Operator" => Ok(number(stated.operator)),
                    "Count" => Ok(number(match (&stated.first, &stated.second) {
                        (OmValue::Array(array), _) => array.values.len() as u32,
                        (_, Some(_)) => 2,
                        _ => 1,
                    })),
                    "Criteria1" if stated.first != OmValue::Empty => Ok(stated.first),
                    "Criteria1" => Err(OmError::unsupported(format!(
                        "{label} of this kind of filter is not implemented"
                    ))),
                    _ => stated.second.ok_or_else(|| {
                        OmError::invalid_state(format!("{label} needs a second criterion"))
                    }),
                }
            }
        }
    }

    pub(crate) fn dispatch_invoke_filter(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        part: FilterPart,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let place = Place { workbook, sheet_id };
        let label = format!("{}.{member}", part.name());
        match (part, member) {
            (FilterPart::Filter(owner), "ShowAllData") => {
                no_arguments(&label, args)?;
                self.show_all_data(place, owner)?;
            }
            (FilterPart::Filter(owner), "ApplyFilter") => {
                no_arguments(&label, args)?;
                self.change_filter(place, owner, |_| Ok(()))?;
            }
            _ => return self.dispatch_get_filter(workbook, sheet_id, part, member, args),
        }
        Ok(OmValue::Empty)
    }

    /// `ListObject.ShowAutoFilter` and `ListObject.ShowAutoFilterDropDown`.
    pub(super) fn show_table_filter(
        &mut self,
        place: Place,
        table: u32,
        shows: Option<bool>,
        buttons: Option<bool>,
    ) -> OmResult<()> {
        let owner = FilterPlace::Table(table);
        let runtime = self.runtime_workbook(place.workbook)?;
        let range = runtime
            .loaded
            .state
            .table(place.sheet_id, table)?
            .filter_range();
        let old = runtime.filter(place.sheet_id, owner)?.cloned();
        if shows == Some(false) {
            return if old.is_some() {
                self.put_filter(place, owner, None)
            } else {
                Ok(())
            };
        }
        if shows.is_some() && old.is_some() {
            return Ok(());
        }
        runtime.ensure_table_has_headers(place.sheet_id, table)?;
        let mut filter = old.unwrap_or_else(|| AutoFilter::new(range));
        if let Some(buttons) = buttons {
            for index in 0..range.width() {
                let column = filter
                    .columns
                    .entry(index)
                    .or_insert_with(|| FilterColumn::new(None, true));
                if column.shows_button != buttons {
                    column.shows_button = buttons;
                    column.source = None;
                }
            }
            filter.columns.retain(|_, column| {
                column.criteria.is_some() || column.source.is_some() || !column.shows_button
            });
        }
        self.put_filter(place, owner, Some(filter))
    }
}

/// The last row and the last column of a range that have content.
fn last_content(worksheet: &WorksheetData, range: Rect) -> Option<(u32, u32)> {
    let filled = worksheet
        .stored_cells(range)
        .into_iter()
        .filter(|(_, cell)| cell.formula.is_some() || cell.value != office_common::CellValue::Blank)
        .map(|(key, _)| key)
        .collect::<BTreeSet<_>>();
    let last_row = filled.last()?.0;
    let last_col = filled.iter().map(|(_, col)| *col).max()?;
    Some((last_row, last_col))
}
