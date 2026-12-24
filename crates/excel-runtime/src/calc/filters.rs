//! Which rows a filter shows.
//!
//! A list of values selects what the cells show under their number formats. Comparisons are about
//! the values themselves: a number is compared with numbers only, and text with text.

use super::date_time::formula_weekday_monday0_from_serial;

use super::*;
use excel_model::{
    AutoFilter, DateGroup, FilterCondition, FilterCriteria, FilterOperator, WorksheetData,
};
use std::collections::BTreeMap;

/// What a cell of a filtered column is compared by.
struct FilteredCell<'a> {
    value: &'a CellValue,
    shown: String,
}

/// Criteria whose bounds are known.
enum RowTest {
    Values {
        blank: bool,
        texts: BTreeSet<String>,
        dates: Vec<DateGroup>,
    },
    Conditions(Vec<Comparison>, bool),
    AtLeast(f64),
    AtMost(f64),
    Above(f64),
    Below(f64),
    /// From the first number up to the second one, which is outside.
    Within(f64, f64),
    Months(std::ops::RangeInclusive<u32>),
    /// Criteria that no row can meet, such as the largest number among none.
    Nothing,
}

struct Comparison {
    operator: FilterOperator,
    operand: ComparedWith,
}

enum ComparedWith {
    Blank,
    Number(f64, String),
    Text {
        pattern: Vec<FormulaWildcardToken>,
        key: TextKey,
        is_plain: bool,
    },
}

impl CellFormats<'_> {
    /// The rows of a filter's range that meet all its criteria. The bounds that the criteria keep
    /// for readers become those of today's values. For each column whose criteria are about a color
    /// or an icon, `with_looks` has the rows with it.
    pub(crate) fn rows_shown(
        &self,
        worksheet: &WorksheetData,
        filter: &mut AutoFilter,
        with_looks: &BTreeMap<u32, BTreeSet<u32>>,
    ) -> OmResult<BTreeSet<u32>> {
        let Some((first, last)) = worksheet.filterable_rows(filter.range) else {
            return Ok(BTreeSet::new());
        };
        let mut shown = (first..=last).collect::<BTreeSet<_>>();
        for (index, column) in &mut filter.columns {
            let Some(criteria) = &mut column.criteria else {
                continue;
            };
            if let Some(rows) = with_looks.get(index) {
                shown.retain(|row| rows.contains(row));
                continue;
            }
            let col = filter.range.col_first + index;
            let numbers = || {
                (first..=last).filter_map(|row| match worksheet.cells.get(&(row, col))?.value {
                    CellValue::Number(number) => Some(number),
                    _ => None,
                })
            };
            let old = criteria.clone();
            let test = self.row_test(criteria, numbers)?;
            if *criteria != old {
                column.source = None;
            }
            shown.retain(|row| {
                let key = (*row, col);
                let value = worksheet.cells.get(&key).map(|cell| &cell.value);
                test.holds(
                    &FilteredCell {
                        value: value.unwrap_or(&CellValue::Blank),
                        shown: self.text(worksheet, key),
                    },
                    self.context(),
                )
            });
        }
        Ok(shown)
    }

    fn row_test<I: Iterator<Item = f64>>(
        &self,
        criteria: &mut FilterCriteria,
        numbers: impl Fn() -> I,
    ) -> OmResult<RowTest> {
        Ok(match criteria {
            FilterCriteria::Values {
                blank,
                values,
                dates,
            } => RowTest::Values {
                blank: *blank,
                texts: values.iter().map(|value| shown_key(value)).collect(),
                dates: dates.clone(),
            },
            FilterCriteria::Custom { first, second } => {
                let both = second.as_ref().is_none_or(|(_, both)| *both);
                let conditions = std::iter::once(&*first)
                    .chain(second.as_ref().map(|(second, _)| second))
                    .map(Comparison::new)
                    .collect();
                RowTest::Conditions(conditions, both)
            }
            FilterCriteria::Top {
                largest,
                percent,
                count,
                limit,
            } => {
                let mut sorted = numbers().collect::<Vec<_>>();
                sorted.sort_by(f64::total_cmp);
                if *largest {
                    sorted.reverse();
                }
                let count = if *percent {
                    (sorted.len() as f64 * *count / 100.0).floor()
                } else {
                    *count
                };
                let last = (count.max(1.0) as usize).min(sorted.len());
                *limit = last.checked_sub(1).map(|index| sorted[index]);
                match *limit {
                    None => RowTest::Nothing,
                    Some(limit) if *largest => RowTest::AtLeast(limit),
                    Some(limit) => RowTest::AtMost(limit),
                }
            }
            FilterCriteria::Dynamic { kind, low, high } => {
                if matches!(kind.as_str(), "aboveAverage" | "belowAverage") {
                    let count = numbers().count();
                    if count == 0 {
                        return Ok(RowTest::Nothing);
                    }
                    let average = numbers().sum::<f64>() / count as f64;
                    *low = Some(average);
                    return Ok(if kind == "aboveAverage" {
                        RowTest::Above(average)
                    } else {
                        RowTest::Below(average)
                    });
                }
                let test = period(kind, self.context()).ok_or_else(|| {
                    OmError::unsupported(format!("the filter '{kind}' cannot be applied"))
                })?;
                if let RowTest::Within(first, end) = &test {
                    (*low, *high) = (Some(*first), Some(*end));
                }
                test
            }
            FilterCriteria::Color { .. } | FilterCriteria::Icon(_) | FilterCriteria::Unknown => {
                return Err(OmError::unsupported(
                    "the filter has criteria that cannot be applied",
                ));
            }
        })
    }

    /// The number that the text of a criterion stands for.
    pub(crate) fn criterion_number(&self, text: &str) -> Option<f64> {
        numeric_text(text.trim(), self.context())
    }

    /// The parts of a date down to the one with this place, from the year (0) to the second (5).
    pub(crate) fn date_group(&self, serial: f64, level: usize) -> Option<DateGroup> {
        let parts = date_parts(serial, self.context())?;
        let part = |index: usize| (index <= level).then(|| parts[index]);
        Some(DateGroup {
            year: parts[0],
            month: part(1),
            day: part(2),
            hour: part(3),
            minute: part(4),
            second: part(5),
        })
    }
}

/// Shown text as it is compared: without regard to case and to the spaces of number formats.
fn shown_key(text: &str) -> String {
    text.trim().to_lowercase()
}

/// The spaces that some languages put between the thousands of a number. A file keeps the values
/// of a filter as they were shown in the language of its last reader.
fn is_group_space(char: char) -> bool {
    matches!(char, ' ' | '\u{a0}' | '\u{202f}')
}

fn without_groups(text: &str) -> String {
    text.replace(|char| char == ',' || is_group_space(char), "")
}

fn date_parts(serial: f64, context: &CalcContext) -> Option<[u32; 6]> {
    let (hour, minute, second) = formula_time_parts_from_serial(serial).ok()?;
    let (year, month, day) = context.date_system().ymd(serial.floor()).ok()?;
    Some([u32::try_from(year).ok()?, month, day, hour, minute, second])
}

impl CellFormats<'_> {
    /// Whether a date is in a named period, `None` for a name that is not known.
    pub(crate) fn is_in_period(&self, kind: &str, serial: f64) -> Option<bool> {
        let context = self.context();
        match period(kind, context)? {
            RowTest::Months(months) => {
                let date = context.date_system().ymd(serial.floor()).ok();
                Some(date.is_some_and(|(_, month, _)| months.contains(&month)))
            }
            RowTest::Within(first, end) => Some((first..end).contains(&serial)),
            _ => None,
        }
    }
}

/// The dates of a named period around today.
fn period(kind: &str, context: &CalcContext) -> Option<RowTest> {
    let quarter = |number: u32| RowTest::Months(number * 3 - 2..=number * 3);
    let number = |prefix: char| kind.strip_prefix(prefix)?.parse::<u32>().ok();
    if let Some(number) = number('Q').filter(|number| (1..=4).contains(number)) {
        return Some(quarter(number));
    }
    if let Some(number) = number('M').filter(|number| (1..=12).contains(number)) {
        return Some(RowTest::Months(number..=number));
    }
    let dates = context.date_system();
    let today = context.now_serial().ok()?.floor();
    let (year, month, _) = dates.ymd(today).ok()?;
    let (year, month) = (year as f64, f64::from(month));
    let days = |first: f64, count: f64| Some((today + first, today + first + count));
    let months = |first: f64, count: f64| {
        let start = |month: f64| dates.serial_from_args(year, month, 1.0).ok();
        Some((start(first)?, start(first + count)?))
    };
    // Weeks start on Sunday.
    let monday0 = formula_weekday_monday0_from_serial(dates.serial_1900(today as i64));
    let weekday = ((monday0 + 1) % 7) as f64;
    let quarter_start = ((month - 1.0) / 3.0).floor() * 3.0 + 1.0;
    let (first, end) = match kind {
        "today" => days(0.0, 1.0),
        "yesterday" => days(-1.0, 1.0),
        "tomorrow" => days(1.0, 1.0),
        "thisWeek" => days(-weekday, 7.0),
        "lastWeek" => days(-weekday - 7.0, 7.0),
        "nextWeek" => days(-weekday + 7.0, 7.0),
        "thisMonth" => months(month, 1.0),
        "lastMonth" => months(month - 1.0, 1.0),
        "nextMonth" => months(month + 1.0, 1.0),
        "thisQuarter" => months(quarter_start, 3.0),
        "lastQuarter" => months(quarter_start - 3.0, 3.0),
        "nextQuarter" => months(quarter_start + 3.0, 3.0),
        "thisYear" => months(1.0, 12.0),
        "lastYear" => months(-11.0, 12.0),
        "nextYear" => months(13.0, 12.0),
        "yearToDate" => Some((months(1.0, 1.0)?.0, today + 1.0)),
        _ => None,
    }?;
    Some(RowTest::Within(first, end))
}

impl Comparison {
    fn new(condition: &FilterCondition) -> Self {
        let operand = condition.operand.as_str();
        Self {
            operator: condition.operator,
            operand: match operand.trim().parse::<f64>() {
                _ if operand.trim().is_empty() => ComparedWith::Blank,
                Ok(number) if number.is_finite() => {
                    ComparedWith::Number(number, shown_key(operand))
                }
                _ => ComparedWith::Text {
                    pattern: formula_wildcard_tokens(&operand.to_lowercase(), true),
                    key: TextKey::new(operand, false),
                    is_plain: !operand.contains(['*', '?', '~']),
                },
            },
        }
    }

    fn holds(&self, cell: &FilteredCell<'_>) -> bool {
        let is_blank = cell.is_blank();
        let text = cell.value.as_text();
        let equals = || match &self.operand {
            ComparedWith::Blank => is_blank,
            ComparedWith::Number(number, shown) => {
                matches!(cell.value, CellValue::Number(value) if value == number)
                    || shown_key(&cell.shown) == *shown
            }
            ComparedWith::Text {
                pattern, is_plain, ..
            } => {
                // Wildcards find text only.
                let compared = if *is_plain {
                    Some(cell.shown.as_str())
                } else {
                    text
                };
                compared.is_some_and(|text| {
                    let chars = formula_wildcard_chars(&text.to_lowercase(), true);
                    formula_wildcard_tokens_match(pattern, &chars, false)
                })
            }
        };
        let ordering = || match (&self.operand, cell.value) {
            (ComparedWith::Number(number, _), CellValue::Number(value)) => {
                value.partial_cmp(number)
            }
            (ComparedWith::Text { key, .. }, _) if !is_blank => {
                text.map(|text| TextKey::new(text, false).cmp(key))
            }
            _ => None,
        };
        match self.operator {
            FilterOperator::Equal => equals(),
            FilterOperator::NotEqual => !equals(),
            FilterOperator::Less => ordering().is_some_and(Ordering::is_lt),
            FilterOperator::LessOrEqual => ordering().is_some_and(Ordering::is_le),
            FilterOperator::Greater => ordering().is_some_and(Ordering::is_gt),
            FilterOperator::GreaterOrEqual => ordering().is_some_and(Ordering::is_ge),
        }
    }
}

impl FilteredCell<'_> {
    /// Cells without a value, and those with nothing but spaces.
    fn is_blank(&self) -> bool {
        match self.value {
            CellValue::Blank => true,
            value => value.as_text().is_some_and(|text| text.trim().is_empty()),
        }
    }
}

impl RowTest {
    fn holds(&self, cell: &FilteredCell<'_>, context: &CalcContext) -> bool {
        let number = match cell.value {
            CellValue::Number(number) => Some(*number),
            _ => None,
        };
        match self {
            Self::Values {
                blank,
                texts,
                dates,
            } => {
                if cell.is_blank() {
                    return *blank;
                }
                let shown = shown_key(&cell.shown);
                texts.contains(&shown)
                    || (number.is_some()
                        && texts.iter().any(|text| {
                            text.contains(is_group_space)
                                && without_groups(text) == without_groups(&shown)
                        }))
                    || (!dates.is_empty()
                        && number
                            .and_then(|number| date_parts(number, context))
                            .is_some_and(|parts| {
                                dates.iter().any(|date| is_in_group(&parts, date))
                            }))
            }
            Self::Conditions(conditions, both) => {
                if *both {
                    conditions.iter().all(|condition| condition.holds(cell))
                } else {
                    conditions.iter().any(|condition| condition.holds(cell))
                }
            }
            Self::AtLeast(limit) => number.is_some_and(|number| number >= *limit),
            Self::AtMost(limit) => number.is_some_and(|number| number <= *limit),
            Self::Above(average) => number.is_some_and(|number| number > *average),
            Self::Below(average) => number.is_some_and(|number| number < *average),
            Self::Within(first, end) => {
                number.is_some_and(|number| (*first..*end).contains(&number))
            }
            Self::Months(months) => number
                .and_then(|number| date_parts(number, context))
                .is_some_and(|parts| months.contains(&parts[1])),
            Self::Nothing => false,
        }
    }
}

fn is_in_group(parts: &[u32; 6], group: &DateGroup) -> bool {
    [
        Some(group.year),
        group.month,
        group.day,
        group.hour,
        group.minute,
        group.second,
    ]
    .iter()
    .zip(parts)
    .take_while(|(wanted, _)| wanted.is_some())
    .all(|(wanted, part)| *wanted == Some(*part))
}
