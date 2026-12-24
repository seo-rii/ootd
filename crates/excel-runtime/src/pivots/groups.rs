//! The groups of a field's numbers and dates when the data that they are for changes.

use excel_model::{PivotGroupUnit, PivotValue};
use office_common::{OmError, OmResult};

use super::records::date_of;

/// What the groups by steps of a field are made from.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct Steps {
    pub(super) unit: PivotGroupUnit,
    pub(super) start: f64,
    pub(super) end: f64,
    pub(super) interval: f64,
    /// Whether the ends are dates.
    pub(super) is_date: bool,
    /// Whether some records have nothing to group.
    pub(super) has_blanks: bool,
    /// Whether the field shows the groups of its own values, and not of those of another one.
    pub(super) is_of_itself: bool,
}

/// The ways to write a day that the names of groups can have, which depend on the system of whoever
/// made them.
const DAY_FORMATS: [&str; 17] = [
    "yyyy-mm-dd",
    "m/d/yyyy",
    "dd.mm.yyyy",
    "d.m.yyyy",
    "dd/mm/yyyy",
    "d/m/yyyy",
    "mm/dd/yyyy",
    "yyyy/m/d",
    "yyyy/mm/dd",
    "yyyy.mm.dd",
    "yyyy. mm. dd.",
    "yyyy.mm.dd.",
    "yyyy. m. d.",
    "dd-mm-yyyy",
    "d-m-yyyy",
    "yyyy-m-d",
    "mm/dd/yy",
];

fn day_text(format: &str, serial: f64, is_1904: bool) -> String {
    let (year, month, day) = date_of(serial, is_1904);
    let text = format
        .replace("yyyy", &format!("{year:04}"))
        .replace("yy", &format!("{:02}", year.rem_euclid(100)))
        .replace("mm", &format!("{month:02}"))
        .replace("dd", &format!("{day:02}"));
    text.replace('m', &month.to_string())
        .replace('d', &day.to_string())
}

/// How the names of the groups of one field are written.
#[derive(Debug, Clone, Copy)]
struct Names {
    day_format: &'static str,
    /// Whether groups of numbers end before the next one begins, as those of whole numbers do.
    has_gaps: bool,
    is_1904: bool,
}

impl Names {
    fn end(&self, steps: &Steps, value: f64) -> String {
        if steps.is_date {
            day_text(self.day_format, value, self.is_1904)
        } else {
            value.to_string()
        }
    }

    /// The names of the groups between the first and the last one. `known` are those that they
    /// had, for units whose groups do not depend on the ends.
    fn inner(&self, steps: &Steps, known: &[String]) -> Vec<String> {
        let count = |steps: &Steps| {
            let count = ((steps.end - steps.start) / steps.interval.max(f64::MIN_POSITIVE)).ceil();
            count.clamp(1.0, 1_048_576.0) as u32
        };
        match steps.unit {
            PivotGroupUnit::Years => {
                let year = |serial| date_of(serial, self.is_1904).0;
                let years = year(steps.start)..=year(steps.end);
                years.map(|year| year.to_string()).collect()
            }
            PivotGroupUnit::Number => {
                let step = |number: u32| steps.start + f64::from(number) * steps.interval;
                let names = (0..count(steps)).map(|number| {
                    let next = step(number + 1);
                    let last = if self.has_gaps && next != steps.end {
                        next - 1.0
                    } else {
                        next
                    };
                    format!("{}-{last}", step(number))
                });
                names.collect()
            }
            PivotGroupUnit::Days if steps.interval > 1.0 => {
                let names = (0..count(steps)).map(|number| {
                    let first = steps.start + f64::from(number) * steps.interval;
                    let last = (first + steps.interval - 1.0).min(steps.end);
                    let text = |day| self.end(steps, day);
                    format!("{} - {}", text(first), text(last))
                });
                names.collect()
            }
            _ => known.to_vec(),
        }
    }

    fn all(&self, steps: &Steps, known: &[String]) -> Vec<String> {
        let start = self.end(steps, steps.start);
        let first = match (steps.has_blanks, steps.is_date) {
            (true, false) => format!("<{start} or (blank)"),
            (true, true) if steps.is_of_itself => "(blank)".to_string(),
            _ => format!("<{start}"),
        };
        let mut names = vec![first];
        let inner = known.get(1..known.len().saturating_sub(1));
        names.extend(self.inner(steps, inner.unwrap_or_default()));
        let last = match steps.unit {
            PivotGroupUnit::Number => {
                let count = f64::from(u32::try_from(names.len() - 1).unwrap_or(u32::MAX));
                (steps.start + count * steps.interval).max(steps.end)
            }
            _ => steps.end,
        };
        names.push(format!(">{}", self.end(steps, last)));
        names
    }
}

/// The names of the groups of a field after its steps changed. They are only made where the same
/// rules give the names that it had.
pub(super) fn renamed_groups(
    known: &[PivotValue],
    before: &Steps,
    after: &Steps,
    is_1904: bool,
) -> OmResult<Vec<String>> {
    let names = known.iter().map(|name| match name {
        PivotValue::Text(text) => Some(text.clone()),
        _ => None,
    });
    let names = names.collect::<Option<Vec<_>>>();
    let rules = DAY_FORMATS
        .iter()
        .take(if before.is_date { DAY_FORMATS.len() } else { 1 })
        .flat_map(|day_format| {
            [true, false].map(|has_gaps| Names {
                day_format,
                has_gaps,
                is_1904,
            })
        });
    names
        .and_then(|names| {
            let mut rules = rules;
            let rule = rules.find(|rule| rule.all(before, &names) == names)?;
            Some(rule.all(after, &names))
        })
        .ok_or_else(|| {
            OmError::unsupported(
                "the groups of a pivot table have names that cannot be made for the new data",
            )
        })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn texts(names: &[&str]) -> Vec<PivotValue> {
        let names = names.iter();
        names
            .map(|name| PivotValue::Text((*name).to_string()))
            .collect()
    }

    fn numbers(start: f64, end: f64, interval: f64) -> Steps {
        Steps {
            unit: PivotGroupUnit::Number,
            start,
            end,
            interval,
            is_date: false,
            has_blanks: false,
            is_of_itself: true,
        }
    }

    #[test]
    fn groups_of_numbers_follow_their_ends() {
        let known = texts(&["<10", "10-14", "15-19", "20-25", ">25"]);
        let before = numbers(10.0, 25.0, 5.0);
        let after = Steps {
            has_blanks: true,
            ..numbers(5.0, 17.0, 5.0)
        };
        let names = renamed_groups(&known, &before, &after, false).unwrap();
        assert_eq!(names, ["<5 or (blank)", "5-9", "10-14", "15-19", ">20"]);
        // Steps with parts of whole numbers have no gaps between them.
        let known = texts(&["<0", "0-0.5", "0.5-1", ">1"]);
        let after = numbers(0.5, 1.5, 0.5);
        let names = renamed_groups(&known, &numbers(0.0, 1.0, 0.5), &after, false).unwrap();
        assert_eq!(names, ["<0.5", "0.5-1", "1-1.5", ">1.5"]);
    }

    #[test]
    fn groups_of_dates_keep_the_way_that_days_are_written() {
        let steps = |unit, start, end| Steps {
            unit,
            is_date: true,
            ..numbers(start, end, 1.0)
        };
        let known = texts(&["<16.05.2020", "2020", "2021", ">11.06.2021"]);
        let before = steps(PivotGroupUnit::Years, 43_967.0, 44_358.0);
        let after = steps(PivotGroupUnit::Years, 43_967.0, 44_927.0);
        let names = renamed_groups(&known, &before, &after, false).unwrap();
        assert_eq!(
            names,
            ["<16.05.2020", "2020", "2021", "2022", "2023", ">01.01.2023"]
        );
        let known = texts(&["<5/16/2020", "Q1", "Q2", "Q3", "Q4", ">6/11/2021"]);
        let before = steps(PivotGroupUnit::Quarters, 43_967.0, 44_358.0);
        let after = steps(PivotGroupUnit::Quarters, 43_967.0, 44_927.0);
        let names = renamed_groups(&known, &before, &after, false).unwrap();
        assert_eq!(names, ["<5/16/2020", "Q1", "Q2", "Q3", "Q4", ">1/1/2023"]);
        // Names of another kind are not guessed.
        let known = texts(&["before", "2020", "2021", "after"]);
        assert!(renamed_groups(&known, &before, &after, false).is_err());
    }
}
