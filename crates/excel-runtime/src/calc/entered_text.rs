//! What Excel makes of text that is typed into a cell, or that a program writes there: a number, a
//! date, a time, a logical, or an error, with the number format that Excel then gives the cell.

use super::*;

/// The digits that Excel keeps of a number.
const DIGITS: usize = 15;

const MONTHS: [&str; 12] = [
    "JANUARY",
    "FEBRUARY",
    "MARCH",
    "APRIL",
    "MAY",
    "JUNE",
    "JULY",
    "AUGUST",
    "SEPTEMBER",
    "OCTOBER",
    "NOVEMBER",
    "DECEMBER",
];

/// The value of a cell, and the number format for a cell that has none.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct EnteredValue {
    pub(crate) value: CellValue,
    pub(crate) number_format: Option<&'static str>,
}

impl EnteredValue {
    fn number(value: f64, number_format: Option<&'static str>) -> Self {
        Self {
            value: CellValue::Number(value),
            number_format,
        }
    }
}

/// Reads text that is no formula. Text that is nothing else stays text.
pub(crate) fn entered_value(
    text: &str,
    context: &CalcContext,
    locale: RuntimeLocale,
) -> EnteredValue {
    let body = text.trim();
    let other = |value| EnteredValue {
        value,
        number_format: None,
    };
    if body.eq_ignore_ascii_case("TRUE") {
        return other(CellValue::Bool(true));
    }
    if body.eq_ignore_ascii_case("FALSE") {
        return other(CellValue::Bool(false));
    }
    if body.starts_with('#') {
        let error = CellError::from_lexical(&body.to_ascii_uppercase());
        if !matches!(error, CellError::UnknownLexical(_)) {
            return other(CellValue::Error(error));
        }
    }
    // Nothing that is a number is long, or has no digit.
    if body.len() > 256 || !body.bytes().any(|byte| byte.is_ascii_digit()) {
        return other(CellValue::Text(text.to_string()));
    }
    if let Some((number, format)) = number(body, locale) {
        return EnteredValue::number(number, format);
    }
    match date_and_time(body, context, locale) {
        Some((serial, format)) => EnteredValue::number(serial, Some(format)),
        None => other(CellValue::Text(text.to_string())),
    }
}

/// Digits with at most one decimal separator, digit groups, and an exponent.
struct Digits {
    value: f64,
    has_groups: bool,
    has_decimals: bool,
    has_exponent: bool,
}

fn digits(text: &str, locale: RuntimeLocale) -> Option<Digits> {
    let (mantissa, exponent) = match text.split_once(['e', 'E']) {
        Some((mantissa, exponent)) => {
            let digits = exponent.strip_prefix(['+', '-']).unwrap_or(exponent);
            let is_number = !digits.is_empty() && digits.bytes().all(|byte| byte.is_ascii_digit());
            (mantissa, Some(is_number.then_some(exponent)?))
        }
        None => (text, None),
    };
    let (whole, decimals) = match mantissa.split_once(locale.decimal_separator) {
        Some((whole, decimals)) => (whole, Some(decimals)),
        None => (mantissa, None),
    };
    let mut groups = whole.split(locale.group_separator);
    let first = groups.next().unwrap_or_default();
    let mut number = first.to_string();
    let mut has_groups = false;
    for group in groups {
        if group.len() < 3 || first.is_empty() {
            return None;
        }
        has_groups = true;
        number.push_str(group);
    }
    let decimals = decimals.unwrap_or_default();
    let is_number = |text: &str| text.bytes().all(|byte| byte.is_ascii_digit());
    if number.len() + decimals.len() == 0 || !is_number(&number) || !is_number(decimals) {
        return None;
    }
    let has_decimals = mantissa.contains(locale.decimal_separator);
    number.push('.');
    number.push_str(decimals);
    let mut seen = 0;
    let mut number: String = number
        .chars()
        .map(|digit| {
            let counts = digit != '.' && (seen > 0 || digit != '0');
            seen += usize::from(counts);
            if counts && seen > DIGITS { '0' } else { digit }
        })
        .collect();
    if let Some(exponent) = exponent {
        number.push('e');
        number.push_str(exponent);
    }
    let value = number.parse::<f64>().ok().filter(|value| value.is_finite());
    Some(Digits {
        value: value?,
        has_groups,
        has_decimals,
        has_exponent: exponent.is_some(),
    })
}

/// A number with its sign, currency, percent sign, or fraction, such as `-$1,234.50`, `5%`,
/// `(12)`, or `1 1/2`.
pub(super) fn number(text: &str, locale: RuntimeLocale) -> Option<(f64, Option<&'static str>)> {
    let mut body = text;
    let mut sign = None;
    if let Some(inner) = body
        .strip_prefix('(')
        .and_then(|rest| rest.strip_suffix(')'))
    {
        sign = Some(-1.0);
        body = inner.trim();
    }
    let mut is_currency = false;
    loop {
        let rest = if sign.is_none() && body.starts_with(['+', '-']) {
            sign = Some(if body.starts_with('-') { -1.0 } else { 1.0 });
            &body[1..]
        } else if !is_currency && body.starts_with('$') {
            is_currency = true;
            &body[1..]
        } else {
            break;
        };
        body = rest.trim_start();
    }
    let sign = sign.unwrap_or(1.0);
    let percent = body
        .strip_suffix('%')
        .or_else(|| body.strip_prefix('%'))
        .map(str::trim);
    if let Some(percent) = percent.filter(|_| !is_currency) {
        let number = digits(percent, locale)?;
        let format = if number.has_decimals { "0.00%" } else { "0%" };
        return Some((sign * number.value / 100.0, Some(format)));
    }
    if body.contains('/') {
        let (whole, fraction) = body.split_once(' ').filter(|_| !is_currency)?;
        let (value, format) = fraction_of(fraction.trim_start())?;
        let is_whole = whole.len() <= DIGITS && whole.bytes().all(|byte| byte.is_ascii_digit());
        let whole = is_whole.then(|| whole.parse::<f64>().ok()).flatten()?;
        return Some((sign * (whole + value), Some(format)));
    }
    let number = digits(body, locale)?;
    let format = match (is_currency, number.has_decimals) {
        (true, true) => Some("$#,##0.00_);[Red]($#,##0.00)"),
        (true, false) => Some("$#,##0_);[Red]($#,##0)"),
        _ if number.has_exponent => Some("0.00E+00"),
        (_, true) if number.has_groups => Some("#,##0.00"),
        _ if number.has_groups => Some("#,##0"),
        _ => None,
    };
    Some((sign * number.value, format))
}

fn fraction_of(text: &str) -> Option<(f64, &'static str)> {
    let (over, under) = text.split_once('/')?;
    let part = |text: &str| {
        let is_number = (1..=3).contains(&text.len()) && text.bytes().all(|b| b.is_ascii_digit());
        is_number.then(|| text.parse::<f64>().ok()).flatten()
    };
    let (over, divisor) = (part(over)?, part(under)?);
    if divisor == 0.0 {
        return None;
    }
    let format = match under.len() {
        1 => "# ?/?",
        2 => "# ??/??",
        _ => "# ???/???",
    };
    Some((over / divisor, format))
}

/// A date, a time, or a date with a time after it.
pub(super) fn date_and_time(
    text: &str,
    context: &CalcContext,
    locale: RuntimeLocale,
) -> Option<(f64, &'static str)> {
    if let Some(time) = time(text) {
        return Some(time);
    }
    if let Some(date) = date(text, context, locale) {
        return Some(date);
    }
    text.match_indices(' ').find_map(|(place, _)| {
        let (time, _) = time(text[place..].trim_start())?;
        let (date, _) = date(text[..place].trim_end(), context, locale)?;
        Some((date + time, "m/d/yyyy h:mm"))
    })
}

/// A time such as `13:30`, `1:30:15 PM`, `26:00`, or `1:30.5`, which is a minute and a half.
fn time(text: &str) -> Option<(f64, &'static str)> {
    let (body, afternoon) = match text.rsplit_once(' ') {
        Some((body, half)) => {
            let is_afternoon = match half.to_ascii_uppercase().as_str() {
                "AM" | "A" => false,
                "PM" | "P" => true,
                _ => return None,
            };
            (body.trim_end(), Some(is_afternoon))
        }
        None => (text, None),
    };
    let (body, fraction) = match body.split_once('.') {
        Some((body, fraction)) => (body, Some(fraction)),
        None => (body, None),
    };
    let mut parts = Vec::with_capacity(3);
    for part in body.split(':') {
        if part.is_empty() || part.len() > 4 || !part.bytes().all(|byte| byte.is_ascii_digit()) {
            return None;
        }
        parts.push(part.parse::<f64>().ok()?);
    }
    if parts.len() > 3 || parts[1..].iter().any(|part| *part >= 60.0) {
        return None;
    }
    let mut seconds = 0.0;
    if let Some(fraction) = fraction {
        if parts.len() == 1 || !fraction.bytes().all(|byte| byte.is_ascii_digit()) {
            return None;
        }
        seconds = format!("0.{fraction}0").parse::<f64>().ok()?;
        if parts.len() == 2 {
            parts.insert(0, 0.0);
        }
    }
    let count = parts.len();
    parts.resize(3, 0.0);
    let hours = match afternoon {
        None if count == 1 => return None,
        None => parts[0],
        Some(_) if !(1.0..=12.0).contains(&parts[0]) => return None,
        Some(is_afternoon) => parts[0] % 12.0 + if is_afternoon { 12.0 } else { 0.0 },
    };
    seconds += hours * 3600.0 + parts[1] * 60.0 + parts[2];
    let format = match (count, afternoon) {
        _ if fraction.is_some() => "mm:ss.0",
        _ if hours >= 24.0 => "[h]:mm:ss",
        (3, Some(_)) => "h:mm:ss AM/PM",
        (_, Some(_)) => "h:mm AM/PM",
        (3, None) => "h:mm:ss",
        _ => "h:mm",
    };
    Some((seconds / 86_400.0, format))
}

/// A run of digits, or the number of a month whose name is given.
#[derive(Debug, Clone, Copy)]
enum DatePart {
    /// The number, and how many digits it is written with.
    Number(i64, usize),
    Month(i64),
}

/// The parts of a date with what is between them. A period is that only where it is no decimal
/// separator.
fn date_parts(text: &str, locale: RuntimeLocale) -> Option<Vec<DatePart>> {
    let mut parts = Vec::with_capacity(3);
    let mut rest = text;
    let mut slashes = 0;
    while !rest.is_empty() {
        let first = rest.chars().next()?;
        let end = |is_part: fn(char) -> bool| rest.find(|ch| !is_part(ch)).unwrap_or(rest.len());
        let length;
        if first.is_ascii_digit() {
            length = end(|ch| ch.is_ascii_digit());
            if length > 4 {
                return None;
            }
            parts.push(DatePart::Number(rest[..length].parse().ok()?, length));
        } else if first.is_ascii_alphabetic() {
            length = end(|ch| ch.is_ascii_alphabetic());
            let word = rest[..length].to_ascii_uppercase();
            let word = if word == "SEPT" { "SEP" } else { &word };
            let month = (MONTHS.iter()).position(|month| *month == word || month[..3] == *word)?;
            parts.push(DatePart::Month(month as i64 + 1));
        } else {
            length = first.len_utf8();
            match first {
                '/' | '-' => slashes += 1,
                '.' if locale.decimal_separator != '.' => slashes += 1,
                ' ' | ',' => {}
                _ => return None,
            }
        }
        rest = &rest[length..];
    }
    let has_name = parts.iter().any(|part| matches!(part, DatePart::Month(_)));
    let ends_with_a_part = text.ends_with(|ch: char| ch.is_ascii_alphanumeric());
    let starts_with_a_part = text.starts_with(|ch: char| ch.is_ascii_alphanumeric());
    // Without the name of a month, there is a slash or a hyphen between all parts.
    let is_date = ends_with_a_part
        && starts_with_a_part
        && slashes < parts.len()
        && (has_name || slashes + 1 == parts.len() && !text.contains(','));
    (is_date && matches!(parts.len(), 2 | 3)).then_some(parts)
}

/// The year that one or two digits stand for.
fn full_year(year: i64, digits: usize) -> Option<i64> {
    match digits {
        1 | 2 if year < 30 => Some(year + 2000),
        1 | 2 => Some(year + 1900),
        4 if year >= 1900 => Some(year),
        _ => None,
    }
}

/// A date, of which the year or the day can be missing: `1/31/2024`, `2024-01-31`, `31-Jan-24`,
/// `January 31, 2024`, `1/31`, `Jan 31`, `Jan 2024`, or `1/2024`.
fn date(text: &str, context: &CalcContext, locale: RuntimeLocale) -> Option<(f64, &'static str)> {
    use DatePart::{Month, Number};
    let parts = date_parts(text, locale)?;
    let system = context.date_system();
    let on = |year: i64, month: i64, day: i64| {
        let days = match (year, month) {
            // Excel's calendar has a 29 February in 1900.
            (1900, 2) => 29,
            (_, 1..=12) => i64::from(days_in_excel_month(year, u32::try_from(month).ok()?)),
            _ => return None,
        };
        if !(1..=days).contains(&day) {
            return None;
        }
        (system.serial_from_args(year as f64, month as f64, day as f64)).ok()
    };
    // Without a year it is the current one.
    let this_year = |month, day| {
        let (year, _, _) = system.ymd(context.now_serial().ok()?).ok()?;
        Some((on(year, month, day)?, "d-mmm"))
    };
    let month_of = |month, year, digits| Some((on(full_year(year, digits)?, month, 1)?, "mmm-yy"));
    match parts[..] {
        [Number(year, 4), Number(month, _), Number(day, 1 | 2)] => {
            Some((on(year, month, day)?, "m/d/yyyy"))
        }
        [Number(first, a), Number(second, 1 | 2), Number(third, c)] => {
            let ((year, digits), month, day) = match locale.date_order {
                RuntimeDateOrder::MonthDayYear => ((third, c), first, second),
                RuntimeDateOrder::DayMonthYear => ((third, c), second, first),
                RuntimeDateOrder::YearMonthDay => ((first, a), second, third),
            };
            Some((on(full_year(year, digits)?, month, day)?, "m/d/yyyy"))
        }
        // The year does not come first here: Excel leaves `2019/01` as it is.
        [Number(first, 1 | 2), Number(second, digits)] => {
            let (month, day) = match locale.date_order {
                RuntimeDateOrder::DayMonthYear if digits < 4 => (second, first),
                _ => (first, second),
            };
            this_year(month, day).or_else(|| month_of(first, second, digits))
        }
        [Month(month), Number(day, 1 | 2), Number(year, digits)]
        | [Number(day, 1 | 2), Month(month), Number(year, digits)]
        | [Number(year, digits @ 4), Month(month), Number(day, 1 | 2)] => {
            Some((on(full_year(year, digits)?, month, day)?, "d-mmm-yy"))
        }
        [Month(month), Number(number, digits)] | [Number(number, digits), Month(month)] => {
            if digits <= 2 {
                this_year(month, number).or_else(|| month_of(month, number, digits))
            } else {
                month_of(month, number, digits)
            }
        }
        _ => None,
    }
}
