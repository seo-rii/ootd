//! Serial/calendar conversion in the 1900 and 1904 date systems, weekday and workday rules,
//! and date/time text parsing.

use super::*;

/// `DATEVALUE`. Unlike a cell, it takes `Feb. 29th, 2024`.
pub(super) fn formula_datevalue_text(
    context: &CalcContext,
    text: &str,
) -> Result<f64, FormulaEvalError> {
    let mut plain = String::with_capacity(text.len());
    let mut rest = text.trim();
    while let Some(ch) = rest.chars().next() {
        let after = plain.chars().next_back();
        rest = &rest[ch.len_utf8()..];
        if ch == '.' && after.is_some_and(|after| after.is_ascii_alphabetic()) {
            continue;
        }
        plain.push(ch);
        let ordinal = ["st", "nd", "rd", "th"].into_iter().find(|ordinal| {
            let end = rest.get(..2).unwrap_or_default();
            ch.is_ascii_digit() && end.eq_ignore_ascii_case(ordinal)
        });
        if ordinal.is_some() && !rest[2..].starts_with(|ch: char| ch.is_ascii_alphanumeric()) {
            rest = &rest[2..];
        }
    }
    let (serial, _) = entered_text::date_and_time(&plain, context, context.locale())
        .ok_or(FormulaEvalError::Value)?;
    Ok(serial.floor())
}

/// `TIMEVALUE`. Unlike a cell, it takes `2:24PM`.
pub(super) fn formula_timevalue_text(
    context: &CalcContext,
    text: &str,
) -> Result<f64, FormulaEvalError> {
    let text = text.trim();
    let halves = ["AM", "PM"].into_iter();
    let text = halves
        .filter_map(|half| {
            let time = text.get(..text.len().checked_sub(2)?)?;
            let ends_so = text[time.len()..].eq_ignore_ascii_case(half);
            (ends_so && time.ends_with(|ch: char| ch.is_ascii_digit()))
                .then(|| format!("{time} {half}"))
        })
        .next()
        .map_or(std::borrow::Cow::Borrowed(text), std::borrow::Cow::Owned);
    let (serial, _) = entered_text::date_and_time(&text, context, context.locale())
        .ok_or(FormulaEvalError::Value)?;
    Ok(serial.fract())
}

pub(crate) fn formula_date_serial_from_args(
    year: f64,
    month: f64,
    day: f64,
) -> Result<f64, FormulaEvalError> {
    let mut year = formula_integer_argument(year)?;
    let month = formula_integer_argument(month)?;
    let day = formula_integer_argument(day)?;
    if (0..=1899).contains(&year) {
        year += 1900;
    } else if !(1900..=9999).contains(&year) {
        return Err(FormulaEvalError::Num);
    }
    let total_months = year
        .checked_mul(12)
        .and_then(|value| value.checked_add(month - 1))
        .ok_or(FormulaEvalError::Num)?;
    let normalized_year = div_floor(total_months, 12);
    let normalized_month = total_months - normalized_year * 12 + 1;
    // The days count on in serial numbers, which hold a 29 February 1900.
    let first = days_from_civil(normalized_year, normalized_month as u32, 1);
    let serial = (first - days_from_civil(1899, 12, 31))
        .checked_add(i64::from(first >= days_from_civil(1900, 3, 1)))
        .and_then(|serial| serial.checked_add(day - 1))
        .filter(|serial| (0..=2_958_465).contains(serial))
        .ok_or(FormulaEvalError::Num)?;
    Ok(serial as f64)
}

pub(super) fn formula_ymd_from_serial(serial: f64) -> Result<(i64, u32, u32), FormulaEvalError> {
    let serial = formula_serial_integer(serial)?;
    // Excel's calendar starts at 0 January 1900 and has a 29 February in that year.
    match serial {
        0 => return Ok((1900, 1, 0)),
        60 => return Ok((1900, 2, 29)),
        _ => {}
    }
    let base_days = days_from_civil(1899, 12, 31);
    let adjusted_serial = if serial > 60 { serial - 1 } else { serial };
    let days = base_days
        .checked_add(adjusted_serial)
        .ok_or(FormulaEvalError::Num)?;
    let (year, month, day) = civil_from_days(days);
    if !(1900..=9999).contains(&year) {
        return Err(FormulaEvalError::Num);
    }
    Ok((year, month, day))
}

pub(super) fn formula_serial_integer(serial: f64) -> Result<i64, FormulaEvalError> {
    if !serial.is_finite() {
        return Err(FormulaEvalError::Value);
    }
    let serial = serial.floor();
    if serial < 0.0 || serial > i64::MAX as f64 {
        return Err(FormulaEvalError::Num);
    }
    Ok(serial as i64)
}

/// The workbook date system a calculation interprets serials in. Calendar conversions run in the
/// 1900 system; a 1904 serial is the 1900 serial minus 1,462 days, and 1904 serials are never
/// negative.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum DateSystem {
    Excel1900,
    Excel1904,
}

impl DateSystem {
    const EXCEL_1904_OFFSET_DAYS: i64 = 1_462;

    pub(super) fn offset_days(self) -> i64 {
        match self {
            Self::Excel1900 => 0,
            Self::Excel1904 => Self::EXCEL_1904_OFFSET_DAYS,
        }
    }

    /// The 1900-system serial of a whole-day serial in this system.
    pub(super) fn serial_1900(self, serial: i64) -> i64 {
        serial + self.offset_days()
    }

    pub(super) fn ymd(self, serial: f64) -> Result<(i64, u32, u32), FormulaEvalError> {
        if self == Self::Excel1904 && serial.is_finite() && serial < 0.0 {
            return Err(FormulaEvalError::Num);
        }
        formula_ymd_from_serial(serial + self.offset_days() as f64)
    }

    pub(super) fn serial_from_args(
        self,
        year: f64,
        month: f64,
        day: f64,
    ) -> Result<f64, FormulaEvalError> {
        let serial = formula_date_serial_from_args(year, month, day)? - self.offset_days() as f64;
        if serial < 0.0 {
            return Err(FormulaEvalError::Num);
        }
        Ok(serial)
    }

    pub(super) fn edate(self, serial: f64, months: f64) -> Result<f64, FormulaEvalError> {
        let (year, month, day) = self.ymd(serial)?;
        let months = formula_integer_argument(months)?;
        let (target_year, target_month) = normalize_year_month(year, i64::from(month) + months)?;
        let target_day = i64::from(day.min(days_in_excel_month(target_year, target_month)));
        self.serial_from_args(target_year as f64, target_month as f64, target_day as f64)
    }

    pub(super) fn eomonth(self, serial: f64, months: f64) -> Result<f64, FormulaEvalError> {
        let (year, month, _) = self.ymd(serial)?;
        let months = formula_integer_argument(months)?;
        let (target_year, target_month) = normalize_year_month(year, i64::from(month) + months)?;
        let target_day = i64::from(days_in_excel_month(target_year, target_month));
        self.serial_from_args(target_year as f64, target_month as f64, target_day as f64)
    }
}

pub(super) fn formula_weekday_monday0_from_serial(serial: i64) -> i64 {
    // Excel counts weekdays through its 29 February 1900, so 1 January is a Sunday.
    (serial + 5).rem_euclid(7)
}

pub(super) fn formula_standard_weekend_mask() -> [bool; 7] {
    [false, false, false, false, false, true, true]
}

pub(super) fn formula_weekend_mask_from_code(code: i64) -> Result<[bool; 7], FormulaEvalError> {
    match code {
        1 => Ok(formula_standard_weekend_mask()),
        2 => Ok([true, false, false, false, false, false, true]),
        3 => Ok([true, true, false, false, false, false, false]),
        4 => Ok([false, true, true, false, false, false, false]),
        5 => Ok([false, false, true, true, false, false, false]),
        6 => Ok([false, false, false, true, true, false, false]),
        7 => Ok([false, false, false, false, true, true, false]),
        11 => Ok([false, false, false, false, false, false, true]),
        12 => Ok([true, false, false, false, false, false, false]),
        13 => Ok([false, true, false, false, false, false, false]),
        14 => Ok([false, false, true, false, false, false, false]),
        15 => Ok([false, false, false, true, false, false, false]),
        16 => Ok([false, false, false, false, true, false, false]),
        17 => Ok([false, false, false, false, false, true, false]),
        _ => Err(FormulaEvalError::Value),
    }
}

pub(super) fn formula_weekend_mask_from_string(value: &str) -> Result<[bool; 7], FormulaEvalError> {
    if value.chars().count() != 7 {
        return Err(FormulaEvalError::Value);
    }
    let mut mask = [false; 7];
    let mut workday_count = 0_u8;
    for (index, ch) in value.chars().enumerate() {
        mask[index] = match ch {
            '0' => {
                workday_count += 1;
                false
            }
            '1' => true,
            _ => return Err(FormulaEvalError::Value),
        };
    }
    if workday_count == 0 {
        return Err(FormulaEvalError::Value);
    }
    Ok(mask)
}

pub(super) fn formula_is_workday_serial(
    date_system: DateSystem,
    serial: i64,
    holidays: &[i64],
    weekend: &[bool; 7],
) -> bool {
    !weekend[formula_weekday_monday0_from_serial(date_system.serial_1900(serial)) as usize]
        && !holidays.contains(&serial)
}

pub(super) fn formula_networkdays(
    date_system: DateSystem,
    start_serial: i64,
    end_serial: i64,
    holidays: &[i64],
) -> Result<f64, FormulaEvalError> {
    formula_networkdays_with_weekend(
        date_system,
        start_serial,
        end_serial,
        holidays,
        &formula_standard_weekend_mask(),
    )
}

pub(super) fn formula_networkdays_with_weekend(
    date_system: DateSystem,
    start_serial: i64,
    end_serial: i64,
    holidays: &[i64],
    weekend: &[bool; 7],
) -> Result<f64, FormulaEvalError> {
    let (first, last, sign) = if start_serial <= end_serial {
        (start_serial, end_serial, 1.0)
    } else {
        (end_serial, start_serial, -1.0)
    };
    date_system.ymd(first as f64)?;
    date_system.ymd(last as f64)?;
    let mut count = 0_u64;
    for serial in first..=last {
        if formula_is_workday_serial(date_system, serial, holidays, weekend) {
            count += 1;
        }
    }
    Ok(count as f64 * sign)
}

pub(super) fn formula_workday(
    date_system: DateSystem,
    start_serial: i64,
    days: i64,
    holidays: &[i64],
) -> Result<f64, FormulaEvalError> {
    formula_workday_with_weekend(
        date_system,
        start_serial,
        days,
        holidays,
        &formula_standard_weekend_mask(),
    )
}

pub(super) fn formula_workday_with_weekend(
    date_system: DateSystem,
    start_serial: i64,
    days: i64,
    holidays: &[i64],
    weekend: &[bool; 7],
) -> Result<f64, FormulaEvalError> {
    date_system.ymd(start_serial as f64)?;
    let direction = if days < 0 { -1 } else { 1 };
    let mut serial = start_serial;
    let mut remaining = days.unsigned_abs();
    while remaining > 0 {
        serial = serial.checked_add(direction).ok_or(FormulaEvalError::Num)?;
        date_system.ymd(serial as f64)?;
        if formula_is_workday_serial(date_system, serial, holidays, weekend) {
            remaining -= 1;
        }
    }
    Ok(serial as f64)
}

pub(super) fn formula_time_serial_from_args(
    hour: f64,
    minute: f64,
    second: f64,
) -> Result<f64, FormulaEvalError> {
    let hour = formula_time_argument(hour)?;
    let minute = formula_time_argument(minute)?;
    let second = formula_time_argument(second)?;
    let total_seconds = hour
        .checked_mul(3600)
        .and_then(|value| {
            minute
                .checked_mul(60)
                .and_then(|minute| value.checked_add(minute))
        })
        .and_then(|value| value.checked_add(second))
        .ok_or(FormulaEvalError::Num)?;
    Ok((total_seconds.rem_euclid(86_400)) as f64 / 86_400.0)
}

pub(super) fn formula_time_parts_from_serial(
    serial: f64,
) -> Result<(u32, u32, u32), FormulaEvalError> {
    if !serial.is_finite() {
        return Err(FormulaEvalError::Value);
    }
    if serial < 0.0 {
        return Err(FormulaEvalError::Num);
    }
    let fraction = serial - serial.floor();
    let mut total_seconds = (fraction * 86_400.0).round() as i64;
    if total_seconds >= 86_400 {
        total_seconds = 0;
    }
    let hour = total_seconds / 3600;
    let minute = (total_seconds % 3600) / 60;
    let second = total_seconds % 60;
    Ok((hour as u32, minute as u32, second as u32))
}

pub(super) fn formula_time_argument(value: f64) -> Result<i64, FormulaEvalError> {
    let value = formula_integer_argument(value)?;
    if !(0..=32_767).contains(&value) {
        return Err(FormulaEvalError::Num);
    }
    Ok(value)
}

pub(super) fn normalize_year_month(year: i64, month: i64) -> Result<(i64, u32), FormulaEvalError> {
    let total_months = year
        .checked_mul(12)
        .and_then(|value| value.checked_add(month - 1))
        .ok_or(FormulaEvalError::Num)?;
    let normalized_year = div_floor(total_months, 12);
    let normalized_month = (total_months - normalized_year * 12 + 1) as u32;
    if !(1900..=9999).contains(&normalized_year) {
        return Err(FormulaEvalError::Num);
    }
    Ok((normalized_year, normalized_month))
}

pub(super) fn days_in_excel_month(year: i64, month: u32) -> u32 {
    match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 if year == 1900 => 29,
        2 if is_gregorian_leap_year(year) => 29,
        2 => 28,
        _ => 0,
    }
}

pub(super) fn is_gregorian_leap_year(year: i64) -> bool {
    (year % 4 == 0 && year % 100 != 0) || year % 400 == 0
}

pub(crate) fn days_from_civil(year: i64, month: u32, day: u32) -> i64 {
    let year = year - i64::from(month <= 2);
    let era = div_floor(year, 400);
    let year_of_era = year - era * 400;
    let month = i64::from(month);
    let day_of_year = (153 * (month + if month > 2 { -3 } else { 9 }) + 2) / 5 + i64::from(day) - 1;
    let day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    era * 146_097 + day_of_era - 719_468
}

pub(crate) fn civil_from_days(days: i64) -> (i64, u32, u32) {
    let days = days + 719_468;
    let era = div_floor(days, 146_097);
    let day_of_era = days - era * 146_097;
    let year_of_era =
        (day_of_era - day_of_era / 1_460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let mut year = year_of_era + era * 400;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let month_prime = (5 * day_of_year + 2) / 153;
    let day = day_of_year - (153 * month_prime + 2) / 5 + 1;
    let month = month_prime + if month_prime < 10 { 3 } else { -9 };
    year += i64::from(month <= 2);
    (year, month as u32, day as u32)
}
