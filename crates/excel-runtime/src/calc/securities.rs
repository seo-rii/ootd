//! Bonds, discounted securities, Treasury bills, the depreciation of French accounting, and the
//! day counts of `YEARFRAC` and `DAYS360` that all of them use.

use super::*;

type Outcome<T = f64> = Result<T, FormulaEvalError>;

fn ensure(condition: bool) -> Outcome<()> {
    if condition {
        Ok(())
    } else {
        Err(FormulaEvalError::Num)
    }
}

/// A day of Excel's calendar, or one before it, which has a number below 0.
#[derive(Debug, Clone, Copy)]
struct Day {
    /// The serial number in the 1900 system.
    number: i64,
    year: i64,
    month: u32,
    day: u32,
}

impl Day {
    fn new(number: i64) -> Outcome<Self> {
        let (year, month, day) = if number < 0 {
            civil_from_days(days_from_civil(1899, 12, 31) + number)
        } else {
            formula_ymd_from_serial(number as f64)?
        };
        Ok(Self {
            number,
            year,
            month,
            day,
        })
    }

    fn is_month_end(self) -> bool {
        self.day == days_in_excel_month(self.year, self.month)
    }

    /// The same day some months later or earlier, or the last one of a shorter month.
    fn add_months(self, months: i64) -> Outcome<Self> {
        self.add_months_as(months, false)
    }

    /// As `add_months`, but from the last day of a month to the last one of the other.
    fn add_months_to_end(self, months: i64) -> Outcome<Self> {
        self.add_months_as(months, self.is_month_end())
    }

    fn add_months_as(self, months: i64, to_end: bool) -> Outcome<Self> {
        let total = self.year * 12 + i64::from(self.month) - 1 + months;
        let (year, month) = (total.div_euclid(12), total.rem_euclid(12) as u32 + 1);
        let length = days_in_excel_month(year, month);
        let day = if to_end { length } else { self.day.min(length) };
        let first = days_from_civil(year, month, 1);
        // The numbers count a 29 February 1900.
        let number = first - days_from_civil(1899, 12, 31)
            + i64::from(first >= days_from_civil(1900, 3, 1))
            + i64::from(day)
            - 1;
        Self::new(number)
    }
}

/// How the days and the years between two dates are counted, by the basis of the functions.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum DayCount {
    /// Months of 30 days, as in the United States.
    American,
    Actual,
    ActualBy360,
    ActualBy365,
    /// Months of 30 days, as in Europe.
    European,
}

fn is_leap_year(year: i64) -> bool {
    days_in_excel_month(year, 2) == 29
}

fn days_of_30_day_months(from: Day, to: Day, first_day: u32, last_day: u32) -> i64 {
    (to.year - from.year) * 360
        + (i64::from(to.month) - i64::from(from.month)) * 30
        + i64::from(last_day)
        - i64::from(first_day)
}

fn european_days(from: Day, to: Day) -> i64 {
    days_of_30_day_months(from, to, from.day.min(30), to.day.min(30))
}

impl DayCount {
    /// The days from a date to a later one.
    fn days(self, from: Day, to: Day) -> f64 {
        let days = match self {
            Self::American => {
                let february_end = |day: Day| day.month == 2 && day.is_month_end();
                let (mut first, mut last) = (from.day, to.day);
                if first >= 30 {
                    // The 31st stays the 31st only for a start before the 30th.
                    (first, last) = (30, last.min(30));
                } else if february_end(from) {
                    first = 30;
                    if february_end(to) {
                        last = 30;
                    }
                }
                days_of_30_day_months(from, to, first, last)
            }
            Self::European => european_days(from, to),
            Self::Actual | Self::ActualBy360 | Self::ActualBy365 => to.number - from.number,
        };
        days as f64
    }

    /// The years between two dates, in either order, as `YEARFRAC` gives them.
    fn years(self, from: Day, to: Day) -> f64 {
        let (from, to) = if from.number > to.number {
            (to, from)
        } else {
            (from, to)
        };
        let year = match self {
            Self::American | Self::European | Self::ActualBy360 => 360.0,
            Self::ActualBy365 => 365.0,
            Self::Actual => actual_year_length(from, to),
        };
        self.days(from, to) / year
    }

    /// The days of a coupon period.
    fn period_length(self, from: Day, to: Day, frequency: i64) -> f64 {
        match self {
            Self::Actual => (to.number - from.number) as f64,
            Self::ActualBy365 => 365.0 / frequency as f64,
            Self::American | Self::European | Self::ActualBy360 => 360.0 / frequency as f64,
        }
    }
}

/// The length of a year between two dates. Up to a year apart, it has 366 days if both are in a
/// leap year or a 29 February is between them; further apart, it is the mean of all years that
/// the dates are in.
fn actual_year_length(from: Day, to: Day) -> f64 {
    let anniversary = (to.month, to.day) <= (from.month, from.day);
    if to.year == from.year || (to.year == from.year + 1 && anniversary) {
        let leap = if to.year == from.year {
            is_leap_year(from.year)
        } else {
            (is_leap_year(from.year) && from.month <= 2)
                || (is_leap_year(to.year) && (to.month, to.day) >= (2, 29))
        };
        return if leap { 366.0 } else { 365.0 };
    }
    let years = to.year - from.year + 1;
    let leap_years = (from.year..=to.year)
        .filter(|&year| is_leap_year(year))
        .count();
    365.0 + leap_years as f64 / years as f64
}

/// The arguments of one of these functions. An empty cell is day 0, a date like any other.
struct Arguments<'a> {
    values: &'a [f64],
    system: DateSystem,
}

impl<'a> Arguments<'a> {
    fn new(
        values: &'a [f64],
        system: DateSystem,
        counts: std::ops::RangeInclusive<usize>,
    ) -> Outcome<Self> {
        if !counts.contains(&values.len()) || !values.iter().all(|value| value.is_finite()) {
            return Err(FormulaEvalError::Value);
        }
        Ok(Self { values, system })
    }

    fn number(&self, index: usize) -> f64 {
        self.values.get(index).copied().unwrap_or(0.0)
    }

    fn positive(&self, index: usize) -> Outcome {
        let value = self.number(index);
        ensure(value > 0.0)?;
        Ok(value)
    }

    fn not_negative(&self, index: usize) -> Outcome {
        let value = self.number(index);
        ensure(value >= 0.0)?;
        Ok(value)
    }

    /// A date, or `#NUM!` for a number that is none.
    fn calendar_day(&self, index: usize) -> Outcome<Day> {
        let serial = formula_serial_integer(self.number(index))?;
        ensure(serial >= 0)?;
        Day::new(self.system.serial_1900(serial))
    }

    /// As `calendar_day`, but with `#VALUE!` for what is no date.
    fn day(&self, index: usize) -> Outcome<Day> {
        self.calendar_day(index)
            .map_err(|_| FormulaEvalError::Value)
    }

    fn day_count(&self, index: usize) -> Outcome<DayCount> {
        match self.number(index).trunc() {
            0.0 => Ok(DayCount::American),
            1.0 => Ok(DayCount::Actual),
            2.0 => Ok(DayCount::ActualBy360),
            3.0 => Ok(DayCount::ActualBy365),
            4.0 => Ok(DayCount::European),
            _ => Err(FormulaEvalError::Num),
        }
    }

    fn frequency(&self, index: usize) -> Outcome<i64> {
        match self.number(index).trunc() {
            1.0 => Ok(1),
            2.0 => Ok(2),
            4.0 => Ok(4),
            _ => Err(FormulaEvalError::Num),
        }
    }

    /// The years from the settlement to the maturity, which are the first two arguments.
    fn years_to_maturity(&self, basis: usize) -> Outcome {
        let (settlement, maturity) = (self.day(0)?, self.day(1)?);
        let count = self.day_count(basis)?;
        ensure(settlement.number < maturity.number)?;
        let years = count.years(settlement, maturity);
        ensure(years > 0.0)?;
        Ok(years)
    }
}

pub(super) fn year_fraction(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 2..=3)?;
    let count = arguments.day_count(2)?;
    Ok(count.years(arguments.calendar_day(0)?, arguments.calendar_day(1)?))
}

/// `DAYS360`. The dates are not put into order, so for the American way the days back can be
/// fewer than the days there.
pub(super) fn days360(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 2..=3)?;
    let (from, to) = (arguments.calendar_day(0)?, arguments.calendar_day(1)?);
    let days = if arguments.number(2) != 0.0 {
        european_days(from, to)
    } else {
        let first = if from.is_month_end() { 30 } else { from.day };
        let last = if first == 30 { to.day.min(30) } else { to.day };
        days_of_30_day_months(from, to, first, last)
    };
    Ok(days as f64)
}

/// The coupon period that a settlement is in. Coupons are paid at maturity and every few months
/// before it, always at the end of the month if the maturity is one.
struct Coupons {
    settlement: Day,
    previous: Day,
    next: Day,
    /// The coupons after the settlement.
    number: i64,
    frequency: i64,
    count: DayCount,
}

impl Coupons {
    fn new(settlement: Day, maturity: Day, frequency: i64, count: DayCount) -> Outcome<Self> {
        ensure(settlement.number < maturity.number)?;
        let months = 12 / frequency;
        let coupon = |periods: i64| maturity.add_months_to_end(-periods * months);
        let months_apart = (maturity.year - settlement.year) * 12 + i64::from(maturity.month)
            - i64::from(settlement.month);
        let mut number = (months_apart / months).max(1);
        while coupon(number)?.number > settlement.number {
            number += 1;
        }
        while number > 1 && coupon(number - 1)?.number <= settlement.number {
            number -= 1;
        }
        Ok(Self {
            settlement,
            previous: coupon(number)?,
            next: coupon(number - 1)?,
            number,
            frequency,
            count,
        })
    }

    /// Reads the settlement, the maturity, and the frequency with the basis after it.
    fn of(arguments: &Arguments<'_>, frequency: usize) -> Outcome<Self> {
        Self::new(
            arguments.day(0)?,
            arguments.day(1)?,
            arguments.frequency(frequency)?,
            arguments.day_count(frequency + 1)?,
        )
    }

    fn days(&self) -> f64 {
        self.count
            .period_length(self.previous, self.next, self.frequency)
    }

    fn days_before_settlement(&self) -> f64 {
        self.count.days(self.previous, self.settlement)
    }

    fn days_after_settlement(&self) -> f64 {
        if self.count == DayCount::American {
            self.days() - self.days_before_settlement()
        } else {
            self.count.days(self.settlement, self.next)
        }
    }

    /// The part of the period that is over at the settlement.
    fn elapsed(&self) -> f64 {
        self.days_before_settlement() / self.days()
    }
}

/// What the `COUP…` functions ask for.
#[derive(Clone, Copy)]
pub(super) enum CouponPart {
    DaysBefore,
    Days,
    DaysAfter,
    Next,
    Number,
    Previous,
}

pub(super) fn coupon_part(part: CouponPart, values: &[f64], system: DateSystem) -> Outcome {
    let coupons = Coupons::of(&Arguments::new(values, system, 3..=4)?, 2)?;
    let first_day = system.offset_days();
    Ok(match part {
        // A period that starts before the calendar has no days before its settlement.
        CouponPart::DaysBefore if coupons.previous.number < first_day => 0.0,
        CouponPart::DaysBefore => coupons.days_before_settlement(),
        CouponPart::Days => coupons.days(),
        CouponPart::DaysAfter => coupons.days_after_settlement(),
        CouponPart::Next => (coupons.next.number - first_day) as f64,
        CouponPart::Number => coupons.number as f64,
        CouponPart::Previous => (coupons.previous.number - first_day).max(0) as f64,
    })
}

/// The payments of a bond with regular coupons, for a face value of 100.
struct Bond {
    frequency: f64,
    coupons: i64,
    coupon: f64,
    redemption: f64,
    elapsed: f64,
}

impl Bond {
    fn new(coupons: &Coupons, rate: f64, redemption: f64) -> Self {
        let frequency = coupons.frequency as f64;
        Self {
            frequency,
            coupons: coupons.number,
            coupon: 100.0 * rate / frequency,
            redemption,
            elapsed: coupons.elapsed(),
        }
    }

    fn price(&self, bond_yield: f64) -> f64 {
        let remaining = 1.0 - self.elapsed;
        let accrued = self.coupon * self.elapsed;
        let rate = bond_yield / self.frequency;
        if self.coupons == 1 {
            return (self.redemption + self.coupon) / (1.0 + rate * remaining) - accrued;
        }
        let mut discount = (1.0 + rate).powf(-remaining);
        let mut total = self.coupon * discount;
        for _ in 1..self.coupons {
            discount /= 1.0 + rate;
            total += self.coupon * discount;
        }
        total + self.redemption * discount - accrued
    }

    fn yield_of(&self, price: f64) -> Outcome {
        if self.coupons == 1 {
            let paid = price + self.coupon * self.elapsed;
            return Ok(
                (self.redemption + self.coupon - paid) / paid * self.frequency
                    / (1.0 - self.elapsed),
            );
        }
        solve_yield(|bond_yield| self.price(bond_yield), price, self.frequency)
    }

    /// The Macaulay duration in years.
    fn duration(&self, bond_yield: f64) -> f64 {
        let rate = bond_yield / self.frequency;
        let mut time = 1.0 - self.elapsed;
        let mut discount = (1.0 + rate).powf(-time);
        let (mut value, mut weighted) = (0.0, 0.0);
        for number in 1..=self.coupons {
            let last = if number == self.coupons {
                self.redemption
            } else {
                0.0
            };
            let payment = (self.coupon + last) * discount;
            value += payment;
            weighted += payment * time;
            time += 1.0;
            discount /= 1.0 + rate;
        }
        weighted / value / self.frequency
    }
}

/// Finds the yield of a price, which falls while the yield rises.
fn solve_yield(price_of: impl Fn(f64) -> f64, price: f64, frequency: f64) -> Outcome {
    let mut low = -frequency * (1.0 - 1e-6);
    let mut high = 1.0;
    ensure(price_of(low) >= price)?;
    while price_of(high) > price {
        low = high;
        high *= 2.0;
        ensure(high < 1e12)?;
    }
    loop {
        let middle = low + (high - low) / 2.0;
        if middle <= low || middle >= high {
            return Ok(middle);
        }
        if price_of(middle) > price {
            low = middle;
        } else {
            high = middle;
        }
    }
}

pub(super) fn price(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 6..=7)?;
    let coupons = Coupons::of(&arguments, 5)?;
    let bond = Bond::new(&coupons, arguments.not_negative(2)?, arguments.positive(4)?);
    formula_checked_numeric_result(bond.price(arguments.not_negative(3)?))
}

pub(super) fn yield_of_price(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 6..=7)?;
    let coupons = Coupons::of(&arguments, 5)?;
    let bond = Bond::new(&coupons, arguments.not_negative(2)?, arguments.positive(4)?);
    formula_checked_numeric_result(bond.yield_of(arguments.positive(3)?)?)
}

pub(super) fn duration(modified: bool, values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 5..=6)?;
    let coupons = Coupons::of(&arguments, 4)?;
    let bond = Bond::new(&coupons, arguments.not_negative(2)?, 100.0);
    let bond_yield = arguments.not_negative(3)?;
    let duration = bond.duration(bond_yield);
    formula_checked_numeric_result(if modified {
        duration / (1.0 + bond_yield / bond.frequency)
    } else {
        duration
    })
}

/// A bond whose first period is shorter or longer than the others. Times are in periods.
struct OddFirstBond {
    frequency: f64,
    coupon: f64,
    redemption: f64,
    /// From the issue to the first coupon.
    first_period: f64,
    /// From the issue to the settlement.
    accrued: f64,
    /// From the settlement to the first coupon.
    to_first_coupon: f64,
    /// The coupons after the first.
    coupons: i64,
}

impl OddFirstBond {
    fn new(arguments: &Arguments<'_>) -> Outcome<Self> {
        let (settlement, maturity) = (arguments.day(0)?, arguments.day(1)?);
        let (issue, first_coupon) = (arguments.day(2)?, arguments.day(3)?);
        let rate = arguments.not_negative(4)?;
        let redemption = arguments.positive(6)?;
        let frequency = arguments.frequency(7)?;
        let count = arguments.day_count(8)?;
        ensure(
            issue.number < settlement.number
                && settlement.number < first_coupon.number
                && first_coupon.number < maturity.number,
        )?;
        let months = 12 / frequency;

        // Excel takes the start of each period from the one after it, so that from 31 December it
        // goes to 30 June and to 30 December.
        let (mut first_period, mut accrued) = (0.0, 0.0);
        let mut end = first_coupon;
        while end.number > issue.number {
            let start = end.add_months(-months)?;
            let length = count.period_length(start, end, frequency);
            let from = if start.number >= issue.number {
                // A whole period counts as one even if its days are not the usual ones.
                first_period += 1.0;
                start
            } else {
                first_period += count.days(issue, end) / length;
                issue
            };
            if settlement.number > from.number {
                let to = if settlement.number < end.number {
                    settlement
                } else {
                    end
                };
                accrued += count.days(from, to) / length;
            }
            end = start;
        }

        let coupons = Coupons::new(settlement, first_coupon, frequency, count)?;
        let until_next = match count {
            DayCount::ActualBy360 | DayCount::ActualBy365 => {
                (coupons.next.number - settlement.number) as f64
            }
            _ => coupons.days() - coupons.days_before_settlement(),
        };
        let mut whole_periods = coupons.number - 1;
        if first_period > 1.0 {
            // Excel does so even for a settlement in the last part of a long first period.
            whole_periods = whole_periods.max(1);
        }

        let mut later = 0;
        while maturity.add_months_to_end(-(later + 1) * months)?.number >= first_coupon.number {
            later += 1;
        }
        Ok(Self {
            frequency: frequency as f64,
            coupon: 100.0 * rate / frequency as f64,
            redemption,
            first_period,
            accrued,
            to_first_coupon: whole_periods as f64 + until_next / coupons.days(),
            coupons: later,
        })
    }

    fn price(&self, bond_yield: f64) -> f64 {
        let growth = 1.0 + bond_yield / self.frequency;
        let mut discount = growth.powf(-self.to_first_coupon);
        let mut total = self.coupon * self.first_period * discount;
        for _ in 0..self.coupons {
            discount /= growth;
            total += self.coupon * discount;
        }
        total + self.redemption * discount - self.coupon * self.accrued
    }
}

pub(super) fn odd_first_price(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 8..=9)?;
    let bond = OddFirstBond::new(&arguments)?;
    formula_checked_numeric_result(bond.price(arguments.not_negative(5)?))
}

pub(super) fn odd_first_yield(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 8..=9)?;
    let bond = OddFirstBond::new(&arguments)?;
    solve_yield(
        |bond_yield| bond.price(bond_yield),
        arguments.positive(5)?,
        bond.frequency,
    )
}

/// A bond whose last period is shorter or longer than the others, after the coupon before it.
struct OddLastBond {
    frequency: f64,
    redemption: f64,
    /// The interest from the last coupon to maturity.
    interest: f64,
    /// The interest from the last coupon to the settlement.
    accrued: f64,
    /// The periods from the settlement to maturity.
    periods: f64,
}

impl OddLastBond {
    fn new(arguments: &Arguments<'_>) -> Outcome<Self> {
        let (settlement, maturity) = (arguments.day(0)?, arguments.day(1)?);
        let last_interest = arguments.day(2)?;
        let rate = arguments.not_negative(3)?;
        let redemption = arguments.positive(5)?;
        let frequency = arguments.frequency(6)?;
        let count = arguments.day_count(7)?;
        ensure(last_interest.number < settlement.number && settlement.number < maturity.number)?;
        let months = 12 / frequency;
        let earlier = |one: Day, other: Day| {
            if one.number < other.number {
                one
            } else {
                other
            }
        };
        // Up to maturity, the 31st counts as the 30th for the American way as well.
        let interest_count = match count {
            DayCount::American => DayCount::European,
            count => count,
        };

        let (mut total, mut before, mut after) = (0.0, 0.0, 0.0);
        let mut start = last_interest;
        let mut number = 0;
        while start.number < maturity.number {
            number += 1;
            let end = last_interest.add_months_to_end(number * months)?;
            let length = match count {
                DayCount::American | DayCount::European => 360.0 / frequency as f64,
                _ => (end.number - start.number) as f64,
            };
            let to = earlier(end, maturity);
            total += interest_count.days(start, to) / length;
            if settlement.number > start.number {
                before += count.days(start, earlier(settlement, to)) / length;
            }
            if settlement.number < to.number {
                let from = if settlement.number > start.number {
                    settlement
                } else {
                    start
                };
                after += count.days(from, to) / length;
            }
            start = end;
        }
        let coupon = 100.0 * rate / frequency as f64;
        Ok(Self {
            frequency: frequency as f64,
            redemption,
            interest: coupon * total,
            accrued: coupon * before,
            periods: after,
        })
    }
}

pub(super) fn odd_last_price(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 7..=8)?;
    let bond = OddLastBond::new(&arguments)?;
    let bond_yield = arguments.not_negative(4)?;
    formula_checked_numeric_result(
        (bond.redemption + bond.interest) / (1.0 + bond.periods * bond_yield / bond.frequency)
            - bond.accrued,
    )
}

pub(super) fn odd_last_yield(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 7..=8)?;
    let bond = OddLastBond::new(&arguments)?;
    let paid = arguments.positive(4)? + bond.accrued;
    formula_checked_numeric_result(
        (bond.redemption + bond.interest - paid) / paid * bond.frequency / bond.periods,
    )
}

/// `ACCRINT`: the interest of all periods, and parts of periods, from the issue or the first
/// interest to the settlement. The first interest is where the periods start and end.
pub(super) fn accrued_interest(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 6..=8)?;
    let (issue, first_interest) = (arguments.day(0)?, arguments.day(1)?);
    let settlement = arguments.day(2)?;
    let rate = arguments.positive(3)?;
    let par = arguments.positive(4)?;
    let frequency = arguments.frequency(5)?;
    let count = arguments.day_count(6)?;
    let from_issue = values.len() < 8 || arguments.number(7) != 0.0;
    ensure(issue.number < settlement.number)?;
    let start = if !from_issue && settlement.number > first_interest.number {
        first_interest
    } else {
        issue
    };

    let months = 12 / frequency;
    let boundary = |number: i64| first_interest.add_months_to_end(number * months);
    let mut number = 0;
    while boundary(number)?.number < settlement.number {
        number += 1;
    }
    while boundary(number - 1)?.number >= settlement.number {
        number -= 1;
    }
    let mut periods = 0.0;
    let mut end = settlement;
    while end.number > start.number {
        let (period_start, period_end) = (boundary(number - 1)?, boundary(number)?);
        let from = if period_start.number > start.number {
            period_start
        } else {
            start
        };
        periods += count.days(from, end) / count.period_length(period_start, period_end, frequency);
        end = from;
        number -= 1;
    }
    formula_checked_numeric_result(par * rate / frequency as f64 * periods)
}

pub(super) fn accrued_interest_at_maturity(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 3..=5)?;
    let (issue, settlement) = (arguments.day(0)?, arguments.day(1)?);
    let rate = arguments.positive(2)?;
    let par = if values.len() > 3 {
        arguments.positive(3)?
    } else {
        1000.0
    };
    let count = arguments.day_count(4)?;
    ensure(issue.number < settlement.number)?;
    formula_checked_numeric_result(par * rate * count.years(issue, settlement))
}

pub(super) fn discount_rate(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 4..=5)?;
    let years = arguments.years_to_maturity(4)?;
    let (price, redemption) = (arguments.positive(2)?, arguments.positive(3)?);
    formula_checked_numeric_result((redemption - price) / redemption / years)
}

/// `INTRATE` and `YIELDDISC`.
pub(super) fn simple_yield(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 4..=5)?;
    let years = arguments.years_to_maturity(4)?;
    let (price, redemption) = (arguments.positive(2)?, arguments.positive(3)?);
    formula_checked_numeric_result((redemption - price) / price / years)
}

pub(super) fn discounted_price(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 4..=5)?;
    let years = arguments.years_to_maturity(4)?;
    let (discount, redemption) = (arguments.positive(2)?, arguments.positive(3)?);
    formula_checked_numeric_result(redemption * (1.0 - discount * years))
}

pub(super) fn received(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 4..=5)?;
    let years = arguments.years_to_maturity(4)?;
    let (investment, discount) = (arguments.positive(2)?, arguments.positive(3)?);
    let factor = 1.0 - discount * years;
    ensure(factor > 0.0)?;
    formula_checked_numeric_result(investment / factor)
}

/// The interest of a security that pays it at maturity, for a face value of 1.
struct InterestAtMaturity {
    total: f64,
    /// From the issue to the settlement.
    accrued: f64,
    years_to_maturity: f64,
}

impl InterestAtMaturity {
    fn new(arguments: &Arguments<'_>) -> Outcome<Self> {
        let (settlement, maturity) = (arguments.day(0)?, arguments.day(1)?);
        let issue = arguments.day(2)?;
        let rate = arguments.not_negative(3)?;
        let count = arguments.day_count(5)?;
        ensure(issue.number <= settlement.number && settlement.number < maturity.number)?;
        // The length of the year from the issue to the settlement holds for all of the time.
        let end = if issue.number == settlement.number {
            maturity
        } else {
            settlement
        };
        let year = match count {
            DayCount::Actual => actual_year_length(issue, end),
            DayCount::ActualBy365 => 365.0,
            _ => 360.0,
        };
        let total = count.days(issue, maturity) / year;
        let accrued = count.days(issue, settlement) / year;
        ensure(total > accrued)?;
        Ok(Self {
            total: rate * total,
            accrued: rate * accrued,
            years_to_maturity: total - accrued,
        })
    }
}

pub(super) fn price_at_maturity(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 5..=6)?;
    let interest = InterestAtMaturity::new(&arguments)?;
    let discount = 1.0 + interest.years_to_maturity * arguments.not_negative(4)?;
    formula_checked_numeric_result(100.0 * ((1.0 + interest.total) / discount - interest.accrued))
}

pub(super) fn yield_at_maturity(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 5..=6)?;
    let interest = InterestAtMaturity::new(&arguments)?;
    let paid = arguments.positive(4)? / 100.0 + interest.accrued;
    formula_checked_numeric_result(
        ((1.0 + interest.total) / paid - 1.0) / interest.years_to_maturity,
    )
}

/// The days to the maturity of a Treasury bill, which is at most a year away.
fn treasury_bill_days(arguments: &Arguments<'_>) -> Outcome {
    let (settlement, maturity) = (arguments.day(0)?, arguments.day(1)?);
    ensure(
        settlement.number < maturity.number && maturity.number <= settlement.add_months(12)?.number,
    )?;
    Ok((maturity.number - settlement.number) as f64)
}

pub(super) fn treasury_bill_equivalent(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 3..=3)?;
    let days = treasury_bill_days(&arguments)?;
    let discount = arguments.positive(2)?;
    let price = 1.0 - discount * days / 360.0;
    ensure(price > 0.0)?;
    if days <= 182.0 {
        return formula_checked_numeric_result(365.0 * discount / (360.0 * price));
    }
    // With more than half a year to go, the bill is compared to a bond that pays interest after
    // half a year: price * (1 + y / 2) * (1 + y * (t - 1 / 2)) = 1.
    let time = days / if days == 366.0 { 366.0 } else { 365.0 };
    let root = (time * time - (2.0 * time - 1.0) * (1.0 - 1.0 / price)).sqrt();
    formula_checked_numeric_result(2.0 * (root - time) / (2.0 * time - 1.0))
}

pub(super) fn treasury_bill_price(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 3..=3)?;
    let days = treasury_bill_days(&arguments)?;
    formula_checked_numeric_result(100.0 * (1.0 - arguments.positive(2)? * days / 360.0))
}

pub(super) fn treasury_bill_yield(values: &[f64], system: DateSystem) -> Outcome {
    let arguments = Arguments::new(values, system, 3..=3)?;
    let days = treasury_bill_days(&arguments)?;
    let price = arguments.positive(2)?;
    formula_checked_numeric_result((100.0 - price) / price * 360.0 / days)
}

/// The arguments of `AMORLINC` and `AMORDEGRC`.
struct Asset {
    cost: f64,
    salvage: f64,
    period: f64,
    rate: f64,
    /// The part of the first period that the asset was there.
    first_part: f64,
}

impl Asset {
    fn new(values: &[f64], system: DateSystem) -> Outcome<Self> {
        let arguments = Arguments::new(values, system, 6..=7)?;
        let (purchase, first_end) = (arguments.day(1)?, arguments.day(2)?);
        let count = arguments.day_count(6)?;
        let asset = Self {
            cost: arguments.positive(0)?,
            salvage: arguments.not_negative(3)?,
            period: arguments.number(4).trunc(),
            rate: arguments.positive(5)?,
            first_part: count.years(purchase, first_end),
        };
        // The one basis that Excel does not take here is that of 360 days.
        ensure(
            count != DayCount::ActualBy360
                && purchase.number <= first_end.number
                && asset.salvage <= asset.cost
                && asset.period >= 0.0,
        )?;
        Ok(asset)
    }
}

pub(super) fn linear_depreciation(values: &[f64], system: DateSystem) -> Outcome {
    let asset = Asset::new(values, system)?;
    let total = asset.cost - asset.salvage;
    let regular = asset.cost * asset.rate;
    let first = (regular * asset.first_part).min(total);
    if asset.period == 0.0 {
        return formula_checked_numeric_result(first);
    }
    let before = first + (asset.period - 1.0) * regular;
    formula_checked_numeric_result((total - before).min(regular).max(0.0))
}

/// `AMORDEGRC`. The first depreciation is rounded, and so is each result, but not what the
/// depreciations of the other periods leave of the cost.
pub(super) fn degressive_depreciation(values: &[f64], system: DateSystem) -> Outcome {
    let asset = Asset::new(values, system)?;
    let years = 1.0 / asset.rate;
    let life = if (years - years.round()).abs() < 1e-9 {
        years.round()
    } else {
        years.ceil()
    };
    ensure(life >= 3.0)?;
    let coefficient = if life <= 4.0 {
        1.5
    } else if life <= 6.0 {
        2.0
    } else {
        2.5
    };
    let rate = asset.rate * coefficient;
    let rounded = |value: f64| (value + 0.5).floor();
    let first = rounded(rate * asset.first_part * asset.cost);
    if asset.period == 0.0 {
        return formula_checked_numeric_result(first);
    }
    if asset.period >= life {
        return Ok(0.0);
    }
    let mut value = asset.cost - first;
    let mut period = 1.0;
    loop {
        if value < asset.salvage {
            return Ok(0.0);
        }
        // Half of the rest goes in the last period but one, and all of it in the last.
        let depreciation = if period == life - 1.0 {
            value
        } else if period == life - 2.0 {
            value / 2.0
        } else {
            value * rate
        };
        if period == asset.period {
            return formula_checked_numeric_result(rounded(depreciation));
        }
        value -= depreciation;
        period += 1.0;
    }
}
