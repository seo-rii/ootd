//! `NPV`, `IRR`, `MIRR`, `XNPV` and `XIRR`, which take payments from ranges and arrays.

use super::*;

/// The present value of payments at a rate, and how fast it changes with the rate.
fn present_value(payments: &[(f64, f64)], rate: f64) -> Option<(f64, f64)> {
    let factor = 1.0 + rate;
    if factor <= 0.0 || !factor.is_finite() {
        return None;
    }
    let (mut value, mut slope) = (0.0, 0.0);
    for &(time, payment) in payments {
        let discounted = payment / factor.powf(time);
        value += discounted;
        slope -= time * discounted / factor;
    }
    (value.is_finite() && slope.is_finite()).then_some((value, slope))
}

/// Newton's method for the rate at which payments are worth nothing. The best rate is the one
/// after which the steps no longer get smaller.
fn rate_from_guess(payments: &[(f64, f64)], guess: f64, iterations: usize) -> Option<f64> {
    const CLOSE: f64 = 1e-7;
    let mut rate = guess;
    let mut last_step = f64::INFINITY;
    for _ in 0..iterations {
        let (value, slope) = present_value(payments, rate)?;
        if value == 0.0 {
            return Some(rate);
        }
        let step = value / slope;
        if !step.is_finite() {
            return None;
        }
        if last_step <= CLOSE && step.abs() >= last_step {
            return Some(rate);
        }
        rate -= step;
        last_step = step.abs();
        if last_step <= f64::EPSILON * (1.0 + rate.abs()) {
            break;
        }
    }
    (last_step <= CLOSE).then_some(rate)
}

/// Looks for the rate on both sides of a guess, for payments where the steps of Newton's method
/// lead away from it.
fn rate_near_guess(payments: &[(f64, f64)], guess: f64) -> Option<f64> {
    const STEP: f64 = 0.05;
    const STEPS: i32 = 600;
    let at = |position: f64| present_value(payments, position.exp_m1()).map(|(value, _)| value);
    let start = guess.ln_1p();
    let bracket = (0..STEPS).find_map(|number| {
        [f64::from(number), -f64::from(number) - 1.0]
            .into_iter()
            .map(|number| (start + number * STEP, start + (number + 1.0) * STEP))
            .find(|&(low, high)| {
                matches!((at(low), at(high)), (Some(low), Some(high)) if low * high <= 0.0)
            })
    });
    let (mut low, mut high) = bracket?;
    let rises = at(low)? < at(high)?;
    loop {
        let middle = low + (high - low) / 2.0;
        if middle <= low || middle >= high {
            return Some(middle.exp_m1());
        }
        if (at(middle)? < 0.0) == rises {
            low = middle;
        } else {
            high = middle;
        }
    }
}

fn has_both_signs(payments: impl Iterator<Item = f64>) -> bool {
    let (mut positive, mut negative) = (false, false);
    for payment in payments {
        positive |= payment > 0.0;
        negative |= payment < 0.0;
    }
    positive && negative
}

impl FormulaParser<'_, '_, '_> {
    fn require_char(&mut self, expected: char) -> Result<(), FormulaEvalError> {
        self.skip_whitespace();
        if self.consume_char(expected) {
            Ok(())
        } else {
            Err(FormulaEvalError::Unsupported)
        }
    }

    /// The last argument of a call if there is one, and the end of the call.
    fn parse_guess(&mut self) -> Result<f64, FormulaEvalError> {
        self.skip_whitespace();
        let mut guess = 0.1;
        if self.consume_char(',') {
            self.skip_whitespace();
            if self.peek_char() != Some(')') {
                guess = self.parse_comparison()?;
            }
        }
        self.require_char(')')?;
        if guess > -1.0 {
            Ok(guess)
        } else {
            Err(FormulaEvalError::Num)
        }
    }

    /// The numbers of a range or an array in their order, without its other values, or the one
    /// number that an argument gives.
    fn parse_payments(&mut self) -> Result<Vec<f64>, FormulaEvalError> {
        self.skip_whitespace();
        if let Some(reference) = self.parse_reference_set_before_boundary(&[',', ')'])? {
            let mut payments = Vec::new();
            for (sheet_id, rect) in reference.areas() {
                for (_, value) in self.evaluator.range_values(*sheet_id, *rect)?.iter() {
                    match value {
                        CellValue::Number(number) => payments.push(*number),
                        CellValue::Error(error) => {
                            return Err(formula_eval_error_from_cell_error(error.clone()));
                        }
                        _ => {}
                    }
                }
            }
            return Ok(payments);
        }
        self.parse_aggregate_argument()
    }

    /// The numbers of a range or an array of which every value has to be one. An empty cell is 0.
    fn parse_all_numbers(&mut self) -> Result<Vec<f64>, FormulaEvalError> {
        let number = |value: &CellValue| match value {
            CellValue::Number(number) => Ok(*number),
            CellValue::Blank => Ok(0.0),
            CellValue::Error(error) => Err(formula_eval_error_from_cell_error(error.clone())),
            _ => Err(FormulaEvalError::Value),
        };
        self.skip_whitespace();
        if let Some(reference) = self.parse_reference_set_before_boundary(&[',', ')'])? {
            let (sheet_id, rect) = reference.single_area()?;
            let count = rect
                .checked_cell_count_usize()
                .map_err(|_| FormulaEvalError::Num)?;
            let mut numbers = vec![0.0; count];
            for (offset, value) in self.evaluator.range_values(sheet_id, rect)?.iter() {
                numbers[offset as usize] = number(value)?;
            }
            return Ok(numbers);
        }
        formula_array_operand(self.parse_typed_comparison()?)?
            .values
            .iter()
            .map(number)
            .collect()
    }

    /// Payments with the years from the first one, in years of 365 days.
    fn parse_dated_payments(&mut self) -> Result<Vec<(f64, f64)>, FormulaEvalError> {
        let payments = self.parse_all_numbers()?;
        self.require_char(',')?;
        let dates = self.parse_all_numbers()?;
        let dates = dates
            .into_iter()
            .map(|date| {
                let serial = formula_serial_integer(date)?;
                self.evaluator.context.date_system().ymd(serial as f64)?;
                Ok(serial)
            })
            .collect::<Result<Vec<_>, FormulaEvalError>>()
            .map_err(|_| FormulaEvalError::Value)?;
        let first = dates.first().copied().unwrap_or_default();
        if payments.len() != dates.len() || dates.iter().any(|&date| date < first) {
            return Err(FormulaEvalError::Num);
        }
        Ok(dates
            .into_iter()
            .map(|date| (date - first) as f64 / 365.0)
            .zip(payments)
            .collect())
    }

    pub(super) fn parse_npv_function(&mut self) -> Result<f64, FormulaEvalError> {
        let factor = 1.0 + self.parse_comparison()?;
        self.require_char(',')?;
        let mut discount = 1.0;
        let mut total = 0.0;
        loop {
            self.skip_whitespace();
            let start = self.index;
            // Values that are not numbers do not count, errors included.
            let mut payments = Vec::new();
            if let Ok(Some(reference)) = self.parse_reference_set_before_boundary(&[',', ')']) {
                for (sheet_id, rect) in reference.areas() {
                    for (_, value) in self.evaluator.range_values(*sheet_id, *rect)?.iter() {
                        if let CellValue::Number(number) = value {
                            payments.push(*number);
                        }
                    }
                }
            } else {
                self.index = start;
                match self.parse_typed_comparison() {
                    Ok(FormulaValueProbe::Array(array)) => {
                        payments.extend(array.values.iter().filter_map(|value| match value {
                            CellValue::Number(number) => Some(*number),
                            _ => None,
                        }));
                    }
                    Ok(FormulaValueProbe::Number(number)) => payments.push(number),
                    Ok(_) => {}
                    Err(error @ (FormulaEvalError::Unsupported | FormulaEvalError::Circular)) => {
                        return Err(error);
                    }
                    Err(_) => {
                        self.index = start;
                        self.skip_argument()?;
                    }
                }
            }
            for payment in payments {
                discount *= factor;
                if discount == 0.0 {
                    return Err(FormulaEvalError::Div0);
                }
                total += payment / discount;
            }
            self.skip_whitespace();
            if self.consume_char(')') {
                return formula_checked_numeric_result(total);
            }
            self.require_char(',')?;
        }
    }

    pub(super) fn parse_irr_function(&mut self) -> Result<f64, FormulaEvalError> {
        const ITERATIONS: usize = 20;
        let payments = self.parse_payments()?;
        let guess = self.parse_guess()?;
        if !has_both_signs(payments.iter().copied()) {
            return Err(FormulaEvalError::Num);
        }
        let payments: Vec<_> = (0_u32..).map(f64::from).zip(payments).collect();
        rate_from_guess(&payments, guess, ITERATIONS).ok_or(FormulaEvalError::Num)
    }

    pub(super) fn parse_mirr_function(&mut self) -> Result<f64, FormulaEvalError> {
        let payments = self.parse_payments()?;
        self.require_char(',')?;
        let finance = 1.0 + self.parse_comparison()?;
        self.require_char(',')?;
        let reinvest = 1.0 + self.parse_comparison()?;
        self.require_char(')')?;

        let periods = payments.len() as f64 - 1.0;
        let (mut income, mut expense) = (0.0, 0.0);
        for (index, payment) in payments.iter().enumerate() {
            let time = index as f64;
            if *payment > 0.0 {
                income += payment * reinvest.powf(periods - time);
            } else if *payment < 0.0 {
                let factor = finance.powf(time);
                if factor == 0.0 {
                    return Err(FormulaEvalError::Div0);
                }
                expense -= payment / factor;
            }
        }
        if periods < 1.0 || expense == 0.0 {
            return Err(FormulaEvalError::Div0);
        }
        formula_checked_numeric_result((income / expense).powf(1.0 / periods) - 1.0)
    }

    pub(super) fn parse_xnpv_function(&mut self) -> Result<f64, FormulaEvalError> {
        let rate = self.parse_comparison()?;
        self.require_char(',')?;
        let payments = self.parse_dated_payments()?;
        self.require_char(')')?;
        // Excel takes no rate of 0 here, unlike NPV.
        if rate <= 0.0 {
            return Err(FormulaEvalError::Num);
        }
        let (value, _) = present_value(&payments, rate).ok_or(FormulaEvalError::Num)?;
        Ok(value)
    }

    pub(super) fn parse_xirr_function(&mut self) -> Result<f64, FormulaEvalError> {
        const ITERATIONS: usize = 100;
        let payments = self.parse_dated_payments()?;
        let guess = self.parse_guess()?;
        if payments.len() < 2 {
            return Err(FormulaEvalError::NA);
        }
        if !has_both_signs(payments.iter().map(|&(_, payment)| payment))
            || payments.iter().all(|&(time, _)| time == 0.0)
        {
            return Err(FormulaEvalError::Num);
        }
        rate_from_guess(&payments, guess, ITERATIONS)
            .or_else(|| rate_near_guess(&payments, guess))
            .ok_or(FormulaEvalError::Num)
    }
}
