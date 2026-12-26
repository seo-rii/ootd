//! Formula parser methods for engineering, unit conversion, complex-number, base conversion, and matrix functions.

use super::*;

impl<'a, 'b, 'state> FormulaParser<'a, 'b, 'state> {
    pub(super) fn parse_base_text_function(&mut self) -> Result<String, FormulaEvalError> {
        let number = formula_integer_argument(self.parse_comparison()?)?;
        let number = u64::try_from(number).map_err(|_| FormulaEvalError::Num)?;
        if number >= (1_u64 << 53) {
            return Err(FormulaEvalError::Num);
        }
        self.skip_whitespace();
        if !self.consume_char(',') {
            return Err(FormulaEvalError::Unsupported);
        }
        let radix = formula_radix_argument(self.parse_comparison()?)?;
        self.skip_whitespace();
        let min_length = if self.consume_char(')') {
            0
        } else {
            if !self.consume_char(',') {
                return Err(FormulaEvalError::Unsupported);
            }
            let min_length = formula_integer_argument(self.parse_comparison()?)?;
            if !(0..=255).contains(&min_length) {
                return Err(FormulaEvalError::Num);
            }
            self.skip_whitespace();
            if !self.consume_char(')') {
                return Err(FormulaEvalError::Unsupported);
            }
            min_length as usize
        };
        let mut value = number;
        let mut output = String::new();
        loop {
            let digit = (value % u64::from(radix)) as u32;
            output.push(
                char::from_digit(digit, radix)
                    .expect("digit")
                    .to_ascii_uppercase(),
            );
            value /= u64::from(radix);
            if value == 0 {
                break;
            }
        }
        let mut output = output.chars().rev().collect::<String>();
        if output.len() < min_length {
            output = "0".repeat(min_length - output.len()) + output.as_str();
        }
        Ok(output)
    }

    pub(super) fn parse_decimal_engineering_text_function(
        &mut self,
        radix: u32,
        bits: u32,
        max_digits: usize,
    ) -> Result<String, FormulaEvalError> {
        let value = formula_integer_argument(self.parse_comparison()?)?;
        let places = self.parse_optional_engineering_places()?;
        formula_engineering_format(value, radix, bits, max_digits, places)
    }

    pub(super) fn parse_engineering_text_function(
        &mut self,
        source_radix: u32,
        source_bits: u32,
        source_max_digits: usize,
        target_radix: u32,
        target_bits: u32,
        target_max_digits: usize,
    ) -> Result<String, FormulaEvalError> {
        let text = self.parse_text_value_argument()?;
        let value =
            formula_engineering_input(text.as_str(), source_radix, source_bits, source_max_digits)?;
        let places = self.parse_optional_engineering_places()?;
        formula_engineering_format(value, target_radix, target_bits, target_max_digits, places)
    }

    pub(super) fn parse_optional_engineering_places(
        &mut self,
    ) -> Result<Option<usize>, FormulaEvalError> {
        self.skip_whitespace();
        if self.consume_char(')') {
            return Ok(None);
        }
        if !self.consume_char(',') {
            return Err(FormulaEvalError::Unsupported);
        }
        let places = formula_integer_argument(self.parse_comparison()?)?;
        if places < 0 {
            return Err(FormulaEvalError::Num);
        }
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        usize::try_from(places)
            .map(Some)
            .map_err(|_| FormulaEvalError::Num)
    }

    pub(super) fn parse_decimal_function(&mut self) -> Result<f64, FormulaEvalError> {
        let text = self.parse_text_value_argument()?;
        self.skip_whitespace();
        if !self.consume_char(',') {
            return Err(FormulaEvalError::Unsupported);
        }
        let radix = formula_radix_argument(self.parse_comparison()?)?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        let text = text.trim();
        if text.is_empty() || text.len() > 255 {
            return Err(FormulaEvalError::Num);
        }
        let mut total = 0.0_f64;
        for ch in text.chars() {
            let Some(digit) = ch.to_digit(radix) else {
                return Err(FormulaEvalError::Num);
            };
            total = total * radix as f64 + digit as f64;
            if !total.is_finite() {
                return Err(FormulaEvalError::Num);
            }
        }
        Ok(total)
    }

    pub(super) fn parse_engineering_decimal_function(
        &mut self,
        source_radix: u32,
        source_bits: u32,
        source_max_digits: usize,
    ) -> Result<f64, FormulaEvalError> {
        let text = self.parse_text_value_argument()?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        Ok(
            formula_engineering_input(text.as_str(), source_radix, source_bits, source_max_digits)?
                as f64,
        )
    }

    pub(super) fn parse_arabic_function(&mut self) -> Result<f64, FormulaEvalError> {
        let text = self.parse_text_value_argument()?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        let trimmed = text.trim();
        if trimmed.chars().count() > 255 {
            return Err(FormulaEvalError::Value);
        }
        if trimmed.is_empty() {
            return Ok(0.0);
        }
        let (negative, body) = if let Some(body) = trimmed.strip_prefix('-') {
            (true, body)
        } else {
            (false, trimmed)
        };
        if body.is_empty() {
            return Err(FormulaEvalError::Value);
        }
        let roman = body.to_ascii_uppercase();
        let mut total = 0_i64;
        let mut previous = 0_i64;
        for ch in roman.chars().rev() {
            let value = match ch {
                'I' => 1,
                'V' => 5,
                'X' => 10,
                'L' => 50,
                'C' => 100,
                'D' => 500,
                'M' => 1000,
                _ => return Err(FormulaEvalError::Value),
            };
            if value < previous {
                total -= value;
            } else {
                total += value;
                previous = value;
            }
        }
        if total <= 0 {
            return Err(FormulaEvalError::Value);
        }
        let thousands = usize::try_from(total / 1000).map_err(|_| FormulaEvalError::Value)?;
        let suffix_value = total % 1000;
        let prefix = "M".repeat(thousands);
        let mut valid = false;
        for form in 0..=4 {
            let candidate = format!("{prefix}{}", formula_roman_text(suffix_value, form)?);
            if roman == candidate {
                valid = true;
                break;
            }
        }
        if !valid {
            return Err(FormulaEvalError::Value);
        }
        Ok(if negative {
            -(total as f64)
        } else {
            total as f64
        })
    }

    pub(super) fn parse_complex_argument(
        &mut self,
    ) -> Result<FormulaComplexNumber, FormulaEvalError> {
        let text = self.parse_text_value_argument()?;
        formula_complex_from_text(text.as_str())
    }

    pub(super) fn parse_convert_function(&mut self) -> Result<f64, FormulaEvalError> {
        let value = self.parse_comparison()?;
        self.skip_whitespace();
        if !self.consume_char(',') {
            return Err(FormulaEvalError::Unsupported);
        }
        let from_unit = self.parse_convert_unit_argument()?;
        self.skip_whitespace();
        if !self.consume_char(',') {
            return Err(FormulaEvalError::Unsupported);
        }
        let to_unit = self.parse_convert_unit_argument()?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        formula_convert_value(value, from_unit.as_str(), to_unit.as_str())
    }

    pub(super) fn parse_mdeterm_function(&mut self) -> Result<f64, FormulaEvalError> {
        let matrix = self.parse_numeric_matrix_argument()?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        formula_matrix_determinant(matrix)
    }

    pub(super) fn parse_minverse_function(
        &mut self,
    ) -> Result<FormulaArrayResult, FormulaEvalError> {
        let matrix = self.parse_numeric_matrix_argument()?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        formula_matrix_inverse(matrix)
    }

    pub(super) fn parse_mmult_function(&mut self) -> Result<FormulaArrayResult, FormulaEvalError> {
        let left = self.parse_numeric_matrix_argument()?;
        self.skip_whitespace();
        if !self.consume_char(',') {
            return Err(FormulaEvalError::Unsupported);
        }
        let right = self.parse_numeric_matrix_argument()?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        if left[0].len() != right.len() {
            return Err(FormulaEvalError::Value);
        }
        let rows = left.len();
        let cols = right[0].len();
        let mut values = Vec::with_capacity(checked_array_len(rows, cols)?);
        // Accumulate independent output columns together. Each right-hand row
        // is contiguous, so LLVM can vectorize across columns without reordering
        // a single dot product. Bound scratch space even for very wide matrices.
        const BLOCK: usize = 128;
        for row in left {
            for start in (0..cols).step_by(BLOCK) {
                let width = BLOCK.min(cols - start);
                let mut partial = [-0.0_f64; BLOCK];
                let sums = &mut partial[..width];
                for (&x, y) in row.iter().zip(&right) {
                    #[cfg(test)]
                    {
                        self.evaluator.mmult_coefficient_reads += 1;
                    }
                    for (sum, &factor) in sums.iter_mut().zip(&y[start..start + width]) {
                        *sum += x * factor;
                    }
                }
                values.extend(sums.iter().map(|&dot| {
                    if dot.is_finite() {
                        CellValue::Number(dot)
                    } else {
                        CellValue::Error(CellError::Num)
                    }
                }));
            }
        }
        Ok(FormulaArrayResult { rows, cols, values })
    }

    pub(super) fn parse_munit_function(&mut self) -> Result<FormulaArrayResult, FormulaEvalError> {
        let dimension = formula_positive_position_argument(self.parse_comparison()?)?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        let mut values = vec![CellValue::Number(0.0); checked_array_len(dimension, dimension)?];
        for index in 0..dimension {
            values[index * dimension + index] = CellValue::Number(1.0);
        }
        Ok(FormulaArrayResult {
            rows: dimension,
            cols: dimension,
            values,
        })
    }

    /// Matrix inputs must be nonempty rectangles of numbers. Reference functions
    /// such as OFFSET contribute their whole range, including any blank cells.
    fn parse_numeric_matrix_argument(&mut self) -> Result<Vec<Vec<f64>>, FormulaEvalError> {
        let value =
            if let Some(reference) = self.parse_reference_set_before_boundary(&[',', ')'])? {
                let (sheet_id, rect) = reference.single_area()?;
                self.typed_reference_value(sheet_id, rect)?
            } else {
                self.parse_typed_comparison()?
            };
        let array = match value {
            FormulaValueProbe::Array(array) => array,
            FormulaValueProbe::Number(number) => return Ok(vec![vec![number]]),
            FormulaValueProbe::Error(error) => return Err(error),
            _ => return Err(FormulaEvalError::Value),
        };
        if array.rows == 0
            || array.cols == 0
            || checked_array_len(array.rows, array.cols)? != array.values.len()
        {
            return Err(FormulaEvalError::Value);
        }
        array
            .values
            .chunks_exact(array.cols)
            .map(|row| {
                row.iter()
                    .map(|cell| match cell {
                        CellValue::Number(number) => Ok(*number),
                        CellValue::Error(error) => {
                            Err(formula_eval_error_from_cell_error(error.clone()))
                        }
                        _ => Err(FormulaEvalError::Value),
                    })
                    .collect()
            })
            .collect()
    }

    pub(super) fn parse_convert_unit_argument(&mut self) -> Result<String, FormulaEvalError> {
        match self.parse_value_probe_argument()? {
            FormulaValueProbe::Text(value) => Ok(value),
            FormulaValueProbe::Error(error) => Err(error),
            FormulaValueProbe::Blank
            | FormulaValueProbe::Bool(_)
            | FormulaValueProbe::Number(_)
            | FormulaValueProbe::Omitted
            | FormulaValueProbe::Lambda { .. }
            | FormulaValueProbe::Array(_) => Err(FormulaEvalError::Value),
        }
    }
}
