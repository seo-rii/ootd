//! Functions that return arrays: filtering, sorting, reshaping, lambda helpers, matrices, and
//! generated sequences. Every array argument may be a range, an array constant, or the result of
//! another expression.

use super::range_values::ValueKey;
use super::*;
use office_common::is_function_value_name;
use std::collections::HashMap;

/// Functions whose results are arrays.
pub(super) const ARRAY_FUNCTION_NAMES: [&str; 32] = [
    "BYCOL",
    "BYROW",
    "CHOOSECOLS",
    "CHOOSEROWS",
    "DROP",
    "EXPAND",
    "FILTER",
    "FREQUENCY",
    "GROUPBY",
    "HSTACK",
    "MAKEARRAY",
    "MAP",
    "MINVERSE",
    "MMULT",
    "MODE.MULT",
    "MUNIT",
    "PIVOTBY",
    "RANDARRAY",
    "REDUCE",
    "SCAN",
    "SEQUENCE",
    "SORT",
    "SORTBY",
    "TAKE",
    "TEXTSPLIT",
    "TOCOL",
    "TOROW",
    "TRANSPOSE",
    "UNIQUE",
    "VSTACK",
    "WRAPCOLS",
    "WRAPROWS",
];

/// The parameters of a function that is given by its name.
const FUNCTION_PARAMETER: &str = "_function_parameter";

/// A function that is given by its name, with this many parameters.
fn named_function(name: &str, parameters: usize) -> (Vec<String>, String) {
    let parameters = (1..=parameters)
        .map(|index| format!("{FUNCTION_PARAMETER}{index}"))
        .collect::<Vec<_>>();
    let body = format!("{name}({})", parameters.join(","));
    (parameters, body)
}

/// The function of this name, if functions can be given by it.
pub(super) fn function_by_name(name: &str) -> Option<FormulaValueProbe> {
    is_function_value_name(name).then(|| {
        let (parameters, body) = named_function(name, 1);
        FormulaValueProbe::Lambda { parameters, body }
    })
}

/// The name of a function that was given by it.
pub(super) fn function_name_of<'a>(parameters: &[String], body: &'a str) -> Option<&'a str> {
    let is_named = parameters
        .first()
        .is_some_and(|parameter| parameter.starts_with(FUNCTION_PARAMETER));
    is_named.then(|| body.split('(').next().unwrap_or(body))
}

/// A function that is given by its name, for a call with this many arguments. Other lambdas stay.
pub(super) fn function_for_arguments(
    parameters: Vec<String>,
    body: String,
    arguments: usize,
) -> (Vec<String>, String) {
    match function_name_of(&parameters, &body) {
        Some(name) => named_function(name, arguments),
        None => (parameters, body),
    }
}

/// The largest array a function returns.
const MAX_ARRAY_CELLS: usize = 1 << 22;

impl FormulaArrayResult {
    /// An array from a function of its rows and columns.
    fn from_fn(
        rows: usize,
        cols: usize,
        value: impl Fn(usize, usize) -> CellValue,
    ) -> Result<Self, FormulaEvalError> {
        check_array_size(rows, cols)?;
        let mut values = Vec::with_capacity(rows * cols);
        for row in 0..rows {
            for col in 0..cols {
                values.push(value(row, col));
            }
        }
        Ok(Self { rows, cols, values })
    }

    pub(super) fn at(&self, row: usize, col: usize) -> &CellValue {
        &self.values[row * self.cols + col]
    }

    pub(super) fn transposed(&self) -> Self {
        let mut values = Vec::with_capacity(self.values.len());
        for col in 0..self.cols {
            values.extend((0..self.rows).map(|row| self.at(row, col).clone()));
        }
        Self {
            rows: self.cols,
            cols: self.rows,
            values,
        }
    }

    /// The rows at `indexes`, in that order.
    pub(super) fn select_rows(&self, indexes: &[usize]) -> Self {
        let mut values = Vec::with_capacity(indexes.len() * self.cols);
        for row in indexes {
            values.extend_from_slice(&self.values[row * self.cols..(row + 1) * self.cols]);
        }
        Self {
            rows: indexes.len(),
            cols: self.cols,
            values,
        }
    }

    /// The columns at `indexes`, in that order.
    pub(super) fn select_cols(&self, indexes: &[usize]) -> Self {
        let mut values = Vec::with_capacity(indexes.len() * self.rows);
        for row in 0..self.rows {
            values.extend(indexes.iter().map(|col| self.at(row, *col).clone()));
        }
        Self {
            rows: self.rows,
            cols: indexes.len(),
            values,
        }
    }

    /// The array as numbers, row by row. Anything but a number is `#VALUE!`.
    pub(super) fn matrix(&self) -> Result<Vec<Vec<f64>>, FormulaEvalError> {
        self.values
            .chunks(self.cols.max(1))
            .map(|row| {
                row.iter()
                    .map(|value| match value {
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

    fn from_matrix(matrix: Vec<Vec<f64>>) -> Self {
        let rows = matrix.len();
        let cols = matrix.first().map_or(0, Vec::len);
        Self {
            rows,
            cols,
            values: matrix
                .into_iter()
                .flatten()
                .map(CellValue::Number)
                .collect(),
        }
    }
}

pub(super) fn check_array_size(rows: usize, cols: usize) -> Result<(), FormulaEvalError> {
    if rows.saturating_mul(cols) > MAX_ARRAY_CELLS {
        // Excel has no room for it either, or the saved value stays.
        return Err(FormulaEvalError::Unsupported);
    }
    if rows == 0 || cols == 0 {
        return Err(FormulaEvalError::Calc);
    }
    Ok(())
}

/// A value as an array: a single value is an array of one element, and an error stays an error.
pub(super) fn formula_array_operand(
    value: FormulaValueProbe,
) -> Result<FormulaArrayResult, FormulaEvalError> {
    match value {
        FormulaValueProbe::Array(array) => Ok(array),
        FormulaValueProbe::Error(error) => Err(error),
        value => formula_cell_value_from_probe(value)
            .map(FormulaArrayResult::single)
            .ok_or(FormulaEvalError::Value),
    }
}

/// The order `SORT` puts values in: numbers, text without regard to case, logicals, and errors.
fn sort_ordering(left: &CellValue, right: &CellValue) -> Ordering {
    let rank = |value: &CellValue| match value {
        CellValue::Number(_) => 0,
        CellValue::Text(_) | CellValue::IsoDateTime(_) | CellValue::RichText(_) => 1,
        CellValue::Bool(_) => 2,
        CellValue::Error(_) => 3,
        CellValue::Blank => 4,
    };
    match (left, right) {
        (CellValue::Number(left), CellValue::Number(right)) => left.total_cmp(right),
        (CellValue::Bool(left), CellValue::Bool(right)) => left.cmp(right),
        _ if rank(left) == 1 && rank(right) == 1 => left
            .as_text()
            .unwrap_or_default()
            .to_lowercase()
            .cmp(&right.as_text().unwrap_or_default().to_lowercase()),
        _ => rank(left).cmp(&rank(right)),
    }
}

/// The positions of `count` records in the order of their keys. Equal records keep their order,
/// and blanks stay last in either direction.
pub(super) fn sorted_positions(count: usize, keys: &[(Vec<CellValue>, bool)]) -> Vec<usize> {
    let mut positions = (0..count).collect::<Vec<_>>();
    positions.sort_by(|left, right| {
        for (key, descending) in keys {
            let (left, right) = (&key[*left], &key[*right]);
            let ordering = sort_ordering(left, right);
            let blank = matches!(left, CellValue::Blank) || matches!(right, CellValue::Blank);
            let ordering = if *descending && !blank {
                ordering.reverse()
            } else {
                ordering
            };
            if ordering.is_ne() {
                return ordering;
            }
        }
        Ordering::Equal
    });
    positions
}

/// The positions of records to keep: the first of each distinct one, or with `exactly_once` those
/// that have no equal.
fn unique_positions(records: &FormulaArrayResult, exactly_once: bool) -> Vec<usize> {
    let mut seen = HashMap::<Vec<Option<ValueKey>>, (usize, usize)>::new();
    for (position, record) in records.values.chunks(records.cols.max(1)).enumerate() {
        let key = record.iter().map(ValueKey::exact).collect();
        seen.entry(key).or_insert((position, 0)).1 += 1;
    }
    let mut positions = seen
        .into_values()
        .filter(|(_, count)| !exactly_once || *count == 1)
        .map(|(position, _)| position)
        .collect::<Vec<_>>();
    positions.sort_unstable();
    positions
}

/// Stacks arrays side by side, filling the rows a shorter one lacks with `#N/A`.
fn stack_columns(arrays: &[FormulaArrayResult]) -> Result<FormulaArrayResult, FormulaEvalError> {
    let rows = arrays.iter().map(|array| array.rows).max().unwrap_or(0);
    let cols = arrays.iter().map(|array| array.cols).sum();
    check_array_size(rows, cols)?;
    let mut values = Vec::with_capacity(rows * cols);
    for row in 0..rows {
        for array in arrays {
            if row < array.rows {
                values.extend_from_slice(&array.values[row * array.cols..(row + 1) * array.cols]);
            } else {
                values.extend(std::iter::repeat_n(
                    CellValue::Error(CellError::NA),
                    array.cols,
                ));
            }
        }
    }
    Ok(FormulaArrayResult { rows, cols, values })
}

/// How many values fall in each bin of `FREQUENCY`, in the order of the bins, and above the last.
fn frequency_counts(data: &[f64], bins: &[f64]) -> FormulaArrayResult {
    let mut order = (0..bins.len()).collect::<Vec<_>>();
    order.sort_by(|left, right| bins[*left].total_cmp(&bins[*right]));
    let mut counts = vec![0_u64; bins.len() + 1];
    for value in data {
        // The first bin in order that is not below the value; a repeated bin counts nothing.
        let position = order.partition_point(|bin| bins[*bin] < *value);
        counts[order.get(position).copied().unwrap_or(bins.len())] += 1;
    }
    FormulaArrayResult {
        rows: counts.len(),
        cols: 1,
        values: counts
            .into_iter()
            .map(|count| CellValue::Number(count as f64))
            .collect(),
    }
}

/// Splits text at the earliest, longest delimiter each time.
fn split_text(text: &str, delimiters: &[String], case_insensitive: bool) -> Vec<String> {
    let mut matches = delimiters
        .iter()
        .flat_map(|delimiter| formula_text_delimiter_matches(text, delimiter, case_insensitive))
        .collect::<Vec<_>>();
    matches.sort_by(|left, right| left.0.cmp(&right.0).then(right.1.cmp(&left.1)));
    let mut parts = Vec::new();
    let mut start = 0;
    for (match_start, match_end) in matches {
        if match_start >= start {
            parts.push(text[start..match_start].to_string());
            start = match_end;
        }
    }
    parts.push(text[start..].to_string());
    parts
}

impl<'a, 'b, 'state> FormulaParser<'a, 'b, 'state> {
    /// The remaining arguments of a call as values, with `Omitted` for an empty one. Arguments
    /// that `takes_array` selects read ranges as arrays in every formula.
    pub(super) fn parse_call_arguments(
        &mut self,
        takes_array: impl Fn(usize) -> bool,
    ) -> Result<Vec<FormulaValueProbe>, FormulaEvalError> {
        let arguments = self.call_arguments(self.index)?;
        let mut values = Vec::with_capacity(arguments.spans.len());
        for (index, span) in arguments.spans.iter().enumerate() {
            if span.is_empty() {
                values.push(FormulaValueProbe::Omitted);
                continue;
            }
            self.index = span.start;
            let arrays = self.evaluator.range_operands_are_arrays;
            self.evaluator.range_operands_are_arrays |= takes_array(index);
            let value = self.parse_value_probe_argument();
            self.evaluator.range_operands_are_arrays = arrays;
            values.push(value?);
            self.skip_whitespace();
            if self.index != span.end {
                return Err(FormulaEvalError::Unsupported);
            }
        }
        self.index = arguments.end;
        Ok(values)
    }

    /// A numeric argument, or `default` when it is omitted.
    pub(super) fn number_or(
        &self,
        arguments: &[FormulaValueProbe],
        index: usize,
        default: f64,
    ) -> Result<f64, FormulaEvalError> {
        match arguments.get(index) {
            None | Some(FormulaValueProbe::Omitted) => Ok(default),
            Some(value) => self.typed_number(value.clone()),
        }
    }

    fn integer_or(
        &self,
        arguments: &[FormulaValueProbe],
        index: usize,
        default: i64,
    ) -> Result<i64, FormulaEvalError> {
        formula_integer_argument(self.number_or(arguments, index, default as f64)?)
    }

    pub(super) fn flag(
        &self,
        arguments: &[FormulaValueProbe],
        index: usize,
    ) -> Result<bool, FormulaEvalError> {
        Ok(self.number_or(arguments, index, 0.0)? != 0.0)
    }

    /// The value that fills cells an array does not reach.
    fn padding(
        arguments: &[FormulaValueProbe],
        index: usize,
    ) -> Result<CellValue, FormulaEvalError> {
        match arguments.get(index) {
            None | Some(FormulaValueProbe::Omitted) => Ok(CellValue::Error(CellError::NA)),
            Some(value) => formula_cell_value_from_probe(formula_first_element(value.clone()))
                .ok_or(FormulaEvalError::Value),
        }
    }

    /// Every number of an argument that may be an array of them.
    pub(super) fn numbers(&self, value: &FormulaValueProbe) -> Result<Vec<f64>, FormulaEvalError> {
        match value {
            FormulaValueProbe::Omitted => Ok(Vec::new()),
            value => formula_array_operand(value.clone())?
                .values
                .into_iter()
                .map(|value| self.typed_number(formula_value_probe_from_cell_value(value)))
                .collect(),
        }
    }

    /// The positions that one-based indexes select, counting from the end when negative.
    fn selected_positions(
        &self,
        indexes: &[FormulaValueProbe],
        size: usize,
    ) -> Result<Vec<usize>, FormulaEvalError> {
        let mut positions = Vec::new();
        for index in indexes {
            for number in self.numbers(index)? {
                let index = formula_integer_argument(number)?;
                if index == 0 || index.unsigned_abs() > size as u64 {
                    return Err(FormulaEvalError::Value);
                }
                positions.push(if index > 0 {
                    index as usize - 1
                } else {
                    size - index.unsigned_abs() as usize
                });
            }
        }
        Ok(positions)
    }

    /// A function by its name, where an argument is nothing else.
    pub(super) fn lambda_function_name(&mut self, name: &str) -> Option<FormulaValueProbe> {
        self.skip_whitespace();
        matches!(self.peek_char(), Some(',' | ')'))
            .then(|| function_by_name(name))
            .flatten()
    }

    /// Calls a lambda whose result is one element of an array.
    pub(super) fn lambda_element(
        &mut self,
        lambda: &FormulaValueProbe,
        arguments: Vec<FormulaValueProbe>,
    ) -> Result<CellValue, FormulaEvalError> {
        let value = match self.evaluate_lambda_value(lambda.clone(), arguments) {
            Ok(value) => value,
            Err(FormulaEvalError::Unsupported) => return Err(FormulaEvalError::Unsupported),
            Err(error) => FormulaValueProbe::Error(error),
        };
        Ok(match value {
            // A lambda that returns more than one value has no place in one cell.
            FormulaValueProbe::Array(array) if array.values.len() > 1 => {
                CellValue::Error(CellError::Calc)
            }
            value => formula_cell_value_from_probe(formula_first_element(value))
                .unwrap_or(CellValue::Error(CellError::Calc)),
        })
    }

    /// An array-returning function, in upper case, whose `(` is consumed.
    pub(super) fn parse_array_function(
        &mut self,
        name: &str,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        match name {
            "GROUPBY" | "PIVOTBY" => return self.parse_grouping_function(name == "PIVOTBY"),
            "MODE.MULT" => return self.parse_modes(),
            _ => {}
        }
        let arguments = match name {
            "SEQUENCE" | "RANDARRAY" | "MUNIT" | "MAKEARRAY" => {
                self.parse_call_arguments(|_| false)?
            }
            "REDUCE" | "SCAN" => self.parse_call_arguments(|index| index == 1)?,
            "TAKE" | "DROP" | "EXPAND" | "WRAPROWS" | "WRAPCOLS" | "TOCOL" | "TOROW" | "UNIQUE"
            | "BYROW" | "BYCOL" => self.parse_call_arguments(|index| index == 0)?,
            "TEXTSPLIT" => self.parse_call_arguments(|index| matches!(index, 1 | 2))?,
            _ => self.parse_call_arguments(|_| true)?,
        };
        let required = match name {
            "RANDARRAY" => 0,
            "MAP" | "BYROW" | "BYCOL" | "FILTER" | "SORTBY" | "FREQUENCY" | "MMULT" | "TAKE"
            | "DROP" | "EXPAND" | "WRAPROWS" | "WRAPCOLS" | "CHOOSECOLS" | "CHOOSEROWS"
            | "TEXTSPLIT" => 2,
            "MAKEARRAY" | "REDUCE" | "SCAN" => 3,
            _ => 1,
        };
        if arguments.len() < required {
            return Err(FormulaEvalError::Unsupported);
        }
        match name {
            "REDUCE" | "SCAN" => return self.fold_array(name == "SCAN", &arguments),
            "SEQUENCE" => return self.sequence(&arguments).map(FormulaValueProbe::Array),
            "RANDARRAY" => return self.random_array(&arguments).map(FormulaValueProbe::Array),
            "MUNIT" => {
                let size = self.integer_or(&arguments, 0, 0)?;
                if size < 1 {
                    return Err(FormulaEvalError::Value);
                }
                let size = size as usize;
                return FormulaArrayResult::from_fn(size, size, |row, col| {
                    CellValue::Number(f64::from(u8::from(row == col)))
                })
                .map(FormulaValueProbe::Array);
            }
            "MAKEARRAY" => {
                let rows = self.integer_or(&arguments, 0, 0)?;
                let cols = self.integer_or(&arguments, 1, 0)?;
                if rows < 1 || cols < 1 {
                    return Err(FormulaEvalError::Value);
                }
                let (rows, cols) = (rows as usize, cols as usize);
                check_array_size(rows, cols)?;
                let mut values = Vec::with_capacity(rows * cols);
                for row in 1..=rows {
                    for col in 1..=cols {
                        values.push(self.lambda_element(
                            &arguments[2],
                            vec![
                                FormulaValueProbe::Number(row as f64),
                                FormulaValueProbe::Number(col as f64),
                            ],
                        )?);
                    }
                }
                return Ok(FormulaValueProbe::Array(FormulaArrayResult {
                    rows,
                    cols,
                    values,
                }));
            }
            "MAP" => return self.map_arrays(&arguments).map(FormulaValueProbe::Array),
            "TEXTSPLIT" => {
                return self
                    .split_into_array(&arguments)
                    .map(FormulaValueProbe::Array);
            }
            "FREQUENCY" => {
                let numbers = |value: &FormulaValueProbe| -> Result<Vec<f64>, FormulaEvalError> {
                    let mut numbers = Vec::new();
                    for value in formula_array_operand(value.clone())?.values {
                        match value {
                            CellValue::Number(number) => numbers.push(number),
                            CellValue::Error(error) => {
                                return Err(formula_eval_error_from_cell_error(error));
                            }
                            _ => {}
                        }
                    }
                    Ok(numbers)
                };
                return Ok(FormulaValueProbe::Array(frequency_counts(
                    &numbers(&arguments[0])?,
                    &numbers(&arguments[1])?,
                )));
            }
            _ => {}
        }

        let source = formula_array_operand(arguments[0].clone())?;
        Ok(FormulaValueProbe::Array(match name {
            "TRANSPOSE" => source.transposed(),
            "MINVERSE" => {
                FormulaArrayResult::from_matrix(formula_matrix_inverse(source.matrix()?)?)
            }
            "MMULT" => {
                let right = formula_array_operand(arguments[1].clone())?;
                FormulaArrayResult::from_matrix(formula_matrix_product(
                    &source.matrix()?,
                    &right.matrix()?,
                )?)
            }
            "HSTACK" | "VSTACK" => {
                let by_row = name == "VSTACK";
                let mut arrays = Vec::with_capacity(arguments.len());
                for argument in arguments {
                    let array = match argument {
                        FormulaValueProbe::Error(error) => FormulaArrayResult::single(
                            error.into_cell_value().ok_or(FormulaEvalError::Value)?,
                        ),
                        argument => formula_array_operand(argument)?,
                    };
                    arrays.push(if by_row { array.transposed() } else { array });
                }
                let stacked = stack_columns(&arrays)?;
                if by_row {
                    stacked.transposed()
                } else {
                    stacked
                }
            }
            "CHOOSECOLS" => {
                source.select_cols(&self.selected_positions(&arguments[1..], source.cols)?)
            }
            "CHOOSEROWS" => {
                source.select_rows(&self.selected_positions(&arguments[1..], source.rows)?)
            }
            "TAKE" | "DROP" => {
                let kept = |size: usize, count: Option<i64>| -> Result<_, FormulaEvalError> {
                    let Some(count) = count else {
                        return Ok(0..size);
                    };
                    let length = count.unsigned_abs().min(size as u64) as usize;
                    let range = match (name == "TAKE", count >= 0) {
                        (true, true) => 0..length,
                        (true, false) => size - length..size,
                        (false, true) => length..size,
                        (false, false) => 0..size - length,
                    };
                    if range.is_empty() {
                        return Err(FormulaEvalError::Calc);
                    }
                    Ok(range)
                };
                let count = |index: usize| match arguments.get(index) {
                    None | Some(FormulaValueProbe::Omitted) => Ok(None),
                    Some(_) => self.integer_or(&arguments, index, 0).map(Some),
                };
                let rows = kept(source.rows, count(1)?)?.collect::<Vec<_>>();
                let cols = kept(source.cols, count(2)?)?.collect::<Vec<_>>();
                source.select_rows(&rows).select_cols(&cols)
            }
            "EXPAND" => {
                let rows = self.integer_or(&arguments, 1, source.rows as i64)?;
                let cols = self.integer_or(&arguments, 2, source.cols as i64)?;
                if rows < source.rows as i64 || cols < source.cols as i64 {
                    return Err(FormulaEvalError::Value);
                }
                let pad = Self::padding(&arguments, 3)?;
                FormulaArrayResult::from_fn(rows as usize, cols as usize, |row, col| {
                    if row < source.rows && col < source.cols {
                        source.at(row, col).clone()
                    } else {
                        pad.clone()
                    }
                })?
            }
            "TOCOL" | "TOROW" => {
                let ignore = self.integer_or(&arguments, 1, 0)?;
                if !(0..=3).contains(&ignore) {
                    return Err(FormulaEvalError::Value);
                }
                let scanned = if self.flag(&arguments, 2)? {
                    source.transposed()
                } else {
                    source
                };
                let values = scanned
                    .values
                    .into_iter()
                    .filter(|value| {
                        !(ignore & 1 != 0 && matches!(value, CellValue::Blank)
                            || ignore & 2 != 0 && matches!(value, CellValue::Error(_)))
                    })
                    .collect::<Vec<_>>();
                let count = values.len();
                check_array_size(count, 1)?;
                let (rows, cols) = if name == "TOCOL" {
                    (count, 1)
                } else {
                    (1, count)
                };
                FormulaArrayResult { rows, cols, values }
            }
            "WRAPROWS" | "WRAPCOLS" => {
                if source.rows > 1 && source.cols > 1 {
                    return Err(FormulaEvalError::Value);
                }
                let width = self.integer_or(&arguments, 1, 0)?;
                if width < 1 {
                    return Err(FormulaEvalError::Num);
                }
                let width = width as usize;
                let pad = Self::padding(&arguments, 2)?;
                let wrapped = FormulaArrayResult::from_fn(
                    source.values.len().div_ceil(width),
                    width,
                    |row, col| source.values.get(row * width + col).unwrap_or(&pad).clone(),
                )?;
                if name == "WRAPCOLS" {
                    wrapped.transposed()
                } else {
                    wrapped
                }
            }
            "UNIQUE" => {
                let by_column = self.flag(&arguments, 1)?;
                let records = if by_column {
                    source.transposed()
                } else {
                    source
                };
                let positions = unique_positions(&records, self.flag(&arguments, 2)?);
                if positions.is_empty() {
                    return Err(FormulaEvalError::Calc);
                }
                let unique = records.select_rows(&positions);
                if by_column {
                    unique.transposed()
                } else {
                    unique
                }
            }
            "FILTER" => return self.filter_array(source, &arguments),
            "SORT" => {
                let by_column = self.flag(&arguments, 3)?;
                let records = if by_column {
                    source.transposed()
                } else {
                    source
                };
                let indexes = match arguments.get(1) {
                    None | Some(FormulaValueProbe::Omitted) => vec![1.0],
                    Some(index) => self.numbers(index)?,
                };
                let orders = match arguments.get(2) {
                    None | Some(FormulaValueProbe::Omitted) => vec![1.0],
                    Some(order) => self.numbers(order)?,
                };
                let mut keys = Vec::with_capacity(indexes.len());
                for (position, index) in indexes.iter().enumerate() {
                    let index = formula_integer_argument(*index)?;
                    if index < 1 || index as usize > records.cols {
                        return Err(FormulaEvalError::Value);
                    }
                    let descending =
                        sort_descends(orders.get(position).or(orders.last()).copied())?;
                    let key = (0..records.rows)
                        .map(|row| records.at(row, index as usize - 1).clone())
                        .collect();
                    keys.push((key, descending));
                }
                let sorted = records.select_rows(&sorted_positions(records.rows, &keys));
                if by_column {
                    sorted.transposed()
                } else {
                    sorted
                }
            }
            "SORTBY" => {
                let mut keys = Vec::new();
                let mut by_column = None;
                for pair in arguments[1..].chunks(2) {
                    let key = formula_array_operand(pair[0].clone())?;
                    let key_by_column = if key.rows == source.rows && key.cols == 1 {
                        false
                    } else if key.cols == source.cols && key.rows == 1 {
                        true
                    } else {
                        return Err(FormulaEvalError::Value);
                    };
                    if *by_column.get_or_insert(key_by_column) != key_by_column {
                        return Err(FormulaEvalError::Value);
                    }
                    keys.push((
                        key.values,
                        sort_descends(Some(self.number_or(pair, 1, 1.0)?))?,
                    ));
                }
                if by_column == Some(true) {
                    source.select_cols(&sorted_positions(source.cols, &keys))
                } else {
                    source.select_rows(&sorted_positions(source.rows, &keys))
                }
            }
            "BYROW" | "BYCOL" => {
                let by_column = name == "BYCOL";
                let records = if by_column {
                    source.transposed()
                } else {
                    source
                };
                let mut values = Vec::with_capacity(records.rows);
                for row in 0..records.rows {
                    let record = records.select_rows(&[row]);
                    let record = if by_column {
                        record.transposed()
                    } else {
                        record
                    };
                    values.push(
                        self.lambda_element(&arguments[1], vec![FormulaValueProbe::Array(record)])?,
                    );
                }
                let count = values.len();
                let (rows, cols) = if by_column { (1, count) } else { (count, 1) };
                FormulaArrayResult { rows, cols, values }
            }
            _ => return Err(FormulaEvalError::Unsupported),
        }))
    }

    fn filter_array(
        &self,
        source: FormulaArrayResult,
        arguments: &[FormulaValueProbe],
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let include = formula_array_operand(arguments[1].clone())?;
        let by_row = if include.rows == source.rows && include.cols == 1 {
            true
        } else if include.cols == source.cols && include.rows == 1 {
            false
        } else {
            return Err(FormulaEvalError::Value);
        };
        let mut positions = Vec::new();
        for (position, value) in include.values.into_iter().enumerate() {
            let value = formula_value_probe_from_cell_value(value);
            if formula_number_from_value_probe(value)? != 0.0 {
                positions.push(position);
            }
        }
        if positions.is_empty() {
            return match arguments.get(2) {
                None | Some(FormulaValueProbe::Omitted) => Err(FormulaEvalError::Calc),
                Some(value) => Ok(value.clone()),
            };
        }
        Ok(FormulaValueProbe::Array(if by_row {
            source.select_rows(&positions)
        } else {
            source.select_cols(&positions)
        }))
    }

    fn sequence(
        &self,
        arguments: &[FormulaValueProbe],
    ) -> Result<FormulaArrayResult, FormulaEvalError> {
        let rows = self.integer_or(arguments, 0, 1)?;
        let cols = self.integer_or(arguments, 1, 1)?;
        let start = self.number_or(arguments, 2, 1.0)?;
        let step = self.number_or(arguments, 3, 1.0)?;
        if rows == 0 || cols == 0 {
            return Err(FormulaEvalError::Calc);
        }
        if rows < 0 || cols < 0 {
            return Err(FormulaEvalError::Value);
        }
        let (rows, cols) = (rows as usize, cols as usize);
        FormulaArrayResult::from_fn(rows, cols, |row, col| {
            let value = start + step * (row * cols + col) as f64;
            if value.is_finite() {
                CellValue::Number(value)
            } else {
                CellValue::Error(CellError::Num)
            }
        })
    }

    fn random_array(
        &self,
        arguments: &[FormulaValueProbe],
    ) -> Result<FormulaArrayResult, FormulaEvalError> {
        let rows = self.integer_or(arguments, 0, 1)?;
        let cols = self.integer_or(arguments, 1, 1)?;
        let min = self.number_or(arguments, 2, 0.0)?;
        let max = self.number_or(arguments, 3, 1.0)?;
        let whole = self.flag(arguments, 4)?;
        if rows < 1 || cols < 1 || min > max {
            return Err(FormulaEvalError::Value);
        }
        let (rows, cols) = (rows as usize, cols as usize);
        check_array_size(rows, cols)?;
        let context = self.evaluator.context;
        let values = (0..rows * cols)
            .map(|_| {
                if whole {
                    context.rand_between(min, max)
                } else {
                    formula_checked_numeric_result(min + (max - min) * context.rand())
                }
                .map(CellValue::Number)
            })
            .collect::<Result<_, _>>()?;
        Ok(FormulaArrayResult { rows, cols, values })
    }

    /// `REDUCE` and `SCAN`: a lambda applied to an accumulator and each element in turn.
    fn fold_array(
        &mut self,
        keep_steps: bool,
        arguments: &[FormulaValueProbe],
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let source = formula_array_operand(arguments[1].clone())?;
        let mut accumulator = arguments[0].clone();
        let mut elements = source.values.into_iter();
        let mut steps = Vec::new();
        // Without an initial value the first element starts the fold.
        if matches!(accumulator, FormulaValueProbe::Omitted) {
            accumulator = elements.next().map_or(
                FormulaValueProbe::Blank,
                formula_value_probe_from_cell_value,
            );
            steps.push(accumulator.clone());
        }
        for element in elements {
            accumulator = match self.evaluate_lambda_value(
                arguments[2].clone(),
                vec![accumulator, formula_value_probe_from_cell_value(element)],
            ) {
                Ok(value) => value,
                Err(FormulaEvalError::Unsupported) => return Err(FormulaEvalError::Unsupported),
                Err(error) => FormulaValueProbe::Error(error),
            };
            if keep_steps {
                steps.push(accumulator.clone());
            }
        }
        if !keep_steps {
            return Ok(accumulator);
        }
        Ok(formula_array_from_probes(source.rows, source.cols, steps))
    }

    fn map_arrays(
        &mut self,
        arguments: &[FormulaValueProbe],
    ) -> Result<FormulaArrayResult, FormulaEvalError> {
        let Some((lambda, arrays)) = arguments.split_last() else {
            return Err(FormulaEvalError::Unsupported);
        };
        let arrays = arrays
            .iter()
            .map(|array| formula_array_operand(array.clone()))
            .collect::<Result<Vec<_>, _>>()?;
        let rows = arrays.iter().map(|array| array.rows).max().unwrap_or(0);
        let cols = arrays.iter().map(|array| array.cols).max().unwrap_or(0);
        check_array_size(rows, cols)?;
        let mut values = Vec::with_capacity(rows * cols);
        for row in 0..rows {
            for col in 0..cols {
                // A smaller array has no element there; it does not repeat.
                let elements = arrays
                    .iter()
                    .map(|array| {
                        if row < array.rows && col < array.cols {
                            formula_value_probe_from_cell_value(array.at(row, col).clone())
                        } else {
                            FormulaValueProbe::Error(FormulaEvalError::NA)
                        }
                    })
                    .collect();
                values.push(self.lambda_element(lambda, elements)?);
            }
        }
        Ok(FormulaArrayResult { rows, cols, values })
    }

    /// `TEXTSPLIT`: rows at the row delimiters, then columns at the column delimiters.
    fn split_into_array(
        &self,
        arguments: &[FormulaValueProbe],
    ) -> Result<FormulaArrayResult, FormulaEvalError> {
        let delimiters = |index: usize| -> Result<Vec<String>, FormulaEvalError> {
            let delimiters = match arguments.get(index) {
                None | Some(FormulaValueProbe::Omitted) => return Ok(Vec::new()),
                Some(value) => formula_array_operand(value.clone())?
                    .values
                    .into_iter()
                    .map(|value| self.typed_text(formula_value_probe_from_cell_value(value)))
                    .collect::<Result<Vec<_>, _>>()?,
            };
            if delimiters.iter().any(String::is_empty) {
                return Err(FormulaEvalError::Value);
            }
            Ok(delimiters)
        };
        let col_delimiters = delimiters(1)?;
        let row_delimiters = delimiters(2)?;
        if col_delimiters.is_empty() && row_delimiters.is_empty() {
            return Err(FormulaEvalError::Value);
        }
        let ignore_empty = self.flag(arguments, 3)?;
        let case_insensitive = match self.integer_or(arguments, 4, 0)? {
            0 => false,
            1 => true,
            _ => return Err(FormulaEvalError::Value),
        };
        let pad = Self::padding(arguments, 5)?;
        let split = |text: &str, delimiters: &[String]| {
            let mut parts = split_text(text, delimiters, case_insensitive);
            parts.retain(|part| !ignore_empty || !part.is_empty());
            parts
        };
        let texts = formula_array_operand(arguments[0].clone())?;
        // Each text of an array gives only its first part.
        if texts.values.len() > 1 {
            let mut values = Vec::with_capacity(texts.values.len());
            for text in texts.values {
                let text = self.typed_text(formula_value_probe_from_cell_value(text))?;
                values.push(CellValue::Text(
                    split(&text, &row_delimiters)
                        .first()
                        .and_then(|row| split(row, &col_delimiters).into_iter().next())
                        .unwrap_or_default(),
                ));
            }
            return Ok(FormulaArrayResult {
                rows: texts.rows,
                cols: texts.cols,
                values,
            });
        }
        let text = self.typed_text(formula_first_element(FormulaValueProbe::Array(texts)))?;
        let rows = split(&text, &row_delimiters)
            .iter()
            .map(|row| split(row, &col_delimiters))
            .filter(|row| !row.is_empty())
            .collect::<Vec<_>>();
        let cols = rows.iter().map(Vec::len).max().unwrap_or(0);
        FormulaArrayResult::from_fn(rows.len(), cols, |row, col| {
            rows[row]
                .get(col)
                .map_or_else(|| pad.clone(), |part| CellValue::Text(part.clone()))
        })
    }
}

fn sort_descends(order: Option<f64>) -> Result<bool, FormulaEvalError> {
    match order {
        Some(1.0) | None => Ok(false),
        Some(-1.0) => Ok(true),
        Some(_) => Err(FormulaEvalError::Value),
    }
}
