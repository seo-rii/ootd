//! The typed expression grammar: Excel's operators over typed values.
//!
//! Precedence, loosest first: comparisons, `&`, `+ -`, `* /`, `^`, postfix `%`, then unary
//! `-`/`+`, so `=-2^2` is 4. Operands are typed values (literals, cells, names, and function
//! results), and operators coerce them the way Excel does: `="3"+1` is 4, `=1=1` is TRUE, and
//! `="a"="A"` is TRUE. A construct this grammar does not model returns `Unsupported`, and the
//! evaluator falls back to the older numeric and text grammars.

use super::*;

/// Functions whose numeric implementations return a logical as 1 or 0.
const LOGICAL_FUNCTIONS: [&str; 21] = [
    "AND",
    "OR",
    "XOR",
    "NOT",
    "TRUE",
    "FALSE",
    "ISBLANK",
    "ISERR",
    "ISERROR",
    "ISNA",
    "ISNUMBER",
    "ISLOGICAL",
    "ISNONTEXT",
    "ISTEXT",
    "ISREF",
    "ISFORMULA",
    "ISEVEN",
    "ISODD",
    "ISOMITTED",
    "EXACT",
    "REGEXTEST",
];

/// Orders two values as Excel's comparison operators do: numbers before text before logicals,
/// text without regard to case, and a blank as the empty value of the other operand's type.
pub(super) fn formula_compare_values(
    left: &FormulaValueProbe,
    right: &FormulaValueProbe,
) -> Result<Ordering, FormulaEvalError> {
    use FormulaValueProbe::{Blank, Bool, Number, Text};
    for value in [left, right] {
        match value {
            FormulaValueProbe::Error(error) => return Err(*error),
            FormulaValueProbe::Omitted
            | FormulaValueProbe::Lambda { .. }
            | FormulaValueProbe::Array(_) => {
                return Err(FormulaEvalError::Unsupported);
            }
            _ => {}
        }
    }
    let rank = |value: &FormulaValueProbe| match value {
        Number(_) => 0,
        Text(_) => 1,
        _ => 2,
    };
    Ok(match (left, right) {
        (Blank, Blank) => Ordering::Equal,
        (Blank, Number(number)) => compare_numbers(0.0, *number),
        (Number(number), Blank) => compare_numbers(*number, 0.0),
        (Blank, Text(text)) => "".cmp(text.as_str()),
        (Text(text), Blank) => text.as_str().cmp(""),
        (Blank, Bool(value)) => false.cmp(value),
        (Bool(value), Blank) => value.cmp(&false),
        (Number(left), Number(right)) => compare_numbers(*left, *right),
        (Text(left), Text(right)) => left.to_lowercase().cmp(&right.to_lowercase()),
        (Bool(left), Bool(right)) => left.cmp(right),
        _ => rank(left).cmp(&rank(right)),
    })
}

/// The order of two numbers in the 15 significant digits that Excel compares.
fn compare_numbers(left: f64, right: f64) -> Ordering {
    let order = left.partial_cmp(&right).unwrap_or(Ordering::Equal);
    // Only numbers that are next to each other may be the same in those digits.
    if order == Ordering::Equal || (left - right).abs() > 1e-14 * left.abs().max(right.abs()) {
        return order;
    }
    let rounded = |number: f64| format!("{number:.14e}").parse::<f64>().unwrap_or(number);
    rounded(left)
        .partial_cmp(&rounded(right))
        .unwrap_or(Ordering::Equal)
}

/// An evaluation error as a value, so the expression around it keeps parsing and functions such
/// as `IFERROR` can catch it. Only `Unsupported` stays an `Err`.
fn formula_error_value(
    result: Result<FormulaValueProbe, FormulaEvalError>,
) -> Result<FormulaValueProbe, FormulaEvalError> {
    match result {
        Err(FormulaEvalError::Unsupported) => Err(FormulaEvalError::Unsupported),
        Err(error) => Ok(FormulaValueProbe::Error(error)),
        value => value,
    }
}

/// The largest range a typed expression reads as an array.
const MAX_TYPED_ARRAY_CELLS: usize = 1 << 22;

/// The rows and columns of a value: an array's shape, or one cell for a scalar.
pub(super) fn formula_value_shape(value: &FormulaValueProbe) -> (usize, usize) {
    match value {
        FormulaValueProbe::Array(array) => (array.rows, array.cols),
        _ => (1, 1),
    }
}

/// The element of a value at `row`, `col` of a broadcast result. A scalar, a single row, or a
/// single column repeats to fill the result; a position past a larger array's edge is `#N/A`.
pub(super) fn formula_value_element(
    value: &FormulaValueProbe,
    row: usize,
    col: usize,
) -> FormulaValueProbe {
    let FormulaValueProbe::Array(array) = value else {
        return value.clone();
    };
    let row = if array.rows == 1 { 0 } else { row };
    let col = if array.cols == 1 { 0 } else { col };
    if row >= array.rows || col >= array.cols {
        return FormulaValueProbe::Error(FormulaEvalError::NA);
    }
    formula_value_probe_from_cell_value(array.values[row * array.cols + col].clone())
}

/// An array of typed values in row order.
pub(super) fn formula_array_from_probes(
    rows: usize,
    cols: usize,
    values: impl IntoIterator<Item = FormulaValueProbe>,
) -> FormulaValueProbe {
    FormulaValueProbe::Array(FormulaArrayResult {
        rows,
        cols,
        values: values
            .into_iter()
            .map(|value| {
                formula_cell_value_from_probe(value).unwrap_or(CellValue::Error(CellError::Value))
            })
            .collect(),
    })
}

/// Applies a binary operator element by element when either operand is an array, broadcasting
/// to the larger shape as Excel does.
pub(super) fn formula_lift2(
    left: FormulaValueProbe,
    right: FormulaValueProbe,
    operation: impl Fn(
        FormulaValueProbe,
        FormulaValueProbe,
    ) -> Result<FormulaValueProbe, FormulaEvalError>,
) -> Result<FormulaValueProbe, FormulaEvalError> {
    if !matches!(left, FormulaValueProbe::Array(_)) && !matches!(right, FormulaValueProbe::Array(_))
    {
        return operation(left, right);
    }
    let (left_rows, left_cols) = formula_value_shape(&left);
    let (right_rows, right_cols) = formula_value_shape(&right);
    let rows = left_rows.max(right_rows);
    let cols = left_cols.max(right_cols);
    let mut values = Vec::with_capacity(rows * cols);
    for row in 0..rows {
        for col in 0..cols {
            values.push(operation(
                formula_value_element(&left, row, col),
                formula_value_element(&right, row, col),
            )?);
        }
    }
    Ok(formula_array_from_probes(rows, cols, values))
}

/// `IF` over an array condition: each element selects from the matching element of
/// `when_true` or `when_false`, broadcast to the largest shape. A text condition is `#VALUE!`.
pub(super) fn formula_select(
    condition: FormulaValueProbe,
    when_true: FormulaValueProbe,
    when_false: FormulaValueProbe,
) -> FormulaValueProbe {
    let shapes = [&condition, &when_true, &when_false].map(formula_value_shape);
    let rows = shapes.iter().map(|shape| shape.0).max().unwrap_or(1);
    let cols = shapes.iter().map(|shape| shape.1).max().unwrap_or(1);
    let mut values = Vec::with_capacity(rows * cols);
    for row in 0..rows {
        for col in 0..cols {
            values.push(match formula_value_element(&condition, row, col) {
                FormulaValueProbe::Bool(true) => formula_value_element(&when_true, row, col),
                FormulaValueProbe::Number(number) if number != 0.0 => {
                    formula_value_element(&when_true, row, col)
                }
                FormulaValueProbe::Bool(false)
                | FormulaValueProbe::Number(_)
                | FormulaValueProbe::Blank => formula_value_element(&when_false, row, col),
                FormulaValueProbe::Error(error) => FormulaValueProbe::Error(error),
                _ => FormulaValueProbe::Error(FormulaEvalError::Value),
            });
        }
    }
    formula_array_from_probes(rows, cols, values)
}

/// Applies a unary operator element by element to an array operand.
pub(super) fn formula_lift1(
    value: FormulaValueProbe,
    operation: impl Fn(FormulaValueProbe) -> Result<FormulaValueProbe, FormulaEvalError>,
) -> Result<FormulaValueProbe, FormulaEvalError> {
    let FormulaValueProbe::Array(array) = value else {
        return operation(value);
    };
    let mut values = Vec::with_capacity(array.values.len());
    for value in array.values {
        values.push(operation(formula_value_probe_from_cell_value(value))?);
    }
    Ok(formula_array_from_probes(array.rows, array.cols, values))
}

/// A numeric function applied to every element of its broadcast arguments. Arguments that are all
/// single values give a single result.
pub(super) fn formula_map_elements(
    arguments: Vec<FormulaValueProbe>,
    function: impl Fn(Vec<FormulaValueProbe>) -> Result<f64, FormulaEvalError>,
) -> Result<FormulaValueProbe, FormulaEvalError> {
    if !arguments
        .iter()
        .any(|argument| matches!(argument, FormulaValueProbe::Array(_)))
    {
        return function(arguments).and_then(formula_finite_number);
    }
    let (rows, cols) = arguments
        .iter()
        .map(formula_value_shape)
        .fold((1, 1), |(rows, cols), shape| {
            (rows.max(shape.0), cols.max(shape.1))
        });
    let mut values = Vec::with_capacity(rows * cols);
    for row in 0..rows {
        for col in 0..cols {
            let elements = arguments
                .iter()
                .map(|argument| formula_value_element(argument, row, col))
                .collect();
            values.push(formula_error_value(
                function(elements).and_then(formula_finite_number),
            )?);
        }
    }
    Ok(formula_array_from_probes(rows, cols, values))
}

/// The result of an arithmetic operator, or `#NUM!` when it leaves the finite numbers.
fn formula_finite_number(value: f64) -> Result<FormulaValueProbe, FormulaEvalError> {
    if value.is_finite() {
        Ok(FormulaValueProbe::Number(value))
    } else {
        Err(FormulaEvalError::Num)
    }
}

/// `base ^ exponent` with Excel's errors: `0^0` and roots of negative numbers are `#NUM!`, and a
/// negative power of zero is `#DIV/0!`.
pub(super) fn formula_power(base: f64, exponent: f64) -> Result<f64, FormulaEvalError> {
    if base == 0.0 && exponent == 0.0 {
        return Err(FormulaEvalError::Num);
    }
    if base == 0.0 && exponent < 0.0 {
        return Err(FormulaEvalError::Div0);
    }
    let value = base.powf(exponent);
    if value.is_finite() {
        Ok(value)
    } else {
        Err(FormulaEvalError::Num)
    }
}

impl<'a, 'b, 'state> FormulaParser<'a, 'b, 'state> {
    /// A whole formula in the typed grammar.
    pub(super) fn parse_typed_formula(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        let value = self.parse_typed_comparison()?;
        self.skip_whitespace();
        if self.index == self.input.len() {
            Ok(value)
        } else {
            Err(FormulaEvalError::Unsupported)
        }
    }

    pub(super) fn parse_typed_comparison(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        let mut value = self.parse_typed_concatenation()?;
        loop {
            self.skip_whitespace();
            let Some(operator) = self.consume_comparison_operator() else {
                return Ok(value);
            };
            let right = self.parse_typed_concatenation()?;
            value = formula_lift2(value, right, |left, right| {
                formula_error_value(
                    formula_compare_values(&left, &right)
                        .map(|ordering| FormulaValueProbe::Bool(operator.holds(ordering))),
                )
            })?;
        }
    }

    fn parse_typed_concatenation(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        let mut value = self.parse_typed_additive()?;
        loop {
            self.skip_whitespace();
            if !self.consume_char('&') {
                return Ok(value);
            }
            let right = self.parse_typed_additive()?;
            value = formula_lift2(value, right, |left, right| {
                formula_error_value((|| {
                    let mut text = self.typed_text(left)?;
                    text.push_str(&self.typed_text(right)?);
                    Ok(FormulaValueProbe::Text(text))
                })())
            })?;
        }
    }

    fn parse_typed_additive(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        let mut value = self.parse_typed_multiplicative()?;
        loop {
            self.skip_whitespace();
            let subtract = if self.consume_char('+') {
                false
            } else if self.consume_char('-') {
                true
            } else {
                return Ok(value);
            };
            let right = self.parse_typed_multiplicative()?;
            value = self.typed_arithmetic(value, right, |left, right| {
                Ok(if subtract { left - right } else { left + right })
            })?;
        }
    }

    fn parse_typed_multiplicative(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        let mut value = self.parse_typed_power()?;
        loop {
            self.skip_whitespace();
            let divide = if self.consume_char('*') {
                false
            } else if self.consume_char('/') {
                true
            } else {
                return Ok(value);
            };
            let right = self.parse_typed_power()?;
            value = self.typed_arithmetic(value, right, |left, right| {
                if !divide {
                    Ok(left * right)
                } else if right == 0.0 {
                    Err(FormulaEvalError::Div0)
                } else {
                    Ok(left / right)
                }
            })?;
        }
    }

    fn parse_typed_power(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        let mut value = self.parse_typed_percent()?;
        loop {
            self.skip_whitespace();
            if !self.consume_char('^') {
                return Ok(value);
            }
            let exponent = self.parse_typed_percent()?;
            value = self.typed_arithmetic(value, exponent, formula_power)?;
        }
    }

    fn parse_typed_percent(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        let mut value = self.parse_typed_unary()?;
        loop {
            self.skip_whitespace();
            if !self.consume_char('%') {
                return Ok(value);
            }
            value = formula_lift1(value, |value| {
                formula_error_value(
                    self.typed_number(value)
                        .map(|number| FormulaValueProbe::Number(number / 100.0)),
                )
            })?;
        }
    }

    fn parse_typed_unary(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        self.skip_whitespace();
        if self.consume_char('-') {
            let value = self.parse_typed_unary()?;
            return formula_lift1(value, |value| {
                formula_error_value(
                    self.typed_number(value)
                        .map(|number| FormulaValueProbe::Number(-number)),
                )
            });
        }
        // Unary plus leaves its operand as it is: `=+"a"` is text.
        if self.consume_char('+') {
            return self.parse_typed_unary();
        }
        self.parse_typed_primary()
    }

    fn parse_typed_primary(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        if self.begins_with_rows_or_a_group() {
            let start = self.index;
            if let Some(reference) = self.try_parse_reference_operand(false)? {
                return formula_error_value(self.reference_value(&reference));
            }
            self.index = start;
        }
        if self.consume_char('(') {
            let value = self.parse_typed_comparison()?;
            self.skip_whitespace();
            if !self.consume_char(')') {
                return Err(FormulaEvalError::Unsupported);
            }
            return Ok(value);
        }
        if let Some(element) = self.consume_element_mark() {
            return Ok(element);
        }
        if let Some(text) = self.parse_string_literal()? {
            return Ok(FormulaValueProbe::Text(text));
        }
        if let Some(number) = self.parse_number()? {
            return Ok(FormulaValueProbe::Number(number));
        }
        if let Some(error) = self.parse_error_literal() {
            return Ok(FormulaValueProbe::Error(error));
        }
        let checkpoint = self.index;
        if let Some(rows) = self.parse_array_constant()? {
            let cols = rows.first().map_or(0, Vec::len);
            if rows.is_empty() || rows.iter().any(|row| row.len() != cols) {
                return Ok(FormulaValueProbe::Error(FormulaEvalError::Value));
            }
            let row_count = rows.len();
            return Ok(formula_array_from_probes(
                row_count,
                cols,
                rows.into_iter().flatten(),
            ));
        }
        self.index = checkpoint;
        if let Some(identifier) = self.parse_identifier() {
            self.skip_whitespace();
            if self.consume_char('(') {
                let arguments_start = self.index;
                return match self.parse_typed_call(&identifier, checkpoint) {
                    Err(FormulaEvalError::Unsupported) => Err(FormulaEvalError::Unsupported),
                    // A function that fails is its error, wherever in its arguments it stopped.
                    Err(error) => {
                        self.index = self.call_end(arguments_start)?;
                        Ok(FormulaValueProbe::Error(error))
                    }
                    value => value,
                };
            }
        }
        self.index = checkpoint;
        if let Some(reference) = self.try_parse_reference_operand(false)? {
            return formula_error_value(self.reference_value(&reference));
        }
        if let Some(identifier) = self.parse_identifier() {
            if identifier.eq_ignore_ascii_case("TRUE") {
                return Ok(FormulaValueProbe::Bool(true));
            }
            if identifier.eq_ignore_ascii_case("FALSE") {
                return Ok(FormulaValueProbe::Bool(false));
            }
            if let Some(value) = self.binding_value(identifier.as_str()) {
                return Ok(value);
            }
            if let Some(value) = self.defined_name_value_probe(identifier.as_str())? {
                return Ok(value);
            }
            if let Some(lambda) = self.lambda_function_name(&identifier) {
                return Ok(lambda);
            }
            return Ok(FormulaValueProbe::Error(FormulaEvalError::Name));
        }
        Err(FormulaEvalError::Unsupported)
    }

    /// A call whose name, which starts at `start`, and `(` are consumed.
    fn parse_typed_call(
        &mut self,
        name: &str,
        start: usize,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let arguments_start = self.index;
        // The reference a function returns can continue in a range: `INDEX(…):INDEX(…)`.
        if is_reference_function_name(name) {
            let end = self.call_end(arguments_start)?;
            let rest = &self.input[end..];
            if rest.trim_start().starts_with(':')
                || (rest.starts_with(char::is_whitespace)
                    && rest.trim_start().starts_with(is_formula_name_start))
            {
                self.index = start;
                if let Some(reference) = self.try_parse_reference_operand(false)? {
                    return self.reference_value(&reference);
                }
                self.index = arguments_start;
            }
        }
        let upper = name.to_ascii_uppercase();
        if let Some(elements) = ElementArguments::of(&upper)
            .or_else(|| self.reference_elements(&upper, arguments_start))
        {
            if let Some(value) = self.parse_element_call(&upper, elements, arguments_start)? {
                return Ok(value);
            }
            self.index = arguments_start;
        }
        let arrays = self.evaluator.range_operands_are_arrays;
        self.evaluator.range_operands_are_arrays |=
            ARRAY_ARGUMENT_FUNCTION_NAMES.contains(&upper.as_str());
        let value = self.parse_typed_function(name);
        self.evaluator.range_operands_are_arrays = arrays;
        value
    }

    /// A multi-cell range as an array of its cells' values, row by row.
    pub(super) fn typed_range_array(
        &mut self,
        sheet_id: SheetId,
        rect: Rect,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let count = rect
            .checked_cell_count_usize()
            .map_err(|_| FormulaEvalError::Num)?;
        if count > MAX_TYPED_ARRAY_CELLS {
            return Err(FormulaEvalError::Unsupported);
        }
        let Some(worksheet) = self.evaluator.state.formula_sheet_data(sheet_id) else {
            return Ok(FormulaValueProbe::Error(FormulaEvalError::Ref));
        };
        // Only stored cells need reading; the rest of the range is blank.
        let stored = worksheet
            .cells
            .range((rect.row_first, rect.col_first)..=(rect.row_last, rect.col_last))
            .map(|(coordinates, _)| *coordinates)
            .filter(|(_, col)| (rect.col_first..=rect.col_last).contains(col))
            .collect::<Vec<_>>();
        let width = rect.width() as usize;
        let mut values = vec![CellValue::Blank; count];
        for (row, col) in stored {
            let index = (row - rect.row_first) as usize * width + (col - rect.col_first) as usize;
            values[index] = match self.evaluator.cell_value_or_blank(sheet_id, row, col) {
                Ok(value) => value,
                Err(FormulaEvalError::Circular) => return Err(FormulaEvalError::Circular),
                Err(error) => error
                    .into_cell_value()
                    .ok_or(FormulaEvalError::Unsupported)?,
            };
        }
        Ok(FormulaValueProbe::Array(FormulaArrayResult {
            rows: rect.height() as usize,
            cols: width,
            values,
        }))
    }

    /// The index just past the `)` that closes a call whose arguments start at `start`, skipping
    /// string literals, quoted sheet names, and nested parentheses and brackets.
    pub(super) fn call_end(&self, start: usize) -> Result<usize, FormulaEvalError> {
        let bytes = self.input.as_bytes();
        let mut depth = 1usize;
        let mut index = start;
        while index < bytes.len() {
            match bytes[index] {
                quote @ (b'"' | b'\'') => {
                    index += 1;
                    while index < bytes.len() {
                        if bytes[index] == quote {
                            if bytes.get(index + 1) == Some(&quote) {
                                index += 1;
                            } else {
                                break;
                            }
                        }
                        index += 1;
                    }
                }
                b'(' | b'[' | b'{' => depth += 1,
                b')' | b']' | b'}' => {
                    depth -= 1;
                    if depth == 0 {
                        return Ok(index + 1);
                    }
                }
                _ => {}
            }
            index += 1;
        }
        Err(FormulaEvalError::Unsupported)
    }

    /// A binary arithmetic operator: an error operand is the result, left first; otherwise both
    /// operands coerce to numbers and `operation` combines them.
    fn typed_arithmetic(
        &self,
        left: FormulaValueProbe,
        right: FormulaValueProbe,
        operation: impl Fn(f64, f64) -> Result<f64, FormulaEvalError>,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        formula_lift2(left, right, |left, right| {
            formula_error_value((|| {
                let left = self.typed_number(left)?;
                let right = self.typed_number(right)?;
                formula_finite_number(operation(left, right)?)
            })())
        })
    }

    /// A function call whose name and `(` are consumed, as a typed value: functions with typed
    /// implementations return their values, text functions return text, logical functions return
    /// TRUE or FALSE, and every other function returns its number.
    pub(super) fn parse_typed_function(
        &mut self,
        name: &str,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let arguments_start = self.index;
        if let Some(value) = self.parse_bound_lambda_call_value(name)? {
            return Ok(value);
        }
        if name.eq_ignore_ascii_case("LAMBDA") {
            let lambda = self.parse_lambda_value_function()?;
            self.skip_whitespace();
            if self.consume_char('(') {
                return self.parse_lambda_call_arguments(lambda);
            }
            return Ok(lambda);
        }
        let upper = name.to_ascii_uppercase();
        let typed = match upper.as_str() {
            "IF" => Some(self.parse_if_value_function()),
            "IFERROR" => Some(self.parse_error_fallback_value_function(false)),
            "IFNA" => Some(self.parse_error_fallback_value_function(true)),
            "IFS" => Some(self.parse_ifs_value_function()),
            "SWITCH" => Some(self.parse_switch_value_function()),
            "CHOOSE" => Some(self.parse_choose_value_function()),
            "MATCH" => Some(self.parse_match_function()),
            "XMATCH" => Some(self.parse_xmatch_function()),
            "LOOKUP" => Some(self.parse_lookup_function()),
            "VLOOKUP" => Some(self.parse_table_lookup_function(false)),
            "HLOOKUP" => Some(self.parse_table_lookup_function(true)),
            "XLOOKUP" => Some(self.parse_xlookup_function()),
            "ROW" | "COLUMN" => Some(self.parse_position_function(upper == "COLUMN")),
            "ROWS" => Some(self.parse_size_function(false)),
            "COLUMNS" | "COLS" => Some(self.parse_size_function(true)),
            "CELL" => Some(self.parse_cell_value_function()),
            "INFO" => Some(self.parse_info_value_function()),
            "LET" => Some(self.parse_let_value_function()),
            "GETPIVOTDATA" => Some(self.parse_getpivotdata_value_function()),
            "GROUPBY" | "PIVOTBY" => Some(self.parse_grouping_function(upper == "PIVOTBY")),
            _ if ARRAY_FUNCTION_NAMES.contains(&upper.as_str()) => {
                Some(self.parse_array_function(&upper))
            }
            _ if REGRESSION_FUNCTION_NAMES.contains(&upper.as_str()) => {
                Some(self.parse_regression_function(&upper))
            }
            _ if is_reference_function_name(&upper) => {
                Some(self.parse_reference_function_value(&upper))
            }
            _ if DATABASE_FUNCTION_NAMES.contains(&upper.as_str()) => {
                Some(self.parse_database_function(&upper))
            }
            _ if CRITERIA_FUNCTION_NAMES.contains(&upper.as_str()) => {
                Some(self.parse_criteria_function(name))
            }
            _ => None,
        };
        if let Some(value) = typed {
            return value;
        }
        if formula_text_function_name(name) {
            match self.parse_text_function(name) {
                Ok(text) => return Ok(FormulaValueProbe::Text(text)),
                Err(FormulaEvalError::Unsupported) => self.index = arguments_start,
                Err(error) => return Err(error),
            }
        }
        let number = self.parse_function(name)?;
        Ok(if LOGICAL_FUNCTIONS.contains(&upper.as_str()) {
            FormulaValueProbe::Bool(number != 0.0)
        } else {
            FormulaValueProbe::Number(number)
        })
    }

    /// An operand of an arithmetic operator: blanks are 0, logicals 1 or 0, and text converts as
    /// `VALUE` converts it or is `#VALUE!`.
    pub(super) fn typed_number(&self, value: FormulaValueProbe) -> Result<f64, FormulaEvalError> {
        match value {
            FormulaValueProbe::Text(text) => formula_value_text(
                self.evaluator.context.date_system(),
                self.evaluator.context.locale(),
                text.as_str(),
            )
            .map_err(|_| FormulaEvalError::Value),
            FormulaValueProbe::Array(array) if array.values.len() == 1 => {
                self.typed_number(formula_first_element(FormulaValueProbe::Array(array)))
            }
            value => formula_number_from_value_probe(value),
        }
    }

    /// A condition of `IF` or `IFS`: a logical, the name of one as text, or a number other
    /// than 0. Text that reads as a number is no condition.
    pub(super) fn typed_condition(
        &self,
        value: FormulaValueProbe,
    ) -> Result<bool, FormulaEvalError> {
        match value {
            FormulaValueProbe::Text(text) => {
                formula_logical_text(&text).ok_or(FormulaEvalError::Value)
            }
            value => Ok(self.typed_number(value)? != 0.0),
        }
    }

    /// The argument of `N` or `T`, which read the first cell of a range.
    pub(super) fn parse_first_value_argument(
        &mut self,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        if let Some(reference) = self.parse_reference_set_before_boundary(&[')'])? {
            let (sheet_id, rect) = reference.single_area()?;
            return self
                .evaluator
                .lookup_result_at(sheet_id, rect.row_first, rect.col_first);
        }
        self.parse_value_probe_argument()
    }

    /// An operand of `&`: numbers in their general text form, logicals as TRUE or FALSE.
    pub(super) fn typed_text(&self, value: FormulaValueProbe) -> Result<String, FormulaEvalError> {
        match value {
            FormulaValueProbe::Error(error) => Err(error),
            FormulaValueProbe::Array(array) if array.values.len() == 1 => {
                self.typed_text(formula_first_element(FormulaValueProbe::Array(array)))
            }
            value => formula_value_to_text(value, false),
        }
    }
}
