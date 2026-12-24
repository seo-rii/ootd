//! Formula parser methods for logical, lambda, LET, error-handling, information, and unavailable external-data functions.

use super::*;

impl<'a, 'b, 'state> FormulaParser<'a, 'b, 'state> {
    pub(super) fn parse_bound_lambda_call_value(
        &mut self,
        name: &str,
    ) -> Result<Option<FormulaValueProbe>, FormulaEvalError> {
        if let Some(lambda @ FormulaValueProbe::Lambda { .. }) = self.binding_value(name) {
            return self.parse_lambda_call_arguments(lambda).map(Some);
        }
        if let Some(lambda @ FormulaValueProbe::Lambda { .. }) =
            self.defined_name_value_probe(name)?
        {
            return self.parse_lambda_call_arguments(lambda).map(Some);
        }
        Ok(None)
    }

    pub(super) fn parse_lambda_value_function(
        &mut self,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let mut parameters = Vec::new();
        loop {
            self.skip_whitespace();
            let checkpoint = self.index;
            if let Some(name) = self.parse_identifier() {
                self.skip_whitespace();
                if self.consume_char(',') {
                    parameters.push(name);
                    continue;
                }
            }
            self.index = checkpoint;
            let body = self.capture_formula_source_until_closing_paren()?;
            if body.trim().is_empty() {
                return Err(FormulaEvalError::Value);
            }
            if !self.consume_char(')') {
                return Err(FormulaEvalError::Unsupported);
            }
            return Ok(FormulaValueProbe::Lambda {
                parameters,
                body: body.trim().to_string(),
            });
        }
    }

    pub(super) fn capture_formula_source_until_closing_paren(
        &mut self,
    ) -> Result<&'a str, FormulaEvalError> {
        let start = self.index;
        let mut cursor = self.index;
        let mut depth = 0_u32;
        while cursor < self.input.len() {
            let ch = self.input[cursor..]
                .chars()
                .next()
                .ok_or(FormulaEvalError::Unsupported)?;
            if ch == '"' {
                cursor += ch.len_utf8();
                while cursor < self.input.len() {
                    let quoted = self.input[cursor..]
                        .chars()
                        .next()
                        .ok_or(FormulaEvalError::Unsupported)?;
                    cursor += quoted.len_utf8();
                    if quoted == '"' {
                        if self.input[cursor..].starts_with('"') {
                            cursor += 1;
                            continue;
                        }
                        break;
                    }
                }
                continue;
            }
            if ch == '(' {
                depth += 1;
                cursor += ch.len_utf8();
                continue;
            }
            if ch == ')' {
                if depth == 0 {
                    let body = &self.input[start..cursor];
                    self.index = cursor;
                    return Ok(body);
                }
                depth -= 1;
                cursor += ch.len_utf8();
                continue;
            }
            cursor += ch.len_utf8();
        }
        Err(FormulaEvalError::Unsupported)
    }

    pub(super) fn parse_lambda_call_arguments(
        &mut self,
        lambda: FormulaValueProbe,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let mut arguments = Vec::new();
        let mut after_separator = false;
        loop {
            self.skip_whitespace();
            if self.consume_char(')') {
                if after_separator {
                    arguments.push(FormulaValueProbe::Omitted);
                }
                return self.evaluate_lambda_value(lambda, arguments);
            }
            if self.consume_char(',') {
                arguments.push(FormulaValueProbe::Omitted);
                after_separator = true;
                continue;
            }
            arguments.push(self.parse_value_probe_argument()?);
            self.skip_whitespace();
            if self.consume_char(',') {
                after_separator = true;
                continue;
            }
            if self.consume_char(')') {
                return self.evaluate_lambda_value(lambda, arguments);
            }
            return Err(FormulaEvalError::Unsupported);
        }
    }

    pub(super) fn evaluate_lambda_value(
        &mut self,
        lambda: FormulaValueProbe,
        arguments: Vec<FormulaValueProbe>,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let FormulaValueProbe::Lambda { parameters, body } = lambda else {
            return Err(FormulaEvalError::Value);
        };
        let (parameters, body) = function_for_arguments(parameters, body, arguments.len());
        if arguments.len() > parameters.len() {
            return Err(FormulaEvalError::Value);
        }
        let mut bindings = self.bindings.clone();
        for (index, name) in parameters.into_iter().enumerate() {
            let value = arguments
                .get(index)
                .cloned()
                .unwrap_or(FormulaValueProbe::Omitted);
            bindings.push((name, value));
        }

        let mut parser = FormulaParser::new(
            body.as_str(),
            &mut *self.evaluator,
            self.sheet_id,
            self.current_position,
        );
        parser.bindings = bindings;
        parser.parse_value_probe_formula()
    }

    /// `IF`: only the branch the condition selects is evaluated, unless the condition is an array.
    pub(super) fn parse_if_value_function(
        &mut self,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let condition = self.parse_value_probe_argument()?;
        // An array condition selects element by element, from ranges as arrays.
        if matches!(condition, FormulaValueProbe::Array(_)) {
            let mut branches = self.parse_array_branches()?.into_iter();
            let when_true = branches.next().ok_or(FormulaEvalError::Unsupported)?;
            let when_false = branches.next().unwrap_or(FormulaValueProbe::Bool(false));
            return Ok(formula_select(condition, when_true, when_false));
        }
        let selected = self
            .typed_condition(condition)
            .map(|holds| usize::from(!holds));
        let arguments = self.parse_selected_branch(selected.unwrap_or(usize::MAX))?;
        selected?;
        Ok(arguments.unwrap_or(FormulaValueProbe::Bool(false)))
    }

    /// The remaining arguments of `IF` or `CHOOSE`, with ranges as arrays.
    fn parse_array_branches(&mut self) -> Result<Vec<FormulaValueProbe>, FormulaEvalError> {
        let arrays = std::mem::replace(&mut self.evaluator.range_operands_are_arrays, true);
        let mut branches = Vec::new();
        let result = loop {
            self.skip_whitespace();
            if self.consume_char(')') {
                break Ok(());
            }
            if !self.consume_char(',') {
                break Err(FormulaEvalError::Unsupported);
            }
            self.skip_whitespace();
            if matches!(self.peek_char(), Some(',' | ')')) {
                branches.push(FormulaValueProbe::Number(0.0));
                continue;
            }
            match self.parse_value_probe_argument() {
                Ok(value) => branches.push(value),
                Err(error) => break Err(error),
            }
        };
        self.evaluator.range_operands_are_arrays = arrays;
        result.map(|()| branches)
    }

    /// Evaluates the remaining argument at `selected` and passes over the others. `None` means
    /// there is no such argument; an empty one is 0.
    fn parse_selected_branch(
        &mut self,
        selected: usize,
    ) -> Result<Option<FormulaValueProbe>, FormulaEvalError> {
        let mut value = None;
        for index in 0.. {
            self.skip_whitespace();
            if self.consume_char(')') {
                break;
            }
            if !self.consume_char(',') {
                return Err(FormulaEvalError::Unsupported);
            }
            self.skip_whitespace();
            let empty = matches!(self.peek_char(), Some(',' | ')'));
            if index != selected {
                self.skip_argument()?;
            } else if empty {
                value = Some(FormulaValueProbe::Number(0.0));
            } else {
                value = Some(self.parse_value_probe_argument()?);
            }
        }
        Ok(value)
    }

    /// `IFS`: the value after the first condition that holds. Later conditions are not evaluated.
    pub(super) fn parse_ifs_value_function(
        &mut self,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let end = self.call_end(self.index)?;
        loop {
            let condition = self.parse_value_probe_argument()?;
            let holds = self.typed_condition(condition)?;
            self.skip_whitespace();
            if !self.consume_char(',') {
                return Err(FormulaEvalError::Unsupported);
            }
            if holds {
                let value = self.parse_value_probe_argument()?;
                self.index = end;
                return Ok(value);
            }
            self.skip_argument()?;
            if self.consume_char(')') {
                return Err(FormulaEvalError::NA);
            }
            if !self.consume_char(',') {
                return Err(FormulaEvalError::Unsupported);
            }
        }
    }

    /// `SWITCH`: the result after the first value equal to the expression, or the default.
    pub(super) fn parse_switch_value_function(
        &mut self,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let end = self.call_end(self.index)?;
        let expression = self.parse_value_probe_argument()?;
        if let FormulaValueProbe::Error(error) = expression {
            return Err(error);
        }
        self.skip_whitespace();
        let mut saw_pair = false;
        while self.consume_char(',') {
            let value = self.parse_value_probe_argument()?;
            self.skip_whitespace();
            if self.consume_char(')') {
                return if saw_pair {
                    Ok(value)
                } else {
                    Err(FormulaEvalError::Value)
                };
            }
            if !self.consume_char(',') {
                return Err(FormulaEvalError::Unsupported);
            }
            if formula_compare_values(&expression, &value)?.is_eq() {
                let result = self.parse_value_probe_argument()?;
                self.index = end;
                return Ok(result);
            }
            self.skip_argument()?;
            saw_pair = true;
        }
        if self.consume_char(')') && saw_pair {
            Err(FormulaEvalError::NA)
        } else {
            Err(FormulaEvalError::Unsupported)
        }
    }

    /// `CHOOSE`: only the chosen argument is evaluated, unless the index is an array.
    pub(super) fn parse_choose_value_function(
        &mut self,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let index = self.parse_value_probe_argument()?;
        let position = |index: f64| (index >= 1.0).then(|| index as usize - 1);
        if let FormulaValueProbe::Array(indexes) = index {
            let choices = self.parse_array_branches()?;
            let indexes = FormulaValueProbe::Array(indexes);
            let (rows, cols) = std::iter::once(&indexes)
                .chain(&choices)
                .map(formula_value_shape)
                .fold((1, 1), |(rows, cols), shape| {
                    (rows.max(shape.0), cols.max(shape.1))
                });
            let mut values = Vec::with_capacity(rows * cols);
            for row in 0..rows {
                for col in 0..cols {
                    values.push(
                        match self.typed_number(formula_value_element(&indexes, row, col)) {
                            Ok(index) => {
                                position(index).and_then(|index| choices.get(index)).map_or(
                                    FormulaValueProbe::Error(FormulaEvalError::Value),
                                    |choice| formula_value_element(choice, row, col),
                                )
                            }
                            Err(error) => FormulaValueProbe::Error(error),
                        },
                    );
                }
            }
            return Ok(formula_array_from_probes(rows, cols, values));
        }
        let index = self.typed_number(index)?;
        self.parse_selected_branch(position(index).ok_or(FormulaEvalError::Value)?)?
            .ok_or(FormulaEvalError::Value)
    }

    pub(super) fn parse_let_value_function(
        &mut self,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let base_binding_len = self.bindings.len();
        loop {
            self.skip_whitespace();
            let Some(name) = self.parse_identifier() else {
                self.bindings.truncate(base_binding_len);
                return Err(FormulaEvalError::Value);
            };
            self.skip_whitespace();
            if !self.consume_char(',') {
                self.bindings.truncate(base_binding_len);
                return Err(FormulaEvalError::Value);
            }
            let value = self.parse_value_probe_argument()?;
            self.bindings.push((name, value));
            self.skip_whitespace();
            if !self.consume_char(',') {
                self.bindings.truncate(base_binding_len);
                return Err(FormulaEvalError::Unsupported);
            }

            self.skip_whitespace();
            let checkpoint = self.index;
            let next_is_binding = if self.parse_identifier().is_some() {
                self.skip_whitespace();
                self.consume_char(',')
            } else {
                false
            };
            self.index = checkpoint;
            if next_is_binding {
                continue;
            }

            let result = self.parse_value_probe_argument();
            self.skip_whitespace();
            let result = match result {
                Ok(value) if self.consume_char(')') => Ok(value),
                Ok(_) => Err(FormulaEvalError::Unsupported),
                Err(error) => Err(error),
            };
            self.bindings.truncate(base_binding_len);
            return result;
        }
    }

    pub(super) fn parse_isomitted_function(&mut self) -> Result<f64, FormulaEvalError> {
        self.skip_whitespace();
        let Some(name) = self.parse_identifier() else {
            return Err(FormulaEvalError::Value);
        };
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        Ok(
            if matches!(
                self.binding_value(name.as_str()),
                Some(FormulaValueProbe::Omitted)
            ) {
                1.0
            } else {
                0.0
            },
        )
    }

    pub(super) fn parse_external_data_unavailable_function(
        &mut self,
    ) -> Result<f64, FormulaEvalError> {
        self.consume_all_value_arguments()?;
        Err(FormulaEvalError::NA)
    }

    pub(super) fn parse_external_platform_unavailable_function(
        &mut self,
    ) -> Result<f64, FormulaEvalError> {
        self.consume_all_value_arguments()?;
        Err(FormulaEvalError::Value)
    }

    pub(super) fn parse_external_field_unavailable_function(
        &mut self,
    ) -> Result<f64, FormulaEvalError> {
        self.consume_all_value_arguments()?;
        Err(FormulaEvalError::Field)
    }

    pub(super) fn parse_external_python_unavailable_function(
        &mut self,
    ) -> Result<f64, FormulaEvalError> {
        self.consume_all_value_arguments()?;
        Err(FormulaEvalError::Blocked)
    }

    /// `IFERROR` and `IFNA`: the first argument, or the second when the first is an error they
    /// catch. Either may be any type.
    pub(super) fn parse_error_fallback_value_function(
        &mut self,
        catch_only_na: bool,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let primary = self.parse_value_probe_argument()?;
        self.skip_whitespace();
        if !self.consume_char(',') {
            return Err(FormulaEvalError::Unsupported);
        }
        self.skip_whitespace();
        let caught = match primary {
            FormulaValueProbe::Error(FormulaEvalError::NA) => true,
            FormulaValueProbe::Error(_) => !catch_only_na,
            _ => false,
        };
        // The fallback is evaluated only when it is needed.
        let value = if !caught {
            self.skip_argument()?;
            match primary {
                // A blank result reads as 0, as it does in a cell.
                FormulaValueProbe::Blank => FormulaValueProbe::Number(0.0),
                primary => primary,
            }
        } else if self.peek_char() == Some(')') {
            FormulaValueProbe::Text(String::new())
        } else {
            self.parse_value_probe_argument()?
        };
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        Ok(value)
    }

    pub(super) fn parse_error_test_function(
        &mut self,
        match_any_error: bool,
        match_only_na: bool,
    ) -> Result<f64, FormulaEvalError> {
        let value = self.parse_value_probe_argument()?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        let is_match = match value {
            FormulaValueProbe::Error(FormulaEvalError::NA) => match_any_error || match_only_na,
            FormulaValueProbe::Error(_) => match_any_error || !match_only_na,
            _ => false,
        };
        Ok(if is_match { 1.0 } else { 0.0 })
    }

    pub(super) fn parse_value_probe_test_function(
        &mut self,
        predicate: impl Fn(&FormulaValueProbe) -> bool,
    ) -> Result<f64, FormulaEvalError> {
        let value = self.parse_value_probe_argument()?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        Ok(if predicate(&value) { 1.0 } else { 0.0 })
    }

    pub(super) fn parse_type_function(&mut self) -> Result<f64, FormulaEvalError> {
        let value = self.parse_value_probe_argument()?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        Ok(match value {
            FormulaValueProbe::Blank | FormulaValueProbe::Number(_) => 1.0,
            FormulaValueProbe::Text(_) => 2.0,
            FormulaValueProbe::Bool(_) => 4.0,
            FormulaValueProbe::Error(_) => 16.0,
            FormulaValueProbe::Omitted
            | FormulaValueProbe::Lambda { .. }
            | FormulaValueProbe::Array(_) => 64.0,
        })
    }

    pub(super) fn parse_error_type_function(&mut self) -> Result<f64, FormulaEvalError> {
        let value = self.parse_value_probe_argument()?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        let FormulaValueProbe::Error(error) = value else {
            return Err(FormulaEvalError::NA);
        };
        match error {
            FormulaEvalError::Null => Ok(1.0),
            FormulaEvalError::Div0 => Ok(2.0),
            FormulaEvalError::Value => Ok(3.0),
            FormulaEvalError::Ref => Ok(4.0),
            FormulaEvalError::Name => Ok(5.0),
            FormulaEvalError::Num => Ok(6.0),
            FormulaEvalError::NA => Ok(7.0),
            FormulaEvalError::GettingData => Ok(8.0),
            FormulaEvalError::Spill => Ok(9.0),
            FormulaEvalError::Field => Ok(10.0),
            FormulaEvalError::Blocked => Ok(11.0),
            FormulaEvalError::Unknown => Ok(12.0),
            FormulaEvalError::Calc | FormulaEvalError::Circular => Ok(14.0),
            FormulaEvalError::Busy
            | FormulaEvalError::Connect
            | FormulaEvalError::Python
            | FormulaEvalError::Timeout => Err(FormulaEvalError::NA),
            FormulaEvalError::Unsupported => Err(FormulaEvalError::NA),
        }
    }

    pub(super) fn parse_isformula_function(&mut self) -> Result<f64, FormulaEvalError> {
        let (target_sheet_id, rect) = self.parse_reference_argument()?;
        if rect.row_first != rect.row_last || rect.col_first != rect.col_last {
            return Err(FormulaEvalError::Value);
        }
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        Ok(
            if self
                .evaluator
                .formula_source_at(target_sheet_id, rect.row_first, rect.col_first)?
                .is_some()
            {
                1.0
            } else {
                0.0
            },
        )
    }

    pub(super) fn parse_na_function(&mut self) -> Result<f64, FormulaEvalError> {
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        Err(FormulaEvalError::NA)
    }
}
