//! Reference operands: plain references, the functions that return references, and the range `:`
//! and intersection operators between them.

use super::*;

/// Functions that return references to cells.
const REFERENCE_FUNCTION_NAMES: [&str; 7] = [
    "INDEX",
    "INDIRECT",
    "OFFSET",
    "TRIMRANGE",
    "_TRO_ALL",
    "_TRO_LEADING",
    "_TRO_TRAILING",
];

pub(super) fn is_reference_function_name(name: &str) -> bool {
    let name = name
        .strip_prefix("_xlfn.")
        .or_else(|| name.strip_prefix("_XLFN."))
        .unwrap_or(name);
    REFERENCE_FUNCTION_NAMES
        .iter()
        .any(|function| name.eq_ignore_ascii_case(function))
}

/// The smallest range that holds both operands of `:`.
fn reference_span(
    left: &FormulaReference,
    right: &FormulaReference,
) -> Result<FormulaReference, FormulaEvalError> {
    let (sheet_id, left) = left.single_area()?;
    let (right_sheet_id, right) = right.single_area()?;
    if sheet_id != right_sheet_id {
        return Err(FormulaEvalError::Value);
    }
    Ok(FormulaReference::single(
        sheet_id,
        Rect {
            row_first: left.row_first.min(right.row_first),
            row_last: left.row_last.max(right.row_last),
            col_first: left.col_first.min(right.col_first),
            col_last: left.col_last.max(right.col_last),
        },
    ))
}

/// The cells both operands of the intersection operator hold, or `#NULL!` when there are none.
fn reference_intersection(
    left: &FormulaReference,
    right: &FormulaReference,
) -> Result<FormulaReference, FormulaEvalError> {
    let mut areas = Vec::new();
    for (left_sheet_id, left) in left.areas() {
        for (right_sheet_id, right) in right.areas() {
            let rect = Rect {
                row_first: left.row_first.max(right.row_first),
                row_last: left.row_last.min(right.row_last),
                col_first: left.col_first.max(right.col_first),
                col_last: left.col_last.min(right.col_last),
            };
            if left_sheet_id == right_sheet_id
                && rect.row_first <= rect.row_last
                && rect.col_first <= rect.col_last
            {
                areas.push((*left_sheet_id, rect));
            }
        }
    }
    if areas.is_empty() {
        return Err(FormulaEvalError::Null);
    }
    FormulaReference::with_explicit_area_count(areas.len(), areas)
}

impl<'a, 'b, 'state> FormulaParser<'a, 'b, 'state> {
    /// A reference operand, or `None` with nothing consumed when the text here is not one.
    /// `branches` also reads through `IF` and `CHOOSE`, which return the reference they select.
    pub(super) fn try_parse_reference_operand(
        &mut self,
        branches: bool,
    ) -> Result<Option<FormulaReference>, FormulaEvalError> {
        self.skip_whitespace();
        let start = self.index;
        let Some(mut reference) = self.try_parse_reference_span(branches)? else {
            self.index = start;
            return Ok(None);
        };
        loop {
            let end = self.index;
            self.skip_whitespace();
            if self.index > end
                && self.peek_char().is_some_and(|ch| {
                    is_formula_name_start(ch)
                        || ch.is_ascii_digit()
                        || matches!(ch, '$' | '\'' | '(')
                })
                && let Some(right) = self.try_parse_reference_span(false)?
            {
                reference = reference_intersection(&reference, &right)?;
                continue;
            }
            self.index = end;
            return Ok(Some(reference));
        }
    }

    /// Whether rows such as `2:3`, or a reference in parentheses with an operator after it, such
    /// as `(A1):B2`, begin here.
    pub(super) fn begins_with_rows_or_a_group(&self) -> bool {
        let rest = &self.input[self.index..];
        if rest.starts_with('(') {
            let Ok(end) = self.call_end(self.index + 1) else {
                return false;
            };
            let after = &self.input[end..];
            let operand = after.trim_start();
            return operand.starts_with(':')
                || (operand.len() < after.len()
                    && operand.starts_with(|ch: char| {
                        is_formula_name_start(ch)
                            || ch.is_ascii_digit()
                            || matches!(ch, '$' | '\'' | '(')
                    }));
        }
        rest.trim_start_matches(|ch: char| ch.is_ascii_digit())
            .starts_with(':')
    }

    /// References with `:` between them, which binds tighter than the space of an intersection.
    fn try_parse_reference_span(
        &mut self,
        branches: bool,
    ) -> Result<Option<FormulaReference>, FormulaEvalError> {
        let start = self.index;
        let Some(mut reference) = self.try_parse_reference_term(branches)? else {
            self.index = start;
            return Ok(None);
        };
        loop {
            let end = self.index;
            self.skip_whitespace();
            if !self.consume_char(':') {
                self.index = end;
                return Ok(Some(reference));
            }
            self.skip_whitespace();
            let Some(right) = self.try_parse_reference_term(branches)? else {
                self.index = start;
                return Ok(None);
            };
            reference = reference_span(&reference, &right)?;
        }
    }

    fn try_parse_reference_term(
        &mut self,
        branches: bool,
    ) -> Result<Option<FormulaReference>, FormulaEvalError> {
        let start = self.index;
        if self.consume_char('(') {
            return self.try_parse_reference_group(start);
        }
        if let Some(name) = self.parse_identifier() {
            self.skip_whitespace();
            if self.consume_char('(') {
                let arguments_start = self.index;
                let reference = if is_reference_function_name(&name) {
                    self.parse_reference_function(&name)
                } else if branches
                    && (name.eq_ignore_ascii_case("IF") || name.eq_ignore_ascii_case("CHOOSE"))
                {
                    self.try_parse_selected_reference(&name)
                } else {
                    Ok(None)
                };
                match reference {
                    Ok(Some(_)) => {}
                    Ok(None) | Err(FormulaEvalError::Unsupported) => self.index = start,
                    Err(_) => self.index = self.call_end(arguments_start)?,
                }
                return reference;
            }
            self.index = start;
        }
        let Some((reference, next_index)) = self.try_parse_reference_set()? else {
            return Ok(None);
        };
        self.index = next_index;
        Ok(Some(reference))
    }

    /// A parenthesized reference or union such as `(A1:A3,C1:C3)`, after its `(`.
    fn try_parse_reference_group(
        &mut self,
        start: usize,
    ) -> Result<Option<FormulaReference>, FormulaEvalError> {
        let end = self.call_end(self.index)?;
        // A call in parentheses is an expression.
        let group = &self.input[self.index..end];
        let has_call = group
            .match_indices('(')
            .any(|(open, _)| group[..open].ends_with(is_formula_name_char));
        if has_call {
            self.index = start;
            return Ok(None);
        }
        let mut areas = Vec::new();
        let mut area_count = 0;
        loop {
            let Some(reference) = self.try_parse_reference_operand(false)? else {
                self.index = start;
                return Ok(None);
            };
            area_count += reference.len();
            areas.extend(reference.areas().iter().copied());
            self.skip_whitespace();
            if self.consume_char(')') {
                return FormulaReference::with_explicit_area_count(area_count, areas).map(Some);
            }
            if !self.consume_char(',') {
                self.index = start;
                return Ok(None);
            }
        }
    }

    /// The reference `IF` or `CHOOSE` selects, or `None` when it selects a value.
    fn try_parse_selected_reference(
        &mut self,
        name: &str,
    ) -> Result<Option<FormulaReference>, FormulaEvalError> {
        let arguments = self.call_arguments(self.index)?;
        let Some((selector, branches)) = arguments.spans.split_first() else {
            return Ok(None);
        };
        if !branches
            .iter()
            .any(|branch| self.span_reads_as_reference(branch))
        {
            return Ok(None);
        }
        self.index = selector.start;
        let selector = self.parse_typed_comparison()?;
        if matches!(selector, FormulaValueProbe::Array(_)) {
            return Ok(None);
        }
        let selector = self.typed_number(selector)?;
        let index = if name.eq_ignore_ascii_case("IF") {
            usize::from(selector == 0.0)
        } else if selector >= 1.0 {
            selector as usize - 1
        } else {
            return Err(FormulaEvalError::Value);
        };
        let Some(branch) = branches.get(index).filter(|branch| !branch.is_empty()) else {
            return Ok(None);
        };
        self.index = branch.start;
        let reference = self.try_parse_reference_operand(true)?;
        if reference.is_some() && self.index != branch.end {
            return Ok(None);
        }
        self.index = arguments.end;
        Ok(reference)
    }

    /// The value of a reference operand: one cell's value, a range as an array, or, where ranges
    /// are not arrays, the cell of the range in the formula's own row or column.
    pub(super) fn reference_value(
        &mut self,
        reference: &FormulaReference,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        if reference.areas().len() != 1 {
            return Err(FormulaEvalError::Value);
        }
        let (sheet_id, rect) = reference.single_area()?;
        let mut cell = (rect.row_first, rect.col_first);
        if rect.row_first != rect.row_last || rect.col_first != rect.col_last {
            if self.evaluator.range_operands_are_arrays {
                return self.typed_range_array(sheet_id, rect);
            }
            cell = implicit_intersection_cell(rect, self.current_position)
                .ok_or(FormulaEvalError::Value)?;
        }
        self.evaluator.lookup_result_at(sheet_id, cell.0, cell.1)
    }
}
