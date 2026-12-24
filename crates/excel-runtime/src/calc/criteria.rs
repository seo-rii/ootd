//! Criteria: the conditions of `COUNTIF`, `SUMIFS`, their relatives, and the database functions.

use super::range_values::{RangeValues, ValueKey};
use super::*;
use std::borrow::Cow;
use std::rc::Rc;

/// What a criterion compares cells with.
#[derive(Debug, Clone, PartialEq)]
enum Operand {
    /// Nothing after the operator: `"="` selects empty cells and `"<>"` the others.
    Blank,
    /// `""`: empty cells and empty text.
    EmptyText,
    /// A number, a logical, an error, or text without wildcards.
    Value(ValueKey),
    Number(f64),
    Pattern(Vec<FormulaWildcardToken>),
}

#[derive(Debug, Clone, PartialEq)]
pub(super) struct Criterion {
    operator: FormulaComparisonOperator,
    operand: Operand,
}

/// How text without an operator is compared.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum PlainText {
    Equals,
    /// The criteria ranges of database functions select text that begins with the criterion.
    BeginsWith,
}

impl Criterion {
    /// The criterion a criteria argument's value states.
    fn from_value(
        value: FormulaValueProbe,
        context: &CalcContext,
    ) -> Result<Self, FormulaEvalError> {
        let operand = match value {
            // An empty criterion cell is 0.
            FormulaValueProbe::Blank | FormulaValueProbe::Omitted => Operand::Number(0.0),
            FormulaValueProbe::Number(number) => Operand::Number(number),
            FormulaValueProbe::Bool(value) => Operand::Value(ValueKey::Bool(value)),
            FormulaValueProbe::Error(FormulaEvalError::Circular) => {
                return Err(FormulaEvalError::Circular);
            }
            FormulaValueProbe::Error(error) => match error.into_cell_value() {
                Some(CellValue::Error(error)) => {
                    Operand::Value(ValueKey::Error(error.as_lexical_str().to_string()))
                }
                _ => return Err(error),
            },
            FormulaValueProbe::Text(text) => {
                return Ok(Self::from_text(&text, PlainText::Equals, context));
            }
            FormulaValueProbe::Lambda { .. } | FormulaValueProbe::Array(_) => {
                return Err(FormulaEvalError::Value);
            }
        };
        Ok(Self {
            operator: FormulaComparisonOperator::Equal,
            operand,
        })
    }

    /// The criterion in a cell of a database function's criteria range; an empty cell has none.
    pub(super) fn from_database_cell(
        value: CellValue,
        context: &CalcContext,
    ) -> Result<Option<Self>, FormulaEvalError> {
        if let Some(text) = value.as_text() {
            return Ok(Some(Self::from_text(text, PlainText::BeginsWith, context)));
        }
        if matches!(value, CellValue::Blank) {
            return Ok(None);
        }
        Self::from_value(formula_value_probe_from_cell_value(value), context).map(Some)
    }

    fn from_text(text: &str, plain: PlainText, context: &CalcContext) -> Self {
        use FormulaComparisonOperator as Operator;
        let (operator, rest) = [
            ("<>", Operator::NotEqual),
            ("<=", Operator::LessThanOrEqual),
            (">=", Operator::GreaterThanOrEqual),
            ("=", Operator::Equal),
            ("<", Operator::LessThan),
            (">", Operator::GreaterThan),
        ]
        .into_iter()
        .find_map(|(prefix, operator)| Some((Some(operator), text.strip_prefix(prefix)?)))
        .unwrap_or((None, text));
        let orders = matches!(
            operator,
            Some(
                Operator::LessThan
                    | Operator::LessThanOrEqual
                    | Operator::GreaterThan
                    | Operator::GreaterThanOrEqual
            )
        );
        let operand = if rest.is_empty() {
            match (operator, plain) {
                (Some(_), _) => Operand::Blank,
                (None, PlainText::Equals) => Operand::EmptyText,
                // Any text begins with empty text.
                (None, PlainText::BeginsWith) => {
                    Operand::Pattern(vec![FormulaWildcardToken::AnySequence])
                }
            }
        } else if let Some(number) = numeric_text(rest, context) {
            Operand::Number(number)
        } else if rest.eq_ignore_ascii_case("TRUE") || rest.eq_ignore_ascii_case("FALSE") {
            Operand::Value(ValueKey::Bool(rest.eq_ignore_ascii_case("TRUE")))
        } else if rest.starts_with('#')
            && !matches!(
                CellError::from_lexical(&rest.to_ascii_uppercase()),
                CellError::UnknownLexical(_)
            )
        {
            Operand::Value(ValueKey::Error(rest.to_ascii_uppercase()))
        } else if !orders && operator.is_none() && plain == PlainText::BeginsWith {
            let mut tokens = formula_wildcard_tokens(rest, true);
            tokens.push(FormulaWildcardToken::AnySequence);
            Operand::Pattern(tokens)
        } else if !orders && rest.contains(['*', '?', '~']) {
            Operand::Pattern(formula_wildcard_tokens(rest, true))
        } else {
            Operand::Value(ValueKey::Text(rest.to_lowercase()))
        };
        Self {
            operator: operator.unwrap_or(Operator::Equal),
            operand,
        }
    }

    /// Whether a cell has the operand's value; `None` is an empty cell.
    fn equals(&self, value: Option<&CellValue>, context: &CalcContext) -> bool {
        match &self.operand {
            Operand::Blank => value.is_none(),
            Operand::EmptyText => {
                value.is_none_or(|value| value.as_text().is_some_and(str::is_empty))
            }
            Operand::Number(expected) => match value {
                Some(CellValue::Number(actual)) => actual == expected,
                Some(value) => value
                    .as_text()
                    .and_then(|text| numeric_text(text, context))
                    .is_some_and(|actual| actual == *expected),
                None => false,
            },
            Operand::Value(ValueKey::Bool(expected)) => {
                matches!(value, Some(CellValue::Bool(actual)) if actual == expected)
            }
            Operand::Value(ValueKey::Error(expected)) => {
                matches!(value, Some(CellValue::Error(actual)) if actual.as_lexical_str() == expected)
            }
            Operand::Value(ValueKey::Text(expected)) => value
                .and_then(CellValue::as_text)
                .is_some_and(|text| text.to_lowercase() == *expected),
            Operand::Value(ValueKey::Number(_)) => false,
            Operand::Pattern(tokens) => value.and_then(CellValue::as_text).is_some_and(|text| {
                formula_wildcard_tokens_match(tokens, &formula_wildcard_chars(text, true), false)
            }),
        }
    }

    pub(super) fn matches(&self, value: Option<&CellValue>, context: &CalcContext) -> bool {
        let value = value.filter(|value| !matches!(value, CellValue::Blank));
        match self.operator {
            FormulaComparisonOperator::Equal => self.equals(value, context),
            FormulaComparisonOperator::NotEqual => !self.equals(value, context),
            operator => {
                // Ordering compares values of one type only.
                let ordering = match (&self.operand, value) {
                    (Operand::Number(expected), Some(CellValue::Number(actual))) => {
                        actual.partial_cmp(expected)
                    }
                    (Operand::Value(ValueKey::Bool(expected)), Some(CellValue::Bool(actual))) => {
                        Some(actual.cmp(expected))
                    }
                    (Operand::Value(ValueKey::Text(expected)), Some(value)) => value
                        .as_text()
                        .map(|text| text.to_lowercase().as_str().cmp(expected.as_str())),
                    _ => None,
                };
                ordering.is_some_and(|ordering| operator.holds(ordering))
            }
        }
    }

    /// The key whose equal values are exactly the matching cells.
    fn key(&self) -> Option<ValueKey> {
        if self.operator != FormulaComparisonOperator::Equal {
            return None;
        }
        match &self.operand {
            Operand::Number(number) => Some(ValueKey::number(*number)),
            Operand::Value(key) => Some(key.clone()),
            Operand::Blank | Operand::EmptyText | Operand::Pattern(_) => None,
        }
    }
}

struct Condition {
    values: Rc<RangeValues>,
    criterion: Criterion,
}

impl Condition {
    fn holds_at(&self, offset: u64, context: &CalcContext) -> bool {
        self.criterion.matches(self.values.get(offset), context)
    }

    /// The positions of the matching stored values.
    fn matching(&self, context: &CalcContext) -> Cow<'_, [u32]> {
        match self.criterion.key() {
            Some(key) => Cow::Borrowed(self.values.equal_to(&key, context)),
            None => Cow::Owned(
                self.values
                    .iter()
                    .enumerate()
                    .filter(|(_, (_, value))| self.criterion.matches(Some(value), context))
                    .map(|(position, _)| position as u32)
                    .collect(),
            ),
        }
    }
}

/// The offsets at which every condition holds, or `None` when that includes empty cells.
fn matching_offsets(conditions: &[Condition], context: &CalcContext) -> Option<Vec<u64>> {
    let selective = |condition: &&Condition| !condition.criterion.matches(None, context);
    // Start from the fewest candidates: equal values are looked up, other criteria are scanned.
    let (first, positions) = conditions
        .iter()
        .filter(|condition| condition.criterion.key().is_some())
        .map(|condition| (condition, condition.matching(context)))
        .min_by_key(|(_, positions)| positions.len())
        .or_else(|| {
            let condition = conditions.iter().find(selective)?;
            Some((condition, condition.matching(context)))
        })?;
    Some(
        positions
            .iter()
            .map(|position| first.values.entry(*position).0)
            .filter(|offset| {
                conditions.iter().all(|condition| {
                    std::ptr::eq(condition, first) || condition.holds_at(*offset, context)
                })
            })
            .collect(),
    )
}

fn count_matches(conditions: &[Condition], cells: u64, context: &CalcContext) -> u64 {
    if let Some(offsets) = matching_offsets(conditions, context) {
        return offsets.len() as u64;
    }
    // Every condition holds for an empty cell, so count the cells where one does not.
    let mut excluded = conditions
        .iter()
        .flat_map(|condition| condition.values.iter().map(|(offset, _)| offset))
        .filter(|offset| {
            conditions
                .iter()
                .any(|condition| !condition.holds_at(*offset, context))
        })
        .collect::<Vec<_>>();
    excluded.sort_unstable();
    excluded.dedup();
    cells - excluded.len() as u64
}

/// The numbers at the offsets where every condition holds. An error among them is the result.
fn matching_numbers(
    conditions: &[Condition],
    numbers: &RangeValues,
    context: &CalcContext,
) -> Result<Vec<f64>, FormulaEvalError> {
    let mut matching = Vec::new();
    let mut take = |value: Option<&CellValue>| match value {
        Some(CellValue::Number(number)) => {
            matching.push(*number);
            Ok(())
        }
        Some(CellValue::Error(error)) => Err(formula_eval_error_from_cell_error(error.clone())),
        _ => Ok(()),
    };
    if let Some(offsets) = matching_offsets(conditions, context) {
        for offset in offsets {
            take(numbers.get(offset))?;
        }
    } else {
        for (offset, value) in numbers.iter() {
            if conditions
                .iter()
                .all(|condition| condition.holds_at(offset, context))
            {
                take(Some(value))?;
            }
        }
    }
    Ok(matching)
}

/// The conditional aggregates.
pub(super) const CRITERIA_FUNCTION_NAMES: [&str; 8] = [
    "COUNTIF",
    "COUNTIFS",
    "SUMIF",
    "SUMIFS",
    "AVERAGEIF",
    "AVERAGEIFS",
    "MINIFS",
    "MAXIFS",
];

impl FormulaParser<'_, '_, '_> {
    /// A conditional aggregate whose name and `(` are consumed. A criterion that is an array
    /// gives an array of results.
    pub(super) fn parse_criteria_function(
        &mut self,
        name: &str,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let name = name.to_ascii_uppercase();
        let several = name.ends_with('S');
        let counts = name.starts_with("COUNT");
        let mut value_range = None;
        if several && !counts {
            value_range = Some(self.parse_reference_argument()?);
            self.expect_argument_separator()?;
        }
        let mut ranges = Vec::new();
        let mut criteria = Vec::new();
        loop {
            ranges.push(self.parse_reference_argument()?);
            self.expect_argument_separator()?;
            self.skip_whitespace();
            criteria.push(if matches!(self.peek_char(), Some(',' | ')')) {
                FormulaValueProbe::Omitted
            } else {
                self.parse_typed_comparison()?
            });
            self.skip_whitespace();
            if self.consume_char(')') {
                break;
            }
            self.expect_argument_separator()?;
            if !several {
                if counts {
                    return Err(FormulaEvalError::Unsupported);
                }
                // The value range has the criteria range's size, from its own first cell.
                let (sheet_id, rect) = self.parse_reference_argument()?;
                let (_, shape) = ranges[0];
                value_range = Some((
                    sheet_id,
                    Rect {
                        row_first: rect.row_first,
                        row_last: rect.row_first + (shape.row_last - shape.row_first),
                        col_first: rect.col_first,
                        col_last: rect.col_first + (shape.col_last - shape.col_first),
                    },
                ));
                self.skip_whitespace();
                if !self.consume_char(')') {
                    return Err(FormulaEvalError::Unsupported);
                }
                break;
            }
        }
        let (_, shape) = ranges[0];
        if ranges
            .iter()
            .chain(&value_range)
            .any(|(_, rect)| rect.width() != shape.width() || rect.height() != shape.height())
        {
            return Err(FormulaEvalError::Value);
        }
        let cells = u64::from(shape.width()) * u64::from(shape.height());
        let numbers = match value_range {
            Some((sheet_id, rect)) => Some(self.evaluator.range_values(sheet_id, rect)?),
            None if counts => None,
            None => Some(self.evaluator.range_values(ranges[0].0, ranges[0].1)?),
        };
        let ranges = ranges
            .into_iter()
            .map(|(sheet_id, rect)| self.evaluator.range_values(sheet_id, rect))
            .collect::<Result<Vec<_>, _>>()?;
        let context = self.evaluator.context;
        formula_map_elements(criteria, |criteria| {
            let conditions = ranges
                .iter()
                .zip(criteria)
                .map(|(values, criterion)| {
                    Ok(Condition {
                        values: Rc::clone(values),
                        criterion: Criterion::from_value(criterion, context)?,
                    })
                })
                .collect::<Result<Vec<_>, FormulaEvalError>>()?;
            let Some(numbers) = numbers.as_ref() else {
                return Ok(count_matches(&conditions, cells, context) as f64);
            };
            let numbers = matching_numbers(&conditions, numbers, context)?;
            match name.as_str() {
                "SUMIF" | "SUMIFS" => Ok(numbers.iter().sum()),
                "MINIFS" => Ok(numbers.into_iter().reduce(f64::min).unwrap_or(0.0)),
                "MAXIFS" => Ok(numbers.into_iter().reduce(f64::max).unwrap_or(0.0)),
                _ if numbers.is_empty() => Err(FormulaEvalError::Div0),
                _ => Ok(numbers.iter().sum::<f64>() / numbers.len() as f64),
            }
        })
    }

    fn expect_argument_separator(&mut self) -> Result<(), FormulaEvalError> {
        self.skip_whitespace();
        if self.consume_char(',') {
            Ok(())
        } else {
            Err(FormulaEvalError::Unsupported)
        }
    }
}
