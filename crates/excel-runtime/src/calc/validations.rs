//! Whether a cell meets its data validation.

use super::*;
use excel_model::{DataValidation, RuleOperator, ValidationKind, rule_anchor, rule_formula_at};

/// Whether a comparison of a rule holds. The two operands of a range may come in any order.
pub(super) fn holds(operator: RuleOperator, value: f64, first: f64, second: f64) -> bool {
    let is_between = (first.min(second)..=first.max(second)).contains(&value);
    match operator {
        RuleOperator::Between => is_between,
        RuleOperator::NotBetween => !is_between,
        RuleOperator::Equal => value == first,
        RuleOperator::NotEqual => value != first,
        RuleOperator::Greater => value > first,
        RuleOperator::Less => value < first,
        RuleOperator::GreaterOrEqual => value >= first,
        RuleOperator::LessOrEqual => value <= first,
    }
}

/// The texts of a list that is a string literal.
fn listed_texts(formula: &str) -> Option<Vec<String>> {
    let text = formula.strip_prefix('"')?.strip_suffix('"')?;
    let has_other_quotes = text.replace("\"\"", "").contains('"');
    (!has_other_quotes).then(|| {
        text.replace("\"\"", "\"")
            .split(',')
            .map(|item| item.trim().to_string())
            .collect()
    })
}

impl FormulaEvaluator<'_> {
    /// `Validation.Value` of a cell with this validation.
    pub(crate) fn meets_validation(
        &mut self,
        sheet_id: SheetId,
        key: (u32, u32),
        validation: &DataValidation,
        formats: &CellFormats<'_>,
    ) -> Result<bool, FormulaEvalError> {
        let value = match self.cell_value_or_blank(sheet_id, key.0, key.1) {
            Ok(value) => formula_value_probe_from_cell_value(value),
            Err(FormulaEvalError::Unsupported) => return Err(FormulaEvalError::Unsupported),
            Err(error) => FormulaValueProbe::Error(error),
        };
        let is_list = validation.kind == ValidationKind::List;
        let is_blank = matches!(value, FormulaValueProbe::Blank);
        if is_blank && (is_list || validation.ignores_blank) {
            return Ok(!is_list);
        }
        let anchor = rule_anchor(&validation.ranges);
        let formula = |formula: &Option<String>| {
            formula
                .as_ref()
                .map(|formula| rule_formula_at(formula, anchor, key))
        };
        let (first, second) = (formula(&validation.first), formula(&validation.second));
        let measured = match (validation.kind, &value) {
            (ValidationKind::Any, _) => return Ok(true),
            (ValidationKind::List, _) => {
                return match first {
                    Some(list) => self.is_listed(sheet_id, key, &list, &value, formats),
                    None => Ok(false),
                };
            }
            (ValidationKind::Custom, _) => {
                let Some(first) = first else {
                    return Ok(false);
                };
                return match self.evaluate_formula_text(sheet_id, &first, Some(key)) {
                    Ok(CellValue::Bool(value)) => Ok(value),
                    Ok(CellValue::Number(value)) => Ok(value != 0.0),
                    Err(FormulaEvalError::Unsupported) => Err(FormulaEvalError::Unsupported),
                    Ok(_) | Err(_) => Ok(false),
                };
            }
            (ValidationKind::TextLength, value) => {
                match formula_text_from_value_probe(value.clone()) {
                    Ok(text) => text.encode_utf16().count() as f64,
                    Err(_) => return Ok(false),
                }
            }
            (_, FormulaValueProbe::Number(value)) => *value,
            (_, FormulaValueProbe::Blank) => 0.0,
            _ => return Ok(false),
        };
        if validation.kind == ValidationKind::Whole && measured.fract() != 0.0 {
            return Ok(false);
        }
        let mut operand = |formula: Option<String>| -> Result<Option<f64>, FormulaEvalError> {
            let Some(formula) = formula else {
                return Ok(Some(0.0));
            };
            match self.evaluate_formula_text(sheet_id, &formula, Some(key)) {
                Ok(CellValue::Number(value)) => Ok(Some(value)),
                Err(FormulaEvalError::Unsupported) => Err(FormulaEvalError::Unsupported),
                Ok(_) | Err(_) => Ok(None),
            }
        };
        let (Some(first), Some(second)) = (operand(first)?, operand(second)?) else {
            return Ok(false);
        };
        Ok(holds(validation.operator, measured, first, second))
    }

    /// Whether a value is in a list. Excel compares texts with typed lists as they are spelled,
    /// and with the cells of a range without regard to case.
    fn is_listed(
        &mut self,
        sheet_id: SheetId,
        key: (u32, u32),
        list: &str,
        value: &FormulaValueProbe,
        formats: &CellFormats<'_>,
    ) -> Result<bool, FormulaEvalError> {
        if let Some(texts) = listed_texts(list) {
            return Ok(texts.iter().any(|item| match value {
                FormulaValueProbe::Number(value) => formats.criterion_number(item) == Some(*value),
                FormulaValueProbe::Bool(value) => item == if *value { "TRUE" } else { "FALSE" },
                FormulaValueProbe::Text(text) => text == item,
                _ => false,
            }));
        }
        let list = self
            .with_a1_table_references(list, sheet_id, Some(key))
            .into_owned();
        let items = match self.evaluate_formula_value_probe_text(sheet_id, &list, Some(key)) {
            Ok(FormulaValueProbe::Array(items)) => items.values,
            Ok(FormulaValueProbe::Lambda { .. } | FormulaValueProbe::Omitted) => Vec::new(),
            Ok(item) => formula_cell_value_from_probe(item).into_iter().collect(),
            Err(FormulaEvalError::Unsupported) => return Err(FormulaEvalError::Unsupported),
            Err(_) => return Ok(false),
        };
        Ok(items.iter().any(|item| match (value, item) {
            (FormulaValueProbe::Number(value), CellValue::Number(item)) => value == item,
            (FormulaValueProbe::Bool(value), CellValue::Bool(item)) => value == item,
            (FormulaValueProbe::Text(value), item) => item
                .as_text()
                .is_some_and(|item| item.to_lowercase() == value.to_lowercase()),
            _ => false,
        }))
    }
}
