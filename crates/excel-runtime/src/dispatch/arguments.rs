//! Checks that the members of many objects share.

use super::super::{ExcelRuntime, RuntimeWorkbook, om_value_is_omitted};
use office_common::{OmError, OmErrorCode, OmResult, OmValue, SheetId, WorkbookHandle};

/// A worksheet of an open workbook.
#[derive(Debug, Clone, Copy)]
pub(super) struct Place {
    pub(super) workbook: WorkbookHandle,
    pub(super) sheet_id: SheetId,
}

pub(super) fn argument(args: &[OmValue], index: usize) -> Option<&OmValue> {
    args.get(index).filter(|value| !om_value_is_omitted(value))
}

pub(super) fn at_most(label: &str, args: &[OmValue], count: usize) -> OmResult<()> {
    if args.len() <= count {
        return Ok(());
    }
    Err(OmError::invalid_argument(format!(
        "{label} takes at most {count} arguments"
    )))
}

pub(super) fn number(value: impl Into<f64>) -> OmValue {
    OmValue::Number(value.into())
}

/// The position, counted from zero, that an index counted from one names among `count` places.
pub(super) fn position(value: &OmValue, label: &str, count: usize) -> OmResult<usize> {
    let index = integer_arg(value, label)?;
    usize::try_from(index)
        .ok()
        .and_then(|index| index.checked_sub(1))
        .filter(|index| *index < count)
        .ok_or_else(|| refused(label, "is out of range"))
}

pub(super) fn refused(member: &str, detail: &str) -> OmError {
    OmError::new(OmErrorCode::InvalidArgument, format!("{member} {detail}"))
}

pub(super) fn number_arg(value: &OmValue, member: &str) -> OmResult<f64> {
    match value {
        OmValue::Number(number) if number.is_finite() => Ok(*number),
        OmValue::Bool(value) => Ok(if *value { -1.0 } else { 0.0 }),
        OmValue::Text(text) => text
            .trim()
            .parse::<f64>()
            .ok()
            .filter(|number| number.is_finite())
            .ok_or_else(|| OmError::type_mismatch(format!("{member} must be a number"))),
        _ => Err(OmError::type_mismatch(format!("{member} must be a number"))),
    }
}

pub(super) fn integer_arg(value: &OmValue, member: &str) -> OmResult<i32> {
    let number = number_arg(value, member)?.round_ties_even();
    if number.abs() > f64::from(i32::MAX) {
        return Err(refused(member, "is out of range"));
    }
    Ok(number as i32)
}

pub(super) fn bool_arg(value: &OmValue, member: &str) -> OmResult<bool> {
    Ok(number_arg(value, member)? != 0.0)
}

pub(super) fn text_arg(value: &OmValue, member: &str) -> OmResult<String> {
    match value {
        OmValue::Text(text) if !text.is_empty() => Ok(text.clone()),
        _ => Err(OmError::type_mismatch(format!("{member} must be text"))),
    }
}

pub(crate) fn no_arguments(label: &str, args: &[OmValue]) -> OmResult<()> {
    if args.is_empty() {
        return Ok(());
    }
    Err(OmError::invalid_argument(format!(
        "{label} does not accept arguments"
    )))
}

impl ExcelRuntime {
    pub(super) fn editable_workbook(
        &mut self,
        workbook: WorkbookHandle,
    ) -> OmResult<&mut RuntimeWorkbook> {
        let runtime = self.runtime_workbook_mut(workbook)?;
        if runtime.read_only {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "cannot modify a read-only workbook",
            ));
        }
        Ok(runtime)
    }

    /// Ends an edit of a workbook as other edits do.
    pub(super) fn finish_edit(&mut self, workbook: WorkbookHandle, changed: bool) -> OmResult<()> {
        if changed {
            self.runtime_workbook_mut(workbook)?.mark_semantic_dirty();
        }
        self.find_state = None;
        self.cut_copy_mode = None;
        self.clipboard = None;
        Ok(())
    }
}

/// The formula of a validation or a conditional format, without its equals sign. Like Excel, it
/// refuses references to tables and other workbooks and array constants.
pub(super) fn rule_formula(text: &str, label: &str) -> OmResult<String> {
    let formula = text.strip_prefix('=').unwrap_or(text).trim();
    let (mut quote, mut depth) = (None, 0_i32);
    for ch in formula.chars() {
        match (quote, ch) {
            (Some(open), ch) if ch == open => quote = None,
            (Some(_), _) => {}
            (None, '"' | '\'') => quote = Some(ch),
            (None, '(') => depth += 1,
            (None, ')') if depth > 0 => depth -= 1,
            (None, ')') => return Err(refused(label, "is not a formula")),
            (None, '[' | '{') => {
                return Err(refused(
                    label,
                    "must not refer to a table or another workbook or have an array constant",
                ));
            }
            (None, _) => {}
        }
    }
    if formula.is_empty() || quote.is_some() || depth != 0 {
        return Err(refused(label, "is not a formula"));
    }
    Ok(formula.to_string())
}

/// Whether the formula of a rule names a worksheet. A conditional format that does has to be one of
/// the extensions, and no rule that does may go to another workbook.
pub(super) fn names_worksheet(formula: &str) -> bool {
    let mut quote = None;
    for (index, ch) in formula.char_indices() {
        match (quote, ch) {
            (Some(open), ch) if ch == open => quote = None,
            (Some(_), _) => {}
            (None, '"' | '\'') => quote = Some(ch),
            (None, '!') => {
                // Error values such as #REF! end so as well.
                let before = formula[..index]
                    .trim_end_matches(|ch: char| ch.is_ascii_uppercase() || ch == '/' || ch == '0');
                if !before.ends_with('#') {
                    return true;
                }
            }
            (None, _) => {}
        }
    }
    false
}

#[cfg(test)]
mod tests {
    use super::names_worksheet;

    #[test]
    fn formulas_name_worksheets_outside_of_texts_and_errors() {
        for formula in [
            "Sheet1!A1",
            "'it''s \"5\"'!A1>0",
            "A1=\"a\"&Sheet1!$A$1",
            "Sheet1!#REF!",
            "IF(#REF!=1,Sheet1!A1)",
        ] {
            assert!(names_worksheet(formula), "{formula}");
        }
        for formula in [
            "A1=\"Sheet1!A1\"",
            "#REF!",
            "#REF!$A$1=\"it's\"",
            "IF(A1=#DIV/0!,#NUM!,#VALUE!)",
            "'a!b'",
        ] {
            assert!(!names_worksheet(formula), "{formula}");
        }
    }
}
