//! Checks that the members of many objects share.

use super::super::{ExcelRuntime, RuntimeWorkbook};
use office_common::{OmError, OmErrorCode, OmResult, OmValue, WorkbookHandle};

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

pub(super) fn no_arguments(label: &str, args: &[OmValue]) -> OmResult<()> {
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
