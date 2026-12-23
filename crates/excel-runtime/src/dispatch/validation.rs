//! Data validation: `Range.Validation`.
//!
//! As in Excel, relative references in the formulas of `Add` and `Modify` start from the active
//! cell, and so do those that `Formula1` and `Formula2` report.

use super::super::calc::{CellFormats, FormulaEvaluator};
use super::super::{ExcelRuntime, RuntimeObjectKind, XL_CREATOR_CODE};
use super::arguments::{
    argument, at_most, bool_arg, integer_arg, no_arguments, number, refused, rule_formula,
};
use excel_model::{
    DataValidation, RangeValidation, RuleOperator, ValidationAlert, ValidationKind, add_range,
    rule_anchor, rule_formula_at, set_rule_ranges,
};
use office_common::{OmError, OmResult, OmValue, RangeSet, Rect, SheetId, WorkbookHandle};

/// The kinds in the order of `XlDVType`, which starts at 0.
const KINDS: [ValidationKind; 8] = [
    ValidationKind::Any,
    ValidationKind::Whole,
    ValidationKind::Decimal,
    ValidationKind::List,
    ValidationKind::Date,
    ValidationKind::Time,
    ValidationKind::TextLength,
    ValidationKind::Custom,
];

/// The alerts in the order of `XlDVAlertStyle`, which starts at 1.
const ALERTS: [ValidationAlert; 3] = [
    ValidationAlert::Stop,
    ValidationAlert::Warning,
    ValidationAlert::Information,
];

/// The operators in the order of `XlFormatConditionOperator`, which starts at 1.
pub(super) const OPERATORS: [RuleOperator; 8] = [
    RuleOperator::Between,
    RuleOperator::NotBetween,
    RuleOperator::Equal,
    RuleOperator::NotEqual,
    RuleOperator::Greater,
    RuleOperator::Less,
    RuleOperator::GreaterOrEqual,
    RuleOperator::LessOrEqual,
];

/// The last value of `XlIMEMode`.
const LAST_IME_MODE: i32 = 10;
/// The most characters of a title, and of a message or an argument.
const LONGEST_TITLE: usize = 32;
const LONGEST_TEXT: usize = 255;

/// The value that an enumeration argument names, given those that start at `first`.
pub(super) fn named_value<T: Copy>(
    values: &[T],
    first: i32,
    value: &OmValue,
    label: &str,
) -> OmResult<T> {
    integer_arg(value, label)?
        .checked_sub(first)
        .and_then(|index| values.get(usize::try_from(index).ok()?))
        .copied()
        .ok_or_else(|| refused(label, "does not have that value"))
}

/// The number of a value in an enumeration that starts at `first`.
pub(super) fn value_number<T: PartialEq>(values: &[T], first: u32, value: &T) -> OmValue {
    let index = values.iter().position(|other| other == value);
    number(first + index.unwrap_or_default() as u32)
}

/// Text of a file's formula as a member shows it: a constant as it is, and anything else as a
/// formula.
pub(super) fn shown_formula(formula: &str) -> String {
    if formula.is_empty() || formula.parse::<f64>().is_ok() {
        return formula.to_string();
    }
    format!("={formula}")
}

fn shown_operand(kind: ValidationKind, formula: Option<&str>) -> String {
    let Some(formula) = formula else {
        return String::new();
    };
    let listed = formula
        .strip_prefix('"')
        .and_then(|text| text.strip_suffix('"'))
        .filter(|_| kind == ValidationKind::List);
    listed.map_or_else(
        || shown_formula(formula),
        |listed| listed.replace("\"\"", "\""),
    )
}

fn no_validation() -> OmError {
    OmError::invalid_state("Validation needs a range whose cells all have the same validation")
}

/// The cells of a range, each of them once.
pub(super) fn rule_areas(range: &RangeSet) -> OmResult<(SheetId, Vec<Rect>)> {
    let (sheet_id, rects) = ExcelRuntime::range_set_single_sheet_rects(range)?;
    let mut areas = Vec::new();
    for rect in rects {
        add_range(&mut areas, rect);
    }
    Ok((sheet_id, areas))
}

fn text_of(value: &OmValue, longest: usize, label: &str) -> OmResult<String> {
    let text = match value {
        OmValue::Text(text) => text.clone(),
        OmValue::Number(number) => number.to_string(),
        OmValue::Empty | OmValue::Null => String::new(),
        _ => return Err(OmError::type_mismatch(format!("{label} must be text"))),
    };
    if text.encode_utf16().count() > longest {
        return Err(refused(
            label,
            &format!("has more than {longest} characters"),
        ));
    }
    Ok(text)
}

/// An operand as a file has it, with relative references that start from the active cell.
fn operand(
    kind: ValidationKind,
    value: &OmValue,
    formats: &CellFormats<'_>,
    label: &str,
) -> OmResult<Option<String>> {
    let text = match value {
        OmValue::Bool(value) => return Ok(Some(if *value { "TRUE" } else { "FALSE" }.into())),
        OmValue::Number(number) => number.to_string(),
        value => text_of(value, LONGEST_TEXT, label)?,
    };
    if text.trim().is_empty() {
        return Ok(None);
    }
    if text.starts_with('=') {
        return rule_formula(&text, label).map(Some);
    }
    match kind {
        ValidationKind::Any => Ok(None),
        ValidationKind::List => Ok(Some(format!("\"{}\"", text.replace('"', "\"\"")))),
        ValidationKind::Custom => Err(refused(label, "must be a formula that starts with =")),
        _ => formats
            .criterion_number(&text)
            .map(|number| Some(number.to_string()))
            .ok_or_else(|| refused(label, "must be a number, a date, a time, or a formula")),
    }
}

impl ExcelRuntime {
    /// `Range.Validation`.
    pub(crate) fn range_validation(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        no_arguments("Range.Validation", args)?;
        rule_areas(range)?;
        Ok(OmValue::Object(self.register_object(
            RuntimeObjectKind::Validation {
                workbook,
                range: range.clone(),
            },
        )))
    }

    /// The validation that all cells of a range have.
    fn shared_validation(
        &self,
        workbook: WorkbookHandle,
        range: &RangeSet,
    ) -> OmResult<&DataValidation> {
        let (sheet_id, areas) = rule_areas(range)?;
        match self
            .runtime_workbook(workbook)?
            .worksheet(sheet_id)?
            .validation_of(&areas)
        {
            RangeValidation::One(validation) => Ok(validation),
            RangeValidation::None | RangeValidation::Mixed => Err(no_validation()),
        }
    }

    pub(crate) fn dispatch_get_validation(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        no_arguments(&format!("Validation.{member}"), args)?;
        match member {
            "Application" => return Ok(OmValue::Object(self.root_application())),
            "Creator" => return Ok(number(XL_CREATOR_CODE)),
            "Parent" => {
                let range = self.register_range_set_handle(workbook, range.clone());
                return Ok(OmValue::Object(range.0));
            }
            "Value" => return self.meets_validation(workbook, range).map(OmValue::Bool),
            _ => {}
        }
        let origin = self.name_reference_anchor(workbook);
        let validation = self.shared_validation(workbook, range)?;
        let formula = |formula: &Option<String>| {
            let anchor = rule_anchor(&validation.ranges);
            let formula = formula
                .as_ref()
                .map(|formula| rule_formula_at(formula, anchor, origin));
            OmValue::Text(shown_operand(validation.kind, formula.as_deref()))
        };
        let text = |text: &String| OmValue::Text(text.clone());
        Ok(match member {
            "Type" => value_number(&KINDS, 0, &validation.kind),
            "AlertStyle" => value_number(&ALERTS, 1, &validation.alert),
            "Operator" => value_number(&OPERATORS, 1, &validation.operator),
            "Formula1" => formula(&validation.first),
            "Formula2" => formula(&validation.second),
            "IgnoreBlank" => OmValue::Bool(validation.ignores_blank),
            "InCellDropdown" => OmValue::Bool(validation.shows_list),
            "ShowInput" => OmValue::Bool(validation.shows_input),
            "ShowError" => OmValue::Bool(validation.shows_error),
            "InputTitle" => text(&validation.texts.input_title),
            "InputMessage" => text(&validation.texts.input_message),
            "ErrorTitle" => text(&validation.texts.error_title),
            "ErrorMessage" => text(&validation.texts.error_message),
            "IMEMode" => number(validation.ime_mode),
            _ => {
                return Err(OmError::unsupported(format!(
                    "Validation.{member} is not implemented"
                )));
            }
        })
    }

    /// `Validation.Value`: whether the upper left cell meets its validation.
    fn meets_validation(&self, workbook: WorkbookHandle, range: &RangeSet) -> OmResult<bool> {
        let (sheet_id, rects) = Self::range_set_single_sheet_rects(range)?;
        let key = (rects[0].row_first, rects[0].col_first);
        let runtime = self.runtime_workbook(workbook)?;
        let Some(validation) = runtime.worksheet(sheet_id)?.validation_at(key) else {
            return Ok(true);
        };
        let context = self.calc_context(workbook)?;
        let formats = CellFormats::new(
            runtime.loaded.support_parts.styles_summary.as_ref(),
            self.calc_context(workbook)?,
        );
        let meets = FormulaEvaluator::of_rules(&runtime.loaded.state, &context)
            .meets_validation(sheet_id, key, validation, &formats);
        self.commit_calc_context(&context);
        meets.map_err(|_| {
            OmError::unsupported("Validation.Value cannot evaluate the formula of the validation")
        })
    }

    pub(crate) fn dispatch_set_validation(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        let label = format!("Validation.{member}");
        no_arguments(&label, args)?;
        let (sheet_id, areas) = rule_areas(range)?;
        self.editable_workbook(workbook)?;
        let mut validation = self.shared_validation(workbook, range)?.clone();
        set_rule_ranges(&mut validation, areas);
        let old = validation.clone();
        match member {
            "IgnoreBlank" => validation.ignores_blank = bool_arg(value, &label)?,
            "InCellDropdown" => validation.shows_list = bool_arg(value, &label)?,
            "ShowInput" => validation.shows_input = bool_arg(value, &label)?,
            "ShowError" => validation.shows_error = bool_arg(value, &label)?,
            "InputTitle" => validation.texts.input_title = text_of(value, LONGEST_TITLE, &label)?,
            "InputMessage" => {
                validation.texts.input_message = text_of(value, LONGEST_TEXT, &label)?;
            }
            "ErrorTitle" => validation.texts.error_title = text_of(value, LONGEST_TITLE, &label)?,
            "ErrorMessage" => {
                validation.texts.error_message = text_of(value, LONGEST_TEXT, &label)?;
            }
            "IMEMode" => {
                validation.ime_mode = u8::try_from(integer_arg(value, &label)?)
                    .ok()
                    .filter(|mode| i32::from(*mode) <= LAST_IME_MODE)
                    .ok_or_else(|| refused(&label, "does not have that value"))?;
            }
            _ => {
                return Err(OmError::unsupported(format!("{label} is not writable")));
            }
        }
        if validation == old {
            return Ok(());
        }
        self.store_validation(workbook, sheet_id, validation)
    }

    fn store_validation(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        validation: DataValidation,
    ) -> OmResult<()> {
        self.editable_workbook(workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet_mut(sheet_id)?
            .set_validation(validation);
        self.finish_edit(workbook, true)
    }

    pub(crate) fn dispatch_invoke_validation(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("Validation.{member}");
        let (sheet_id, areas) = rule_areas(range)?;
        match member {
            "Delete" => {
                no_arguments(&label, args)?;
                let changed = self
                    .editable_workbook(workbook)?
                    .loaded
                    .state
                    .worksheet_data_for_sheet_mut(sheet_id)?
                    .clear_validations(&areas);
                self.finish_edit(workbook, changed)?;
            }
            "Add" => {
                let worksheet = self.editable_workbook(workbook)?.worksheet(sheet_id)?;
                if worksheet.validation_of(&areas) != RangeValidation::None {
                    return Err(OmError::invalid_state(
                        "Validation.Add needs cells without a validation; delete it first",
                    ));
                }
                if argument(args, 0).is_none() {
                    return Err(OmError::invalid_argument("Validation.Add needs a Type"));
                }
                let new = DataValidation {
                    ranges: areas,
                    ..DataValidation::default()
                };
                let new = self.stated_validation(workbook, new, &label, args)?;
                self.store_validation(workbook, sheet_id, new)?;
            }
            "Modify" => {
                self.editable_workbook(workbook)?;
                let mut new = self.shared_validation(workbook, range)?.clone();
                set_rule_ranges(&mut new, areas);
                let new = self.stated_validation(workbook, new, &label, args)?;
                self.store_validation(workbook, sheet_id, new)?;
            }
            _ => return self.dispatch_get_validation(workbook, range, member, args),
        }
        Ok(OmValue::Empty)
    }

    /// A validation with what the arguments of `Add` and `Modify` say: `Type`, `AlertStyle`,
    /// `Operator`, `Formula1`, and `Formula2`.
    fn stated_validation(
        &self,
        workbook: WorkbookHandle,
        mut validation: DataValidation,
        label: &str,
        args: &[OmValue],
    ) -> OmResult<DataValidation> {
        at_most(label, args, 5)?;
        let old_kind = validation.kind;
        if let Some(kind) = argument(args, 0) {
            validation.kind = named_value(&KINDS, 0, kind, &format!("{label} Type"))?;
        }
        if let Some(alert) = argument(args, 1) {
            validation.alert = named_value(&ALERTS, 1, alert, &format!("{label} AlertStyle"))?;
        }
        if let Some(operator) = argument(args, 2) {
            validation.operator =
                named_value(&OPERATORS, 1, operator, &format!("{label} Operator"))?;
        }
        let kind = validation.kind;
        // What a list or a formula says means nothing to the other kinds.
        let is_measure = |kind| {
            !matches!(
                kind,
                ValidationKind::Any | ValidationKind::List | ValidationKind::Custom
            )
        };
        if kind != old_kind && !(is_measure(kind) && is_measure(old_kind)) {
            validation.first = None;
            validation.second = None;
        }
        let formats = CellFormats::new(
            self.runtime_workbook(workbook)?
                .loaded
                .support_parts
                .styles_summary
                .as_ref(),
            self.calc_context(workbook)?,
        );
        let (origin, anchor) = (
            self.name_reference_anchor(workbook),
            rule_anchor(&validation.ranges),
        );
        for (index, name, place) in [
            (3, "Formula1", &mut validation.first),
            (4, "Formula2", &mut validation.second),
        ] {
            if let Some(value) = argument(args, index) {
                *place = operand(kind, value, &formats, &format!("{label} {name}"))?
                    .map(|formula| rule_formula_at(&formula, origin, anchor));
            }
        }
        if kind == ValidationKind::Any {
            validation.first = None;
        } else if validation.first.is_none() {
            return Err(refused(label, "needs Formula1 for this Type"));
        }
        if !is_measure(kind) || !validation.operator.takes_two() {
            validation.second = None;
        } else if validation.second.is_none() {
            return Err(refused(label, "needs Formula2 for this Operator"));
        }
        Ok(validation)
    }
}
