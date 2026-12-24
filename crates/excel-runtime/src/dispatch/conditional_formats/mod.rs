//! Conditional formats: `Range.FormatConditions` and the rules in it.
//!
//! As in Excel, relative references in the formulas that a rule is given start from the active
//! cell, and so do those that `Formula1` and `Formula2` report. The collection of a range holds
//! the rules of any of its cells, in the order in which they come.

mod look;
mod scales;

use super::super::calc::CellFormats;
use super::super::{ExcelRuntime, RuntimeObjectKind, XL_CREATOR_CODE};
use super::arguments::{
    argument, at_most, bool_arg, integer_arg, names_worksheet, no_arguments, number, position,
    refused, rule_formula, text_arg,
};
use super::validation::{OPERATORS, named_value, rule_areas, shown_formula, value_number};
use excel_model::{
    ConditionKind, ConditionalFormat, DatePeriod, TextCondition, WorkbookState, rule_anchor,
    rule_formula_at, set_rule_ranges,
};
use excel_xlsx::LoadedXlsxWorkbook;
use look::RuleBorder;
use office_common::{
    ObjectHandle, OmError, OmErrorCode, OmResult, OmValue, RangeArea, RangeSet, Rect, SheetId,
    SheetScope, WorkbookHandle,
};
use scales::{RuleColor, new_bar, new_icons, new_scale};

/// `XlFormatConditionType`.
const XL_CELL_VALUE: i32 = 1;
const XL_EXPRESSION: i32 = 2;
const XL_COLOR_SCALE: i32 = 3;
const XL_DATA_BAR: i32 = 4;
const XL_TOP_10: i32 = 5;
const XL_ICON_SETS: i32 = 6;
const XL_UNIQUE_VALUES: i32 = 8;
const XL_TEXT_STRING: i32 = 9;
const XL_BLANKS: i32 = 10;
const XL_TIME_PERIOD: i32 = 11;
const XL_ABOVE_AVERAGE: i32 = 12;
const XL_NO_BLANKS: i32 = 13;
const XL_ERRORS: i32 = 16;
const XL_NO_ERRORS: i32 = 17;

/// The text conditions in the order of `XlContainsOperator`, which starts at 0.
const TEXT_CONDITIONS: [TextCondition; 4] = [
    TextCondition::Contains,
    TextCondition::DoesNotContain,
    TextCondition::BeginsWith,
    TextCondition::EndsWith,
];

/// The periods in the order of `XlTimePeriods`, which starts at 0.
const PERIODS: [DatePeriod; 10] = [
    DatePeriod::Today,
    DatePeriod::Yesterday,
    DatePeriod::LastSevenDays,
    DatePeriod::ThisWeek,
    DatePeriod::LastWeek,
    DatePeriod::LastMonth,
    DatePeriod::Tomorrow,
    DatePeriod::NextWeek,
    DatePeriod::NextMonth,
    DatePeriod::ThisMonth,
];

/// The most values that `Top10.Rank` selects, and the most percent of them.
const LAST_RANK: i32 = 1000;
const LAST_PERCENT: i32 = 100;

/// A rule of a worksheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct RulePlace {
    pub(crate) workbook: WorkbookHandle,
    pub(crate) sheet_id: SheetId,
    /// What the worksheet knows the rule by.
    pub(crate) key: u32,
}

/// The part of a rule that an object stands for. Points and icons are counted from zero.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum RulePart {
    Rule,
    Font,
    Interior,
    Borders,
    Border(RuleBorder),
    ColorCriteria,
    ColorCriterion(usize),
    IconCriteria,
    IconCriterion(usize),
    MinPoint,
    MaxPoint,
    BarBorder,
    NegativeBar,
    Color(RuleColor),
}

impl RulePart {
    fn name(self) -> &'static str {
        match self {
            Self::Rule => "FormatCondition",
            Self::Font => "Font",
            Self::Interior => "Interior",
            Self::Borders => "Borders",
            Self::Border(_) => "Border",
            Self::ColorCriteria => "ColorScaleCriteria",
            Self::ColorCriterion(_) => "ColorScaleCriterion",
            Self::IconCriteria => "IconCriteria",
            Self::IconCriterion(_) => "IconCriterion",
            Self::MinPoint | Self::MaxPoint => "ConditionValue",
            Self::BarBorder => "DataBarBorder",
            Self::NegativeBar => "NegativeBarFormat",
            Self::Color(_) => "FormatColor",
        }
    }
}

/// The class and the `Type` of a rule's object.
fn class(kind: &ConditionKind) -> (&'static str, i32) {
    match kind {
        ConditionKind::CellValue(_) => ("FormatCondition", XL_CELL_VALUE),
        ConditionKind::Expression => ("FormatCondition", XL_EXPRESSION),
        ConditionKind::ColorScale(_) => ("ColorScale", XL_COLOR_SCALE),
        ConditionKind::DataBar(_) => ("Databar", XL_DATA_BAR),
        ConditionKind::IconSet(_) => ("IconSetCondition", XL_ICON_SETS),
        ConditionKind::Top { .. } => ("Top10", XL_TOP_10),
        ConditionKind::Average { .. } => ("AboveAverage", XL_ABOVE_AVERAGE),
        ConditionKind::Text { .. } => ("FormatCondition", XL_TEXT_STRING),
        ConditionKind::Period(_) => ("FormatCondition", XL_TIME_PERIOD),
        ConditionKind::Unique | ConditionKind::Duplicate => ("UniqueValues", XL_UNIQUE_VALUES),
        ConditionKind::Blanks => ("FormatCondition", XL_BLANKS),
        ConditionKind::NoBlanks => ("FormatCondition", XL_NO_BLANKS),
        ConditionKind::Errors => ("FormatCondition", XL_ERRORS),
        ConditionKind::NoErrors => ("FormatCondition", XL_NO_ERRORS),
        ConditionKind::Unknown => ("FormatCondition", 0),
    }
}

/// Whether the rule draws in every cell instead of giving some of them a format.
fn is_scale(kind: &ConditionKind) -> bool {
    matches!(
        kind,
        ConditionKind::ColorScale(_) | ConditionKind::DataBar(_) | ConditionKind::IconSet(_)
    )
}

/// `XlAboveBelow` of a rule about the average.
fn above_below(below: bool, includes_equal: bool, deviations: u32) -> OmValue {
    number(match (below, includes_equal, deviations) {
        (false, _, 1..) => 4,
        (true, _, 1..) => 5,
        (false, false, 0) => 0,
        (true, false, 0) => 1,
        (false, true, 0) => 2,
        (true, true, 0) => 3,
    })
}

/// Whether the first version of the format cannot state a rule.
fn needs_extension(rule: &ConditionalFormat) -> bool {
    rule.formulas.iter().any(|formula| names_worksheet(formula))
        || matches!(&rule.kind, ConditionKind::IconSet(icons)
            if icons.set > scales::LAST_PLAIN_SET || !icons.icons.is_empty())
}

/// Puts a rule of `workbook` among the extensions if it has to be there.
pub(super) fn put_among_extensions(
    workbook: &LoadedXlsxWorkbook,
    rule: &mut ConditionalFormat,
) -> OmResult<()> {
    if needs_extension(rule) && !rule.extension {
        rule.format = workbook.inline_rule_format(&rule.format)?;
        rule.extension = true;
    }
    Ok(())
}

impl ExcelRuntime {
    /// Puts rules among the extensions that look at another worksheet since the workbook was as
    /// in `before`.
    pub(super) fn extend_changed_rules(
        &mut self,
        workbook: WorkbookHandle,
        before: &WorkbookState,
    ) -> OmResult<()> {
        let loaded = &mut self.editable_workbook(workbook)?.loaded;
        let mut moved = Vec::new();
        for (&sheet, data) in loaded.state.worksheet_data() {
            let old = before.worksheet_data().get(&sheet);
            let old = old
                .map(|data| data.conditional_formats())
                .unwrap_or_default();
            for rule in data.conditional_formats() {
                let stayed = |old: &ConditionalFormat| old.formulas == rule.formulas;
                if rule.extension
                    || !needs_extension(rule)
                    || old.iter().any(|old| old.key == rule.key && stayed(old))
                {
                    continue;
                }
                let mut rule = rule.clone();
                put_among_extensions(loaded, &mut rule)?;
                moved.push((sheet, rule));
            }
        }
        for (sheet, rule) in moved {
            let worksheet = loaded.state.worksheet_data_for_sheet_mut(sheet)?;
            worksheet.replace_conditional_format(rule);
        }
        Ok(())
    }

    fn rule(&self, place: RulePlace) -> OmResult<&ConditionalFormat> {
        self.runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?
            .conditional_format(place.key)
            .ok_or_else(|| {
                OmError::new(
                    OmErrorCode::NotFound,
                    "the conditional format is not on the worksheet any more",
                )
            })
    }

    fn rule_object(&mut self, place: RulePlace, part: RulePart) -> OmValue {
        OmValue::Object(self.register_object(RuntimeObjectKind::FormatCondition { place, part }))
    }

    /// Puts a changed rule in the place of the old one. A rule that the first version of the
    /// format cannot state goes to the extensions.
    fn store_rule(&mut self, place: RulePlace, mut rule: ConditionalFormat) -> OmResult<()> {
        let runtime = self.editable_workbook(place.workbook)?;
        put_among_extensions(&runtime.loaded, &mut rule)?;
        let changed = runtime
            .loaded
            .state
            .worksheet_data_for_sheet_mut(place.sheet_id)?
            .replace_conditional_format(rule);
        self.finish_edit(place.workbook, changed)
    }

    /// `Range.FormatConditions`, or one of its items.
    pub(crate) fn range_format_conditions(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        rule_areas(range)?;
        if !args.is_empty() {
            return self.format_condition(workbook, range, args);
        }
        Ok(OmValue::Object(self.register_object(
            RuntimeObjectKind::FormatConditions {
                workbook,
                range: range.clone(),
            },
        )))
    }

    fn format_condition(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let [index] = args else {
            return Err(OmError::invalid_argument(
                "FormatConditions.Item takes one Index argument",
            ));
        };
        let (sheet_id, areas) = rule_areas(range)?;
        let rules = self
            .runtime_workbook(workbook)?
            .worksheet(sheet_id)?
            .conditional_formats_of(&areas);
        let index = position(index, "FormatConditions.Item Index", rules.len())?;
        let place = RulePlace {
            workbook,
            sheet_id,
            key: rules[index].key,
        };
        Ok(self.rule_object(place, RulePart::Rule))
    }

    pub(crate) fn dispatch_get_format_conditions(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        if matches!(member, "Item" | "_Default") {
            return self.format_condition(workbook, range, args);
        }
        no_arguments(&format!("FormatConditions.{member}"), args)?;
        let (sheet_id, areas) = rule_areas(range)?;
        Ok(match member {
            "Application" => OmValue::Object(self.root_application()),
            "Creator" => number(XL_CREATOR_CODE),
            "Parent" => OmValue::Object(self.register_range_set_handle(workbook, range.clone()).0),
            "Count" => {
                let worksheet = self.runtime_workbook(workbook)?.worksheet(sheet_id)?;
                number(worksheet.conditional_formats_of(&areas).len() as u32)
            }
            _ => {
                return Err(OmError::unsupported(format!(
                    "FormatConditions.{member} is not implemented"
                )));
            }
        })
    }

    pub(crate) fn dispatch_invoke_format_conditions(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("FormatConditions.{member}");
        let (sheet_id, areas) = rule_areas(range)?;
        let is_simple = matches!(
            member,
            "Delete"
                | "AddAboveAverage"
                | "AddDatabar"
                | "AddIconSetCondition"
                | "AddTop10"
                | "AddUniqueValues"
        );
        if is_simple {
            no_arguments(&label, args)?;
        }
        let kind = match member {
            "Delete" => {
                let changed = self
                    .editable_workbook(workbook)?
                    .loaded
                    .state
                    .worksheet_data_for_sheet_mut(sheet_id)?
                    .clear_conditional_formats(&areas);
                self.finish_edit(workbook, changed)?;
                return Ok(OmValue::Empty);
            }
            "Add" => {
                let (kind, formulas) =
                    self.stated_condition(workbook, rule_anchor(&areas), &label, args)?;
                let rule = ConditionalFormat::new(areas, kind, formulas);
                return self.add_rule(workbook, sheet_id, rule);
            }
            "AddAboveAverage" => ConditionKind::Average {
                below: false,
                includes_equal: false,
                deviations: 0,
            },
            "AddColorScale" => {
                let [colors] = args else {
                    return Err(OmError::invalid_argument(format!(
                        "{label} takes one ColorScaleType argument"
                    )));
                };
                new_scale(integer_arg(colors, &format!("{label} ColorScaleType"))?)
                    .ok_or_else(|| refused(&format!("{label} ColorScaleType"), "must be 2 or 3"))?
            }
            "AddDatabar" => new_bar(),
            "AddIconSetCondition" => new_icons(),
            "AddTop10" => ConditionKind::Top {
                rank: 10,
                percent: false,
                bottom: false,
            },
            "AddUniqueValues" => ConditionKind::Unique,
            _ => return self.dispatch_get_format_conditions(workbook, range, member, args),
        };
        let rule = ConditionalFormat::new(areas, kind, Vec::new());
        self.add_rule(workbook, sheet_id, rule)
    }

    /// Adds a rule that comes last. Rules that the object model adds stop those after them, as in
    /// Excel.
    fn add_rule(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        mut rule: ConditionalFormat,
    ) -> OmResult<OmValue> {
        rule.stops = !is_scale(&rule.kind);
        rule.extension = rule.formulas.iter().any(|formula| names_worksheet(formula));
        let key = self
            .editable_workbook(workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet_mut(sheet_id)?
            .add_conditional_format(rule);
        self.finish_edit(workbook, true)?;
        let place = RulePlace {
            workbook,
            sheet_id,
            key,
        };
        Ok(self.rule_object(place, RulePart::Rule))
    }

    /// What the arguments of `Add` and `Modify` say: `Type`, `Operator`, `Formula1`, `Formula2`,
    /// `String`, `TextOperator`, and `DateOperator`.
    fn stated_condition(
        &self,
        workbook: WorkbookHandle,
        anchor: (u32, u32),
        label: &str,
        args: &[OmValue],
    ) -> OmResult<(ConditionKind, Vec<String>)> {
        at_most(label, args, 8)?;
        let needed = |index: usize, name: &str| {
            argument(args, index)
                .ok_or_else(|| OmError::invalid_argument(format!("{label} needs {name}")))
        };
        let kind = match integer_arg(needed(0, "a Type")?, &format!("{label} Type"))? {
            XL_CELL_VALUE => ConditionKind::CellValue(named_value(
                &OPERATORS,
                1,
                needed(1, "an Operator for a cell value")?,
                &format!("{label} Operator"),
            )?),
            XL_EXPRESSION => ConditionKind::Expression,
            XL_TEXT_STRING => ConditionKind::Text {
                condition: named_value(
                    &TEXT_CONDITIONS,
                    0,
                    needed(5, "a TextOperator for a text")?,
                    &format!("{label} TextOperator"),
                )?,
                text: text_arg(
                    needed(4, "a String for a text")?,
                    &format!("{label} String"),
                )?,
            },
            XL_TIME_PERIOD => ConditionKind::Period(named_value(
                &PERIODS,
                0,
                needed(6, "a DateOperator for a time period")?,
                &format!("{label} DateOperator"),
            )?),
            XL_BLANKS => ConditionKind::Blanks,
            XL_NO_BLANKS => ConditionKind::NoBlanks,
            XL_ERRORS => ConditionKind::Errors,
            XL_NO_ERRORS => ConditionKind::NoErrors,
            XL_COLOR_SCALE | XL_DATA_BAR | XL_TOP_10 | XL_ICON_SETS | XL_UNIQUE_VALUES
            | XL_ABOVE_AVERAGE => {
                return Err(refused(
                    &format!("{label} Type"),
                    "has a method of its own to add it",
                ));
            }
            _ => {
                return Err(refused(
                    &format!("{label} Type"),
                    "does not have that value",
                ));
            }
        };
        if let Some(formula) = kind.stated_formula(anchor) {
            return Ok((kind, vec![formula]));
        }
        let count = match kind {
            ConditionKind::CellValue(operator) => 1 + usize::from(operator.takes_two()),
            _ => 1,
        };
        let formats = CellFormats::new(
            self.runtime_workbook(workbook)?
                .loaded
                .support_parts
                .styles_summary
                .as_ref(),
            self.calc_context(workbook)?,
        );
        let origin = self.name_reference_anchor(workbook);
        let formulas = ["Formula1", "Formula2"][..count]
            .iter()
            .zip(2..)
            .map(|(name, index)| {
                let value = needed(index, name)?;
                let formula = operand(&kind, value, &formats, &format!("{label} {name}"))?;
                Ok(rule_formula_at(&formula, origin, anchor))
            })
            .collect::<OmResult<_>>()?;
        Ok((kind, formulas))
    }

    pub(crate) fn dispatch_get_rule(
        &mut self,
        place: RulePlace,
        part: RulePart,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match (part, member) {
            (RulePart::Rule | RulePart::Borders, "Borders" | "Item" | "_Default")
                if !args.is_empty() =>
            {
                self.rule_look_of(place)?;
                let border = RuleBorder::from_args(args)?;
                return Ok(self.rule_object(place, RulePart::Border(border)));
            }
            (RulePart::Rule, "ColorScaleCriteria" | "IconCriteria")
            | (RulePart::ColorCriteria | RulePart::IconCriteria, "Item" | "_Default")
                if !args.is_empty() =>
            {
                return self.rule_criterion(place, member, args);
            }
            _ => {}
        }
        let rule = self.rule(place)?;
        let class = match part {
            RulePart::Rule => class(&rule.kind).0,
            part => part.name(),
        };
        let label = format!("{class}.{member}");
        no_arguments(&label, args)?;
        match member {
            "Application" => return Ok(OmValue::Object(self.root_application())),
            "Creator" => return Ok(number(XL_CREATOR_CODE)),
            "Parent" if part != RulePart::Rule => {
                return Ok(self.rule_object(place, RulePart::Rule));
            }
            "Parent" | "AppliesTo" if part == RulePart::Rule => {
                let scope = SheetScope::Single(place.sheet_id);
                let areas = rule
                    .ranges
                    .iter()
                    .map(|range| RangeArea::new(scope, *range));
                let areas = areas.collect::<OmResult<_>>()?;
                let range = RangeSet::new(self.workbook_model(place.workbook)?.id, areas)?;
                let range = self.register_range_set_handle(place.workbook, range);
                return Ok(OmValue::Object(range.0));
            }
            _ => {}
        }
        let value = match part {
            RulePart::Rule => self.rule_member(place, member)?,
            RulePart::Font | RulePart::Interior | RulePart::Borders | RulePart::Border(_) => {
                self.rule_look_member(place, part, member)?
            }
            _ => self.scale_part_member(place, part, member)?,
        };
        value.ok_or_else(|| OmError::unsupported(format!("{label} is not implemented")))
    }

    /// A member of a rule itself, or `None` where its class has no such one.
    fn rule_member(&mut self, place: RulePlace, member: &str) -> OmResult<Option<OmValue>> {
        let origin = self.name_reference_anchor(place.workbook);
        let rule = self.rule(place)?;
        let formula = |index: usize| {
            let anchor = rule_anchor(&rule.ranges);
            let formula = match rule.formulas.get(index) {
                Some(formula) => formula.clone(),
                None if index == 0 => rule.kind.stated_formula(anchor).unwrap_or_default(),
                None => String::new(),
            };
            let formula = rule_formula_at(&formula, anchor, origin);
            // The condition itself is a formula even where it is a number.
            OmValue::Text(
                if rule.kind == ConditionKind::Expression && !formula.is_empty() {
                    format!("={formula}")
                } else {
                    shown_formula(&formula)
                },
            )
        };
        let is_condition = class(&rule.kind).0 == "FormatCondition";
        Ok(Some(match (member, &rule.kind) {
            ("Type", ConditionKind::Unknown) => return Ok(None),
            ("Type", kind) => number(class(kind).1),
            ("Priority", _) => number(rule.priority),
            ("StopIfTrue", _) => OmValue::Bool(rule.stops),
            ("PTCondition", _) => OmValue::Bool(rule.pivot),
            // The selected cells. The other scopes are about pivot tables.
            ("ScopeType", _) if !rule.pivot => number(0),
            ("Formula1", _) if is_condition => formula(0),
            ("Formula2", _) if is_condition => formula(1),
            ("Formula", kind) if is_scale(kind) => formula(0),
            ("Operator", ConditionKind::CellValue(operator)) => {
                value_number(&OPERATORS, 1, operator)
            }
            ("Text", ConditionKind::Text { text, .. }) => OmValue::Text(text.clone()),
            ("TextOperator", ConditionKind::Text { condition, .. }) => {
                value_number(&TEXT_CONDITIONS, 0, condition)
            }
            ("DateOperator", ConditionKind::Period(period)) => value_number(&PERIODS, 0, period),
            ("Rank", ConditionKind::Top { rank, .. }) => number(*rank),
            ("Percent", ConditionKind::Top { percent, .. }) => OmValue::Bool(*percent),
            ("TopBottom", ConditionKind::Top { bottom, .. }) => number(u32::from(!bottom)),
            (
                "AboveBelow",
                ConditionKind::Average {
                    below,
                    includes_equal,
                    deviations,
                },
            ) => above_below(*below, *includes_equal, *deviations),
            ("NumStdDev", ConditionKind::Average { deviations, .. }) => number(*deviations),
            ("DupeUnique", kind @ (ConditionKind::Unique | ConditionKind::Duplicate)) => {
                number(u32::from(*kind == ConditionKind::Duplicate))
            }
            (
                "CalcFor",
                ConditionKind::Top { .. }
                | ConditionKind::Average { .. }
                | ConditionKind::Unique
                | ConditionKind::Duplicate,
            ) if !rule.pivot => number(0),
            ("Font" | "Interior" | "Borders", kind) if !is_scale(kind) => {
                let part = match member {
                    "Font" => RulePart::Font,
                    "Interior" => RulePart::Interior,
                    _ => RulePart::Borders,
                };
                self.rule_object(place, part)
            }
            ("NumberFormat", kind) if !is_scale(kind) => {
                let format = self.rule_look_of(place)?.number_format;
                format.map_or(OmValue::Null, OmValue::Text)
            }
            (_, kind) if is_scale(kind) => return self.scale_member(place, member),
            _ => return Ok(None),
        }))
    }

    pub(crate) fn dispatch_set_rule(
        &mut self,
        place: RulePlace,
        part: RulePart,
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        let rule = self.rule(place)?;
        let class = match part {
            RulePart::Rule => class(&rule.kind).0,
            part => part.name(),
        };
        let label = format!("{class}.{member}");
        no_arguments(&label, args)?;
        self.editable_workbook(place.workbook)?;
        let is_known = match part {
            RulePart::Rule => self.set_rule_member(place, member, value, &label)?,
            RulePart::Font | RulePart::Interior | RulePart::Borders | RulePart::Border(_) => {
                self.set_rule_look(place, part, member, value)?
            }
            _ => self.set_scale_part(place, part, member, value, &label)?,
        };
        if !is_known {
            return Err(OmError::unsupported(format!("{label} is not writable")));
        }
        Ok(())
    }

    /// Sets a member of a rule itself. False where its class has no such one that can be set.
    fn set_rule_member(
        &mut self,
        place: RulePlace,
        member: &str,
        value: &OmValue,
        label: &str,
    ) -> OmResult<bool> {
        if member == "Priority" {
            let priority = u32::try_from(integer_arg(value, label)?)
                .ok()
                .filter(|priority| *priority > 0)
                .ok_or_else(|| refused(label, "must be 1 or more"))?;
            self.move_rule(place, priority)?;
            return Ok(true);
        }
        let mut rule = self.rule(place)?.clone();
        let anchor = rule_anchor(&rule.ranges);
        match (member, &mut rule.kind) {
            ("StopIfTrue", kind) => {
                let stops = bool_arg(value, label)?;
                if stops && is_scale(kind) {
                    return Err(refused(label, "cannot be true for scales, bars, and icons"));
                }
                rule.stops = stops;
            }
            ("NumberFormat", kind) if !is_scale(kind) => {
                self.set_rule_number_format(place, value, label)?;
                return Ok(true);
            }
            ("Text", ConditionKind::Text { text, .. }) => *text = text_arg(value, label)?,
            ("TextOperator", ConditionKind::Text { condition, .. }) => {
                *condition = named_value(&TEXT_CONDITIONS, 0, value, label)?;
            }
            ("DateOperator", ConditionKind::Period(period)) => {
                *period = named_value(&PERIODS, 0, value, label)?;
            }
            ("Rank", ConditionKind::Top { rank, percent, .. }) => {
                let last = if *percent { LAST_PERCENT } else { LAST_RANK };
                *rank = u32::try_from(integer_arg(value, label)?)
                    .ok()
                    .filter(|rank| (1..=last as u32).contains(rank))
                    .ok_or_else(|| refused(label, &format!("must be from 1 to {last}")))?;
            }
            ("Percent", ConditionKind::Top { rank, percent, .. }) => {
                *percent = bool_arg(value, label)?;
                if *percent && *rank > LAST_PERCENT as u32 {
                    return Err(refused(label, "needs a rank of 100 or less"));
                }
            }
            ("TopBottom", ConditionKind::Top { bottom, .. }) => {
                *bottom = named_value(&[true, false], 0, value, label)?;
            }
            (
                "AboveBelow",
                ConditionKind::Average {
                    below,
                    includes_equal,
                    deviations,
                },
            ) => {
                let stated = named_value(&[0, 1, 2, 3, 4, 5], 0, value, label)?;
                *below = stated % 2 == 1;
                *includes_equal = matches!(stated, 2 | 3);
                *deviations = if stated >= 4 { (*deviations).max(1) } else { 0 };
            }
            ("NumStdDev", ConditionKind::Average { deviations, .. }) => {
                if *deviations == 0 {
                    return Err(refused(
                        label,
                        "needs AboveBelow to be about standard deviations",
                    ));
                }
                *deviations = u32::try_from(integer_arg(value, label)?)
                    .ok()
                    .filter(|count| (1..=3).contains(count))
                    .ok_or_else(|| refused(label, "must be from 1 to 3"))?;
            }
            ("DupeUnique", kind @ (ConditionKind::Unique | ConditionKind::Duplicate)) => {
                let kinds = [false, true];
                *kind = if named_value(&kinds, 0, value, label)? {
                    ConditionKind::Duplicate
                } else {
                    ConditionKind::Unique
                };
            }
            ("Formula", kind) if is_scale(kind) => {
                let formula = text_arg(value, label)?;
                rule.formulas = if formula.is_empty() {
                    Vec::new()
                } else {
                    let origin = self.name_reference_anchor(place.workbook);
                    let formula = rule_formula(&formula, label)?;
                    vec![rule_formula_at(&formula, origin, anchor)]
                };
            }
            (_, kind) if is_scale(kind) => {
                return self.set_scale_member(place, member, value, label);
            }
            _ => return Ok(false),
        }
        if let Some(formula) = rule.kind.stated_formula(anchor)
            && matches!(member, "Text" | "TextOperator" | "DateOperator")
        {
            rule.formulas = vec![formula];
        }
        self.store_rule(place, rule)?;
        Ok(true)
    }

    fn move_rule(&mut self, place: RulePlace, priority: u32) -> OmResult<()> {
        if self.rule(place)?.priority == priority {
            return Ok(());
        }
        let changed = self
            .editable_workbook(place.workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet_mut(place.sheet_id)?
            .move_conditional_format(place.key, priority);
        self.finish_edit(place.workbook, changed)
    }

    pub(crate) fn dispatch_invoke_rule(
        &mut self,
        place: RulePlace,
        part: RulePart,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("{}.{member}", class(&self.rule(place)?.kind).0);
        match (part, member) {
            (RulePart::Rule, "Delete") => {
                no_arguments(&label, args)?;
                let changed = self
                    .editable_workbook(place.workbook)?
                    .loaded
                    .state
                    .worksheet_data_for_sheet_mut(place.sheet_id)?
                    .delete_conditional_format(place.key);
                self.finish_edit(place.workbook, changed)?;
            }
            (RulePart::Rule, "SetFirstPriority") => {
                no_arguments(&label, args)?;
                self.move_rule(place, 1)?;
            }
            (RulePart::Rule, "SetLastPriority") => {
                no_arguments(&label, args)?;
                self.move_rule(place, u32::MAX)?;
            }
            (RulePart::Rule, "Modify") => {
                self.editable_workbook(place.workbook)?;
                let mut rule = self.rule(place)?.clone();
                if class(&rule.kind).0 != "FormatCondition" || rule.kind == ConditionKind::Unknown {
                    return Err(OmError::unsupported(format!("{label} is not implemented")));
                }
                let anchor = rule_anchor(&rule.ranges);
                (rule.kind, rule.formulas) =
                    self.stated_condition(place.workbook, anchor, &label, args)?;
                self.store_rule(place, rule)?;
            }
            (RulePart::Rule, "ModifyAppliesToRange") => {
                let [OmValue::Object(range)] = args else {
                    return Err(OmError::invalid_argument(format!(
                        "{label} takes one Range argument"
                    )));
                };
                let areas = self.new_rule_areas(place, *range, &label)?;
                let mut rule = self.rule(place)?.clone();
                set_rule_ranges(&mut rule, areas);
                self.store_rule(place, rule)?;
            }
            (RulePart::MinPoint | RulePart::MaxPoint, "Modify") => {
                self.modify_threshold(place, part, args)?;
            }
            _ => return self.dispatch_get_rule(place, part, member, args),
        }
        Ok(OmValue::Empty)
    }

    fn new_rule_areas(
        &self,
        place: RulePlace,
        range: ObjectHandle,
        label: &str,
    ) -> OmResult<Vec<Rect>> {
        let RuntimeObjectKind::Range {
            workbook, range, ..
        } = self.runtime_object(range)?
        else {
            return Err(OmError::type_mismatch(format!("{label} takes a Range")));
        };
        let (sheet_id, areas) = rule_areas(&range)?;
        if (workbook, sheet_id) != (place.workbook, place.sheet_id) {
            return Err(refused(label, "takes a range of the same worksheet"));
        }
        Ok(areas)
    }
}

/// An operand of a condition as a file has it, with relative references that start from the
/// active cell.
fn operand(
    kind: &ConditionKind,
    value: &OmValue,
    formats: &CellFormats<'_>,
    label: &str,
) -> OmResult<String> {
    let text = match value {
        OmValue::Bool(value) => return Ok(if *value { "TRUE" } else { "FALSE" }.to_string()),
        OmValue::Number(number) => return Ok(number.to_string()),
        OmValue::Text(text) if text.is_empty() => {
            return Err(refused(label, "must not be empty"));
        }
        value => text_arg(value, label)?,
    };
    if text.starts_with('=') {
        return rule_formula(&text, label);
    }
    if *kind == ConditionKind::Expression {
        return Err(refused(label, "must be a formula that starts with ="));
    }
    Ok(match formats.criterion_number(&text) {
        Some(number) => number.to_string(),
        None => format!("\"{}\"", text.replace('"', "\"\"")),
    })
}
