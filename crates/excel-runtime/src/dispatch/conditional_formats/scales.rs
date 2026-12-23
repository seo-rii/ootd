//! Color scales, data bars, and icon sets.

use super::super::super::{ExcelRuntime, RuntimeObjectKind, XL_CREATOR_CODE};
use super::super::arguments::{
    argument, at_most, bool_arg, integer_arg, no_arguments, number, position, refused,
    rule_formula, text_arg,
};
use super::super::formats::values;
use super::super::validation::{named_value, shown_formula, value_number};
use super::{RulePart, RulePlace, names_worksheet};
use excel_model::{
    BarAxis, BarDirection, ColorPoint, ConditionKind, DataBar, ExtendedBar, IconChoice, IconSet,
    StyleColor, Threshold, ThresholdKind, icon_count, rule_formula_at,
};
use excel_xlsx::WorkbookColors;
use office_common::{OmError, OmResult, OmValue, WorkbookHandle};

/// The kinds in the order of `XlConditionValueTypes`, which starts at 0.
const THRESHOLDS: [ThresholdKind; 8] = [
    ThresholdKind::Number,
    ThresholdKind::Lowest,
    ThresholdKind::Highest,
    ThresholdKind::Percent,
    ThresholdKind::Formula,
    ThresholdKind::Percentile,
    ThresholdKind::AutomaticLow,
    ThresholdKind::AutomaticHigh,
];

/// The axes in the order of `XlDataBarAxisPosition`, which starts at 0.
const AXES: [BarAxis; 3] = [BarAxis::Automatic, BarAxis::Middle, BarAxis::None];

/// `xlContext`, `xlLTR`, and `xlRTL`.
const DIRECTIONS: [(i32, BarDirection); 3] = [
    (-5002, BarDirection::Context),
    (-5003, BarDirection::LeftToRight),
    (-5004, BarDirection::RightToLeft),
];

/// `XlFormatConditionOperator` of a threshold.
const XL_GREATER: i32 = 5;
const XL_GREATER_EQUAL: i32 = 7;

const XL_ICON_NONE: i32 = -1;
const XL_CUSTOM_SET: i32 = -1;

/// The last set that the first version of the format knows.
pub(super) const LAST_PLAIN_SET: u8 = 17;
const DEFAULT_SET: u8 = 4;

/// The icons of each `XlIconSet`, which starts at 1, as `XlIcon`. The icon of the lowest values
/// comes first.
const ICON_SETS: [&[i32]; 20] = [
    &[3, 2, 1],
    &[6, 5, 4],
    &[9, 8, 7],
    &[12, 11, 10],
    &[16, 15, 14],
    &[18, 17, 10],
    &[21, 20, 19],
    &[24, 23, 22],
    &[3, 26, 25, 1],
    &[6, 28, 27, 4],
    &[32, 31, 30, 29],
    &[38, 39, 40, 41],
    &[13, 12, 11, 10],
    &[3, 26, 2, 25, 1],
    &[6, 28, 5, 27, 4],
    &[37, 38, 39, 40, 41],
    &[36, 35, 34, 33, 32],
    &[44, 43, 42],
    &[47, 46, 45],
    &[52, 51, 50, 49, 48],
];

const RED: u32 = 0xFF_00_00;

/// A color of a rule. Points are counted from zero.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum RuleColor {
    Point(usize),
    Bar,
    BarBorder,
    Axis,
    Negative,
    NegativeBorder,
}

pub(super) fn new_scale(colors: i32) -> Option<ConditionKind> {
    let point = |kind, value, color| ColorPoint {
        threshold: Threshold::new(kind, value),
        color: StyleColor::rgb(color),
    };
    let (low, high) = (ThresholdKind::Lowest, ThresholdKind::Highest);
    Some(ConditionKind::ColorScale(match colors {
        2 => vec![point(low, None, 0xFF7128), point(high, None, 0xFFEF9C)],
        3 => vec![
            point(low, None, 0xF8696B),
            point(ThresholdKind::Percentile, Some("50"), 0xFFEB84),
            point(high, None, 0x63BE7B),
        ],
        _ => return None,
    }))
}

pub(super) fn new_bar() -> ConditionKind {
    ConditionKind::DataBar(Box::new(DataBar {
        low: Threshold::new(ThresholdKind::AutomaticLow, None),
        high: Threshold::new(ThresholdKind::AutomaticHigh, None),
        color: StyleColor::rgb(0x638EC6),
        shows_value: true,
        shortest: 0,
        longest: 100,
        extended: Some(ExtendedBar {
            gradient: true,
            border: None,
            direction: BarDirection::Context,
            negative_color: Some(StyleColor::rgb(RED)),
            negative_border: None,
            axis: BarAxis::Automatic,
            axis_color: Some(StyleColor::rgb(0)),
        }),
    }))
}

fn even_thresholds(set: u8) -> Vec<Threshold> {
    let count = icon_count(set);
    (0..count)
        .map(|place| {
            let percent = (place as f64 * 100.0 / count as f64).round();
            Threshold::new(ThresholdKind::Percent, Some(&percent.to_string()))
        })
        .collect()
}

pub(super) fn new_icons() -> ConditionKind {
    ConditionKind::IconSet(IconSet {
        set: DEFAULT_SET,
        thresholds: even_thresholds(DEFAULT_SET),
        shows_value: true,
        reversed: false,
        icons: Vec::new(),
    })
}

/// What Excel 2010 added to a bar. One of before has it as it has looked so far.
fn extended(bar: &mut DataBar) -> &mut ExtendedBar {
    bar.extended.get_or_insert(ExtendedBar {
        gradient: true,
        border: None,
        direction: BarDirection::Context,
        negative_color: None,
        negative_border: None,
        axis: BarAxis::None,
        axis_color: None,
    })
}

fn color_place(kind: &mut ConditionKind, color: RuleColor) -> Option<&mut StyleColor> {
    match (kind, color) {
        (ConditionKind::ColorScale(points), RuleColor::Point(index)) => {
            points.get_mut(index).map(|point| &mut point.color)
        }
        (ConditionKind::DataBar(bar), RuleColor::Bar) => Some(&mut bar.color),
        (ConditionKind::DataBar(bar), color) => {
            let fallback = bar.color;
            let bar = extended(bar);
            Some(match color {
                RuleColor::BarBorder => bar.border.get_or_insert(fallback),
                RuleColor::Negative => bar.negative_color.get_or_insert(fallback),
                RuleColor::NegativeBorder => bar.negative_border.get_or_insert(fallback),
                _ => bar.axis_color.get_or_insert(StyleColor::rgb(0)),
            })
        }
        _ => None,
    }
}

/// The place of the threshold that an object stands for.
fn threshold_index(part: RulePart) -> Option<usize> {
    match part {
        RulePart::ColorCriterion(index) | RulePart::IconCriterion(index) => Some(index),
        RulePart::MinPoint => Some(0),
        RulePart::MaxPoint => Some(1),
        _ => None,
    }
}

/// The icons of a set where each value has the one that it shows.
fn shown_icons(icons: &IconSet) -> Vec<IconChoice> {
    if !icons.icons.is_empty() {
        return icons.icons.clone();
    }
    let mut shown = (0..icon_count(icons.set))
        .map(|place| IconChoice {
            set: Some(icons.set),
            place: place as u8,
        })
        .collect::<Vec<_>>();
    if icons.reversed {
        shown.reverse();
    }
    shown
}

fn icon_number(icon: IconChoice) -> i32 {
    icon.set
        .and_then(|set| {
            ICON_SETS
                .get(usize::from(set).checked_sub(1)?)?
                .get(usize::from(icon.place))
        })
        .copied()
        .unwrap_or(XL_ICON_NONE)
}

fn icon_of(number: i32) -> Option<IconChoice> {
    if number == XL_ICON_NONE {
        return Some(IconChoice {
            set: None,
            place: 0,
        });
    }
    (1..).zip(ICON_SETS).find_map(|(set, icons)| {
        let place = icons.iter().position(|icon| *icon == number)?;
        Some(IconChoice {
            set: Some(set),
            place: place as u8,
        })
    })
}

/// A number or a formula of a threshold. Excel takes only absolute references here.
fn threshold_value(kind: ThresholdKind, value: &OmValue, label: &str) -> OmResult<String> {
    let text = match value {
        OmValue::Number(number) => number.to_string(),
        value => text_arg(value, label)?,
    };
    if text.starts_with('=') {
        let formula = rule_formula(&text, label)?;
        if names_worksheet(&formula) {
            return Err(refused(label, "must not refer to another worksheet"));
        }
        if rule_formula_at(&formula, (1, 1), (2, 2)) != formula {
            return Err(refused(label, "must not have relative references"));
        }
        return Ok(formula);
    }
    let number = text
        .trim()
        .parse::<f64>()
        .ok()
        .filter(|number| number.is_finite())
        .ok_or_else(|| refused(label, "must be a number or a formula"))?;
    let is_part = matches!(kind, ThresholdKind::Percent | ThresholdKind::Percentile);
    if is_part && !(0.0..=100.0).contains(&number) {
        return Err(refused(label, "must be from 0 to 100"));
    }
    Ok(number.to_string())
}

fn threshold_shown(threshold: &Threshold) -> OmValue {
    let Some(value) = &threshold.value else {
        return OmValue::Empty;
    };
    value
        .parse::<f64>()
        .map_or_else(|_| OmValue::Text(shown_formula(value)), OmValue::Number)
}

/// Gives a threshold another kind and, where one is stated, another value.
fn change_threshold(
    kind: &mut ConditionKind,
    part: RulePart,
    new_kind: Option<&OmValue>,
    value: Option<&OmValue>,
    label: &str,
) -> OmResult<bool> {
    let is_icon = matches!(part, RulePart::IconCriterion(_));
    let is_bar = matches!(kind, ConditionKind::DataBar(_));
    let Some(index) = threshold_index(part) else {
        return Ok(false);
    };
    let mut thresholds = kind.thresholds_mut();
    let last = thresholds.len().saturating_sub(1);
    let Some(threshold) = thresholds.get_mut(index) else {
        return Ok(false);
    };
    if is_icon && index == 0 {
        return Err(refused(
            label,
            "cannot be set for the first icon, which the lowest values have",
        ));
    }
    if let Some(new_kind) = new_kind {
        let new_kind = named_value(&THRESHOLDS, 0, new_kind, label)?;
        let fits = match new_kind {
            ThresholdKind::Lowest => !is_icon && index == 0,
            ThresholdKind::Highest => !is_icon && index == last,
            ThresholdKind::AutomaticLow => is_bar && index == 0,
            ThresholdKind::AutomaticHigh => is_bar && index == last,
            _ => true,
        };
        if !fits {
            return Err(refused(label, "cannot have that value here"));
        }
        threshold.kind = new_kind;
        if !new_kind.takes_value() {
            threshold.value = None;
        } else if threshold.value.is_none() {
            threshold.value = Some("0".to_string());
        }
    }
    if let Some(value) = value.filter(|_| new_kind.is_none() || threshold.kind.takes_value()) {
        if !threshold.kind.takes_value() {
            return Err(refused(label, "needs a type that takes a value"));
        }
        threshold.value = Some(threshold_value(threshold.kind, value, label)?);
    }
    let is_automatic = matches!(
        threshold.kind,
        ThresholdKind::AutomaticLow | ThresholdKind::AutomaticHigh
    );
    if let (true, ConditionKind::DataBar(bar)) = (is_automatic, kind) {
        extended(bar);
    }
    Ok(true)
}

impl ExcelRuntime {
    /// `ColorScaleCriteria(Index)` or `IconCriteria(Index)`.
    pub(super) fn rule_criterion(
        &mut self,
        place: RulePlace,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let [index] = args else {
            return Err(OmError::invalid_argument(format!(
                "{member} takes one Index argument"
            )));
        };
        let kind = &self.rule(place)?.kind;
        let index = position(index, &format!("{member} Index"), kind.thresholds().len())?;
        let part = match kind {
            ConditionKind::ColorScale(_) => RulePart::ColorCriterion(index),
            ConditionKind::IconSet(_) => RulePart::IconCriterion(index),
            _ => {
                return Err(OmError::unsupported(format!(
                    "{member} is about color scales and icon sets"
                )));
            }
        };
        Ok(self.rule_object(place, part))
    }

    /// A member of a color scale, a data bar, or an icon set itself.
    pub(super) fn scale_member(
        &mut self,
        place: RulePlace,
        member: &str,
    ) -> OmResult<Option<OmValue>> {
        let kind = self.rule(place)?.kind.clone();
        let part = match (member, &kind) {
            ("ColorScaleCriteria", ConditionKind::ColorScale(_)) => RulePart::ColorCriteria,
            ("IconCriteria", ConditionKind::IconSet(_)) => RulePart::IconCriteria,
            ("BarColor", ConditionKind::DataBar(_)) => RulePart::Color(RuleColor::Bar),
            ("AxisColor", ConditionKind::DataBar(_)) => RulePart::Color(RuleColor::Axis),
            ("BarBorder", ConditionKind::DataBar(_)) => RulePart::BarBorder,
            ("NegativeBarFormat", ConditionKind::DataBar(_)) => RulePart::NegativeBar,
            ("MinPoint", ConditionKind::DataBar(_)) => RulePart::MinPoint,
            ("MaxPoint", ConditionKind::DataBar(_)) => RulePart::MaxPoint,
            _ => {
                return Ok(match kind {
                    ConditionKind::DataBar(mut bar) => match member {
                        "ShowValue" => Some(OmValue::Bool(bar.shows_value)),
                        "PercentMin" => Some(number(bar.shortest)),
                        "PercentMax" => Some(number(bar.longest)),
                        "BarFillType" => Some(number(u32::from(extended(&mut bar).gradient))),
                        "AxisPosition" => Some(value_number(&AXES, 0, &extended(&mut bar).axis)),
                        "Direction" => {
                            let direction = extended(&mut bar).direction;
                            let known = DIRECTIONS.iter().find(|(_, known)| *known == direction);
                            known.map(|(value, _)| number(*value))
                        }
                        _ => None,
                    },
                    ConditionKind::IconSet(icons) => match member {
                        "IconSet" => {
                            let set = icons.icons.is_empty().then_some(icons.set);
                            let kind = RuntimeObjectKind::IconSets {
                                workbook: place.workbook,
                                set: Some(set),
                            };
                            Some(OmValue::Object(self.register_object(kind)))
                        }
                        "ReverseOrder" => Some(OmValue::Bool(icons.reversed)),
                        "ShowIconOnly" => Some(OmValue::Bool(!icons.shows_value)),
                        "PercentileValues" => {
                            let mut thresholds = icons.thresholds.iter().skip(1);
                            Some(OmValue::Bool(thresholds.all(|threshold| {
                                threshold.kind == ThresholdKind::Percentile
                            })))
                        }
                        _ => None,
                    },
                    _ => None,
                });
            }
        };
        Ok(Some(self.rule_object(place, part)))
    }

    /// A member of a part of a color scale, a data bar, or an icon set.
    pub(super) fn scale_part_member(
        &mut self,
        place: RulePlace,
        part: RulePart,
        member: &str,
    ) -> OmResult<Option<OmValue>> {
        let mut kind = self.rule(place)?.kind.clone();
        let gone = || OmError::invalid_state("the conditional format has no such part any more");
        if let RulePart::Color(color) = part {
            if !values::is_color_member(member) {
                return Ok(None);
            }
            let runtime = self.runtime_workbook(place.workbook)?;
            let colors = WorkbookColors::new(&runtime.loaded.support_parts);
            let color = color_place(&mut kind, color).ok_or_else(gone)?;
            return Ok(Some(values::color_value(Some(color), &colors, 0, member)));
        }
        if let Some(index) = threshold_index(part) {
            let thresholds = kind.thresholds();
            let threshold = *thresholds.get(index).ok_or_else(gone)?;
            return Ok(Some(match (member, part, &kind) {
                ("Type", ..) => value_number(&THRESHOLDS, 0, &threshold.kind),
                ("Value", ..) => threshold_shown(threshold),
                ("Index", RulePart::ColorCriterion(_) | RulePart::IconCriterion(_), _) => {
                    number(index as u32 + 1)
                }
                ("FormatColor", RulePart::ColorCriterion(_), _) => {
                    self.rule_object(place, RulePart::Color(RuleColor::Point(index)))
                }
                ("Operator", RulePart::IconCriterion(_), _) => {
                    number(if threshold.includes_equal {
                        XL_GREATER_EQUAL
                    } else {
                        XL_GREATER
                    })
                }
                ("Icon", RulePart::IconCriterion(_), ConditionKind::IconSet(icons)) => {
                    let icon = shown_icons(icons).get(index).copied();
                    number(icon.map_or(XL_ICON_NONE, icon_number))
                }
                _ => return Ok(None),
            }));
        }
        let color = match (part, member, &mut kind) {
            (RulePart::ColorCriteria | RulePart::IconCriteria, "Count", kind) => {
                return Ok(Some(number(kind.thresholds().len() as u32)));
            }
            (RulePart::BarBorder, "Type", ConditionKind::DataBar(bar)) => {
                return Ok(Some(number(u32::from(extended(bar).border.is_some()))));
            }
            (RulePart::NegativeBar, "ColorType", ConditionKind::DataBar(bar)) => {
                let is_same = extended(bar).negative_color.is_none();
                return Ok(Some(number(u32::from(is_same))));
            }
            (RulePart::NegativeBar, "BorderColorType", ConditionKind::DataBar(bar)) => {
                let is_same = extended(bar).negative_border.is_none();
                return Ok(Some(number(u32::from(is_same))));
            }
            (RulePart::BarBorder, "Color", _) => RuleColor::BarBorder,
            (RulePart::NegativeBar, "Color", _) => RuleColor::Negative,
            (RulePart::NegativeBar, "BorderColor", _) => RuleColor::NegativeBorder,
            _ => return Ok(None),
        };
        Ok(Some(self.rule_object(place, RulePart::Color(color))))
    }

    /// Sets a member of a color scale, a data bar, or an icon set itself.
    pub(super) fn set_scale_member(
        &mut self,
        place: RulePlace,
        member: &str,
        value: &OmValue,
        label: &str,
    ) -> OmResult<bool> {
        let mut rule = self.rule(place)?.clone();
        let percent = |value: &OmValue| {
            u32::try_from(integer_arg(value, label)?)
                .ok()
                .filter(|percent| *percent <= 100)
                .ok_or_else(|| refused(label, "must be from 0 to 100"))
        };
        match (member, &mut rule.kind) {
            ("ShowValue", ConditionKind::DataBar(bar)) => {
                bar.shows_value = bool_arg(value, label)?;
            }
            ("PercentMin" | "PercentMax", ConditionKind::DataBar(bar)) => {
                let length = percent(value)?;
                if member == "PercentMin" {
                    bar.shortest = length;
                } else {
                    bar.longest = length;
                }
                if bar.shortest > bar.longest {
                    return Err(refused(label, "must leave the longest bar the longest"));
                }
            }
            ("BarFillType", ConditionKind::DataBar(bar)) => {
                extended(bar).gradient = named_value(&[false, true], 0, value, label)?;
            }
            ("AxisPosition", ConditionKind::DataBar(bar)) => {
                extended(bar).axis = named_value(&AXES, 0, value, label)?;
            }
            ("Direction", ConditionKind::DataBar(bar)) => {
                let direction = integer_arg(value, label)?;
                extended(bar).direction = DIRECTIONS
                    .iter()
                    .find(|(known, _)| *known == direction)
                    .map(|(_, direction)| *direction)
                    .ok_or_else(|| refused(label, "does not have that value"))?;
            }
            ("ReverseOrder", ConditionKind::IconSet(icons)) => {
                let reversed = bool_arg(value, label)?;
                if !icons.icons.is_empty() && icons.reversed != reversed {
                    icons.icons.reverse();
                }
                icons.reversed = reversed;
            }
            ("ShowIconOnly", ConditionKind::IconSet(icons)) => {
                icons.shows_value = !bool_arg(value, label)?;
            }
            ("PercentileValues", ConditionKind::IconSet(icons)) => {
                let kind = if bool_arg(value, label)? {
                    ThresholdKind::Percentile
                } else {
                    ThresholdKind::Percent
                };
                let defaults = even_thresholds(icons.set);
                for (threshold, default) in icons.thresholds.iter_mut().zip(defaults) {
                    if threshold.kind != kind {
                        *threshold = Threshold {
                            kind,
                            includes_equal: threshold.includes_equal,
                            ..default
                        };
                    }
                }
            }
            ("IconSet", ConditionKind::IconSet(icons)) => {
                let OmValue::Object(handle) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "{label} takes one of Workbook.IconSets"
                    )));
                };
                let RuntimeObjectKind::IconSets {
                    set: Some(Some(set)),
                    ..
                } = self.runtime_object(*handle)?
                else {
                    return Err(refused(label, "takes one of Workbook.IconSets"));
                };
                if icon_count(set) != icons.thresholds.len() {
                    icons.thresholds = even_thresholds(set);
                }
                icons.set = set;
                icons.icons.clear();
            }
            _ => return Ok(false),
        }
        self.store_rule(place, rule)?;
        Ok(true)
    }

    /// Sets a member of a part of a color scale, a data bar, or an icon set.
    pub(super) fn set_scale_part(
        &mut self,
        place: RulePlace,
        part: RulePart,
        member: &str,
        value: &OmValue,
        label: &str,
    ) -> OmResult<bool> {
        let mut rule = self.rule(place)?.clone();
        let is_same = |value: &OmValue| named_value(&[false, true], 0, value, label);
        let is_known = match (part, member, &mut rule.kind) {
            (RulePart::Color(color), member, kind) if values::is_color_member(member) => {
                let runtime = self.runtime_workbook(place.workbook)?;
                let colors = WorkbookColors::new(&runtime.loaded.support_parts);
                let change = values::color_change(member, value, &colors, label)?;
                let color = color_place(kind, color).ok_or_else(|| {
                    OmError::invalid_state("the conditional format has no such part any more")
                })?;
                *color = values::changed_color(Some(*color), change, None)
                    .ok_or_else(|| refused(label, "must be a color"))?;
                true
            }
            (_, "Type", kind) if threshold_index(part).is_some() => {
                change_threshold(kind, part, Some(value), None, label)?
            }
            (_, "Value", kind) if threshold_index(part).is_some() => {
                change_threshold(kind, part, None, Some(value), label)?
            }
            (RulePart::IconCriterion(index), "Operator", ConditionKind::IconSet(icons)) => {
                let includes_equal = match integer_arg(value, label)? {
                    XL_GREATER => false,
                    XL_GREATER_EQUAL => true,
                    _ => return Err(refused(label, "must be xlGreater or xlGreaterEqual")),
                };
                if index == 0 {
                    return Err(refused(
                        label,
                        "cannot be set for the first icon, which the lowest values have",
                    ));
                }
                if let Some(threshold) = icons.thresholds.get_mut(index) {
                    threshold.includes_equal = includes_equal;
                }
                true
            }
            (RulePart::IconCriterion(index), "Icon", ConditionKind::IconSet(icons)) => {
                let icon = icon_of(integer_arg(value, label)?)
                    .ok_or_else(|| refused(label, "does not have that value"))?;
                let mut shown = shown_icons(icons);
                if let Some(old) = shown.get_mut(index) {
                    if icon_number(*old) == icon_number(icon) {
                        return Ok(true);
                    }
                    *old = icon;
                }
                icons.icons = shown;
                icons.reversed = false;
                true
            }
            (RulePart::BarBorder, "Type", ConditionKind::DataBar(bar)) => {
                let has_border = is_same(value)?;
                let color = bar.color;
                let bar = extended(bar);
                bar.border = has_border.then(|| bar.border.unwrap_or(color));
                true
            }
            (RulePart::NegativeBar, "ColorType", ConditionKind::DataBar(bar)) => {
                let is_same = is_same(value)?;
                let bar = extended(bar);
                let color = bar.negative_color.unwrap_or(StyleColor::rgb(RED));
                bar.negative_color = (!is_same).then_some(color);
                true
            }
            (RulePart::NegativeBar, "BorderColorType", ConditionKind::DataBar(bar)) => {
                let is_same = is_same(value)?;
                let bar = extended(bar);
                let color = bar.negative_border.unwrap_or(StyleColor::rgb(RED));
                bar.negative_border = (!is_same).then_some(color);
                true
            }
            _ => false,
        };
        if is_known {
            self.store_rule(place, rule)?;
        }
        Ok(is_known)
    }

    /// `ConditionValue.Modify(NewType, NewValue)`.
    pub(super) fn modify_threshold(
        &mut self,
        place: RulePlace,
        part: RulePart,
        args: &[OmValue],
    ) -> OmResult<()> {
        let label = "ConditionValue.Modify";
        at_most(label, args, 2)?;
        let kind = argument(args, 0)
            .ok_or_else(|| OmError::invalid_argument(format!("{label} needs a NewType")))?;
        self.editable_workbook(place.workbook)?;
        let mut rule = self.rule(place)?.clone();
        change_threshold(&mut rule.kind, part, Some(kind), argument(args, 1), label)?;
        self.store_rule(place, rule)
    }

    /// `Workbook.IconSets`, or one of its items.
    pub(crate) fn workbook_icon_sets(
        &mut self,
        workbook: WorkbookHandle,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let set = match args {
            [] => None,
            [index] => {
                let index = position(index, "IconSets.Item Index", ICON_SETS.len())?;
                Some(Some(index as u8 + 1))
            }
            _ => {
                return Err(OmError::invalid_argument(
                    "IconSets.Item takes one Index argument",
                ));
            }
        };
        let kind = RuntimeObjectKind::IconSets { workbook, set };
        Ok(OmValue::Object(self.register_object(kind)))
    }

    /// A member of `IconSets` or, with a `set`, of an `IconSet`.
    pub(crate) fn dispatch_get_icon_sets(
        &mut self,
        workbook: WorkbookHandle,
        set: Option<Option<u8>>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        if set.is_none() && matches!(member, "Item" | "_Default") && !args.is_empty() {
            return self.workbook_icon_sets(workbook, args);
        }
        let name = if set.is_some() { "IconSet" } else { "IconSets" };
        no_arguments(&format!("{name}.{member}"), args)?;
        Ok(match (member, set) {
            ("Application", _) => OmValue::Object(self.root_application()),
            ("Creator", _) => number(XL_CREATOR_CODE),
            ("Parent", None) => {
                let kind = RuntimeObjectKind::Workbook { workbook };
                OmValue::Object(self.register_object(kind))
            }
            ("Parent", Some(_)) => return self.workbook_icon_sets(workbook, &[]),
            ("Count", None) => number(ICON_SETS.len() as u32),
            ("Count", Some(Some(set))) => number(icon_count(set) as u32),
            ("ID", Some(set)) => number(set.map_or(XL_CUSTOM_SET, i32::from)),
            _ => {
                return Err(OmError::unsupported(format!(
                    "{name}.{member} is not implemented"
                )));
            }
        })
    }
}
