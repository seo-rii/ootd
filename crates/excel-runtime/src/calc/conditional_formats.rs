//! What the conditional formats of a cell make of its value.

use super::parser_value::formula_compare_values;
use super::*;
use excel_model::{
    CellRule, ColorPoint, ConditionKind, ConditionalFormat, IconChoice, IconSet, RuleOperator,
    Threshold, ThresholdKind, WorksheetData, rule_anchor, rule_formula_at,
};
use excel_xlsx::WorkbookColors;

/// What a rule gives a cell that meets it.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum RuleLook<'r> {
    /// The format of the rule.
    Format(&'r ConditionalFormat),
    /// The color of a scale at the value of the cell, as `0xRRGGBB`.
    Color(u32),
}

/// What rules compare the values of their cells with, gathered once for each rule.
#[derive(Default)]
pub(crate) struct RuleMeasures(HashMap<u32, Rc<RuleMeasure>>);

struct RuleMeasure {
    /// The numbers of the cells, the smallest first.
    numbers: Vec<f64>,
    /// How often each value occurs.
    counts: HashMap<ComparedValue, usize>,
    /// The numbers and the colors of a scale, where all of them are known.
    points: Option<Vec<(f64, u32)>>,
    /// The numbers that the icons after the first one start at, where all of them are known, and
    /// whether each belongs to its icon.
    steps: Option<Vec<(f64, bool)>>,
}

/// A value as the rules for unique and repeated values tell them apart.
#[derive(PartialEq, Eq, Hash)]
enum ComparedValue {
    Number(u64),
    Text(String),
    Bool(bool),
}

impl ComparedValue {
    fn of(value: &CellValue) -> Option<Self> {
        Some(match value {
            CellValue::Number(number) => Self::Number((number + 0.0).to_bits()),
            CellValue::Bool(value) => Self::Bool(*value),
            CellValue::Blank | CellValue::Error(_) => return None,
            text => Self::Text(text.as_text()?.to_lowercase()),
        })
    }
}

/// The value that a part of the sorted numbers are below, as `PERCENTILE.INC` has it.
fn percentile(sorted: &[f64], part: f64) -> Option<f64> {
    let last = sorted.len().checked_sub(1)?;
    if !(0.0..=1.0).contains(&part) {
        return None;
    }
    let place = part * last as f64;
    let (low, high) = (
        sorted[place.floor() as usize],
        sorted[place.ceil() as usize],
    );
    Some(low + (high - low) * place.fract())
}

/// The color of a scale at a value.
fn color_at(points: &[(f64, u32)], value: f64) -> Option<u32> {
    let mut before = *points.first()?;
    for point in points {
        if value <= point.0 {
            let part = if point.0 > before.0 {
                (value - before.0) / (point.0 - before.0)
            } else {
                1.0
            };
            let mixed = |shift: u32| {
                let of = |color: u32| f64::from(color >> shift & 0xFF);
                let (from, to) = (of(before.1), of(point.1));
                ((from + (to - from) * part).round() as u32) << shift
            };
            return Some(mixed(16) | mixed(8) | mixed(0));
        }
        before = *point;
    }
    Some(before.1)
}

fn stored_value(worksheet: &WorksheetData, key: (u32, u32)) -> &CellValue {
    worksheet
        .cells
        .get(&key)
        .map_or(&CellValue::Blank, |cell| &cell.value)
}

impl FormulaEvaluator<'_> {
    /// What the rules give a cell, the one that comes first at the front. Nothing comes after a
    /// rule that holds and stops the others.
    pub(crate) fn looks_of<'r>(
        &mut self,
        sheet_id: SheetId,
        key: (u32, u32),
        rules: &[&'r ConditionalFormat],
        measures: &mut RuleMeasures,
        colors: &WorkbookColors,
    ) -> Result<Vec<RuleLook<'r>>, FormulaEvalError> {
        let mut looks = Vec::new();
        for rule in rules.iter().filter(|rule| rule.applies_to(key)) {
            match rule.kind {
                // Bars and icons leave the format of the cell alone.
                ConditionKind::DataBar(_) | ConditionKind::IconSet(_) => {}
                ConditionKind::ColorScale(_) => {
                    let color = self.color_of(sheet_id, key, rule, measures, colors)?;
                    looks.extend(color.map(RuleLook::Color));
                }
                _ => {
                    if self.meets_condition(sheet_id, key, rule, measures, colors)? {
                        looks.push(RuleLook::Format(rule));
                        if rule.stops {
                            break;
                        }
                    }
                }
            }
        }
        Ok(looks)
    }

    /// The icon that the rules put in a cell, which is that of the first rule with icons. Only
    /// numbers have one.
    pub(crate) fn icon_of(
        &mut self,
        sheet_id: SheetId,
        key: (u32, u32),
        rules: &[&ConditionalFormat],
        measures: &mut RuleMeasures,
        colors: &WorkbookColors,
    ) -> Result<Option<IconChoice>, FormulaEvalError> {
        let CellValue::Number(value) = *stored_value(self.worksheet_of(sheet_id)?, key) else {
            return Ok(None);
        };
        for rule in rules.iter().filter(|rule| rule.applies_to(key)) {
            let ConditionKind::IconSet(icons) = &rule.kind else {
                let stops = !matches!(
                    rule.kind,
                    ConditionKind::DataBar(_) | ConditionKind::ColorScale(_)
                ) && rule.stops;
                if stops && self.meets_condition(sheet_id, key, rule, measures, colors)? {
                    return Ok(None);
                }
                continue;
            };
            if let Some(formula) = rule.formulas.first()
                && !self.is_true(sheet_id, key, rule, formula)?
            {
                continue;
            }
            let measure = self.measure_of(sheet_id, rule, measures, colors)?;
            let Some(steps) = &measure.steps else {
                return Ok(None);
            };
            let reached = steps.iter().rposition(|(start, includes_equal)| {
                value > *start || (*includes_equal && value == *start)
            });
            let place = reached.map_or(0, |step| step + 1);
            let icon = icons.shown().get(place).copied();
            return Ok(icon.filter(|icon| *icon != IconChoice::NONE));
        }
        Ok(None)
    }

    fn worksheet_of(&self, sheet_id: SheetId) -> Result<&WorksheetData, FormulaEvalError> {
        self.state
            .formula_sheet_data(sheet_id)
            .ok_or(FormulaEvalError::Ref)
    }

    fn color_of(
        &mut self,
        sheet_id: SheetId,
        key: (u32, u32),
        rule: &ConditionalFormat,
        measures: &mut RuleMeasures,
        colors: &WorkbookColors,
    ) -> Result<Option<u32>, FormulaEvalError> {
        let CellValue::Number(value) = *stored_value(self.worksheet_of(sheet_id)?, key) else {
            return Ok(None);
        };
        if let Some(formula) = rule.formulas.first()
            && !self.is_true(sheet_id, key, rule, formula)?
        {
            return Ok(None);
        }
        let measure = self.measure_of(sheet_id, rule, measures, colors)?;
        let points = measure.points.as_deref().unwrap_or_default();
        Ok(color_at(points, value))
    }

    /// Whether a formula of a rule says yes for a cell.
    fn is_true(
        &mut self,
        sheet_id: SheetId,
        key: (u32, u32),
        rule: &ConditionalFormat,
        formula: &str,
    ) -> Result<bool, FormulaEvalError> {
        let formula = rule_formula_at(formula, rule_anchor(&rule.ranges), key);
        match self.evaluate_formula_text(sheet_id, &formula, Some(key)) {
            Ok(CellValue::Bool(value)) => Ok(value),
            Ok(CellValue::Number(value)) => Ok(value != 0.0),
            Err(FormulaEvalError::Unsupported) => Err(FormulaEvalError::Unsupported),
            Ok(_) | Err(_) => Ok(false),
        }
    }

    fn meets_condition(
        &mut self,
        sheet_id: SheetId,
        key: (u32, u32),
        rule: &ConditionalFormat,
        measures: &mut RuleMeasures,
        colors: &WorkbookColors,
    ) -> Result<bool, FormulaEvalError> {
        match &rule.kind {
            ConditionKind::CellValue(operator) => {
                return self.meets_comparison(sheet_id, key, rule, *operator);
            }
            ConditionKind::Expression => {
                return match rule.formulas.first() {
                    Some(formula) => self.is_true(sheet_id, key, rule, formula),
                    None => Ok(false),
                };
            }
            ConditionKind::Top { .. }
            | ConditionKind::Average { .. }
            | ConditionKind::Unique
            | ConditionKind::Duplicate => {}
            kind => {
                let stated = rule.formulas.first().filter(|formula| !formula.is_empty());
                let formula = match stated {
                    Some(formula) => formula.clone(),
                    None => kind
                        .stated_formula(rule_anchor(&rule.ranges))
                        .ok_or(FormulaEvalError::Unsupported)?,
                };
                return self.is_true(sheet_id, key, rule, &formula);
            }
        }
        let measure = self.measure_of(sheet_id, rule, measures, colors)?;
        let value = stored_value(self.worksheet_of(sheet_id)?, key);
        let number = match value {
            CellValue::Number(number) => Some(*number),
            _ => None,
        };
        let numbers = &measure.numbers;
        let count = || {
            let value = ComparedValue::of(value)?;
            measure.counts.get(&value).copied()
        };
        Ok(match (&rule.kind, number) {
            (ConditionKind::Unique, _) => count() == Some(1),
            (ConditionKind::Duplicate, _) => count().is_some_and(|count| count > 1),
            (
                ConditionKind::Top {
                    rank,
                    percent,
                    bottom,
                },
                Some(number),
            ) => {
                let rank = if *percent {
                    (numbers.len() as u64 * u64::from(*rank) / 100).max(1) as usize
                } else {
                    *rank as usize
                };
                let place = rank.min(numbers.len()).saturating_sub(1);
                if *bottom {
                    number <= numbers[place]
                } else {
                    number >= numbers[numbers.len() - 1 - place]
                }
            }
            (
                ConditionKind::Average {
                    below,
                    includes_equal,
                    deviations: 0,
                },
                Some(number),
            ) => {
                let average = numbers.iter().sum::<f64>() / numbers.len() as f64;
                (*includes_equal && number == average)
                    || if *below {
                        number < average
                    } else {
                        number > average
                    }
            }
            // Which standard deviation Excel takes here is not documented.
            (ConditionKind::Average { deviations, .. }, _) if *deviations != 0 => {
                return Err(FormulaEvalError::Unsupported);
            }
            _ => false,
        })
    }

    /// Compares the cell with one or two formulas, in Excel's order of all values.
    fn meets_comparison(
        &mut self,
        sheet_id: SheetId,
        key: (u32, u32),
        rule: &ConditionalFormat,
        operator: RuleOperator,
    ) -> Result<bool, FormulaEvalError> {
        let anchor = rule_anchor(&rule.ranges);
        let mut operands = Vec::new();
        for formula in rule
            .formulas
            .iter()
            .take(1 + usize::from(operator.takes_two()))
        {
            let formula = rule_formula_at(formula, anchor, key);
            match self.evaluate_formula_text(sheet_id, &formula, Some(key)) {
                Ok(value) => operands.push(formula_value_probe_from_cell_value(value)),
                Err(FormulaEvalError::Unsupported) => return Err(FormulaEvalError::Unsupported),
                Err(_) => return Ok(false),
            }
        }
        let value = stored_value(self.worksheet_of(sheet_id)?, key).clone();
        let value = formula_value_probe_from_cell_value(value);
        let order =
            |left: &FormulaValueProbe, right: &FormulaValueProbe| match formula_compare_values(
                left, right,
            ) {
                Ok(order) => Ok(Some(order)),
                Err(FormulaEvalError::Unsupported) => Err(FormulaEvalError::Unsupported),
                Err(_) => Ok(None),
            };
        let order = match &operands[..] {
            [operand] if !operator.takes_two() => order(&value, operand)?,
            [first, second] => {
                // The operands of a range may come in any order.
                let (low, high) = match order(first, second)? {
                    Some(Ordering::Greater) => (second, first),
                    Some(_) => (first, second),
                    None => return Ok(false),
                };
                match (order(&value, low)?, order(&value, high)?) {
                    (Some(Ordering::Less), Some(_)) => Some(Ordering::Less),
                    (Some(_), Some(Ordering::Greater)) => Some(Ordering::Greater),
                    (Some(_), Some(_)) => Some(Ordering::Equal),
                    _ => None,
                }
            }
            _ => None,
        };
        let Some(order) = order else {
            return Ok(false);
        };
        Ok(match operator {
            RuleOperator::Between | RuleOperator::Equal => order.is_eq(),
            RuleOperator::NotBetween | RuleOperator::NotEqual => order.is_ne(),
            RuleOperator::Greater => order.is_gt(),
            RuleOperator::Less => order.is_lt(),
            RuleOperator::GreaterOrEqual => order.is_ge(),
            RuleOperator::LessOrEqual => order.is_le(),
        })
    }

    fn measure_of(
        &mut self,
        sheet_id: SheetId,
        rule: &ConditionalFormat,
        measures: &mut RuleMeasures,
        colors: &WorkbookColors,
    ) -> Result<Rc<RuleMeasure>, FormulaEvalError> {
        if let Some(measure) = measures.0.get(&rule.key) {
            return Ok(Rc::clone(measure));
        }
        let worksheet = self.worksheet_of(sheet_id)?;
        let mut keys = BTreeSet::new();
        let mut numbers = Vec::new();
        let mut counts = HashMap::new();
        for range in &rule.ranges {
            for (key, cell) in worksheet.stored_cells(*range) {
                if !keys.insert(key) {
                    continue;
                }
                if let CellValue::Number(number) = cell.value {
                    numbers.push(number);
                }
                if let Some(value) = ComparedValue::of(&cell.value) {
                    *counts.entry(value).or_insert(0) += 1;
                }
            }
        }
        numbers.sort_by(f64::total_cmp);
        let points = match &rule.kind {
            ConditionKind::ColorScale(points) => {
                self.scale_of(sheet_id, rule, points, &numbers, colors)?
            }
            _ => None,
        };
        let steps = match &rule.kind {
            ConditionKind::IconSet(icons) => self.steps_of(sheet_id, rule, icons, &numbers)?,
            _ => None,
        };
        let measure = Rc::new(RuleMeasure {
            numbers,
            counts,
            points,
            steps,
        });
        measures.0.insert(rule.key, Rc::clone(&measure));
        Ok(measure)
    }

    /// The numbers and colors of a scale, or `None` where one of the numbers is not known.
    fn scale_of(
        &mut self,
        sheet_id: SheetId,
        rule: &ConditionalFormat,
        points: &[ColorPoint],
        numbers: &[f64],
        colors: &WorkbookColors,
    ) -> Result<Option<Vec<(f64, u32)>>, FormulaEvalError> {
        let mut scale = Vec::new();
        for point in points {
            let color = colors
                .rgb(&point.color)
                .ok_or(FormulaEvalError::Unsupported)?;
            let Some(number) = self.threshold_of(sheet_id, rule, &point.threshold, numbers)? else {
                return Ok(None);
            };
            scale.push((number, color));
        }
        Ok(Some(scale))
    }

    /// The numbers that the icons after the first one start at, or `None` where one of them is not
    /// known.
    fn steps_of(
        &mut self,
        sheet_id: SheetId,
        rule: &ConditionalFormat,
        icons: &IconSet,
        numbers: &[f64],
    ) -> Result<Option<Vec<(f64, bool)>>, FormulaEvalError> {
        let mut steps = Vec::new();
        for threshold in icons.thresholds.iter().skip(1) {
            let Some(start) = self.threshold_of(sheet_id, rule, threshold, numbers)? else {
                return Ok(None);
            };
            steps.push((start, threshold.includes_equal));
        }
        Ok(Some(steps))
    }

    fn threshold_of(
        &mut self,
        sheet_id: SheetId,
        rule: &ConditionalFormat,
        threshold: &Threshold,
        numbers: &[f64],
    ) -> Result<Option<f64>, FormulaEvalError> {
        let (Some(&low), Some(&high)) = (numbers.first(), numbers.last()) else {
            return Ok(None);
        };
        let stated = match &threshold.value {
            Some(formula) if threshold.kind.takes_value() => {
                let anchor = rule_anchor(&rule.ranges);
                match self.evaluate_formula_text(sheet_id, formula, Some(anchor)) {
                    Ok(CellValue::Number(number)) => Some(number),
                    // A blank cell counts as zero.
                    Ok(CellValue::Blank) => Some(0.0),
                    Err(FormulaEvalError::Unsupported) => {
                        return Err(FormulaEvalError::Unsupported);
                    }
                    Ok(_) | Err(_) => None,
                }
            }
            _ => None,
        };
        Ok(match threshold.kind {
            ThresholdKind::Lowest => Some(low),
            ThresholdKind::Highest => Some(high),
            ThresholdKind::AutomaticLow => Some(low.min(0.0)),
            ThresholdKind::AutomaticHigh => Some(high.max(0.0)),
            ThresholdKind::Number | ThresholdKind::Formula => stated,
            ThresholdKind::Percent => stated.map(|part| low + (high - low) * part / 100.0),
            ThresholdKind::Percentile => stated.and_then(|part| percentile(numbers, part / 100.0)),
        })
    }
}
