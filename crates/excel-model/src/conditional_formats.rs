//! Conditional formats: rules that give cells a look of their own while their values meet a
//! condition, and scales, bars, and icons that show how values compare.

use crate::colors::StyleColor;
use crate::rules::{
    CellRule, add_range, clear_rules, copied_rules, filled_rules, formulas_agree, rule_formula_at,
    rules_within, set_rule_ranges, without,
};
use crate::validations::RuleOperator;
use crate::{CopyPath, WorksheetData, WorksheetStructuralOwners};
use office_common::Rect;

/// What a threshold is measured by.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ThresholdKind {
    Number,
    Lowest,
    Highest,
    /// A part of the way from the lowest to the highest value.
    Percent,
    /// The value that a part of the values are below.
    Percentile,
    Formula,
    /// The lower of zero and the lowest value.
    AutomaticLow,
    /// The higher of zero and the highest value.
    AutomaticHigh,
}

impl ThresholdKind {
    pub fn takes_value(self) -> bool {
        matches!(
            self,
            Self::Number | Self::Percent | Self::Percentile | Self::Formula
        )
    }
}

/// A place on a scale.
#[derive(Debug, Clone, PartialEq)]
pub struct Threshold {
    pub kind: ThresholdKind,
    /// A number or a formula in the grammar that users type, without an equals sign.
    pub value: Option<String>,
    /// Whether an icon starts at the threshold itself, not only above it.
    pub includes_equal: bool,
}

impl Threshold {
    pub fn new(kind: ThresholdKind, value: Option<&str>) -> Self {
        Self {
            kind,
            value: value.map(str::to_string),
            includes_equal: true,
        }
    }
}

/// A color of a scale and the value that has it.
#[derive(Debug, Clone, PartialEq)]
pub struct ColorPoint {
    pub threshold: Threshold,
    pub color: StyleColor,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum BarDirection {
    #[default]
    Context,
    LeftToRight,
    RightToLeft,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum BarAxis {
    #[default]
    Automatic,
    Middle,
    None,
}

/// What Excel 2010 added to data bars.
#[derive(Debug, Clone, PartialEq)]
pub struct ExtendedBar {
    pub gradient: bool,
    pub border: Option<StyleColor>,
    pub direction: BarDirection,
    /// The colors of negative bars, or `None` where they are those of the others.
    pub negative_color: Option<StyleColor>,
    pub negative_border: Option<StyleColor>,
    pub axis: BarAxis,
    pub axis_color: Option<StyleColor>,
}

/// A bar in each cell, as long as its value is large.
#[derive(Debug, Clone, PartialEq)]
pub struct DataBar {
    pub low: Threshold,
    pub high: Threshold,
    pub color: StyleColor,
    pub shows_value: bool,
    /// The lengths of the shortest and the longest bar, in hundredths of the cell's width.
    pub shortest: u32,
    pub longest: u32,
    pub extended: Option<ExtendedBar>,
}

/// One icon of a set.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct IconChoice {
    /// The set as `XlIconSet` counts them, or `None` for no icon.
    pub set: Option<u8>,
    /// Its place in the set, from zero.
    pub place: u8,
}

/// The icons of each `XlIconSet`, which starts at 1, as `XlIcon`. The icon of the lowest values
/// comes first. Sets share some of their icons.
const ICONS: [&[i32]; 20] = [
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

impl IconChoice {
    /// No icon.
    pub const NONE: Self = Self {
        set: None,
        place: 0,
    };

    /// The icon as `XlIcon` counts them, or `None` for no icon.
    pub fn number(self) -> Option<i32> {
        let set = usize::from(self.set?).checked_sub(1)?;
        ICONS.get(set)?.get(usize::from(self.place)).copied()
    }

    /// The icon with this `XlIcon`, in the first set that has it.
    pub fn of_number(number: i32) -> Option<Self> {
        (1..).zip(ICONS).find_map(|(set, icons)| {
            let place = icons.iter().position(|icon| *icon == number)?;
            Some(Self {
                set: Some(set),
                place: place as u8,
            })
        })
    }
}

/// Icons for the values from each threshold on.
#[derive(Debug, Clone, PartialEq)]
pub struct IconSet {
    /// The set as `XlIconSet` counts them.
    pub set: u8,
    pub thresholds: Vec<Threshold>,
    pub shows_value: bool,
    pub reversed: bool,
    /// The icons where they are not those of the set.
    pub icons: Vec<IconChoice>,
}

impl IconSet {
    /// The icons that the values show, the one of the lowest first.
    pub fn shown(&self) -> Vec<IconChoice> {
        if !self.icons.is_empty() {
            return self.icons.clone();
        }
        let mut shown = (0..icon_count(self.set))
            .map(|place| IconChoice {
                set: Some(self.set),
                place: place as u8,
            })
            .collect::<Vec<_>>();
        if self.reversed {
            shown.reverse();
        }
        shown
    }
}

/// The sets of icons that `XlIconSet` counts from 1.
pub const ICON_SET_COUNT: u8 = 20;

/// The icons that a set has, by `XlIconSet`.
pub fn icon_count(set: u8) -> usize {
    match set {
        9..=13 => 4,
        14..=17 | 20 => 5,
        _ => 3,
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TextCondition {
    Contains,
    DoesNotContain,
    BeginsWith,
    EndsWith,
}

/// Days counted from today, in the order of `XlTimePeriods`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DatePeriod {
    Today,
    Yesterday,
    LastSevenDays,
    ThisWeek,
    LastWeek,
    LastMonth,
    Tomorrow,
    NextWeek,
    NextMonth,
    ThisMonth,
}

#[derive(Debug, Clone, PartialEq)]
pub enum ConditionKind {
    /// Compares the cell with one or two formulas.
    CellValue(RuleOperator),
    /// Holds where the formula does.
    Expression,
    ColorScale(Vec<ColorPoint>),
    DataBar(Box<DataBar>),
    IconSet(IconSet),
    /// The largest or smallest values.
    Top {
        rank: u32,
        percent: bool,
        bottom: bool,
    },
    /// Values above or below the average, or some standard deviations from it.
    Average {
        below: bool,
        includes_equal: bool,
        deviations: u32,
    },
    Text {
        condition: TextCondition,
        text: String,
    },
    Period(DatePeriod),
    Unique,
    Duplicate,
    Blanks,
    NoBlanks,
    Errors,
    NoErrors,
    /// One that is only kept.
    Unknown,
}

impl ConditionKind {
    pub fn thresholds(&self) -> Vec<&Threshold> {
        match self {
            Self::ColorScale(points) => points.iter().map(|point| &point.threshold).collect(),
            Self::DataBar(bar) => vec![&bar.low, &bar.high],
            Self::IconSet(icons) => icons.thresholds.iter().collect(),
            _ => Vec::new(),
        }
    }

    /// The formula that Excel keeps along with the condition for the readers that know only
    /// formulas. `cell` is the first cell of the rule.
    pub fn stated_formula(&self, cell: (u32, u32)) -> Option<String> {
        const DAY: &str = "ROUNDDOWN(A1,0)";
        const WEEKDAY: &str = "WEEKDAY(TODAY())";
        let month = |months: &str| {
            let day = format!("EDATE(TODAY(),0{months})");
            format!("AND(MONTH(A1)=MONTH({day}),YEAR(A1)=YEAR({day}))")
        };
        let formula = match self {
            Self::Text { condition, text } => {
                let text = format!("\"{}\"", text.replace('"', "\"\""));
                match condition {
                    TextCondition::Contains => format!("NOT(ISERROR(SEARCH({text},A1)))"),
                    TextCondition::DoesNotContain => format!("ISERROR(SEARCH({text},A1))"),
                    TextCondition::BeginsWith => format!("LEFT(A1,LEN({text}))={text}"),
                    TextCondition::EndsWith => format!("RIGHT(A1,LEN({text}))={text}"),
                }
            }
            Self::Period(period) => match period {
                DatePeriod::Today => "FLOOR(A1,1)=TODAY()".to_string(),
                DatePeriod::Yesterday => "FLOOR(A1,1)=TODAY()-1".to_string(),
                DatePeriod::Tomorrow => "FLOOR(A1,1)=TODAY()+1".to_string(),
                DatePeriod::LastSevenDays => {
                    "AND(TODAY()-FLOOR(A1,1)<=6,FLOOR(A1,1)<=TODAY())".to_string()
                }
                DatePeriod::ThisWeek => {
                    format!("AND(TODAY()-{DAY}<={WEEKDAY}-1,{DAY}-TODAY()<=7-{WEEKDAY})")
                }
                DatePeriod::LastWeek => {
                    format!("AND(TODAY()-{DAY}>=({WEEKDAY}),TODAY()-{DAY}<({WEEKDAY}+7))")
                }
                DatePeriod::NextWeek => {
                    format!("AND({DAY}-TODAY()>(7-{WEEKDAY}),{DAY}-TODAY()<(15-{WEEKDAY}))")
                }
                DatePeriod::LastMonth => month("-1"),
                DatePeriod::NextMonth => month("+1"),
                DatePeriod::ThisMonth => {
                    "AND(MONTH(A1)=MONTH(TODAY()),YEAR(A1)=YEAR(TODAY()))".to_string()
                }
            },
            Self::Blanks => "LEN(TRIM(A1))=0".to_string(),
            Self::NoBlanks => "LEN(TRIM(A1))>0".to_string(),
            Self::Errors => "ISERROR(A1)".to_string(),
            Self::NoErrors => "NOT(ISERROR(A1))".to_string(),
            _ => return None,
        };
        Some(rule_formula_at(&formula, (1, 1), cell))
    }

    pub fn thresholds_mut(&mut self) -> Vec<&mut Threshold> {
        match self {
            Self::ColorScale(points) => points
                .iter_mut()
                .map(|point| &mut point.threshold)
                .collect(),
            Self::DataBar(bar) => vec![&mut bar.low, &mut bar.high],
            Self::IconSet(icons) => icons.thresholds.iter_mut().collect(),
            _ => Vec::new(),
        }
    }
}

/// The look of the cells that meet a rule.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub enum RuleFormat {
    #[default]
    None,
    /// An entry of the stylesheet's differential formats.
    Stylesheet(u32),
    /// What an extension states between the tags of its element.
    Inline(Vec<u8>),
}

/// One conditional format and the cells that have it.
#[derive(Debug, Clone, PartialEq)]
pub struct ConditionalFormat {
    /// What it is known by while the workbook is open.
    pub key: u32,
    pub ranges: Vec<Rect>,
    /// Its turn among the rules of the worksheet, from 1. Zero where the file states none.
    pub priority: u32,
    pub stops: bool,
    pub kind: ConditionKind,
    /// The formulas of the condition, in the grammar that users type, without an equals sign.
    pub formulas: Vec<String>,
    pub format: RuleFormat,
    /// Whether it belongs to a pivot table.
    pub pivot: bool,
    /// Whether it is among the worksheet's extensions, where Excel puts what the first version of
    /// the format cannot state.
    pub extension: bool,
    /// What a data bar and its part among the extensions have in common.
    pub link: Option<String>,
    /// The element that it was read from, and that of its part among the extensions.
    pub source: Option<Vec<u8>>,
    pub linked_source: Option<Vec<u8>>,
}

impl ConditionalFormat {
    pub fn new(ranges: Vec<Rect>, kind: ConditionKind, formulas: Vec<String>) -> Self {
        Self {
            key: 0,
            ranges,
            priority: 0,
            stops: false,
            kind,
            formulas,
            format: RuleFormat::None,
            pivot: false,
            extension: false,
            link: None,
            source: None,
            linked_source: None,
        }
    }

    /// Whether the rule compares the values of all its cells with each other.
    pub fn compares_cells(&self) -> bool {
        matches!(
            self.kind,
            ConditionKind::ColorScale(_)
                | ConditionKind::DataBar(_)
                | ConditionKind::IconSet(_)
                | ConditionKind::Top { .. }
                | ConditionKind::Average { .. }
                | ConditionKind::Unique
                | ConditionKind::Duplicate
        )
    }

    /// Whether another rule says the same for its cells.
    fn says_the_same_as(&self, other: &Self) -> bool {
        let settings = |rule: &Self| {
            let mut settings = Self {
                key: 0,
                ranges: Vec::new(),
                priority: 0,
                link: None,
                source: None,
                linked_source: None,
                ..rule.clone()
            };
            for formula in settings.formulas_mut() {
                formula.clear();
            }
            settings
        };
        settings(self) == settings(other) && formulas_agree(self, other)
    }
}

impl CellRule for ConditionalFormat {
    fn ranges(&self) -> &[Rect] {
        &self.ranges
    }

    fn set_ranges(&mut self, ranges: Vec<Rect>) {
        self.ranges = ranges;
    }

    fn formulas(&self) -> Vec<&str> {
        let thresholds = self.kind.thresholds().into_iter();
        self.formulas
            .iter()
            .map(String::as_str)
            .chain(thresholds.filter_map(|threshold| threshold.value.as_deref()))
            .collect()
    }

    fn formulas_mut(&mut self) -> Vec<&mut String> {
        let thresholds = self.kind.thresholds_mut();
        self.formulas
            .iter_mut()
            .chain(
                thresholds
                    .into_iter()
                    .filter_map(|threshold| threshold.value.as_mut()),
            )
            .collect()
    }
}

impl WorksheetStructuralOwners {
    /// Gives new rules, and those that share their key with an earlier one, keys of their own.
    pub fn number_conditional_formats(&mut self) {
        let mut seen = std::collections::BTreeSet::new();
        for rule in &mut self.conditional_formats {
            if rule.key == 0 || !seen.insert(rule.key) {
                self.last_conditional_format += 1;
                rule.key = self.last_conditional_format;
                seen.insert(rule.key);
            }
            self.last_conditional_format = self.last_conditional_format.max(rule.key);
        }
    }

    /// Keeps the keys of the rules that a save wrote for those that were read back.
    pub(crate) fn keep_conditional_format_keys(&mut self, old: &Self) {
        let in_file = |is_extension: bool| {
            old.conditional_formats
                .iter()
                .filter(move |rule| rule.extension == is_extension)
                .map(|rule| rule.key)
        };
        let keys = in_file(false).chain(in_file(true)).collect::<Vec<_>>();
        self.last_conditional_format = old.last_conditional_format;
        if keys.len() == self.conditional_formats.len() {
            for (rule, key) in self.conditional_formats.iter_mut().zip(keys) {
                rule.key = key;
            }
        }
    }
}

impl WorksheetData {
    pub fn conditional_formats(&self) -> &[ConditionalFormat] {
        &self.structural_owners.conditional_formats
    }

    pub fn conditional_format(&self, key: u32) -> Option<&ConditionalFormat> {
        self.conditional_formats()
            .iter()
            .find(|rule| rule.key == key)
    }

    /// The rules of the cells in the areas, the one that comes first at the front.
    pub fn conditional_formats_of(&self, areas: &[Rect]) -> Vec<&ConditionalFormat> {
        let mut rules = self
            .conditional_formats()
            .iter()
            .filter(|rule| {
                rule.ranges
                    .iter()
                    .any(|range| areas.iter().any(|area| range.overlaps(area)))
            })
            .collect::<Vec<_>>();
        rules.sort_by_key(|rule| turn(rule));
        rules
    }

    /// Takes the conditional formats off the cells of the areas.
    pub fn clear_conditional_formats(&mut self, areas: &[Rect]) -> bool {
        let changed = clear_rules(&mut self.structural_owners.conditional_formats, areas);
        if changed {
            self.close_priorities();
        }
        self.conditional_formats_changed(changed)
    }

    /// Adds a rule that comes after all others, and returns its key.
    pub fn add_conditional_format(&mut self, mut rule: ConditionalFormat) -> u32 {
        self.close_priorities();
        let owners = &mut self.structural_owners;
        rule.key = 0;
        rule.source = None;
        rule.linked_source = None;
        rule.priority = owners.conditional_formats.len() as u32 + 1;
        owners.conditional_formats.push(rule);
        owners.number_conditional_formats();
        let key = owners.conditional_formats.last().map_or(0, |rule| rule.key);
        self.conditional_formats_changed(true);
        key
    }

    /// Puts a rule in the place of the one that has its key. What did not change of its element
    /// stays where the element can still say what the rule does. False where nothing changed.
    pub fn replace_conditional_format(&mut self, mut rule: ConditionalFormat) -> bool {
        let rules = &mut self.structural_owners.conditional_formats;
        let Some(old) = rules.iter_mut().find(|old| old.key == rule.key) else {
            return false;
        };
        if *old == rule {
            return false;
        }
        let without_values = |rule: &ConditionalFormat| {
            let mut kind = rule.kind.clone();
            for threshold in kind.thresholds_mut() {
                if let Some(value) = &mut threshold.value {
                    value.clear();
                }
            }
            kind
        };
        let states_format = |rule: &ConditionalFormat| matches!(rule.format, RuleFormat::Inline(_));
        if without_values(old) != without_values(&rule)
            || old.extension != rule.extension
            || (old.format != rule.format && (states_format(old) || states_format(&rule)))
        {
            rule.source = None;
            rule.linked_source = None;
        }
        *old = rule;
        self.conditional_formats_changed(true)
    }

    /// Gives a rule other cells. Its formulas say the same for every cell as before.
    pub fn move_conditional_format_to(&mut self, key: u32, ranges: Vec<Rect>) -> bool {
        let rules = &mut self.structural_owners.conditional_formats;
        let rule = rules.iter_mut().find(|rule| rule.key == key);
        let is_other = |rule: &&mut ConditionalFormat| {
            !without(&rule.ranges, &ranges).is_empty() || !without(&ranges, &rule.ranges).is_empty()
        };
        let Some(rule) = rule.filter(is_other) else {
            return false;
        };
        set_rule_ranges(rule, ranges);
        self.conditional_formats_changed(true)
    }

    pub fn delete_conditional_format(&mut self, key: u32) -> bool {
        let rules = &mut self.structural_owners.conditional_formats;
        let count = rules.len();
        rules.retain(|rule| rule.key != key);
        let changed = rules.len() != count;
        if changed {
            self.close_priorities();
        }
        self.conditional_formats_changed(changed)
    }

    /// Gives a rule another turn, from 1. The rules between its old and its new one move up or
    /// down by one.
    pub fn move_conditional_format(&mut self, key: u32, priority: u32) -> bool {
        let mut order = self.priority_order();
        let rules = &self.structural_owners.conditional_formats;
        let Some(place) = order.iter().position(|index| rules[*index].key == key) else {
            return false;
        };
        let index = order.remove(place);
        let place = (priority.max(1) as usize - 1).min(order.len());
        order.insert(place, index);
        self.set_priorities(&order);
        self.conditional_formats_changed(true)
    }

    fn priority_order(&self) -> Vec<usize> {
        let rules = &self.structural_owners.conditional_formats;
        let mut order = (0..rules.len()).collect::<Vec<_>>();
        order.sort_by_key(|index| turn(&rules[*index]));
        order
    }

    fn set_priorities(&mut self, order: &[usize]) {
        for (turn, index) in (1..).zip(order) {
            self.structural_owners.conditional_formats[*index].priority = turn;
        }
    }

    /// Counts the priorities from 1 without gaps, as Excel does.
    fn close_priorities(&mut self) {
        let order = self.priority_order();
        self.set_priorities(&order);
    }

    /// Puts the conditional formats of copied cells in the place of those that the cells of the
    /// areas have. A rule that the cells have already stays as it is, one that says the same as
    /// another joins it, and the others come last.
    pub fn put_conditional_formats(
        &mut self,
        areas: &[Rect],
        rules: Vec<ConditionalFormat>,
    ) -> bool {
        let mut rules = rules_within(&rules, areas);
        rules.sort_by_key(turn);
        let mut changed = false;
        for old in std::mem::take(&mut self.structural_owners.conditional_formats) {
            let mut kept = Vec::new();
            rules.retain(|rule| {
                let is_there =
                    without(&rule.ranges, &old.ranges).is_empty() && old.says_the_same_as(rule);
                if is_there {
                    kept.extend(rule.ranges.iter().copied());
                }
                !is_there
            });
            let mut rest = vec![old];
            changed |= clear_rules(&mut rest, &without(areas, &kept));
            self.structural_owners.conditional_formats.extend(rest);
        }
        if changed {
            self.close_priorities();
        }
        for mut rule in rules {
            changed = true;
            let same = self
                .structural_owners
                .conditional_formats
                .iter_mut()
                .find(|other| other.says_the_same_as(&rule));
            if let Some(same) = same {
                let mut ranges = same.ranges.clone();
                for range in std::mem::take(&mut rule.ranges) {
                    add_range(&mut ranges, range);
                }
                set_rule_ranges(same, ranges);
                continue;
            }
            self.add_conditional_format(rule);
        }
        self.conditional_formats_changed(changed)
    }

    /// The conditional formats of the cells that are copied as they are for the cells that get them.
    pub fn copied_conditional_formats(&self, path: &CopyPath) -> Vec<ConditionalFormat> {
        copied_rules(self.conditional_formats(), path)
    }

    /// Gives the cells of `target` the conditional formats of the row or column `source` next to
    /// it.
    pub fn fill_conditional_formats(&mut self, source: Rect, target: Rect) -> bool {
        let filled = filled_rules(self.conditional_formats(), source, target);
        self.put_conditional_formats(&[target], filled)
    }

    fn conditional_formats_changed(&mut self, changed: bool) -> bool {
        if changed {
            self.layout_changes.conditional_formats = true;
            self.dirty = true;
        }
        changed
    }
}

/// The order of the rules. Those without a priority come last.
fn turn(rule: &ConditionalFormat) -> u32 {
    rule.priority.wrapping_sub(1)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn rect(row_first: u32, col_first: u32, row_last: u32, col_last: u32) -> Rect {
        Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        }
    }

    fn expression(ranges: &[Rect], formula: &str) -> ConditionalFormat {
        ConditionalFormat::new(
            ranges.to_vec(),
            ConditionKind::Expression,
            vec![formula.to_string()],
        )
    }

    fn worksheet(rules: &[ConditionalFormat]) -> WorksheetData {
        let mut worksheet = WorksheetData::default();
        for rule in rules {
            worksheet.add_conditional_format(rule.clone());
        }
        worksheet
    }

    /// The keys, priorities, first ranges, and formulas of the rules.
    fn told(worksheet: &WorksheetData) -> Vec<(u32, u32, Vec<Rect>, Vec<&str>)> {
        worksheet
            .conditional_formats()
            .iter()
            .map(|rule| {
                (
                    rule.key,
                    rule.priority,
                    rule.ranges.clone(),
                    rule.formulas(),
                )
            })
            .collect()
    }

    #[test]
    fn rules_take_turns_without_gaps() {
        let area = rect(1, 1, 9, 1);
        let mut sheet = worksheet(&["A1>1", "A1>2", "A1>3"].map(|text| expression(&[area], text)));
        assert!(sheet.move_conditional_format(3, 1));
        let priorities = |sheet: &WorksheetData| {
            let rules = sheet.conditional_formats().iter();
            rules
                .map(|rule| (rule.key, rule.priority))
                .collect::<Vec<_>>()
        };
        assert_eq!(priorities(&sheet), [(1, 2), (2, 3), (3, 1)]);
        let first = sheet.conditional_formats_of(&[rect(9, 1, 20, 1)]);
        assert_eq!(first[0].key, 3);
        assert!(sheet.move_conditional_format(3, 99));
        assert_eq!(priorities(&sheet), [(1, 1), (2, 2), (3, 3)]);
        assert!(sheet.delete_conditional_format(1));
        assert_eq!(priorities(&sheet), [(2, 1), (3, 2)]);
        assert!(!sheet.move_conditional_format(1, 1));
        // A key is not given again.
        assert_eq!(sheet.add_conditional_format(expression(&[area], "1")), 4);
    }

    #[test]
    fn conditions_are_stated_as_formulas_of_the_first_cell() {
        let text = ConditionKind::Text {
            condition: TextCondition::BeginsWith,
            text: "A1 \"x\"".to_string(),
        };
        assert_eq!(
            text.stated_formula((3, 2)).as_deref(),
            Some(r#"LEFT(B3,LEN("A1 ""x"""))="A1 ""x""""#)
        );
        let blanks = ConditionKind::Blanks.stated_formula((1, 1));
        assert_eq!(blanks.as_deref(), Some("LEN(TRIM(A1))=0"));
        assert_eq!(ConditionKind::Expression.stated_formula((1, 1)), None);
    }

    #[test]
    fn rules_split_and_join_with_their_cells() {
        let bar = DataBar {
            low: Threshold::new(ThresholdKind::Lowest, None),
            high: Threshold::new(ThresholdKind::Formula, Some("$D$1")),
            color: StyleColor::rgb(0),
            shows_value: true,
            shortest: 10,
            longest: 90,
            extended: None,
        };
        let bar = ConditionalFormat::new(
            vec![rect(1, 2, 9, 2)],
            ConditionKind::DataBar(Box::new(bar)),
            Vec::new(),
        );
        let mut sheet = worksheet(&[expression(&[rect(1, 1, 9, 1)], "A1>B1"), bar]);
        assert!(sheet.clear_conditional_formats(&[rect(1, 1, 3, 2)]));
        assert_eq!(
            told(&sheet),
            [
                (1, 1, vec![rect(4, 1, 9, 1)], vec!["A4>B4"]),
                (2, 2, vec![rect(4, 2, 9, 2)], vec!["$D$1"]),
            ]
        );
        // The rules come back to the cells that they were taken from.
        let copied = sheet.copied_conditional_formats(&CopyPath::between(
            rect(4, 1, 6, 2),
            rect(1, 1, 3, 2),
            false,
        ));
        assert!(sheet.put_conditional_formats(&[rect(1, 1, 3, 2)], copied));
        assert_eq!(
            told(&sheet),
            [
                (1, 1, vec![rect(1, 1, 9, 1)], vec!["A1>B1"]),
                (2, 2, vec![rect(1, 2, 9, 2)], vec!["$D$1"]),
            ]
        );
        // Cells that have a rule already keep it.
        let copied = sheet.copied_conditional_formats(&CopyPath::between(
            rect(2, 1, 2, 2),
            rect(5, 1, 5, 2),
            false,
        ));
        assert!(!sheet.put_conditional_formats(&[rect(5, 1, 5, 2)], copied));
        assert_eq!(sheet.conditional_formats().len(), 2);
        assert!(sheet.fill_conditional_formats(rect(1, 1, 9, 1), rect(1, 3, 9, 3)));
        assert_eq!(sheet.conditional_formats()[0].ranges.len(), 2);
        assert!(!sheet.clear_conditional_formats(&[rect(50, 1, 60, 9)]));
    }
}
