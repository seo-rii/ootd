//! Data validation: what cells accept and what they tell the person who fills them in.

use crate::WorksheetData;
use crate::rules::{
    CellRule, add_range, clear_rules, copied_rules, filled_rules, formulas_agree, rules_within,
    set_rule_ranges, within, without,
};
use office_common::Rect;

/// What a cell with a validation accepts.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum ValidationKind {
    /// Anything. The validation only shows a message.
    #[default]
    Any,
    Whole,
    Decimal,
    List,
    Date,
    Time,
    TextLength,
    Custom,
}

/// What happens to a value that a cell does not accept.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum ValidationAlert {
    #[default]
    Stop,
    Warning,
    Information,
}

/// How a rule compares a cell with its one or two operands.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum RuleOperator {
    #[default]
    Between,
    NotBetween,
    Equal,
    NotEqual,
    Greater,
    Less,
    GreaterOrEqual,
    LessOrEqual,
}

impl RuleOperator {
    /// Whether the comparison has two operands.
    pub fn takes_two(self) -> bool {
        matches!(self, Self::Between | Self::NotBetween)
    }
}

/// The titles and messages of a validation.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct ValidationTexts {
    pub input_title: String,
    pub input_message: String,
    pub error_title: String,
    pub error_message: String,
}

/// One validation and the cells that have it.
#[derive(Debug, Clone, PartialEq)]
pub struct DataValidation {
    pub ranges: Vec<Rect>,
    pub kind: ValidationKind,
    pub alert: ValidationAlert,
    pub operator: RuleOperator,
    /// The operands in the grammar that users type, without an equals sign. A list of fixed values
    /// is a string literal with commas.
    pub first: Option<String>,
    pub second: Option<String>,
    pub ignores_blank: bool,
    /// Whether a list is offered in the cell.
    pub shows_list: bool,
    pub shows_input: bool,
    pub shows_error: bool,
    pub texts: ValidationTexts,
    /// The input method that the cell turns on, as `XlIMEMode` counts them.
    pub ime_mode: u8,
    /// Whether it is among the worksheet's extensions, where Excel puts those that look at other
    /// worksheets.
    pub extension: bool,
    /// The element that it was read from.
    pub source: Option<Vec<u8>>,
}

impl Default for DataValidation {
    /// What `Validation.Add` starts from.
    fn default() -> Self {
        Self {
            ranges: Vec::new(),
            kind: ValidationKind::default(),
            alert: ValidationAlert::default(),
            operator: RuleOperator::default(),
            first: None,
            second: None,
            ignores_blank: true,
            shows_list: true,
            shows_input: true,
            shows_error: true,
            texts: ValidationTexts::default(),
            ime_mode: 0,
            extension: false,
            source: None,
        }
    }
}

impl CellRule for DataValidation {
    fn ranges(&self) -> &[Rect] {
        &self.ranges
    }

    fn set_ranges(&mut self, ranges: Vec<Rect>) {
        self.ranges = ranges;
    }

    fn formulas(&self) -> Vec<&str> {
        [&self.first, &self.second]
            .into_iter()
            .filter_map(Option::as_deref)
            .collect()
    }

    fn formulas_mut(&mut self) -> Vec<&mut String> {
        [&mut self.first, &mut self.second]
            .into_iter()
            .filter_map(Option::as_mut)
            .collect()
    }
}

impl DataValidation {
    /// Whether another validation says the same for its cells.
    fn says_the_same_as(&self, other: &Self) -> bool {
        let settings = |validation: &Self| Self {
            ranges: Vec::new(),
            first: validation.first.as_ref().map(|_| String::new()),
            second: validation.second.as_ref().map(|_| String::new()),
            extension: false,
            source: None,
            ..validation.clone()
        };
        settings(self) == settings(other) && formulas_agree(self, other)
    }
}

/// The validation of the cells of a range.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum RangeValidation<'a> {
    /// No cell has one.
    None,
    /// All cells have the same.
    One(&'a DataValidation),
    /// Cells have different ones, or only some have one.
    Mixed,
}

impl WorksheetData {
    pub fn validations(&self) -> &[DataValidation] {
        &self.structural_owners.validations
    }

    /// The validation of a cell. Of several, the first counts.
    pub fn validation_at(&self, key: (u32, u32)) -> Option<&DataValidation> {
        self.validations()
            .iter()
            .find(|validation| validation.applies_to(key))
    }

    pub fn validation_of(&self, areas: &[Rect]) -> RangeValidation<'_> {
        let mut left = areas.to_vec();
        let mut found = None::<&DataValidation>;
        for validation in self.validations() {
            let met = within(&validation.ranges, &left);
            if met.is_empty() {
                continue;
            }
            if found.is_some_and(|found| !found.says_the_same_as(validation)) {
                return RangeValidation::Mixed;
            }
            found = found.or(Some(validation));
            left = without(&left, &met);
        }
        match found {
            None => RangeValidation::None,
            Some(validation) if left.is_empty() => RangeValidation::One(validation),
            Some(_) => RangeValidation::Mixed,
        }
    }

    /// Takes the validations off the cells of the areas.
    pub fn clear_validations(&mut self, areas: &[Rect]) -> bool {
        let changed = clear_rules(&mut self.structural_owners.validations, areas);
        self.validations_changed(changed)
    }

    /// Gives the cells of its ranges this validation in place of the ones that they have.
    pub fn set_validation(&mut self, mut validation: DataValidation) {
        validation.source = None;
        self.clear_validations(&validation.ranges.clone());
        self.add_validation(validation);
    }

    fn add_validation(&mut self, validation: DataValidation) {
        let validations = &mut self.structural_owners.validations;
        match validations
            .iter_mut()
            .find(|other| other.says_the_same_as(&validation))
        {
            Some(other) => {
                let mut ranges = other.ranges.clone();
                for range in validation.ranges {
                    add_range(&mut ranges, range);
                }
                set_rule_ranges(other, ranges);
            }
            None => validations.push(validation),
        }
        self.validations_changed(true);
    }

    /// Puts the validations of copied cells in the place of those that the cells of the areas
    /// have.
    pub fn put_validations(&mut self, areas: &[Rect], validations: Vec<DataValidation>) -> bool {
        let mut changed = self.clear_validations(areas);
        for mut validation in rules_within(&validations, areas) {
            validation.source = None;
            self.add_validation(validation);
            changed = true;
        }
        changed
    }

    /// The validations that the cells of `source` have after a copy to `target`.
    pub fn copied_validations(
        &self,
        source: Rect,
        target: Rect,
        transpose: bool,
    ) -> Vec<DataValidation> {
        copied_rules(self.validations(), source, target, transpose)
    }

    /// Gives the cells of `target` the validations of the row or column `source` next to it.
    pub fn fill_validations(&mut self, source: Rect, target: Rect) -> bool {
        let filled = filled_rules(self.validations(), source, target);
        self.put_validations(&[target], filled)
    }

    fn validations_changed(&mut self, changed: bool) -> bool {
        if changed {
            self.layout_changes.validations = true;
            self.dirty = true;
        }
        changed
    }
}
