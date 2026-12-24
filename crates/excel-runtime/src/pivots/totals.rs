//! What the values of several records become.

use excel_model::{PivotFunction, PivotValue};
use office_common::CellError;

/// Everything about some values that the functions of pivot tables need.
#[derive(Debug, Clone, Default)]
pub(super) struct Totals {
    /// How many are not blank.
    filled: u64,
    numbers: u64,
    sum: f64,
    product: f64,
    min: f64,
    max: f64,
    mean: f64,
    /// The sum of the squares of the distances from the mean.
    squares: f64,
    error: Option<CellError>,
}

impl Totals {
    pub(super) fn add(&mut self, value: &PivotValue) {
        let number = match value {
            PivotValue::Missing => return,
            PivotValue::Number(number) | PivotValue::Date(number) => *number,
            PivotValue::Error(error) => {
                self.filled += 1;
                self.error.get_or_insert_with(|| error.clone());
                return;
            }
            PivotValue::Text(_) | PivotValue::Bool(_) => {
                self.filled += 1;
                return;
            }
        };
        self.merge(&Self {
            filled: 1,
            numbers: 1,
            sum: number,
            product: number,
            min: number,
            max: number,
            mean: number,
            squares: 0.0,
            error: None,
        });
    }

    /// Adds what other values are. The order matters for the last digits of a sum.
    pub(super) fn merge(&mut self, other: &Self) {
        self.filled += other.filled;
        if self.error.is_none() {
            self.error.clone_from(&other.error);
        }
        if other.numbers == 0 {
            return;
        }
        if self.numbers == 0 {
            let (filled, error) = (self.filled, self.error.take());
            *self = other.clone();
            (self.filled, self.error) = (filled, error);
            return;
        }
        let (own, others) = (self.numbers as f64, other.numbers as f64);
        let distance = other.mean - self.mean;
        self.numbers += other.numbers;
        let all = self.numbers as f64;
        self.mean += distance * others / all;
        self.squares += other.squares + distance * distance * own * others / all;
        self.sum += other.sum;
        self.product *= other.product;
        self.min = self.min.min(other.min);
        self.max = self.max.max(other.max);
    }

    /// The sum, or the first error among the values.
    pub(super) fn sum(&self) -> PivotValue {
        match &self.error {
            Some(error) => PivotValue::Error(error.clone()),
            None => PivotValue::Number(self.sum),
        }
    }

    /// The result of a function, `None` for a count of nothing, which Excel shows as blank.
    pub(super) fn result(&self, function: PivotFunction) -> Option<PivotValue> {
        let numbers = self.numbers as f64;
        let count = |count: u64| (count > 0).then_some(PivotValue::Number(count as f64));
        match function {
            PivotFunction::Count => return count(self.filled),
            PivotFunction::CountNumbers => return count(self.numbers),
            _ => {}
        }
        if let Some(error) = &self.error {
            return Some(PivotValue::Error(error.clone()));
        }
        let spread = |less: u64| {
            if self.numbers <= less {
                return None;
            }
            Some(self.squares / (self.numbers - less) as f64)
        };
        let result = match function {
            PivotFunction::Sum | PivotFunction::Count | PivotFunction::CountNumbers => {
                Some(self.sum)
            }
            PivotFunction::Average => (self.numbers > 0).then(|| self.sum / numbers),
            PivotFunction::Max => Some(self.max),
            PivotFunction::Min => Some(self.min),
            PivotFunction::Product => Some(self.product),
            PivotFunction::StdDev => spread(1).map(f64::sqrt),
            PivotFunction::StdDevP => spread(0).map(f64::sqrt),
            PivotFunction::Var => spread(1),
            PivotFunction::VarP => spread(0),
        };
        Some(result.map_or(PivotValue::Error(CellError::Div0), PivotValue::Number))
    }
}
