//! `COUNT`, `SUBTOTAL`, and `AGGREGATE`, which choose among the values of their arguments: by
//! type, by whether the row is hidden, and by whether the cell holds another subtotal.

use super::*;
use excel_xlsx::WorksheetLayout;

/// The hidden rows whose values a function leaves out.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum HiddenRows {
    Kept,
    /// Rows an active filter hides.
    Filtered,
    /// Rows hidden by a filter or by hand.
    All,
}

/// The cells of a reference that a function leaves out.
#[derive(Debug, Clone, Copy)]
struct SkippedCells {
    hidden: HiddenRows,
    subtotals: bool,
}

/// What an argument contributes.
enum ArgumentValues {
    /// The nonblank values of a reference or an array.
    Many(Vec<CellValue>),
    One(FormulaValueProbe),
}

const PERCENTILE_FUNCTIONS: std::ops::RangeInclusive<i64> = 14..=19;

impl FormulaEvaluator<'_> {
    /// The row and column layout of a worksheet, read once per calculation cycle.
    pub(super) fn worksheet_layout(
        &self,
        sheet_id: SheetId,
    ) -> Result<Rc<WorksheetLayout>, FormulaEvalError> {
        if let Some(layout) = self.context.layouts().borrow().get(&sheet_id) {
            return Ok(Rc::clone(layout));
        }
        let worksheet = self
            .state
            .formula_sheet_data(sheet_id)
            .ok_or(FormulaEvalError::Ref)?;
        let layout =
            Rc::new(WorksheetLayout::read(worksheet).map_err(|_| FormulaEvalError::Unsupported)?);
        self.context
            .layouts()
            .borrow_mut()
            .insert(sheet_id, Rc::clone(&layout));
        Ok(layout)
    }

    /// Whether a function that leaves out `hidden` rows leaves out this one.
    fn row_is_left_out(
        &self,
        sheet_id: SheetId,
        row: u32,
        hidden: HiddenRows,
        layout: &WorksheetLayout,
    ) -> bool {
        let in_filter = || {
            layout
                .filtered_ranges
                .iter()
                .any(|range| row > range.row_first && row <= range.row_last)
                || self
                    .context
                    .tables(self.state)
                    .row_is_filtered(sheet_id, row)
        };
        layout.hidden_rows.contains(&row)
            && match hidden {
                HiddenRows::Kept => false,
                HiddenRows::Filtered => in_filter(),
                HiddenRows::All => true,
            }
    }

    fn reference_values_except(
        &mut self,
        reference: &FormulaReference,
        skipped: SkippedCells,
    ) -> Result<Vec<CellValue>, FormulaEvalError> {
        let mut kept = Vec::new();
        for &(sheet_id, rect) in reference.areas() {
            let layout = match skipped.hidden {
                HiddenRows::Kept => None,
                _ => Some(self.worksheet_layout(sheet_id)?),
            };
            let values = self.range_values(sheet_id, rect)?;
            let width = u64::from(rect.width());
            let worksheet = self.state.formula_sheet_data(sheet_id);
            for (offset, value) in values.iter() {
                let row = rect.row_first + (offset / width) as u32;
                let col = rect.col_first + (offset % width) as u32;
                let is_subtotal = || {
                    worksheet
                        .and_then(|worksheet| worksheet.cells.get(&(row, col)))
                        .and_then(|cell| cell.formula.as_ref())
                        .is_some_and(|formula| {
                            formula_source_has_top_level_function(formula, "SUBTOTAL")
                                || formula_source_has_top_level_function(formula, "AGGREGATE")
                        })
                };
                let left_out = layout.as_ref().is_some_and(|layout| {
                    self.row_is_left_out(sheet_id, row, skipped.hidden, layout)
                }) || (skipped.subtotals && is_subtotal());
                if !left_out {
                    kept.push(value.clone());
                }
            }
        }
        Ok(kept)
    }
}

impl FormulaParser<'_, '_, '_> {
    fn parse_argument_values(
        &mut self,
        skipped: SkippedCells,
    ) -> Result<ArgumentValues, FormulaEvalError> {
        if let Some(reference) = self.parse_reference_set_before_boundary(&[',', ')'])? {
            return self
                .evaluator
                .reference_values_except(&reference, skipped)
                .map(ArgumentValues::Many);
        }
        Ok(match self.parse_value_probe_argument()? {
            FormulaValueProbe::Array(array) => ArgumentValues::Many(
                array
                    .values
                    .into_iter()
                    .filter(|value| !matches!(value, CellValue::Blank))
                    .collect(),
            ),
            value => ArgumentValues::One(value),
        })
    }

    /// `COUNT`: the numbers in ranges and arrays, and the arguments that read as numbers. Errors
    /// and other values do not count.
    pub(super) fn parse_count_function(&mut self) -> Result<f64, FormulaEvalError> {
        let skipped = SkippedCells {
            hidden: HiddenRows::Kept,
            subtotals: false,
        };
        let mut count = 0_usize;
        loop {
            self.skip_whitespace();
            if matches!(self.peek_char(), Some(',' | ')')) {
                // An empty argument is a 0, but a call without arguments counts nothing.
                count += usize::from(self.peek_char() == Some(',') || count > 0);
            } else {
                count += match self.parse_argument_values(skipped)? {
                    ArgumentValues::Many(values) => values
                        .iter()
                        .filter(|value| matches!(value, CellValue::Number(_)))
                        .count(),
                    ArgumentValues::One(value) => usize::from(self.typed_number(value).is_ok()),
                };
            }
            self.skip_whitespace();
            if self.consume_char(')') {
                return Ok(count as f64);
            }
            if !self.consume_char(',') {
                return Err(FormulaEvalError::Unsupported);
            }
        }
    }

    pub(super) fn parse_subtotal_function(&mut self) -> Result<f64, FormulaEvalError> {
        let function = formula_integer_argument(self.parse_comparison()?)?;
        let (function, hidden) = match function {
            1..=11 => (function, HiddenRows::Filtered),
            101..=111 => (function - 100, HiddenRows::All),
            _ => return Err(FormulaEvalError::Value),
        };
        let skipped = SkippedCells {
            hidden,
            subtotals: true,
        };
        self.parse_selected_aggregate(function, skipped, false)
    }

    pub(super) fn parse_aggregate_function(&mut self) -> Result<f64, FormulaEvalError> {
        let function = formula_integer_argument(self.parse_comparison()?)?;
        if !(1..=19).contains(&function) {
            return Err(FormulaEvalError::Value);
        }
        self.skip_whitespace();
        if !self.consume_char(',') {
            return Err(FormulaEvalError::Unsupported);
        }
        self.skip_whitespace();
        let options = if self.peek_char() == Some(',') {
            0
        } else {
            formula_integer_argument(self.parse_comparison()?)?
        };
        if !(0..=7).contains(&options) {
            return Err(FormulaEvalError::Value);
        }
        let skipped = SkippedCells {
            hidden: if options % 2 == 1 {
                HiddenRows::All
            } else {
                HiddenRows::Kept
            },
            subtotals: options < 4,
        };
        self.parse_selected_aggregate(function, skipped, matches!(options, 2 | 3 | 6 | 7))
    }

    /// The function a `SUBTOTAL` or `AGGREGATE` number names, over the arguments that follow it.
    fn parse_selected_aggregate(
        &mut self,
        function: i64,
        skipped: SkippedCells,
        ignore_errors: bool,
    ) -> Result<f64, FormulaEvalError> {
        self.skip_whitespace();
        if !self.consume_char(',') {
            return Err(FormulaEvalError::Unsupported);
        }
        let takes_position = PERCENTILE_FUNCTIONS.contains(&function);
        let mut numbers = Vec::new();
        let mut filled = 0_usize;
        let mut position = None;
        loop {
            // The large, small, and percentile functions compute their array argument with
            // whole ranges: `AGGREGATE(15,6,ROW(A1:A9)/(A1:A9="x"),1)`.
            let arrays = self.evaluator.range_operands_are_arrays;
            self.evaluator.range_operands_are_arrays |= takes_position;
            let values = self.parse_argument_values(skipped);
            self.evaluator.range_operands_are_arrays = arrays;
            match values? {
                ArgumentValues::Many(values) => {
                    for value in values {
                        match value {
                            CellValue::Error(_) if ignore_errors => {}
                            // Counting functions count around errors.
                            CellValue::Error(_) if matches!(function, 2 | 3) => filled += 1,
                            CellValue::Error(error) => {
                                return Err(formula_eval_error_from_cell_error(error));
                            }
                            CellValue::Number(number) => {
                                filled += 1;
                                numbers.push(number);
                            }
                            _ => filled += 1,
                        }
                    }
                }
                ArgumentValues::One(FormulaValueProbe::Error(_)) if ignore_errors => {}
                // A reference that a deletion took away is not a value to count around.
                ArgumentValues::One(FormulaValueProbe::Error(FormulaEvalError::Ref)) => {
                    return Err(FormulaEvalError::Ref);
                }
                ArgumentValues::One(value) => {
                    filled += 1;
                    match self.typed_number(value) {
                        Ok(number) => numbers.push(number),
                        Err(_) if matches!(function, 2 | 3) => {}
                        Err(error) => return Err(error),
                    }
                }
            }
            self.skip_whitespace();
            if takes_position && position.is_none() {
                if !self.consume_char(',') {
                    return Err(FormulaEvalError::Unsupported);
                }
                position = Some(self.parse_comparison()?);
                self.skip_whitespace();
                return if self.consume_char(')') {
                    aggregate_at_position(function, numbers, position.unwrap_or_default())
                } else {
                    Err(FormulaEvalError::Unsupported)
                };
            }
            if self.consume_char(')') {
                break;
            }
            if !self.consume_char(',') {
                return Err(FormulaEvalError::Unsupported);
            }
        }
        let function = match function {
            1 => FormulaAggregateFunction::Average,
            2 => FormulaAggregateFunction::Count,
            3 => return Ok(filled as f64),
            4 => FormulaAggregateFunction::Max,
            5 => FormulaAggregateFunction::Min,
            6 => FormulaAggregateFunction::Product,
            7 => FormulaAggregateFunction::StDevS,
            8 => FormulaAggregateFunction::StDevP,
            9 => FormulaAggregateFunction::Sum,
            10 => FormulaAggregateFunction::VarS,
            11 => FormulaAggregateFunction::VarP,
            12 => FormulaAggregateFunction::Median,
            13 => FormulaAggregateFunction::ModeSngl,
            _ => return Err(FormulaEvalError::Value),
        };
        function.evaluate(&numbers)
    }
}

/// `AGGREGATE` functions 14 to 19: the k-th largest or smallest value, percentiles, quartiles.
fn aggregate_at_position(
    function: i64,
    mut values: Vec<f64>,
    k: f64,
) -> Result<f64, FormulaEvalError> {
    if values.is_empty() || !k.is_finite() {
        return Err(FormulaEvalError::Num);
    }
    values.sort_by(f64::total_cmp);
    let count = values.len() as f64;
    // A rank between two values, counted from 0, takes its share of both.
    let at_rank = |rank: f64| {
        let lower = values[rank.floor() as usize];
        let upper = values[rank.ceil() as usize];
        lower + (upper - lower) * rank.fract()
    };
    let share = if matches!(function, 17 | 19) {
        k.trunc() / 4.0
    } else {
        k
    };
    match function {
        14 | 15 => {
            // `LARGE` and `SMALL` take the next whole position of a fraction.
            let position = k.ceil();
            if !(1.0..=count).contains(&position) {
                return Err(FormulaEvalError::Num);
            }
            Ok(at_rank(if function == 14 {
                count - position
            } else {
                position - 1.0
            }))
        }
        16 | 17 if (0.0..=1.0).contains(&share) => Ok(at_rank(share * (count - 1.0))),
        18 | 19 => {
            let rank = share * (count + 1.0);
            if share > 0.0 && share < 1.0 && (1.0..=count).contains(&rank) {
                Ok(at_rank(rank - 1.0))
            } else {
                Err(FormulaEvalError::Num)
            }
        }
        _ => Err(FormulaEvalError::Num),
    }
}
