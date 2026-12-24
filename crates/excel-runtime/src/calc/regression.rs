//! `LINEST`, `LOGEST`, `TREND` and `GROWTH`: the line or curve nearest to known values, for one
//! or several variables.

use super::*;

pub(super) const REGRESSION_FUNCTION_NAMES: [&str; 4] = ["GROWTH", "LINEST", "LOGEST", "TREND"];

/// Numbers in rows and columns.
struct Table {
    rows: usize,
    cols: usize,
    numbers: Vec<f64>,
}

impl Table {
    /// Reads an argument, of which every value has to be a number.
    fn of(value: &FormulaValueProbe) -> Result<Self, FormulaEvalError> {
        let array = formula_array_operand(value.clone())?;
        let numbers = array
            .values
            .into_iter()
            .map(|value| match value {
                CellValue::Number(number) => Ok(number),
                CellValue::Error(error) => Err(formula_eval_error_from_cell_error(error)),
                _ => Err(FormulaEvalError::Value),
            })
            .collect::<Result<_, _>>()?;
        Ok(Self {
            rows: array.rows,
            cols: array.cols,
            numbers,
        })
    }

    fn row(&self, row: usize) -> Vec<f64> {
        self.numbers[row * self.cols..][..self.cols].to_vec()
    }

    fn col(&self, col: usize) -> Vec<f64> {
        let numbers = self.numbers.iter().skip(col).step_by(self.cols);
        numbers.copied().collect()
    }
}

/// How a table of x values belongs to the y values.
enum Layout {
    /// One variable, with an x value in the place of each y value.
    Single,
    /// A variable in each column next to a column of y values.
    Columns,
    /// A variable in each row below a row of y values.
    Rows,
}

impl Layout {
    fn of(known_y: &Table, known_x: &Table) -> Result<Self, FormulaEvalError> {
        if (known_x.rows, known_x.cols) == (known_y.rows, known_y.cols) {
            Ok(Self::Single)
        } else if known_y.cols == 1 && known_x.rows == known_y.rows {
            Ok(Self::Columns)
        } else if known_y.rows == 1 && known_x.cols == known_y.cols {
            Ok(Self::Rows)
        } else {
            Err(FormulaEvalError::Ref)
        }
    }

    fn variables(&self, table: &Table) -> Vec<Vec<f64>> {
        match self {
            Self::Single => vec![table.numbers.clone()],
            Self::Columns => (0..table.cols).map(|col| table.col(col)).collect(),
            Self::Rows => (0..table.rows).map(|row| table.row(row)).collect(),
        }
    }
}

fn dot(left: &[f64], right: &[f64]) -> f64 {
    left.iter()
        .zip(right)
        .map(|(left, right)| left * right)
        .sum()
}

fn length(vector: &[f64]) -> f64 {
    dot(vector, vector).sqrt()
}

fn add_scaled(vector: &mut [f64], factor: f64, other: &[f64]) {
    for (value, other) in vector.iter_mut().zip(other) {
        *value += factor * other;
    }
}

/// The least-squares fit of `y = constant + sum(coefficients * x)`.
struct Regression {
    coefficients: Vec<f64>,
    constant: f64,
    /// The standard errors as multiples of that of the y values.
    coefficient_errors: Vec<f64>,
    constant_error: f64,
    /// The variables that are not redundant.
    rank: usize,
    degrees_of_freedom: usize,
    explained: f64,
    residual: f64,
}

/// A direction in which the x values differ, as the sum of `parts[j]` times each variable.
struct Direction {
    vector: Vec<f64>,
    parts: Vec<f64>,
}

impl Regression {
    fn new(known_y: &[f64], variables: &[Vec<f64>], constant: bool) -> Self {
        let mean = |values: &[f64]| {
            if constant {
                values.iter().sum::<f64>() / values.len() as f64
            } else {
                0.0
            }
        };
        let centered = |values: &[f64], mean: f64| -> Vec<f64> {
            values.iter().map(|value| value - mean).collect()
        };
        let means: Vec<f64> = variables.iter().map(|variable| mean(variable)).collect();
        let directions = Self::directions(
            variables
                .iter()
                .zip(&means)
                .map(|(variable, &mean)| (centered(variable, mean), length(variable)))
                .collect(),
        );

        let mean_y = mean(known_y);
        let mut rest = centered(known_y, mean_y);
        let mut fit = Self {
            coefficients: vec![0.0; variables.len()],
            constant: mean_y,
            coefficient_errors: vec![0.0; variables.len()],
            constant_error: if constant {
                1.0 / known_y.len() as f64
            } else {
                0.0
            },
            rank: directions.len(),
            degrees_of_freedom: known_y
                .len()
                .saturating_sub(directions.len() + usize::from(constant)),
            explained: 0.0,
            residual: 0.0,
        };
        for Direction { vector, parts } in &directions {
            let part = dot(vector, &rest);
            add_scaled(&mut rest, -part, vector);
            fit.explained += part * part;
            add_scaled(&mut fit.coefficients, part, parts);
            for (error, part) in fit.coefficient_errors.iter_mut().zip(parts) {
                *error += part * part;
            }
            fit.constant_error += dot(parts, &means).powi(2);
        }
        fit.constant -= dot(&fit.coefficients, &means);
        for error in &mut fit.coefficient_errors {
            *error = error.sqrt();
        }
        fit.constant_error = fit.constant_error.sqrt();
        // Without degrees of freedom, what is left comes from rounding.
        if fit.degrees_of_freedom > 0 {
            fit.residual = dot(&rest, &rest);
        }
        fit
    }

    /// Makes directions at right angles to each other out of the variables, which come with their
    /// lengths before the means were taken off. The one that has most left goes first, as in
    /// Excel, and those with nothing left are redundant.
    fn directions(variables: Vec<(Vec<f64>, f64)>) -> Vec<Direction> {
        const REDUNDANT: f64 = 1e-9;
        const ROUNDING: f64 = 1e-14;
        let count = variables.len();
        let mut left: Vec<_> = variables
            .into_iter()
            .enumerate()
            .map(|(index, (vector, whole))| {
                let least = (length(&vector) * REDUNDANT).max(whole * ROUNDING);
                let mut parts = vec![0.0; count];
                parts[index] = 1.0;
                (Direction { vector, parts }, least)
            })
            .collect();
        let mut directions: Vec<Direction> = Vec::new();
        loop {
            left.retain(|(direction, least)| length(&direction.vector) > *least);
            // The first of those that are equally long.
            let Some(next) = (0..left.len()).reduce(|best, index| {
                if length(&left[index].0.vector) > length(&left[best].0.vector) {
                    index
                } else {
                    best
                }
            }) else {
                return directions;
            };
            let (mut direction, _) = left.remove(next);
            let scale = 1.0 / length(&direction.vector);
            for value in direction.vector.iter_mut().chain(&mut direction.parts) {
                *value *= scale;
            }
            for (other, _) in &mut left {
                // The second time takes off what rounding left.
                for _ in 0..2 {
                    let part = dot(&direction.vector, &other.vector);
                    add_scaled(&mut other.vector, -part, &direction.vector);
                    add_scaled(&mut other.parts, -part, &direction.parts);
                }
            }
            directions.push(direction);
        }
    }

    fn value_at(&self, variables: &[Vec<f64>], index: usize) -> f64 {
        let parts = self.coefficients.iter().zip(variables);
        self.constant
            + parts
                .map(|(coefficient, variable)| coefficient * variable[index])
                .sum::<f64>()
    }

    /// The rows that `LINEST` returns: the coefficients from the last to the first, and the
    /// constant; then, with statistics, the standard errors, the share of the explained squares
    /// and the standard error of y, the F statistic and the degrees of freedom, and the squares.
    fn rows(&self, exponential: bool, statistics: bool, constant: bool) -> Vec<Vec<CellValue>> {
        let shown = |value: f64| number(if exponential { value.exp() } else { value });
        let row = |values: &[f64], last: CellValue| -> Vec<CellValue> {
            let values = values.iter().rev().copied();
            values.map(number).chain([last]).collect()
        };
        let mut rows = vec![
            (self.coefficients.iter().rev().copied().map(shown))
                .chain([shown(self.constant)])
                .collect(),
        ];
        if statistics {
            let freedom = self.degrees_of_freedom as f64;
            let error = if freedom == 0.0 {
                0.0
            } else {
                (self.residual / freedom).sqrt()
            };
            let errors = self.coefficient_errors.iter().map(|part| part * error);
            let total = self.explained + self.residual;
            rows.push(row(
                &errors.collect::<Vec<_>>(),
                if constant {
                    number(self.constant_error * error)
                } else {
                    CellValue::Error(CellError::NA)
                },
            ));
            let share = if total == 0.0 {
                1.0
            } else {
                self.explained / total
            };
            rows.push(vec![number(share), number(error)]);
            rows.push(vec![
                number(self.explained / self.rank as f64 / (self.residual / freedom)),
                number(freedom),
            ]);
            rows.push(vec![number(self.explained), number(self.residual)]);
        }
        rows
    }
}

fn number(value: f64) -> CellValue {
    if value.is_finite() {
        CellValue::Number(value)
    } else {
        CellValue::Error(CellError::Num)
    }
}

impl FormulaParser<'_, '_, '_> {
    /// One of `REGRESSION_FUNCTION_NAMES`, whose `(` is consumed.
    pub(super) fn parse_regression_function(
        &mut self,
        name: &str,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let predicts = matches!(name, "TREND" | "GROWTH");
        let exponential = matches!(name, "LOGEST" | "GROWTH");
        let table_count = if predicts { 3 } else { 2 };
        let arguments = self.parse_call_arguments(|index| index < table_count)?;
        if arguments.len() > 4 {
            return Err(FormulaEvalError::Unsupported);
        }
        let table = |index: usize| match arguments.get(index) {
            None | Some(FormulaValueProbe::Omitted) => Ok(None),
            Some(value) if index < table_count => Table::of(value).map(Some),
            Some(_) => Ok(None),
        };
        let mut known_y = table(0)?.ok_or(FormulaEvalError::Value)?;
        let known_x = table(1)?;
        let new_x = if predicts { table(2)? } else { None };
        let constant = self.number_or(&arguments, if predicts { 3 } else { 2 }, 1.0)? != 0.0;
        if exponential {
            for value in &mut known_y.numbers {
                if *value <= 0.0 {
                    return Err(FormulaEvalError::Num);
                }
                *value = value.ln();
            }
        }

        let known_x = known_x.unwrap_or_else(|| Table {
            rows: known_y.rows,
            cols: known_y.cols,
            numbers: (1..=known_y.numbers.len()).map(|x| x as f64).collect(),
        });
        let layout = Layout::of(&known_y, &known_x)?;
        let variables = layout.variables(&known_x);
        let fit = Regression::new(&known_y.numbers, &variables, constant);
        if !predicts {
            let statistics = self.flag(&arguments, 3)?;
            let rows = fit.rows(exponential, statistics, constant);
            let cols = variables.len() + 1;
            let mut values = Vec::with_capacity(rows.len() * cols);
            for mut row in rows.iter().cloned() {
                row.resize(cols, CellValue::Error(CellError::NA));
                values.extend(row);
            }
            return Ok(FormulaValueProbe::Array(FormulaArrayResult {
                rows: rows.len(),
                cols,
                values,
            }));
        }

        let new_x = new_x.unwrap_or(known_x);
        let new_variables = layout.variables(&new_x);
        if new_variables.len() != variables.len() {
            return Err(FormulaEvalError::Ref);
        }
        let (rows, cols) = match layout {
            Layout::Single => (new_x.rows, new_x.cols),
            Layout::Columns => (new_x.rows, 1),
            Layout::Rows => (1, new_x.cols),
        };
        let values = (0..rows * cols)
            .map(|index| fit.value_at(&new_variables, index))
            .map(|value| number(if exponential { value.exp() } else { value }))
            .collect();
        Ok(FormulaValueProbe::Array(FormulaArrayResult {
            rows,
            cols,
            values,
        }))
    }
}
