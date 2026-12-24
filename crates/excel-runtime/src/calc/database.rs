//! The database functions: `DGET`, `DSUM`, and their relatives.

use super::range_values::RangeValues;
use super::*;
use office_common::is_formula_name_char;
use std::rc::Rc;

pub(super) const DATABASE_FUNCTION_NAMES: [&str; 12] = [
    "DAVERAGE", "DCOUNT", "DCOUNTA", "DGET", "DMAX", "DMIN", "DPRODUCT", "DSTDEV", "DSTDEVP",
    "DSUM", "DVAR", "DVARP",
];

/// A list whose first row has the labels of its columns.
struct Database {
    rect: Rect,
    /// The labels in lowercase; an error is no label.
    labels: Vec<Option<String>>,
    /// What names the database's worksheet in a criterion's formula.
    qualifier: String,
}

/// What a cell below the first row of a criteria range asks of a record.
enum Term {
    Column(usize, Criterion),
    /// A formula written for the first record, under a heading that is no label.
    Computed {
        formula: String,
        position: (SheetId, u32, u32),
    },
    /// A value under a heading that is no label, which is the same for all records.
    Constant(bool),
}

fn label(value: CellValue) -> Option<String> {
    formula_text_from_value_probe(formula_value_probe_from_cell_value(value))
        .ok()
        .map(|text| text.to_lowercase())
}

fn is_true(value: &CellValue) -> bool {
    match value {
        CellValue::Bool(value) => *value,
        CellValue::Number(value) => *value != 0.0,
        _ => false,
    }
}

impl Database {
    fn column(&self, label: &str) -> Option<usize> {
        self.labels
            .iter()
            .position(|other| other.as_deref() == Some(label))
    }

    /// The column of a field argument: a label or a number.
    fn field(&self, field: FormulaValueProbe) -> Result<usize, FormulaEvalError> {
        match field {
            FormulaValueProbe::Number(number) => {
                let number = formula_integer_argument(number)?;
                (1..=self.labels.len() as i64)
                    .contains(&number)
                    .then(|| number as usize - 1)
            }
            FormulaValueProbe::Text(label) => self.column(&label.to_lowercase()),
            FormulaValueProbe::Error(error) => return Err(error),
            _ => None,
        }
        .ok_or(FormulaEvalError::Value)
    }

    /// The formula of a criterion as it reads for a record: relative references move down with
    /// the records, and the label of a column stands for the record's cell in it.
    fn formula_for_record(&self, formula: &str, record: u32) -> String {
        let formula = shift_formula_a1_references(formula, i64::from(record), 0);
        let mut output = String::with_capacity(formula.len());
        let mut rest = formula.as_str();
        while let Some(ch) = rest.chars().next() {
            if matches!(ch, '"' | '\'') {
                let end = rest[1..].find(ch).map_or(rest.len(), |end| end + 2);
                output.push_str(&rest[..end]);
                rest = &rest[end..];
                continue;
            }
            if !is_formula_name_char(ch) {
                output.push(ch);
                rest = &rest[ch.len_utf8()..];
                continue;
            }
            let end = rest
                .find(|ch| !is_formula_name_char(ch))
                .unwrap_or(rest.len());
            let (word, after) = rest.split_at(end);
            let column = (!after.starts_with(['(', '!', ':']) && !output.ends_with(['!', ':']))
                .then(|| self.column(&word.to_lowercase()))
                .flatten()
                .filter(|_| parse_rect_a1(word).is_err() && word.parse::<f64>().is_err());
            match column {
                Some(column) => {
                    output.push_str(&self.qualifier);
                    output.push_str(&format_cell_address(
                        self.rect.row_first + 1 + record,
                        self.rect.col_first + column as u32,
                        true,
                        true,
                    ));
                }
                None => output.push_str(word),
            }
            rest = after;
        }
        output
    }
}

impl FormulaParser<'_, '_, '_> {
    /// A database function whose name and `(` are consumed.
    pub(super) fn parse_database_function(
        &mut self,
        name: &str,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let (sheet_id, rect) = self.parse_reference_argument()?;
        self.expect_char(',')?;
        self.skip_whitespace();
        let field = if self.peek_char() == Some(',') {
            FormulaValueProbe::Omitted
        } else {
            self.parse_value_probe_argument()?
        };
        self.expect_char(',')?;
        let criteria = self.parse_reference_argument()?;
        self.expect_char(')')?;
        if rect.height() < 2 {
            return Err(FormulaEvalError::Value);
        }

        let mut labels = Vec::new();
        for col in rect.col_first..=rect.col_last {
            let value = self
                .evaluator
                .cell_value_or_blank(sheet_id, rect.row_first, col)?;
            labels.push(label(value));
        }
        let qualifier = if criteria.0 == sheet_id {
            String::new()
        } else {
            let sheets = self.evaluator.state.worksheets();
            let name = sheets.iter().find(|sheet| sheet.id == sheet_id);
            name.map_or_else(String::new, |sheet| {
                format!("'{}'!", sheet.name.replace('\'', "''"))
            })
        };
        let database = Database {
            rect,
            labels,
            qualifier,
        };
        // `DCOUNT` and `DCOUNTA` without a field count the matching records.
        let field = match field {
            FormulaValueProbe::Omitted
            | FormulaValueProbe::Blank
            | FormulaValueProbe::Number(0.0)
                if matches!(name, "DCOUNT" | "DCOUNTA") =>
            {
                None
            }
            field => Some(database.field(field)?),
        };
        let alternatives = self.database_criteria(&database, criteria)?;

        let mut columns = Vec::new();
        let mut last = 0;
        for col in rect.col_first..=rect.col_last {
            let values = self.evaluator.range_values(
                sheet_id,
                Rect {
                    row_first: rect.row_first + 1,
                    col_first: col,
                    col_last: col,
                    ..rect
                },
            )?;
            let used = values.iter().last().map_or(0, |(offset, _)| offset + 1);
            last = last.max(used);
            columns.push(values);
        }
        // Below its last value a database has blank records only, which all meet the criteria
        // or all do not.
        let records = u64::from(rect.height() - 1);
        let mut matching = 0;
        let mut values = Vec::new();
        for record in 0..records.min(last + 1) {
            if !self.record_matches(&database, &columns, &alternatives, record as u32)? {
                continue;
            }
            matching += if record == last { records - last } else { 1 };
            values.extend(field.and_then(|field| columns[field].get(record)));
        }
        if field.is_none() {
            return Ok(FormulaValueProbe::Number(matching as f64));
        }
        database_result(name, &values)
    }

    /// The rows of a criteria range, of which a record has to meet one.
    fn database_criteria(
        &mut self,
        database: &Database,
        (sheet_id, rect): (SheetId, Rect),
    ) -> Result<Vec<Vec<Term>>, FormulaEvalError> {
        if rect.height() == 1 {
            return Ok(vec![Vec::new()]);
        }
        let mut columns = Vec::new();
        for col in rect.col_first..=rect.col_last {
            let heading = self
                .evaluator
                .cell_value_or_blank(sheet_id, rect.row_first, col)?;
            let column = match heading {
                CellValue::Blank => None,
                heading => label(heading).and_then(|heading| database.column(&heading)),
            };
            columns.push((col, column));
        }
        let mut alternatives = Vec::new();
        for row in rect.row_first + 1..=rect.row_last {
            let mut terms = Vec::new();
            for &(col, column) in &columns {
                let value = self.evaluator.cell_value_or_blank(sheet_id, row, col);
                if let Some(column) = column {
                    let criterion = Criterion::from_database_cell(value?, self.evaluator.context)?;
                    terms.extend(criterion.map(|criterion| Term::Column(column, criterion)));
                    continue;
                }
                let position = (sheet_id, row, col);
                terms.extend(match self.evaluator.cell_formula_a1_text(position) {
                    Some(formula) => Some(Term::Computed { formula, position }),
                    None => match value? {
                        CellValue::Blank => None,
                        value => Some(Term::Constant(is_true(&value))),
                    },
                });
            }
            alternatives.push(terms);
        }
        Ok(alternatives)
    }

    fn record_matches(
        &mut self,
        database: &Database,
        columns: &[Rc<RangeValues>],
        alternatives: &[Vec<Term>],
        record: u32,
    ) -> Result<bool, FormulaEvalError> {
        'alternatives: for terms in alternatives {
            for term in terms {
                let holds = match term {
                    Term::Column(column, criterion) => criterion.matches(
                        columns[*column].get(u64::from(record)),
                        self.evaluator.context,
                    ),
                    Term::Constant(holds) => *holds,
                    Term::Computed {
                        formula,
                        position: (sheet_id, row, col),
                    } => {
                        let formula = database.formula_for_record(formula, record);
                        match self.evaluator.evaluate_formula_text(
                            *sheet_id,
                            &formula,
                            Some((*row, *col)),
                        ) {
                            Ok(value) => is_true(&value),
                            Err(
                                error
                                @ (FormulaEvalError::Unsupported | FormulaEvalError::Circular),
                            ) => return Err(error),
                            Err(_) => false,
                        }
                    }
                };
                if !holds {
                    continue 'alternatives;
                }
            }
            return Ok(true);
        }
        Ok(false)
    }
}

/// The result of a database function over the values of its field in the matching records.
fn database_result(
    name: &str,
    values: &[&CellValue],
) -> Result<FormulaValueProbe, FormulaEvalError> {
    if name == "DGET" {
        let mut filled = values
            .iter()
            .filter(|value| !value.as_text().is_some_and(str::is_empty));
        return match (filled.next(), filled.next()) {
            (Some(value), None) => Ok(formula_value_probe_from_cell_value((*value).clone())),
            (None, _) => Err(FormulaEvalError::Value),
            _ => Err(FormulaEvalError::Num),
        };
    }
    let mut numbers = Vec::new();
    for value in values {
        match value {
            CellValue::Number(number) => numbers.push(*number),
            CellValue::Error(error) => {
                return Err(formula_eval_error_from_cell_error(error.clone()));
            }
            _ => {}
        }
    }
    let function = match name {
        "DCOUNTA" => return Ok(FormulaValueProbe::Number(values.len() as f64)),
        "DCOUNT" => FormulaAggregateFunction::Count,
        "DAVERAGE" => FormulaAggregateFunction::Average,
        "DMAX" => FormulaAggregateFunction::Max,
        "DMIN" => FormulaAggregateFunction::Min,
        "DPRODUCT" => FormulaAggregateFunction::Product,
        "DSTDEV" => FormulaAggregateFunction::StDevS,
        "DSTDEVP" => FormulaAggregateFunction::StDevP,
        "DSUM" => FormulaAggregateFunction::Sum,
        "DVAR" => FormulaAggregateFunction::VarS,
        "DVARP" => FormulaAggregateFunction::VarP,
        _ => return Err(FormulaEvalError::Unsupported),
    };
    function.evaluate(&numbers).map(FormulaValueProbe::Number)
}
