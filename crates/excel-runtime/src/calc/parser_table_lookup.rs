//! `INDEX`, `MATCH`, `LOOKUP`, `VLOOKUP`, `HLOOKUP`, `XLOOKUP`, and `XMATCH` over ranges and
//! arrays.

use super::range_values::RangeValues;
use super::*;
use std::rc::Rc;

/// Functions whose array argument is calculated as an array in every formula.
const ARRAY_TABLE_FUNCTION_NAMES: [&str; 4] = ["INDEX", "LOOKUP", "XLOOKUP", "XMATCH"];

/// Whether a function calculates its array arguments as arrays without `Ctrl+Shift+Enter`.
pub(super) fn takes_array_arguments(name: &str) -> bool {
    ARRAY_ARGUMENT_FUNCTION_NAMES
        .iter()
        .chain(&ARRAY_TABLE_FUNCTION_NAMES)
        .any(|function| name.eq_ignore_ascii_case(function))
}

/// The rows and columns a lookup function searches.
#[derive(Debug, Clone)]
pub(super) enum LookupTable {
    Range(SheetId, Rect),
    Array(FormulaArrayResult),
}

impl LookupTable {
    pub(super) fn rows(&self) -> usize {
        match self {
            Self::Range(_, rect) => rect.height() as usize,
            Self::Array(array) => array.rows,
        }
    }

    pub(super) fn cols(&self) -> usize {
        match self {
            Self::Range(_, rect) => rect.width() as usize,
            Self::Array(array) => array.cols,
        }
    }

    /// The way a one-row or one-column table runs.
    fn orientation(&self) -> Option<FormulaLookupOrientation> {
        if self.cols() == 1 {
            Some(FormulaLookupOrientation::FirstColumn)
        } else if self.rows() == 1 {
            Some(FormulaLookupOrientation::FirstRow)
        } else {
            None
        }
    }
}

impl<'a, 'b, 'state> FormulaParser<'a, 'b, 'state> {
    /// A lookup table argument: a reference, or an expression whose value is an array.
    pub(super) fn parse_table_argument(
        &mut self,
        calculates_arrays: bool,
    ) -> Result<LookupTable, FormulaEvalError> {
        if let Some(reference) = self.parse_reference_set_before_boundary(&[',', ')'])? {
            let (sheet_id, rect) = reference.single_area()?;
            return Ok(LookupTable::Range(sheet_id, rect));
        }
        let arrays = self.evaluator.range_operands_are_arrays;
        self.evaluator.range_operands_are_arrays |= calculates_arrays;
        let value = self.parse_value_probe_argument();
        self.evaluator.range_operands_are_arrays = arrays;
        formula_array_operand(value?).map(LookupTable::Array)
    }

    /// The first row or column of a table as a vector to search.
    fn lookup_vector(
        &mut self,
        table: &LookupTable,
        orientation: FormulaLookupOrientation,
    ) -> Result<LookupVector, FormulaEvalError> {
        let (rows, cols) = match orientation {
            FormulaLookupOrientation::FirstColumn => (table.rows(), 1),
            FormulaLookupOrientation::FirstRow => (1, table.cols()),
        };
        let values = match table {
            LookupTable::Range(sheet_id, rect) => self.evaluator.range_values(
                *sheet_id,
                Rect {
                    row_last: rect.row_first + rows as u32 - 1,
                    col_last: rect.col_first + cols as u32 - 1,
                    ..*rect
                },
            )?,
            LookupTable::Array(array) => {
                Rc::new(RangeValues::from_values((0..rows).flat_map(|row| {
                    (0..cols).map(move |col| array.at(row, col).clone())
                })))
            }
        };
        Ok(LookupVector::new(rows * cols, values))
    }

    /// The part of a table from a cell on, `rows` by `cols`, as a value.
    fn table_part(
        &mut self,
        table: &LookupTable,
        row: usize,
        col: usize,
        rows: usize,
        cols: usize,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        if row + rows > table.rows() || col + cols > table.cols() {
            return Err(FormulaEvalError::Ref);
        }
        match table {
            LookupTable::Range(sheet_id, rect) => {
                let row_first = rect.row_first + row as u32;
                let col_first = rect.col_first + col as u32;
                self.reference_value(&FormulaReference::single(
                    *sheet_id,
                    Rect {
                        row_first,
                        row_last: row_first + rows as u32 - 1,
                        col_first,
                        col_last: col_first + cols as u32 - 1,
                    },
                ))
            }
            LookupTable::Array(array) if rows == 1 && cols == 1 => Ok(
                formula_value_probe_from_cell_value(array.at(row, col).clone()),
            ),
            LookupTable::Array(array) => Ok(FormulaValueProbe::Array(
                array
                    .select_rows(&(row..row + rows).collect::<Vec<_>>())
                    .select_cols(&(col..col + cols).collect::<Vec<_>>()),
            )),
        }
    }

    /// A numeric argument after a comma, or `None` when the call ends or the argument is empty.
    fn parse_optional_number_argument(&mut self) -> Result<OptionalArgument, FormulaEvalError> {
        self.skip_whitespace();
        if self.peek_char() == Some(')') {
            return Ok(OptionalArgument::Absent);
        }
        if !self.consume_char(',') {
            return Err(FormulaEvalError::Unsupported);
        }
        self.skip_whitespace();
        if matches!(self.peek_char(), Some(',' | ')')) {
            return Ok(OptionalArgument::Empty);
        }
        Ok(OptionalArgument::Number(self.parse_comparison()?))
    }

    pub(super) fn expect_char(&mut self, expected: char) -> Result<(), FormulaEvalError> {
        self.skip_whitespace();
        if self.consume_char(expected) {
            Ok(())
        } else {
            Err(FormulaEvalError::Unsupported)
        }
    }

    /// `INDEX` over a range, whose `(` is consumed, as the reference it returns, or `None` when
    /// its first argument is an array.
    pub(super) fn parse_index_reference_function(
        &mut self,
    ) -> Result<Option<FormulaReference>, FormulaEvalError> {
        let start = self.index;
        let Some(reference) = self.parse_reference_set_before_boundary(&[',', ')'])? else {
            self.index = start;
            return Ok(None);
        };
        let (row, col, area) = self.parse_index_positions()?;
        let (sheet_id, rect) = reference
            .areas()
            .get(area)
            .copied()
            .ok_or(FormulaEvalError::Ref)?;
        if col.is_none() && row >= 0 && rect.height() > 1 && rect.width() > 1 {
            return Err(FormulaEvalError::Ref);
        }
        let (row, col) = index_position(row, col, rect.height() as usize, rect.width() as usize)?;
        let (row_first, row_last) = row.map_or((rect.row_first, rect.row_last), |row| {
            (rect.row_first + row as u32, rect.row_first + row as u32)
        });
        let (col_first, col_last) = col.map_or((rect.col_first, rect.col_last), |col| {
            (rect.col_first + col as u32, rect.col_first + col as u32)
        });
        Ok(Some(FormulaReference::single(
            sheet_id,
            Rect {
                row_first,
                row_last,
                col_first,
                col_last,
            },
        )))
    }

    /// `INDEX` over an array.
    fn parse_index_array_function(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        let table = self.parse_table_argument(true)?;
        let (row, col, area) = self.parse_index_positions()?;
        if area > 0 {
            return Err(FormulaEvalError::Ref);
        }
        let (row, col) = index_position(row, col, table.rows(), table.cols())?;
        self.table_part(
            &table,
            row.unwrap_or(0),
            col.unwrap_or(0),
            row.map_or(table.rows(), |_| 1),
            col.map_or(table.cols(), |_| 1),
        )
    }

    /// The row, column, and area arguments of `INDEX`. A column that is not given at all is
    /// `None`; an empty argument is 0, the whole row or column.
    fn parse_index_positions(&mut self) -> Result<(i64, Option<i64>, usize), FormulaEvalError> {
        let mut positions = [None; 3];
        for position in &mut positions {
            *position = match self.parse_optional_number_argument()? {
                OptionalArgument::Absent => break,
                OptionalArgument::Empty => Some(0),
                OptionalArgument::Number(number) => Some(formula_integer_argument(number)?),
            };
        }
        self.expect_char(')')?;
        let [row, col, area] = positions;
        let area = area.unwrap_or(1);
        if area < 1 {
            return Err(FormulaEvalError::Value);
        }
        Ok((row.unwrap_or(0), col, area as usize - 1))
    }

    /// A function that returns a reference, whose `(` is consumed, as the value it refers to.
    pub(super) fn parse_reference_function_value(
        &mut self,
        name: &str,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let start = self.index;
        match self.parse_reference_function(name)? {
            Some(reference) => self.reference_value(&reference),
            None if name.eq_ignore_ascii_case("INDEX") => {
                self.index = start;
                self.parse_index_array_function()
            }
            None if name.eq_ignore_ascii_case("TRIMRANGE") => {
                self.index = start;
                let mut arguments = self.parse_call_arguments(|_| true)?.into_iter();
                let array = arguments.next().ok_or(FormulaEvalError::Value)?;
                // Which edges to trim, 0 to 3, matters to references alone.
                for edge in arguments {
                    let edge = match edge {
                        FormulaValueProbe::Omitted => continue,
                        edge => formula_integer_argument(self.typed_number(edge)?)?,
                    };
                    if !(0..=3).contains(&edge) {
                        return Err(FormulaEvalError::Value);
                    }
                }
                Ok(array)
            }
            None => Err(FormulaEvalError::Value),
        }
    }

    /// `ROW` and `COLUMN`: the formula's own position, or that of a reference, as an array when
    /// ranges are arrays.
    pub(super) fn parse_position_function(
        &mut self,
        column: bool,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        self.skip_whitespace();
        if self.consume_char(')') {
            let (row, col) = self.current_position.ok_or(FormulaEvalError::Value)?;
            return Ok(FormulaValueProbe::Number(f64::from(if column {
                col
            } else {
                row
            })));
        }
        let (_, rect) = self.parse_reference_argument()?;
        self.expect_char(')')?;
        let (first, last) = if column {
            (rect.col_first, rect.col_last)
        } else {
            (rect.row_first, rect.row_last)
        };
        if first == last || !self.evaluator.range_operands_are_arrays {
            return Ok(FormulaValueProbe::Number(f64::from(first)));
        }
        let values = (first..=last)
            .map(|position| CellValue::Number(f64::from(position)))
            .collect::<Vec<_>>();
        let (rows, cols) = if column {
            (1, values.len())
        } else {
            (values.len(), 1)
        };
        Ok(FormulaValueProbe::Array(FormulaArrayResult {
            rows,
            cols,
            values,
        }))
    }

    /// `ROWS` and `COLUMNS` of a range or array.
    pub(super) fn parse_size_function(
        &mut self,
        columns: bool,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let table = self.parse_table_argument(true)?;
        self.expect_char(')')?;
        let size = if columns { table.cols() } else { table.rows() };
        Ok(FormulaValueProbe::Number(size as f64))
    }

    pub(super) fn parse_match_function(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        let lookup_value = self.parse_value_probe_argument()?;
        self.expect_char(',')?;
        let table = self.parse_table_argument(false)?;
        let mode = match self.parse_optional_number_argument()? {
            OptionalArgument::Absent => FormulaLookupMode::ApproxAscending,
            OptionalArgument::Empty => FormulaLookupMode::Exact,
            OptionalArgument::Number(0.0) => FormulaLookupMode::Exact,
            OptionalArgument::Number(mode) if mode < 0.0 => FormulaLookupMode::ApproxDescending,
            OptionalArgument::Number(_) => FormulaLookupMode::ApproxAscending,
        };
        self.expect_char(')')?;
        let orientation = table.orientation().ok_or(FormulaEvalError::NA)?;
        let vector = self.lookup_vector(&table, orientation)?;
        let position = vector.position(&lookup_value, mode, self.evaluator.context)?;
        Ok(FormulaValueProbe::Number(position as f64 + 1.0))
    }

    /// The optional match and search modes that end `XLOOKUP` and `XMATCH`.
    fn parse_extended_lookup_modes(
        &mut self,
    ) -> Result<(FormulaXLookupMatchMode, FormulaXLookupSearchMode), FormulaEvalError> {
        let mode = match self.parse_optional_number_argument()? {
            OptionalArgument::Number(mode) => formula_xlookup_match_mode_argument(mode)?,
            _ => FormulaXLookupMatchMode::Exact,
        };
        let search_mode = match self.parse_optional_number_argument()? {
            OptionalArgument::Number(mode) => formula_xlookup_search_mode_argument(mode)?,
            _ => FormulaXLookupSearchMode::Forward,
        };
        self.expect_char(')')?;
        Ok((mode, search_mode))
    }

    pub(super) fn parse_xmatch_function(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        let lookup_value = self.parse_value_probe_argument()?;
        self.expect_char(',')?;
        let table = self.parse_table_argument(true)?;
        let (mode, search_mode) = self.parse_extended_lookup_modes()?;
        let orientation = table.orientation().ok_or(FormulaEvalError::Value)?;
        let vector = self.lookup_vector(&table, orientation)?;
        let position =
            vector.extended_position(&lookup_value, mode, search_mode, self.evaluator.context)?;
        Ok(FormulaValueProbe::Number(position as f64 + 1.0))
    }

    pub(super) fn parse_lookup_function(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        let lookup_value = self.parse_value_probe_argument()?;
        self.expect_char(',')?;
        let table = self.parse_table_argument(true)?;
        self.skip_whitespace();
        let results = if self.consume_char(',') {
            Some(self.parse_table_argument(true)?)
        } else {
            None
        };
        self.expect_char(')')?;
        // A table is searched along its longer side, and its last row or column has the results.
        let orientation = if table.cols() > table.rows() {
            FormulaLookupOrientation::FirstRow
        } else {
            FormulaLookupOrientation::FirstColumn
        };
        if results.is_some() && table.orientation().is_none() {
            return Err(FormulaEvalError::Value);
        }
        let vector = self.lookup_vector(&table, orientation)?;
        let position = vector.position(
            &lookup_value,
            FormulaLookupMode::ApproxAscending,
            self.evaluator.context,
        )?;
        let (row, col) = match &results {
            Some(results) => match results.orientation() {
                Some(FormulaLookupOrientation::FirstColumn) => (position, 0),
                Some(FormulaLookupOrientation::FirstRow) => (0, position),
                None => return Err(FormulaEvalError::NA),
            },
            None => match orientation {
                FormulaLookupOrientation::FirstColumn => (position, table.cols() - 1),
                FormulaLookupOrientation::FirstRow => (table.rows() - 1, position),
            },
        };
        self.table_part(results.as_ref().unwrap_or(&table), row, col, 1, 1)
    }

    pub(super) fn parse_table_lookup_function(
        &mut self,
        horizontal: bool,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        // Arrays look up their first value only, except in array formulas.
        let lookup_value = formula_first_element(self.parse_value_probe_argument()?);
        self.expect_char(',')?;
        let table = self.parse_table_argument(false)?;
        self.expect_char(',')?;
        let result_index = self.parse_value_probe_argument()?;
        self.skip_whitespace();
        let mode = if self.consume_char(',') {
            self.skip_whitespace();
            if self.peek_char() == Some(')') {
                FormulaValueProbe::Omitted
            } else {
                self.parse_value_probe_argument()?
            }
        } else {
            FormulaValueProbe::Bool(true)
        };
        self.expect_char(')')?;
        if let FormulaValueProbe::Error(error) = lookup_value {
            return Err(error);
        }
        let mode = match mode {
            // Text is no logical here, not even `"FALSE"`.
            FormulaValueProbe::Text(_) => return Err(FormulaEvalError::Value),
            FormulaValueProbe::Omitted => FormulaLookupMode::Exact,
            mode if formula_number_from_value_probe(mode.clone())? == 0.0 => {
                FormulaLookupMode::Exact
            }
            _ => FormulaLookupMode::ApproxAscending,
        };
        // An index that is an error or no number points at nothing.
        let result_index = match formula_first_element(result_index) {
            FormulaValueProbe::Text(text) => {
                numeric_text(&text, self.evaluator.context).ok_or(FormulaEvalError::Ref)
            }
            index => formula_number_from_value_probe(index).map_err(|_| FormulaEvalError::Ref),
        }
        .and_then(formula_integer_argument)?;
        let (orientation, results) = if horizontal {
            (FormulaLookupOrientation::FirstRow, table.rows())
        } else {
            (FormulaLookupOrientation::FirstColumn, table.cols())
        };
        if result_index > results as i64 {
            return Err(FormulaEvalError::Ref);
        }
        let vector = self.lookup_vector(&table, orientation)?;
        // A value that is not there is `#N/A` whatever the index is.
        let position = vector.position(&lookup_value, mode, self.evaluator.context)?;
        if result_index < 1 {
            return Err(FormulaEvalError::Value);
        }
        let result = result_index as usize - 1;
        let (row, col) = if horizontal {
            (result, position)
        } else {
            (position, result)
        };
        self.table_part(&table, row, col, 1, 1)
    }

    pub(super) fn parse_xlookup_function(&mut self) -> Result<FormulaValueProbe, FormulaEvalError> {
        let lookup_value = self.parse_value_probe_argument()?;
        self.expect_char(',')?;
        let table = self.parse_table_argument(true)?;
        self.expect_char(',')?;
        let results = self.parse_table_argument(true)?;
        self.skip_whitespace();
        let mut if_not_found = None;
        if self.consume_char(',') {
            self.skip_whitespace();
            if !matches!(self.peek_char(), Some(',' | ')')) {
                if_not_found = Some(self.parse_value_probe_argument()?);
            }
        }
        let (mode, search_mode) = self.parse_extended_lookup_modes()?;
        let orientation = table.orientation().ok_or(FormulaEvalError::Value)?;
        // A single cell can head either a row or a column of results.
        let by_column = orientation == FormulaLookupOrientation::FirstRow
            || (table.rows() == 1 && results.rows() != 1);
        let (count, result_count) = if by_column {
            (table.cols(), results.cols())
        } else {
            (table.rows(), results.rows())
        };
        if count != result_count {
            return Err(FormulaEvalError::Value);
        }
        let vector = self.lookup_vector(&table, orientation)?;
        let position = match vector.extended_position(
            &lookup_value,
            mode,
            search_mode,
            self.evaluator.context,
        ) {
            Ok(position) => position,
            Err(FormulaEvalError::NA) => return if_not_found.ok_or(FormulaEvalError::NA),
            Err(error) => return Err(error),
        };
        if by_column {
            self.table_part(&results, 0, position, results.rows(), 1)
        } else {
            self.table_part(&results, position, 0, 1, results.cols())
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq)]
enum OptionalArgument {
    Absent,
    Empty,
    Number(f64),
}

/// The zero-based row and column `INDEX` selects, `None` for all of them. One index into a
/// single row counts its columns.
fn index_position(
    row: i64,
    col: Option<i64>,
    rows: usize,
    cols: usize,
) -> Result<(Option<usize>, Option<usize>), FormulaEvalError> {
    let (row, col) = match col {
        None if rows == 1 => (1, row),
        None if cols == 1 => (row, 1),
        col => (row, col.unwrap_or(0)),
    };
    if row < 0 || col < 0 {
        return Err(FormulaEvalError::Value);
    }
    let position = |index: i64, size: usize| match index {
        0 => Ok(None),
        index if index > size as i64 => Err(FormulaEvalError::Ref),
        index => Ok(Some(index as usize - 1)),
    };
    Ok((position(row, rows)?, position(col, cols)?))
}
