//! The formula evaluator: cell evaluation, memoization, dependency ordering, and range reads.

use super::*;
use crate::RuntimeWorkbook;
use crate::pivots::PivotReport;
use excel_model::PivotSource;

/// Whether `&` appears outside string literals, quoted sheet names, and bracketed references.
fn formula_has_top_level_concatenation(formula: &str) -> bool {
    let bytes = formula.as_bytes();
    let mut index = 0usize;
    let mut bracket_depth = 0usize;
    while index < bytes.len() {
        match bytes[index] {
            quote @ (b'"' | b'\'') if bracket_depth == 0 => {
                index += 1;
                while index < bytes.len() {
                    if bytes[index] == quote {
                        if bytes.get(index + 1) == Some(&quote) {
                            index += 1;
                        } else {
                            break;
                        }
                    }
                    index += 1;
                }
            }
            b'[' => bracket_depth += 1,
            b']' => bracket_depth = bracket_depth.saturating_sub(1),
            b'&' if bracket_depth == 0 => return true,
            _ => {}
        }
        index += 1;
    }
    false
}

/// Whether a formula is only a reference, such as `=A1:A3` or `=Name`.
fn formula_is_bare_reference(
    evaluator: &mut FormulaEvaluator<'_>,
    sheet_id: SheetId,
    formula_text: &str,
    current_position: Option<(u32, u32)>,
) -> bool {
    let parser = FormulaParser::new(formula_text, evaluator, sheet_id, current_position);
    matches!(
        parser.try_parse_reference_set(),
        Ok(Some((_, next_index))) if parser.input[next_index..].trim().is_empty()
    )
}

/// The single cell an implicit intersection selects from `rect` at `position`: the one in the
/// same row and column where the rectangle has several of each.
pub(super) fn implicit_intersection_cell(
    rect: Rect,
    position: Option<(u32, u32)>,
) -> Option<(u32, u32)> {
    if rect.row_first == rect.row_last && rect.col_first == rect.col_last {
        return Some((rect.row_first, rect.col_first));
    }
    let (row, col) = position?;
    if rect.contains(row, col) {
        return Some((row, col));
    }
    if rect.col_first == rect.col_last && (rect.row_first..=rect.row_last).contains(&row) {
        return Some((row, rect.col_first));
    }
    if rect.row_first == rect.row_last && (rect.col_first..=rect.col_last).contains(&col) {
        return Some((rect.row_first, col));
    }
    None
}

pub(crate) struct FormulaEvaluator<'a> {
    pub(super) state: &'a WorkbookState,
    pub(super) context: &'a CalcContext,
    pub(super) walk: CalculationWalk,
    pub(super) resolving_names: BTreeSet<DefinedNameId>,
    /// Whether a range operand is an array of its cells. An ordinary formula instead reads the one
    /// cell of the range in its own row or column, except in arguments that take arrays.
    pub(super) range_operands_are_arrays: bool,
    /// Whether formula cells have the values of the last calculation. Rules of a worksheet look
    /// at what its cells show.
    reads_stored_values: bool,
    /// The workbook with the pivot tables that `GETPIVOTDATA` reads.
    pivots: Option<&'a RuntimeWorkbook>,
}

impl<'a> FormulaEvaluator<'a> {
    pub(crate) fn new(state: &'a WorkbookState, context: &'a CalcContext) -> Self {
        Self {
            state,
            context,
            walk: CalculationWalk::default(),
            resolving_names: BTreeSet::new(),
            range_operands_are_arrays: true,
            reads_stored_values: false,
            pivots: None,
        }
    }

    pub(crate) fn with_pivots(mut self, workbook: &'a RuntimeWorkbook) -> Self {
        self.pivots = Some(workbook);
        self
    }

    /// The pivot table that a cell belongs to. An error where the workbook cannot tell.
    pub(super) fn pivot_report(
        &self,
        cell: (SheetId, u32, u32),
    ) -> Result<Option<PivotReport>, FormulaEvalError> {
        let workbook = self.pivots.ok_or(FormulaEvalError::Unsupported)?;
        self.context.pivot_report(cell, || {
            let (sheet_id, row, column) = cell;
            let unsupported = |_| FormulaEvalError::Unsupported;
            let table = workbook.pivot_table_over(sheet_id, row, column);
            let Some(table) = table.map_err(unsupported)? else {
                // One that was not translated from another format is missing, but only here.
                let is_complete = workbook.left_out().is_empty();
                return is_complete
                    .then_some(None)
                    .ok_or(FormulaEvalError::Unsupported);
            };
            let report = workbook.pivot_report(table).map_err(unsupported)?;
            let report = report.ok_or(FormulaEvalError::Unsupported)?;
            let has_hierarchies = report.cache.source == PivotSource::External
                && report
                    .cache
                    .fields
                    .iter()
                    .any(|field| field.name.starts_with('['));
            if has_hierarchies {
                return Err(FormulaEvalError::Unsupported);
            }
            Ok(Some(report))
        })
    }

    /// An evaluator for validations and conditional formats, which depend on what the cells show.
    pub(crate) fn of_rules(state: &'a WorkbookState, context: &'a CalcContext) -> Self {
        Self {
            reads_stored_values: true,
            ..Self::new(state, context)
        }
    }

    pub(crate) fn evaluate_formula_cell(
        &mut self,
        sheet_id: SheetId,
        row: u32,
        col: u32,
    ) -> Option<CellValue> {
        match self.evaluate_formula_cell_result(sheet_id, row, col) {
            Ok(value) => Some(value),
            Err(error) => error.into_cell_value(),
        }
    }

    pub(crate) fn evaluate_formula_cell_result(
        &mut self,
        sheet_id: SheetId,
        row: u32,
        col: u32,
    ) -> Result<CellValue, FormulaEvalError> {
        let key = (sheet_id, row, col);
        self.calculate_in_order(key, |evaluator| evaluator.calculate_cell(key))
    }

    /// The formula text of a cell in A1 form, or `None` for a value cell.
    pub(super) fn cell_formula_a1_text(&self, key: (SheetId, u32, u32)) -> Option<String> {
        let (sheet_id, row, col) = key;
        let formula = self
            .state
            .formula_sheet_data(sheet_id)?
            .cells
            .get(&(row, col))?
            .formula
            .as_ref()?;
        Some(self.formula_a1_text(formula, key))
    }

    /// A formula's text with R1C1 and structured references written as A1 references.
    fn formula_a1_text(&self, formula: &FormulaSource, key: (SheetId, u32, u32)) -> String {
        let (sheet_id, row, col) = key;
        if formula.is_r1c1 {
            let text = convert_formula_r1c1_to_a1(&formula.text, row, col);
            return self
                .with_a1_table_references(&text, sheet_id, Some((row, col)))
                .into_owned();
        }
        self.with_a1_table_references(&formula.text, sheet_id, Some((row, col)))
            .into_owned()
    }

    /// Text with its structured references written as A1 references.
    pub(super) fn with_a1_table_references<'t>(
        &self,
        text: &'t str,
        sheet_id: SheetId,
        position: Option<(u32, u32)>,
    ) -> std::borrow::Cow<'t, str> {
        resolve_structured_references(text, self.context.tables(self.state), sheet_id, position)
    }

    /// Formula cells without a result that a formula references lexically, through A1, 3D, and
    /// defined-name references.
    /// Function-call names and string literals are skipped; references computed at run time
    /// (`INDIRECT`, `OFFSET`) are resolved by ordinary evaluation instead.
    pub(super) fn unsettled_formula_precedents(
        &mut self,
        key: (SheetId, u32, u32),
    ) -> Vec<(SheetId, u32, u32)> {
        let Some(formula_text) = self.cell_formula_a1_text(key) else {
            return Vec::new();
        };
        let (sheet_id, row, col) = key;
        let mut areas = Vec::new();
        {
            let mut parser = FormulaParser::new(&formula_text, self, sheet_id, Some((row, col)));
            let mut previous = None::<char>;
            while let Some(ch) = parser.input[parser.index..].chars().next() {
                if ch == '"' {
                    parser.index += 1;
                    while let Some(inner) = parser.input[parser.index..].chars().next() {
                        parser.index += inner.len_utf8();
                        if inner == '"' {
                            if parser.input[parser.index..].starts_with('"') {
                                parser.index += 1;
                            } else {
                                break;
                            }
                        }
                    }
                    previous = Some('"');
                    continue;
                }
                let at_boundary = previous.is_none_or(|previous| {
                    !previous.is_alphanumeric() && !matches!(previous, '_' | '.' | '$')
                });
                if at_boundary
                    && let Ok(Some((reference, next_index))) = parser.try_parse_reference_set()
                    && next_index > parser.index
                    && !parser.input[next_index..].trim_start().starts_with('(')
                {
                    areas.extend(reference.areas);
                    previous = parser.input[..next_index].chars().next_back();
                    parser.index = next_index;
                    continue;
                }
                previous = Some(ch);
                parser.index += ch.len_utf8();
            }
        }
        let mut precedents = Vec::new();
        for (area_sheet_id, rect) in areas {
            precedents.extend(
                self.context
                    .unsettled_formula_cells(self.state, area_sheet_id, rect)
                    .into_iter()
                    .map(|(cell_row, cell_col)| (area_sheet_id, cell_row, cell_col)),
            );
        }
        precedents
    }

    pub(crate) fn evaluate_dynamic_array_formula_cell_result(
        &mut self,
        sheet_id: SheetId,
        row: u32,
        col: u32,
    ) -> Result<FormulaArrayResult, FormulaEvalError> {
        self.calculate_in_order((sheet_id, row, col), |evaluator| {
            evaluator.calculate_array_formula(sheet_id, row, col)
        })
    }

    fn calculate_array_formula(
        &mut self,
        sheet_id: SheetId,
        row: u32,
        col: u32,
    ) -> Result<FormulaArrayResult, FormulaEvalError> {
        if let Some(Err(FormulaEvalError::Circular)) =
            self.context.cell_result((sheet_id, row, col))
        {
            return Err(FormulaEvalError::Circular);
        }
        let formula = self
            .state
            .formula_sheet_data(sheet_id)
            .and_then(|worksheet| worksheet.cells.get(&(row, col)))
            .and_then(|cell| cell.formula.as_ref())
            .ok_or(FormulaEvalError::Unsupported)?;
        self.walk.enter((sheet_id, row, col));
        self.context.begin_formula();
        let formula_text = self.formula_a1_text(formula, (sheet_id, row, col));
        let formula_text =
            self.resolve_implicit_intersections(sheet_id, &formula_text, Some((row, col)));
        let arrays = std::mem::replace(&mut self.range_operands_are_arrays, true);
        let typed = FormulaParser::new(&formula_text, self, sheet_id, Some((row, col)))
            .parse_typed_formula();
        let result = match typed {
            Ok(FormulaValueProbe::Array(mut array)) => {
                // A formula that reads a blank cell shows 0.
                for value in &mut array.values {
                    match value {
                        CellValue::Blank => *value = CellValue::Number(0.0),
                        // Excel has no negative zero.
                        CellValue::Number(number) => *number += 0.0,
                        _ => {}
                    }
                }
                Ok(array)
            }
            Ok(FormulaValueProbe::Error(error)) => Err(error),
            Err(error) if error != FormulaEvalError::Unsupported => Err(error),
            _ => self
                .evaluate_formula_text(sheet_id, &formula_text, Some((row, col)))
                .map(FormulaArrayResult::single),
        };
        self.range_operands_are_arrays = arrays;
        let is_done = !self.walk.is_set_aside();
        self.context
            .end_formula(is_done.then_some((sheet_id, row, col)));
        if self.walk.leave() {
            return Err(FormulaEvalError::Circular);
        }
        result
    }

    /// Whether a cell anchors a dynamic array formula or a `Ctrl+Shift+Enter` array formula.
    fn is_array_formula_cell(&self, key: (SheetId, u32, u32)) -> bool {
        self.state
            .formula_sheet_data(key.0)
            .is_some_and(|worksheet| {
                worksheet.dynamic_array_formulas.contains(&(key.1, key.2))
                    || worksheet
                        .formula_groups
                        .get(&(key.1, key.2))
                        .is_some_and(|group| group.kind == FormulaGroupKind::LegacyArray)
            })
    }

    /// The value a formula reads from a cell.
    pub(super) fn evaluate_cell(
        &mut self,
        sheet_id: SheetId,
        row: u32,
        col: u32,
    ) -> Result<CellValue, FormulaEvalError> {
        self.cell_result((sheet_id, row, col), true)
    }

    /// The result of a cell whose turn it is in the order of calculation.
    pub(super) fn calculate_cell(
        &mut self,
        key: (SheetId, u32, u32),
    ) -> Result<CellValue, FormulaEvalError> {
        self.cell_result(key, false)
    }

    fn cell_result(
        &mut self,
        (sheet_id, row, col): (SheetId, u32, u32),
        reads: bool,
    ) -> Result<CellValue, FormulaEvalError> {
        if reads {
            self.context
                .note_area(sheet_id, Rect::single_cell(row, col));
        }
        let Some(worksheet) = self.state.formula_sheet_data(sheet_id) else {
            return Ok(CellValue::Error(CellError::Ref));
        };
        let Some(cell) = worksheet.cells.get(&(row, col)) else {
            return Ok(CellValue::Blank);
        };
        let Some(formula) = cell.formula.as_ref() else {
            return Ok(cell.value.clone());
        };
        if self.reads_stored_values && !matches!(cell.value, CellValue::Blank) {
            return Ok(cell.value.clone());
        }
        // Each formula cell is evaluated once per calculation cycle, so every dependent observes
        // the same result (including volatile draws) and shared precedents are not re-evaluated.
        let key = (sheet_id, row, col);
        if let Some(result) = self.context.cell_result(key) {
            return result;
        }
        if let Some(result) = self.context.kept_result(key, &cell.value) {
            return result;
        }
        // The value that a cube or a feed returned stays until its provider answers
        // again. Only a formula that has no value yet is given a fallback.
        if !matches!(cell.value, CellValue::Blank)
            && formula_calls_any(&formula.text, &PROVIDER_FUNCTION_NAMES)
        {
            return Err(FormulaEvalError::Unsupported);
        }
        if reads {
            if self.walk.is_idle() {
                return self.calculate_in_order(key, |evaluator| evaluator.calculate_cell(key));
            }
            let iterative = self.context.iterative();
            match self.walk.read(key, iterative) {
                UnsettledCell::Calculate => {}
                UnsettledCell::Circular if iterative => {
                    return Ok(cell.value.clone());
                }
                UnsettledCell::Circular | UnsettledCell::Wait => {
                    return Err(FormulaEvalError::Circular);
                }
            }
        }
        self.walk.enter(key);
        self.context.begin_formula();
        let formula_text = self.formula_a1_text(formula, (sheet_id, row, col));
        let ordinary = !self.is_array_formula_cell((sheet_id, row, col));
        let arrays = std::mem::replace(&mut self.range_operands_are_arrays, !ordinary);
        let mut result = self.evaluate_formula_text(sheet_id, &formula_text, Some((row, col)));
        self.range_operands_are_arrays = arrays;
        if let Ok(CellValue::Number(number)) = &mut result {
            // Excel has no negative zero.
            *number += 0.0;
        }
        let circular = self.walk.leave();
        if circular {
            result = Err(FormulaEvalError::Circular);
        }
        let is_done = circular || !self.walk.is_set_aside();
        // What an array formula reads is noted when all of its values are calculated.
        self.context
            .end_formula((is_done && ordinary).then_some(key));
        if is_done {
            self.context.remember_cell_result(key, &result);
        }
        result
    }

    /// Replaces every implicit-intersection operand `@reference` with the single cell the
    /// reference intersects at `current_position`: the cell itself, the cell in the current row of
    /// a one-column reference, or the cell in the current column of a one-row reference. A
    /// reference with no such cell becomes `#VALUE!`, and `@` before any other operand is
    /// dropped because scalar evaluation already yields a single value.
    pub(super) fn resolve_implicit_intersections(
        &mut self,
        sheet_id: SheetId,
        formula_text: &str,
        current_position: Option<(u32, u32)>,
    ) -> String {
        if !formula_text.contains('@') {
            return formula_text.to_string();
        }
        let bytes = formula_text.as_bytes();
        let mut output = String::with_capacity(formula_text.len());
        let mut index = 0usize;
        while index < bytes.len() {
            match bytes[index] {
                quote @ (b'"' | b'\'') => {
                    let start = index;
                    index += 1;
                    while index < bytes.len() {
                        if bytes[index] == quote {
                            if bytes.get(index + 1) == Some(&quote) {
                                index += 2;
                                continue;
                            }
                            index += 1;
                            break;
                        }
                        index += 1;
                    }
                    output.push_str(&formula_text[start..index]);
                }
                b'[' => {
                    let start = index;
                    let mut depth = 0usize;
                    while index < bytes.len() {
                        match bytes[index] {
                            b'[' => depth += 1,
                            b']' => {
                                depth -= 1;
                                if depth == 0 {
                                    index += 1;
                                    break;
                                }
                            }
                            _ => {}
                        }
                        index += 1;
                    }
                    output.push_str(&formula_text[start..index]);
                }
                b'@' => {
                    let operand_start = index + 1;
                    let parsed = {
                        let mut parser =
                            FormulaParser::new(formula_text, self, sheet_id, current_position);
                        parser.index = operand_start;
                        parser.try_parse_reference_set()
                    };
                    match parsed {
                        Ok(Some((reference, next_index))) if next_index > operand_start => {
                            let token = &formula_text[operand_start..next_index];
                            let qualifier = token.rfind('!').map_or("", |bang| &token[..=bang]);
                            let intersection =
                                reference.single_area().ok().and_then(|(_, rect)| {
                                    implicit_intersection_cell(rect, current_position)
                                });
                            match intersection {
                                Some((row, col)) => {
                                    output.push_str(qualifier);
                                    output.push_str(&format_cell_address(row, col, false, false));
                                }
                                None => output.push_str("#VALUE!"),
                            }
                            index = next_index;
                        }
                        _ => index = operand_start,
                    }
                }
                _ => {
                    let ch = formula_text[index..]
                        .chars()
                        .next()
                        .expect("index is a char boundary");
                    output.push(ch);
                    index += ch.len_utf8();
                }
            }
        }
        output
    }

    pub(crate) fn evaluate_formula_text(
        &mut self,
        sheet_id: SheetId,
        formula_text: &str,
        current_position: Option<(u32, u32)>,
    ) -> Result<CellValue, FormulaEvalError> {
        let formula_text = self.with_a1_table_references(formula_text, sheet_id, current_position);
        let resolved =
            self.resolve_implicit_intersections(sheet_id, &formula_text, current_position);
        let formula_text = resolved.as_str();
        // The typed grammar models Excel's operators over typed values; what it does not model
        // falls through to the numeric and value-probe grammars below.
        let typed_result = FormulaParser::new(formula_text, self, sheet_id, current_position)
            .parse_typed_formula();
        match typed_result {
            // A formula that reads a blank cell shows 0.
            Ok(FormulaValueProbe::Blank) => return Ok(CellValue::Number(0.0)),
            Ok(FormulaValueProbe::Error(error)) => return Err(error),
            // A computed array shows its top-left element where one value is wanted; a bare
            // range is left to the older grammars.
            Ok(FormulaValueProbe::Array(array))
                if !formula_is_bare_reference(self, sheet_id, formula_text, current_position) =>
            {
                return match array.values.into_iter().next() {
                    None | Some(CellValue::Blank) => Ok(CellValue::Number(0.0)),
                    Some(CellValue::Error(error)) => Err(formula_eval_error_from_cell_error(error)),
                    Some(value) => Ok(value),
                };
            }
            Ok(value) => {
                if let Some(value) = formula_cell_value_from_probe(value) {
                    return Ok(value);
                }
            }
            Err(FormulaEvalError::Unsupported) => {}
            Err(error) => return Err(error),
        }
        let evaluate_typed = |evaluator: &mut Self| {
            let probe = FormulaParser::new(formula_text, evaluator, sheet_id, current_position)
                .parse_value_probe_formula()?;
            match probe {
                FormulaValueProbe::Error(error) => Err(error),
                probe => formula_cell_value_from_probe(probe).ok_or(FormulaEvalError::Unsupported),
            }
        };
        // A top-level `&` makes the result text, which the numeric parser cannot produce. The scan
        // does not track parentheses, so a numeric formula with a nested `&`, such as
        // `SUM("x"&1)`, falls back to the numeric parser.
        let concatenates = formula_has_top_level_concatenation(formula_text);
        if concatenates {
            match evaluate_typed(self) {
                Err(FormulaEvalError::Unsupported) => {}
                result => return result,
            }
        }
        let numeric_result = FormulaParser::new(formula_text, self, sheet_id, current_position)
            .parse_formula()
            .map(CellValue::Number);
        if concatenates || !matches!(numeric_result, Err(FormulaEvalError::Unsupported)) {
            return numeric_result;
        }
        evaluate_typed(self)
    }

    /// The areas that references with commas between them give, as the name of a print area has
    /// them. What is no reference is `Unsupported`.
    pub(crate) fn evaluate_reference_text(
        &mut self,
        sheet_id: SheetId,
        formula: &str,
    ) -> Result<Vec<(SheetId, Rect)>, FormulaEvalError> {
        let mut parser = FormulaParser::new(formula, self, sheet_id, None);
        let mut areas = Vec::new();
        loop {
            let reference = parser
                .try_parse_reference_operand(true)?
                .ok_or(FormulaEvalError::Unsupported)?;
            areas.extend_from_slice(reference.areas());
            parser.skip_whitespace();
            if parser.peek_char().is_none() {
                return Ok(areas);
            }
            if !parser.consume_char(',') {
                return Err(FormulaEvalError::Unsupported);
            }
        }
    }

    pub(super) fn evaluate_formula_value_probe_text(
        &mut self,
        sheet_id: SheetId,
        formula_text: &str,
        current_position: Option<(u32, u32)>,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        match FormulaParser::new(formula_text, self, sheet_id, current_position)
            .parse_typed_formula()
        {
            Err(FormulaEvalError::Unsupported) => {
                FormulaParser::new(formula_text, self, sheet_id, current_position)
                    .parse_value_probe_formula()
            }
            result => result,
        }
    }

    pub(super) fn numeric_cell_value(
        &mut self,
        sheet_id: SheetId,
        row: u32,
        col: u32,
    ) -> Result<f64, FormulaEvalError> {
        match self.evaluate_cell(sheet_id, row, col) {
            Ok(CellValue::Blank) => Ok(0.0),
            Ok(CellValue::Number(number)) => Ok(number),
            Ok(CellValue::Bool(value)) => Ok(if value { 1.0 } else { 0.0 }),
            Ok(CellValue::Text(_) | CellValue::IsoDateTime(_) | CellValue::RichText(_)) => {
                Err(FormulaEvalError::Value)
            }
            Ok(CellValue::Error(error)) => Err(formula_eval_error_from_cell_error(error)),
            Err(FormulaEvalError::Unsupported) => self
                .state
                .formula_sheet_data(sheet_id)
                .and_then(|worksheet| worksheet.cells.get(&(row, col)))
                .map(|cell| match &cell.value {
                    CellValue::Blank => Ok(0.0),
                    CellValue::Number(number) => Ok(*number),
                    CellValue::Bool(value) => Ok(if *value { 1.0 } else { 0.0 }),
                    CellValue::Text(_) | CellValue::IsoDateTime(_) | CellValue::RichText(_) => {
                        Err(FormulaEvalError::Value)
                    }
                    CellValue::Error(error) => {
                        Err(formula_eval_error_from_cell_error(error.clone()))
                    }
                })
                .unwrap_or(Ok(0.0)),
            Err(error) => Err(error),
        }
    }

    pub(super) fn numeric_values_in_rect(
        &mut self,
        sheet_id: SheetId,
        rect: Rect,
    ) -> Result<Vec<f64>, FormulaEvalError> {
        let Some(worksheet) = self.state.formula_sheet_data(sheet_id) else {
            return Err(FormulaEvalError::Ref);
        };
        self.context.note_area(sheet_id, rect);
        let stored = worksheet.cells.within(rect);
        let keys = stored.map(|(key, _)| *key).collect::<Vec<_>>();
        let mut values = Vec::new();
        for (row, col) in keys {
            match self.evaluate_cell(sheet_id, row, col) {
                Ok(CellValue::Number(number)) => values.push(number),
                Ok(CellValue::Error(error)) => {
                    return Err(formula_eval_error_from_cell_error(error));
                }
                Ok(
                    CellValue::Blank
                    | CellValue::Bool(_)
                    | CellValue::Text(_)
                    | CellValue::IsoDateTime(_)
                    | CellValue::RichText(_),
                ) => {}
                Err(FormulaEvalError::Unsupported) => {
                    if let Some(cell) = self
                        .state
                        .formula_sheet_data(sheet_id)
                        .and_then(|worksheet| worksheet.cells.get(&(row, col)))
                    {
                        match &cell.value {
                            CellValue::Number(number) => values.push(*number),
                            CellValue::Error(error) => {
                                return Err(formula_eval_error_from_cell_error(error.clone()));
                            }
                            CellValue::Blank
                            | CellValue::Bool(_)
                            | CellValue::Text(_)
                            | CellValue::IsoDateTime(_)
                            | CellValue::RichText(_) => {}
                        }
                    }
                }
                Err(error) => return Err(error),
            }
        }
        Ok(values)
    }

    pub(super) fn numeric_values_in_reference(
        &mut self,
        reference: &FormulaReference,
    ) -> Result<Vec<f64>, FormulaEvalError> {
        let mut values = Vec::new();
        for (sheet_id, rect) in reference.areas() {
            values.extend(self.numeric_values_in_rect(*sheet_id, *rect)?);
        }
        Ok(values)
    }

    pub(super) fn counta_values_in_rect(
        &self,
        sheet_id: SheetId,
        rect: Rect,
    ) -> Result<u64, FormulaEvalError> {
        let Some(worksheet) = self.state.formula_sheet_data(sheet_id) else {
            return Err(FormulaEvalError::Ref);
        };
        self.context.note_area(sheet_id, rect);
        Ok(worksheet
            .cells
            .within(rect)
            .filter(|(_, cell)| cell.formula.is_some() || !matches!(cell.value, CellValue::Blank))
            .count() as u64)
    }

    pub(super) fn counta_values_in_reference(
        &self,
        reference: &FormulaReference,
    ) -> Result<u64, FormulaEvalError> {
        let mut count = 0_u64;
        for (sheet_id, rect) in reference.areas() {
            count += self.counta_values_in_rect(*sheet_id, *rect)?;
        }
        Ok(count)
    }

    pub(super) fn countblank_values_in_rect(
        &self,
        sheet_id: SheetId,
        rect: Rect,
    ) -> Result<u64, FormulaEvalError> {
        let total = rect
            .checked_cell_count()
            .map_err(|_| FormulaEvalError::Ref)?;
        Ok(total - self.counta_values_in_rect(sheet_id, rect)?)
    }

    pub(super) fn countblank_values_in_reference(
        &self,
        reference: &FormulaReference,
    ) -> Result<u64, FormulaEvalError> {
        let mut count = 0_u64;
        for (sheet_id, rect) in reference.areas() {
            count += self.countblank_values_in_rect(*sheet_id, *rect)?;
        }
        Ok(count)
    }

    pub(super) fn cell_value_or_blank(
        &mut self,
        sheet_id: SheetId,
        row: u32,
        col: u32,
    ) -> Result<CellValue, FormulaEvalError> {
        if self.state.formula_sheet_data(sheet_id).is_none() {
            return Err(FormulaEvalError::Ref);
        }
        match self.evaluate_cell(sheet_id, row, col) {
            Ok(value) => Ok(value),
            Err(FormulaEvalError::Unsupported) => Ok(self
                .state
                .formula_sheet_data(sheet_id)
                .and_then(|worksheet| worksheet.cells.get(&(row, col)))
                .map(|cell| cell.value.clone())
                .unwrap_or(CellValue::Blank)),
            Err(error) => Err(error),
        }
    }

    pub(super) fn lookup_result_at(
        &mut self,
        sheet_id: SheetId,
        row: u32,
        col: u32,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        Ok(formula_value_probe_from_cell_value(
            self.cell_value_or_blank(sheet_id, row, col)?,
        ))
    }

    pub(super) fn formula_source_at(
        &self,
        sheet_id: SheetId,
        row: u32,
        col: u32,
    ) -> Result<Option<FormulaSource>, FormulaEvalError> {
        if self.state.formula_sheet_data(sheet_id).is_none() {
            return Err(FormulaEvalError::Ref);
        }
        self.context
            .note_area(sheet_id, Rect::single_cell(row, col));
        Ok(self
            .state
            .formula_sheet_data(sheet_id)
            .and_then(|worksheet| worksheet.cells.get(&(row, col)))
            .and_then(|cell| cell.formula.clone()))
    }
}
