//! Formula parser methods for references and lookups: A1/3D/defined-name references, INDEX/MATCH/XLOOKUP/VLOOKUP, ROW/COLUMN/SHEET, and array projection and generation.

use super::*;

impl<'a, 'b, 'state> FormulaParser<'a, 'b, 'state> {
    pub(super) fn parse_cell_value_function(
        &mut self,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        // The formats of cells are not among what a formula is known to read.
        self.evaluator.context.note_other_source();
        let info_type = self.parse_text_value_argument()?.to_ascii_lowercase();
        self.skip_whitespace();
        let (target_sheet_id, row, col) = if self.consume_char(')') {
            let Some((row, col)) = self.current_position else {
                return Err(FormulaEvalError::Value);
            };
            (self.sheet_id, row, col)
        } else {
            if !self.consume_char(',') {
                return Err(FormulaEvalError::Unsupported);
            }
            let (target_sheet_id, rect) = self.parse_reference_argument()?;
            self.skip_whitespace();
            if !self.consume_char(')') {
                return Err(FormulaEvalError::Unsupported);
            }
            (target_sheet_id, rect.row_first, rect.col_first)
        };

        match info_type.as_str() {
            "address" => Ok(FormulaValueProbe::Text(format_cell_address(
                row, col, true, true,
            ))),
            "col" => Ok(FormulaValueProbe::Number(col as f64)),
            "row" => Ok(FormulaValueProbe::Number(row as f64)),
            "contents" => {
                let value = self
                    .evaluator
                    .cell_value_or_blank(target_sheet_id, row, col)?;
                Ok(formula_value_probe_from_cell_value(value))
            }
            "filename" => self.parse_cell_file_name(target_sheet_id),
            // A cell without a style has the General format and is locked. What another style
            // says is not modeled.
            "format" | "color" | "parentheses" | "prefix" | "protect"
                if self
                    .evaluator
                    .state
                    .formula_sheet_data(target_sheet_id)
                    .and_then(|worksheet| worksheet.cells.get(&(row, col)))
                    .and_then(|cell| cell.style_id)
                    .is_some_and(|style| style.0 != 0) =>
            {
                Err(FormulaEvalError::Unsupported)
            }
            "format" => Ok(FormulaValueProbe::Text("G".to_string())),
            "color" | "parentheses" => Ok(FormulaValueProbe::Number(0.0)),
            "protect" => Ok(FormulaValueProbe::Number(1.0)),
            "prefix" => Ok(FormulaValueProbe::Text(String::new())),
            "type" => {
                let value = self
                    .evaluator
                    .cell_value_or_blank(target_sheet_id, row, col)?;
                Ok(FormulaValueProbe::Text(
                    match value {
                        CellValue::Blank => "b",
                        CellValue::Text(_) | CellValue::RichText(_) => "l",
                        CellValue::Bool(_)
                        | CellValue::Number(_)
                        | CellValue::Error(_)
                        | CellValue::IsoDateTime(_) => "v",
                    }
                    .to_string(),
                ))
            }
            "width" => Ok(FormulaValueProbe::Number(
                self.evaluator
                    .worksheet_layout(target_sheet_id)?
                    .column_characters(col),
            )),
            _ => Err(FormulaEvalError::Value),
        }
    }

    /// `CELL("filename")`: `C:\Folder\[Book.xlsx]Sheet1`.
    fn parse_cell_file_name(
        &self,
        sheet_id: SheetId,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let state = self.evaluator.state;
        let sheet = state
            .worksheets()
            .iter()
            .find(|sheet| sheet.id == sheet_id)
            .ok_or(FormulaEvalError::Ref)?;
        if let Some(path) = self.evaluator.context.workbook_path() {
            let folder = path.with_file_name("");
            let file = path.file_name().unwrap_or_default();
            return Ok(FormulaValueProbe::Text(format!(
                "{}[{}]{}",
                folder.display(),
                file.to_string_lossy(),
                sheet.name
            )));
        }
        // A workbook read from memory has no path to report, so a saved value stays.
        let has_saved_value = self.current_position.is_some_and(|position| {
            state
                .formula_sheet_data(self.sheet_id)
                .and_then(|worksheet| worksheet.cells.get(&position))
                .is_some_and(|cell| !matches!(cell.value, CellValue::Blank))
        });
        if has_saved_value {
            Err(FormulaEvalError::Unsupported)
        } else {
            Ok(FormulaValueProbe::Text(String::new()))
        }
    }

    pub(super) fn parse_info_value_function(
        &mut self,
    ) -> Result<FormulaValueProbe, FormulaEvalError> {
        let info_type = self.parse_text_value_argument()?.to_ascii_lowercase();
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        match info_type.as_str() {
            "directory" => Ok(FormulaValueProbe::Text(String::new())),
            "numfile" => Ok(FormulaValueProbe::Number(
                self.evaluator.state.worksheets().len() as f64,
            )),
            "origin" => Ok(FormulaValueProbe::Text("$A:$A".to_string())),
            "osversion" => Ok(FormulaValueProbe::Text(std::env::consts::OS.to_string())),
            "recalc" => Ok(FormulaValueProbe::Text("Automatic".to_string())),
            "release" => Ok(FormulaValueProbe::Text(APPLICATION_VERSION.to_string())),
            "system" => Ok(FormulaValueProbe::Text(
                if cfg!(target_os = "macos") {
                    "mac"
                } else {
                    "pcdos"
                }
                .to_string(),
            )),
            _ => Err(FormulaEvalError::Value),
        }
    }

    pub(super) fn parse_areas_function(&mut self) -> Result<f64, FormulaEvalError> {
        let reference = self.parse_reference_set_argument()?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        Ok(reference.len() as f64)
    }

    pub(super) fn parse_sheet_function(&mut self) -> Result<f64, FormulaEvalError> {
        self.skip_whitespace();
        if self.consume_char(')') {
            return self.sheet_index(self.sheet_id);
        }
        let (target_sheet_id, _) = self.parse_reference_argument()?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        self.sheet_index(target_sheet_id)
    }

    pub(super) fn parse_sheets_function(&mut self) -> Result<f64, FormulaEvalError> {
        self.skip_whitespace();
        if self.consume_char(')') {
            return Ok(self.evaluator.state.worksheets().len() as f64);
        }
        let reference = self.parse_reference_set_argument()?;
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        let sheet_ids = reference
            .areas()
            .iter()
            .map(|(sheet_id, _)| *sheet_id)
            .collect::<BTreeSet<_>>();
        Ok(sheet_ids.len() as f64)
    }

    pub(super) fn sheet_index(&self, sheet_id: SheetId) -> Result<f64, FormulaEvalError> {
        self.evaluator
            .state
            .worksheets()
            .iter()
            .position(|worksheet| worksheet.id == sheet_id)
            .map(|index| index as f64 + 1.0)
            .ok_or(FormulaEvalError::Ref)
    }

    /// A function that returns a reference, whose `(` is consumed, or `None` for an `INDEX` whose
    /// first argument is an array.
    pub(super) fn parse_reference_function(
        &mut self,
        name: &str,
    ) -> Result<Option<FormulaReference>, FormulaEvalError> {
        if name.eq_ignore_ascii_case("INDEX") {
            return self.parse_index_reference_function();
        }

        if name.eq_ignore_ascii_case("INDIRECT") {
            let mut reference_text = self.parse_text_value_argument()?;
            let mut a1_style = true;
            self.skip_whitespace();
            if !self.consume_char(')') {
                if !self.consume_char(',') {
                    return Err(FormulaEvalError::Unsupported);
                }
                a1_style = self.parse_comparison()? != 0.0;
                self.skip_whitespace();
                if !self.consume_char(')') {
                    return Err(FormulaEvalError::Unsupported);
                }
            }
            if !a1_style {
                let (base_row, base_col) = self.current_position.unwrap_or((1, 1));
                let converted =
                    convert_formula_r1c1_to_a1(reference_text.as_str(), base_row, base_col);
                // Text in the other style, such as `B2`, is no reference.
                let cells = converted.rsplit('!').next().unwrap_or_default();
                if converted == reference_text && parse_rect_a1(cells.trim()).is_ok() {
                    return Err(FormulaEvalError::Ref);
                }
                reference_text = converted;
            }
            let reference_text = self.evaluator.with_a1_table_references(
                reference_text.as_str(),
                self.sheet_id,
                self.current_position,
            );
            return parse_formula_reference_text(
                &reference_text,
                self.sheet_id,
                self.evaluator.state,
            )
            .map(Some);
        }

        if name.eq_ignore_ascii_case("OFFSET") {
            let (sheet_id, rect) = self.parse_reference_argument()?;
            let mut arguments = [0, 0, i64::from(rect.height()), i64::from(rect.width())];
            for argument in &mut arguments {
                self.skip_whitespace();
                if self.peek_char() == Some(')') {
                    break;
                }
                if !self.consume_char(',') {
                    return Err(FormulaEvalError::Unsupported);
                }
                self.skip_whitespace();
                if !matches!(self.peek_char(), Some(',' | ')')) {
                    *argument = formula_integer_argument(self.parse_comparison()?)?;
                }
            }
            self.skip_whitespace();
            if !self.consume_char(')') {
                return Err(FormulaEvalError::Unsupported);
            }
            let [row_offset, col_offset, height, width] = arguments;
            // A negative size extends up or to the left.
            let span = |first: u32, offset: i64, size: i64, limit: u32| {
                let start = i64::from(first).checked_add(offset)?;
                let end = start.checked_add(size - size.signum())?;
                let (first, last) = (start.min(end), start.max(end));
                (size != 0 && first >= 1 && last <= i64::from(limit))
                    .then_some((first as u32, last as u32))
            };
            let (row_first, row_last) =
                span(rect.row_first, row_offset, height, EXCEL_MAX_ROW_INDEX)
                    .ok_or(FormulaEvalError::Ref)?;
            let (col_first, col_last) =
                span(rect.col_first, col_offset, width, EXCEL_MAX_COLUMN_INDEX)
                    .ok_or(FormulaEvalError::Ref)?;
            return Ok(Some(FormulaReference::single(
                sheet_id,
                Rect {
                    row_first,
                    row_last,
                    col_first,
                    col_last,
                },
            )));
        }

        // `TRIMRANGE(range, rows, columns)` and the forms `A1.:.B9`, `A1.:B9`, and `A1:.B9` are
        // saved as: which edges lose their blank rows and columns. An array constant has none.
        self.skip_whitespace();
        if self.peek_char() == Some('{') {
            return Ok(None);
        }
        let (sheet_id, rect) = self.parse_reference_argument()?;
        let mut edges = match name.to_ascii_uppercase().trim_start_matches("_XLFN.") {
            "_TRO_LEADING" => [1, 1],
            "_TRO_TRAILING" => [2, 2],
            "TRIMRANGE" | "_TRO_ALL" => [3, 3],
            _ => return Err(FormulaEvalError::Unsupported),
        };
        for edge in &mut edges {
            self.skip_whitespace();
            if self.peek_char() == Some(')') {
                break;
            }
            if !self.consume_char(',') {
                return Err(FormulaEvalError::Unsupported);
            }
            self.skip_whitespace();
            if !matches!(self.peek_char(), Some(',' | ')')) {
                *edge = formula_integer_argument(self.parse_comparison()?)?;
            }
        }
        self.skip_whitespace();
        if !self.consume_char(')') {
            return Err(FormulaEvalError::Unsupported);
        }
        if edges.iter().any(|edge| !(0..=3).contains(edge)) {
            return Err(FormulaEvalError::Value);
        }
        let values = self.evaluator.range_values(sheet_id, rect)?;
        let width = u64::from(rect.width());
        let filled = values
            .iter()
            .map(|(offset, _)| ((offset / width) as u32, (offset % width) as u32))
            .map(|(row, col)| (rect.row_first + row, rect.col_first + col))
            .fold(None::<Rect>, |filled, (row, col)| {
                Some(filled.map_or(
                    Rect {
                        row_first: row,
                        row_last: row,
                        col_first: col,
                        col_last: col,
                    },
                    |filled| Rect {
                        row_first: filled.row_first.min(row),
                        row_last: filled.row_last.max(row),
                        col_first: filled.col_first.min(col),
                        col_last: filled.col_last.max(col),
                    },
                ))
            })
            .ok_or(FormulaEvalError::Ref)?;
        let [rows, cols] = edges;
        let trimmed = |edge: i64, bit: i64, filled: u32, whole: u32| {
            if edge & bit != 0 { filled } else { whole }
        };
        Ok(Some(FormulaReference::single(
            sheet_id,
            Rect {
                row_first: trimmed(rows, 1, filled.row_first, rect.row_first),
                row_last: trimmed(rows, 2, filled.row_last, rect.row_last),
                col_first: trimmed(cols, 1, filled.col_first, rect.col_first),
                col_last: trimmed(cols, 2, filled.col_last, rect.col_last),
            },
        )))
    }

    pub(super) fn parse_reference_argument(&mut self) -> Result<(SheetId, Rect), FormulaEvalError> {
        let start = self.index;
        match self.parse_reference_set_argument() {
            // What is no reference can be an error, such as `#REF!`.
            Err(FormulaEvalError::Value) => {
                self.index = start;
                match self.parse_value_probe_argument() {
                    Ok(FormulaValueProbe::Error(error)) => Err(error),
                    _ => Err(FormulaEvalError::Value),
                }
            }
            reference => Ok(reference?.single_area()?),
        }
    }

    pub(super) fn parse_reference_set_before_boundary(
        &mut self,
        boundaries: &[char],
    ) -> Result<Option<FormulaReference>, FormulaEvalError> {
        let checkpoint = self.index;
        match self.parse_reference_set_argument() {
            Ok(reference) => {
                self.skip_whitespace();
                if self.peek_char().is_none_or(|ch| boundaries.contains(&ch)) {
                    Ok(Some(reference))
                } else {
                    self.index = checkpoint;
                    Ok(None)
                }
            }
            Err(FormulaEvalError::Value | FormulaEvalError::Unsupported) => {
                self.index = checkpoint;
                Ok(None)
            }
            Err(error) => {
                self.index = checkpoint;
                Err(error)
            }
        }
    }

    pub(super) fn parse_reference_set_argument(
        &mut self,
    ) -> Result<FormulaReference, FormulaEvalError> {
        self.try_parse_reference_operand(true)?
            .ok_or(FormulaEvalError::Value)
    }

    pub(super) fn try_parse_reference_set(
        &self,
    ) -> Result<Option<(FormulaReference, usize)>, FormulaEvalError> {
        if let Some((reference, next_index)) = self.try_parse_external_name_reference()? {
            return Ok(Some((reference, next_index)));
        }
        if let Some((reference, next_index)) = self.try_parse_3d_reference()? {
            return Ok(Some((reference, next_index)));
        }
        if let Some((sheet_id, rect, next_index)) = self.try_parse_a1_reference()? {
            return Ok(Some((FormulaReference::single(sheet_id, rect), next_index)));
        }
        self.try_parse_named_reference()
    }

    pub(super) fn try_parse_reference(
        &self,
    ) -> Result<Option<(SheetId, Rect, usize)>, FormulaEvalError> {
        let Some((reference, next_index)) = self.try_parse_reference_set()? else {
            return Ok(None);
        };
        let (sheet_id, rect) = reference.single_area()?;
        Ok(Some((sheet_id, rect, next_index)))
    }

    pub(super) fn try_parse_a1_reference(
        &self,
    ) -> Result<Option<(SheetId, Rect, usize)>, FormulaEvalError> {
        let (sheet_id, start) = self.try_parse_sheet_qualifier()?;
        let mut cursor = start;
        let mut saw_reference_char = false;
        while let Some(ch) = self.input[cursor..].chars().next() {
            if ch.is_ascii_alphanumeric() || ch == '$' || ch == ':' {
                saw_reference_char = true;
                cursor += ch.len_utf8();
            } else {
                break;
            }
        }
        if !saw_reference_char {
            return Ok(None);
        }
        let has_spill_operator = self.input[cursor..].starts_with('#');
        let next_index = cursor + usize::from(has_spill_operator);
        let next_is_boundary = self.input[next_index..]
            .chars()
            .next()
            .is_none_or(|ch| !is_formula_name_char(ch));
        if !next_is_boundary {
            return Ok(None);
        }
        let token = &self.input[start..cursor];
        let Some(mut rect) = parse_rect_a1(token).ok() else {
            // `C1:INDEX(…)` and `Sheet1!A1:Sheet1!B2`: the first cell, before a range operator
            // whose other side is not a plain cell.
            return Ok(token.split_once(':').and_then(|(first, _)| {
                let rect = parse_rect_a1(first).ok()?;
                Some((sheet_id, rect, start + first.len()))
            }));
        };
        if has_spill_operator {
            if rect.row_first != rect.row_last || rect.col_first != rect.col_last {
                return Err(FormulaEvalError::Ref);
            }
            rect = self
                .evaluator
                .state
                .formula_sheet_data(sheet_id)
                .and_then(|worksheet| {
                    worksheet
                        .spill_ranges
                        .get(&(rect.row_first, rect.col_first))
                })
                .copied()
                .ok_or(FormulaEvalError::Ref)?;
        }
        Ok(Some((sheet_id, rect, next_index)))
    }

    pub(super) fn try_parse_3d_reference(
        &self,
    ) -> Result<Option<(FormulaReference, usize)>, FormulaEvalError> {
        let Some((start_sheet_id, end_sheet_id, reference_start)) =
            self.try_parse_3d_sheet_span_prefix()?
        else {
            return Ok(None);
        };
        let mut cursor = reference_start;
        let mut saw_reference_char = false;
        while let Some(ch) = self.input[cursor..].chars().next() {
            if ch.is_ascii_alphanumeric() || ch == '$' || ch == ':' {
                saw_reference_char = true;
                cursor += ch.len_utf8();
            } else {
                break;
            }
        }
        if !saw_reference_char {
            return Ok(None);
        }
        let next_is_boundary = self.input[cursor..]
            .chars()
            .next()
            .is_none_or(|ch| !is_formula_name_char(ch));
        if !next_is_boundary {
            return Ok(None);
        }
        let Some(rect) = parse_rect_a1(&self.input[reference_start..cursor]).ok() else {
            return Ok(None);
        };
        let sheets = formula_sheets_in_3d_span(self.evaluator.state, start_sheet_id, end_sheet_id)?;
        let areas = sheets
            .into_iter()
            .map(|sheet_id| (sheet_id, rect))
            .collect::<Vec<_>>();
        Ok(Some((
            FormulaReference::with_explicit_area_count(1, areas)?,
            cursor,
        )))
    }

    pub(super) fn try_parse_3d_sheet_span_prefix(
        &self,
    ) -> Result<Option<(SheetId, SheetId, usize)>, FormulaEvalError> {
        if self.peek_char() == Some('\'') {
            let mut cursor = self.index + 1;
            let mut sheet_span = String::new();
            while cursor < self.input.len() {
                let ch = self.input[cursor..]
                    .chars()
                    .next()
                    .ok_or(FormulaEvalError::Unsupported)?;
                if ch == '\'' {
                    let next_cursor = cursor + ch.len_utf8();
                    if self.input[next_cursor..].starts_with('\'') {
                        sheet_span.push('\'');
                        cursor = next_cursor + 1;
                        continue;
                    }
                    if !self.input[next_cursor..].starts_with('!') {
                        return Ok(None);
                    }
                    let Some((start_sheet, end_sheet)) = sheet_span.split_once(':') else {
                        return Ok(None);
                    };
                    let start_sheet_id = self
                        .resolve_sheet_name(start_sheet)
                        .ok_or(FormulaEvalError::Ref)?;
                    let end_sheet_id = self
                        .resolve_sheet_name(end_sheet)
                        .ok_or(FormulaEvalError::Ref)?;
                    return Ok(Some((start_sheet_id, end_sheet_id, next_cursor + 1)));
                }
                sheet_span.push(ch);
                cursor += ch.len_utf8();
            }
            return Ok(None);
        }

        let mut cursor = self.index;
        while let Some(ch) = self.input[cursor..].chars().next() {
            if ch == '!' {
                let sheet_span = &self.input[self.index..cursor];
                let Some((start_sheet, end_sheet)) = sheet_span.split_once(':') else {
                    return Ok(None);
                };
                if start_sheet.is_empty() || end_sheet.is_empty() {
                    return Err(FormulaEvalError::Ref);
                }
                let start_sheet_id = self
                    .resolve_sheet_name(start_sheet)
                    .ok_or(FormulaEvalError::Ref)?;
                let end_sheet_id = self
                    .resolve_sheet_name(end_sheet)
                    .ok_or(FormulaEvalError::Ref)?;
                return Ok(Some((start_sheet_id, end_sheet_id, cursor + 1)));
            }
            if is_formula_name_char(ch) || ch == ':' {
                cursor += ch.len_utf8();
            } else {
                break;
            }
        }
        Ok(None)
    }

    /// `[1]!Name`: a workbook-level name of an external workbook, read through its link cache.
    fn try_parse_external_name_reference(
        &self,
    ) -> Result<Option<(FormulaReference, usize)>, FormulaEvalError> {
        let rest = &self.input[self.index..];
        let Some(close) = rest.strip_prefix('[').and_then(|rest| rest.find("]!")) else {
            return Ok(None);
        };
        let book = &rest[1..=close];
        if book.contains(['[', ']']) {
            return Ok(None);
        }
        let Some((name, cursor)) = self.parse_identifier_at(self.index + close + 3) else {
            return Ok(None);
        };
        let next_is_boundary = self.input[cursor..]
            .chars()
            .next()
            .is_none_or(|ch| !is_formula_name_char(ch));
        if !next_is_boundary {
            return Ok(None);
        }
        let reference = external_name_reference(self.evaluator.state, book, None, name.as_str())?;
        Ok(Some((reference, cursor)))
    }

    pub(super) fn try_parse_named_reference(
        &self,
    ) -> Result<Option<(FormulaReference, usize)>, FormulaEvalError> {
        let (qualified_sheet_id, start) = self.try_parse_sheet_qualifier()?;
        let qualified = start != self.index;
        let Some((name, cursor)) = self.parse_identifier_at(start) else {
            return Ok(None);
        };
        let next_is_boundary = self.input[cursor..]
            .chars()
            .next()
            .is_none_or(|ch| !is_formula_name_char(ch));
        if !next_is_boundary {
            return Ok(None);
        }

        // `[1]Sheet1!Name` is a name of a sheet of an external workbook.
        if let Some((book, sheet)) = WorkbookState::external_sheet(qualified_sheet_id)
            && qualified
        {
            let state = self.evaluator.state;
            let book = book.to_string();
            let reference = external_name_reference(state, &book, Some(sheet), &name)?;
            return Ok(Some((reference, cursor)));
        }

        let defined_name = if qualified {
            self.evaluator
                .state
                .defined_names
                .lookup_formula_name_in_scope(
                    NameScope::Worksheet(qualified_sheet_id),
                    name.as_str(),
                )
        } else {
            self.evaluator
                .state
                .defined_names
                .lookup_formula_name(Some(self.sheet_id), name.as_str())
        };
        let Some(defined_name) = defined_name else {
            return Ok(None);
        };
        let Some(reference) = self.defined_name_reference(defined_name) else {
            return Ok(None);
        };
        Ok(Some((reference, cursor)))
    }

    pub(super) fn defined_name_reference(
        &self,
        defined_name: &office_common::DefinedName,
    ) -> Option<FormulaReference> {
        if defined_name.refers_to.is_r1c1 {
            return None;
        }
        let default_sheet_id = match defined_name.scope {
            NameScope::Workbook => self.sheet_id,
            NameScope::Worksheet(sheet_id) => sheet_id,
        };
        parse_formula_reference_text(
            self.name_formula_at_caller(defined_name.refers_to.text.as_str())
                .as_str(),
            default_sheet_id,
            self.evaluator.state,
        )
        .ok()
    }

    /// A defined name's formula with its relative references resolved at the calling cell.
    /// Name formulas are stored relative to A1, so they move by the caller's offset from A1 and
    /// wrap around the grid. Without a calling cell (`Application.Evaluate`) A1 is the caller.
    pub(super) fn name_formula_at_caller(&self, refers_to: &str) -> String {
        let (row, col) = self.current_position.unwrap_or((1, 1));
        let shifted =
            shift_formula_a1_references_wrapping(refers_to, i64::from(row) - 1, i64::from(col) - 1);
        self.evaluator
            .with_a1_table_references(&shifted, self.sheet_id, self.current_position)
            .into_owned()
    }

    pub(super) fn defined_name_value_probe(
        &mut self,
        name: &str,
    ) -> Result<Option<FormulaValueProbe>, FormulaEvalError> {
        let Some((name_id, scope, refers_to_text, is_r1c1)) = self
            .evaluator
            .state
            .defined_names
            .lookup_formula_name(Some(self.sheet_id), name)
            .map(|defined_name| {
                (
                    defined_name.id,
                    defined_name.scope,
                    defined_name.refers_to.text.clone(),
                    defined_name.refers_to.is_r1c1,
                )
            })
        else {
            return Ok(None);
        };

        if !self.evaluator.resolving_names.insert(name_id) {
            return Err(FormulaEvalError::Calc);
        }
        // A name's formula calculates as an array formula.
        let arrays = std::mem::replace(&mut self.evaluator.range_operands_are_arrays, true);
        let refers_to_text = if is_r1c1 {
            refers_to_text
        } else {
            self.name_formula_at_caller(refers_to_text.as_str())
        };
        let result = (|| {
            let default_sheet_id = match scope {
                NameScope::Workbook => self.sheet_id,
                NameScope::Worksheet(sheet_id) => sheet_id,
            };
            if !is_r1c1
                && let Ok(reference) = parse_formula_reference_text(
                    refers_to_text.as_str(),
                    default_sheet_id,
                    self.evaluator.state,
                )
            {
                let (sheet_id, rect) = reference.single_area()?;
                if rect.row_first != rect.row_last || rect.col_first != rect.col_last {
                    return Err(FormulaEvalError::Value);
                }
                let value =
                    self.evaluator
                        .cell_value_or_blank(sheet_id, rect.row_first, rect.col_first)?;
                return Ok(formula_value_probe_from_cell_value(value));
            }

            let formula_text = if is_r1c1 {
                let (base_row, base_col) = self.current_position.unwrap_or((1, 1));
                convert_formula_r1c1_to_a1(refers_to_text.as_str(), base_row, base_col)
            } else {
                refers_to_text
            };
            let value = self.evaluator.evaluate_formula_value_probe_text(
                self.sheet_id,
                formula_text.as_str(),
                self.current_position,
            )?;
            Ok(value)
        })();
        self.evaluator.range_operands_are_arrays = arrays;
        self.evaluator.resolving_names.remove(&name_id);
        result.map(Some)
    }

    pub(super) fn try_parse_sheet_qualifier(&self) -> Result<(SheetId, usize), FormulaEvalError> {
        if self.peek_char() == Some('\'') {
            let mut cursor = self.index + 1;
            let mut sheet_name = String::new();
            while cursor < self.input.len() {
                let ch = self.input[cursor..]
                    .chars()
                    .next()
                    .ok_or(FormulaEvalError::Unsupported)?;
                if ch == '\'' {
                    let next_cursor = cursor + ch.len_utf8();
                    if self.input[next_cursor..].starts_with('\'') {
                        sheet_name.push('\'');
                        cursor = next_cursor + 1;
                        continue;
                    }
                    if !self.input[next_cursor..].starts_with('!') {
                        return Ok((self.sheet_id, self.index));
                    }
                    let sheet_id = self
                        .resolve_sheet_name(sheet_name.as_str())
                        .ok_or_else(|| unresolved_sheet_error(sheet_name.as_str()))?;
                    return Ok((sheet_id, next_cursor + 1));
                }
                sheet_name.push(ch);
                cursor += ch.len_utf8();
            }
            return Ok((self.sheet_id, self.index));
        }

        let mut cursor = self.index;
        while let Some(ch) = self.input[cursor..].chars().next() {
            if ch == '!' {
                let sheet_name = &self.input[self.index..cursor];
                if sheet_name.is_empty() {
                    return Err(FormulaEvalError::Ref);
                }
                let sheet_id = self
                    .resolve_sheet_name(sheet_name)
                    .ok_or_else(|| unresolved_sheet_error(sheet_name))?;
                return Ok((sheet_id, cursor + 1));
            }
            // `[1]Sheet1!A1` names a sheet of the first external workbook.
            if is_formula_name_char(ch) || matches!(ch, '[' | ']') {
                cursor += ch.len_utf8();
            } else {
                break;
            }
        }
        Ok((self.sheet_id, self.index))
    }

    pub(super) fn resolve_sheet_name(&self, name: &str) -> Option<SheetId> {
        resolve_formula_sheet_name(self.evaluator.state, name)
    }
}
