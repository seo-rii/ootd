//! What programs name as the source or the place of a pivot table: ranges, and texts in R1C1 or
//! A1 notation.

use super::super::super::{ExcelRuntime, RuntimeObjectKind};
use super::super::arguments::refused;
use crate::calc::{FormulaEvaluator, format_rect_address_with_flags, parse_rect_a1};
use excel_model::PivotSource;
use office_common::{
    ExcelLimits, NameScope, OmError, OmResult, OmValue, Rect, SheetId, WorkbookHandle,
};

/// A row or column at the start of a text in R1C1 notation, and the rest of the text.
fn axis(text: &str, letters: [char; 2]) -> (Option<u32>, &str) {
    let Some(rest) = text.strip_prefix(letters) else {
        return (None, text);
    };
    let end = rest
        .find(|ch: char| !ch.is_ascii_digit())
        .unwrap_or(rest.len());
    match rest[..end].parse() {
        Ok(number) => (Some(number), &rest[end..]),
        Err(_) => (None, text),
    }
}

/// The cells of an absolute reference in R1C1 notation. `C1:C5` are whole columns there.
fn r1c1_cells(text: &str) -> Option<Rect> {
    let part = |text: &str| {
        let (row, rest) = axis(text.trim(), ['R', 'r']);
        let (column, rest) = axis(rest, ['C', 'c']);
        let is_reference = rest.is_empty() && (row.is_some() || column.is_some());
        is_reference.then_some((row, column))
    };
    let (first, last) = match text.split_once(':') {
        Some((first, last)) => (part(first)?, part(last)?),
        None => (part(text)?, part(text)?),
    };
    let ends = |first: Option<u32>, last: Option<u32>, all: u32| match (first, last) {
        (Some(first), Some(last)) => Some((first.min(last), first.max(last))),
        (None, None) => Some((1, all)),
        _ => None,
    };
    let (row_first, row_last) = ends(first.0, last.0, ExcelLimits::MAX_ROW_INDEX)?;
    let (col_first, col_last) = ends(first.1, last.1, ExcelLimits::MAX_COLUMN_INDEX)?;
    let range = Rect {
        row_first,
        row_last,
        col_first,
        col_last,
    };
    ExcelLimits::validate_rect(range).ok().map(|()| range)
}

/// The reference of a source, which has rows and columns also for whole columns.
fn source_reference(range: Rect) -> String {
    let cell = |row: u32, column: u32| {
        format_rect_address_with_flags(Rect::single_cell(row, column), false, false)
    };
    let (first, last) = (
        cell(range.row_first, range.col_first),
        cell(range.row_last, range.col_last),
    );
    format!("{first}:{last}")
}

/// The sheet that a reference names, without quotes, and what is left of it.
fn split_sheet(text: &str) -> (Option<String>, &str) {
    let Some((sheet, rest)) = text.rsplit_once('!') else {
        return (None, text);
    };
    let quoted = sheet.strip_prefix('\'');
    let sheet = match quoted.and_then(|sheet| sheet.strip_suffix('\'')) {
        Some(sheet) => sheet.replace("''", "'"),
        None => sheet.to_string(),
    };
    (Some(sheet), rest)
}

impl ExcelRuntime {
    /// The cells of a range object. Only the first of several areas counts where one cell is
    /// wanted.
    fn cells_of_object(
        &self,
        workbook: WorkbookHandle,
        value: &OmValue,
        label: &str,
    ) -> OmResult<(SheetId, Rect)> {
        let expected = || OmError::type_mismatch(format!("{label} must be a Range or a text"));
        let OmValue::Object(handle) = value else {
            return Err(expected());
        };
        let RuntimeObjectKind::Range {
            workbook: own,
            range,
            ..
        } = self.runtime_object(*handle)?
        else {
            return Err(expected());
        };
        if own != workbook {
            return Err(OmError::unsupported(format!(
                "{label} can only be in the workbook of the pivot cache"
            )));
        }
        if label.ends_with("SourceData") {
            return Self::range_set_single_area(&range);
        }
        Self::range_set_first_area(&range)
    }

    /// The sheet that a qualifier such as `Sheet1` or `[Book1.xlsx]Sheet1` names, if it names one
    /// and not the workbook.
    fn sheet_of_qualifier(
        &self,
        workbook: WorkbookHandle,
        qualifier: Option<String>,
        label: &str,
    ) -> OmResult<Option<SheetId>> {
        let Some(qualifier) = qualifier else {
            return Ok(None);
        };
        let model = self.workbook_model(workbook)?;
        let is_book = |name: &str| name.to_lowercase() == model.display_name.to_lowercase();
        let sheet = match qualifier.split_once('[') {
            None => qualifier.as_str(),
            Some((path, rest)) => match rest.split_once(']') {
                Some((book, sheet)) if path.is_empty() && is_book(book) => sheet,
                _ => {
                    return Err(OmError::unsupported(format!(
                        "{label} can only be in the workbook of the pivot cache"
                    )));
                }
            },
        };
        let mut sheets = self
            .runtime_workbook(workbook)?
            .loaded
            .state
            .worksheets()
            .iter();
        let found = sheets.find(|own| own.name.to_lowercase() == sheet.to_lowercase());
        match found {
            Some(sheet) => Ok(Some(sheet.id)),
            None if is_book(sheet) => Ok(None),
            None => Err(refused(label, &format!("names no worksheet '{sheet}'"))),
        }
    }

    /// The cells that a formula without an equals sign refers to.
    fn cells_of_formula(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        text: &str,
    ) -> OmResult<Option<(SheetId, Rect)>> {
        let context = self.calc_context(workbook)?;
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        let areas = FormulaEvaluator::new(state, &context).evaluate_reference_text(sheet_id, text);
        self.commit_calc_context(&context);
        Ok(match areas.as_deref() {
            Ok([area]) => Some(*area),
            _ => None,
        })
    }

    /// The source for a pivot cache that a program names.
    pub(super) fn pivot_source_of(
        &self,
        workbook: WorkbookHandle,
        value: &OmValue,
        label: &str,
    ) -> OmResult<PivotSource> {
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        let cells = |sheet_id: SheetId, range: Rect| {
            self.ensure_grid_worksheet(workbook, sheet_id, label)?;
            Ok(PivotSource::Cells {
                sheet: self.worksheet_model(workbook, sheet_id)?.name.clone(),
                reference: source_reference(range),
            })
        };
        let OmValue::Text(text) = value else {
            let (sheet_id, range) = self.cells_of_object(workbook, value, label)?;
            return cells(sheet_id, range);
        };
        let text = text.trim();
        let text = text.strip_prefix('=').unwrap_or(text);
        let (qualifier, rest) = split_sheet(text);
        let sheet_id = self.sheet_of_qualifier(workbook, qualifier, label)?;
        let on_sheet = match sheet_id {
            Some(sheet_id) => sheet_id,
            None => self.active_sheet_id(workbook)?,
        };
        if let Some(range) = r1c1_cells(rest).or_else(|| parse_rect_a1(rest).ok()) {
            return cells(on_sheet, range);
        }
        let wanted = rest.to_lowercase();
        for sheet in state.worksheets() {
            let Ok(data) = state.worksheet_data_for_sheet(sheet.id) else {
                continue;
            };
            let mut tables = data.structural_owners.tables.iter();
            if let Some(table) = tables.find(|table| table.name.to_lowercase() == wanted) {
                return Ok(PivotSource::Name {
                    name: table.name.clone(),
                    sheet: None,
                });
            }
        }
        let names = state.defined_names();
        for scope in [NameScope::Worksheet(on_sheet), NameScope::Workbook] {
            if let Some(name) = names.lookup_in_scope(scope, rest) {
                let sheet = match scope {
                    NameScope::Workbook => None,
                    NameScope::Worksheet(sheet_id) => {
                        Some(self.worksheet_model(workbook, sheet_id)?.name.clone())
                    }
                };
                let source = PivotSource::Name {
                    name: name.display_name.clone(),
                    sheet,
                };
                // It has to be for cells.
                self.pivot_source_cells(workbook, &source)?;
                return Ok(source);
            }
        }
        // Parts of tables, such as `Table1[#All]`.
        match self.cells_of_formula(workbook, on_sheet, rest)? {
            Some((sheet_id, range)) => cells(sheet_id, range),
            None => Err(refused(label, &format!("names no cells: '{text}'"))),
        }
    }

    /// The cell that a program names as the first one of a pivot table.
    pub(super) fn pivot_destination(
        &self,
        workbook: WorkbookHandle,
        value: &OmValue,
        label: &str,
    ) -> OmResult<(SheetId, (u32, u32))> {
        let (sheet_id, range) = match value {
            OmValue::Text(text) => {
                let text = text.trim();
                if text.is_empty() {
                    return Err(OmError::unsupported(format!(
                        "{label} must name a cell: a new worksheet is not made for it"
                    )));
                }
                let (qualifier, rest) = split_sheet(text.strip_prefix('=').unwrap_or(text));
                let sheet_id = self.sheet_of_qualifier(workbook, qualifier, label)?;
                let sheet_id = match sheet_id {
                    Some(sheet_id) => sheet_id,
                    None => self.active_sheet_id(workbook)?,
                };
                // A cell in A1 notation can look like a whole row or column in R1C1 notation.
                let in_a1 = parse_rect_a1(rest).ok();
                match in_a1.or_else(|| r1c1_cells(rest)) {
                    Some(range) => (sheet_id, range),
                    None => self
                        .cells_of_formula(workbook, sheet_id, rest)?
                        .ok_or_else(|| refused(label, &format!("names no cell: '{text}'")))?,
                }
            }
            _ => self.cells_of_object(workbook, value, label)?,
        };
        self.ensure_grid_worksheet(workbook, sheet_id, label)?;
        Ok((sheet_id, (range.row_first, range.col_first)))
    }
}
