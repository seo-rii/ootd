//! A1/R1C1 reference parsing, formatting, conversion, and shifting.

use super::*;
pub(crate) use office_common::r1c1::{
    convert_formula_a1_to_r1c1, convert_formula_r1c1_to_a1, format_r1c1_column_reference,
    format_r1c1_reference, format_r1c1_row_reference, formula_name_segment_end,
};

pub(super) fn parse_formula_reference_text(
    input: &str,
    default_sheet_id: SheetId,
    state: &WorkbookState,
) -> Result<FormulaReference, FormulaEvalError> {
    let input = input.trim().strip_prefix('=').unwrap_or(input.trim());
    let mut areas = Vec::new();
    let mut explicit_area_count = 0usize;
    for part in split_reference_union_text(input).map_err(|_| FormulaEvalError::Ref)? {
        let reference = parse_formula_reference_area_text(part, default_sheet_id, state)?;
        explicit_area_count += reference.len();
        areas.extend(reference.areas().iter().copied());
    }
    FormulaReference::with_explicit_area_count(explicit_area_count, areas)
}

pub(super) fn parse_formula_reference_area_text(
    input: &str,
    default_sheet_id: SheetId,
    state: &WorkbookState,
) -> Result<FormulaReference, FormulaEvalError> {
    let input = input.trim();
    if input.is_empty() {
        return Err(FormulaEvalError::Ref);
    }

    let (sheet_ids, reference_text) = if input.starts_with('\'') {
        let mut cursor = 1usize;
        let mut sheet_name_or_span = String::new();
        loop {
            let Some(ch) = input[cursor..].chars().next() else {
                return Err(FormulaEvalError::Ref);
            };
            if ch == '\'' {
                let next_cursor = cursor + ch.len_utf8();
                if input[next_cursor..].starts_with('\'') {
                    sheet_name_or_span.push('\'');
                    cursor = next_cursor + 1;
                    continue;
                }
                if !input[next_cursor..].starts_with('!') {
                    return Err(FormulaEvalError::Ref);
                }
                let sheet_ids =
                    resolve_formula_sheet_name_or_span(state, sheet_name_or_span.as_str())?;
                break (sheet_ids, &input[next_cursor + 1..]);
            }
            sheet_name_or_span.push(ch);
            cursor += ch.len_utf8();
        }
    } else if let Some((sheet_name, reference_text)) = input.split_once('!') {
        if let Some(book) = external_book_qualifier(sheet_name.trim()) {
            return external_name_reference(state, book, reference_text.trim());
        }
        let sheet_ids = resolve_formula_sheet_name_or_span(state, sheet_name.trim())?;
        (sheet_ids, reference_text)
    } else {
        (vec![default_sheet_id], input)
    };

    let rect = parse_rect_a1(reference_text.trim()).map_err(|_| FormulaEvalError::Ref)?;
    let areas = sheet_ids
        .into_iter()
        .map(|sheet_id| (sheet_id, rect))
        .collect::<Vec<_>>();
    FormulaReference::with_explicit_area_count(1, areas)
}

pub(super) fn resolve_formula_sheet_name_or_span(
    state: &WorkbookState,
    name_or_span: &str,
) -> Result<Vec<SheetId>, FormulaEvalError> {
    if let Some((start_sheet, end_sheet)) = name_or_span.split_once(':') {
        let start = resolve_formula_sheet_name(state, start_sheet.trim())
            .ok_or_else(|| unresolved_sheet_error(start_sheet))?;
        let end = resolve_formula_sheet_name(state, end_sheet.trim())
            .ok_or_else(|| unresolved_sheet_error(end_sheet))?;
        return formula_sheets_in_3d_span(state, start, end);
    }
    resolve_formula_sheet_name(state, name_or_span)
        .map(|sheet_id| vec![sheet_id])
        .ok_or_else(|| unresolved_sheet_error(name_or_span))
}

/// A sheet of this workbook, or a cached sheet of an external workbook (`[1]Sheet1`).
pub(super) fn resolve_formula_sheet_name(state: &WorkbookState, name: &str) -> Option<SheetId> {
    state
        .worksheets()
        .iter()
        .find(|worksheet| worksheet.name.eq_ignore_ascii_case(name))
        .map(|worksheet| worksheet.id)
        .or_else(|| state.resolve_external_sheet(name))
}

/// The book of an external workbook-level name qualifier, `1` in `[1]!Name`.
pub(super) fn external_book_qualifier(qualifier: &str) -> Option<&str> {
    qualifier.strip_prefix('[')?.strip_suffix(']')
}

/// The reference a workbook-level name of an external workbook (`[1]!Name`) holds, read from the
/// name's cached formula against the book's cached sheets. A name the cache does not hold, or one
/// that is not a reference, stays unsupported so the cell keeps the value Excel saved.
pub(super) fn external_name_reference(
    state: &WorkbookState,
    book: &str,
    name: &str,
) -> Result<FormulaReference, FormulaEvalError> {
    let (book_index, cache) = state
        .external_book(book)
        .ok_or(FormulaEvalError::Unsupported)?;
    let refers_to = cache
        .defined_names
        .iter()
        .find(|defined_name| {
            defined_name.sheet.is_none() && defined_name.name.eq_ignore_ascii_case(name)
        })
        .and_then(|defined_name| defined_name.refers_to.as_deref())
        .ok_or(FormulaEvalError::Unsupported)?;
    let refers_to = refers_to.trim().trim_start_matches('=');
    // The name's sheets are the external book's, so qualify them with the book.
    let qualified = match refers_to.strip_prefix('\'') {
        Some(rest) => format!("'[{book_index}]{rest}"),
        None => format!("[{book_index}]{refers_to}"),
    };
    let reference = parse_formula_reference_area_text(&qualified, SheetId(0), state)
        .map_err(|_| FormulaEvalError::Unsupported)?;
    if reference
        .areas()
        .iter()
        .any(|(sheet_id, _)| state.formula_sheet_data(*sheet_id).is_none())
    {
        return Err(FormulaEvalError::Unsupported);
    }
    Ok(reference)
}

/// `#REF!` for a missing sheet of this workbook. An external sheet without a cache, or a link
/// form the cache does not model, stays unsupported so the cell keeps the value Excel saved.
pub(super) fn unresolved_sheet_error(name: &str) -> FormulaEvalError {
    if name.contains('[') {
        FormulaEvalError::Unsupported
    } else {
        FormulaEvalError::Ref
    }
}

pub(super) fn formula_sheets_in_3d_span(
    state: &WorkbookState,
    start: SheetId,
    end: SheetId,
) -> Result<Vec<SheetId>, FormulaEvalError> {
    let start_index = state
        .worksheets()
        .iter()
        .position(|worksheet| worksheet.id == start)
        .ok_or(FormulaEvalError::Ref)?;
    let end_index = state
        .worksheets()
        .iter()
        .position(|worksheet| worksheet.id == end)
        .ok_or(FormulaEvalError::Ref)?;
    let (first, last) = if start_index <= end_index {
        (start_index, end_index)
    } else {
        (end_index, start_index)
    };
    Ok(state.worksheets()[first..=last]
        .iter()
        .map(|worksheet| worksheet.id)
        .collect())
}

pub(crate) fn parse_rect_a1(input: &str) -> OmResult<Rect> {
    let input = input.trim();
    let mut parts = input.split(':');
    let first = parts
        .next()
        .ok_or_else(|| OmError::parse("empty A1 reference"))?;
    let second = parts.next();
    if parts.next().is_some() {
        return Err(OmError::parse("A1 range contains too many ':' separators"));
    }
    let first = parse_a1_endpoint(first)?;
    let Some(second) = second else {
        return match first {
            A1Endpoint::Cell(row, col) => Ok(Rect::single_cell(row, col)),
            A1Endpoint::Row(_) | A1Endpoint::Column(_) => Err(OmError::parse(format!(
                "A1 range {input:?} must use ':' for whole-row or whole-column selectors"
            ))),
        };
    };
    let second = parse_a1_endpoint(second)?;
    match (first, second) {
        (A1Endpoint::Cell(first_row, first_col), A1Endpoint::Cell(second_row, second_col)) => {
            Ok(Rect {
                row_first: first_row.min(second_row),
                row_last: first_row.max(second_row),
                col_first: first_col.min(second_col),
                col_last: first_col.max(second_col),
            })
        }
        (A1Endpoint::Row(first_row), A1Endpoint::Row(second_row)) => Ok(Rect {
            row_first: first_row.min(second_row),
            row_last: first_row.max(second_row),
            col_first: 1,
            col_last: EXCEL_MAX_COLUMN_INDEX,
        }),
        (A1Endpoint::Column(first_col), A1Endpoint::Column(second_col)) => Ok(Rect {
            row_first: 1,
            row_last: EXCEL_MAX_ROW_INDEX,
            col_first: first_col.min(second_col),
            col_last: first_col.max(second_col),
        }),
        _ => Err(OmError::parse(format!(
            "A1 range {input:?} cannot mix cell, row, and column endpoints"
        ))),
    }
}

pub(crate) fn split_reference_union_text(input: &str) -> OmResult<Vec<&str>> {
    let input = input.trim();
    if input.is_empty() {
        return Err(OmError::invalid_argument("range reference text is empty"));
    }

    let mut parts = Vec::new();
    let mut start = 0usize;
    let mut in_quote = false;
    let mut in_brackets = false;
    let mut chars = input.char_indices().peekable();
    while let Some((index, ch)) = chars.next() {
        match ch {
            '\'' => {
                if in_quote && chars.peek().is_some_and(|(_, next)| *next == '\'') {
                    chars.next();
                } else {
                    in_quote = !in_quote;
                }
            }
            '[' if !in_quote => in_brackets = true,
            ']' if !in_quote => in_brackets = false,
            ',' if !in_quote && !in_brackets => {
                let part = input[start..index].trim();
                if part.is_empty() {
                    return Err(OmError::invalid_argument(
                        "multi-area range references cannot contain empty areas",
                    ));
                }
                parts.push(part);
                start = index + ch.len_utf8();
            }
            _ => {}
        }
    }

    if in_quote {
        return Err(OmError::invalid_argument(
            "range references use unmatched worksheet quoting",
        ));
    }
    if in_brackets {
        return Err(OmError::invalid_argument(
            "range references use invalid workbook qualification",
        ));
    }

    let part = input[start..].trim();
    if part.is_empty() {
        return Err(OmError::invalid_argument(
            "multi-area range references cannot contain empty areas",
        ));
    }
    parts.push(part);
    Ok(parts)
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum A1Endpoint {
    Cell(u32, u32),
    Row(u32),
    Column(u32),
}

pub(super) fn parse_a1_endpoint(input: &str) -> OmResult<A1Endpoint> {
    let normalized = input.trim().replace('$', "");
    if normalized.is_empty() {
        return Err(OmError::parse(format!("invalid A1 reference {input:?}")));
    }
    if normalized.chars().all(|ch| ch.is_ascii_digit()) {
        let row = normalized
            .parse::<u32>()
            .map_err(|_| OmError::parse(format!("invalid row index in {input:?}")))?;
        if row == 0 || row > EXCEL_MAX_ROW_INDEX {
            return Err(OmError::parse(format!(
                "A1 row reference {input:?} is outside worksheet bounds"
            )));
        }
        return Ok(A1Endpoint::Row(row));
    }
    if normalized.chars().all(|ch| ch.is_ascii_alphabetic()) {
        return Ok(A1Endpoint::Column(parse_column_label_a1(input)?));
    }

    let (row, col) = parse_cell_a1(input)?;
    Ok(A1Endpoint::Cell(row, col))
}

pub(super) fn parse_column_label_a1(input: &str) -> OmResult<u32> {
    let normalized = input.trim().replace('$', "").to_ascii_uppercase();
    if normalized.is_empty() || !normalized.chars().all(|ch| ch.is_ascii_alphabetic()) {
        return Err(OmError::parse(format!(
            "invalid A1 column reference {input:?}"
        )));
    }
    let mut col = 0u32;
    for ch in normalized.bytes() {
        col = col
            .checked_mul(26)
            .and_then(|value| value.checked_add((ch - b'A' + 1) as u32))
            .ok_or_else(|| OmError::parse("column index overflow"))?;
    }
    if col == 0 || col > EXCEL_MAX_COLUMN_INDEX {
        return Err(OmError::parse(format!(
            "A1 column reference {input:?} is outside worksheet bounds"
        )));
    }
    Ok(col)
}

pub(super) fn parse_cell_a1(input: &str) -> OmResult<(u32, u32)> {
    let trimmed = input.trim().trim_matches('$');
    let mut letters = String::new();
    let mut digits = String::new();
    for ch in trimmed.chars() {
        if ch == '$' {
            continue;
        }
        if ch.is_ascii_alphabetic() && digits.is_empty() {
            letters.push(ch.to_ascii_uppercase());
        } else if ch.is_ascii_digit() {
            digits.push(ch);
        } else {
            return Err(OmError::parse(format!("invalid A1 reference {input:?}")));
        }
    }
    if letters.is_empty() || digits.is_empty() {
        return Err(OmError::parse(format!("invalid A1 reference {input:?}")));
    }

    let mut col = 0u32;
    for ch in letters.bytes() {
        col = col
            .checked_mul(26)
            .and_then(|value| value.checked_add((ch - b'A' + 1) as u32))
            .ok_or_else(|| OmError::parse("column index overflow"))?;
    }
    let row = digits
        .parse::<u32>()
        .map_err(|_| OmError::parse(format!("invalid row index in {input:?}")))?;
    if row == 0 || col == 0 {
        return Err(OmError::parse(format!("invalid A1 reference {input:?}")));
    }
    if row > EXCEL_MAX_ROW_INDEX || col > EXCEL_MAX_COLUMN_INDEX {
        return Err(OmError::parse(format!(
            "A1 reference {input:?} is outside worksheet bounds"
        )));
    }
    Ok((row, col))
}

pub(crate) fn format_rect_address_with_flags(
    rect: Rect,
    row_absolute: bool,
    column_absolute: bool,
) -> String {
    let spans_all_rows = rect.row_first == 1 && rect.row_last == EXCEL_MAX_ROW_INDEX;
    let spans_all_columns = rect.col_first == 1 && rect.col_last == EXCEL_MAX_COLUMN_INDEX;
    if spans_all_rows && !spans_all_columns {
        let start = format_column_address(rect.col_first, column_absolute);
        if rect.col_first == rect.col_last {
            return format!("{start}:{start}");
        }
        let end = format_column_address(rect.col_last, column_absolute);
        return format!("{start}:{end}");
    }
    if spans_all_columns && !spans_all_rows {
        let start = format_row_address(rect.row_first, row_absolute);
        if rect.row_first == rect.row_last {
            return format!("{start}:{start}");
        }
        let end = format_row_address(rect.row_last, row_absolute);
        return format!("{start}:{end}");
    }

    let start = format_cell_address(
        rect.row_first,
        rect.col_first,
        row_absolute,
        column_absolute,
    );
    if rect.row_first == rect.row_last && rect.col_first == rect.col_last {
        start
    } else {
        let end = format_cell_address(rect.row_last, rect.col_last, row_absolute, column_absolute);
        format!("{start}:{end}")
    }
}

pub(super) fn format_cell_address(
    row: u32,
    col: u32,
    row_absolute: bool,
    column_absolute: bool,
) -> String {
    format!(
        "{}{}",
        format_column_address(col, column_absolute),
        format_row_address(row, row_absolute)
    )
}

pub(super) fn format_column_address(col: u32, column_absolute: bool) -> String {
    let mut address = String::new();
    if column_absolute {
        address.push('$');
    }
    address.push_str(&column_to_letters(col));
    address
}

pub(super) fn format_row_address(row: u32, row_absolute: bool) -> String {
    let mut address = String::new();
    if row_absolute {
        address.push('$');
    }
    address.push_str(&row.to_string());
    address
}

pub(crate) fn format_external_address_qualifier(
    workbook_name: &str,
    worksheet_name: &str,
) -> String {
    let qualifier = format!("[{workbook_name}]{worksheet_name}");
    if excel_reference_qualifier_needs_quotes(workbook_name)
        || excel_reference_qualifier_needs_quotes(worksheet_name)
    {
        format!("'{}'!", qualifier.replace('\'', "''"))
    } else {
        format!("{qualifier}!")
    }
}

pub(super) fn excel_reference_qualifier_needs_quotes(value: &str) -> bool {
    let is_name = |ch: char| ch.is_alphanumeric() || matches!(ch, '_' | '.');
    // A name that reads as a number or a cell address needs quotes too: `'2024'`, `'Q1'`.
    let reads_as_address = || {
        let upper = value.to_ascii_uppercase();
        let (row, col) = upper.split_once('C').unwrap_or((&upper, ""));
        parse_rect_a1(value).is_ok()
            || (row
                .strip_prefix('R')
                .is_some_and(|row| row.bytes().all(|ch| ch.is_ascii_digit()))
                || row.is_empty())
                && col.bytes().all(|ch| ch.is_ascii_digit())
    };
    !value.starts_with(|ch: char| is_name(ch) && !ch.is_numeric() && ch != '.')
        || !value.chars().all(is_name)
        || reads_as_address()
}

/// Gives every shared-formula child the master formula translated to the child's position, so
/// evaluation, formula inspection, and dependency scans treat each child as a formula cell. The
/// XLSX rewriter keeps emitting the child's original formula-less `<f>` element.
pub(crate) fn expand_shared_formula_children(state: &mut WorkbookState) -> OmResult<()> {
    let sheet_ids = state.worksheet_data().keys().copied().collect::<Vec<_>>();
    for sheet_id in sheet_ids {
        let worksheet = state.worksheet_data_for_sheet_mut(sheet_id)?;
        let mut expansions = Vec::new();
        for (&anchor, group) in &worksheet.formula_groups {
            if group.kind != FormulaGroupKind::Shared {
                continue;
            }
            let Some(master) = worksheet
                .cells
                .get(&anchor)
                .and_then(|cell| cell.formula.as_ref())
            else {
                continue;
            };
            let relative = if master.is_r1c1 {
                master.text.clone()
            } else {
                convert_formula_a1_to_r1c1(&master.text, anchor.0, anchor.1)
            };
            for &child in &group.members {
                expansions.push((
                    child,
                    convert_formula_r1c1_to_a1(&relative, child.0, child.1),
                ));
            }
        }
        for (child, text) in expansions {
            let cell = worksheet.cells.entry(child).or_insert(CellData {
                value: CellValue::Blank,
                formula: None,
                style_id: None,
            });
            if cell.formula.is_none() {
                cell.formula = Some(FormulaSource {
                    text,
                    is_r1c1: false,
                });
            }
        }
    }
    Ok(())
}

pub(crate) fn format_rect_r1c1_address_with_flags(
    rect: Rect,
    row_absolute: bool,
    column_absolute: bool,
    base_row: u32,
    base_col: u32,
) -> String {
    let spans_all_rows = rect.row_first == 1 && rect.row_last == EXCEL_MAX_ROW_INDEX;
    let spans_all_columns = rect.col_first == 1 && rect.col_last == EXCEL_MAX_COLUMN_INDEX;
    if spans_all_rows && !spans_all_columns {
        let start = format_r1c1_column_reference(rect.col_first, column_absolute, base_col);
        if rect.col_first == rect.col_last {
            return start;
        }
        let end = format_r1c1_column_reference(rect.col_last, column_absolute, base_col);
        return format!("{start}:{end}");
    }
    if spans_all_columns && !spans_all_rows {
        let start = format_r1c1_row_reference(rect.row_first, row_absolute, base_row);
        if rect.row_first == rect.row_last {
            return start;
        }
        let end = format_r1c1_row_reference(rect.row_last, row_absolute, base_row);
        return format!("{start}:{end}");
    }

    let start = format_r1c1_reference(
        rect.row_first,
        rect.col_first,
        row_absolute,
        column_absolute,
        base_row,
        base_col,
    );
    if rect.row_first == rect.row_last && rect.col_first == rect.col_last {
        start
    } else {
        let end = format_r1c1_reference(
            rect.row_last,
            rect.col_last,
            row_absolute,
            column_absolute,
            base_row,
            base_col,
        );
        format!("{start}:{end}")
    }
}

pub(crate) fn shift_formula_a1_references(formula: &str, row_delta: i64, col_delta: i64) -> String {
    shift_formula_a1_references_with(formula, row_delta, col_delta, false, false)
}

/// Moves relative references as sorting does: those that name a worksheet stay.
pub(crate) fn move_formula_references(formula: &str, row_delta: i64, col_delta: i64) -> String {
    shift_formula_a1_references_with(formula, row_delta, col_delta, false, true)
}

/// Moves relative references the way Excel resolves a defined name's formula at a calling cell:
/// a reference that leaves the grid wraps around it instead of becoming `#REF!`, so a name stored
/// as `A1048576` means "one row up" from every caller.
pub(crate) fn shift_formula_a1_references_wrapping(
    formula: &str,
    row_delta: i64,
    col_delta: i64,
) -> String {
    shift_formula_a1_references_with(formula, row_delta, col_delta, true, false)
}

/// Wraps a shifted one-based index into `1..=max`, or rejects it when wrapping is off.
fn shifted_axis_index(value: i64, max: u32, wrap: bool) -> Option<i64> {
    if (1..=i64::from(max)).contains(&value) {
        Some(value)
    } else if wrap {
        Some((value - 1).rem_euclid(i64::from(max)) + 1)
    } else {
        None
    }
}

fn shift_formula_a1_references_with(
    formula: &str,
    row_delta: i64,
    col_delta: i64,
    wrap: bool,
    keeps_qualified: bool,
) -> String {
    if row_delta == 0 && col_delta == 0 {
        return formula.to_string();
    }

    let bytes = formula.as_bytes();
    let mut output = String::with_capacity(formula.len());
    let mut index = 0usize;
    while index < bytes.len() {
        if bytes[index] == b'"' {
            let quoted_start = index;
            index += 1;
            while index < bytes.len() {
                if bytes[index] == b'"' {
                    index += 1;
                    if index < bytes.len() && bytes[index] == b'"' {
                        index += 1;
                        continue;
                    }
                    break;
                }
                let ch = formula[index..]
                    .chars()
                    .next()
                    .expect("valid formula char boundary");
                index += ch.len_utf8();
            }
            output.push_str(&formula[quoted_start..index]);
            continue;
        }

        // Quoted sheet names and bracketed structured or external references are names, not
        // cell references, even when their text looks like one (`'Q1'!A1`, `Table1[Col1]`).
        if let Some(end) = formula_name_segment_end(formula, index) {
            output.push_str(&formula[index..end]);
            index = end;
            continue;
        }

        if keeps_qualified && bytes[index] == b'!' {
            let is_reference =
                |byte: &u8| byte.is_ascii_alphanumeric() || matches!(byte, b'!' | b'$' | b':');
            let length = bytes[index..]
                .iter()
                .take_while(|byte| is_reference(byte))
                .count();
            output.push_str(&formula[index..index + length]);
            index += length;
            continue;
        }

        let previous_is_boundary = formula[..index]
            .chars()
            .next_back()
            .is_none_or(|ch| !is_formula_name_char(ch));
        if previous_is_boundary {
            if let Some((reference, next_index)) =
                shift_formula_a1_axis_reference_with(formula, index, row_delta, col_delta, wrap)
            {
                output.push_str(&reference);
                index = next_index;
                continue;
            }

            let reference_start = index;
            let mut cursor = index;
            let column_absolute = if cursor < bytes.len() && bytes[cursor] == b'$' {
                cursor += 1;
                true
            } else {
                false
            };
            let letters_start = cursor;
            while cursor < bytes.len()
                && bytes[cursor].is_ascii_alphabetic()
                && cursor - letters_start < 3
            {
                cursor += 1;
            }
            let letters_end = cursor;
            if letters_end > letters_start
                && (cursor >= bytes.len() || !bytes[cursor].is_ascii_alphabetic())
            {
                let row_absolute = if cursor < bytes.len() && bytes[cursor] == b'$' {
                    cursor += 1;
                    true
                } else {
                    false
                };
                let digits_start = cursor;
                while cursor < bytes.len() && bytes[cursor].is_ascii_digit() {
                    cursor += 1;
                }
                if digits_start < cursor {
                    let next_char = formula[cursor..].chars().next();
                    let next_is_boundary =
                        next_char.is_none_or(|ch| !is_formula_name_char(ch) && ch != '(');
                    if next_is_boundary {
                        let mut col = 0u32;
                        for byte in &bytes[letters_start..letters_end] {
                            col = col * 26 + (byte.to_ascii_uppercase() - b'A' + 1) as u32;
                        }
                        let row = formula[digits_start..cursor].parse::<u32>().ok();
                        if let Some(row) = row {
                            if row > 0
                                && col > 0
                                && row <= EXCEL_MAX_ROW_INDEX
                                && col <= EXCEL_MAX_COLUMN_INDEX
                            {
                                let shifted_row = if row_absolute {
                                    Some(i64::from(row))
                                } else {
                                    shifted_axis_index(
                                        i64::from(row) + row_delta,
                                        EXCEL_MAX_ROW_INDEX,
                                        wrap,
                                    )
                                };
                                let shifted_col = if column_absolute {
                                    Some(i64::from(col))
                                } else {
                                    shifted_axis_index(
                                        i64::from(col) + col_delta,
                                        EXCEL_MAX_COLUMN_INDEX,
                                        wrap,
                                    )
                                };
                                match (shifted_row, shifted_col) {
                                    (Some(shifted_row), Some(shifted_col)) => {
                                        output.push_str(&format_cell_address(
                                            shifted_row as u32,
                                            shifted_col as u32,
                                            row_absolute,
                                            column_absolute,
                                        ));
                                    }
                                    _ => output.push_str("#REF!"),
                                }
                                index = cursor;
                                continue;
                            }
                        }
                    }
                }
            }
            index = reference_start;
        }

        let ch = formula[index..]
            .chars()
            .next()
            .expect("valid formula char boundary");
        output.push(ch);
        index += ch.len_utf8();
    }
    output
}

fn shift_formula_a1_axis_reference_with(
    formula: &str,
    start: usize,
    row_delta: i64,
    col_delta: i64,
    wrap: bool,
) -> Option<(String, usize)> {
    let bytes = formula.as_bytes();
    let parse_column_endpoint = |mut cursor: usize| -> Option<(u32, bool, usize)> {
        let absolute = if cursor < bytes.len() && bytes[cursor] == b'$' {
            cursor += 1;
            true
        } else {
            false
        };
        let letters_start = cursor;
        while cursor < bytes.len()
            && bytes[cursor].is_ascii_alphabetic()
            && cursor - letters_start < 3
        {
            cursor += 1;
        }
        if letters_start == cursor || (cursor < bytes.len() && bytes[cursor].is_ascii_alphabetic())
        {
            return None;
        }
        let col = parse_column_label_a1(&formula[letters_start..cursor]).ok()?;
        Some((col, absolute, cursor))
    };
    let parse_row_endpoint = |mut cursor: usize| -> Option<(u32, bool, usize)> {
        let absolute = if cursor < bytes.len() && bytes[cursor] == b'$' {
            cursor += 1;
            true
        } else {
            false
        };
        let digits_start = cursor;
        while cursor < bytes.len() && bytes[cursor].is_ascii_digit() {
            cursor += 1;
        }
        if digits_start == cursor {
            return None;
        }
        let row = formula[digits_start..cursor].parse::<u32>().ok()?;
        if row == 0 || row > EXCEL_MAX_ROW_INDEX {
            return None;
        }
        Some((row, absolute, cursor))
    };
    let next_is_boundary = |cursor: usize| {
        formula[cursor..]
            .chars()
            .next()
            .is_none_or(|ch| !is_formula_name_char(ch) && ch != '(')
    };

    if let Some((first_col, first_absolute, colon_index)) = parse_column_endpoint(start)
        && bytes.get(colon_index) == Some(&b':')
        && let Some((second_col, second_absolute, next_index)) =
            parse_column_endpoint(colon_index + 1)
        && next_is_boundary(next_index)
    {
        let shift = |value: u32, absolute: bool| {
            if absolute {
                Some(i64::from(value))
            } else {
                shifted_axis_index(i64::from(value) + col_delta, EXCEL_MAX_COLUMN_INDEX, wrap)
            }
        };
        let (Some(first), Some(second)) = (
            shift(first_col, first_absolute),
            shift(second_col, second_absolute),
        ) else {
            return Some(("#REF!".to_string(), next_index));
        };
        return Some((
            format!(
                "{}:{}",
                format_column_address(first as u32, first_absolute),
                format_column_address(second as u32, second_absolute)
            ),
            next_index,
        ));
    }

    if let Some((first_row, first_absolute, colon_index)) = parse_row_endpoint(start)
        && bytes.get(colon_index) == Some(&b':')
        && let Some((second_row, second_absolute, next_index)) = parse_row_endpoint(colon_index + 1)
        && next_is_boundary(next_index)
    {
        let shift = |value: u32, absolute: bool| {
            if absolute {
                Some(i64::from(value))
            } else {
                shifted_axis_index(i64::from(value) + row_delta, EXCEL_MAX_ROW_INDEX, wrap)
            }
        };
        let (Some(first), Some(second)) = (
            shift(first_row, first_absolute),
            shift(second_row, second_absolute),
        ) else {
            return Some(("#REF!".to_string(), next_index));
        };
        return Some((
            format!(
                "{}:{}",
                format_row_address(first as u32, first_absolute),
                format_row_address(second as u32, second_absolute)
            ),
            next_index,
        ));
    }

    None
}

pub(super) fn column_to_letters(mut col: u32) -> String {
    let mut letters = Vec::new();
    while col > 0 {
        let rem = ((col - 1) % 26) as u8;
        letters.push((b'A' + rem) as char);
        col = (col - 1) / 26;
    }
    letters.iter().rev().collect()
}

#[cfg(test)]
mod tests {
    use super::{
        convert_formula_a1_to_r1c1, convert_formula_r1c1_to_a1, shift_formula_a1_references,
    };

    #[test]
    fn r1c1_conversion_keeps_names_that_look_like_references() {
        for (a1, r1c1) in [
            ("'Q1'!A1+B2", "'Q1'!R[-1]C[-1]+RC"),
            ("SUM(Table1[Col1])+B2", "SUM(Table1[Col1])+RC"),
            ("\"A1\"&B2", "\"A1\"&RC"),
        ] {
            assert_eq!(convert_formula_a1_to_r1c1(a1, 2, 2), r1c1, "to R1C1 {a1}");
            assert_eq!(convert_formula_r1c1_to_a1(r1c1, 2, 2), a1, "to A1 {r1c1}");
        }
    }

    #[test]
    fn wrapping_shift_resolves_relative_name_references_around_the_grid() {
        use super::shift_formula_a1_references_wrapping as wrap;
        assert_eq!(wrap("Sheet1!A1048576", 4, 2), "Sheet1!C4");
        assert_eq!(wrap("Sheet1!XFD1+$A$1", 0, 1), "Sheet1!A1+$A$1");
        assert_eq!(wrap("SUM(A1:A3)", 9, 0), "SUM(A10:A12)");
        assert_eq!(wrap("B:B", 0, 16_384), "B:B");
        assert_eq!(shift_formula_a1_references("A1048576", 4, 2), "#REF!");
    }

    #[test]
    fn shifting_moves_references_but_not_names_that_look_like_them() {
        assert_eq!(shift_formula_a1_references("'Q1'!A1+1", 1, 0), "'Q1'!A2+1");
        assert_eq!(
            shift_formula_a1_references("'Q1 Sales'!B2", 0, 1),
            "'Q1 Sales'!C2"
        );
        assert_eq!(
            shift_formula_a1_references("'It''s A1'!A1", 1, 1),
            "'It''s A1'!B2"
        );
        assert_eq!(
            shift_formula_a1_references("SUM(Table1[Col1])+B1", 1, 0),
            "SUM(Table1[Col1])+B2"
        );
        assert_eq!(
            shift_formula_a1_references("[1]Sheet1!A1+\"A1\"", 1, 0),
            "[1]Sheet1!A2+\"A1\""
        );
    }
}
