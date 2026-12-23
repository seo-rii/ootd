//! Moving the relative references of a formula as it goes from one cell to another.

use crate::r1c1::{
    column_index, format_cell_address, format_column_address, format_row_address,
    formula_name_segment_end,
};
use crate::{ExcelLimits, is_formula_name_char};

/// Moves relative references as copying a cell does: one that leaves the grid becomes `#REF!`.
pub fn shift_formula_a1_references(formula: &str, row_delta: i64, col_delta: i64) -> String {
    shift_formula_a1_references_with(formula, row_delta, col_delta, false, false)
}

/// Moves relative references as sorting does: those that name a worksheet stay.
pub fn move_formula_references(formula: &str, row_delta: i64, col_delta: i64) -> String {
    shift_formula_a1_references_with(formula, row_delta, col_delta, false, true)
}

/// Moves relative references the way Excel resolves a defined name's formula at a calling cell:
/// a reference that leaves the grid wraps around it instead of becoming `#REF!`, so a name stored
/// as `A1048576` means "one row up" from every caller.
pub fn shift_formula_a1_references_wrapping(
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
                        if let Some(row) = row
                            && row > 0
                            && col > 0
                            && row <= ExcelLimits::MAX_ROW_INDEX
                            && col <= ExcelLimits::MAX_COLUMN_INDEX
                        {
                            let shifted_row = if row_absolute {
                                Some(i64::from(row))
                            } else {
                                shifted_axis_index(
                                    i64::from(row) + row_delta,
                                    ExcelLimits::MAX_ROW_INDEX,
                                    wrap,
                                )
                            };
                            let shifted_col = if column_absolute {
                                Some(i64::from(col))
                            } else {
                                shifted_axis_index(
                                    i64::from(col) + col_delta,
                                    ExcelLimits::MAX_COLUMN_INDEX,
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
        let col = column_index(&formula[letters_start..cursor])?;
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
        if row == 0 || row > ExcelLimits::MAX_ROW_INDEX {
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
                shifted_axis_index(
                    i64::from(value) + col_delta,
                    ExcelLimits::MAX_COLUMN_INDEX,
                    wrap,
                )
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
                shifted_axis_index(
                    i64::from(value) + row_delta,
                    ExcelLimits::MAX_ROW_INDEX,
                    wrap,
                )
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

#[cfg(test)]
mod tests {
    use super::shift_formula_a1_references;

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
