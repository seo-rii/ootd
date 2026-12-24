//! The text of addresses in the A1 style.

/// Writes the letters of a column. A column of zero has none.
pub fn push_column(output: &mut String, column: u32, is_absolute: bool) {
    if is_absolute {
        output.push('$');
    }
    // A `u32` has up to seven letters.
    let mut letters = [0_u8; 7];
    let mut start = letters.len();
    let mut rest = column;
    while rest > 0 {
        start -= 1;
        letters[start] = b'A' + ((rest - 1) % 26) as u8;
        rest = (rest - 1) / 26;
    }
    output.extend(letters[start..].iter().map(|letter| char::from(*letter)));
}

/// Writes the number of a row.
pub fn push_row(output: &mut String, row: u32, is_absolute: bool) {
    if is_absolute {
        output.push('$');
    }
    let mut digits = [0_u8; 10];
    let mut start = digits.len();
    let mut rest = row;
    loop {
        start -= 1;
        digits[start] = b'0' + (rest % 10) as u8;
        rest /= 10;
        if rest == 0 {
            break;
        }
    }
    output.extend(digits[start..].iter().map(|digit| char::from(*digit)));
}

/// The letters of a column.
pub fn column_letters(column: u32) -> String {
    let mut letters = String::with_capacity(3);
    push_column(&mut letters, column, false);
    letters
}

/// The address of a cell, with dollar signs where it is absolute.
pub fn cell_address(row: u32, column: u32, row_absolute: bool, column_absolute: bool) -> String {
    let mut address = String::with_capacity(12);
    push_column(&mut address, column, column_absolute);
    push_row(&mut address, row, row_absolute);
    address
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn addresses_are_written_like_in_formulas() {
        let letters = [(1, "A"), (26, "Z"), (27, "AA"), (702, "ZZ"), (703, "AAA")];
        for (column, expected) in letters {
            assert_eq!(column_letters(column), expected);
        }
        assert_eq!(column_letters(16_384), "XFD");
        assert_eq!(column_letters(u32::MAX), "MWLQKWU");
        assert_eq!(column_letters(0), "");
        assert_eq!(cell_address(1_048_576, 16_384, true, true), "$XFD$1048576");
        assert_eq!(cell_address(10, 28, true, false), "AB$10");
        assert_eq!(cell_address(u32::MAX, 1, false, false), "A4294967295");
        assert_eq!(cell_address(0, 1, false, false), "A0");
    }
}
