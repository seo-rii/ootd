//! Which functions a formula calls, read from its text.

/// Functions whose result can change in every calculation.
pub(crate) const VOLATILE_FUNCTION_NAMES: [&str; 9] = [
    "CELL",
    "INDIRECT",
    "INFO",
    "NOW",
    "OFFSET",
    "RAND",
    "RANDARRAY",
    "RANDBETWEEN",
    "TODAY",
];

/// Functions whose result comes from outside the workbook's cells: OLAP cubes, linked data types,
/// real-time feeds, Python, and pivot table reports.
pub(crate) const PROVIDER_FUNCTION_NAMES: [&str; 14] = [
    "_FV",
    "COPILOT",
    "CUBEKPIMEMBER",
    "CUBEMEMBER",
    "CUBEMEMBERPROPERTY",
    "CUBERANKEDMEMBER",
    "CUBESET",
    "CUBESETCOUNT",
    "CUBEVALUE",
    "FIELDVALUE",
    "GETPIVOTDATA",
    "PY",
    "RTD",
    "STOCKHISTORY",
];

/// Whether a formula calls one of `names`, whatever the case and the `_xlfn.` prefixes. Text in
/// string literals is no call.
pub(crate) fn formula_calls_any(formula: &str, names: &[&str]) -> bool {
    let bytes = formula.as_bytes();
    let mut index = 0usize;
    let mut in_string = false;
    while index < bytes.len() {
        if bytes[index] == b'"' {
            // A doubled quote closes and reopens the literal.
            in_string = !in_string;
            index += 1;
            continue;
        }
        if in_string || !(bytes[index].is_ascii_alphabetic() || bytes[index] == b'_') {
            index += 1;
            continue;
        }
        let start = index;
        while index < bytes.len()
            && (bytes[index].is_ascii_alphanumeric() || matches!(bytes[index], b'_' | b'.'))
        {
            index += 1;
        }
        let mut next = index;
        while bytes.get(next).is_some_and(u8::is_ascii_whitespace) {
            next += 1;
        }
        if bytes.get(next) != Some(&b'(') {
            continue;
        }
        let name = formula[start..index].rsplit('.').next().unwrap_or_default();
        if names
            .iter()
            .any(|candidate| name.eq_ignore_ascii_case(candidate))
        {
            return true;
        }
    }
    false
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn calls_are_found_outside_string_literals() {
        for (formula, expected) in [
            ("NOW()", true),
            ("1+now ()", true),
            ("_xlfn._xlws.RANDARRAY(2)", true),
            ("\"NOW()\"&A1", false),
            ("\"a\"\"b\"&NOW()", true),
            ("NOW1()", false),
            ("Now", false),
        ] {
            assert_eq!(
                formula_calls_any(formula, &VOLATILE_FUNCTION_NAMES),
                expected,
                "{formula}"
            );
        }
        assert!(formula_calls_any(
            "_FV(A1,\"Area\")",
            &PROVIDER_FUNCTION_NAMES
        ));
    }
}
