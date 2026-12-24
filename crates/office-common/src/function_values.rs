//! Functions that a formula gives to another function by their name.

/// Functions that can be given by their name, as in `BYROW(A1:C3,SUM)`. `LOG10` is not one of
/// them, as it is the address of a cell too.
const FUNCTION_VALUE_NAMES: [&str; 62] = [
    "ABS",
    "AND",
    "ARRAYTOTEXT",
    "AVEDEV",
    "AVERAGE",
    "AVERAGEA",
    "COLUMNS",
    "CONCAT",
    "COUNT",
    "COUNTA",
    "COUNTBLANK",
    "DEVSQ",
    "EVEN",
    "EXP",
    "FACT",
    "GCD",
    "GEOMEAN",
    "HARMEAN",
    "INT",
    "ISBLANK",
    "ISERROR",
    "ISNUMBER",
    "ISTEXT",
    "KURT",
    "LCM",
    "LEN",
    "LN",
    "LOWER",
    "MAX",
    "MAXA",
    "MEDIAN",
    "MIN",
    "MINA",
    "MOD",
    "MODE",
    "MODE.SNGL",
    "NOT",
    "ODD",
    "OR",
    "PERCENTOF",
    "POWER",
    "PRODUCT",
    "PROPER",
    "ROWS",
    "SIGN",
    "SKEW",
    "SKEW.P",
    "SQRT",
    "STDEV",
    "STDEV.P",
    "STDEV.S",
    "STDEVP",
    "SUM",
    "SUMSQ",
    "TRIM",
    "UPPER",
    "VAR",
    "VAR.P",
    "VAR.S",
    "VARP",
    "XOR",
    "YEAR",
];

/// Whether a function of this name can be given to another one by it.
pub fn is_function_value_name(name: &str) -> bool {
    FUNCTION_VALUE_NAMES
        .iter()
        .any(|function| function.eq_ignore_ascii_case(name))
}

/// The position of the argument that is a function itself, in a call with this many arguments.
pub fn function_argument_position(function: &str, arguments: usize) -> Option<usize> {
    match function.to_ascii_uppercase().as_str() {
        "BYROW" | "BYCOL" | "MAP" | "REDUCE" | "SCAN" | "MAKEARRAY" => arguments.checked_sub(1),
        "GROUPBY" => Some(2),
        "PIVOTBY" => Some(3),
        _ => None,
    }
}
