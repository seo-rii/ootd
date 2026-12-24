//! Tables of formulas and the values Excel gives them.

use super::*;

pub(super) fn number(value: f64) -> OmValue {
    OmValue::Number(value)
}

pub(super) fn text(value: &str) -> OmValue {
    OmValue::Text(value.to_string())
}

pub(super) fn logical(value: bool) -> OmValue {
    OmValue::Bool(value)
}

pub(super) fn error(value: CellError) -> OmValue {
    OmValue::from(CellValue::Error(value))
}

/// Seeds cells and formulas, calculates, and compares. A case is the member that takes the
/// formula (`Formula` or `Formula2`), the cell, the formula, and the expected value.
pub(super) fn check(seeds: &[(&str, OmValue)], cases: &[(&str, &str, &str, OmValue)]) {
    let mut runtime = ExcelRuntime::new();
    let workbook = runtime
        .open_workbook(OpenWorkbookSpec {
            bytes: synthetic_workbook_bytes(),
            format_hint: Some(FileFormat::Xlsx),
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
        .expect("open workbook");
    let sheet = expect_object_handle(
        runtime
            .dispatch_get(runtime.root_application(), "ActiveSheet", &[])
            .expect("ActiveSheet"),
    );
    let range = |runtime: &mut ExcelRuntime, address: &str| {
        expect_object_handle(
            runtime
                .dispatch_invoke(sheet, "Range", &[OmValue::Text(address.to_string())])
                .unwrap_or_else(|error| panic!("Range({address}): {error:?}")),
        )
    };
    for (address, value) in seeds {
        let cell = range(&mut runtime, address);
        // Text stays text, even where Excel would read a number.
        let value = match value {
            OmValue::Text(text) if !text.starts_with('=') && !text.is_empty() => {
                OmValue::Text(format!("'{text}"))
            }
            value => value.clone(),
        };
        runtime
            .dispatch_set(cell, "Value2", value, &[])
            .unwrap_or_else(|error| panic!("seed {address}: {error:?}"));
    }
    for (member, address, formula, _) in cases {
        let cell = range(&mut runtime, address);
        runtime
            .dispatch_set(cell, member, OmValue::Text(formula.to_string()), &[])
            .unwrap_or_else(|error| panic!("set {address} {formula}: {error:?}"));
    }
    let report = runtime
        .calculate_workbook_with_report(workbook)
        .expect("calculate");
    let mut failures = Vec::new();
    for (_, address, formula, expected) in cases {
        let cell = range(&mut runtime, address);
        let actual = runtime.dispatch_get(cell, "Value2", &[]).expect("Value2");
        let equal = match (&actual, expected) {
            (OmValue::Number(actual), OmValue::Number(expected)) => {
                (actual - expected).abs() <= expected.abs() * 1e-12
            }
            _ => &actual == expected,
        };
        if !equal {
            failures.push(format!(
                "{address} {formula}: expected {expected:?}, got {actual:?}"
            ));
        }
    }
    assert!(
        failures.is_empty(),
        "{failures:#?}\nunsupported: {:?}",
        report.unsupported
    );
}

/// `check` for ordinary formulas, each written down column `Z`.
pub(super) fn check_formulas(seeds: &[(&str, OmValue)], cases: &[(&str, OmValue)]) {
    let addresses = (1..=cases.len())
        .map(|row| format!("Z{row}"))
        .collect::<Vec<_>>();
    let cases = cases
        .iter()
        .zip(&addresses)
        .map(|((formula, expected), address)| {
            ("Formula", address.as_str(), *formula, expected.clone())
        })
        .collect::<Vec<_>>();
    check(seeds, &cases);
}
