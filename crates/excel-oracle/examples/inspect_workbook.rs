//! Offline diagnostics for a single local workbook. No file is rewritten.
use std::error::Error;
use std::fs::File;
use std::io::Read;
use std::path::PathBuf;

use excel_runtime::{CalculationCell, ExcelRuntime};
use office_common::{ExcelProfile, OpenWorkbookSpec, SaveWorkbookSpec};
use serde_json::{Value, json};

const MAX_BYTES: u64 = 128 * 1024 * 1024;
const SAMPLE_LIMIT: usize = 20;

fn addresses(cells: &[CalculationCell]) -> Value {
    let sample = cells
        .iter()
        .take(SAMPLE_LIMIT)
        .map(|c| json!({"sheetId": c.sheet_id.0, "row": c.row, "column": c.column}))
        .collect::<Vec<_>>();
    json!({"count": cells.len(), "sample": sample})
}

fn inspect(input: Vec<u8>, calculate: bool, roundtrip: bool) -> Result<Value, Box<dyn Error>> {
    let mut runtime = ExcelRuntime::new();
    let profile = ExcelProfile::Excel365;
    let open = |bytes| OpenWorkbookSpec {
        bytes,
        format_hint: None,
        profile,
        read_only: false,
    };
    let book = runtime.open_workbook(open(input))?;
    let format = runtime.workbook_model(book)?.format;
    let external = runtime.workbook_external_data_access_report(book)?;
    let signed = runtime.workbook_has_digital_signature_artifacts(book)?;
    let active = runtime.workbook_has_active_content_artifacts(book)?;
    let state = runtime.workbook_state(book)?;
    let mut sheets = Vec::new();
    for sheet in state.worksheets() {
        let data = state.worksheet_data().get(&sheet.id);
        sheets.push(json!({
            "id": sheet.id.0,
            "kind": sheet.kind,
            "cells": data.map_or(0, |d| d.cells.len()),
            "formulas": data.map_or(0, |d| d.cells.values().filter(|c| c.formula.is_some()).count()),
            "dynamicArrays": data.map_or(0, |d| d.dynamic_array_formulas.len()),
        }));
    }
    let charts = state.charts().len();
    let pivot_parts = runtime
        .opaque_parts(book)?
        .iter()
        .filter(|part| part.content_type.to_ascii_lowercase().contains("pivot"))
        .count();
    let calculation = if calculate {
        let result = runtime.calculate_workbook_with_report(book)?;
        json!({
            "complete": result.is_complete(),
            "evaluated": result.evaluated.len(),
            "errors": result.errors.len(),
            "volatile": result.volatile.len(),
            "unsupported": addresses(&result.unsupported),
            "external": addresses(&result.external),
            "circular": addresses(&result.circular),
        })
    } else {
        Value::Null
    };

    let check = if roundtrip {
        // Retain diagnostics on a refusal. A signed workbook can be readable but not writable.
        let attempt = (|| -> office_common::OmResult<Value> {
            let bytes = runtime.save_workbook(
                book,
                SaveWorkbookSpec {
                    profile,
                    format,
                    lossless: true,
                },
            )?;
            let size = bytes.len();
            let reopened = runtime.open_workbook(open(bytes))?;
            let before = runtime.workbook_state(book)?;
            let after = runtime.workbook_state(reopened)?;
            let matched = before.worksheets().len() == after.worksheets().len()
                && before
                    .worksheets()
                    .iter()
                    .zip(after.worksheets())
                    .all(|(a, b)| {
                        a.name == b.name && a.kind == b.kind && a.visibility == b.visibility
                    });
            Ok(json!({"reopened": true, "sheetLayoutMatches": matched, "bytes": size}))
        })();
        attempt.unwrap_or_else(|e| json!({"reopened": false, "reason": format!("{:?}", e.code)}))
    } else {
        Value::Null
    };
    Ok(json!({
        "schema": 1, "format": format, "sheets": sheets, "charts": charts,
        "pivotPartMarkers": pivot_parts, "signed": signed, "activeContent": active,
        "externalDataKinds": external.inventory.kinds(),
        "externalAccessAttempted": external.external_access_attempted,
        "calculation": calculation, "roundtrip": check,
    }))
}

fn main() -> Result<(), Box<dyn Error>> {
    let mut calculate = false;
    let mut roundtrip = false;
    let mut path = None;
    let mut flags = true;
    let usage = "Usage: inspect_workbook [--calculate] [--roundtrip] [--] FILE";
    for arg in std::env::args_os().skip(1) {
        if flags && arg == "--calculate" {
            calculate = true;
        } else if flags && arg == "--roundtrip" {
            roundtrip = true;
        } else if flags && arg == "--" {
            flags = false;
        } else if flags && (arg == "--help" || arg == "-h") {
            println!("{usage}");
            return Ok(());
        } else if path.is_some() || (flags && arg.to_string_lossy().starts_with('-')) {
            return Err(usage.into());
        } else {
            path = Some(PathBuf::from(arg));
        }
    }
    let file = File::open(path.ok_or(usage)?)?;
    let mut input = Vec::new();
    file.take(MAX_BYTES + 1).read_to_end(&mut input)?;
    if input.len() as u64 > MAX_BYTES {
        return Err("input exceeds 128 MiB".into());
    }
    println!("{}", inspect(input, calculate, roundtrip)?);
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use office_common::{OmArray, OmValue, RangeRef, SetRangeValuesSpec};

    #[test]
    fn offline_report_distinguishes_uncomputed_and_partial_results() {
        let mut rt = ExcelRuntime::new();
        let book = rt.create_workbook().unwrap();
        let range = RangeRef::single_cell(
            rt.workbook_model(book).unwrap().id,
            rt.worksheets(book).unwrap()[0].id,
            2,
            3,
        );
        rt.set_range_formulas(SetRangeValuesSpec {
            workbook: book,
            range,
            values: OmArray::scalar(OmValue::Text("=UNSUPPORTED_DEMO(1)".into())),
        })
        .unwrap();
        let bytes = rt
            .save_workbook(
                book,
                SaveWorkbookSpec {
                    format: office_common::FileFormat::Xlsx,
                    profile: ExcelProfile::Excel365,
                    lossless: true,
                },
            )
            .unwrap();
        let basic = inspect(bytes.clone(), false, false).unwrap();
        assert_eq!(basic["sheets"][0]["formulas"], 1);
        assert!(basic["calculation"].is_null());
        assert!(basic["roundtrip"].is_null());
        let checked = inspect(bytes, true, true).unwrap();
        assert_eq!(checked["calculation"]["complete"], false);
        assert_eq!(checked["calculation"]["unsupported"]["count"], 1);
        assert_eq!(checked["calculation"]["unsupported"]["sample"][0]["row"], 2);
        assert_eq!(checked["roundtrip"]["reopened"], true);
        assert_eq!(checked["externalAccessAttempted"], false);
        assert!(!checked.to_string().contains("UNSUPPORTED_DEMO"));
    }

    #[test]
    fn malformed_workbook_does_not_produce_a_report() {
        assert!(inspect(vec![1, 2, 3], false, false).is_err());
    }
}
