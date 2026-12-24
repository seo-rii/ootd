//! Robustness sweep over real workbook files.
//!
//! The behavioral corpus in [`crate::corpus`] pins exact Excel observations. This module answers a
//! different question: how many workbooks found in the wild survive being opened, saved, edited,
//! recalculated, and structurally edited. Every file already carries evidence, because Excel stores
//! the last calculated value next to each formula, so recalculated results are compared with the
//! cached ones.

use std::collections::{BTreeMap, BTreeSet};
use std::path::{Path, PathBuf};
use std::time::{Duration, UNIX_EPOCH};

use excel_binary::OldWorkbook;
use excel_runtime::{ExcelRuntime, RuntimeClock, RuntimeEnvironment};
use office_common::{
    CellValue, ExcelProfile, FileFormat, NameScope, OmArray, OmError, OmErrorCode, OmResult,
    OmValue, OpenWorkbookSpec, RangeRef, SaveWorkbookSpec, SetRangeValuesSpec, SheetId, SheetKind,
    WorkbookHandle,
};
use office_opc::{DEFAULT_PASSWORD, EncryptedPackage};
use serde::{Deserialize, Serialize};

use crate::sha256_hex;

mod annotations;
mod changed_cells;
mod conditional_formats;
mod departed_sheets;
mod filters;
mod formats;
mod moved_references;
mod new_pivot_tables;
mod pivot_tables;
mod presentation;
mod shared_formulas;
mod sheet_copies;
mod shown_cells;
mod signatures;
mod sizes;
mod tables;
mod validations;

const MAX_SAMPLES: usize = 40;
const SEEDS: [u64; 2] = [1, 2];

/// How far one probe stage got with a file.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SweepStatus {
    Passed,
    /// The runtime reported a deliberate capability boundary (`Unsupported` and its relatives).
    Refused,
    /// A parse, state, or fidelity failure.
    Failed,
    /// The probe process died; recorded by the parent sweep process.
    Crashed,
    /// The probe process exceeded its time budget; recorded by the parent sweep process.
    TimedOut,
}

/// The outcome of one stage for one file.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SweepStage {
    pub stage: String,
    pub status: SweepStatus,
    /// Why the stage did not pass, or which of its edits were refused.
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub message: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub calculation: Option<SweepCalculation>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub fit: Option<SweepFit>,
    #[serde(default)]
    pub millis: u64,
}

/// The sizes that this runtime fits next to those that Excel fitted.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SweepFit {
    pub columns: usize,
    /// At most two pixels wider or narrower.
    pub close_columns: usize,
    /// More than a character narrower, so that text may be cut off.
    pub narrow_columns: usize,
    pub rows: usize,
    /// At most two pixels higher or lower.
    pub close_rows: usize,
    /// Lower by most of a line or more.
    pub low_rows: usize,
}

/// Recalculated formula results compared with the values the file was saved with.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SweepCalculation {
    pub formulas: usize,
    pub matched: usize,
    pub mismatched: usize,
    /// Formula cells saved without a cached value.
    pub uncached: usize,
    /// Results that depend on the clock or on random numbers.
    pub unstable: usize,
    pub unsupported: usize,
    pub external: usize,
    pub circular: usize,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub samples: Vec<SweepFormulaSample>,
}

/// One formula the runtime did not reproduce.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SweepFormulaSample {
    pub kind: String,
    pub cell: String,
    pub formula: String,
    pub cached: String,
    pub calculated: String,
}

/// Everything the sweep learned about one file.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SweepFile {
    pub path: String,
    pub sha256: String,
    pub bytes: usize,
    pub producer: String,
    pub stages: Vec<SweepStage>,
}

/// The stages in the order a probe runs them.
pub const SWEEP_STAGES: [&str; 27] = [
    "open",
    "saveUnchanged",
    "editCells",
    "calculate",
    "recalculate",
    "insertRow",
    "deleteColumn",
    "formatCells",
    "copyCells",
    "editSharedFormulas",
    "editTables",
    "filterAndSort",
    "validateCells",
    "formatConditionally",
    "moveReferences",
    "annotateCells",
    "presentDifferently",
    "copyWorksheets",
    "copyToNewWorkbook",
    "moveToNewWorkbook",
    "movePivotTables",
    "refreshPivotTables",
    "changePivotTables",
    "makePivotTables",
    "takeShownCells",
    "fitSizes",
    "removeSignatures",
];

struct Failure {
    status: SweepStatus,
    message: String,
}

impl From<OmError> for Failure {
    fn from(error: OmError) -> Self {
        let status = match error.code {
            OmErrorCode::Unsupported
            | OmErrorCode::EncryptedWorkbookUnsupported
            | OmErrorCode::PasswordRequired
            | OmErrorCode::SignedPackageMutationUnsupported
            | OmErrorCode::ActiveContentConversionUnsupported
            | OmErrorCode::ActiveContentPolicyRefused
            | OmErrorCode::ExternalDataPolicyRefused => SweepStatus::Refused,
            _ => SweepStatus::Failed,
        };
        Self {
            status,
            message: format!("{:?}: {}", error.code, error.message),
        }
    }
}

fn failed(message: impl Into<String>) -> Failure {
    Failure {
        status: SweepStatus::Failed,
        message: message.into(),
    }
}

/// Runs every stage on one workbook and reports each as soon as it finishes, so a caller that
/// runs the probe in a child process keeps the finished stages when a later one crashes.
///
/// Saved outputs are written below `output_dir` when it is given, for verification by another
/// spreadsheet application.
///
/// An encrypted workbook is opened with the first of the passwords that fits. All stages after the
/// first two work with the package in it.
///
/// With names in `only`, the other stages after the first one are left out.
pub fn probe_workbook(
    bytes: &[u8],
    passwords: &[String],
    output_dir: Option<&Path>,
    only: &[String],
    mut on_producer: impl FnMut(&str),
    mut on_stage: impl FnMut(SweepStage),
) {
    let mut run = |stage: &str, probe: &mut dyn FnMut() -> Result<Probe, Failure>| -> bool {
        if stage != "open" && !only.is_empty() && !only.iter().any(|name| name == stage) {
            return true;
        }
        let started = std::time::Instant::now();
        let (status, message, calculation, fit) = match probe() {
            Ok(probe) => {
                if let (Some(directory), Some(output)) = (output_dir, &probe.output) {
                    let path = directory.join(format!("{stage}.xlsx"));
                    if let Err(error) = std::fs::write(&path, output) {
                        eprintln!("excel-oracle: cannot write {}: {error}", path.display());
                    }
                }
                (
                    SweepStatus::Passed,
                    probe.refusals.join("\n"),
                    probe.calculation,
                    probe.fit,
                )
            }
            Err(failure) => (failure.status, failure.message, None, None),
        };
        on_stage(SweepStage {
            stage: stage.to_string(),
            status,
            message,
            calculation,
            fit,
            millis: u64::try_from(started.elapsed().as_millis()).unwrap_or(u64::MAX),
        });
        status == SweepStatus::Passed
    };

    let mut secret = None;
    let opened = run("open", &mut || {
        secret = decrypted(bytes, passwords)?;
        let (runtime, workbook) = match &secret {
            Some((_, password)) => open_with_password(bytes, password)?,
            None => open(bytes)?,
        };
        on_producer(&producer(&runtime, workbook)?);
        // Workbooks in the binary formats can have something that is not translated.
        Ok(Probe {
            refusals: runtime.left_out_when_opened(workbook)?.to_vec(),
            ..Probe::default()
        })
    });
    if !opened {
        return;
    }
    if let Some((_, password)) = &secret {
        run("saveUnchanged", &mut || {
            save_encrypted_unchanged(bytes, password)
        });
    } else {
        run("saveUnchanged", &mut || save_unchanged(bytes));
    }
    let bytes = secret.as_ref().map_or(bytes, |(package, _)| package);
    run("editCells", &mut || edit_cells(bytes));
    run("calculate", &mut || calculate(bytes));
    run("recalculate", &mut || changed_cells::recalculate(bytes));
    run("insertRow", &mut || {
        structural_edit(bytes, "Rows", "Insert")
    });
    run("deleteColumn", &mut || {
        structural_edit(bytes, "Columns", "Delete")
    });
    run("formatCells", &mut || formats::format_cells(bytes));
    run("copyCells", &mut || formats::copy_cells(bytes));
    run("editSharedFormulas", &mut || {
        shared_formulas::edit_shared_formulas(bytes)
    });
    run("editTables", &mut || tables::edit_tables(bytes));
    run("filterAndSort", &mut || filters::filter_and_sort(bytes));
    run("validateCells", &mut || validations::validate_cells(bytes));
    run("formatConditionally", &mut || {
        conditional_formats::format_conditionally(bytes)
    });
    run("moveReferences", &mut || {
        moved_references::move_references(bytes)
    });
    run("annotateCells", &mut || annotations::annotate_cells(bytes));
    run("presentDifferently", &mut || {
        presentation::present_differently(bytes)
    });
    run("copyWorksheets", &mut || {
        sheet_copies::copy_worksheets(bytes)
    });
    run("copyToNewWorkbook", &mut || {
        departed_sheets::copy_to_new_workbook(bytes)
    });
    run("moveToNewWorkbook", &mut || {
        departed_sheets::move_to_new_workbook(bytes)
    });
    run("movePivotTables", &mut || {
        pivot_tables::move_pivot_tables(bytes)
    });
    run("refreshPivotTables", &mut || {
        pivot_tables::refresh_pivot_tables(bytes)
    });
    run("changePivotTables", &mut || {
        pivot_tables::change_pivot_tables(bytes)
    });
    run("makePivotTables", &mut || {
        new_pivot_tables::make_pivot_tables(bytes)
    });
    run("takeShownCells", &mut || {
        shown_cells::take_shown_cells(bytes)
    });
    run("fitSizes", &mut || sizes::fit_sizes(bytes));
    run("removeSignatures", &mut || {
        signatures::remove_signatures(bytes)
    });
}

#[derive(Default)]
struct Probe {
    output: Option<Vec<u8>>,
    calculation: Option<SweepCalculation>,
    fit: Option<SweepFit>,
    /// The edits of a passed stage that the runtime refused, each time without a trace.
    refusals: Vec<String>,
}

fn open(bytes: &[u8]) -> OmResult<(ExcelRuntime, WorkbookHandle)> {
    open_with_password(bytes, "")
}

fn open_with_password(bytes: &[u8], password: &str) -> OmResult<(ExcelRuntime, WorkbookHandle)> {
    let mut runtime = ExcelRuntime::new();
    let spec = OpenWorkbookSpec {
        bytes: bytes.to_vec(),
        format_hint: None,
        profile: ExcelProfile::Excel365,
        read_only: false,
    };
    let workbook = runtime.open_workbook_with_password(spec, password)?;
    // What was not read is known from the first stage, and must not keep the others from saving.
    let application = runtime.root_application();
    runtime.dispatch_set(application, "DisplayAlerts", OmValue::Bool(false), &[])?;
    Ok((runtime, workbook))
}

/// The package in an encrypted workbook and the password that opens it.
fn decrypted(bytes: &[u8], passwords: &[String]) -> OmResult<Option<(Vec<u8>, String)>> {
    let mut known = std::iter::once(DEFAULT_PASSWORD).chain(passwords.iter().map(String::as_str));
    if let Some(mut workbook) = OldWorkbook::read(bytes)? {
        if !workbook.is_encrypted() {
            return Ok(None);
        }
        // The other stages get what is in it in the XML format.
        for password in known {
            if workbook.decrypt(password)? {
                let package = workbook.convert()?.package.to_bytes()?;
                return Ok(Some((package, password.to_string())));
            }
        }
        return Err(no_password_fits());
    }
    let Some(encrypted) = EncryptedPackage::read(bytes)? else {
        return Ok(None);
    };
    let fitting = known.find_map(|password| match encrypted.decrypt(password) {
        Ok(package) => package.map(|package| Ok((package, password.to_string()))),
        Err(error) => Some(Err(error)),
    });
    fitting.ok_or_else(no_password_fits)?.map(Some)
}

fn no_password_fits() -> OmError {
    let message = "the workbook is encrypted, and no given password fits";
    OmError::new(OmErrorCode::PasswordRequired, message)
}

fn save(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> OmResult<Vec<u8>> {
    let format: FileFormat = runtime.workbook_model(workbook)?.format;
    runtime.save_workbook(
        workbook,
        SaveWorkbookSpec {
            format,
            profile: ExcelProfile::Excel365,
            lossless: true,
        },
    )
}

/// Opens a saved workbook, whose names must be those that were saved.
fn reopen(
    bytes: &[u8],
    saved: &ExcelRuntime,
    workbook: WorkbookHandle,
) -> Result<(ExcelRuntime, WorkbookHandle), Failure> {
    let (reopened, reopened_workbook) =
        open(bytes).map_err(|error| failed(format!("reopen: {}", error.message)))?;
    let (expected, found) = (
        names(saved, workbook)?,
        names(&reopened, reopened_workbook)?,
    );
    if let Some(name) = expected.symmetric_difference(&found).next() {
        return Err(failed(format!("a defined name changed: {name:?}")));
    }
    if let Some(uri) = reopened
        .opaque_parts(reopened_workbook)?
        .iter()
        .find(|part| part.uri.ends_with(".xml") && has_torn_error(&part.bytes))
        .map(|part| &part.uri)
    {
        return Err(failed(format!("a reference error was torn apart in {uri}")));
    }
    Ok((reopened, reopened_workbook))
}

/// Whether `#REF!` was taken for a spill range, as in `ANCHORARRAY(Sheet1!)REF!`. The codec reads
/// that as what it was, so that the reopened workbook does not show it.
fn has_torn_error(xml: &[u8]) -> bool {
    [b"!)REF!".as_slice(), b":)REF!", b"ANCHORARRAY(REF!"]
        .iter()
        .any(|torn| xml.windows(torn.len()).any(|window| window == *torn))
}

/// Every defined name with the sheet it belongs to and what it refers to.
fn names(
    runtime: &ExcelRuntime,
    workbook: WorkbookHandle,
) -> OmResult<BTreeSet<(Option<usize>, String, String)>> {
    let state = runtime.workbook_state(workbook)?;
    let names = state.defined_names.iter().map(|name| {
        let sheet = match name.scope {
            NameScope::Workbook => None,
            NameScope::Worksheet(id) => state.worksheets().iter().position(|sheet| sheet.id == id),
        };
        (
            sheet,
            name.display_name.clone(),
            name.refers_to.text.clone(),
        )
    });
    Ok(names.collect())
}

fn part_text(runtime: &ExcelRuntime, workbook: WorkbookHandle, uri: &str) -> OmResult<String> {
    Ok(runtime
        .opaque_parts(workbook)?
        .iter()
        .find(|part| part.uri.eq_ignore_ascii_case(uri))
        .map(|part| String::from_utf8_lossy(&part.bytes).into_owned())
        .unwrap_or_default())
}

fn element_text<'a>(xml: &'a str, name: &str) -> Option<&'a str> {
    let start = xml.find(&format!("<{name}"))?;
    let content = start + xml[start..].find('>')? + 1;
    let end = content + xml[content..].find("</")?;
    Some(xml[content..end].trim())
}

fn producer(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> OmResult<String> {
    let app = part_text(runtime, workbook, "/docProps/app.xml")?;
    let name = element_text(&app, "Application").unwrap_or("unknown");
    Ok(match element_text(&app, "AppVersion") {
        Some(version) => format!("{name} {version}"),
        None => name.to_string(),
    })
}

/// The saved modification time, so `TODAY` and `NOW` observe roughly the day the cached values
/// were calculated.
fn saved_at(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> OmResult<Option<u64>> {
    let core = part_text(runtime, workbook, "/docProps/core.xml")?;
    Ok(element_text(&core, "dcterms:modified").and_then(unix_seconds))
}

fn unix_seconds(text: &str) -> Option<u64> {
    let number = |range: std::ops::Range<usize>| text.get(range)?.parse::<i64>().ok();
    let (year, month, day) = (number(0..4)?, number(5..7)?, number(8..10)?);
    let (hour, minute, second) = (number(11..13)?, number(14..16)?, number(17..19)?);
    // Days from the civil date, counting years from March.
    let shifted_year = if month <= 2 { year - 1 } else { year };
    let era = shifted_year.div_euclid(400);
    let year_of_era = shifted_year.rem_euclid(400);
    let day_of_year = (153 * ((month + 9) % 12) + 2) / 5 + day - 1;
    let day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    let days = era * 146_097 + day_of_era - 719_468;
    u64::try_from(days * 86_400 + hour * 3_600 + minute * 60 + second).ok()
}

type Cells = BTreeMap<(usize, u32, u32), (CellValue, Option<String>)>;

/// Every non-empty cell by sheet position, row, and column.
fn cells(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> OmResult<Cells> {
    let state = runtime.workbook_state(workbook)?;
    let mut cells = Cells::new();
    for (index, sheet) in state.worksheets().iter().enumerate() {
        if sheet.kind != SheetKind::Worksheet {
            continue;
        }
        for (&(row, column), cell) in &state.worksheet_data_for_sheet(sheet.id)?.cells {
            let formula = cell.formula.as_ref().map(|formula| formula.text.clone());
            // A rewrite may move rich text from the shared table into the cell, so its display
            // text is what has to survive.
            let value = match &cell.value {
                CellValue::RichText(text) => CellValue::Text(text.as_str().to_string()),
                value => value.clone(),
            };
            if formula.is_some() || value != CellValue::Blank {
                cells.insert((index, row, column), (value, formula));
            }
        }
    }
    Ok(cells)
}

fn parts(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> OmResult<BTreeMap<String, String>> {
    Ok(runtime
        .opaque_parts(workbook)?
        .iter()
        .map(|part| (part.uri.clone(), sha256_hex(&part.bytes)))
        .collect())
}

fn changed_parts(
    before: &BTreeMap<String, String>,
    after: &BTreeMap<String, String>,
) -> Vec<String> {
    before
        .keys()
        .chain(after.keys())
        .filter(|uri| before.get(*uri) != after.get(*uri))
        .cloned()
        .collect::<BTreeSet<_>>()
        .into_iter()
        .collect()
}

fn a1(row: u32, column: u32) -> String {
    let mut letters = Vec::new();
    let mut rest = column;
    while rest > 0 {
        letters.push(b'A' + u8::try_from((rest - 1) % 26).unwrap_or(0));
        rest = (rest - 1) / 26;
    }
    letters.reverse();
    format!("{}{row}", String::from_utf8_lossy(&letters))
}

fn first_difference(expected: &Cells, actual: &Cells) -> Option<String> {
    expected
        .keys()
        .chain(actual.keys())
        .find(|key| expected.get(*key) != actual.get(*key))
        .map(|key| {
            format!(
                "sheet {} cell {}: expected {:?}, found {:?}",
                key.0 + 1,
                a1(key.1, key.2),
                expected.get(key),
                actual.get(key)
            )
        })
}

fn save_unchanged(bytes: &[u8]) -> Result<Probe, Failure> {
    let (runtime, workbook) = open(bytes)?;
    let output = save(&runtime, workbook)?;
    require_same_content(&runtime, workbook, &output)?;
    Ok(Probe {
        output: Some(output),
        ..Probe::default()
    })
}

/// Requires that a saved package has the cells and parts of the workbook.
fn require_same_content(
    runtime: &ExcelRuntime,
    workbook: WorkbookHandle,
    saved: &[u8],
) -> Result<(), Failure> {
    let (reopened, reopened_workbook) = reopen(saved, runtime, workbook)?;
    if let Some(difference) = first_difference(
        &cells(runtime, workbook)?,
        &cells(&reopened, reopened_workbook)?,
    ) {
        return Err(failed(format!("cells changed: {difference}")));
    }
    let changed = changed_parts(
        &parts(runtime, workbook)?,
        &parts(&reopened, reopened_workbook)?,
    );
    if !changed.is_empty() {
        return Err(failed(format!("parts changed: {}", changed.join(", "))));
    }
    Ok(())
}

/// Requires that an encrypted workbook stays encrypted with its password, and that what is in it
/// stays as it is.
fn save_encrypted_unchanged(bytes: &[u8], password: &str) -> Result<Probe, Failure> {
    let (runtime, workbook) = open_with_password(bytes, password)?;
    let output = save(&runtime, workbook)?;
    let saved = EncryptedPackage::read(&output)?
        .ok_or_else(|| failed("the workbook is no longer encrypted"))?
        .decrypt(password)?
        .ok_or_else(|| failed("the password of the workbook changed"))?;
    require_same_content(&runtime, workbook, &saved)?;
    Ok(Probe {
        output: Some(output),
        ..Probe::default()
    })
}

/// Writes one new cell below the used range and overwrites the first constant cell, then requires
/// that nothing else in the workbook moved.
fn edit_cells(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let before_parts = parts(&runtime, workbook)?;
    let mut expected = cells(&runtime, workbook)?;
    let state = runtime.workbook_state(workbook)?;
    let Some((index, sheet_id, part_uri)) = first_worksheet(&runtime, workbook)? else {
        return Ok(Probe::default());
    };
    let workbook_id = state.model().id;
    let sheet = state.worksheet_data_for_sheet(sheet_id)?;
    let last_row = sheet.cells.keys().map(|key| key.0).max().unwrap_or(0);
    let mut edits = Vec::new();
    if last_row < 1_048_570 {
        edits.push(((last_row + 2, 1), 1234.5));
    }
    // A table follows its header and totals cells, and a number in a header turns into text.
    let is_table_edge = |key: (u32, u32)| {
        let mut tables = sheet.structural_owners.tables.iter();
        tables.any(|table| {
            let mut edges = [table.header_range(), table.totals_range()]
                .into_iter()
                .flatten();
            edges.any(|edge| edge.contains(key.0, key.1))
        })
    };
    let grouped = |key: (u32, u32)| {
        sheet
            .formula_groups
            .iter()
            .any(|(&anchor, group)| group.owns(anchor, key))
            || sheet.spill_ranges.values().any(|range| {
                (range.row_first..=range.row_last).contains(&key.0)
                    && (range.col_first..=range.col_last).contains(&key.1)
            })
    };
    edits.extend(
        sheet
            .cells
            .iter()
            .find(|&(&key, cell)| {
                cell.formula.is_none()
                    && cell.value != CellValue::Blank
                    && !grouped(key)
                    && !is_table_edge(key)
            })
            .map(|(&key, _)| (key, 5432.25)),
    );
    for &((row, column), value) in &edits {
        runtime.set_range_values(SetRangeValuesSpec {
            workbook,
            range: RangeRef::single_cell(workbook_id, sheet_id, row, column),
            values: OmArray::new(1, 1, vec![OmValue::Number(value)])?,
        })?;
        expected.insert((index, row, column), (CellValue::Number(value), None));
    }
    let output = save(&runtime, workbook)?;
    let (reopened, reopened_workbook) = reopen(&output, &runtime, workbook)?;
    if let Some(difference) = first_difference(&expected, &cells(&reopened, reopened_workbook)?) {
        return Err(failed(format!("cells changed: {difference}")));
    }
    let unexpected = changed_parts(&before_parts, &parts(&reopened, reopened_workbook)?)
        .into_iter()
        .filter(|uri| {
            let lower = uri.to_ascii_lowercase();
            !(Some(lower.trim_start_matches('/')) == part_uri.as_deref()
                || lower == "/[content_types].xml"
                || lower.contains("workbook")
                || lower.ends_with("calcchain.xml"))
        })
        .collect::<Vec<_>>();
    if !unexpected.is_empty() {
        return Err(failed(format!("parts changed: {}", unexpected.join(", "))));
    }
    Ok(Probe {
        output: Some(output),
        ..Probe::default()
    })
}

fn first_worksheet(
    runtime: &ExcelRuntime,
    workbook: WorkbookHandle,
) -> OmResult<Option<(usize, SheetId, Option<String>)>> {
    Ok(runtime
        .worksheets(workbook)?
        .iter()
        .enumerate()
        .find(|(_, sheet)| sheet.kind == SheetKind::Worksheet)
        .map(|(index, sheet)| {
            (
                index,
                sheet.id,
                sheet
                    .part_uri
                    .as_ref()
                    .map(|uri| uri.trim_start_matches('/').to_ascii_lowercase()),
            )
        }))
}

fn numbers_match(left: f64, right: f64) -> bool {
    let difference = (left - right).abs();
    difference <= 1e-9 || difference <= 1e-9 * left.abs().max(right.abs())
}

fn values_match(cached: &CellValue, calculated: &CellValue) -> bool {
    match (cached, calculated) {
        (CellValue::Number(cached), CellValue::Number(calculated)) => {
            numbers_match(*cached, *calculated)
        }
        // A formula never returns blank; Excel caches a reference to a blank cell as zero and an
        // empty result as an empty string.
        (CellValue::Text(text), CellValue::Blank) => text.is_empty(),
        _ => cached == calculated,
    }
}

fn describe(value: &CellValue) -> String {
    match value {
        CellValue::Blank => "blank".to_string(),
        CellValue::Bool(value) => value.to_string().to_ascii_uppercase(),
        CellValue::Number(value) => value.to_string(),
        CellValue::Error(error) => error.as_lexical_str().to_string(),
        CellValue::Text(text) => format!("{text:?}"),
        other => format!("{other:?}"),
    }
}

fn calculate(bytes: &[u8]) -> Result<Probe, Failure> {
    let (source, source_workbook) = open(bytes)?;
    let cached = cells(&source, source_workbook)?;
    let saved_at = saved_at(&source, source_workbook)?.unwrap_or(1_500_000_000);

    let mut results = Vec::new();
    let mut unresolved = BTreeMap::new();
    let mut output = None;
    for seed in SEEDS {
        let (mut runtime, workbook) = open(bytes)?;
        runtime.set_environment(RuntimeEnvironment {
            // The second pass runs on another day, so clock-dependent results differ as well.
            clock: RuntimeClock::Fixed(
                UNIX_EPOCH + Duration::from_secs(saved_at + (seed - 1) * 40 * 86_400),
            ),
            random_seed: Some(seed),
            ..RuntimeEnvironment::default()
        });
        let report = runtime.calculate_workbook_with_report(workbook)?;
        if seed == SEEDS[0] {
            let sheet_positions = runtime
                .worksheets(workbook)?
                .iter()
                .enumerate()
                .map(|(index, sheet)| (sheet.id, index))
                .collect::<BTreeMap<_, _>>();
            for (kind, cells) in [
                ("unsupported", &report.unsupported),
                ("external", &report.external),
                ("circular", &report.circular),
            ] {
                for cell in cells {
                    if let Some(&sheet) = sheet_positions.get(&cell.sheet_id) {
                        unresolved.insert((sheet, cell.row, cell.column), kind);
                    }
                }
            }
            let bytes = save(&runtime, workbook)
                .map_err(|error| failed(format!("save calculated: {}", error.message)))?;
            reopen(&bytes, &runtime, workbook)?;
            output = Some(bytes);
        }
        results.push(cells(&runtime, workbook)?);
    }

    let mut summary = SweepCalculation::default();
    for (key, (cached_value, formula)) in &cached {
        let Some(formula) = formula else { continue };
        summary.formulas += 1;
        let calculated = results[0].get(key).map(|cell| &cell.0);
        let calculated = calculated.unwrap_or(&CellValue::Blank);
        let kind = match unresolved.get(key).copied() {
            Some("external") => {
                summary.external += 1;
                continue;
            }
            Some("unsupported") => {
                summary.unsupported += 1;
                "unsupported"
            }
            Some(_) => {
                summary.circular += 1;
                "circular"
            }
            None if results[1].get(key) != results[0].get(key) => {
                summary.unstable += 1;
                continue;
            }
            None if *cached_value == CellValue::Blank => {
                summary.uncached += 1;
                continue;
            }
            None if values_match(cached_value, calculated) => {
                summary.matched += 1;
                continue;
            }
            None => {
                summary.mismatched += 1;
                "mismatched"
            }
        };
        if summary.samples.len() < MAX_SAMPLES {
            summary.samples.push(SweepFormulaSample {
                kind: kind.to_string(),
                cell: format!("{}!{}", key.0 + 1, a1(key.1, key.2)),
                formula: formula.clone(),
                cached: describe(cached_value),
                calculated: describe(calculated),
            });
        }
    }
    Ok(Probe {
        output,
        calculation: Some(summary),
        ..Probe::default()
    })
}

/// Inserts or deletes the second row or column of the first worksheet and reopens the result.
fn structural_edit(bytes: &[u8], axis: &str, method: &str) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let Some((index, _, _)) = first_worksheet(&runtime, workbook)? else {
        return Ok(Probe::default());
    };
    let before = cells(&runtime, workbook)?;
    let position = OmValue::Number((index + 1) as f64);
    let sheet = match runtime.dispatch_get(workbook.0, "Sheets", &[position])? {
        OmValue::Object(sheet) => sheet,
        other => return Err(failed(format!("Sheets returned {other:?}"))),
    };
    let range = match runtime.dispatch_get(sheet, axis, &[OmValue::Number(2.0)])? {
        OmValue::Object(range) => range,
        other => return Err(failed(format!("{axis} returned {other:?}"))),
    };
    runtime.dispatch_invoke(range, method, &[])?;
    let edited = cells(&runtime, workbook)?;
    let output = save(&runtime, workbook)
        .map_err(|error| failed(format!("save: {:?}: {}", error.code, error.message)))?;
    let (reopened, reopened_workbook) = reopen(&output, &runtime, workbook)?;
    if let Some(difference) = first_difference(&edited, &cells(&reopened, reopened_workbook)?) {
        return Err(failed(format!("cells changed: {difference}")));
    }
    let deleted = |key: &&(usize, u32, u32)| key.0 == index && method == "Delete" && key.2 == 2;
    // Calculated columns of tables fill the new row.
    let filled = |key: &&(usize, u32, u32)| {
        key.0 == index && method == "Insert" && key.1 == 2 && edited[key].1.is_some()
    };
    let kept =
        before.len() - before.keys().filter(deleted).count() + edited.keys().filter(filled).count();
    if edited.len() != kept {
        return Err(failed(format!(
            "expected {kept} cells after {axis}.{method}, found {}",
            edited.len()
        )));
    }
    Ok(Probe {
        output: Some(output),
        ..Probe::default()
    })
}

/// Every workbook file below `roots`, largest first so one slow file cannot trail a sweep.
pub fn discover_workbooks(roots: &[PathBuf]) -> std::io::Result<Vec<PathBuf>> {
    let mut files = Vec::new();
    let mut pending = roots.to_vec();
    while let Some(path) = pending.pop() {
        let metadata = std::fs::symlink_metadata(&path)?;
        if metadata.is_dir() {
            for entry in std::fs::read_dir(&path)? {
                pending.push(entry?.path());
            }
        } else if metadata.is_file()
            && path.extension().is_some_and(|extension| {
                ["xlsx", "xlsm", "xltx", "xltm", "xlsb", "xls", "xlt"]
                    .iter()
                    .any(|known| extension.eq_ignore_ascii_case(known))
            })
        {
            files.push((std::cmp::Reverse(metadata.len()), path));
        }
    }
    files.sort();
    Ok(files.into_iter().map(|(_, path)| path).collect())
}

/// Counts for one stage across a sweep.
#[derive(Debug, Clone, Default, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SweepStageSummary {
    pub files: usize,
    pub passed: usize,
    pub refused: usize,
    pub failed: usize,
    pub crashed: usize,
    pub timed_out: usize,
    /// Normalized messages and how many files reported each, most frequent first.
    pub reasons: Vec<(usize, String)>,
}

/// The whole sweep in numbers.
#[derive(Debug, Clone, Default, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SweepSummary {
    pub files: usize,
    /// Files whose every stage passed and whose every comparable formula matched its cached value.
    pub clean_files: usize,
    pub stages: BTreeMap<String, SweepStageSummary>,
    pub calculation: SweepCalculation,
    pub fit: SweepFit,
}

/// Collapses numbers so equal causes group together.
fn normalize_reason(message: &str) -> String {
    let mut normalized = String::new();
    let mut in_digits = false;
    for ch in message.chars().take(240) {
        if ch.is_ascii_digit() {
            if !in_digits {
                normalized.push('#');
            }
            in_digits = true;
        } else {
            in_digits = false;
            normalized.push(ch);
        }
    }
    normalized
}

/// `stages` is how many stages a file has to pass.
pub fn summarize_sweep(files: &[SweepFile], stages: usize) -> SweepSummary {
    let mut summary = SweepSummary {
        files: files.len(),
        ..SweepSummary::default()
    };
    let mut reasons = BTreeMap::<&str, BTreeMap<String, usize>>::new();
    for file in files {
        let mut clean = file.stages.len() == stages;
        for stage in &file.stages {
            let counts = summary.stages.entry(stage.stage.clone()).or_default();
            counts.files += 1;
            match stage.status {
                SweepStatus::Passed => counts.passed += 1,
                SweepStatus::Refused => counts.refused += 1,
                SweepStatus::Failed => counts.failed += 1,
                SweepStatus::Crashed => counts.crashed += 1,
                SweepStatus::TimedOut => counts.timed_out += 1,
            }
            if stage.status != SweepStatus::Passed {
                clean = false;
                *reasons
                    .entry(stage.stage.as_str())
                    .or_default()
                    .entry(normalize_reason(&stage.message))
                    .or_default() += 1;
            }
            if let Some(calculation) = &stage.calculation {
                clean &=
                    calculation.mismatched + calculation.unsupported + calculation.circular == 0;
                let total = &mut summary.calculation;
                total.formulas += calculation.formulas;
                total.matched += calculation.matched;
                total.mismatched += calculation.mismatched;
                total.uncached += calculation.uncached;
                total.unstable += calculation.unstable;
                total.unsupported += calculation.unsupported;
                total.external += calculation.external;
                total.circular += calculation.circular;
            }
            if let Some(fit) = &stage.fit {
                let total = &mut summary.fit;
                total.columns += fit.columns;
                total.close_columns += fit.close_columns;
                total.narrow_columns += fit.narrow_columns;
                total.rows += fit.rows;
                total.close_rows += fit.close_rows;
                total.low_rows += fit.low_rows;
            }
        }
        summary.clean_files += usize::from(clean);
    }
    for (stage, reasons) in reasons {
        let mut reasons = reasons
            .into_iter()
            .map(|(reason, count)| (count, reason))
            .collect::<Vec<_>>();
        reasons.sort_by(|left, right| right.0.cmp(&left.0).then_with(|| left.1.cmp(&right.1)));
        if let Some(counts) = summary.stages.get_mut(stage) {
            counts.reasons = reasons;
        }
    }
    summary
}
