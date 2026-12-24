use std::path::{Path, PathBuf};
use std::process::Command;

use excel_oracle::{SWEEP_STAGES, SweepStatus, probe_workbook};
use excel_runtime::ExcelRuntime;
use office_common::{ExcelProfile, FileFormat, OmValue, SaveWorkbookSpec};

/// A workbook with constants, a formula whose cached value is current, and a stale one.
fn workbook_bytes(stale: bool) -> Vec<u8> {
    let mut runtime = ExcelRuntime::new();
    let workbook = runtime.create_workbook().expect("create workbook");
    let sheet = match runtime
        .dispatch_get(workbook.0, "Sheets", &[OmValue::Number(1.0)])
        .expect("first sheet")
    {
        OmValue::Object(sheet) => sheet,
        other => panic!("expected a sheet object, found {other:?}"),
    };
    let mut set = |address: &str, member: &str, value: OmValue| {
        let range = match runtime
            .dispatch_invoke(sheet, "Range", &[OmValue::Text(address.to_string())])
            .expect("range")
        {
            OmValue::Object(range) => range,
            other => panic!("expected a range object, found {other:?}"),
        };
        runtime
            .dispatch_set(range, member, value, &[])
            .expect("set cell");
    };
    set("A1", "Value2", OmValue::Number(2.0));
    set("A3", "Value2", OmValue::Number(3.0));
    set("C4", "Formula", OmValue::Text("=A1+A3".to_string()));
    runtime
        .calculate_workbook_with_report(workbook)
        .expect("calculate");
    let bytes = runtime
        .save_workbook(
            workbook,
            SaveWorkbookSpec {
                format: FileFormat::Xlsx,
                profile: ExcelProfile::Excel365,
                lossless: true,
            },
        )
        .expect("save workbook");
    if !stale {
        return bytes;
    }
    let mut package = office_opc::OpcPackage::from_bytes(&bytes).expect("read package");
    let part = package
        .part("xl/worksheets/sheet1.xml")
        .expect("worksheet part");
    let xml = String::from_utf8(part.bytes.to_vec()).expect("worksheet XML");
    assert!(xml.contains("<v>5</v>"), "{xml}");
    package
        .replace_part_bytes(
            "xl/worksheets/sheet1.xml",
            xml.replace("<v>5</v>", "<v>7</v>").into_bytes(),
        )
        .expect("replace worksheet part");
    package.to_bytes().expect("write package")
}

fn temporary_root(name: &str) -> PathBuf {
    let root = std::env::temp_dir().join(format!("ootd-sweep-{name}-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&root);
    std::fs::create_dir_all(&root).expect("create sweep root");
    root
}

#[test]
fn probe_passes_every_stage_of_a_consistent_workbook() {
    let mut stages = Vec::new();
    probe_workbook(
        &workbook_bytes(false),
        &[],
        None,
        &[],
        |_| {},
        |stage| stages.push(stage),
    );

    assert_eq!(
        stages
            .iter()
            .map(|stage| (stage.stage.as_str(), stage.status))
            .collect::<Vec<_>>(),
        SWEEP_STAGES
            .iter()
            .map(|stage| (*stage, SweepStatus::Passed))
            .collect::<Vec<_>>(),
        "{stages:?}"
    );
    let calculation = stages[3].calculation.as_ref().expect("calculation counts");
    assert_eq!(calculation.formulas, 1);
    assert_eq!(calculation.matched, 1);
}

#[test]
fn encrypted_workbooks_are_probed_with_a_password_that_fits() {
    let encrypted = office_opc::encrypt_package(&workbook_bytes(false), "secret").expect("encrypt");
    let probe = |passwords: &[&str]| {
        let passwords = passwords.iter().map(ToString::to_string);
        let mut stages = Vec::new();
        probe_workbook(
            &encrypted,
            &passwords.collect::<Vec<_>>(),
            None,
            &[],
            |_| {},
            |stage| stages.push(stage),
        );
        stages
    };
    let refused = probe(&["other"]);
    assert_eq!(refused.len(), 1);
    assert_eq!(refused[0].status, SweepStatus::Refused);
    let stages = probe(&["other", "secret"]);
    assert_eq!(stages.len(), SWEEP_STAGES.len());
    for stage in stages {
        assert_eq!(stage.status, SweepStatus::Passed, "{stage:?}");
    }
}

#[test]
fn probe_reports_a_cached_value_the_runtime_does_not_reproduce() {
    let mut stages = Vec::new();
    probe_workbook(
        &workbook_bytes(true),
        &[],
        None,
        &[],
        |_| {},
        |stage| stages.push(stage),
    );

    let calculation = stages[3].calculation.as_ref().expect("calculation counts");
    assert_eq!(calculation.mismatched, 1);
    assert_eq!(calculation.samples[0].cell, "1!C4");
    assert_eq!(calculation.samples[0].cached, "7");
    assert_eq!(calculation.samples[0].calculated, "5");
}

fn sweep(root: &Path) -> serde_json::Value {
    let output = Command::new(env!("CARGO_BIN_EXE_excel-oracle"))
        .arg("corpus-sweep")
        .arg("--root")
        .arg(root)
        .arg("--details")
        .arg(root.join("details.jsonl"))
        .output()
        .expect("run corpus-sweep");
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    serde_json::from_slice(&output.stdout).expect("sweep summary JSON")
}

#[test]
fn sweep_counts_unreadable_files_without_stopping() {
    let root = temporary_root("counts");
    std::fs::create_dir(root.join("nested")).expect("nested directory");
    std::fs::write(root.join("nested/good.xlsx"), workbook_bytes(false)).expect("write good file");
    std::fs::write(root.join("broken.xlsx"), b"not a workbook").expect("write broken file");
    std::fs::write(root.join("ignored.txt"), b"text").expect("write other file");

    let summary = sweep(&root);

    assert_eq!(summary["files"], 2);
    assert_eq!(summary["cleanFiles"], 1);
    assert_eq!(summary["stages"]["open"]["passed"], 1);
    assert_eq!(summary["stages"]["open"]["failed"], 1);
    assert_eq!(summary["stages"]["editCells"]["passed"], 1);
    let details = std::fs::read_to_string(root.join("details.jsonl")).expect("details");
    assert_eq!(details.lines().count(), 2);
    std::fs::remove_dir_all(&root).expect("remove sweep root");
}

#[test]
fn a_probe_can_run_single_stages() {
    let mut stages = Vec::new();
    let only = ["copyWorksheets".to_string()];
    probe_workbook(
        &workbook_bytes(false),
        &[],
        None,
        &only,
        |_| {},
        |stage| stages.push(stage.stage),
    );
    assert_eq!(stages, ["open", "copyWorksheets"]);
}
