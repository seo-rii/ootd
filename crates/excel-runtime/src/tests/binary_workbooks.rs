//! Workbooks in the binary format, which are translated when they are opened.

use super::*;
use office_common::OmResult;
use office_opc::{encrypt_package, is_encrypted_package};
use sample::{Records, numbers, sample, sample_with, words};
use std::path::PathBuf;
use tempfile::TempDir;

#[path = "../../../excel-binary/tests/sample/mod.rs"]
mod sample;

fn t(text: impl Into<String>) -> OmValue {
    OmValue::Text(text.into())
}

struct Files {
    folder: TempDir,
    runtime: ExcelRuntime,
}

impl Files {
    fn with(name: &str, bytes: &[u8]) -> Self {
        let files = Self {
            folder: TempDir::new().expect("folder"),
            runtime: ExcelRuntime::new(),
        };
        fs::write(files.path(name), bytes).expect("write");
        files
    }

    fn path(&self, name: &str) -> PathBuf {
        self.folder.path().join(name)
    }

    fn open(&mut self, name: &str) -> ObjectHandle {
        let path = t(self.path(name).to_string_lossy());
        let application = self.runtime.root_application();
        let workbooks = self.get(application, "Workbooks", &[]);
        let opened = self.runtime.dispatch_invoke(workbooks, "Open", &[path]);
        expect_object_handle(opened.expect("Open"))
    }

    fn get(&mut self, object: ObjectHandle, member: &str, args: &[OmValue]) -> ObjectHandle {
        let found = self.runtime.dispatch_get(object, member, args);
        expect_object_handle(found.expect(member))
    }

    fn value(&mut self, object: ObjectHandle, member: &str) -> OmValue {
        self.runtime
            .dispatch_get(object, member, &[])
            .expect(member)
    }

    fn cell(&mut self, workbook: ObjectHandle, sheet: &str, address: &str) -> ObjectHandle {
        let sheet = self.get(workbook, "Worksheets", &[t(sheet)]);
        let range = self.runtime.dispatch_invoke(sheet, "Range", &[t(address)]);
        expect_object_handle(range.expect("Range"))
    }

    fn save_as(
        &mut self,
        workbook: ObjectHandle,
        name: &str,
        format: OmValue,
    ) -> OmResult<OmValue> {
        let path = t(self.path(name).to_string_lossy());
        self.runtime
            .dispatch_invoke(workbook, "SaveAs", &[path, format])
    }
}

fn sample_bytes() -> Vec<u8> {
    sample().to_bytes().expect("bytes")
}

/// The workbook, with a formula in its second sheet that cannot be read.
fn sample_with_unknown_formula() -> Vec<u8> {
    let mut sheet = Records::default();
    sheet.add(129, &[]).add(145, &[]);
    sheet.add(
        0,
        &[&numbers(&[0, 0]), &words(&[300]), &[0; 3], &numbers(&[0])],
    );
    let value = 7_f64.to_le_bytes();
    let formula = [numbers(&[1]), vec![0x02], numbers(&[0])].concat();
    sheet.add(9, &[&numbers(&[0, 0]), &value, &words(&[0]), &formula]);
    sheet.add(146, &[]).add(130, &[]);
    let package = sample_with(&[("xl/worksheets/sheet2.bin", sheet.into_bytes())]);
    package.to_bytes().expect("bytes")
}

#[test]
fn cells_and_objects_are_there_after_opening() {
    let mut files = Files::with("book.xlsb", &sample_bytes());
    let workbook = files.open("book.xlsb");
    assert_eq!(files.value(workbook, "FileFormat"), OmValue::Number(50.0));
    assert_eq!(files.value(workbook, "Name"), t("book.xlsb"));
    assert_eq!(files.value(workbook, "Saved"), OmValue::Bool(true));
    let left_out = files.runtime.left_out_when_opened(WorkbookHandle(workbook));
    assert_eq!(left_out.unwrap(), Vec::<String>::new());

    for (address, formula, value) in [
        ("A2", t("Pen"), t("Pen")),
        ("B2", OmValue::Number(1.5), OmValue::Number(1.5)),
        ("C3", t("=B3*1.1"), OmValue::Number(4.4)),
        ("B5", t("=SUM(B2:B3)"), OmValue::Number(5.5)),
        ("C5", t("='Two words'!$A$1+Total"), OmValue::Number(11.0)),
    ] {
        let cell = files.cell(workbook, "Data", address);
        assert_eq!(files.value(cell, "Formula"), formula, "{address}");
        assert_eq!(files.value(cell, "Value"), value, "{address}");
    }
    let price = files.cell(workbook, "Data", "B2");
    assert_eq!(files.value(price, "NumberFormat"), t("0.00\\ \"EUR\""));
    let note = files.get(price, "Comment", &[]);
    let text = files.runtime.dispatch_invoke(note, "Text", &[]);
    assert_eq!(text.unwrap(), t("Without tax"));
    let table = files.get(price, "ListObject", &[]);
    assert_eq!(files.value(table, "Name"), t("Prices"));
}

#[test]
fn formulas_follow_new_values() {
    let mut files = Files::with("book.xlsb", &sample_bytes());
    let workbook = files.open("book.xlsb");
    let price = files.cell(workbook, "Data", "B3");
    files
        .runtime
        .dispatch_set(price, "Value", OmValue::Number(10.0), &[])
        .expect("Value");
    let application = files.runtime.root_application();
    files
        .runtime
        .dispatch_invoke(application, "Calculate", &[])
        .expect("Calculate");
    for (address, value) in [("C3", 11.0), ("B5", 11.5), ("C5", 23.0)] {
        let cell = files.cell(workbook, "Data", address);
        assert_eq!(
            files.value(cell, "Value"),
            OmValue::Number(value),
            "{address}"
        );
    }
}

#[test]
fn the_binary_file_stays_and_another_format_is_written() {
    let mut files = Files::with("book.xlsb", &sample_bytes());
    let workbook = files.open("book.xlsb");
    let error = files
        .runtime
        .dispatch_invoke(workbook, "Save", &[])
        .unwrap_err();
    assert_eq!(error.code, OmErrorCode::Unsupported);
    for (name, format) in [
        ("copy.xlsb", OmValue::Missing),
        ("copy", OmValue::Missing),
        ("copy.xlsx", OmValue::Number(50.0)),
    ] {
        let error = files.save_as(workbook, name, format).unwrap_err();
        assert_eq!(error.code, OmErrorCode::Unsupported, "{name}");
        assert!(!files.path(name).exists(), "{name}");
    }
    assert_eq!(fs::read(files.path("book.xlsb")).unwrap(), sample_bytes());

    files
        .save_as(workbook, "copy.xlsx", OmValue::Missing)
        .expect("SaveAs");
    assert_eq!(files.value(workbook, "FileFormat"), OmValue::Number(51.0));
    // From now on it is a workbook like any other.
    files
        .runtime
        .dispatch_invoke(workbook, "Save", &[])
        .expect("Save");
    files
        .runtime
        .dispatch_invoke(workbook, "Close", &[])
        .expect("Close");
    let workbook = files.open("copy.xlsx");
    assert_eq!(files.value(workbook, "FileFormat"), OmValue::Number(51.0));
    let total = files.cell(workbook, "Data", "C5");
    assert_eq!(files.value(total, "Formula"), t("='Two words'!$A$1+Total"));
}

#[test]
fn a_workbook_with_macros_can_be_wanted() {
    let mut files = Files::with("book.xlsb", &sample_bytes());
    let workbook = files.open("book.xlsb");
    files
        .save_as(workbook, "copy.xlsm", OmValue::Missing)
        .expect("SaveAs");
    assert_eq!(files.value(workbook, "FileFormat"), OmValue::Number(52.0));
}

#[test]
fn what_was_not_read_is_named_before_it_gets_lost() {
    let mut files = Files::with("book.xlsb", &sample_with_unknown_formula());
    let workbook = files.open("book.xlsb");
    let left_out = files.runtime.left_out_when_opened(WorkbookHandle(workbook));
    assert_eq!(
        left_out.unwrap(),
        ["the formula of Two words!A1: it has the token 02"]
    );
    let error = files
        .save_as(workbook, "copy.xlsx", OmValue::Missing)
        .unwrap_err();
    assert_eq!(error.code, OmErrorCode::InvalidState);
    assert!(error.message.contains("Two words!A1"), "{}", error.message);

    let application = files.runtime.root_application();
    files
        .runtime
        .dispatch_set(application, "DisplayAlerts", OmValue::Bool(false), &[])
        .expect("DisplayAlerts");
    files
        .save_as(workbook, "copy.xlsx", OmValue::Missing)
        .expect("SaveAs");
    let left_out = files.runtime.left_out_when_opened(WorkbookHandle(workbook));
    assert_eq!(left_out.unwrap(), Vec::<String>::new());
}

#[test]
fn an_encrypted_binary_workbook_needs_its_password() {
    let encrypted = encrypt_package(&sample_bytes(), "secret").expect("encrypted");
    let mut runtime = ExcelRuntime::new();
    let spec = |format_hint| OpenWorkbookSpec {
        bytes: encrypted.clone(),
        format_hint,
        read_only: false,
        profile: ExcelProfile::Excel365,
    };
    let error = runtime.open_workbook(spec(None)).unwrap_err();
    assert_eq!(error.code, OmErrorCode::PasswordRequired);
    let error = runtime.open_workbook_with_password(spec(Some(FileFormat::Xlsx)), "secret");
    assert_eq!(error.unwrap_err().code, OmErrorCode::InvalidArgument);
    let workbook = runtime
        .open_workbook_with_password(spec(Some(FileFormat::Xlsb)), "secret")
        .expect("opened");
    let saved = runtime.save_workbook(
        workbook,
        SaveWorkbookSpec {
            format: FileFormat::Xlsx,
            profile: ExcelProfile::Excel365,
            lossless: true,
        },
    );
    assert!(is_encrypted_package(&saved.expect("saved")));
}

#[test]
fn a_damaged_binary_workbook_is_not_opened() {
    let package = sample_with(&[("xl/workbook.bin", vec![0x83])]);
    let error = ExcelRuntime::new().open_workbook(OpenWorkbookSpec {
        bytes: package.to_bytes().expect("bytes"),
        format_hint: None,
        read_only: false,
        profile: ExcelProfile::Excel365,
    });
    assert_eq!(error.unwrap_err().code, OmErrorCode::Parse);
}
