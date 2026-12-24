//! Workbooks in the binary formats, which are translated when they are opened.

use super::*;
use office_common::OmResult;
use office_opc::{encrypt_package, is_encrypted_package};
use old_sample::OldSample;
use sample::{Records, numbers, sample, sample_with, words};
use std::path::PathBuf;
use tempfile::TempDir;

#[path = "../../../excel-binary/tests/sample/mod.rs"]
mod sample;

#[path = "../../../excel-binary/tests/old_sample/mod.rs"]
mod old_sample;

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

/// The workbook in both formats: a name for its file, its bytes, and what `FileFormat` is.
fn samples() -> [(&'static str, Vec<u8>, f64); 2] {
    [
        ("book.xlsb", sample_bytes(), 50.0),
        ("book.xls", OldSample::default().file(), 56.0),
    ]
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
    for (name, bytes, format) in samples() {
        cells_and_objects_are_there(name, &bytes, format);
    }
}

fn cells_and_objects_are_there(name: &str, bytes: &[u8], format: f64) {
    let mut files = Files::with(name, bytes);
    let workbook = files.open(name);
    assert_eq!(files.value(workbook, "FileFormat"), OmValue::Number(format));
    assert_eq!(files.value(workbook, "Name"), t(name));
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
    // Excel 2003 had no tables with a name.
    if format == 50.0 {
        let table = files.get(price, "ListObject", &[]);
        assert_eq!(files.value(table, "Name"), t("Prices"));
    }
}

#[test]
fn formulas_follow_new_values() {
    for (name, bytes, _) in samples() {
        formulas_follow(name, &bytes);
    }
}

fn formulas_follow(name: &str, bytes: &[u8]) {
    let mut files = Files::with(name, bytes);
    let workbook = files.open(name);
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
    for (name, bytes, format) in samples() {
        another_format_is_written(name, &bytes, format);
    }
}

fn another_format_is_written(source: &str, bytes: &[u8], format: f64) {
    let mut files = Files::with(source, bytes);
    let workbook = files.open(source);
    let error = files
        .runtime
        .dispatch_invoke(workbook, "Save", &[])
        .unwrap_err();
    assert_eq!(error.code, OmErrorCode::Unsupported);
    for (name, format) in [
        ("copy.xlsb", OmValue::Missing),
        ("copy.xls", OmValue::Missing),
        ("copy", OmValue::Missing),
        ("copy.xlsx", OmValue::Number(format)),
    ] {
        let error = files.save_as(workbook, name, format).unwrap_err();
        assert_eq!(error.code, OmErrorCode::Unsupported, "{name}");
        assert!(!files.path(name).exists(), "{name}");
    }
    assert_eq!(fs::read(files.path(source)).unwrap(), bytes);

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
    needs_its_password(&encrypted, FileFormat::Xlsb);
    let encrypted = OldSample::default().encrypted_file("secret");
    needs_its_password(&encrypted, FileFormat::Xls);
}

fn needs_its_password(encrypted: &[u8], format: FileFormat) {
    let mut runtime = ExcelRuntime::new();
    let spec = |format_hint| OpenWorkbookSpec {
        bytes: encrypted.to_vec(),
        format_hint,
        read_only: false,
        profile: ExcelProfile::Excel365,
    };
    let error = runtime.open_workbook(spec(None)).unwrap_err();
    assert_eq!(error.code, OmErrorCode::PasswordRequired);
    let error = runtime.open_workbook_with_password(spec(Some(FileFormat::Xlsx)), "secret");
    assert_eq!(error.unwrap_err().code, OmErrorCode::InvalidArgument);
    let workbook = runtime
        .open_workbook_with_password(spec(Some(format)), "secret")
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
    let package = package.to_bytes().expect("bytes");
    let sample = OldSample::default();
    let stream = sample.stream(&Default::default());
    let cut = sample.file_with(stream[..stream.len() / 2].to_vec());
    let older = vec![0x09, 0x04, 0x06, 0, 0, 0, 0x10, 0, 0, 0, 0x0A, 0, 0, 0];
    for (bytes, code) in [
        (package, OmErrorCode::Parse),
        (cut, OmErrorCode::Parse),
        (b"<html></html>".to_vec(), OmErrorCode::Parse),
        (older, OmErrorCode::Unsupported),
    ] {
        let error = ExcelRuntime::new().open_workbook(OpenWorkbookSpec {
            bytes,
            format_hint: None,
            read_only: false,
            profile: ExcelProfile::Excel365,
        });
        assert_eq!(error.unwrap_err().code, code);
    }
}

#[test]
fn a_signed_binary_workbook_is_saved_once_its_signature_is_deleted() {
    let signed = signed_ooxml_fixture::package_with_fake_digital_signature(&sample_bytes());
    let mut files = Files::with("book.xlsb", &signed);
    let workbook = files.open("book.xlsb");
    let xlsx = OmValue::Number(51.0);
    let error = files.save_as(workbook, "new.xlsx", xlsx.clone());
    let error = error.expect_err("signed");
    assert_eq!(error.code, OmErrorCode::SignedPackageMutationUnsupported);
    let signature = files.get(workbook, "Signatures", &[OmValue::Number(1.0)]);
    let deleted = files.runtime.dispatch_invoke(signature, "Delete", &[]);
    deleted.expect("Delete");
    files.save_as(workbook, "new.xlsx", xlsx).expect("SaveAs");
}
