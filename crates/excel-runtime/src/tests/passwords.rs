//! Workbooks that are encrypted with a password.

use super::*;
use office_common::OmResult;
use office_opc::{DEFAULT_PASSWORD, EncryptedPackage, encrypt_package, is_encrypted_package};
use std::path::PathBuf;
use tempfile::TempDir;

fn t(text: impl Into<String>) -> OmValue {
    OmValue::Text(text.into())
}

/// The first cell of the active sheet.
fn first_cell(runtime: &mut ExcelRuntime, workbook: ObjectHandle) -> ObjectHandle {
    let sheet = runtime
        .dispatch_get(workbook, "ActiveSheet", &[])
        .expect("ActiveSheet");
    let range = runtime.dispatch_invoke(expect_object_handle(sheet), "Range", &[t("A1")]);
    expect_object_handle(range.expect("Range"))
}

struct Files {
    folder: TempDir,
    runtime: ExcelRuntime,
}

impl Files {
    fn new() -> Self {
        Self {
            folder: TempDir::new().expect("folder"),
            runtime: ExcelRuntime::new(),
        }
    }

    fn path(&self, name: &str) -> PathBuf {
        self.folder.path().join(name)
    }

    /// Writes a workbook that is encrypted with this password.
    fn with_encrypted(password: &str) -> Self {
        let files = Self::new();
        let encrypted = encrypt_package(&synthetic_workbook_bytes(), password);
        fs::write(files.path("secret.xlsx"), encrypted.expect("encrypted")).expect("write");
        files
    }

    fn open(&mut self, name: &str, password: Option<&str>) -> OmResult<ObjectHandle> {
        let path = t(self.path(name).to_string_lossy());
        let mut args = vec![path, OmValue::Missing, OmValue::Missing, OmValue::Missing];
        args.extend(password.map(t));
        let workbooks = self.runtime.root_application();
        let workbooks = self
            .runtime
            .dispatch_get(workbooks, "Workbooks", &[])
            .expect("Workbooks");
        self.runtime
            .dispatch_invoke(expect_object_handle(workbooks), "Open", &args)
            .map(expect_object_handle)
    }

    fn invoke(&mut self, workbook: ObjectHandle, member: &str, args: &[OmValue]) {
        self.runtime
            .dispatch_invoke(workbook, member, args)
            .expect(member);
    }

    fn save_as(&mut self, workbook: ObjectHandle, name: &str, password: OmValue) {
        let path = t(self.path(name).to_string_lossy());
        self.invoke(workbook, "SaveAs", &[path, OmValue::Missing, password]);
    }

    fn get(&mut self, workbook: ObjectHandle, member: &str) -> OmValue {
        self.runtime
            .dispatch_get(workbook, member, &[])
            .expect(member)
    }

    fn write(&mut self, workbook: ObjectHandle, text: &str) {
        let cell = first_cell(&mut self.runtime, workbook);
        self.runtime
            .dispatch_set(cell, "Value2", t(text), &[])
            .expect("Value2");
    }

    /// What a file says in its first cell when it is opened with a password alone.
    fn saved(&self, name: &str, password: Option<&str>) -> OmResult<OmValue> {
        let bytes = fs::read(self.path(name)).expect("read");
        assert_eq!(is_encrypted_package(&bytes), password.is_some(), "{name}");
        let mut runtime = ExcelRuntime::new();
        let spec = OpenWorkbookSpec {
            bytes,
            format_hint: None,
            profile: ExcelProfile::Excel365,
            read_only: false,
        };
        let workbook = runtime.open_workbook_with_password(spec, password.unwrap_or(""))?;
        let cell = first_cell(&mut runtime, workbook.0);
        runtime.dispatch_get(cell, "Value2", &[])
    }
}

#[test]
fn encrypted_workbooks_open_with_their_password_alone() {
    let mut files = Files::with_encrypted("Pässword");
    for (password, message) in [
        (None, "the workbook is encrypted and needs a password"),
        (Some(""), "the workbook is encrypted and needs a password"),
        (
            Some("pässword"),
            "the password of the workbook is another one",
        ),
    ] {
        let error = files
            .open("secret.xlsx", password)
            .expect_err("must be refused");
        assert_eq!(error.code, OmErrorCode::PasswordRequired);
        assert_eq!(error.message, message);
    }
    let workbooks = files.runtime.root_application();
    let workbooks = files.get(workbooks, "Workbooks");
    assert_eq!(
        files.get(expect_object_handle(workbooks), "Count"),
        OmValue::Number(0.0)
    );
    let workbook = files
        .open("secret.xlsx", Some("Pässword"))
        .expect("the password is right");
    assert_eq!(files.get(workbook, "HasPassword"), OmValue::Bool(true));
    assert_eq!(files.get(workbook, "Password"), t("********"));
    let state = format!("{:?}", files.runtime);
    assert!(!state.contains("Pässword"), "a password must not be shown");
}

#[test]
fn a_password_does_not_matter_where_none_is_needed() {
    let mut files = Files::with_encrypted(DEFAULT_PASSWORD);
    fs::write(files.path("open.xlsx"), synthetic_workbook_bytes()).expect("write");
    let workbook = files.open("open.xlsx", Some("whatever")).expect("open");
    assert_eq!(files.get(workbook, "HasPassword"), OmValue::Bool(false));
    files.write(workbook, "plain");
    files.invoke(workbook, "Save", &[]);
    assert_eq!(files.saved("open.xlsx", None), Ok(t("plain")));
    // Office opens this one without asking, and it stays as it is.
    let workbook = files.open("secret.xlsx", None).expect("open");
    assert_eq!(files.get(workbook, "HasPassword"), OmValue::Bool(false));
    files.write(workbook, "default");
    files.invoke(workbook, "Save", &[]);
    assert_eq!(
        files.saved("secret.xlsx", Some(DEFAULT_PASSWORD)),
        Ok(t("default"))
    );
}

#[test]
fn saves_keep_the_password() {
    let mut files = Files::with_encrypted("secret");
    let workbook = files.open("secret.xlsx", Some("secret")).expect("open");
    files.write(workbook, "saved");
    files.invoke(workbook, "Save", &[]);
    assert_eq!(files.get(workbook, "Saved"), OmValue::Bool(true));
    files.write(workbook, "elsewhere");
    let copy = t(files.path("copy.xlsx").to_string_lossy());
    files.invoke(workbook, "SaveCopyAs", &[copy]);
    files.save_as(workbook, "other.xlsx", OmValue::Missing);
    files.write(workbook, "closed");
    files.invoke(workbook, "Close", &[OmValue::Bool(true)]);
    for (name, text) in [
        ("secret.xlsx", "saved"),
        ("copy.xlsx", "elsewhere"),
        ("other.xlsx", "closed"),
    ] {
        assert_eq!(files.saved(name, Some("secret")), Ok(t(text)), "{name}");
    }
}

#[test]
fn passwords_are_given_changed_and_taken_away() {
    let mut files = Files::with_encrypted("old");
    let workbook = files.open("secret.xlsx", Some("old")).expect("open");
    files.write(workbook, "text");
    files.save_as(workbook, "new.xlsx", t("new"));
    files.invoke(workbook, "Save", &[]);
    files.save_as(workbook, "plain.xlsx", t(""));
    assert_eq!(files.get(workbook, "HasPassword"), OmValue::Bool(false));
    assert_eq!(files.saved("new.xlsx", Some("new")), Ok(t("text")));
    assert_eq!(files.saved("plain.xlsx", None), Ok(t("text")));

    let set = |files: &mut Files, password: OmValue| {
        files
            .runtime
            .dispatch_set(workbook, "Password", password, &[])
    };
    assert_eq!(files.get(workbook, "Saved"), OmValue::Bool(true));
    set(&mut files, t("")).expect("no password, as before");
    assert_eq!(files.get(workbook, "Saved"), OmValue::Bool(true));
    set(&mut files, t("third")).expect("Password");
    assert_eq!(files.get(workbook, "Saved"), OmValue::Bool(false));
    assert_eq!(files.get(workbook, "HasPassword"), OmValue::Bool(true));
    files.invoke(workbook, "Save", &[]);
    assert_eq!(files.saved("plain.xlsx", Some("third")), Ok(t("text")));
    set(&mut files, t("")).expect("Password");
    files.invoke(workbook, "Save", &[]);
    assert_eq!(files.saved("plain.xlsx", None), Ok(t("text")));

    for (password, code) in [
        (t("x".repeat(256)), OmErrorCode::InvalidArgument),
        (OmValue::Number(1.0), OmErrorCode::TypeMismatch),
    ] {
        let error = set(&mut files, password).expect_err("no such password");
        assert_eq!(error.code, code);
    }
    let error = files
        .runtime
        .dispatch_set(workbook, "HasPassword", OmValue::Bool(true), &[])
        .expect_err("HasPassword is read-only");
    assert_eq!(error.code, OmErrorCode::Unsupported);
}

#[test]
fn a_failed_save_keeps_the_password_and_the_file() {
    let mut files = Files::with_encrypted("old");
    let before = fs::read(files.path("secret.xlsx")).expect("read");
    let workbook = files.open("secret.xlsx", Some("old")).expect("open");
    files.write(workbook, "text");
    files.runtime.persistence_failure_point = Some(PersistenceFailurePoint::ReplaceTarget);
    let path = t(files.path("secret.xlsx").to_string_lossy());
    files
        .runtime
        .dispatch_invoke(workbook, "SaveAs", &[path, OmValue::Missing, t("new")])
        .expect_err("the save must fail");
    assert_eq!(fs::read(files.path("secret.xlsx")).expect("read"), before);
    files.invoke(workbook, "Save", &[]);
    assert_eq!(files.saved("secret.xlsx", Some("old")), Ok(t("text")));
}

#[test]
fn worksheets_leave_an_encrypted_workbook_without_its_password() {
    let mut files = Files::with_encrypted("secret");
    let workbook = files.open("secret.xlsx", Some("secret")).expect("open");
    files.write(workbook, "text");
    let sheet = files.get(workbook, "ActiveSheet");
    files.invoke(expect_object_handle(sheet), "Copy", &[]);
    let application = files.runtime.root_application();
    let copy = files.get(application, "ActiveWorkbook");
    let copy = expect_object_handle(copy);
    assert_ne!(copy, workbook);
    assert_eq!(files.get(copy, "HasPassword"), OmValue::Bool(false));
    files.save_as(copy, "copy.xlsx", OmValue::Missing);
    assert_eq!(files.saved("copy.xlsx", None), Ok(t("text")));
}

#[test]
fn saves_to_a_host_are_encrypted_too() {
    let mut runtime = ExcelRuntime::new();
    let bytes = encrypt_package(&synthetic_workbook_bytes(), "secret").expect("encrypted");
    let spec = OpenWorkbookSpec {
        bytes,
        format_hint: None,
        profile: ExcelProfile::Excel365,
        read_only: false,
    };
    let workbook = runtime
        .open_workbook_with_password(spec, "secret")
        .expect("open");
    let spec = || SaveWorkbookSpec {
        format: FileFormat::Xlsx,
        profile: ExcelProfile::Excel365,
        lossless: true,
    };
    let mut written = Vec::new();
    runtime
        .save_workbook_to_writer(workbook, spec(), &mut written)
        .expect("save to a writer");
    let saved = runtime.save_workbook(workbook, spec()).expect("save");
    for bytes in [written, saved] {
        let package = EncryptedPackage::read(&bytes).expect("read");
        let package = package.expect("encrypted").decrypt("secret");
        let package = package.expect("decrypt").expect("password");
        OpcPackage::from_bytes(&package).expect("package");
    }
}
