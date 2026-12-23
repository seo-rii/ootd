//! The password that a workbook asks for when it is opened. Its file is encrypted with it.

use super::ExcelRuntime;
use super::dispatch::arguments::no_arguments;
use office_common::{OmError, OmErrorCode, OmResult, OmValue, OpenWorkbookSpec, WorkbookHandle};
use office_opc::{DEFAULT_PASSWORD, EncryptedPackage, MAX_PASSWORD_LENGTH, encrypt_package};

/// What `Workbook.Password` gives in place of the password.
const HIDDEN: &str = "********";

/// A password, which no message and no log shows.
#[derive(Clone, PartialEq, Eq)]
pub(crate) struct WorkbookPassword(String);

impl std::fmt::Debug for WorkbookPassword {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str("WorkbookPassword(..)")
    }
}

impl WorkbookPassword {
    /// The password that a program gives a workbook. An empty one takes the password away.
    pub(crate) fn given(password: &str) -> OmResult<Option<Self>> {
        if password.encode_utf16().count() > MAX_PASSWORD_LENGTH {
            return Err(OmError::invalid_argument(format!(
                "a password can have {MAX_PASSWORD_LENGTH} characters at most"
            )));
        }
        Ok((!password.is_empty()).then(|| Self(password.to_string())))
    }
}

/// The package in a file, and the password if it is encrypted. Without one, the password is tried
/// that Office knows itself. A file that is not encrypted needs none.
pub(crate) fn opened(
    bytes: Vec<u8>,
    password: Option<&str>,
) -> OmResult<(Vec<u8>, Option<WorkbookPassword>)> {
    let Some(encrypted) = EncryptedPackage::read(&bytes)? else {
        return Ok((bytes, None));
    };
    let given = password.filter(|password| !password.is_empty());
    let password = given.unwrap_or(DEFAULT_PASSWORD);
    match encrypted.decrypt(password)? {
        Some(package) => Ok((package, Some(WorkbookPassword(password.to_string())))),
        None => Err(OmError::new(
            OmErrorCode::PasswordRequired,
            if given.is_some() {
                "the password of the workbook is another one"
            } else {
                "the workbook is encrypted and needs a password"
            },
        )),
    }
}

/// The file for a package: encrypted where the workbook has a password.
pub(crate) fn sealed(package: Vec<u8>, password: Option<&WorkbookPassword>) -> OmResult<Vec<u8>> {
    match password {
        Some(WorkbookPassword(password)) => encrypt_package(&package, password),
        None => Ok(package),
    }
}

impl ExcelRuntime {
    /// Opens a workbook that can be encrypted. The password matters only if it is.
    pub fn open_workbook_with_password(
        &mut self,
        spec: OpenWorkbookSpec,
        password: &str,
    ) -> OmResult<WorkbookHandle> {
        let policy = super::ExternalDataPolicy::OfflinePreserve;
        self.open_workbook_with_display_name_and_external_data_policy(
            spec,
            Some(password),
            None,
            None,
            policy,
        )
    }

    /// `Workbook.Password` and `Workbook.HasPassword`.
    pub(crate) fn password_member(
        &self,
        workbook: WorkbookHandle,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        no_arguments(&format!("Workbook.{member}"), args)?;
        let password = &self.runtime_workbook(workbook)?.password;
        Ok(if member == "Password" {
            OmValue::Text(HIDDEN.to_string())
        } else {
            // Nobody is asked for the one that Office knows.
            let asks = |WorkbookPassword(password): &WorkbookPassword| password != DEFAULT_PASSWORD;
            OmValue::Bool(password.as_ref().is_some_and(asks))
        })
    }

    pub(crate) fn set_password(
        &mut self,
        workbook: WorkbookHandle,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        no_arguments("Workbook.Password", args)?;
        let OmValue::Text(password) = value else {
            return Err(OmError::type_mismatch("Workbook.Password expects a string"));
        };
        let password = WorkbookPassword::given(password)?;
        let runtime = self.runtime_workbook_mut(workbook)?;
        if runtime.password != password {
            runtime.password = password;
            runtime.set_saved_for_prompt(false);
        }
        Ok(())
    }
}
