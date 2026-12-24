//! Workbooks in formats that can be read and not written. They are translated into the XML format
//! when they are opened, and can be saved in it.

use super::passwords::{WorkbookPassword, decrypted};
use super::{ExcelRuntime, RuntimeWorkbook};
use excel_binary::{Converted, OldWorkbook};
use office_common::{FileFormat, OmError, OmResult, WorkbookHandle};
use office_opc::{EncryptedPackage, OpcPackage};

/// What a workbook was before it was translated.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct OtherFormat {
    format: FileFormat,
    /// What was not translated.
    left_out: Vec<String>,
}

/// A workbook in the XML format, and what its file was before.
pub(crate) struct OpenedFile {
    pub package: OpcPackage,
    /// The password if the file is encrypted.
    pub password: Option<WorkbookPassword>,
    pub other_format: Option<OtherFormat>,
}

impl OpenedFile {
    /// Reads a file in any format that is known. A file that is not encrypted needs no password.
    pub(crate) fn read(bytes: Vec<u8>, password: Option<&str>) -> OmResult<Self> {
        if let Some(mut workbook) = OldWorkbook::read(&bytes)? {
            let mut fits = None;
            if workbook.is_encrypted() {
                let decrypt = |password: &str| Ok(workbook.decrypt(password)?.then_some(()));
                fits = Some(decrypted(password, decrypt)?.1);
            }
            return Ok(Self::translated(workbook.convert()?, FileFormat::Xls, fits));
        }
        let (package, password) = match EncryptedPackage::read(&bytes)? {
            Some(encrypted) => {
                let decrypt = |password: &str| encrypted.decrypt(password);
                let (package, password) = decrypted(password, decrypt)?;
                (OpcPackage::from_bytes(&package)?, Some(password))
            }
            None if !bytes.starts_with(b"PK") => {
                let message = "the file is no workbook in a format of Excel that can be opened";
                return Err(OmError::parse(message));
            }
            None => (OpcPackage::from_bytes(&bytes)?, None),
        };
        if excel_binary::is_binary_workbook(&package) {
            let converted = excel_binary::convert(&package)?;
            return Ok(Self::translated(converted, FileFormat::Xlsb, password));
        }
        Ok(Self {
            package,
            password,
            other_format: None,
        })
    }

    fn translated(
        converted: Converted,
        format: FileFormat,
        password: Option<WorkbookPassword>,
    ) -> Self {
        let Converted { package, left_out } = converted;
        Self {
            package,
            password,
            other_format: Some(OtherFormat { format, left_out }),
        }
    }
}

impl OtherFormat {
    pub(crate) fn format(&self) -> FileFormat {
        self.format
    }
}

impl RuntimeWorkbook {
    /// What the workbook's file has and the workbook does not.
    pub(crate) fn left_out(&self) -> &[String] {
        let other = self.other_format.as_ref();
        other.map_or(&[], |other| &other.left_out)
    }
}

impl ExcelRuntime {
    /// The format of the file that a workbook was opened from or saved to.
    pub(crate) fn file_format(&self, workbook: WorkbookHandle) -> OmResult<FileFormat> {
        let runtime = self.runtime_workbook(workbook)?;
        let model = runtime.loaded.state.model().format;
        Ok(runtime
            .other_format
            .as_ref()
            .map_or(model, OtherFormat::format))
    }

    /// What a workbook had in its file and has no longer, because it was in a format that is not
    /// read completely. The list is empty for the XML formats, and once the workbook was saved.
    pub fn left_out_when_opened(&self, workbook: WorkbookHandle) -> OmResult<&[String]> {
        Ok(self.runtime_workbook(workbook)?.left_out())
    }

    /// Refuses formats that cannot be written, and files that have less than the one before them,
    /// unless nobody wants to be asked.
    pub(crate) fn check_format_for_save(
        &self,
        workbook: WorkbookHandle,
        format: FileFormat,
    ) -> OmResult<()> {
        if matches!(format, FileFormat::Xlsb | FileFormat::Xls) {
            return Err(OmError::unsupported(
                "workbooks cannot be saved in the binary formats; save as .xlsx or .xlsm",
            ));
        }
        let left_out = self.left_out_when_opened(workbook)?;
        if self.display_alerts && !left_out.is_empty() {
            return Err(OmError::invalid_state(format!(
                "the workbook would be saved without what was not read from its file: {}; \
                 set DisplayAlerts to False to save it anyway",
                left_out.join("; ")
            )));
        }
        Ok(())
    }
}
