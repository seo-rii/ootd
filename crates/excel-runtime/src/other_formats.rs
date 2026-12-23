//! Workbooks in formats that can be read and not written. They are translated into the XML format
//! when they are opened, and can be saved in it.

use super::ExcelRuntime;
use excel_binary::Converted;
use office_common::{FileFormat, OmError, OmResult, WorkbookHandle};
use office_opc::OpcPackage;

/// What a workbook was before it was translated.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct OtherFormat {
    format: FileFormat,
    /// What was not translated.
    left_out: Vec<String>,
}

/// A package in the XML format, and what it was before.
pub(crate) fn translated(package: OpcPackage) -> OmResult<(OpcPackage, Option<OtherFormat>)> {
    if !excel_binary::is_binary_workbook(&package) {
        return Ok((package, None));
    }
    let Converted { package, left_out } = excel_binary::convert(&package)?;
    let format = FileFormat::Xlsb;
    Ok((package, Some(OtherFormat { format, left_out })))
}

impl OtherFormat {
    pub(crate) fn format(&self) -> FileFormat {
        self.format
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
        let other = self.runtime_workbook(workbook)?.other_format.as_ref();
        Ok(other.map_or(&[], |other| &other.left_out))
    }

    /// Refuses formats that cannot be written, and files that have less than the one before them,
    /// unless nobody wants to be asked.
    pub(crate) fn check_format_for_save(
        &self,
        workbook: WorkbookHandle,
        format: FileFormat,
    ) -> OmResult<()> {
        if format == FileFormat::Xlsb {
            return Err(OmError::unsupported(
                "workbooks cannot be saved in the binary format; save as .xlsx or .xlsm",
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
