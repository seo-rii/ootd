//! Where the objects for windows and page setups plug into the members of other objects, and the
//! password of a workbook.

use super::super::{ExcelRuntime, RuntimeObjectKind};
use super::arguments::no_arguments;
use super::windows::APPLICATION_VIEW_MEMBERS;
use office_common::{OmError, OmResult, OmValue};

impl ExcelRuntime {
    /// A property, or a method where `is_call` is set, that is about how something is shown,
    /// printed, or opened. Other members give nothing.
    pub(crate) fn presentation_member(
        &mut self,
        object: &RuntimeObjectKind,
        member: &str,
        args: &[OmValue],
        is_call: bool,
    ) -> Option<OmResult<OmValue>> {
        Some(match *object {
            RuntimeObjectKind::Application if APPLICATION_VIEW_MEMBERS.contains(&member) => {
                self.application_view_member(member, args)
            }
            RuntimeObjectKind::Workbook { workbook } if member == "Windows" => {
                self.windows_member(Some(workbook), args)
            }
            RuntimeObjectKind::Workbook { workbook }
                if !is_call && matches!(member, "Password" | "HasPassword") =>
            {
                self.password_member(workbook, member, args)
            }
            RuntimeObjectKind::Worksheet { workbook, sheet_id } => match member {
                "PageSetup" => {
                    self.sheet_page_setup(workbook, sheet_id, "Worksheet.PageSetup", args)
                }
                "DisplayRightToLeft" => no_arguments("Worksheet.DisplayRightToLeft", args)
                    .and_then(|()| self.is_right_to_left(workbook, sheet_id))
                    .map(OmValue::Bool),
                _ => return None,
            },
            RuntimeObjectKind::Chart {
                workbook, chart_id, ..
            } if member == "PageSetup" => match self.chart_sheet_id_for_chart(workbook, chart_id) {
                Ok(Some(sheet_id)) => {
                    self.sheet_page_setup(workbook, sheet_id, "Chart.PageSetup", args)
                }
                Ok(None) => Err(OmError::unsupported(
                    "Chart.PageSetup is not implemented for charts on worksheets",
                )),
                Err(error) => Err(error),
            },
            RuntimeObjectKind::PageSetup {
                workbook,
                sheet_id,
                part,
            } => self.dispatch_get_page_setup(workbook, sheet_id, part, member, args),
            RuntimeObjectKind::Window { workbook } if is_call => {
                self.dispatch_invoke_window(workbook, member, args)
            }
            RuntimeObjectKind::Window { workbook } => {
                self.dispatch_get_window(workbook, member, args)
            }
            RuntimeObjectKind::Windows { workbook } => {
                self.dispatch_get_windows(workbook, member, args)
            }
            _ => return None,
        })
    }

    /// Changes a property that is about how something is shown or printed.
    pub(crate) fn set_presentation_member(
        &mut self,
        object: &RuntimeObjectKind,
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> Option<OmResult<()>> {
        Some(match *object {
            RuntimeObjectKind::Application if member == "PrintCommunication" => {
                self.set_print_communication(value)
            }
            RuntimeObjectKind::Workbook { workbook } if member == "Password" => {
                self.set_password(workbook, value, args)
            }
            RuntimeObjectKind::Workbook { .. } if member == "HasPassword" => {
                Err(OmError::unsupported("Workbook.HasPassword is not writable"))
            }
            RuntimeObjectKind::Worksheet { workbook, sheet_id }
                if member == "DisplayRightToLeft" =>
            {
                self.set_right_to_left(workbook, sheet_id, value)
            }
            RuntimeObjectKind::PageSetup {
                workbook,
                sheet_id,
                part,
            } => self.dispatch_set_page_setup(workbook, sheet_id, part, member, value, args),
            RuntimeObjectKind::Window { workbook } => {
                self.dispatch_set_window(workbook, member, value, args)
            }
            RuntimeObjectKind::Windows { .. } => Err(OmError::unsupported(format!(
                "Windows.{member} is not writable"
            ))),
            _ => return None,
        })
    }
}

/// Why a chart sheet has no chart: it has none, or one that was kept without being decoded.
pub(crate) fn undecoded_chart_sheet() -> OmError {
    OmError::unsupported("a chart sheet whose chart is not decoded is not supported as an object")
}
