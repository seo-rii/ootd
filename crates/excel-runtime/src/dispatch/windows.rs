//! What a window shows of a workbook: `Window` and `Windows`.
//!
//! A workbook has one window. Its size is that of no screen, so what depends on one is refused.

use super::super::{ExcelRuntime, RuntimeObjectKind, XL_CREATOR_CODE};
use super::arguments::{
    argument, at_most, bool_arg, integer_arg, no_arguments, number, number_arg, position, refused,
};
use excel_model::{PaneState, SheetView, ViewKind, WorkbookWindow, WorksheetData};
use office_common::{
    ExcelLimits, ObjectHandle, OmError, OmErrorCode, OmResult, OmValue, Rect, SheetId, SheetKind,
    WorkbookHandle,
};

/// `XlWindowView`, from one on.
const VIEWS: [ViewKind; 3] = [
    ViewKind::Normal,
    ViewKind::PageBreakPreview,
    ViewKind::PageLayout,
];
const ZOOMS: std::ops::RangeInclusive<f64> = 10.0..=400.0;
/// What a large screen shows, in points. Rows and columns that take more cannot be frozen as the
/// selection asks for, because the cell is not in the window.
const WINDOW_HEIGHT: f64 = 1080.0;
const WINDOW_WIDTH: f64 = 1920.0;

/// The members of the application that are about windows and printing.
pub(crate) const APPLICATION_VIEW_MEMBERS: [&str; 5] = [
    "ActiveWindow",
    "CentimetersToPoints",
    "InchesToPoints",
    "PrintCommunication",
    "Windows",
];

/// Members of a window that change where its panes are, which only worksheets have.
const GRID_MEMBERS: [&str; 16] = [
    "ActiveCell",
    "DisplayFormulas",
    "DisplayGridlines",
    "DisplayHeadings",
    "DisplayOutline",
    "DisplayRightToLeft",
    "DisplayZeros",
    "FreezePanes",
    "RangeSelection",
    "ScrollColumn",
    "ScrollRow",
    "SmallScroll",
    "Split",
    "SplitColumn",
    "SplitRow",
    "View",
];

/// A setting of a worksheet's view that is on or off by the member that has it.
fn view_flag<'a>(view: &'a mut SheetView, member: &str) -> Option<&'a mut bool> {
    Some(match member {
        "DisplayFormulas" => &mut view.shows_formulas,
        "DisplayGridlines" => &mut view.shows_gridlines,
        "DisplayHeadings" => &mut view.shows_headings,
        "DisplayOutline" => &mut view.shows_outline,
        "DisplayRightToLeft" => &mut view.is_right_to_left,
        "DisplayZeros" => &mut view.shows_zeros,
        _ => return None,
    })
}

/// A setting of the whole window that is on or off by the member that has it.
fn window_flag<'a>(window: &'a mut WorkbookWindow, member: &str) -> Option<&'a mut bool> {
    Some(match member {
        "DisplayHorizontalScrollBar" => &mut window.shows_horizontal_scroll_bar,
        "DisplayVerticalScrollBar" => &mut window.shows_vertical_scroll_bar,
        "DisplayWorkbookTabs" => &mut window.shows_tabs,
        _ => return None,
    })
}

fn line(value: &OmValue, last: u32, label: &str) -> OmResult<u32> {
    let line = integer_arg(value, label)?;
    u32::try_from(line)
        .ok()
        .filter(|line| (1..=last).contains(line))
        .ok_or_else(|| refused(label, "is not on the worksheet"))
}

/// A count of rows or columns before a split.
fn count(value: &OmValue, last: u32, label: &str) -> OmResult<u32> {
    let count = integer_arg(value, label)?;
    u32::try_from(count)
        .ok()
        .filter(|count| *count < last)
        .ok_or_else(|| refused(label, "leaves no rows or columns after the split"))
}

/// Freezes the panes as `Window.FreezePanes = True` does: where the window is split, or above and to
/// the left of the active cell.
fn freeze_panes(worksheet: &mut WorksheetData, label: &str) -> OmResult<bool> {
    let view = worksheet.view();
    if view.kind == ViewKind::PageLayout {
        return Err(refused(label, "does not work in the page layout view"));
    }
    if view.pane.is_some() {
        return Ok(worksheet.freeze(true));
    }
    let (top, left) = view.top_left;
    let (row, column) = view.selection().0;
    if (row, column) == (top, left) {
        return Err(OmError::unsupported(format!(
            "{label} with the first visible cell selected splits the window in its middle, which \
             depends on a screen; select another cell or set SplitRow and SplitColumn"
        )));
    }
    let is_in_window = row >= top
        && column >= left
        && (top..row).map(|row| worksheet.row_points(row)).sum::<f64>() < WINDOW_HEIGHT
        && (left..column)
            .map(|column| worksheet.column_points(column))
            .sum::<f64>()
            < WINDOW_WIDTH;
    if !is_in_window {
        return Err(OmError::unsupported(format!(
            "{label} needs the active cell in the window; scroll to it or set SplitRow and \
             SplitColumn"
        )));
    }
    Ok(worksheet.set_panes(row - top, column - left, PaneState::Frozen))
}

impl ExcelRuntime {
    /// The members of the application that are about windows and printing, methods and properties
    /// alike.
    pub(crate) fn application_view_member(
        &mut self,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("Application.{member}");
        let points = match member {
            "Windows" => return self.windows_member(None, args),
            "InchesToPoints" => 72.0,
            "CentimetersToPoints" => 28.35,
            _ => {
                no_arguments(&label, args)?;
                return Ok(match self.active_workbook {
                    _ if member == "PrintCommunication" => OmValue::Bool(self.print_communication),
                    Some(workbook) => self.window_object(workbook),
                    None => OmValue::Empty,
                });
            }
        };
        at_most(&label, args, 1)?;
        let length = argument(args, 0)
            .ok_or_else(|| OmError::invalid_argument(format!("{label} needs a length")))?;
        Ok(number(number_arg(length, &label)? * points))
    }

    /// `Application.PrintCommunication`. Page setups change at once also while it is off, because
    /// there is no printer to talk to.
    pub(crate) fn set_print_communication(&mut self, value: &OmValue) -> OmResult<()> {
        self.print_communication = bool_arg(value, "Application.PrintCommunication")?;
        Ok(())
    }

    pub(crate) fn window_object(&mut self, workbook: WorkbookHandle) -> OmValue {
        OmValue::Object(self.register_object(RuntimeObjectKind::Window { workbook }))
    }

    /// `Application.Windows` and `Workbook.Windows`, or one of them where an index is given.
    pub(crate) fn windows_member(
        &mut self,
        workbook: Option<WorkbookHandle>,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        if !args.is_empty() {
            return self.window_item(workbook, args);
        }
        Ok(OmValue::Object(
            self.register_object(RuntimeObjectKind::Windows { workbook }),
        ))
    }

    /// The workbooks whose windows a collection has. The active one comes first.
    fn windowed_workbooks(&self, workbook: Option<WorkbookHandle>) -> Vec<WorkbookHandle> {
        if let Some(workbook) = workbook {
            return vec![workbook];
        }
        let others = self
            .workbooks
            .keys()
            .rev()
            .map(|id| WorkbookHandle(ObjectHandle(*id)))
            .filter(|workbook| Some(*workbook) != self.active_workbook);
        self.active_workbook.into_iter().chain(others).collect()
    }

    fn window_item(
        &mut self,
        workbook: Option<WorkbookHandle>,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        const LABEL: &str = "Windows.Item";
        at_most(LABEL, args, 1)?;
        let index = argument(args, 0)
            .ok_or_else(|| OmError::invalid_argument(format!("{LABEL} needs an index")))?;
        let workbooks = self.windowed_workbooks(workbook);
        let found = match index {
            OmValue::Text(caption) => {
                let mut found = None;
                for workbook in workbooks {
                    let name = self.workbook_model(workbook)?.display_name.to_lowercase();
                    // Windows can be set up to hide what the names of files end with.
                    let stem = name
                        .rsplit_once('.')
                        .map_or(name.as_str(), |(stem, _)| stem);
                    let caption = caption.to_lowercase();
                    if caption == name || caption == stem {
                        found = Some(workbook);
                        break;
                    }
                }
                found.ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::NotFound,
                        format!("{LABEL} finds no window named {caption}"),
                    )
                })?
            }
            index => workbooks[position(index, LABEL, workbooks.len())?],
        };
        Ok(self.window_object(found))
    }

    pub(crate) fn dispatch_get_windows(
        &mut self,
        workbook: Option<WorkbookHandle>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("Windows.{member}");
        if matches!(member, "Item" | "_Default") {
            return self.window_item(workbook, args);
        }
        no_arguments(&label, args)?;
        match member {
            "Count" => Ok(number(self.windowed_workbooks(workbook).len() as u32)),
            "Application" => Ok(OmValue::Object(self.root_application())),
            "Creator" => Ok(number(XL_CREATOR_CODE)),
            "Parent" => Ok(OmValue::Object(
                workbook.map_or(self.root_application(), |workbook| workbook.0),
            )),
            _ => Err(OmError::unsupported(format!("{label} is not implemented"))),
        }
    }

    fn sheet_view(
        &self,
        workbook: WorkbookHandle,
        member: &str,
        label: &str,
    ) -> OmResult<(SheetId, &WorksheetData)> {
        let sheet_id = self.active_sheet_id(workbook)?;
        let is_grid = self.worksheet_model(workbook, sheet_id)?.kind == SheetKind::Worksheet;
        if !is_grid && GRID_MEMBERS.contains(&member) {
            return Err(refused(label, "needs a worksheet as the active sheet"));
        }
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        Ok((sheet_id, state.worksheet_data_for_sheet(sheet_id)?))
    }

    pub(crate) fn dispatch_get_window(
        &mut self,
        workbook: WorkbookHandle,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("Window.{member}");
        no_arguments(&label, args)?;
        let (sheet_id, worksheet) = self.sheet_view(workbook, member, &label)?;
        let mut view = worksheet.view().clone();
        let (split_row, split_column) = worksheet.split();
        let mut window = self.runtime_workbook(workbook)?.loaded.state.window.clone();
        if let Some(flag) = view_flag(&mut view, member) {
            return Ok(OmValue::Bool(*flag));
        }
        if let Some(flag) = window_flag(&mut window, member) {
            return Ok(OmValue::Bool(*flag));
        }
        Ok(match member {
            "Application" => OmValue::Object(self.root_application()),
            "Creator" => number(XL_CREATOR_CODE),
            "Parent" => OmValue::Object(workbook.0),
            "Caption" => OmValue::Text(self.workbook_model(workbook)?.display_name.clone()),
            "Index" => {
                let workbooks = self.windowed_workbooks(None);
                let place = workbooks.iter().position(|found| *found == workbook);
                number(place.map_or(1, |place| place as u32 + 1))
            }
            "WindowNumber" => number(1),
            "Visible" => OmValue::Bool(true),
            "ActiveSheet" => {
                OmValue::Object(self.register_sheet_object_handle(workbook, sheet_id)?)
            }
            "ActiveCell" => {
                let (row, column) = view.selection().0;
                let cell = Rect::single_cell(row, column);
                OmValue::Object(self.register_range_handle(workbook, sheet_id, cell).0)
            }
            "RangeSelection" => {
                let range = self.selected_range(workbook, sheet_id)?;
                OmValue::Object(self.register_range_set_handle(workbook, range).0)
            }
            "FreezePanes" => OmValue::Bool(view.is_frozen()),
            // Frozen panes count as split only where they were before.
            "Split" => OmValue::Bool(
                view.pane
                    .is_some_and(|pane| pane.state != PaneState::Frozen),
            ),
            "SplitRow" => number(split_row),
            "SplitColumn" => number(split_column),
            "ScrollRow" => number(view.scroll_position().0),
            "ScrollColumn" => number(view.scroll_position().1),
            "Zoom" => number(view.zoom),
            "View" => {
                let place = VIEWS.iter().position(|kind| *kind == view.kind);
                number(place.map_or(1, |place| place as u32 + 1))
            }
            "TabRatio" => number(f64::from(window.tab_ratio) / 1000.0),
            _ => return Err(OmError::unsupported(format!("{label} is not implemented"))),
        })
    }

    pub(crate) fn dispatch_set_window(
        &mut self,
        workbook: WorkbookHandle,
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        let label = format!("Window.{member}");
        no_arguments(&label, args)?;
        let (sheet_id, _) = self.sheet_view(workbook, member, &label)?;
        let runtime = self.runtime_workbook_mut(workbook)?;
        let state = &mut runtime.loaded.state;
        let mut window = state.window.clone();
        let is_flag = match window_flag(&mut window, member) {
            Some(flag) => {
                *flag = bool_arg(value, &label)?;
                true
            }
            None => false,
        };
        let worksheet = state.worksheet_data_for_sheet_mut(sheet_id)?;
        let changed = match member {
            "TabRatio" => {
                let ratio = number_arg(value, &label)?;
                if !(0.0..=1.0).contains(&ratio) {
                    return Err(refused(&label, "is not between 0 and 1"));
                }
                window.tab_ratio = (ratio * 1000.0).round() as u32;
                std::mem::replace(&mut state.window, window.clone()) != window
            }
            _ if is_flag => std::mem::replace(&mut state.window, window.clone()) != window,
            "ScrollRow" | "ScrollColumn" => {
                // Where the window is scrolled to is no change to save, as in Excel.
                let (row, column) = if member == "ScrollRow" {
                    (Some(line(value, ExcelLimits::MAX_ROW_INDEX, &label)?), None)
                } else {
                    (
                        None,
                        Some(line(value, ExcelLimits::MAX_COLUMN_INDEX, &label)?),
                    )
                };
                worksheet.change_view(|view| view.scroll_to(row, column));
                false
            }
            _ => set_view_member(worksheet, member, value, &label)?,
        };
        if changed {
            runtime.mark_semantic_dirty();
        }
        Ok(())
    }

    pub(crate) fn dispatch_invoke_window(
        &mut self,
        workbook: WorkbookHandle,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("Window.{member}");
        match member {
            "Activate" => {
                no_arguments(&label, args)?;
                self.show_workbook(workbook)?;
                Ok(OmValue::Empty)
            }
            "SmallScroll" => {
                at_most(&label, args, 4)?;
                let (sheet_id, _) = self.sheet_view(workbook, member, &label)?;
                let mut lines = [0_i64; 4];
                for (index, lines) in lines.iter_mut().enumerate() {
                    if let Some(value) = argument(args, index) {
                        *lines = i64::from(integer_arg(value, &label)?);
                    }
                }
                let [down, up, right, left] = lines;
                let moved = |from: u32, by: i64, last: u32| {
                    (by != 0).then(|| (i64::from(from) + by).clamp(1, i64::from(last)) as u32)
                };
                self.runtime_workbook_mut(workbook)?
                    .loaded
                    .state
                    .worksheet_data_for_sheet_mut(sheet_id)?
                    .change_view(|view| {
                        let (row, column) = view.scroll_position();
                        view.scroll_to(
                            moved(row, down - up, ExcelLimits::MAX_ROW_INDEX),
                            moved(column, right - left, ExcelLimits::MAX_COLUMN_INDEX),
                        );
                    });
                Ok(OmValue::Empty)
            }
            "SelectedSheets" => Err(OmError::unsupported(format!("{label} is not implemented"))),
            _ => self.dispatch_get_window(workbook, member, args),
        }
    }
}

/// Changes a setting of a worksheet's view that is worth saving.
fn set_view_member(
    worksheet: &mut WorksheetData,
    member: &str,
    value: &OmValue,
    label: &str,
) -> OmResult<bool> {
    let mut view = worksheet.view().clone();
    if let Some(flag) = view_flag(&mut view, member) {
        *flag = bool_arg(value, label)?;
        return Ok(worksheet.change_view(|old| *old = view));
    }
    let is_frozen = view.is_frozen();
    let (rows, columns) = worksheet.split();
    match member {
        "Zoom" => {
            let OmValue::Number(zoom) = value else {
                return Err(OmError::unsupported(format!(
                    "{label} fits no selection to a window; give it a percentage"
                )));
            };
            if !ZOOMS.contains(zoom) {
                return Err(refused(label, "is not between 10 and 400"));
            }
            Ok(worksheet.change_view(|view| view.set_zoom(zoom.round() as u32)))
        }
        "View" => {
            let place = integer_arg(value, label)?;
            let kind = usize::try_from(place)
                .ok()
                .and_then(|place| VIEWS.get(place.checked_sub(1)?))
                .ok_or_else(|| refused(label, "is not one of its constants"))?;
            if *kind == ViewKind::PageLayout && is_frozen {
                return Err(refused(
                    label,
                    "cannot be the page layout while panes are frozen",
                ));
            }
            Ok(worksheet.change_view(|view| view.show_as(*kind)))
        }
        "FreezePanes" => match (bool_arg(value, label)?, is_frozen) {
            (true, false) => freeze_panes(worksheet, label),
            (false, true) => Ok(worksheet.freeze(false)),
            _ => Ok(false),
        },
        "Split" => match (bool_arg(value, label)?, view.pane.is_some()) {
            (true, false) => Err(OmError::unsupported(format!(
                "{label} splits the window in its middle, which depends on a screen; set SplitRow \
                 and SplitColumn"
            ))),
            (false, true) if is_frozen => {
                Err(refused(label, "needs FreezePanes to be False first"))
            }
            (false, true) => Ok(worksheet.set_panes(0, 0, PaneState::Split)),
            _ => Ok(false),
        },
        "SplitRow" => {
            let rows = count(value, ExcelLimits::MAX_ROW_INDEX, label)?;
            Ok(worksheet.set_split(rows, columns))
        }
        "SplitColumn" => {
            let columns = count(value, ExcelLimits::MAX_COLUMN_INDEX, label)?;
            Ok(worksheet.set_split(rows, columns))
        }
        _ => Err(OmError::unsupported(format!("{label} is not writable"))),
    }
}

impl ExcelRuntime {
    /// `Worksheet.DisplayRightToLeft`, which a sheet has also when it is not active.
    pub(crate) fn is_right_to_left(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
    ) -> OmResult<bool> {
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        Ok(state
            .worksheet_data_for_sheet(sheet_id)?
            .view()
            .is_right_to_left)
    }

    pub(crate) fn set_right_to_left(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        value: &OmValue,
    ) -> OmResult<()> {
        let new = bool_arg(value, "Worksheet.DisplayRightToLeft")?;
        let runtime = self.editable_workbook(workbook)?;
        let changed = runtime
            .loaded
            .state
            .worksheet_data_for_sheet_mut(sheet_id)?
            .change_view(|view| view.is_right_to_left = new);
        if changed {
            runtime.mark_semantic_dirty();
        }
        Ok(())
    }
}
