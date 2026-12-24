//! Reading and changing how the sheets of a workbook are printed, and what its window shows.

use excel_runtime::ExcelRuntime;
use office_common::{ObjectHandle, OmResult, OmValue, SheetKind, SheetVisibility, WorkbookHandle};
use office_opc::OpcPackage;

use super::formats::worksheet_object;
use super::tables::{is_refusal, object, text};
use super::{Failure, Probe, cells, failed, first_difference, open, reopen, save};

/// The settings of a page that every sheet has.
const PAGE_MEMBERS: [&str; 20] = [
    "Orientation",
    "PaperSize",
    "LeftMargin",
    "RightMargin",
    "TopMargin",
    "BottomMargin",
    "HeaderMargin",
    "FooterMargin",
    "FirstPageNumber",
    "BlackAndWhite",
    "Draft",
    "LeftHeader",
    "CenterHeader",
    "RightHeader",
    "LeftFooter",
    "CenterFooter",
    "RightFooter",
    "OddAndEvenPagesHeaderFooter",
    "DifferentFirstPageHeaderFooter",
    "ScaleWithDocHeaderFooter",
];
/// The settings of a page that only worksheets have.
const WORKSHEET_PAGE_MEMBERS: [&str; 14] = [
    "Zoom",
    "FitToPagesWide",
    "FitToPagesTall",
    "CenterHorizontally",
    "CenterVertically",
    "PrintGridlines",
    "PrintHeadings",
    "PrintComments",
    "PrintErrors",
    "Order",
    "AlignMarginsHeaderFooter",
    "PrintArea",
    "PrintTitleRows",
    "PrintTitleColumns",
];
const WINDOW_MEMBERS: [&str; 5] = [
    "Zoom",
    "DisplayWorkbookTabs",
    "DisplayHorizontalScrollBar",
    "DisplayVerticalScrollBar",
    "TabRatio",
];
/// The settings of a window that need a worksheet in it.
const WORKSHEET_WINDOW_MEMBERS: [&str; 13] = [
    "View",
    "DisplayGridlines",
    "DisplayHeadings",
    "DisplayZeros",
    "DisplayFormulas",
    "DisplayOutline",
    "DisplayRightToLeft",
    "FreezePanes",
    "Split",
    "SplitRow",
    "SplitColumn",
    "ScrollRow",
    "ScrollColumn",
];
/// The numbers that are in a file but that Excel's own dialogs refuse.
const MAY_BE_REFUSED: [&str; 5] = [
    "FirstPageNumber",
    "PaperSize",
    "PrintArea",
    // Whether this lets go of frozen panes is not known.
    "Split",
    "Zoom",
];

/// How all sheets are printed and shown, and the window.
fn presentation(runtime: &ExcelRuntime, workbook: WorkbookHandle) -> OmResult<Vec<String>> {
    let state = runtime.workbook_state(workbook)?;
    let active = state.active_sheet();
    let place = |id| {
        state
            .worksheets()
            .iter()
            .position(|sheet| Some(sheet.id) == id)
    };
    let mut window = state.window.clone();
    window.active_sheet = None;
    window.first_sheet = None;
    let mut found = vec![format!("{window:?} with sheet {:?}", place(active))];
    for (index, sheet) in state.worksheets().iter().enumerate() {
        let data = state.worksheet_data_for_sheet(sheet.id)?;
        found.push(format!("sheet {}: {:?}", index + 1, data.page_setup()));
        found.push(format!("sheet {}: {:?}", index + 1, data.view()));
    }
    Ok(found)
}

/// Reads settings and gives each the value that it has.
fn restate(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    owner: ObjectHandle,
    members: &[&str],
    refusals: &mut Vec<String>,
) -> Result<(), Failure> {
    for member in members {
        let value = match runtime.dispatch_get(owner, member, &[]) {
            Ok(value) => value,
            Err(error) => {
                let failure = Failure::from(error);
                if !is_refusal(&failure) || !member.starts_with("Print") {
                    return Err(failure);
                }
                refusals.push(failure.message);
                continue;
            }
        };
        // A name for cells that are gone reads as no area, and setting that removes the name. The
        // area that a formula gives takes the place of the formula.
        let is_formula = runtime
            .workbook_state(workbook)?
            .defined_names
            .iter()
            .any(|name| {
                name.display_name == "_xlnm.Print_Area" && name.refers_to.text.contains('(')
            });
        if matches!(
            *member,
            "PrintArea" | "PrintTitleRows" | "PrintTitleColumns"
        ) && (is_formula || value == text(""))
        {
            continue;
        }
        match runtime.dispatch_set(owner, member, value.clone(), &[]) {
            Ok(()) => {
                let found = runtime.dispatch_get(owner, member, &[])?;
                if found != value {
                    return Err(failed(format!("{member} {value:?} became {found:?}")));
                }
                if runtime.dispatch_get(workbook.0, "Saved", &[])? != OmValue::Bool(true) {
                    return Err(failed(format!("{member} {value:?} again is a change")));
                }
            }
            Err(error) => {
                let failure = Failure::from(error);
                if !is_refusal(&failure) || !MAY_BE_REFUSED.contains(member) {
                    return Err(failed(format!("{member} {value:?}: {}", failure.message)));
                }
                refusals.push(failure.message);
            }
        }
    }
    Ok(())
}

/// Sets a member and expects to read it back.
fn change(
    runtime: &mut ExcelRuntime,
    object: ObjectHandle,
    member: &str,
    value: OmValue,
) -> Result<(), Failure> {
    let fail = |found: String| failed(format!("{member} = {value:?}: {found}"));
    runtime
        .dispatch_set(object, member, value.clone(), &[])
        .map_err(|error| fail(error.message))?;
    let found = runtime.dispatch_get(object, member, &[])?;
    if found != value {
        return Err(fail(format!("is {found:?}")));
    }
    Ok(())
}

/// Turns the pages and gives them other margins, texts, and names.
fn print_differently(
    runtime: &mut ExcelRuntime,
    setup: ObjectHandle,
    is_worksheet: bool,
) -> Result<(), Failure> {
    let orientation = runtime.dispatch_get(setup, "Orientation", &[])?;
    let turned = if orientation == OmValue::Number(1.0) {
        2.0
    } else {
        1.0
    };
    let mut settings = vec![
        ("Orientation", OmValue::Number(turned)),
        ("PaperSize", OmValue::Number(9.0)),
        ("LeftMargin", OmValue::Number(10.8)),
        ("FirstPageNumber", OmValue::Number(3.0)),
        // The three parts of a header share its 255 characters.
        ("CenterHeader", text("")),
        ("RightHeader", text("")),
        ("LeftHeader", text("&A <1>")),
        ("LeftFooter", text("")),
        ("RightFooter", text("")),
        ("CenterFooter", text("&P / &N")),
    ];
    if is_worksheet {
        settings.extend([
            ("CenterHorizontally", OmValue::Bool(true)),
            ("FitToPagesTall", OmValue::Bool(false)),
            ("FitToPagesWide", OmValue::Number(1.0)),
            ("Zoom", OmValue::Bool(false)),
            ("PrintArea", text("$A$1:$C$9,$E$2")),
            ("PrintTitleRows", text("$1:$2")),
            ("PrintTitleColumns", text("$A:$A")),
        ]);
    }
    settings
        .into_iter()
        .try_for_each(|(member, value)| change(runtime, setup, member, value))
}

/// Freezes the panes of the active worksheet at C4, whatever it showed before.
fn show_differently(runtime: &mut ExcelRuntime, sheet: ObjectHandle) -> Result<(), Failure> {
    let window = runtime.dispatch_get(runtime.root_application(), "ActiveWindow", &[])?;
    let window = object(window)?;
    let on = OmValue::Bool(true);
    let off = OmValue::Bool(false);
    change(runtime, window, "FreezePanes", off.clone())?;
    change(runtime, window, "Split", off.clone())?;
    change(runtime, window, "View", OmValue::Number(1.0))?;
    change(runtime, window, "ScrollRow", OmValue::Number(1.0))?;
    change(runtime, window, "ScrollColumn", OmValue::Number(1.0))?;
    let cell = object(runtime.dispatch_invoke(sheet, "Range", &[text("B2")])?)?;
    runtime.dispatch_invoke(cell, "Select", &[])?;
    match runtime.dispatch_set(window, "FreezePanes", on.clone(), &[]) {
        Ok(()) => {
            change(runtime, window, "SplitRow", OmValue::Number(3.0))?;
            change(runtime, window, "SplitColumn", OmValue::Number(2.0))?;
        }
        // The first row and column alone fill a large screen.
        Err(error) => {
            let failure = Failure::from(error);
            if !is_refusal(&failure) {
                return Err(failure);
            }
            change(runtime, window, "SplitRow", OmValue::Number(3.0))?;
            change(runtime, window, "SplitColumn", OmValue::Number(2.0))?;
            change(runtime, window, "FreezePanes", on)?;
        }
    }
    change(runtime, window, "ScrollRow", OmValue::Number(40.0))?;
    change(runtime, window, "DisplayGridlines", off)?;
    change(runtime, window, "Zoom", OmValue::Number(85.0))
}

/// Gives every setting of every sheet the value that it has, which must change nothing in the file,
/// and then prints and shows all of them differently. The saved file must read back alike.
pub(super) fn present_differently(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let mut refusals = Vec::new();
    let sheets = runtime
        .workbook_state(workbook)?
        .worksheets()
        .iter()
        .enumerate()
        .filter(|(_, sheet)| matches!(sheet.kind, SheetKind::Worksheet | SheetKind::ChartSheet))
        .map(|(index, sheet)| {
            let is_visible = sheet.visibility == SheetVisibility::Visible;
            (index, sheet.kind == SheetKind::Worksheet, is_visible)
        })
        .collect::<Vec<_>>();
    let on_sheet = |index: usize| {
        move |failure: Failure| Failure {
            message: format!("sheet {}: {}", index + 1, failure.message),
            ..failure
        }
    };
    // A sheet that was in front once more is marked as the selected one.
    let shown_first = object(runtime.dispatch_get(workbook.0, "ActiveSheet", &[])?)?;
    for (index, ..) in sheets.iter().filter(|(_, _, is_visible)| *is_visible) {
        let sheet = worksheet_object(&mut runtime, workbook, *index)?;
        runtime.dispatch_invoke(sheet, "Activate", &[])?;
    }
    runtime.dispatch_invoke(shown_first, "Activate", &[])?;
    let unchanged = save(&runtime, workbook)?;
    for (index, is_worksheet, is_visible) in &sheets {
        let sheet = worksheet_object(&mut runtime, workbook, *index)?;
        let setup = object(runtime.dispatch_get(sheet, "PageSetup", &[])?)?;
        let mut restated = || -> Result<(), Failure> {
            restate(&mut runtime, workbook, setup, &PAGE_MEMBERS, &mut refusals)?;
            if *is_worksheet {
                restate(
                    &mut runtime,
                    workbook,
                    setup,
                    &WORKSHEET_PAGE_MEMBERS,
                    &mut refusals,
                )?;
            }
            if *is_visible {
                runtime.dispatch_invoke(sheet, "Activate", &[])?;
                let window = runtime.root_application();
                let window = object(runtime.dispatch_get(window, "ActiveWindow", &[])?)?;
                restate(
                    &mut runtime,
                    workbook,
                    window,
                    &WINDOW_MEMBERS,
                    &mut refusals,
                )?;
                if *is_worksheet {
                    restate(
                        &mut runtime,
                        workbook,
                        window,
                        &WORKSHEET_WINDOW_MEMBERS,
                        &mut refusals,
                    )?;
                }
            }
            Ok(())
        };
        restated().map_err(on_sheet(*index))?;
    }
    runtime.dispatch_invoke(shown_first, "Activate", &[])?;
    let restated = save(&runtime, workbook)?;
    if let Some(part) = first_other_part(&unchanged, &restated)? {
        return Err(failed(format!("settings as they were changed {part}")));
    }

    for (index, is_worksheet, is_visible) in &sheets {
        let sheet = worksheet_object(&mut runtime, workbook, *index)?;
        let setup = object(runtime.dispatch_get(sheet, "PageSetup", &[])?)?;
        print_differently(&mut runtime, setup, *is_worksheet).map_err(on_sheet(*index))?;
        if *is_worksheet && *is_visible {
            runtime.dispatch_invoke(sheet, "Activate", &[])?;
            show_differently(&mut runtime, sheet).map_err(on_sheet(*index))?;
        }
    }
    let output = save(&runtime, workbook)?;
    let (reopened, reopened_workbook) = reopen(&output, &runtime, workbook)?;
    let (expected, found) = (
        presentation(&runtime, workbook)?,
        presentation(&reopened, reopened_workbook)?,
    );
    if let Some((expected, found)) = expected
        .iter()
        .zip(&found)
        .find(|(expected, found)| expected != found)
    {
        return Err(failed(format!("expected {expected}, found {found}")));
    }
    if let Some(difference) = first_difference(
        &cells(&runtime, workbook)?,
        &cells(&reopened, reopened_workbook)?,
    ) {
        return Err(failed(format!("cells changed: {difference}")));
    }
    Ok(Probe {
        output: Some(output),
        refusals,
        ..Probe::default()
    })
}

/// The first part that is not the same in two packages, and where it starts to differ.
fn first_other_part(left: &[u8], right: &[u8]) -> OmResult<Option<String>> {
    if left == right {
        return Ok(None);
    }
    let (left, right) = (
        OpcPackage::from_bytes(left)?,
        OpcPackage::from_bytes(right)?,
    );
    for part in left.parts() {
        let Some(other) = right.part(&part.name) else {
            return Ok(Some(part.name.clone()));
        };
        if part.bytes != other.bytes {
            let same = part.bytes.iter().zip(other.bytes.iter());
            let same = same.take_while(|(left, right)| left == right).count();
            let excerpt = |bytes: &[u8]| {
                let end = bytes.len().min(same + 80);
                String::from_utf8_lossy(&bytes[same.saturating_sub(40)..end]).into_owned()
            };
            return Ok(Some(format!(
                "{}: {:?} became {:?}",
                part.name,
                excerpt(&part.bytes),
                excerpt(&other.bytes)
            )));
        }
    }
    Ok(Some("the package".to_string()))
}
