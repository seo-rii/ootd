//! What a window shows of a workbook, as its first `workbookView` has it.

use crate::worksheet::worksheet_children;
use crate::xml_tree::{Node, parse_node, replace_spans, with_attributes};
use excel_model::WorkbookWindow;
use office_common::{OmResult, SheetId};

/// The sheet at a place among all of them, counted from zero.
fn sheet_at(node: &Node, attribute: &str, positions: &[Option<SheetId>]) -> Option<SheetId> {
    let place = match node.attribute(attribute) {
        Some(_) => node.number::<usize>(attribute)?,
        None => 0,
    };
    positions.get(place).copied().flatten()
}

fn parse_window(node: &Node, positions: &[Option<SheetId>]) -> WorkbookWindow {
    WorkbookWindow {
        active_sheet: sheet_at(node, "activeTab", positions),
        first_sheet: sheet_at(node, "firstSheet", positions),
        tab_ratio: node.number("tabRatio").unwrap_or(600),
        shows_tabs: node.flag("showSheetTabs", true),
        shows_horizontal_scroll_bar: node.flag("showHorizontalScroll", true),
        shows_vertical_scroll_bar: node.flag("showVerticalScroll", true),
    }
}

/// Reads what the window shows. `positions` has the sheets in the order of the workbook.
pub(super) fn read_window(xml: &[u8], positions: &[Option<SheetId>]) -> WorkbookWindow {
    let read = || {
        let children = worksheet_children(xml).ok()?;
        let views = children
            .iter()
            .find(|child| child.local_name == b"bookViews")?;
        let node = parse_node(&xml[views.span.clone()], None).ok()?;
        Some(parse_window(node.child("workbookView")?, positions))
    };
    read().unwrap_or_default()
}

/// The workbook with what the window shows where the model has it another way, or nothing where it
/// does not. A sheet that says how a window shows it needs a window: `needs_window`.
pub(super) fn write_window(
    xml: &[u8],
    positions: &[Option<SheetId>],
    window: &WorkbookWindow,
    needs_window: bool,
) -> OmResult<Option<Vec<u8>>> {
    let children = worksheet_children(xml)?;
    let prefix = String::from_utf8_lossy(&crate::xml::root_element_prefix(xml)).into_owned();
    let fresh = format!("<{prefix}bookViews><{prefix}workbookView/></{prefix}bookViews>");
    let source = children
        .iter()
        .find(|child| child.local_name == b"bookViews");
    let fragment = source.map_or(fresh.as_bytes(), |child| &xml[child.span.clone()]);
    let mut node = parse_node(fragment, None)?;
    let mut fragment = fragment;
    let is_missing = node.child("workbookView").is_none();
    if is_missing {
        fragment = fresh.as_bytes();
        node = parse_node(fragment, None)?;
    }
    let Some(view) = node.child("workbookView") else {
        return Ok(None);
    };
    let is_missing = is_missing || source.is_none();
    let old = if is_missing {
        WorkbookWindow::default()
    } else {
        parse_window(view, positions)
    };
    if old == *window && !(is_missing && needs_window) {
        return Ok(None);
    }
    let place = |sheet: Option<SheetId>| {
        let place = positions.iter().position(|found| *found == sheet)?;
        (sheet.is_some() && place > 0).then(|| place.to_string())
    };
    let mut changes = Vec::<(&str, Option<String>)>::new();
    for (name, old, new, default) in [
        (
            "showHorizontalScroll",
            old.shows_horizontal_scroll_bar,
            window.shows_horizontal_scroll_bar,
            true,
        ),
        (
            "showVerticalScroll",
            old.shows_vertical_scroll_bar,
            window.shows_vertical_scroll_bar,
            true,
        ),
        ("showSheetTabs", old.shows_tabs, window.shows_tabs, true),
    ] {
        if old != new {
            changes.push((name, (new != default).then(|| u8::from(new).to_string())));
        }
    }
    if old.tab_ratio != window.tab_ratio {
        changes.push(("tabRatio", Some(window.tab_ratio.to_string())));
    }
    if old.first_sheet != window.first_sheet {
        changes.push(("firstSheet", place(window.first_sheet)));
    }
    if old.active_sheet != window.active_sheet {
        changes.push(("activeTab", place(window.active_sheet)));
    }
    let tag = with_attributes(&fragment[view.open.clone()], &changes)?;
    let element = replace_spans(fragment, vec![(view.open.clone(), tag)]);
    let span = match source {
        Some(source) => source.span.clone(),
        // Views come right before the sheets.
        None => {
            let Some(sheets) = children.iter().find(|child| child.local_name == b"sheets") else {
                return Ok(None);
            };
            sheets.span.start..sheets.span.start
        }
    };
    Ok(Some(replace_spans(xml, vec![(span, element)])))
}
