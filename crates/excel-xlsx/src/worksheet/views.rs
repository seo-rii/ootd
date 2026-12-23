//! What a window shows of a sheet, as `sheetViews` has it.

use super::super::xml_tree::{Node, parse_node, replace_spans, with_attributes};
use super::cells::{cell_reference, parse_bounded_a1_rect, parse_cell_reference, rect_reference};
use super::layout_changes::{Child, Edits};
use excel_model::{Pane, PanePosition, PaneSelection, PaneState, SheetView, ViewKind};
use office_common::{OmResult, Rect};
use std::ops::Range;

const POSITIONS: [(PanePosition, &str); 4] = [
    (PanePosition::TopLeft, "topLeft"),
    (PanePosition::TopRight, "topRight"),
    (PanePosition::BottomLeft, "bottomLeft"),
    (PanePosition::BottomRight, "bottomRight"),
];

fn position(node: &Node, attribute: &str) -> PanePosition {
    let name = node.attribute(attribute).unwrap_or_default();
    POSITIONS
        .iter()
        .find(|(_, found)| *found == name)
        .map_or(PanePosition::TopLeft, |(position, _)| *position)
}

fn position_name(position: PanePosition) -> Option<String> {
    POSITIONS[1..]
        .iter()
        .find(|(found, _)| *found == position)
        .map(|(_, name)| (*name).to_string())
}

fn cell(node: &Node, attribute: &str) -> (u32, u32) {
    node.attribute(attribute)
        .and_then(|reference| parse_cell_reference(reference.trim(), None).ok())
        .unwrap_or((1, 1))
}

/// The view that belongs to the workbook's first window, which is the only one that is modeled.
fn first_view(views: &Node) -> Option<&Node> {
    let mut found = views.children.iter().filter(|child| child.is("sheetView"));
    let first = found.clone().next();
    found
        .find(|view| view.number::<u32>("workbookViewId") == Some(0))
        .or(first)
}

fn parse_view(node: &Node) -> SheetView {
    let zoom = |name: &str| node.number::<u32>(name);
    let pane = node.child("pane").map(|pane| {
        let split = |name: &str| {
            pane.number::<f64>(name)
                .filter(|split| split.is_finite() && *split > 0.0)
                .unwrap_or(0.0)
        };
        Pane {
            across: split("xSplit"),
            down: split("ySplit"),
            top_left: cell(pane, "topLeftCell"),
            active: position(pane, "activePane"),
            state: match pane.attribute("state") {
                Some("frozen") => PaneState::Frozen,
                Some("frozenSplit") => PaneState::FrozenSplit,
                _ => PaneState::Split,
            },
        }
    });
    let selections = node.children.iter().filter(|child| child.is("selection"));
    SheetView {
        is_selected: node.flag("tabSelected", false),
        kind: match node.attribute("view") {
            Some("pageBreakPreview") => ViewKind::PageBreakPreview,
            Some("pageLayout") => ViewKind::PageLayout,
            _ => ViewKind::Normal,
        },
        shows_gridlines: node.flag("showGridLines", true),
        shows_headings: node.flag("showRowColHeaders", true),
        shows_zeros: node.flag("showZeros", true),
        shows_formulas: node.flag("showFormulas", false),
        shows_outline: node.flag("showOutlineSymbols", true),
        is_right_to_left: node.flag("rightToLeft", false),
        zoom: zoom("zoomScale").unwrap_or(100),
        normal_zoom: zoom("zoomScaleNormal"),
        preview_zoom: zoom("zoomScaleSheetLayoutView"),
        layout_zoom: zoom("zoomScalePageLayoutView"),
        top_left: cell(node, "topLeftCell"),
        // A pane without a split is none.
        pane: pane.filter(|pane| pane.across > 0.0 || pane.down > 0.0),
        selections: selections.map(parse_selection).collect(),
    }
}

fn parse_selection(node: &Node) -> PaneSelection {
    // Some writers leave `#REF!` among the areas.
    let mut areas = node
        .attribute("sqref")
        .unwrap_or_default()
        .split_whitespace()
        .filter_map(|area| parse_bounded_a1_rect(area, "worksheet", "selection").ok())
        .collect::<Vec<_>>();
    let cell = cell(node, "activeCell");
    if areas.is_empty() {
        areas.push(Rect::single_cell(cell.0, cell.1));
    }
    PaneSelection {
        pane: position(node, "pane"),
        cell,
        cell_area: node.number("activeCellId").unwrap_or(0),
        areas,
    }
}

/// Reads what the window shows of a sheet. A view that cannot be read shows the sheet from its
/// first cell on.
pub(super) fn read_view(xml: &[u8], children: &[Child]) -> SheetView {
    children
        .iter()
        .find(|child| child.local_name == b"sheetViews")
        .and_then(|child| parse_node(&xml[child.span.clone()], None).ok())
        .and_then(|views| first_view(&views).map(parse_view))
        .unwrap_or_default()
}

/// Writes what the window shows of a sheet where the model has it another way than the source.
pub(super) fn write_view(
    xml: &[u8],
    children: &[Child],
    view: &SheetView,
    prefix: &str,
    edits: &mut Edits,
) -> OmResult<()> {
    let fresh = format!(
        "<{prefix}sheetViews><{prefix}sheetView workbookViewId=\"0\"/></{prefix}sheetViews>"
    );
    let old = children
        .iter()
        .find(|child| child.local_name == b"sheetViews");
    let (span, fragment) = match old {
        Some(old) => (old.span.clone(), &xml[old.span.clone()]),
        None => {
            let Some(first) = children.first() else {
                return Ok(());
            };
            let place = children
                .iter()
                .filter(|child| matches!(child.local_name.as_slice(), b"sheetPr" | b"dimension"))
                .map(|child| child.span.end)
                .max()
                .unwrap_or(first.span.start);
            (place..place, fresh.as_bytes())
        }
    };
    let views = parse_node(fragment, None)?;
    let (views, fragment) = match first_view(&views) {
        Some(_) => (views, fragment),
        None => (parse_node(fresh.as_bytes(), None)?, fresh.as_bytes()),
    };
    let Some(node) = first_view(&views) else {
        return Ok(());
    };
    let old = parse_view(node);
    if old == *view {
        return Ok(());
    }
    let mut changed = Vec::new();
    view_attributes(&old, view, fragment, node, &mut changed)?;
    let has_other_panes = old.pane != view.pane || old.selections != view.selections;
    if has_other_panes {
        for child in &node.children {
            if child.is("pane") || child.is("selection") || child.is("pivotSelection") {
                changed.push((child.span.clone(), Vec::new()));
            }
        }
        put_first(
            node,
            fragment,
            panes_xml(view, prefix)?,
            &format!("{prefix}sheetView"),
            &mut changed,
        );
    }
    edits.push((span, replace_spans(fragment, changed)));
    Ok(())
}

/// Puts content at the start of an element, whose start tag may be changed as well.
fn put_first(
    node: &Node,
    xml: &[u8],
    content: Vec<u8>,
    name: &str,
    edits: &mut Vec<(Range<usize>, Vec<u8>)>,
) {
    if content.is_empty() {
        return;
    }
    if node.open != node.span {
        edits.push((node.open.end..node.open.end, content));
        return;
    }
    let mut tag = edits
        .iter()
        .position(|(span, _)| *span == node.open)
        .map_or_else(
            || xml[node.open.clone()].to_vec(),
            |index| edits.remove(index).1,
        );
    // An empty element gets an end tag.
    tag.truncate(tag.len() - b"/>".len());
    while tag.last() == Some(&b' ') {
        tag.pop();
    }
    tag.push(b'>');
    tag.extend(content);
    tag.extend(format!("</{name}>").bytes());
    edits.push((node.open.clone(), tag));
}

fn view_attributes(
    old: &SheetView,
    new: &SheetView,
    xml: &[u8],
    node: &Node,
    edits: &mut Vec<(Range<usize>, Vec<u8>)>,
) -> OmResult<()> {
    let mut changes = Vec::<(&str, Option<String>)>::new();
    let flags = [
        ("tabSelected", old.is_selected, new.is_selected, false),
        (
            "showGridLines",
            old.shows_gridlines,
            new.shows_gridlines,
            true,
        ),
        (
            "showRowColHeaders",
            old.shows_headings,
            new.shows_headings,
            true,
        ),
        ("showZeros", old.shows_zeros, new.shows_zeros, true),
        (
            "showFormulas",
            old.shows_formulas,
            new.shows_formulas,
            false,
        ),
        (
            "showOutlineSymbols",
            old.shows_outline,
            new.shows_outline,
            true,
        ),
        (
            "rightToLeft",
            old.is_right_to_left,
            new.is_right_to_left,
            false,
        ),
    ];
    for (name, old, new, default) in flags {
        if old != new {
            changes.push((name, (new != default).then(|| u8::from(new).to_string())));
        }
    }
    if old.kind != new.kind {
        let kind = match new.kind {
            ViewKind::Normal => None,
            ViewKind::PageBreakPreview => Some("pageBreakPreview".to_string()),
            ViewKind::PageLayout => Some("pageLayout".to_string()),
        };
        changes.push(("view", kind));
    }
    if old.zoom != new.zoom {
        changes.push(("zoomScale", Some(new.zoom.to_string())));
    }
    for (name, old, new) in [
        ("zoomScaleNormal", old.normal_zoom, new.normal_zoom),
        (
            "zoomScaleSheetLayoutView",
            old.preview_zoom,
            new.preview_zoom,
        ),
        ("zoomScalePageLayoutView", old.layout_zoom, new.layout_zoom),
    ] {
        if old != new {
            changes.push((name, new.map(|zoom| zoom.to_string())));
        }
    }
    if old.top_left != new.top_left {
        let (row, column) = new.top_left;
        let place = (new.top_left != (1, 1)).then(|| cell_reference(row, column));
        changes.push(("topLeftCell", place));
    }
    if !changes.is_empty() {
        edits.push((
            node.open.clone(),
            with_attributes(&xml[node.open.clone()], &changes)?,
        ));
    }
    Ok(())
}

fn panes_xml(view: &SheetView, prefix: &str) -> OmResult<Vec<u8>> {
    let mut output = Vec::new();
    if let Some(pane) = view.pane {
        let split = |split: f64| (split > 0.0).then(|| split.to_string());
        let state = match pane.state {
            PaneState::Split => None,
            PaneState::Frozen => Some("frozen".to_string()),
            PaneState::FrozenSplit => Some("frozenSplit".to_string()),
        };
        output.extend(with_attributes(
            format!("<{prefix}pane/>").as_bytes(),
            &[
                ("xSplit", split(pane.across)),
                ("ySplit", split(pane.down)),
                (
                    "topLeftCell",
                    Some(cell_reference(pane.top_left.0, pane.top_left.1)),
                ),
                ("activePane", position_name(pane.active)),
                ("state", state),
            ],
        )?);
    }
    for selection in &view.selections {
        let areas = selection
            .areas
            .iter()
            .map(rect_reference)
            .collect::<Vec<_>>();
        output.extend(with_attributes(
            format!("<{prefix}selection/>").as_bytes(),
            &[
                ("pane", position_name(selection.pane)),
                (
                    "activeCell",
                    Some(cell_reference(selection.cell.0, selection.cell.1)),
                ),
                (
                    "activeCellId",
                    (selection.cell_area > 0).then(|| selection.cell_area.to_string()),
                ),
                ("sqref", Some(areas.join(" "))),
            ],
        )?);
    }
    Ok(output)
}

#[cfg(test)]
mod tests {
    use super::super::{read_presentation, write_presentation};
    use super::*;
    use excel_model::WorksheetData;

    const HEAD: &str =
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">";

    fn sheet(content: &str) -> (String, WorksheetData) {
        let xml = format!("{HEAD}{content}</worksheet>");
        let mut data = WorksheetData::default();
        read_presentation(xml.as_bytes(), &mut data.structural_owners);
        (xml, data)
    }

    /// The sheet's content after a change, which must read back as the model has it.
    fn changed(content: &str, change: impl FnOnce(&mut WorksheetData)) -> String {
        let (xml, mut data) = sheet(content);
        change(&mut data);
        let output = write_presentation(xml.as_bytes(), &data).unwrap();
        let mut again = WorksheetData::default();
        read_presentation(&output, &mut again.structural_owners);
        assert_eq!(again.view(), data.view());
        assert_eq!(again.page_setup(), data.page_setup());
        let output = String::from_utf8(output).unwrap();
        let output = output.strip_prefix(HEAD).unwrap();
        output.strip_suffix("</worksheet>").unwrap().to_string()
    }

    #[test]
    fn a_view_reads_as_the_file_has_it() {
        let (_, data) = sheet(
            "<sheetViews><sheetView showGridLines=\"0\" tabSelected=\"1\" view=\"pageBreakPreview\" \
             zoomScale=\"60\" zoomScaleNormal=\"85\" topLeftCell=\"B3\" workbookViewId=\"0\">\
             <pane xSplit=\"1\" ySplit=\"2\" topLeftCell=\"D9\" activePane=\"bottomRight\" state=\"frozen\"/>\
             <selection pane=\"topRight\"/><selection pane=\"bottomRight\" activeCell=\"F7\" \
             activeCellId=\"1\" sqref=\"A1 #REF! E5:F7\"/></sheetView></sheetViews><sheetData/>",
        );
        let view = data.view();
        assert!(view.is_selected && !view.shows_gridlines && view.shows_headings);
        assert_eq!(view.kind, ViewKind::PageBreakPreview);
        assert_eq!((view.zoom, view.normal_zoom), (60, Some(85)));
        assert_eq!((view.top_left, view.scroll_position()), ((3, 2), (9, 4)));
        assert_eq!(data.split(), (2, 1));
        let (cell, areas) = view.selection();
        assert_eq!(cell, (7, 6));
        assert_eq!(
            areas.iter().map(rect_reference).collect::<Vec<_>>(),
            ["A1", "E5:F7"]
        );
    }

    #[test]
    fn only_what_changed_is_written() {
        let source = "<sheetPr/><sheetViews><sheetView colorId=\"64\" workbookViewId=\"0\"><selection activeCell=\"C3\" sqref=\"C3\"/><extLst/></sheetView></sheetViews><sheetData/>";
        assert_eq!(
            changed(source, |data| {
                data.change_view(|view| view.shows_gridlines = false);
            }),
            source.replace(
                "workbookViewId=\"0\"",
                "workbookViewId=\"0\" showGridLines=\"0\""
            )
        );
        let frozen = changed(source, |data| {
            data.set_panes(2, 1, PaneState::Frozen);
        });
        assert!(
            frozen.contains(
                "<pane xSplit=\"1\" ySplit=\"2\" topLeftCell=\"B3\" activePane=\"bottomRight\" state=\"frozen\"/>\
                 <selection pane=\"topRight\" activeCell=\"B1\" sqref=\"B1\"/>\
                 <selection pane=\"bottomLeft\" activeCell=\"A3\" sqref=\"A3\"/>\
                 <selection pane=\"bottomRight\" activeCell=\"C3\" sqref=\"C3\"/><extLst/>"
            ),
            "{frozen}"
        );
        assert_eq!(
            changed(&frozen, |data| {
                data.freeze(false);
            }),
            source
        );
    }

    #[test]
    fn a_sheet_without_a_view_gets_one_in_its_place() {
        let view = "<sheetViews><sheetView workbookViewId=\"0\" zoomScale=\"80\" zoomScaleNormal=\"80\"/></sheetViews>";
        for (source, expected) in [
            ("<sheetData/>", format!("{view}<sheetData/>")),
            (
                "<sheetPr/><dimension ref=\"A1\"/><cols/><sheetData/>",
                format!("<sheetPr/><dimension ref=\"A1\"/>{view}<cols/><sheetData/>"),
            ),
        ] {
            let output = changed(source, |data| {
                data.change_view(|view| view.set_zoom(80));
            });
            assert_eq!(output, expected);
        }
        assert_eq!(
            changed(
                "<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews><sheetData/>",
                |data| {
                    data.change_view(|view| view.select(vec![Rect::single_cell(2, 2)]));
                }
            ),
            "<sheetViews><sheetView workbookViewId=\"0\"><selection activeCell=\"B2\" sqref=\"B2\"/></sheetView></sheetViews><sheetData/>"
        );
    }
}
