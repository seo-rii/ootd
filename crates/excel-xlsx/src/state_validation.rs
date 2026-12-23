//! Checks of the workbook state against the package it belongs to.
//!
//! Real workbooks carry small inconsistencies that spreadsheet applications open: cell styles
//! without a `cellXfs` entry, drawing objects that share an id. Loading records them as source
//! defects, so a save may keep them but not add others.

use super::{WorkbookSupportParts, cell_reference};
use excel_model::{DrawingModel, DrawingObjectModel, WorkbookState};
use office_common::{DrawingId, ExcelLimits, OmError, OmErrorCode, OmResult};
use office_opc::OpcPackage;
use std::collections::BTreeSet;

/// Records the inconsistencies a workbook was loaded with.
pub(super) fn record_source_defects(
    package: &mut OpcPackage,
    state: &WorkbookState,
    support_parts: &WorkbookSupportParts,
) {
    record_source_dangling_cell_styles(package, state, support_parts);
    for drawing in state.drawings.values() {
        record_source_duplicate_objects(package, drawing);
    }
}

/// Records the numbers that several objects of a loaded drawing have.
pub(super) fn record_source_duplicate_objects(package: &mut OpcPackage, drawing: &DrawingModel) {
    let mut ids = BTreeSet::new();
    for id in drawing.objects.iter().filter_map(object_non_visual_id) {
        if !ids.insert(id) {
            package.record_source_defect(duplicate_drawing_object_key(drawing.id, id));
        }
    }
}

fn object_non_visual_id(object: &DrawingObjectModel) -> Option<u32> {
    match object {
        DrawingObjectModel::ChartFrame(chart_object) => chart_object.non_visual_id,
        DrawingObjectModel::UnsupportedRaw { non_visual_id, .. } => *non_visual_id,
    }
}

/// The source defect of drawing objects that share a DrawingML non-visual id.
pub(super) fn duplicate_drawing_object_key(drawing_id: DrawingId, non_visual_id: u32) -> String {
    format!(
        "duplicate-drawing-object-id:{}:{non_visual_id}",
        drawing_id.0
    )
}

/// Records the cell styles without a `cellXfs` entry that a workbook was loaded with. Spreadsheet
/// applications open such cells, so a save may keep these styles but not refer to others.
fn record_source_dangling_cell_styles(
    package: &mut OpcPackage,
    state: &WorkbookState,
    support_parts: &WorkbookSupportParts,
) {
    let Some(styles_summary) = &support_parts.styles_summary else {
        return;
    };
    let dangling = state
        .worksheet_data()
        .values()
        .flat_map(|data| data.cells.values())
        .filter_map(|cell| cell.style_id)
        .filter(|style_id| style_id.0 as usize >= styles_summary.cell_xfs.len())
        .collect::<BTreeSet<_>>();
    for style_id in dangling {
        package.record_source_defect(dangling_cell_style_key(style_id));
    }
}

fn dangling_cell_style_key(style_id: office_common::StyleId) -> String {
    format!("dangling-cell-style:{}", style_id.0)
}

pub(super) fn ensure_workbook_grid_coordinates_are_valid(state: &WorkbookState) -> OmResult<()> {
    for (&sheet_id, worksheet) in state.worksheet_data() {
        let validate_coordinate = |kind: &str, (row, col): (u32, u32)| {
            ExcelLimits::validate_cell(row, col).map_err(|error| {
                OmError::new(
                    OmErrorCode::InvalidState,
                    format!(
                        "worksheet {} {kind} coordinate R{row}C{col} is invalid: {}",
                        sheet_id.0, error.message
                    ),
                )
            })
        };

        for &coordinate in worksheet.cells.keys() {
            validate_coordinate("cell", coordinate)?;
        }
        for &coordinate in &worksheet.dirty_cells {
            validate_coordinate("dirty cell", coordinate)?;
        }
        for &coordinate in &worksheet.dynamic_array_formulas {
            validate_coordinate("dynamic-array anchor", coordinate)?;
        }
        for (&anchor, &spill_range) in &worksheet.spill_ranges {
            validate_coordinate("spill anchor", anchor)?;
            ExcelLimits::validate_rect(spill_range).map_err(|error| {
                OmError::new(
                    OmErrorCode::InvalidState,
                    format!(
                        "worksheet {} spill range at R{}C{} is invalid: {}",
                        sheet_id.0, anchor.0, anchor.1, error.message
                    ),
                )
            })?;
        }
        for (&child, &anchor) in &worksheet.spill_owners {
            validate_coordinate("spill child", child)?;
            validate_coordinate("spill owner", anchor)?;
        }
    }

    Ok(())
}

pub(super) fn ensure_workbook_style_ids_are_valid(
    package: &OpcPackage,
    state: &WorkbookState,
    support_parts: &WorkbookSupportParts,
) -> OmResult<()> {
    let Some(styles_summary) = &support_parts.styles_summary else {
        return Ok(());
    };

    for worksheet in state.worksheets() {
        let Some(worksheet_data) = state.worksheet_data().get(&worksheet.id) else {
            continue;
        };
        for (&(row, col), cell) in &worksheet_data.cells {
            let Some(style_id) = cell.style_id else {
                continue;
            };
            if style_id.0 as usize >= styles_summary.cell_xfs.len()
                && !package.has_source_defect(&dangling_cell_style_key(style_id))
            {
                let worksheet_context = worksheet.part_uri.as_deref().map_or_else(
                    || worksheet.name.clone(),
                    |part_uri| format!("{} ({part_uri})", worksheet.name),
                );
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!(
                        "worksheet {} cell {} has style id {} outside styles.xml cellXfs range {}",
                        worksheet_context,
                        cell_reference(row, col),
                        style_id.0,
                        styles_summary.cell_xfs.len()
                    ),
                ));
            }
        }
    }

    Ok(())
}
