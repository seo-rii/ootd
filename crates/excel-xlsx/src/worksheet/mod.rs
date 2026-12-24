mod cell_metadata;
mod cell_moves;
pub(crate) mod cell_text;
mod cell_writer;
mod cells;
mod conditional_formats;
mod extensions;
mod filters;
mod formula_grammar;
mod frame;
mod hyperlink_summaries;
mod hyperlinks;
mod layout;
mod layout_changes;
mod normalize;
mod notes;
mod page_setup;
mod prune;
mod source_cells;
mod sparklines;
mod structure;
mod table;
mod threads;
mod validations;
mod views;

pub use cell_metadata::WorkbookCellMetadata;
pub(super) use cell_metadata::{
    SHEET_METADATA_CONTENT_TYPE, dynamic_array_cell_metadata_xml, parse_dynamic_array_cell_metadata,
};
pub(super) use cell_text::{decode_cell_text, encode_cell_text};
#[cfg(test)]
pub(super) use cells::{ParsedWorksheetCells, parse_worksheet_cells, rewrite_worksheet_xml};
pub(super) use cells::{
    cell_reference, collect_support_part_dimension_coords, format_cell_error,
    parse_bounded_a1_rect, parse_cell_reference, parse_worksheet_cells_with_cell_metadata,
    rect_reference, replay_shifts_on_ref, rewrite_worksheet_xml_with_cell_metadata,
};
pub(super) use formula_grammar::{file_formula_to_model, model_formula_to_file};
pub(super) use frame::outside_sheet_data;
pub(super) use hyperlink_summaries::{
    parse_worksheet_hyperlink_reference_relationship_ids, parse_worksheet_hyperlink_refs,
    parse_worksheet_hyperlink_summaries, parse_worksheet_hyperlinks_part_summary,
};
pub use layout::WorksheetLayout;
pub use layout_changes::DEFAULT_ROW_HEIGHT;
pub(super) use layout_changes::{worksheet_children, write_layout_changes};
pub(super) use normalize::normalize_worksheet_cell_records;

use super::dialect::OoxmlDialect;
use super::package_parts::PartRelationships;
use excel_model::{WorksheetData, WorksheetStructuralOwners};
use office_common::OmResult;
use office_opc::OpcPackage;

/// Reads how a sheet is shown and printed. Every kind of sheet has this.
pub(super) fn read_presentation(xml: &[u8], owners: &mut WorksheetStructuralOwners) {
    let xml = outside_sheet_data(xml);
    let Ok(children) = worksheet_children(&xml) else {
        return;
    };
    owners.view = views::read_view(&xml, &children);
    owners.page_setup = page_setup::read_page_setup(&xml, &children);
}

/// The sheet with the model's changes to how it is shown and printed. Nothing else is touched, so
/// a sheet whose cells did not change keeps the rest of its bytes.
pub(super) fn write_presentation(xml: &[u8], worksheet: &WorksheetData) -> OmResult<Vec<u8>> {
    let changes = &worksheet.layout_changes;
    let owners = &worksheet.structural_owners;
    let children = worksheet_children(xml)?;
    let prefix = String::from_utf8_lossy(&super::xml::root_element_prefix(xml)).into_owned();
    let mut edits = Vec::new();
    if changes.view {
        views::write_view(xml, &children, &owners.view, &prefix, &mut edits)?;
    }
    if changes.page_setup {
        page_setup::write_page_setup(xml, &children, &owners.page_setup, &prefix, &mut edits)?;
    }
    Ok(super::xml_tree::replace_spans(xml, edits))
}

/// Reads what a worksheet has in parts of its own, or needs them for: tables, links, and notes.
pub(super) fn read_owned_parts(
    owners: &mut WorksheetStructuralOwners,
    part_uri: &str,
    package: &OpcPackage,
    dialect: OoxmlDialect,
) -> OmResult<()> {
    table::resolve_table_structural_owners(owners, part_uri, package, dialect)?;
    let entries = PartRelationships::of(package, part_uri)?.entries()?;
    owners.hyperlinks = hyperlinks::read_hyperlinks(package, part_uri, &entries)?;
    owners.notes = notes::read_notes(package, part_uri, &entries, dialect)?;
    owners.number_annotations();
    Ok(())
}

/// Writes the tables, links, and notes that changed into their parts and the worksheet.
pub(super) fn save_owned_parts(
    package: &mut OpcPackage,
    part_uri: &str,
    worksheet: &WorksheetData,
    dialect: OoxmlDialect,
) -> OmResult<()> {
    table::save_tables(package, part_uri, worksheet, dialect)?;
    hyperlinks::save_hyperlinks(package, part_uri, worksheet, dialect)?;
    notes::save_notes(package, part_uri, worksheet, dialect)
}

#[cfg(test)]
pub(super) use table::{parse_table, resolve_table_structural_owners};

#[cfg(test)]
pub(super) use cells::{
    compute_dimension_ref, compute_dimension_ref_with_preserved,
    extend_dimension_coords_from_reference, parse_cell_error,
};
