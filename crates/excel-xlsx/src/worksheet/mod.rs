mod cell_metadata;
mod cell_text;
mod cells;
mod conditional_formats;
mod extensions;
mod filters;
mod formula_grammar;
mod frame;
mod layout;
mod layout_changes;
mod normalize;
mod prune;
mod table;
mod validations;

pub use cell_metadata::WorkbookCellMetadata;
pub(super) use cell_metadata::{
    SHEET_METADATA_CONTENT_TYPE, dynamic_array_cell_metadata_xml, parse_dynamic_array_cell_metadata,
};
pub(super) use cells::{
    cell_reference, collect_support_part_dimension_coords, format_cell_error,
    parse_bounded_a1_rect, parse_cell_reference, parse_worksheet_cells_with_cell_metadata,
    rect_reference, replay_shifts_on_ref, rewrite_worksheet_xml_with_cell_metadata,
};
#[cfg(test)]
pub(super) use cells::{parse_worksheet_cells, rewrite_worksheet_xml};
pub(super) use formula_grammar::{file_formula_to_model, model_formula_to_file};
pub(super) use frame::outside_sheet_data;
pub use layout::WorksheetLayout;
pub use layout_changes::DEFAULT_ROW_HEIGHT;
pub(super) use layout_changes::write_layout_changes;
pub(super) use normalize::normalize_worksheet_cell_records;
pub(super) use table::{resolve_table_structural_owners, save_tables};

#[cfg(test)]
pub(super) use table::parse_table;

#[cfg(test)]
pub(super) use cells::{
    compute_dimension_ref, compute_dimension_ref_with_preserved,
    extend_dimension_coords_from_reference, parse_cell_error,
};
