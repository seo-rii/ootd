use std::io::{Cursor, Seek, Write};

use office_common::{LoadOptions, OmError, OmResult, SaveOptions};
use office_opc::OpcPackage;

use super::{
    ActiveContentAuditManifest, ActiveContentPolicy, ActiveContentSaveOutput, LoadedXlsxWorkbook,
    PreparedXlsxSave, XlsxCodec, active_content::strip_active_content_from_package,
    collect_active_content_inventory, discover_workbook_main_document,
    ensure_package_relationship_closure, materialize_state_only_chart_graphs,
};

impl XlsxCodec {
    pub fn save(&self, workbook: &LoadedXlsxWorkbook, options: SaveOptions) -> OmResult<Vec<u8>> {
        Ok(self
            .save_with_active_content_audit(workbook, options)?
            .bytes)
    }

    pub fn save_with_active_content_audit(
        &self,
        workbook: &LoadedXlsxWorkbook,
        options: SaveOptions,
    ) -> OmResult<ActiveContentSaveOutput> {
        let mut output = Cursor::new(Vec::new());
        let audit = self.save_to_writer(workbook, options, &mut output)?;
        Ok(ActiveContentSaveOutput {
            bytes: output.into_inner(),
            audit,
        })
    }

    /// Writes a validated package directly to a fresh, seekable destination.
    ///
    /// A writer error can leave partial output. Use a temporary file for atomic replacement.
    /// Strip policy still reopens an intermediate package for the full input preflight.
    pub fn save_to_writer<W: Write + Seek>(
        &self,
        workbook: &LoadedXlsxWorkbook,
        options: SaveOptions,
        output: &mut W,
    ) -> OmResult<ActiveContentAuditManifest> {
        workbook.package.validate_content_type_cache()?;
        let current_inventory = collect_active_content_inventory(&workbook.package)?;
        let policy = options.active_content_policy;
        let observed = ActiveContentAuditManifest::observed(
            policy,
            workbook
                .active_content_inventory
                .kinds()
                .iter()
                .chain(current_inventory.kinds())
                .copied()
                .collect(),
        );
        if policy == ActiveContentPolicy::Refuse && !observed.detected_kinds.is_empty() {
            return Err(OmError::active_content_policy_refused(
                "active-content policy refused a workbook containing active-content artifacts",
            ));
        }

        let package = self.save_preserving_active_content(workbook, options)?;
        let (package, audit) = if policy == ActiveContentPolicy::Strip {
            let package = OpcPackage::from_bytes(&package.to_bytes()?)?;
            let main_document = discover_workbook_main_document(&package)?;
            let (package, mut audit) =
                strip_active_content_from_package(package, &main_document.part_uri)?;
            audit.detected_kinds = observed.detected_kinds;
            package.validate_content_types_for_save()?;
            ensure_package_relationship_closure(&package)?;
            (package, audit)
        } else {
            (package, observed)
        };
        package.write_to(output)?;
        Ok(audit)
    }

    pub fn prepare_save(
        &self,
        workbook: &LoadedXlsxWorkbook,
        options: SaveOptions,
    ) -> OmResult<PreparedXlsxSave> {
        self.prepare_save_owned(workbook.clone(), options)
    }

    /// Consumes an existing save snapshot, keeping the caller's live state intact.
    /// A successful result includes a baseline verified by reopening the exact output.
    pub fn prepare_save_owned(
        &self,
        workbook: LoadedXlsxWorkbook,
        options: SaveOptions,
    ) -> OmResult<PreparedXlsxSave> {
        let profile = options.profile;
        let active_content_policy = options.active_content_policy;
        let (mut next_state, output) = {
            let materialized = materialize_state_only_chart_graphs(workbook)?;
            let output = self.save_with_active_content_audit(&materialized, options)?;
            (materialized.state, output)
        };
        // Release the old package, opaque snapshots and source XML before decoding replacements.
        next_state.opaque_parts.clear();
        let sheet_ids = next_state
            .worksheets()
            .iter()
            .map(|sheet| sheet.id)
            .collect::<Vec<_>>();
        for &sheet_id in &sheet_ids {
            let data = next_state.worksheet_data_for_sheet_mut(sheet_id)?;
            data.source_xml = Vec::new();
            data.structural_owners = Default::default();
        }
        let mut next_loaded = self.load(
            &output.bytes,
            LoadOptions {
                profile,
                preserve_unknown_parts: true,
                read_calc_chain: true,
            },
        )?;
        if active_content_policy == ActiveContentPolicy::Strip {
            next_loaded
                .state
                .assign_workbook_id(next_state.model().id)?;
            next_loaded
                .state
                .set_display_name(next_state.model().display_name.clone());
        } else {
            for sheet_id in sheet_ids {
                let saved = next_loaded.state.worksheet_data_for_sheet_mut(sheet_id)?;
                next_state.rebase_worksheet_source(
                    sheet_id,
                    std::mem::take(&mut saved.source_xml),
                    std::mem::take(&mut saved.structural_owners),
                )?;
            }
            next_state.opaque_parts = std::mem::take(&mut next_loaded.state.opaque_parts);
            next_loaded.state = next_state;
        }
        Ok(PreparedXlsxSave {
            bytes: output.bytes,
            next_loaded,
            active_content_audit: output.audit,
        })
    }
}
