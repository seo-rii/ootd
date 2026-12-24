//! Reading a sheet of a workbook with the parts that belong to it.

use super::dialect::{OoxmlDialect, OoxmlRelationshipKind, relationship_type_is};
use super::relationships::{RelationshipEntry, parse_relationship_entries_for_part};
use super::shared_strings::parse_shared_strings;
use super::worksheet::{
    normalize_worksheet_cell_records, parse_worksheet_cells_with_cell_metadata, read_owned_parts,
    read_presentation,
};
use super::{
    SheetDrawingSupportParts, WorkbookMainDocument, WorksheetSupportParts,
    collect_sheet_drawing_support_parts, collect_workbook_cell_metadata,
    collect_worksheet_support_parts, parse_worksheet_relationship_ids,
    relationship_target_mode_is_external, validate_xml_root_namespace,
};
use excel_model::WorksheetData;
use office_common::{CellValue, OmError, OmErrorCode, OmResult, SharedBytes, SheetKind};
use office_opc::OpcPackage;
use std::collections::BTreeSet;

/// What the cells of all worksheets refer to.
pub(crate) struct SheetReader {
    dialect: OoxmlDialect,
    pub(crate) shared_strings: Vec<CellValue>,
    dynamic_array_indices: BTreeSet<u32>,
}

/// A sheet as its parts have it.
pub(crate) struct SheetContent {
    pub(crate) data: WorksheetData,
    pub(crate) support_parts: Option<WorksheetSupportParts>,
    pub(crate) drawing_support_parts: Option<SheetDrawingSupportParts>,
}

/// The name of the part with the shared strings, if the workbook has one.
pub(crate) fn shared_strings_part_uri(
    package: &OpcPackage,
    main_document: &WorkbookMainDocument,
    relationships: &[RelationshipEntry],
) -> OmResult<Option<String>> {
    let mut found = relationships.iter().filter(|relationship| {
        relationship_type_is(
            main_document.dialect,
            &relationship.relationship_type,
            OoxmlRelationshipKind::SharedStrings,
        )
    });
    let relationship = found.next();
    if found.next().is_some() {
        return Err(OmError::parse(format!(
            "{} contains multiple sharedStrings relationships",
            main_document.relationships_part_uri
        )));
    }
    let Some(relationship) = relationship else {
        const USUAL_NAME: &str = "xl/sharedStrings.xml";
        let is_there =
            main_document.dialect == OoxmlDialect::Transitional && package.contains(USUAL_NAME);
        return Ok(is_there.then(|| USUAL_NAME.to_string()));
    };
    if relationship_target_mode_is_external(relationship.target_mode.as_deref()) {
        return Err(OmError::parse(
            "workbook sharedStrings relationship must target an internal part",
        ));
    }
    if !package.contains(&relationship.target) {
        return Err(OmError::parse(format!(
            "workbook sharedStrings relationship target is missing: {}",
            relationship.target
        )));
    }
    Ok(Some(relationship.target.clone()))
}

/// The relationships of the workbook part.
pub(crate) fn workbook_relationships(
    package: &OpcPackage,
    main_document: &WorkbookMainDocument,
) -> OmResult<Vec<RelationshipEntry>> {
    let part = package.part(&main_document.relationships_part_uri);
    let entries = part
        .map(|part| parse_relationship_entries_for_part(&part.bytes, &main_document.part_uri))
        .transpose()?;
    Ok(entries.unwrap_or_default())
}

impl SheetReader {
    pub(crate) fn of(
        package: &OpcPackage,
        main_document: &WorkbookMainDocument,
        relationships: &[RelationshipEntry],
    ) -> OmResult<Self> {
        let dialect = main_document.dialect;
        let namespace = dialect.spreadsheetml_namespace();
        let shared_strings = shared_strings_part_uri(package, main_document, relationships)?
            .and_then(|part_uri| package.part(&part_uri))
            .map(|part| {
                validate_xml_root_namespace(&part.bytes, b"sst", namespace, &part.name)?;
                parse_shared_strings(&part.bytes, namespace)
            })
            .transpose()?;
        let metadata = collect_workbook_cell_metadata(relationships, package, dialect)?;
        Ok(Self {
            dialect,
            shared_strings: shared_strings.unwrap_or_default(),
            dynamic_array_indices: metadata.dynamic_array_indices,
        })
    }

    pub(crate) fn read(
        &self,
        package: &OpcPackage,
        kind: SheetKind,
        part_uri: &str,
    ) -> OmResult<SheetContent> {
        let part = package.part(part_uri).ok_or_else(|| {
            OmError::new(
                OmErrorCode::Parse,
                format!("sheet part is missing: {part_uri}"),
            )
        })?;
        let (data, support_parts) = if kind == SheetKind::Worksheet {
            let data = self.read_worksheet(package, part_uri, &part.bytes)?;
            let parts = collect_worksheet_support_parts(part_uri, package, self.dialect)?;
            (data, Some(parts))
        } else {
            let mut data = WorksheetData {
                source_xml: part.bytes.clone(),
                ..WorksheetData::default()
            };
            read_presentation(&data.source_xml, &mut data.structural_owners);
            (data, None)
        };
        let drawings = collect_sheet_drawing_support_parts(part_uri, package, self.dialect)?;
        let has_drawings = kind == SheetKind::ChartSheet || !drawings.is_empty();
        Ok(SheetContent {
            data,
            support_parts,
            drawing_support_parts: has_drawings.then_some(drawings),
        })
    }

    fn read_worksheet(
        &self,
        package: &OpcPackage,
        part_uri: &str,
        xml: &SharedBytes,
    ) -> OmResult<WorksheetData> {
        let namespace = self.dialect.spreadsheetml_namespace();
        validate_xml_root_namespace(xml, b"worksheet", namespace, part_uri)?;
        let parse_cells = |source_xml: &[u8]| {
            parse_worksheet_cells_with_cell_metadata(
                source_xml,
                &self.shared_strings,
                namespace,
                part_uri,
                &self.dynamic_array_indices,
            )
        };
        // The package part keeps its source spelling. Only the copy that edits are written into
        // takes the canonical one.
        let (mut parsed, source_xml) = match parse_cells(xml) {
            Ok(parsed) => (parsed, xml.clone()),
            Err(error) => match normalize_worksheet_cell_records(xml, namespace)? {
                Some(source_xml) => (parse_cells(&source_xml)?, source_xml.into()),
                None => return Err(error),
            },
        };
        parsed.structural_owners.undecoded_drawings = self.dialect == OoxmlDialect::Strict
            && !parse_worksheet_relationship_ids(xml, b"drawing")?.is_empty();
        read_owned_parts(
            &mut parsed.structural_owners,
            part_uri,
            package,
            self.dialect,
        )?;
        Ok(WorksheetData {
            cells: parsed.cells,
            source_xml,
            dynamic_array_formulas: parsed.dynamic_array_formulas,
            spill_ranges: parsed.spill_ranges,
            spill_owners: parsed.spill_owners,
            formula_groups: parsed.formula_groups,
            structural_owners: parsed.structural_owners,
            ..WorksheetData::default()
        })
    }
}
