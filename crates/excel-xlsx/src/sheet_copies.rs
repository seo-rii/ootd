//! Taking copies of sheets into a workbook with all parts that belong to them.
//!
//! The copies come from a saved workbook in which the sheets already are their copies, see
//! [`SheetCopies`]. Their parts are taken over as they are, so that a copy has everything that
//! its sheet has, and are then read like those of any other sheet.

use super::book_links::{BookPlace, LinkNumbers};
use super::package_parts::{PartRelationships, add_part, add_part_by_extension, unused_part_uri};
use super::pivot_caches::require_source_in_cells;
use super::reference_shift::pivot_table_ranges;
use super::relationships::{
    RelationshipEntry, dangling_relationship_key, relationship_target_is_location,
    relationships_part_uri_for_part, was_dangling_in_source,
};
use super::sheet_reading::{SheetReader, workbook_relationships};
use super::state_validation::record_source_duplicate_objects;
use super::worksheet::worksheet_children;
use super::xml_tree::{Node, appended, parse_node, parse_root, replace_spans, with_attributes};
use super::{
    LoadedXlsxWorkbook, OoxmlDialect, build_chart_model_overlay, discover_workbook_main_document,
    format_sheet_visibility_state, relationship_target_mode_is_external,
};
use crate::chart_graph::relative_relationship_target;
use excel_model::{DrawingObjectModel, SheetCopies, WorkbookState};
use office_common::{
    ChartId, ChartObjectId, DefinedName, DrawingId, DrawingObjectId, NameScope, NameValidationMode,
    OmError, OmResult, SheetId, WorksheetModel,
};
use office_opc::OpcPackage;
use quick_xml::escape::escape;
use std::collections::BTreeMap;

const OFFICE_RELATIONSHIPS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// What becomes of a part that a copied part has a relationship to.
enum Fate {
    /// The copy gets one of its own.
    Copied,
    /// The copy shares it with others.
    Shared,
    /// There can be only one, which stays where it is.
    LeftOut,
}

/// The last segment of a relationship's type.
fn kind_of(relationship_type: &str) -> &str {
    relationship_type.rsplit('/').next().unwrap_or_default()
}

fn fate(kind: &str, is_foreign: bool) -> OmResult<Fate> {
    match kind {
        // Pivot tables of one workbook can have a cache in common.
        "pivotCacheDefinition" if !is_foreign => Ok(Fate::Shared),
        // An element of an XML map is in one place of the workbook.
        "tableSingleCells" => Ok(Fate::LeftOut),
        "slicer" | "timeline" => Err(OmError::unsupported(
            "a worksheet with slicers or timelines cannot be copied",
        )),
        _ => Ok(Fate::Copied),
    }
}

/// The parts of one sheet on their way into another package.
struct PartCopier<'a> {
    source: &'a OpcPackage,
    target: &'a mut OpcPackage,
    /// The names in the target by those in the source.
    names: BTreeMap<String, String>,
    /// Parts that are there, but whose relationships are not, with what they are.
    pending: Vec<(String, String)>,
    /// Whether the packages are those of two workbooks.
    is_foreign: bool,
}

impl PartCopier<'_> {
    /// Copies a part and everything that it needs, and returns the name of the copy.
    fn copy(&mut self, part_uri: &str, kind: &str) -> OmResult<String> {
        let name = self.place(part_uri, kind)?;
        while let Some((part_uri, kind)) = self.pending.pop() {
            self.copy_relationships(&part_uri, &kind)?;
        }
        Ok(name)
    }

    /// Puts a part into the target under a new name.
    fn place(&mut self, part_uri: &str, kind: &str) -> OmResult<String> {
        let part = self.source.part(part_uri).ok_or_else(|| {
            OmError::invalid_state(format!(
                "opaque relationship target part is missing: {part_uri}"
            ))
        })?;
        if let Some(name) = self.names.get(&part.name) {
            return Ok(name.clone());
        }
        if kind == "pivotCacheDefinition" {
            require_source_in_cells(self.source, &part.name)?;
        }
        let content_type = part
            .content_type
            .as_deref()
            .unwrap_or("application/octet-stream");
        let bytes = match kind {
            "table" => plain_table(&part.bytes)?,
            "worksheet" => without_code_name(&part.bytes)?,
            _ => part.bytes.clone(),
        };
        if kind == "image"
            && let Some(name) = self.same_image(content_type, &bytes)
        {
            self.names.insert(part.name.clone(), name.clone());
            return Ok(name);
        }
        let (stem, extension) = part.name.rsplit_once('.').unwrap_or((&part.name, "bin"));
        let stem = stem.trim_end_matches(|character: char| character.is_ascii_digit());
        // A workbook has only one of these, and no number in its usual name.
        let is_single = matches!(kind, "styles" | "theme" | "person");
        let name = if is_single && !self.target.contains(&part.name) {
            part.name.clone()
        } else {
            unused_part_uri(self.target, stem, extension)
        };
        if extension.eq_ignore_ascii_case("xml") {
            add_part(self.target, &name, content_type, bytes)?;
        } else {
            add_part_by_extension(self.target, &name, content_type, bytes)?;
        }
        self.names.insert(part.name.clone(), name.clone());
        self.pending.push((part.name.clone(), kind.to_string()));
        Ok(name)
    }

    /// A picture that the target already has.
    fn same_image(&self, content_type: &str, bytes: &[u8]) -> Option<String> {
        let mut parts = self.target.parts().iter();
        let same = parts.find(|part| {
            part.content_type.as_deref() == Some(content_type)
                && part.bytes == bytes
                && relationships_part_uri_for_part(&part.name)
                    .is_none_or(|relationships| !self.target.contains(&relationships))
        })?;
        Some(same.name.clone())
    }

    fn copy_relationships(&mut self, part_uri: &str, kind: &str) -> OmResult<()> {
        let Some(relationships) =
            relationships_part_uri_for_part(part_uri).and_then(|name| self.source.part(&name))
        else {
            return Ok(());
        };
        let owner = self.names[part_uri].clone();
        let name = relationships_part_uri_for_part(&owner)
            .ok_or_else(|| OmError::invalid_state(format!("invalid part URI: {owner}")))?;
        let mut targets = BTreeMap::<String, Option<String>>::new();
        for entry in PartRelationships::of(self.source, part_uri)?.entries()? {
            if relationship_target_mode_is_external(entry.target_mode.as_deref())
                || relationship_target_is_location(&entry.target)
            {
                continue;
            }
            let entry_kind = kind_of(&entry.relationship_type);
            let is_mapped = kind == "table" && entry_kind == "tableSingleCells";
            let target = match fate(entry_kind, self.is_foreign)? {
                Fate::LeftOut => None,
                _ if is_mapped => None,
                // Some templates have a target `NULL` that never was there. It stays, unless
                // something else is there now.
                _ if was_dangling_in_source(self.source, part_uri, &entry.id, &entry.target) => {
                    if !self.target.contains(&entry.target) {
                        let key = dangling_relationship_key(&name, &entry.id, &entry.target);
                        self.target.record_source_defect(key);
                        continue;
                    }
                    None
                }
                Fate::Shared => Some(entry.target.clone()),
                Fate::Copied => Some(self.place(&entry.target, entry_kind)?),
            };
            let target = target.map(|target| relative_relationship_target(&owner, &target));
            targets.insert(entry.id, target);
        }
        let xml = &relationships.bytes;
        let root = parse_node(xml, None)?;
        let mut edits = Vec::new();
        for node in &root.children {
            let Some(target) = node.attribute("Id").and_then(|id| targets.get(id)) else {
                continue;
            };
            edits.push(match target {
                Some(target) => {
                    let changes = [("Target", Some(target.clone()))];
                    let tag = with_attributes(&xml[node.open.clone()], &changes)?;
                    (node.open.clone(), tag)
                }
                None => (node.span.clone(), Vec::new()),
            });
        }
        let content_type = relationships
            .content_type
            .as_deref()
            .unwrap_or("application/vnd.openxmlformats-package.relationships+xml");
        add_part_by_extension(self.target, &name, content_type, replace_spans(xml, edits))
    }
}

/// Copies a part and everything that it needs into another package.
pub(crate) fn copy_part(
    source: &OpcPackage,
    target: &mut OpcPackage,
    part_uri: &str,
    kind: &str,
) -> OmResult<String> {
    let mut copier = PartCopier {
        source,
        target,
        names: BTreeMap::new(),
        pending: Vec::new(),
        is_foreign: true,
    };
    copier.copy(part_uri, kind)
}

/// Something like `{0F1D3A52-…}` that is different for each part and old value.
fn new_guid(part_uri: &str, old: &str) -> String {
    const BASIS: u128 = 0x6c62_272e_07bb_0142_62b8_2175_6295_c58d;
    const PRIME: u128 = 0x0000_0000_0100_0000_0000_0000_0000_013b;
    let bytes = part_uri.bytes().chain([0]).chain(old.bytes());
    let hash = bytes.fold(BASIS, |hash, byte| {
        (hash ^ u128::from(byte)).wrapping_mul(PRIME)
    });
    let digits = format!("{hash:032X}");
    // The 4 and the 8 say that this is a random one.
    format!(
        "{{{}-{}-4{}-8{}-{}}}",
        &digits[..8],
        &digits[8..12],
        &digits[13..16],
        &digits[17..20],
        &digits[20..]
    )
}

/// Gives copied threaded comments ids of their own, which the notes in their place also have.
fn give_ids_to_threads(package: &mut OpcPackage, parts: &[String]) -> OmResult<()> {
    let is_of = |part_uri: &&String, kind: &str| {
        let content_type = package
            .part(part_uri)
            .and_then(|part| part.content_type.as_deref());
        content_type.is_some_and(|content_type| content_type.ends_with(kind))
    };
    let threads = parts
        .iter()
        .filter(|part_uri| is_of(part_uri, "threadedcomments+xml"))
        .collect::<Vec<_>>();
    let notes = parts
        .iter()
        .filter(|part_uri| is_of(part_uri, "comments+xml"))
        .collect::<Vec<_>>();
    let mut ids = Vec::new();
    for part_uri in threads {
        let Some(part) = package.part(part_uri) else {
            continue;
        };
        let root = parse_node(&part.bytes, None)?;
        let comments = root.children.iter();
        let old = comments.filter_map(|comment| comment.attribute("id"));
        ids.extend(old.map(|id| (id.to_string(), new_guid(part_uri, id))));
    }
    for part_uri in notes {
        let Some(part) = package.part(part_uri) else {
            continue;
        };
        let mut xml = String::from_utf8_lossy(&part.bytes).into_owned();
        for (old, new) in &ids {
            xml = xml.replace(old, new);
        }
        package.replace_part_bytes(part_uri, xml.into_bytes())?;
    }
    Ok(())
}

fn has_threads(package: &OpcPackage, parts: &[String]) -> bool {
    parts.iter().any(|part_uri| {
        let part = package.part(part_uri);
        let content_type = part.and_then(|part| part.content_type.as_deref());
        content_type.is_some_and(|content_type| content_type.ends_with("threadedcomments+xml"))
    })
}

/// The relationship to the part with the people who wrote threaded comments.
fn persons_of(package: &OpcPackage) -> OmResult<Option<RelationshipEntry>> {
    let document = discover_workbook_main_document(package)?;
    let mut entries = workbook_relationships(package, &document)?.into_iter();
    Ok(entries.find(|entry| {
        kind_of(&entry.relationship_type) == "person" && package.contains(&entry.target)
    }))
}

/// A table without the XML map that fills it, which has one place in the workbook.
fn plain_table(xml: &[u8]) -> OmResult<Vec<u8>> {
    let root = parse_node(xml, None)?;
    if root.attribute("tableType") != Some("xml") {
        return Ok(xml.to_vec());
    }
    let mut edits = vec![(
        root.open.clone(),
        with_attributes(
            &xml[root.open.clone()],
            &[("tableType", None), ("connectionId", None)],
        )?,
    )];
    let columns = root.child("tableColumns").into_iter();
    for column in columns.flat_map(|columns| &columns.children) {
        let tag = with_attributes(&xml[column.open.clone()], &[("uniqueName", None)])?;
        edits.push((column.open.clone(), tag));
        let maps = column
            .children
            .iter()
            .filter(|child| child.is("xmlColumnPr"));
        edits.extend(maps.map(|map| (map.span.clone(), Vec::new())));
    }
    Ok(replace_spans(xml, edits))
}

/// A worksheet without the name that macros know the source by.
fn without_code_name(xml: &[u8]) -> OmResult<Vec<u8>> {
    let root = parse_root(xml, |name| name == b"sheetPr")?;
    let Some(properties) = root.as_ref().and_then(|root| root.child(b"sheetPr")) else {
        return Ok(xml.to_vec());
    };
    let tag = with_attributes(&xml[properties.open.clone()], &[("codeName", None)])?;
    Ok(replace_spans(xml, vec![(properties.open.clone(), tag)]))
}

/// The workbook with a record for a new sheet, right before that of the sheet `next`.
fn with_sheet_record(
    xml: &[u8],
    sheet: &WorksheetModel,
    relationship_id: &str,
    next: Option<SheetId>,
) -> OmResult<Vec<u8>> {
    let children = worksheet_children(xml)?;
    let missing = || OmError::invalid_state("the workbook has no list of sheets");
    let list = children
        .iter()
        .find(|child| child.local_name == b"sheets")
        .ok_or_else(missing)?;
    let fragment = &xml[list.span.clone()];
    let sheets = parse_node(fragment, None)?;
    let prefix = String::from_utf8_lossy(&super::xml::root_element_prefix(fragment)).into_owned();
    let state = format_sheet_visibility_state(sheet.visibility)
        .map(|state| format!(" state=\"{state}\""))
        .unwrap_or_default();
    // The workbook need not know this namespace by the usual prefix.
    let record = format!(
        "<{prefix}sheet name=\"{}\" sheetId=\"{}\"{state} r:id=\"{relationship_id}\" \
         xmlns:r=\"{OFFICE_RELATIONSHIPS}\"/>",
        escape(sheet.name.as_str()),
        sheet.id.0,
    );
    let is_next = |node: &&Node| node.number::<u64>("sheetId").map(SheetId) == next;
    let edit = match sheets.children.iter().find(is_next) {
        Some(node) if next.is_some() => (node.span.start..node.span.start, record.into_bytes()),
        _ => appended(fragment, &sheets, record.into_bytes())?,
    };
    let list_xml = replace_spans(fragment, vec![edit]);
    Ok(replace_spans(xml, vec![(list.span.clone(), list_xml)]))
}

/// The parts with cells, tables, and rules, which have numbers of the workbook in them.
fn parts_with_numbers(package: &OpcPackage, parts: &[String]) -> Vec<String> {
    const CONTENT_TYPES: [&str; 4] = [
        "spreadsheetml.worksheet+xml",
        "spreadsheetml.table+xml",
        "spreadsheetml.pivotTable+xml",
        "spreadsheetml.pivotCacheDefinition+xml",
    ];
    let has_numbers = |part_uri: &&String| {
        let part = package.part(part_uri);
        let content_type = part.and_then(|part| part.content_type.as_deref());
        content_type.is_some_and(|name| CONTENT_TYPES.iter().any(|kind| name.ends_with(kind)))
    };
    parts.iter().filter(has_numbers).cloned().collect()
}

/// The highest numbers that charts, drawings, and objects on drawings have.
struct LastIds {
    chart: u64,
    drawing: u64,
    object: u64,
}

impl LastIds {
    fn of(state: &WorkbookState) -> Self {
        let objects = state.drawings.values().flat_map(|drawing| &drawing.objects);
        let ids = objects.map(|object| match object {
            DrawingObjectModel::ChartFrame(chart) => chart.id.0,
            DrawingObjectModel::UnsupportedRaw { id, .. } => id.0,
        });
        Self {
            chart: state.charts.keys().map(|id| id.0).max().unwrap_or(0),
            drawing: state.drawings.keys().map(|id| id.0).max().unwrap_or(0),
            object: ids.max().unwrap_or(0),
        }
    }
}

impl LoadedXlsxWorkbook {
    /// Takes copies of sheets in, the first of them to the place `index`, and returns what they
    /// are now. `source` is what a workbook was read as after the sheets became their copies, and
    /// `places` where the files of `source` and of this workbook are.
    pub fn adopt_sheets(
        &mut self,
        source: &Self,
        copies: &SheetCopies,
        index: usize,
        places: (&BookPlace, &BookPlace),
    ) -> OmResult<Vec<SheetId>> {
        let is_strict =
            |workbook: &Self| workbook.support_parts.ooxml_dialect == OoxmlDialect::Strict;
        if is_strict(self) || is_strict(source) {
            return Err(OmError::unsupported(
                "Strict OOXML worksheet collection mutation is not implemented",
            ));
        }
        let source_document = discover_workbook_main_document(&source.package)?;
        let source_entries = workbook_relationships(&source.package, &source_document)?;
        let mut links = LinkNumbers::new(source, copies, places.0, places.1);
        let is_foreign = copies.link.is_some();
        let source_package = &source.package;
        let mut caches = BTreeMap::new();
        let mut cache_numbers = BTreeMap::new();
        let mut adopted = Vec::with_capacity(copies.sheets.len());
        for (offset, copy) in copies.sheets.iter().enumerate() {
            let sheet = source
                .state
                .worksheets()
                .iter()
                .find(|sheet| sheet.id == copy.source)
                .ok_or_else(|| OmError::invalid_state("the sheet to copy is not there"))?;
            let relationship_type = source_entries
                .iter()
                .find(|entry| Some(&entry.id) == sheet.relationship_id.as_ref())
                .map(|entry| entry.relationship_type.as_str())
                .ok_or_else(|| OmError::invalid_state("the sheet to copy has no relationship"))?;
            let part_uri = sheet
                .part_uri
                .as_deref()
                .ok_or_else(|| OmError::invalid_state("the sheet to copy has no part"))?;
            let mut copier = PartCopier {
                source: &source.package,
                target: &mut self.package,
                names: caches.clone(),
                pending: Vec::new(),
                is_foreign,
            };
            let new_part_uri = copier.copy(part_uri, kind_of(relationship_type))?;
            let changes_before = self.state.reference_changes.len();
            let mut names = copier.names;
            names.retain(|source, _| !caches.contains_key(source));
            // Another sheet may have a pivot table that shows the same cache.
            let is_cache = |(source, _): &(&String, &String)| {
                let part = source_package.part(source);
                let content_type = part.and_then(|part| part.content_type.as_deref());
                content_type.is_some_and(|name| name.ends_with("pivotCacheDefinition+xml"))
            };
            let new_caches = names.iter().filter(is_cache);
            let new_caches = new_caches.map(|(source, name)| (source.clone(), name.clone()));
            caches.extend(new_caches.collect::<Vec<_>>());
            let parts = names.into_values().collect::<Vec<_>>();
            give_ids_to_threads(&mut self.package, &parts)?;
            let mut names = copy.names.clone();
            if is_foreign {
                let sheet_parts = parts_with_numbers(&self.package, &parts);
                self.translate_numbers(source, &sheet_parts)?;
                self.translate_links(&parts, &mut links)?;
                self.adopt_pivot_caches(&parts, places.0, places.1, &mut cache_numbers)?;
                if has_threads(&self.package, &parts) {
                    self.adopt_persons(source)?;
                }
                names = self.translated_names(&names, &mut links)?;
            }
            for name in parts {
                self.state.later_parts.insert(name, changes_before);
            }

            let place = (index + offset).min(self.state.worksheets().len());
            let mut new_sheet = WorksheetModel {
                id: self.next_sheet_id()?,
                workbook_id: self.state.model().id,
                name: copy.name.clone(),
                kind: sheet.kind,
                visibility: sheet.visibility,
                relationship_id: None,
                part_uri: Some(new_part_uri),
            };
            let relationship_id = self.list_sheet(&new_sheet, relationship_type, place)?;
            new_sheet.relationship_id = Some(relationship_id);
            adopted.push(new_sheet.id);
            self.read_adopted_sheet(names, new_sheet, place)?;
        }
        for name in self.translated_names(&copies.names, &mut links)? {
            let table = &mut self.state.defined_names;
            // One that is there already goes for the copies as well.
            if table
                .lookup_in_scope(NameScope::Workbook, &name.display_name)
                .is_none()
            {
                table.add_with_metadata(
                    NameScope::Workbook,
                    name.display_name,
                    name.refers_to,
                    name.metadata,
                    NameValidationMode::PreserveLoadedInvalid,
                )?;
            }
        }
        self.know_pivot_parts()?;
        Ok(adopted)
    }

    /// Adds the people whom copied threaded comments name to those that this workbook knows.
    fn adopt_persons(&mut self, source: &Self) -> OmResult<()> {
        let Some(persons) = persons_of(&source.package)? else {
            return Ok(());
        };
        let Some(own) = persons_of(&self.package)? else {
            let part_uri = copy_part(
                &source.package,
                &mut self.package,
                &persons.target,
                "person",
            )?;
            let document = discover_workbook_main_document(&self.package)?;
            let mut relationships = PartRelationships::of(&self.package, &document.part_uri)?;
            relationships.add_part(&persons.relationship_type, &part_uri);
            return relationships.save(&mut self.package);
        };
        let bytes_of = |package: &OpcPackage, part_uri: &str| {
            let part = package.part(part_uri);
            part.map(|part| part.bytes.clone()).unwrap_or_default()
        };
        let (new_xml, xml) = (
            bytes_of(&source.package, &persons.target),
            bytes_of(&self.package, &own.target),
        );
        let (new_root, root) = (parse_node(&new_xml, None)?, parse_node(&xml, None)?);
        let known = root.children.iter();
        let known = known
            .filter_map(|person| person.attribute("id"))
            .collect::<Vec<_>>();
        let missing = new_root.children.iter().filter(|person| {
            let id = person.attribute("id");
            person.is("person") && id.is_some_and(|id| !known.contains(&id))
        });
        let prefix = super::xml::root_element_prefix(&xml);
        let prefix = String::from_utf8_lossy(&prefix);
        let missing = missing.map(|person| {
            let attributes = person.own_attributes();
            let attributes =
                attributes.map(|(name, value)| format!(" {name}=\"{}\"", escape(value.as_str())));
            format!("<{prefix}person{}/>", attributes.collect::<String>())
        });
        let missing = missing.collect::<String>().into_bytes();
        let edit = appended(&xml, &root, missing)?;
        let xml = replace_spans(&xml, vec![edit]);
        self.package.replace_part_bytes(&own.target, xml)
    }

    /// Enters a new sheet into the workbook's list, at the place `index`, and returns its
    /// relationship. The part of the sheet need not be in the package yet.
    pub fn list_sheet(
        &mut self,
        sheet: &WorksheetModel,
        relationship_type: &str,
        index: usize,
    ) -> OmResult<String> {
        let part_uri = sheet
            .part_uri
            .as_deref()
            .ok_or_else(|| OmError::invalid_state("the new sheet has no part"))?;
        let main_document = discover_workbook_main_document(&self.package)?;
        let mut relationships = PartRelationships::of(&self.package, &main_document.part_uri)?;
        let relationship_id = relationships.add_part(relationship_type, part_uri);
        relationships.save(&mut self.package)?;
        let next = self.state.worksheets().get(index).map(|sheet| sheet.id);
        let workbook = self
            .package
            .part(&main_document.part_uri)
            .ok_or_else(|| OmError::invalid_state("the package has no workbook"))?;
        let xml = with_sheet_record(&workbook.bytes, sheet, &relationship_id, next)?;
        self.package
            .replace_part_bytes(&main_document.part_uri, xml)?;
        Ok(relationship_id)
    }

    fn next_sheet_id(&self) -> OmResult<SheetId> {
        let ids = self.state.worksheets().iter().map(|sheet| sheet.id.0);
        let last = ids.max().unwrap_or(0);
        if last >= u64::from(u32::MAX) {
            return Err(OmError::unsupported("there is no number for a new sheet"));
        }
        Ok(SheetId(last + 1))
    }

    /// Reads the parts of a new sheet into the model.
    fn read_adopted_sheet(
        &mut self,
        names: Vec<DefinedName>,
        sheet: WorksheetModel,
        place: usize,
    ) -> OmResult<()> {
        let main_document = discover_workbook_main_document(&self.package)?;
        let relationships = workbook_relationships(&self.package, &main_document)?;
        let reader = SheetReader::of(&self.package, &main_document, &relationships)?;
        let part_uri = sheet.part_uri.clone().unwrap_or_default();
        let mut content = reader.read(&self.package, sheet.kind, &part_uri)?;
        content.data.change_view(|view| view.is_selected = false);
        content.data.structural_owners.pivot_table_ranges =
            pivot_table_ranges(&self.package, &part_uri);
        let sheet_id = sheet.id;
        self.state
            .insert_worksheet_with_data(place, sheet, content.data)?;
        if let Some(parts) = content.support_parts {
            self.worksheet_support_parts.insert(sheet_id, parts);
        }
        for name in names {
            self.state.defined_names.add_with_metadata(
                NameScope::Worksheet(sheet_id),
                name.display_name,
                name.refers_to,
                name.metadata,
                NameValidationMode::PreserveLoadedInvalid,
            )?;
        }
        let Some(parts) = content.drawing_support_parts else {
            return Ok(());
        };
        self.sheet_drawing_support_parts.insert(sheet_id, parts);
        self.read_adopted_drawings(sheet_id)
    }

    /// Makes the model of the drawings and charts of a new sheet.
    fn read_adopted_drawings(&mut self, sheet_id: SheetId) -> OmResult<()> {
        let parts = self
            .sheet_drawing_support_parts
            .get_key_value(&sheet_id)
            .map(|(id, parts)| BTreeMap::from([(*id, parts.clone())]))
            .unwrap_or_default();
        let (charts, drawings, chart_sheets) = build_chart_model_overlay(
            self.state.model().id,
            &self.state.model().display_name,
            self.state.worksheets(),
            &self.state.defined_names,
            &parts,
        )?;
        let last = LastIds::of(&self.state);
        let chart_id = |id: ChartId| ChartId(last.chart + id.0);
        let drawing_id = |id: DrawingId| DrawingId(last.drawing + id.0);
        for (id, mut chart) in charts {
            chart.id = chart_id(id);
            self.state.charts.insert(chart.id, chart);
        }
        for (id, mut drawing) in drawings {
            drawing.id = drawing_id(id);
            for object in &mut drawing.objects {
                match object {
                    DrawingObjectModel::ChartFrame(frame) => {
                        frame.id = ChartObjectId(last.object + frame.id.0);
                        frame.chart_id = chart_id(frame.chart_id);
                    }
                    DrawingObjectModel::UnsupportedRaw { id, .. } => {
                        *id = DrawingObjectId(last.object + id.0);
                    }
                }
            }
            record_source_duplicate_objects(&mut self.package, &drawing);
            self.state.drawings.insert(drawing.id, drawing);
        }
        for (id, mut binding) in chart_sheets {
            binding.chart_id = chart_id(binding.chart_id);
            binding.drawing_id = binding.drawing_id.map(drawing_id);
            self.state.chart_sheets.insert(id, binding);
        }
        Ok(())
    }
}
