//! Pivot tables and their caches when sheets are renamed, copied, moved, or deleted.
//!
//! A pivot table shows what its cache holds, which is a part of the workbook that several pivot
//! tables can have in common. The cache knows where its data came from.

use super::book_links::{BookPlace, PATH_RELATIONSHIP};
use super::package_parts::{PartRelationships, parts_owned_by, remove_part};
use super::pivot::{PivotPackagePartKind, collect_pivot_package_inventory};
use super::pivot_reading::source as source_kind;
use super::reference_shift::{Changes, SheetRange, source_of_table};
use super::relationships::RelationshipEntry;
use super::sheet_reading::workbook_relationships;
use super::worksheet::{rect_reference, worksheet_children};
use super::xml::root_element_prefix;
use super::xml_tree::{Node, appended, parse_node, replace_spans, with_attributes};
use super::{LoadedXlsxWorkbook, discover_workbook_main_document};
use excel_model::{PivotSource, TableSource, WorkbookState};
use office_common::{OmError, OmResult, SheetId};
use office_opc::OpcPackage;
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

const OFFICE_RELATIONSHIPS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub(crate) const CACHE_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition";

/// The elements of a workbook that come before the list of its pivot caches.
const BEFORE_CACHES: [&[u8]; 10] = [
    b"workbookProtection",
    b"bookViews",
    b"sheets",
    b"functionGroups",
    b"externalReferences",
    b"definedNames",
    b"calcPr",
    b"oleSize",
    b"customWorkbookViews",
    b"workbookPr",
];

fn has_type(package: &OpcPackage, part_uri: &str, kind: &str) -> bool {
    let part = package.part(part_uri);
    let content_type = part.and_then(|part| part.content_type.as_deref());
    content_type.is_some_and(|content_type| {
        content_type
            .strip_suffix("+xml")
            .is_some_and(|content_type| content_type.ends_with(kind))
    })
}

pub(crate) fn is_cache(package: &OpcPackage, part_uri: &str) -> bool {
    has_type(package, part_uri, "spreadsheetml.pivotCacheDefinition")
}

pub(crate) fn is_pivot_table(package: &OpcPackage, part_uri: &str) -> bool {
    has_type(package, part_uri, "spreadsheetml.pivotTable")
}

/// The caches that a pivot table is made from. There should be one.
pub(crate) fn caches_of(package: &OpcPackage, pivot_table: &str) -> OmResult<Vec<String>> {
    let entries = PartRelationships::of(package, pivot_table)?.entries()?;
    let is_cache = |entry: &RelationshipEntry| {
        entry.relationship_type.ends_with("/pivotCacheDefinition")
            && package.contains(&entry.target)
    };
    let entries = entries.into_iter().filter(is_cache);
    let parts = entries.filter_map(|entry| package.part(&entry.target));
    Ok(parts.map(|part| part.name.clone()).collect())
}

/// Where the data of a cache comes from: one element for a range, or one for each of several.
struct CacheSource {
    kind: String,
    /// The place of the source in the part, which the places of `ranges` are relative to.
    span: Range<usize>,
    ranges: Vec<Node>,
}

fn source_of(xml: &[u8]) -> OmResult<Option<CacheSource>> {
    let children = worksheet_children(xml)?;
    let mut sources = children
        .iter()
        .filter(|child| child.local_name == b"cacheSource");
    let Some(span) = sources.next().map(|child| &child.span) else {
        return Ok(None);
    };
    let source = parse_node(&xml[span.clone()], None)?;
    let kind = source.attribute("type").unwrap_or_default().to_string();
    let mut ranges = Vec::new();
    for child in source.children {
        if child.is("worksheetSource") {
            ranges.push(child);
        } else if child.is("consolidation") {
            let sets = child.children.into_iter().filter(|set| set.is("rangeSets"));
            let sets = sets.flat_map(|sets| sets.children);
            ranges.extend(sets.filter(|set| set.is("rangeSet")));
        }
    }
    Ok(Some(CacheSource {
        kind,
        span: span.clone(),
        ranges,
    }))
}

/// What a source becomes: its attributes, and the file of the workbook that it is in, if that is
/// not this one any more.
struct NewSource {
    attributes: Vec<(&'static str, Option<String>)>,
    elsewhere: Option<String>,
}

fn new_source(
    source: &Node,
    changes: &Changes<'_>,
    state: &WorkbookState,
) -> OmResult<Option<NewSource>> {
    // A source with a relationship is in another workbook.
    if source.relationship().is_some() {
        return Ok(None);
    }
    let of_range = |range: SheetRange| NewSource {
        attributes: vec![("ref", range.reference), ("sheet", Some(range.sheet_name))],
        elsewhere: range.elsewhere,
    };
    if let Some(sheet_name) = source.attribute("sheet") {
        let range = changes.range(sheet_name, source.attribute("ref"))?;
        return Ok(Some(of_range(range)));
    }
    let Some(name) = source.attribute("name") else {
        return Ok(None);
    };
    Ok(match source_of_table(state, name) {
        None => None,
        Some((TableSource::Table(name), _)) => Some(NewSource {
            attributes: vec![("name", Some(name))],
            elsewhere: None,
        }),
        Some((TableSource::Elsewhere { name, target }, _)) => Some(NewSource {
            attributes: vec![("name", Some(name))],
            elsewhere: Some(target),
        }),
        Some((TableSource::Cells(sheet_name, range), changes_before)) => {
            let later = Changes::since(state, changes_before);
            let range = later.range(&sheet_name, Some(&rect_reference(&range)))?;
            let mut source = of_range(range);
            source.attributes.insert(0, ("name", None));
            Some(source)
        }
    })
}

/// Makes the caches follow the ranges and tables that they come from.
pub(crate) fn follow_cache_sources(
    package: &mut OpcPackage,
    state: &WorkbookState,
) -> OmResult<()> {
    let parts = package.parts().iter().map(|part| part.name.clone());
    let caches = parts
        .filter(|name| is_cache(package, name))
        .collect::<Vec<_>>();
    for part_uri in caches {
        let Some(part) = package.part(&part_uri) else {
            continue;
        };
        let xml = part.bytes.clone();
        let Some(source) = source_of(&xml)? else {
            continue;
        };
        let changes = Changes::of_part(state, &part_uri, None);
        let mut relationships = PartRelationships::of(package, &part_uri)?;
        let fragment = &xml[source.span.clone()];
        let mut edits = Vec::new();
        for range in &source.ranges {
            let Some(new) = new_source(range, &changes, state)? else {
                continue;
            };
            let is_new = |(name, value): &(&str, Option<String>)| {
                range.attribute(name).map(str::to_string) != *value
            };
            let mut attributes = new.attributes;
            attributes.retain(is_new);
            if let Some(target) = new.elsewhere {
                let id = relationships.add_external(PATH_RELATIONSHIP, &target);
                attributes.push(("r:id", Some(id)));
                // The cache need not know this namespace by the usual prefix.
                attributes.push(("xmlns:r", Some(OFFICE_RELATIONSHIPS.to_string())));
            }
            if !attributes.is_empty() {
                let tag = with_attributes(&fragment[range.open.clone()], &attributes)?;
                edits.push((range.open.clone(), tag));
            }
        }
        if !edits.is_empty() {
            let fragment = replace_spans(fragment, edits);
            let xml = replace_spans(&xml, vec![(source.span, fragment)]);
            relationships.save(package)?;
            package.replace_part_bytes(&part_uri, xml)?;
        }
    }
    Ok(())
}

/// The source of a cache as it is after the changes that its part does not have yet.
fn current_source(
    package: &OpcPackage,
    state: &WorkbookState,
    part_uri: &str,
) -> OmResult<PivotSource> {
    let part = package.part(part_uri).ok_or_else(|| {
        OmError::invalid_state(format!("the part {part_uri} of a pivot cache is missing"))
    })?;
    let Some(source) = source_of(&part.bytes)? else {
        return Ok(PivotSource::Unknown);
    };
    let found = source_kind(&parse_node(&part.bytes[source.span.clone()], None)?);
    let (PivotSource::Cells { .. } | PivotSource::Name { .. }, [range]) =
        (&found, source.ranges.as_slice())
    else {
        return Ok(found);
    };
    let changes = Changes::of_part(state, &part.name, None);
    let Some(new) = new_source(range, &changes, state)? else {
        return Ok(found);
    };
    if new.elsewhere.is_some() {
        return Ok(PivotSource::OtherWorkbook);
    }
    let attribute = |name: &str| {
        let changed = new.attributes.iter().find(|(other, _)| *other == name);
        changed.map_or_else(
            || range.attribute(name).map(str::to_string),
            |(_, value)| value.clone(),
        )
    };
    let place = (attribute("name"), attribute("sheet"), attribute("ref"));
    Ok(match place {
        (Some(name), sheet, _) => PivotSource::Name { name, sheet },
        (None, Some(sheet), Some(reference)) => PivotSource::Cells { sheet, reference },
        _ => PivotSource::Unknown,
    })
}

/// What becomes of the pivot table that a chart shows.
pub(crate) enum ChartSource {
    Same,
    /// The chart is one like others.
    Gone,
    Named {
        sheet: String,
        table: String,
    },
}

/// Changes which pivot table a chart shows, `[Book]Sheet!Pivot`. `change` gets the names of the
/// sheet and the pivot table.
pub(crate) fn with_chart_source(
    xml: &[u8],
    change: impl FnOnce(&str, &str) -> ChartSource,
) -> OmResult<Vec<u8>> {
    if !xml.windows(11).any(|window| window == b"pivotSource") {
        return Ok(xml.to_vec());
    }
    let children = worksheet_children(xml)?;
    let mut sources = children
        .iter()
        .filter(|child| child.local_name == b"pivotSource");
    let Some(span) = sources.next().map(|child| &child.span) else {
        return Ok(xml.to_vec());
    };
    let fragment = &xml[span.clone()];
    let source = parse_node(fragment, None)?;
    let Some(name) = source.child("name") else {
        return Ok(xml.to_vec());
    };
    let Some((sheet, table)) = name.text.rsplit_once('!') else {
        return Ok(xml.to_vec());
    };
    let (book, sheet) = sheet.split_at(sheet.rfind(']').map_or(0, |place| place + 1));
    let is_quoted = sheet.ends_with('\'');
    let plain = sheet.trim_matches('\'').replace("''", "'");
    let edit = match change(&plain, table) {
        ChartSource::Same => return Ok(xml.to_vec()),
        ChartSource::Gone => (span.clone(), Vec::new()),
        ChartSource::Named { sheet, table } => {
            let sheet = if is_quoted {
                format!("{}'", sheet.replace('\'', "''"))
            } else {
                sheet
            };
            let text = format!("{book}{sheet}!{table}");
            let place = name.open.end..name.open.end;
            let start = &fragment[name.span.clone()];
            let end = start.iter().rposition(|byte| *byte == b'<').unwrap_or(0);
            let place = place.start..(name.span.start + end).max(place.end);
            let text = quick_xml::escape::partial_escape(text.as_str());
            let text = text.into_owned().into_bytes();
            (span.clone(), replace_spans(fragment, vec![(place, text)]))
        }
    };
    Ok(replace_spans(xml, vec![edit]))
}

/// Makes a chart follow the worksheet of the pivot table that it shows. One whose pivot table is
/// not in the workbook any more is a chart like others.
pub(crate) fn follow_pivot_table(xml: &[u8], changes: &Changes<'_>) -> OmResult<Vec<u8>> {
    with_chart_source(xml, |sheet, table| match changes.sheet(sheet) {
        None => ChartSource::Gone,
        Some(new) if new == sheet => ChartSource::Same,
        Some(new) => ChartSource::Named {
            sheet: new,
            table: table.to_string(),
        },
    })
}

/// The workbook with a record for one more pivot cache, and the number of that.
fn with_cache_record(xml: &[u8], relationship_id: &str) -> OmResult<(Vec<u8>, u32)> {
    let children = worksheet_children(xml)?;
    let prefix = String::from_utf8_lossy(&root_element_prefix(xml)).into_owned();
    let list = children
        .iter()
        .find(|child| child.local_name == b"pivotCaches");
    // Caches that no pivot table shows can be in extensions.
    let mut last = 0_u32;
    for child in children
        .iter()
        .filter(|child| matches!(child.local_name.as_slice(), b"pivotCaches" | b"extLst"))
    {
        let mut pending = vec![parse_node(&xml[child.span.clone()], None)?];
        while let Some(node) = pending.pop() {
            last = last.max(node.number("cacheId").unwrap_or(0));
            pending.extend(node.children);
        }
    }
    let id = last
        .checked_add(1)
        .ok_or_else(|| OmError::unsupported("there is no number for a new pivot cache"))?;
    let record = format!(
        "<{prefix}pivotCache cacheId=\"{id}\" r:id=\"{relationship_id}\" \
         xmlns:r=\"{OFFICE_RELATIONSHIPS}\"/>"
    );
    if let Some(list) = list {
        let fragment = &xml[list.span.clone()];
        let edit = appended(fragment, &parse_node(fragment, None)?, record.into_bytes())?;
        let list_xml = replace_spans(fragment, vec![edit]);
        return Ok((replace_spans(xml, vec![(list.span.clone(), list_xml)]), id));
    }
    let place = children
        .iter()
        .filter(|child| BEFORE_CACHES.contains(&child.local_name.as_slice()))
        .map(|child| child.span.end)
        .max()
        .ok_or_else(|| OmError::invalid_state("the workbook has no list of sheets"))?;
    let list = format!("<{prefix}pivotCaches>{record}</{prefix}pivotCaches>");
    Ok((
        replace_spans(xml, vec![(place..place, list.into_bytes())]),
        id,
    ))
}

/// The workbook without the records of some pivot caches.
fn without_cache_records(xml: &[u8], relationship_ids: &BTreeSet<String>) -> OmResult<Vec<u8>> {
    let children = worksheet_children(xml)?;
    let mut lists = children
        .iter()
        .filter(|child| child.local_name == b"pivotCaches");
    let Some(span) = lists.next().map(|child| &child.span) else {
        return Ok(xml.to_vec());
    };
    let fragment = &xml[span.clone()];
    let list = parse_node(fragment, None)?;
    let is_gone = |record: &&Node| {
        let id = record.relationship();
        id.is_some_and(|(_, id)| relationship_ids.contains(id))
    };
    let gone = list.children.iter().filter(is_gone).collect::<Vec<_>>();
    // The list cannot be empty.
    let new = if gone.len() == list.children.len() {
        Vec::new()
    } else {
        let edits = gone.iter().map(|record| (record.span.clone(), Vec::new()));
        replace_spans(fragment, edits.collect())
    };
    Ok(replace_spans(xml, vec![(span.clone(), new)]))
}

/// Refuses a cache whose data does not come from cells, for its source would have to come along.
pub(crate) fn require_source_in_cells(package: &OpcPackage, part_uri: &str) -> OmResult<()> {
    let part = package.part(part_uri);
    let source = part.map(|part| source_of(&part.bytes)).transpose()?;
    match source.flatten() {
        Some(source) if !matches!(source.kind.as_str(), "worksheet" | "consolidation") => {
            Err(OmError::unsupported(
                "a pivot table of an external data source cannot go to another workbook",
            ))
        }
        _ => Ok(()),
    }
}

impl LoadedXlsxWorkbook {
    /// Lets the charts of a pivot table have its new name, or be charts like others if it has none
    /// any more.
    pub fn rename_pivot_chart_sources(
        &mut self,
        sheet_id: SheetId,
        old: &str,
        new: Option<&str>,
    ) -> OmResult<()> {
        let mut sheets = self.state.worksheets().iter();
        let Some(sheet) = sheets.find(|sheet| sheet.id == sheet_id) else {
            return Ok(());
        };
        let name = sheet.name.to_lowercase();
        let mut renamed = Vec::new();
        for part in self.package.parts() {
            // The part has the name that the sheet had when it was read.
            let changes = Changes::of_part(&self.state, &part.name, None);
            let xml = with_chart_source(&part.bytes, |sheet, table| {
                let is_own = changes
                    .sheet(sheet)
                    .is_some_and(|sheet| sheet.to_lowercase() == name);
                if !is_own || table.to_lowercase() != old.to_lowercase() {
                    return ChartSource::Same;
                }
                new.map_or(ChartSource::Gone, |new| ChartSource::Named {
                    sheet: sheet.to_string(),
                    table: new.to_string(),
                })
            })?;
            if xml != part.bytes {
                renamed.push((part.name.clone(), xml));
            }
        }
        for (part_uri, xml) in renamed {
            self.put_chart_bytes(&part_uri, xml)?;
        }
        Ok(())
    }

    /// Where the data of a pivot cache is now.
    pub fn current_pivot_source(&self, part_uri: &str) -> OmResult<PivotSource> {
        current_source(&self.package, &self.state, part_uri)
    }

    /// Enters the caches that came with a copied sheet from another workbook, whose file is at
    /// `source_place`, and gives the pivot tables among the parts of the sheet their numbers.
    /// `numbers` has those of the caches that are entered.
    pub(crate) fn adopt_pivot_caches(
        &mut self,
        parts: &[String],
        source_place: &BookPlace,
        own_place: &BookPlace,
        numbers: &mut BTreeMap<String, u32>,
    ) -> OmResult<()> {
        for part_uri in parts {
            if is_cache(&self.package, part_uri) && !numbers.contains_key(part_uri) {
                self.rebase_external_targets(part_uri, source_place, own_place)?;
                let number = self.list_cache(part_uri)?;
                numbers.insert(part_uri.clone(), number);
            }
        }
        for part_uri in parts {
            if !is_pivot_table(&self.package, part_uri) {
                continue;
            }
            let caches = caches_of(&self.package, part_uri)?;
            let number = caches.first().and_then(|cache| numbers.get(cache));
            let (Some(number), Some(part)) = (number, self.package.part(part_uri)) else {
                continue;
            };
            let root = parse_node(&part.bytes, None)?;
            let number = [("cacheId", Some(number.to_string()))];
            let tag = with_attributes(&part.bytes[root.open.clone()], &number)?;
            let xml = replace_spans(&part.bytes, vec![(root.open, tag)]);
            self.package.replace_part_bytes(part_uri, xml)?;
        }
        Ok(())
    }

    /// Enters a cache into the list of the workbook and returns its number.
    pub(crate) fn list_cache(&mut self, part_uri: &str) -> OmResult<u32> {
        let document = discover_workbook_main_document(&self.package)?;
        let mut relationships = PartRelationships::of(&self.package, &document.part_uri)?;
        let id = relationships.add_part(CACHE_RELATIONSHIP, part_uri);
        relationships.save(&mut self.package)?;
        let workbook = self
            .package
            .part(&document.part_uri)
            .ok_or_else(|| OmError::invalid_state("the package has no workbook"))?;
        let (xml, number) = with_cache_record(&workbook.bytes, &id)?;
        self.package.replace_part_bytes(&document.part_uri, xml)?;
        Ok(number)
    }

    /// The caches that only pivot tables on this sheet show.
    pub fn pivot_caches_of_sheet(&self, sheet_part_uri: &str) -> OmResult<BTreeSet<String>> {
        let package = &self.package;
        let own = parts_owned_by(package, sheet_part_uri)?;
        let mut caches = BTreeSet::new();
        let mut others = BTreeSet::new();
        for part in package.parts() {
            if is_pivot_table(package, &part.name) {
                let is_own = own.contains(&part.name);
                let found = if is_own { &mut caches } else { &mut others };
                found.extend(caches_of(package, &part.name)?);
            }
        }
        Ok(&caches - &others)
    }

    /// Takes caches that no pivot table shows any more out of the workbook.
    pub fn remove_pivot_caches(&mut self, caches: &BTreeSet<String>) -> OmResult<()> {
        if !caches.is_empty() {
            let document = discover_workbook_main_document(&self.package)?;
            let mut relationships = PartRelationships::of(&self.package, &document.part_uri)?;
            let mut ids = BTreeSet::new();
            for entry in workbook_relationships(&self.package, &document)? {
                let part = self.package.part(&entry.target);
                if part.is_some_and(|part| caches.contains(&part.name)) {
                    relationships.remove(&entry.id);
                    ids.insert(entry.id);
                }
            }
            if let Some(workbook) = self.package.part(&document.part_uri) {
                let xml = without_cache_records(&workbook.bytes, &ids)?;
                self.package.replace_part_bytes(&document.part_uri, xml)?;
            }
            relationships.save(&mut self.package)?;
            for cache in caches {
                let owned = parts_owned_by(&self.package, cache)?;
                for part_uri in owned.iter().chain([cache]) {
                    remove_part(&mut self.package, part_uri)?;
                }
            }
        }
        self.know_pivot_parts()
    }

    /// Takes the pivot tables and caches as they are now for those that a save must keep.
    pub(crate) fn know_pivot_parts(&mut self) -> OmResult<()> {
        self.support_parts.pivot_inventory = collect_pivot_package_inventory(&self.package)?;
        Ok(())
    }

    /// Whether a slicer or a timeline may be on a sheet, or filter a table or a pivot table there.
    pub fn sheet_may_have_slicers(&self, sheet_part_uri: &str) -> OmResult<bool> {
        let parts = &self.support_parts.pivot_inventory.parts;
        let is_slicer = |kind| {
            matches!(
                kind,
                PivotPackagePartKind::Slicer
                    | PivotPackagePartKind::SlicerCache
                    | PivotPackagePartKind::Timeline
                    | PivotPackagePartKind::TimelineCache
            )
        };
        if !parts.values().any(|part| is_slicer(part.kind)) {
            return Ok(false);
        }
        let own = parts_owned_by(&self.package, sheet_part_uri)?;
        Ok(own.iter().any(|name| {
            has_type(&self.package, name, "spreadsheetml.table")
                || is_pivot_table(&self.package, name)
                || parts.get(name).is_some_and(|part| is_slicer(part.kind))
        }))
    }
}
