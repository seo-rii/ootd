//! Pivot tables and caches that are made, take each other's place, or go.
//!
//! What is made here has no fields yet. Those come with its first refresh, as for a cache whose
//! source has got new columns.

use super::LoadedXlsxWorkbook;
use super::dialect::OoxmlDialect;
use super::package_parts::{PartRelationships, add_part, remove_part, unused_part_uri};
use super::pivot_caches::{CACHE_RELATIONSHIP, caches_of, is_pivot_table};
use super::relationships::RelationshipEntry;
use super::worksheet::{rect_reference, worksheet_children};
use super::xml_tree::{attribute_value, parse_node, replace_spans, with_attributes};
use excel_model::{
    EMPTY_PIVOT_COLUMNS, EMPTY_PIVOT_ROWS, PivotCacheField, PivotSource, PivotTable,
};
use office_common::{ExcelLimits, OmError, OmResult, Rect, SharedBytes, SheetId};
use std::collections::BTreeSet;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const LATER: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const CACHE_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml";
const TABLE_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml";
const TABLE_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable";
const DECLARATION: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

/// The version of the pivot tables of Excel 2007, the first whose reports can be compact.
const EXCEL_2007: u32 = 3;
/// The version of the pivot tables of Excel 2010, the first with extensions.
const EXCEL_2010: u32 = 4;

/// A pivot table that is to be made.
#[derive(Debug, Clone, Copy)]
pub struct NewPivotTable<'n> {
    pub sheet_id: SheetId,
    pub name: &'n str,
    pub first_cell: (u32, u32),
    /// The number that Excel has for the kind of pivot table, from 0 for Excel 2000.
    pub version: u32,
    pub data_caption: &'n str,
}

impl NewPivotTable<'_> {
    /// The cells that a pivot table without fields has.
    pub fn range(&self) -> OmResult<Rect> {
        let (row, column) = self.first_cell;
        let range = Rect {
            row_first: row,
            row_last: row.saturating_add(EMPTY_PIVOT_ROWS - 1),
            col_first: column,
            col_last: column.saturating_add(EMPTY_PIVOT_COLUMNS - 1),
        };
        ExcelLimits::validate_rect(range)?;
        Ok(range)
    }

    /// The part, with a field for each one of its cache.
    fn part(&self, cache_number: u32, fields: &[PivotCacheField]) -> OmResult<Vec<u8>> {
        let version = self.version;
        let is_classic = version < EXCEL_2007;
        let form = if is_classic {
            r#"compact="0" compactData="0" gridDropZones="1""#
        } else {
            r#"outline="1" outlineData="1" multipleFieldFilters="0""#
        };
        let kept_from = match version {
            0 => r#"showMemberPropertyTips="0" "#.to_string(),
            1 | 2 => format!(r#"createdVersion="{version}" showMemberPropertyTips="0" "#),
            EXCEL_2007 => {
                format!(r#"createdVersion="{version}" minRefreshableVersion="3" showCalcMbrs="0" "#)
            }
            _ => format!(r#"createdVersion="{version}" minRefreshableVersion="3" "#),
        };
        let form_of_field = if is_classic {
            r#"compact="0" outline="0" "#
        } else {
            ""
        };
        let field = |field: &PivotCacheField| match field.formula {
            // A calculated field only gives values.
            Some(_) => format!(
                r#"<pivotField {form_of_field}dragToRow="0" dragToCol="0" dragToPage="0" showAll="0" defaultSubtotal="0"/>"#
            ),
            None => format!(r#"<pivotField {form_of_field}showAll="0"/>"#),
        };
        let fields = match fields.len() {
            0 => String::new(),
            count => format!(
                r#"<pivotFields count="{count}">{}</pivotFields>"#,
                fields.iter().map(field).collect::<String>()
            ),
        };
        let style = if is_classic {
            ""
        } else {
            r#"name="PivotStyleLight16" "#
        };
        let extension = if version < EXCEL_2010 {
            String::new()
        } else {
            format!(
                r#"<extLst><ext uri="{{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}}" xmlns:x14="{LATER}"><x14:pivotTableDefinition hideValuesRow="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"/></ext></extLst>"#
            )
        };
        let (name, caption) = (
            attribute_value(self.name),
            attribute_value(self.data_caption),
        );
        let range = rect_reference(&self.range()?);
        Ok(format!(
            r#"{DECLARATION}<pivotTableDefinition xmlns="{MAIN}" name="{name}" cacheId="{cache_number}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="{caption}" updatedVersion="{updated}" {kept_from}useAutoFormatting="1" itemPrintTitles="1" indent="0" {form}><location ref="{range}" firstHeaderRow="1" firstDataRow="1" firstDataCol="0"/>{fields}<pivotTableStyleInfo {style}showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>{extension}</pivotTableDefinition>"#,
            updated = version.max(EXCEL_2007),
        )
        .into_bytes())
    }
}

/// The attributes of a source, `None` for those that it does not have.
fn source_attributes(source: &PivotSource) -> OmResult<Vec<(&str, Option<String>)>> {
    let (reference, name, sheet) = match source {
        PivotSource::Cells { sheet, reference } => (Some(reference), None, Some(sheet)),
        PivotSource::Name { name, sheet } => (None, Some(name), sheet.as_ref()),
        _ => {
            return Err(OmError::unsupported(
                "a pivot cache can only be made from cells of its workbook",
            ));
        }
    };
    Ok(vec![
        ("ref", reference.cloned()),
        ("name", name.cloned()),
        ("sheet", sheet.cloned()),
    ])
}

impl LoadedXlsxWorkbook {
    fn ensure_pivots_can_be_made(&self) -> OmResult<()> {
        match self.support_parts.ooxml_dialect {
            OoxmlDialect::Transitional => Ok(()),
            OoxmlDialect::Strict => Err(OmError::unsupported(
                "pivot tables cannot be made in a Strict workbook",
            )),
        }
    }

    /// What a part says is not to follow the changes that were made before.
    fn follows_changes_after(&mut self, part_uri: &str, known_changes: usize) {
        let changes = known_changes.min(self.state.reference_changes.len());
        self.state.later_parts.insert(part_uri.to_string(), changes);
    }

    fn enter_pivot_cache(&mut self, xml: Vec<u8>, known_changes: usize) -> OmResult<String> {
        let stem = "xl/pivotCache/pivotCacheDefinition";
        let part_uri = unused_part_uri(&self.package, stem, "xml");
        add_part(&mut self.package, &part_uri, CACHE_CONTENT_TYPE, xml)?;
        self.list_cache(&part_uri)?;
        self.follows_changes_after(&part_uri, known_changes);
        self.know_pivot_parts()?;
        Ok(part_uri)
    }

    /// Makes a pivot cache without fields and gives its part. `known_changes` counts the changes
    /// of references that came before the source was named.
    pub fn add_pivot_cache(
        &mut self,
        source: &PivotSource,
        version: u32,
        known_changes: usize,
    ) -> OmResult<String> {
        self.ensure_pivots_can_be_made()?;
        let attributes = source_attributes(source)?.into_iter();
        let attributes = attributes.filter_map(|(name, value)| {
            let value = value?;
            Some(format!(" {name}=\"{}\"", attribute_value(&value)))
        });
        let attributes = attributes.collect::<String>();
        let versions = match version {
            0 => String::new(),
            1 | 2 => format!(r#" createdVersion="{version}" refreshedVersion="{EXCEL_2007}""#),
            _ => format!(
                r#" createdVersion="{version}" refreshedVersion="{version}" minRefreshableVersion="3""#
            ),
        };
        let extension = if version < EXCEL_2010 {
            String::new()
        } else {
            format!(
                r#"<extLst><ext uri="{{725AE2AE-9491-48be-B2B4-4EB974FC3084}}" xmlns:x14="{LATER}"><x14:pivotCacheDefinition/></ext></extLst>"#
            )
        };
        let xml = format!(
            r#"{DECLARATION}<pivotCacheDefinition xmlns="{MAIN}"{versions}><cacheSource type="worksheet"><worksheetSource{attributes}/></cacheSource><cacheFields count="0"/>{extension}</pivotCacheDefinition>"#
        );
        self.enter_pivot_cache(xml.into_bytes(), known_changes)
    }

    /// Makes a pivot cache with the fields and options of another one, but without records and
    /// with a source of its own.
    pub fn add_pivot_cache_like(
        &mut self,
        part_uri: &str,
        source: &PivotSource,
        known_changes: usize,
    ) -> OmResult<String> {
        self.ensure_pivots_can_be_made()?;
        let xml = self.pivot_part_bytes(part_uri)?;
        let root = parse_node(&xml, None)?;
        // Another cache has other records and is not the one that slicers are for.
        let own = [root.relationship(), root.prefixed_attribute(":uid")];
        let own = own.into_iter().flatten().map(|(name, _)| (name, None));
        let own = own.collect::<Vec<_>>();
        let mut edits = vec![(
            root.open.clone(),
            with_attributes(&xml[root.open.clone()], &own)?,
        )];
        let extensions = root.children.iter().filter(|child| child.is("extLst"));
        for extension in extensions.flat_map(|list| &list.children) {
            for node in &extension.children {
                if node.attribute("pivotCacheId").is_some() {
                    let tag = &xml[node.open.clone()];
                    let tag = with_attributes(tag, &[("pivotCacheId", None)])?;
                    edits.push((node.open.clone(), tag));
                }
            }
        }
        let xml = replace_spans(&xml, edits);
        let new = self.enter_pivot_cache(xml, known_changes)?;
        self.set_pivot_source(&new, source)?;
        self.follows_changes_after(&new, known_changes);
        Ok(new)
    }

    /// Lets a pivot cache of cells have another source from then on.
    pub fn set_pivot_source(&mut self, part_uri: &str, source: &PivotSource) -> OmResult<()> {
        let xml = self.pivot_part_bytes(part_uri)?;
        let children = worksheet_children(&xml)?;
        let mut sources = children
            .iter()
            .filter(|child| child.local_name == b"cacheSource");
        let no_cells = || OmError::unsupported("the data of the pivot cache are not from cells");
        let span = sources.next().ok_or_else(no_cells)?.span.clone();
        let fragment = &xml[span.clone()];
        let node = parse_node(fragment, None)?;
        let old = node.child("worksheetSource").ok_or_else(no_cells)?;
        let mut attributes = source_attributes(source)?;
        // A relationship is for a source in another workbook.
        if let Some((name, id)) = old.relationship() {
            let mut relationships = PartRelationships::of(&self.package, part_uri)?;
            if relationships.entries()?.iter().any(|entry| entry.id == id) {
                relationships.remove(id);
                relationships.save(&mut self.package)?;
            }
            attributes.push((name, None));
        }
        attributes.retain(|(name, value)| old.attribute(name) != value.as_deref());
        if !attributes.is_empty() {
            let tag = with_attributes(&fragment[old.open.clone()], &attributes)?;
            let fragment = replace_spans(fragment, vec![(old.open.clone(), tag)]);
            let xml = replace_spans(&xml, vec![(span, fragment)]);
            self.package.replace_part_bytes(part_uri, xml)?;
        }
        self.follows_changes_after(part_uri, usize::MAX);
        self.know_pivot_parts()
    }

    fn pivot_part_bytes(&self, part_uri: &str) -> OmResult<SharedBytes> {
        let part = self.package.part(part_uri);
        part.map(|part| part.bytes.clone()).ok_or_else(|| {
            OmError::invalid_state(format!("the part {part_uri} of a pivot table is missing"))
        })
    }

    fn part_of_sheet(&self, sheet_id: SheetId) -> OmResult<String> {
        let mut sheets = self.state.worksheets().iter();
        let sheet = sheets.find(|sheet| sheet.id == sheet_id);
        let part_uri = sheet.and_then(|sheet| sheet.part_uri.clone());
        part_uri.ok_or_else(|| OmError::invalid_state("the worksheet has no part"))
    }

    /// Makes a pivot table that shows nothing yet and gives its part. It has a field for each one
    /// of its cache.
    pub fn add_pivot_table(
        &mut self,
        new: &NewPivotTable<'_>,
        cache_part_uri: &str,
    ) -> OmResult<String> {
        self.ensure_pivots_can_be_made()?;
        let cache = self.read_pivot_cache_definition(cache_part_uri)?;
        let number = cache
            .cache_id
            .ok_or_else(|| OmError::invalid_state("the workbook does not list the pivot cache"))?;
        let sheet_part_uri = self.part_of_sheet(new.sheet_id)?;
        let xml = new.part(number, &cache.fields)?;
        let part_uri = unused_part_uri(&self.package, "xl/pivotTables/pivotTable", "xml");
        add_part(&mut self.package, &part_uri, TABLE_CONTENT_TYPE, xml)?;
        for (owner, kind, target) in [
            (sheet_part_uri.as_str(), TABLE_RELATIONSHIP, &part_uri),
            (part_uri.as_str(), CACHE_RELATIONSHIP, &cache.part_uri),
        ] {
            let mut relationships = PartRelationships::of(&self.package, owner)?;
            relationships.add_part(kind, target);
            relationships.save(&mut self.package)?;
        }
        self.follows_changes_after(&part_uri, usize::MAX);
        self.know_pivot_table_ranges(new.sheet_id)?;
        self.know_pivot_parts()?;
        Ok(part_uri)
    }

    /// Lets a pivot table show another cache. Its fields are still those of the earlier one.
    pub fn move_pivot_table_to_cache(
        &mut self,
        part_uri: &str,
        cache_part_uri: &str,
    ) -> OmResult<()> {
        let cache = self.read_pivot_cache_definition(cache_part_uri)?;
        let number = cache
            .cache_id
            .ok_or_else(|| OmError::invalid_state("the workbook does not list the pivot cache"))?;
        let mut relationships = PartRelationships::of(&self.package, part_uri)?;
        let is_cache =
            |entry: &RelationshipEntry| entry.relationship_type.ends_with("/pivotCacheDefinition");
        for entry in relationships
            .entries()?
            .iter()
            .filter(|entry| is_cache(entry))
        {
            relationships.remove(&entry.id);
        }
        relationships.add_part(CACHE_RELATIONSHIP, &cache.part_uri);
        relationships.save(&mut self.package)?;
        let xml = self.pivot_part_bytes(part_uri)?;
        let root = parse_node(&xml, None)?;
        let number = [("cacheId", Some(number.to_string()))];
        let tag = with_attributes(&xml[root.open.clone()], &number)?;
        let xml = replace_spans(&xml, vec![(root.open.clone(), tag)]);
        self.package.replace_part_bytes(part_uri, xml)?;
        self.know_pivot_parts()
    }

    /// Takes the caches out of the workbook that no pivot table shows any more, of those that are
    /// given.
    pub fn remove_unused_pivot_caches(&mut self, caches: &BTreeSet<String>) -> OmResult<()> {
        let mut unused = caches.clone();
        for part in self.package.parts() {
            if is_pivot_table(&self.package, &part.name) {
                for used in caches_of(&self.package, &part.name)? {
                    unused.remove(&used);
                }
            }
        }
        match unused.is_empty() {
            true => Ok(()),
            false => self.remove_pivot_caches(&unused),
        }
    }

    /// Takes a pivot table off its worksheet, with its cache if no other pivot table shows that.
    /// The cells stay as they are.
    pub fn remove_pivot_table(&mut self, table: &PivotTable) -> OmResult<()> {
        let sheet_part_uri = self.part_of_sheet(table.sheet_id)?;
        let caches = caches_of(&self.package, &table.part_uri)?;
        let mut relationships = PartRelationships::of(&self.package, &sheet_part_uri)?;
        for entry in relationships.entries()? {
            let part = self.package.part(&entry.target);
            if part.is_some_and(|part| part.name == table.part_uri) {
                relationships.remove(&entry.id);
            }
        }
        relationships.save(&mut self.package)?;
        remove_part(&mut self.package, &table.part_uri)?;
        self.rename_pivot_chart_sources(table.sheet_id, &table.name, None)?;
        self.remove_unused_pivot_caches(&caches.into_iter().collect())?;
        self.know_pivot_table_ranges(table.sheet_id)?;
        self.know_pivot_parts()
    }
}
