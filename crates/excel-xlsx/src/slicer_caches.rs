//! The state of slicers and timelines that filter pivot tables.
//!
//! Slicers have a list of the items of a field, with those that are selected. What they select is
//! also in the pivot tables, as hidden items. The two have to agree.

use super::package_parts::PartRelationships;
use super::pivot::PivotPackagePartKind;
use super::pivot_reading::listed;
use super::pivot_writing::Elements;
use super::xml_tree::{Node, appended, parse_node, replace_spans, with_attributes};
use super::{LoadedXlsxWorkbook, discover_workbook_main_document};
use excel_model::{SlicerCache, SlicerCacheKind, SlicerCrossFilter, SlicerItem, SlicerItems};
use office_common::{OmError, OmResult, SheetId};
use std::collections::BTreeSet;

/// The extension that says that a slicer hides items without data.
const HIDES_ITEMS: &str = "slicerCacheHideItemsWithNoData";
/// The extension of a slicer for a table.
const FOR_TABLE: &str = "tableSlicerCache";

/// The extension of a pivot cache with the number that slicers know it by, and its namespace.
const CACHE_EXTENSION: &str = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}";
const LATER: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

/// The nodes with one of some names, at any depth and in the order of the part.
fn nodes_named<'n>(node: &'n Node, names: &[&str], found: &mut Vec<&'n Node>) {
    for child in &node.children {
        if names.iter().any(|name| child.is(name)) {
            found.push(child);
        }
        nodes_named(child, names, found);
    }
}

fn has_extension(root: &Node, name: &str) -> bool {
    let mut extensions = listed(root, "extLst", "ext");
    extensions.any(|extension| extension.child(name).is_some())
}

fn items(root: &Node, tabular: &Node) -> SlicerItems {
    let item = |node: &Node| {
        Some(SlicerItem {
            number: node.number("x")?,
            is_selected: node.flag("s", false),
            has_data: !node.flag("nd", false),
        })
    };
    SlicerItems {
        is_descending: tabular.attribute("sortOrder") == Some("descending"),
        sorts_by_lists: tabular.flag("customListSort", true),
        shows_missing: tabular.flag("showMissing", true),
        cross_filter: match tabular.attribute("crossFilter") {
            _ if has_extension(root, HIDES_ITEMS) => SlicerCrossFilter::Hidden,
            Some("none") => SlicerCrossFilter::None,
            Some("showItemsWithNoData") => SlicerCrossFilter::InPlace,
            _ => SlicerCrossFilter::DataAtTop,
        },
        items: listed(tabular, "items", "i").filter_map(item).collect(),
    }
}

fn read_cache(part_uri: &str, xml: &[u8]) -> OmResult<SlicerCache> {
    let root = parse_node(xml, None)?;
    let owned = |name: &str| root.attribute(name).unwrap_or_default().to_string();
    let table = |table: &Node| {
        let sheet = SheetId(table.number("tabId")?);
        Some((sheet, table.attribute("name")?.to_string()))
    };
    let tabular = root.child("data").and_then(|data| data.child("tabular"));
    Ok(SlicerCache {
        part_uri: part_uri.to_string(),
        name: owned("name"),
        source_name: owned("sourceName"),
        tables: listed(&root, "pivotTables", "pivotTable")
            .filter_map(table)
            .collect(),
        kind: if root.is("timelineCacheDefinition") {
            SlicerCacheKind::Timeline
        } else if let Some(tabular) = tabular {
            SlicerCacheKind::Items(items(&root, tabular))
        } else if has_extension(&root, FOR_TABLE) {
            SlicerCacheKind::Table
        } else {
            SlicerCacheKind::Server
        },
    })
}

impl LoadedXlsxWorkbook {
    /// The parts with the state of slicers and timelines, in the order of the workbook.
    pub fn slicer_cache_parts(&self) -> OmResult<Vec<String>> {
        let parts = self.support_parts.pivot_inventory.parts.iter();
        let own = parts.filter(|(_, part)| {
            matches!(
                part.kind,
                PivotPackagePartKind::SlicerCache | PivotPackagePartKind::TimelineCache
            )
        });
        let mut own = own.map(|(name, _)| name.clone()).collect::<Vec<_>>();
        if own.len() < 2 {
            return Ok(own);
        }
        let document = discover_workbook_main_document(&self.package)?;
        let entries = PartRelationships::of(&self.package, &document.part_uri)?.entries()?;
        let root = parse_node(&self.part_bytes(&document.part_uri)?, None)?;
        let mut listed = Vec::new();
        nodes_named(&root, &["slicerCache", "timelineCacheRef"], &mut listed);
        let places = listed.into_iter().filter_map(|node| {
            let (_, id) = node.relationship()?;
            let entry = entries.iter().find(|entry| entry.id == id)?;
            Some(self.package.part(&entry.target)?.name.clone())
        });
        let places = places.collect::<Vec<_>>();
        own.sort_by_key(|part| {
            let place = places.iter().position(|place| place == part);
            place.unwrap_or(places.len())
        });
        Ok(own)
    }

    /// The state of the slicers and timelines of the workbook, in its order.
    pub fn slicer_caches(&self) -> OmResult<Vec<SlicerCache>> {
        let parts = self.slicer_cache_parts()?;
        let caches = parts.iter().map(|part| self.slicer_cache(part));
        caches.collect()
    }

    pub fn slicer_cache(&self, part_uri: &str) -> OmResult<SlicerCache> {
        read_cache(part_uri, &self.part_bytes(part_uri)?)
    }

    /// The names of the fields of a pivot table that slicers filter, and of those that timelines
    /// do.
    pub(crate) fn filter_controls_of(
        &self,
        sheet_id: SheetId,
        name: &str,
    ) -> OmResult<(Vec<String>, Vec<String>)> {
        let caches = self.slicer_caches()?.into_iter();
        let own = caches.filter(|cache| cache.is_for(sheet_id, name));
        let (timelines, slicers): (Vec<_>, Vec<_>) =
            own.partition(|cache| cache.kind == SlicerCacheKind::Timeline);
        let names = |caches: Vec<SlicerCache>| {
            let mut names = Vec::new();
            for cache in caches {
                if !names.contains(&cache.source_name) {
                    names.push(cache.source_name);
                }
            }
            names
        };
        Ok((names(slicers), names(timelines)))
    }

    /// Lets slicers and timelines know a pivot table by its new name.
    pub fn rename_pivot_table_in_slicers(
        &mut self,
        sheet_id: SheetId,
        old: &str,
        new: &str,
    ) -> OmResult<()> {
        for cache in self.slicer_caches()? {
            if !cache.is_for(sheet_id, old) {
                continue;
            }
            let xml = self.part_bytes(&cache.part_uri)?;
            let root = parse_node(&xml, None)?;
            let own = listed(&root, "pivotTables", "pivotTable").filter(|table| {
                let name = table.attribute("name").unwrap_or_default();
                table.number("tabId").map(SheetId) == Some(sheet_id)
                    && name.to_lowercase() == old.to_lowercase()
            });
            let edits = own.map(|table| {
                let place = table.open.clone();
                let tag = with_attributes(&xml[place.clone()], &[("name", Some(new.to_string()))])?;
                Ok((place, tag))
            });
            let edits = edits.collect::<OmResult<Vec<_>>>()?;
            let xml = replace_spans(&xml, edits);
            self.package.replace_part_bytes(&cache.part_uri, xml)?;
        }
        self.know_pivot_parts()
    }

    /// The number that slicers know a pivot cache by. It gets one if it has none.
    fn number_for_slicers(&mut self, cache_part_uri: &str) -> OmResult<String> {
        let mut known = BTreeSet::new();
        for (part, inventory) in &self.support_parts.pivot_inventory.parts {
            if inventory.kind != PivotPackagePartKind::PivotCacheDefinition
                || part == cache_part_uri
            {
                continue;
            }
            let root = parse_node(&self.part_bytes(part)?, None)?;
            let mut own = listed(&root, "extLst", "ext").flat_map(|own| &own.children);
            known.extend(own.find_map(|node| node.number::<u32>("pivotCacheId")));
        }
        let xml = self.part_bytes(cache_part_uri)?;
        let root = parse_node(&xml, None)?;
        let mut extensions = listed(&root, "extLst", "ext").flat_map(|own| &own.children);
        let own = extensions.find(|node| node.is("pivotCacheDefinition"));
        // No slicer can be for the number 0.
        let number = own.and_then(|own| own.number("pivotCacheId"));
        if let Some(number) = number.filter(|number| *number != 0 && !known.contains(number)) {
            return Ok(number.to_string());
        }
        let mut numbers = 1u32..;
        let number = numbers.find(|number| !known.contains(number));
        let number = number.unwrap_or_default().to_string();
        let edit = if let Some(own) = own {
            let number = [("pivotCacheId", Some(number.clone()))];
            let tag = with_attributes(&xml[own.open.clone()], &number)?;
            (own.open.clone(), tag)
        } else {
            let elements = Elements::of(&xml);
            let content = format!(
                r#"<x14:pivotCacheDefinition xmlns:x14="{LATER}" pivotCacheId="{number}"/>"#
            );
            let uri = [("uri", Some(CACHE_EXTENSION.to_string()))];
            let extension = elements.filled("ext", &uri, content.as_bytes());
            match root.child("extLst") {
                Some(list) => appended(&xml, list, extension)?,
                None => appended(&xml, &root, elements.filled("extLst", &[], &extension))?,
            }
        };
        let xml = replace_spans(&xml, vec![edit]);
        self.package.replace_part_bytes(cache_part_uri, xml)?;
        Ok(number)
    }

    /// Lets the slicers of a pivot table be for another pivot cache, whose items they do not have
    /// yet.
    pub fn move_slicers_to_cache(
        &mut self,
        sheet_id: SheetId,
        name: &str,
        cache_part_uri: &str,
    ) -> OmResult<()> {
        for cache in self.slicer_caches()? {
            let SlicerCacheKind::Items(_) = &cache.kind else {
                continue;
            };
            if !cache.is_for(sheet_id, name) {
                continue;
            }
            let number = self.number_for_slicers(cache_part_uri)?;
            let xml = self.part_bytes(&cache.part_uri)?;
            let root = parse_node(&xml, None)?;
            let tabular = root.child("data").and_then(|data| data.child("tabular"));
            let edits = tabular.map(|tabular| {
                let number = [("pivotCacheId", Some(number))];
                let tag = with_attributes(&xml[tabular.open.clone()], &number)?;
                Ok((tabular.open.clone(), tag))
            });
            let xml = replace_spans(&xml, edits.into_iter().collect::<OmResult<Vec<_>>>()?);
            self.package.replace_part_bytes(&cache.part_uri, xml)?;
        }
        self.know_pivot_parts()
    }

    /// Gives a slicer for pivot tables other items and settings. Whether it hides items without
    /// data stays as it is.
    pub fn write_slicer_items(&mut self, part_uri: &str, new: &SlicerItems) -> OmResult<()> {
        let xml = self.part_bytes(part_uri)?;
        let root = parse_node(&xml, None)?;
        let tabular = root.child("data").and_then(|data| data.child("tabular"));
        let list = tabular.and_then(|tabular| Some((tabular, tabular.child("items")?)));
        let (tabular, list) = list.ok_or_else(|| {
            OmError::invalid_state(format!("the slicer cache {part_uri} has no items"))
        })?;
        if items(&root, tabular) == *new {
            return Ok(());
        }
        let stated = |text: &str, is_stated: bool| is_stated.then(|| text.to_string());
        let attributes = [
            ("sortOrder", stated("descending", new.is_descending)),
            ("customListSort", stated("0", !new.sorts_by_lists)),
            ("showMissing", stated("0", !new.shows_missing)),
            match new.cross_filter {
                SlicerCrossFilter::None => ("crossFilter", stated("none", true)),
                SlicerCrossFilter::InPlace => ("crossFilter", stated("showItemsWithNoData", true)),
                SlicerCrossFilter::DataAtTop => ("crossFilter", None),
                // The extension says it, and the attribute is for programs that do not know that.
                SlicerCrossFilter::Hidden => (
                    "crossFilter",
                    tabular.attribute("crossFilter").map(str::to_string),
                ),
            },
        ];
        let elements = Elements::of(&xml);
        let own = new.items.iter().map(|item| {
            let has_no_data = !item.has_data && new.cross_filter != SlicerCrossFilter::None;
            let attributes = [
                ("x", Some(item.number.to_string())),
                ("s", stated("1", item.is_selected)),
                ("nd", stated("1", has_no_data)),
            ];
            elements.empty("i", &attributes)
        });
        let items = elements.list("items", &own.collect::<Vec<_>>());
        let tag = with_attributes(&xml[tabular.open.clone()], &attributes)?;
        let edits = vec![(tabular.open.clone(), tag), (list.span.clone(), items)];
        let xml = replace_spans(&xml, edits);
        self.package.replace_part_bytes(part_uri, xml)?;
        self.know_pivot_parts()
    }
}
