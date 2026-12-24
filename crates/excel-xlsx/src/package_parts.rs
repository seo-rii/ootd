//! Adding parts to a package and taking them away, with their relationships and content types.

use super::chart_graph::{
    append_content_type_override_if_missing, empty_relationships_xml, next_relationship_id,
    relationship_ids, relative_relationship_target,
};
use super::relationship_target_mode_is_external;
use super::relationships::{
    RelationshipEntry, parse_relationship_entries_with_options,
    relationship_base_segments_for_part, relationships_part_uri_for_part,
};
use super::xml::root_element_prefix;
use super::xml_tree::{Node, appended, parse_node, replace_spans};
use office_common::{OmError, OmResult, SharedBytes};
use office_opc::{CompressionMethod, OpcPackage, OpcPart};
use quick_xml::escape::escape;
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

const RELATIONSHIPS_CONTENT_TYPE: &str = "application/vnd.openxmlformats-package.relationships+xml";
pub(crate) const CONTENT_TYPES: &str = "[Content_Types].xml";

/// The relationships of one part while they change.
pub(crate) struct PartRelationships {
    owner: String,
    part_uri: String,
    xml: SharedBytes,
    ids: BTreeSet<String>,
    removed: BTreeSet<String>,
    added: String,
}

impl PartRelationships {
    pub(crate) fn of(package: &OpcPackage, owner: &str) -> OmResult<Self> {
        let part_uri = relationships_part_uri_for_part(owner)
            .ok_or_else(|| OmError::invalid_state(format!("invalid part URI: {owner}")))?;
        let xml = package
            .part(&part_uri)
            .map_or_else(empty_relationships_xml, |part| part.bytes.clone());
        Ok(Self {
            owner: owner.to_string(),
            part_uri,
            ids: relationship_ids(&xml)?,
            xml,
            removed: BTreeSet::new(),
            added: String::new(),
        })
    }

    /// The relationships before any change, those to places outside the package included.
    pub(crate) fn entries(&self) -> OmResult<Vec<RelationshipEntry>> {
        parse_relationship_entries_with_options(
            &self.xml,
            &relationship_base_segments_for_part(&self.owner),
            true,
        )
    }

    /// Adds a relationship to another part and returns its identifier.
    pub(crate) fn add_part(&mut self, relationship_type: &str, part_uri: &str) -> String {
        let target = relative_relationship_target(&self.owner, part_uri);
        self.add(relationship_type, &target, "")
    }

    /// Adds a relationship to a place outside the package and returns its identifier.
    pub(crate) fn add_external(&mut self, relationship_type: &str, target: &str) -> String {
        self.add(relationship_type, target, " TargetMode=\"External\"")
    }

    fn add(&mut self, relationship_type: &str, target: &str, mode: &str) -> String {
        let id = next_relationship_id(&mut self.ids);
        let prefix = String::from_utf8_lossy(&root_element_prefix(&self.xml)).into_owned();
        self.added.push_str(&format!(
            "<{prefix}Relationship Id=\"{id}\" Type=\"{relationship_type}\" Target=\"{}\"{mode}/>",
            escape(target)
        ));
        id
    }

    /// Takes a relationship away. Its identifier stays in use until the next save.
    pub(crate) fn remove(&mut self, id: &str) {
        self.removed.insert(id.to_string());
    }

    pub(crate) fn save(self, package: &mut OpcPackage) -> OmResult<()> {
        if self.removed.is_empty() && self.added.is_empty() {
            return Ok(());
        }
        let root = parse_node(&self.xml, None)?;
        let mut edits = without_children(&root, "Id", |id| self.removed.contains(id));
        if !self.added.is_empty() {
            edits.push(appended(&self.xml, &root, self.added.into_bytes())?);
        }
        let xml = replace_spans(&self.xml, edits);
        if package.contains(&self.part_uri) {
            return package.replace_part_bytes(&self.part_uri, xml);
        }
        add_part_by_extension(package, &self.part_uri, RELATIONSHIPS_CONTENT_TYPE, xml)
    }
}

/// The first name with a number that no part of the package has.
pub(crate) fn unused_part_uri(package: &OpcPackage, stem: &str, extension: &str) -> String {
    (1..)
        .map(|number| format!("{stem}{number}.{extension}"))
        .find(|candidate| !package.contains(candidate))
        .expect("the search for a part name is unbounded")
}

fn content_types(package: &OpcPackage) -> OmResult<SharedBytes> {
    package
        .part(CONTENT_TYPES)
        .map(|part| part.bytes.clone())
        .ok_or_else(|| OmError::invalid_state("the package has no content types"))
}

/// Adds a part and declares its content type.
pub(crate) fn add_part(
    package: &mut OpcPackage,
    part_uri: &str,
    content_type: &str,
    bytes: Vec<u8>,
) -> OmResult<()> {
    let xml = content_types(package)?;
    let xml = append_content_type_override_if_missing(&xml, part_uri, content_type)?;
    place_part(package, part_uri, content_type, bytes, xml)
}

/// Adds a part whose content type goes for all parts with its extension, unless those have
/// another one.
pub(crate) fn add_part_by_extension(
    package: &mut OpcPackage,
    part_uri: &str,
    content_type: &str,
    bytes: Vec<u8>,
) -> OmResult<()> {
    let extension = part_uri.rsplit('.').next().unwrap_or_default();
    let is_undeclared = |part: &OpcPart| {
        let other = part.name.rsplit('.').next().unwrap_or_default();
        part.content_type.is_none() && other.eq_ignore_ascii_case(extension)
    };
    if package.parts().iter().any(is_undeclared) {
        // A declaration for all would change what the others are.
        return add_part(package, part_uri, content_type, bytes);
    }
    let xml = content_types(package)?;
    let root = parse_node(&xml, None)?;
    let default = root.children.iter().find(|child| {
        child.is("Default")
            && child
                .attribute("Extension")
                .is_some_and(|found| found.eq_ignore_ascii_case(extension))
    });
    if let Some(default) = default {
        if default.attribute("ContentType") == Some(content_type) {
            return place_part(package, part_uri, content_type, bytes, xml);
        }
        return add_part(package, part_uri, content_type, bytes);
    }
    let place = match root.children.first() {
        Some(first) => first.span.start,
        None => return add_part(package, part_uri, content_type, bytes),
    };
    let prefix = String::from_utf8_lossy(&root_element_prefix(&xml)).into_owned();
    let declaration =
        format!("<{prefix}Default Extension=\"{extension}\" ContentType=\"{content_type}\"/>");
    let xml = replace_spans(&xml, vec![(place..place, declaration.into_bytes())]);
    place_part(package, part_uri, content_type, bytes, xml)
}

fn place_part(
    package: &mut OpcPackage,
    part_uri: &str,
    content_type: &str,
    bytes: Vec<u8>,
    content_types: impl Into<SharedBytes>,
) -> OmResult<()> {
    package.add_part(OpcPart {
        name: part_uri.to_string(),
        content_type: Some(content_type.to_string()),
        compression: CompressionMethod::Deflated,
        bytes: bytes.into(),
    })?;
    package.replace_part_bytes(CONTENT_TYPES, content_types)
}

/// Takes a part away with its relationships and its content type.
pub(crate) fn remove_part(package: &mut OpcPackage, part_uri: &str) -> OmResult<()> {
    let relationships = relationships_part_uri_for_part(part_uri);
    let removed = relationships.as_deref().into_iter().chain([part_uri]);
    let removed = removed.collect::<Vec<_>>();
    for part_uri in &removed {
        package.remove_part(part_uri);
    }
    let Some(part) = package.part(CONTENT_TYPES) else {
        return Ok(());
    };
    // Some writers state the type of relationships for each part.
    let edits = without_children(&parse_node(&part.bytes, None)?, "PartName", |found| {
        let found = found.trim_start_matches('/');
        let is_found =
            |part_uri: &&str| part_uri.trim_start_matches('/').eq_ignore_ascii_case(found);
        removed.iter().any(is_found)
    });
    let xml = replace_spans(&part.bytes, edits);
    package.replace_part_bytes(CONTENT_TYPES, xml)
}

/// The parts that these need, directly or through others, and these themselves.
fn reachable<'p>(
    targets: &BTreeMap<&'p str, Vec<&'p str>>,
    mut pending: Vec<&'p str>,
    is_wanted: impl Fn(&str) -> bool,
) -> BTreeSet<String> {
    let mut found = BTreeSet::new();
    while let Some(part) = pending.pop() {
        if is_wanted(part) && found.insert(part.to_string()) {
            pending.extend(targets.get(part).into_iter().flatten());
        }
    }
    found
}

/// The parts that only this one needs, directly or through others.
pub fn parts_owned_by<'p>(package: &'p OpcPackage, owner: &'p str) -> OmResult<BTreeSet<String>> {
    let mut targets = BTreeMap::<&'p str, Vec<&'p str>>::new();
    let owners = package.parts().iter().map(|part| {
        let relationships = relationships_part_uri_for_part(&part.name);
        (part.name.as_str(), relationships)
    });
    for (name, relationships) in owners.chain([("", Some("_rels/.rels".to_string()))]) {
        let Some(relationships) = relationships.and_then(|part_uri| package.part(&part_uri)) else {
            continue;
        };
        let base = relationship_base_segments_for_part(name);
        let entries = parse_relationship_entries_with_options(&relationships.bytes, &base, true)?;
        let found = entries
            .iter()
            .filter(|entry| !relationship_target_mode_is_external(entry.target_mode.as_deref()))
            .filter_map(|entry| package.part(&entry.target))
            .map(|target| target.name.as_str())
            .collect();
        targets.insert(name, found);
    }
    let mut owned = reachable(&targets, vec![owner], |_| true);
    let others = targets
        .iter()
        .filter(|(part, _)| !owned.contains(**part))
        .flat_map(|(_, targets)| targets.iter().copied())
        .filter(|target| *target != owner)
        .collect();
    let shared = reachable(&targets, others, |part| owned.contains(part));
    owned.retain(|part| part != owner && !shared.contains(part));
    Ok(owned)
}

/// The edits that take out the children of an element whose attribute has a certain value.
pub(crate) fn without_children(
    parent: &Node,
    attribute: &str,
    is_removed: impl Fn(&str) -> bool,
) -> Vec<(Range<usize>, Vec<u8>)> {
    parent
        .children
        .iter()
        .filter(|child| child.attribute(attribute).is_some_and(&is_removed))
        .map(|child| (child.span.clone(), Vec::new()))
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn package(content_types: &str) -> OpcPackage {
        let mut package = OpcPackage::default();
        for (name, xml) in [
            (CONTENT_TYPES, content_types),
            ("xl/worksheets/sheet1.xml", "<worksheet/>"),
        ] {
            package
                .add_part(OpcPart {
                    name: name.to_string(),
                    content_type: None,
                    compression: CompressionMethod::Stored,
                    bytes: xml.as_bytes().to_vec().into(),
                })
                .unwrap();
        }
        package
    }

    fn text(package: &OpcPackage, part_uri: &str) -> String {
        String::from_utf8(package.part(part_uri).unwrap().bytes.to_vec()).unwrap()
    }

    const TYPES: &str = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>"#;

    #[test]
    fn relationships_are_added_and_taken_away() {
        let mut package = package(TYPES);
        let owner = "xl/worksheets/sheet1.xml";
        let relationships = PartRelationships::of(&package, owner).unwrap();
        relationships.save(&mut package).unwrap();
        assert!(!package.contains("xl/worksheets/_rels/sheet1.xml.rels"));

        let mut relationships = PartRelationships::of(&package, owner).unwrap();
        assert_eq!(
            relationships.add_part("urn:part", "xl/comments1.xml"),
            "rId1"
        );
        assert_eq!(
            relationships.add_external("urn:link", "http://x/?a=1&b=2"),
            "rId2"
        );
        relationships.save(&mut package).unwrap();
        let mut relationships = PartRelationships::of(&package, owner).unwrap();
        let entries = relationships.entries().unwrap();
        assert_eq!(entries[0].target, "xl/comments1.xml");
        assert_eq!(entries[0].target_mode, None);
        assert_eq!(entries[1].target, "http://x/?a=1&b=2");
        assert_eq!(entries[1].target_mode.as_deref(), Some("External"));

        relationships.remove("rId1");
        assert_eq!(relationships.add_part("urn:part", "xl/a.xml"), "rId3");
        relationships.save(&mut package).unwrap();
        let relationships = PartRelationships::of(&package, owner).unwrap();
        let ids = relationships.entries().unwrap().into_iter();
        assert_eq!(
            ids.map(|entry| entry.id).collect::<Vec<_>>(),
            ["rId2", "rId3"]
        );
    }

    #[test]
    fn content_types_come_and_go_with_parts() {
        let mut package = package(TYPES);
        add_part(&mut package, "xl/comments1.xml", "urn:comments", vec![]).unwrap();
        assert_eq!(
            unused_part_uri(&package, "xl/comments", "xml"),
            "xl/comments2.xml"
        );
        assert!(
            text(&package, CONTENT_TYPES)
                .contains(r#"<Override PartName="/xl/comments1.xml" ContentType="urn:comments"/>"#)
        );
        remove_part(&mut package, "xl/comments1.xml").unwrap();
        assert_eq!(text(&package, CONTENT_TYPES), TYPES);

        for name in ["xl/a1.vml", "xl/a2.vml"] {
            add_part_by_extension(&mut package, name, "urn:vml", vec![]).unwrap();
        }
        let types = text(&package, CONTENT_TYPES);
        assert_eq!(
            types
                .matches(r#"<Default Extension="vml" ContentType="urn:vml"/>"#)
                .count(),
            1,
            "{types}"
        );
        assert!(!types.contains("Override"), "{types}");
        add_part_by_extension(&mut package, "xl/b.vml", "urn:other", vec![]).unwrap();
        assert!(text(&package, CONTENT_TYPES).contains(r#"PartName="/xl/b.vml""#));
    }

    #[test]
    fn a_part_owns_what_nothing_else_needs() {
        let mut package = package(TYPES);
        let mut add = |name: &str, targets: &[&str]| {
            add_part(&mut package, name, "application/xml", b"<x/>".to_vec()).unwrap();
            let mut relationships = PartRelationships::of(&package, name).unwrap();
            for target in targets {
                relationships.add_part("urn:part", target);
            }
            relationships.add_external("urn:link", "http://x/");
            relationships.save(&mut package).unwrap();
        };
        let sheet = "xl/worksheets/sheet9.xml";
        add(
            sheet,
            &["xl/tables/table1.xml", "xl/drawing.xml", "xl/none.xml"],
        );
        add("xl/tables/table1.xml", &["xl/query.xml", sheet]);
        add("xl/query.xml", &[]);
        add("xl/drawing.xml", &["xl/image.png", "xl/chart.xml"]);
        add("xl/image.png", &[]);
        add("xl/chart.xml", &["xl/style.xml"]);
        add("xl/style.xml", &[]);
        add("xl/other.xml", &["xl/chart.xml", sheet]);
        let owned = parts_owned_by(&package, sheet).unwrap();
        assert_eq!(
            owned.iter().map(String::as_str).collect::<Vec<_>>(),
            [
                "xl/drawing.xml",
                "xl/image.png",
                "xl/query.xml",
                "xl/tables/table1.xml"
            ]
        );
        assert!(parts_owned_by(&package, "xl/style.xml").unwrap().is_empty());
    }
}
