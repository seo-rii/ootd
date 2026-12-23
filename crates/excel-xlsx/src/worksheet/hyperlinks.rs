//! Reads the links of a worksheet and writes the ones that changed.

use super::cell_text::{decode_cell_text, encode_attribute_text};
use super::cells::{parse_bounded_a1_rect, rect_reference};
use super::layout_changes::{child_edit, relationships_declaration, worksheet_children};
use super::outside_sheet_data;
use crate::dialect::{
    OoxmlDialect, OoxmlRelationshipKind, relationship_type, relationship_type_is,
};
use crate::package_parts::PartRelationships;
use crate::relationships::RelationshipEntry;
use crate::xml::root_element_prefix;
use crate::xml_tree::{Node, parse_node, replace_spans, with_attributes};
use excel_model::{Hyperlink, WorksheetData};
use office_common::{OmError, OmResult};
use office_opc::OpcPackage;
use std::collections::{BTreeMap, BTreeSet};

/// The elements that come before `hyperlinks` in a worksheet.
const BEFORE_HYPERLINKS: [&[u8]; 13] = [
    b"sheetData",
    b"sheetCalcPr",
    b"sheetProtection",
    b"protectedRanges",
    b"scenarios",
    b"autoFilter",
    b"sortState",
    b"dataConsolidate",
    b"customSheetViews",
    b"mergeCells",
    b"phoneticPr",
    b"conditionalFormatting",
    b"dataValidations",
];

const FILE: &str = "file:///";

/// Whether an address begins with the name of a protocol, unlike the path of a file.
fn has_scheme(address: &str) -> bool {
    address.split_once(':').is_some_and(|(scheme, _)| {
        // One letter is a drive.
        scheme.len() > 1
            && scheme.starts_with(|ch: char| ch.is_ascii_alphabetic())
            && scheme
                .chars()
                .all(|ch| ch.is_ascii_alphanumeric() || matches!(ch, '+' | '-' | '.'))
    })
}

/// A text with its `%XX` sequences decoded, or as it is where they are not text.
fn percent_decoded(text: &str) -> String {
    let mut bytes = Vec::with_capacity(text.len());
    let mut rest = text.as_bytes();
    while let Some((&byte, after)) = rest.split_first() {
        let digit = |index: usize| {
            after
                .get(index)
                .and_then(|digit| (*digit as char).to_digit(16))
        };
        match digit(0).zip(digit(1)) {
            Some((high, low)) if byte == b'%' => {
                bytes.push(u8::try_from(high * 16 + low).unwrap_or(byte));
                rest = &after[2..];
            }
            _ => {
                bytes.push(byte);
                rest = after;
            }
        }
    }
    String::from_utf8(bytes).unwrap_or_else(|_| text.to_string())
}

/// The address that the target of a relationship stands for, and the place in it.
fn address_of_target(target: &str) -> (String, String) {
    let (address, place) = target.split_once('#').unwrap_or((target, ""));
    let is_file = address
        .get(..FILE.len())
        .is_some_and(|start| start.eq_ignore_ascii_case(FILE));
    let address = if is_file {
        percent_decoded(&address[FILE.len()..])
    } else if has_scheme(address) {
        address.to_string()
    } else {
        percent_decoded(address)
    };
    (address, place.to_string())
}

/// The target of the relationship for an address.
fn target_of_address(address: &str) -> String {
    let is_link = has_scheme(address);
    let mut target = String::with_capacity(address.len() + FILE.len());
    let is_absolute = address.starts_with(r"\\")
        || matches!(address.as_bytes(), [drive, b':', ..] if drive.is_ascii_alphabetic());
    if !is_link && is_absolute {
        target.push_str(FILE);
    }
    for ch in address.chars() {
        // The characters of a link that have a meaning keep it.
        let is_escaped = matches!(ch, ' ' | '"' | '<' | '>' | '^' | '`' | '{' | '}' | '#')
            || ch.is_ascii_control()
            || (!is_link && matches!(ch, '%' | '[' | ']'));
        if is_escaped {
            target.push_str(&format!("%{:02x}", u32::from(ch)));
        } else {
            target.push(ch);
        }
    }
    target
}

/// The link that an element describes, or nothing where it does not name the cells.
fn read_hyperlink(
    node: &Node,
    xml: &[u8],
    entries: &[RelationshipEntry],
    part_uri: &str,
) -> Option<Hyperlink> {
    if !node.is("hyperlink") {
        return None;
    }
    let range = parse_bounded_a1_rect(node.attribute("ref")?, part_uri, "hyperlink").ok()?;
    let text = |name: &str| {
        let value = node.attribute(name);
        value.map(|value| decode_cell_text(value.to_string()))
    };
    let relationship = node.relationship().map(|(_, id)| id.to_string());
    let target = relationship.as_ref().and_then(|id| {
        let entry = entries.iter().find(|entry| entry.id == *id)?;
        Some(address_of_target(&entry.target))
    });
    let (address, place) = target.unwrap_or_default();
    Some(Hyperlink {
        screen_tip: text("tooltip").unwrap_or_default(),
        display: text("display"),
        relationship_id: relationship,
        source: Some(xml[node.span.clone()].to_vec()),
        ..Hyperlink::new(range, &address, &text("location").unwrap_or(place))
    })
}

pub(super) fn read_hyperlinks(
    package: &OpcPackage,
    part_uri: &str,
    entries: &[RelationshipEntry],
) -> OmResult<Vec<Hyperlink>> {
    let Some(part) = package.part(part_uri) else {
        return Ok(Vec::new());
    };
    let xml = outside_sheet_data(&part.bytes);
    let children = worksheet_children(&xml)?;
    let Some(list) = children
        .iter()
        .find(|child| child.local_name == b"hyperlinks")
    else {
        return Ok(Vec::new());
    };
    let xml = &xml[list.span.clone()];
    Ok(parse_node(xml, None)?
        .children
        .iter()
        .filter_map(|node| read_hyperlink(node, xml, entries, part_uri))
        .collect())
}

struct LinkWriter<'a> {
    part_uri: &'a str,
    entries: &'a [RelationshipEntry],
    relationships: &'a mut PartRelationships,
    relationship_type: Option<&'static str>,
    prefix: &'a str,
    declaration: &'a str,
    /// The relationships that are still needed.
    used: BTreeSet<String>,
    /// The relationships that were added, by their targets.
    added: BTreeMap<String, String>,
}

impl LinkWriter<'_> {
    fn link_xml(&mut self, link: &Hyperlink) -> OmResult<Vec<u8>> {
        let source = match &link.source {
            Some(source) => Some((parse_node(source, None)?, source)),
            None => None,
        };
        let reference = rect_reference(&link.range);
        if let Some((node, xml)) = &source
            && let Some(old) = read_hyperlink(node, xml, self.entries, self.part_uri)
            && old.address == link.address
            && old.sub_address == link.sub_address
            && old.screen_tip == link.screen_tip
            && old.display == link.display
        {
            self.used.extend(old.relationship_id);
            if old.range == link.range {
                return Ok(xml.to_vec());
            }
            let tag = with_attributes(&xml[node.open.clone()], &[("ref", Some(reference))])?;
            return Ok(replace_spans(xml, vec![(node.open.clone(), tag)]));
        }
        let id = self.relationship_of(link)?;
        let named = source
            .as_ref()
            .and_then(|(node, _)| node.relationship())
            .map(|(name, _)| name);
        let text = |value: &str| (!value.is_empty()).then(|| encode_attribute_text(value));
        let has_place = !link.sub_address.is_empty();
        let attributes = [
            ("ref", Some(reference)),
            (named.unwrap_or("r:id"), id.clone()),
            ("location", text(&link.sub_address)),
            ("tooltip", text(&link.screen_tip)),
            (
                "display",
                // Excel leaves the text out where a link has an address and a place in it.
                link.display
                    .as_deref()
                    .filter(|_| !has_place || link.address.is_empty())
                    .map(encode_attribute_text),
            ),
        ];
        let (node, xml) = match &source {
            Some((node, xml)) => (node, xml.as_slice()),
            None => {
                let declaration = if id.is_some() { self.declaration } else { "" };
                let new = format!("<{}hyperlink{declaration}/>", self.prefix);
                return with_attributes(new.as_bytes(), &attributes);
            }
        };
        let mut tag = with_attributes(&xml[node.open.clone()], &attributes)?;
        if named.is_none() && id.is_some() && !self.declaration.is_empty() {
            let place = tag
                .iter()
                .position(u8::is_ascii_whitespace)
                .unwrap_or(tag.len());
            tag.splice(place..place, self.declaration.bytes());
        }
        Ok(replace_spans(xml, vec![(node.open.clone(), tag)]))
    }

    /// The relationship with the address of a link, which is added where the package has none.
    fn relationship_of(&mut self, link: &Hyperlink) -> OmResult<Option<String>> {
        if link.address.is_empty() {
            return Ok(None);
        }
        let known = link.relationship_id.as_ref().filter(|id| {
            self.entries.iter().any(|entry| {
                // The place is written into the worksheet, so the target must not have one.
                entry.id == **id
                    && address_of_target(&entry.target) == (link.address.clone(), String::new())
            })
        });
        if let Some(id) = known {
            self.used.insert(id.clone());
            return Ok(Some(id.clone()));
        }
        let target = target_of_address(&link.address);
        if let Some(id) = self.added.get(&target) {
            return Ok(Some(id.clone()));
        }
        let relationship_type = self.relationship_type.ok_or_else(|| {
            OmError::unsupported("hyperlink relationships are not defined for this dialect")
        })?;
        let id = self.relationships.add_external(relationship_type, &target);
        self.added.insert(target, id.clone());
        Ok(Some(id))
    }
}

/// Writes the list of links that the model has into a worksheet whose links changed.
pub(super) fn save_hyperlinks(
    package: &mut OpcPackage,
    part_uri: &str,
    worksheet: &WorksheetData,
    dialect: OoxmlDialect,
) -> OmResult<()> {
    if !worksheet.layout_changes.hyperlinks {
        return Ok(());
    }
    let xml = package
        .part(part_uri)
        .ok_or_else(|| OmError::invalid_state(format!("the package has no {part_uri}")))?
        .bytes
        .clone();
    let children = worksheet_children(&xml)?;
    let mut relationships = PartRelationships::of(package, part_uri)?;
    let entries = relationships.entries()?;
    let prefix = String::from_utf8_lossy(&root_element_prefix(&xml)).into_owned();
    let declaration = relationships_declaration(
        &xml,
        &children,
        dialect.office_document_relationships_namespace(),
    );
    let mut writer = LinkWriter {
        part_uri,
        entries: &entries,
        relationships: &mut relationships,
        relationship_type: relationship_type(dialect, OoxmlRelationshipKind::Hyperlink),
        prefix: &prefix,
        declaration: &declaration,
        used: BTreeSet::new(),
        added: BTreeMap::new(),
    };
    let mut content = Vec::new();
    for link in worksheet.hyperlinks() {
        content.extend(writer.link_xml(link)?);
    }
    let old = children
        .iter()
        .find(|child| child.local_name == b"hyperlinks");
    let mut open = format!("<{prefix}hyperlinks>").into_bytes();
    if let Some(old) = old {
        // What could not be read stays.
        let xml = &xml[old.span.clone()];
        let node = parse_node(xml, None)?;
        for child in &node.children {
            if read_hyperlink(child, xml, &entries, part_uri).is_none() {
                content.extend_from_slice(&xml[child.span.clone()]);
                let id = child.relationship().map(|(_, id)| id.to_string());
                writer.used.extend(id);
            }
        }
        if node.open != node.span {
            open = xml[node.open.clone()].to_vec();
        }
    }
    let used = writer.used;
    let element = if content.is_empty() {
        Vec::new()
    } else {
        let close = format!("</{prefix}hyperlinks>").into_bytes();
        [open, content, close].concat()
    };
    for entry in &entries {
        let is_link = relationship_type_is(
            dialect,
            &entry.relationship_type,
            OoxmlRelationshipKind::Hyperlink,
        );
        if is_link && !used.contains(&entry.id) {
            relationships.remove(&entry.id);
        }
    }
    relationships.save(package)?;
    let edit = child_edit(&children, b"hyperlinks", &BEFORE_HYPERLINKS, element);
    package.replace_part_bytes(part_uri, replace_spans(&xml, edit.into_iter().collect()))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn addresses_and_targets_stand_for_each_other() {
        for (address, target) in [
            (
                "http://example.com/a?b=1&c=%20",
                "http://example.com/a?b=1&c=%20",
            ),
            (
                "mailto:a@example.com?subject=hi",
                "mailto:a@example.com?subject=hi",
            ),
            (r"C:\Temp\my file.xlsx", r"file:///C:\Temp\my%20file.xlsx"),
            (
                r"\\server\share\100%.xlsx",
                r"file:///\\server\share\100%25.xlsx",
            ),
            (r"..\[old].xlsx", r"..\%5bold%5d.xlsx"),
            (
                "\u{bcf4}\u{ace0}\u{c11c}.xlsx",
                "\u{bcf4}\u{ace0}\u{c11c}.xlsx",
            ),
        ] {
            assert_eq!(target_of_address(address), target);
            assert_eq!(
                address_of_target(target),
                (address.to_string(), String::new())
            );
        }
        assert_eq!(
            target_of_address("http://example.com/a b"),
            "http://example.com/a%20b"
        );
        assert_eq!(
            address_of_target("#Sheet2!A1"),
            (String::new(), "Sheet2!A1".to_string())
        );
        assert_eq!(
            address_of_target("http://example.com/#top"),
            ("http://example.com/".to_string(), "top".to_string())
        );
        // What is not text stays.
        assert_eq!(address_of_target("a%ff%.xlsx").0, "a%ff%.xlsx");
    }
}
