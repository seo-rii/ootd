use super::active_content::{collect_package_relationship_entries, relationship_is_external};
use super::package_parts::{CONTENT_TYPES, parts_owned_by, remove_part, without_children};
use super::xml_tree::{parse_node, replace_spans};
use super::{LoadedXlsxWorkbook, xml_error, xml_local_name};
use office_common::{OmError, OmResult};
use office_opc::{OpcPackage, OpcPart};
use quick_xml::Reader;
use quick_xml::events::Event;
use std::collections::{BTreeMap, BTreeSet};
use std::io::Cursor;

const DIGITAL_SIGNATURE_RELATIONSHIP_PREFIXES: [&str; 2] = [
    "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/",
    "http://schemas.microsoft.com/package/2006/relationships/digital-signature/",
];
const DIGITAL_SIGNATURE_RELATIONSHIP_SUFFIXES: [&str; 3] = ["origin", "signature", "certificate"];
const XML_SIGNATURE_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml";
const DIGITAL_SIGNATURE_CONTENT_TYPES: [&str; 3] = [
    "application/vnd.openxmlformats-package.digital-signature-origin",
    XML_SIGNATURE_CONTENT_TYPE,
    "application/vnd.openxmlformats-package.digital-signature-certificate",
];
const RELATIONSHIPS_CONTENT_TYPE: &str = "application/vnd.openxmlformats-package.relationships+xml";

#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct DigitalSignatureInventory {
    part_uris: Vec<String>,
    relationship_part_uris: Vec<String>,
}

impl DigitalSignatureInventory {
    pub fn has_artifacts(&self) -> bool {
        !self.part_uris.is_empty() || !self.relationship_part_uris.is_empty()
    }

    pub fn part_uris(&self) -> &[String] {
        &self.part_uris
    }

    pub fn relationship_part_uris(&self) -> &[String] {
        &self.relationship_part_uris
    }
}

impl LoadedXlsxWorkbook {
    /// The parts with the signatures of the workbook, by their numbers: `sig2.xml` comes before
    /// `sig10.xml`.
    pub fn digital_signatures(&self) -> OmResult<Vec<String>> {
        signatures(&self.package)
    }

    /// Takes one signature away with its certificates. With the last one goes everything that
    /// belongs to signatures, so that the workbook can be saved.
    ///
    /// The result names the parts that went, and those with relationships that did. Nothing
    /// changes where this fails.
    pub fn remove_digital_signature(
        &mut self,
        part_uri: &str,
    ) -> OmResult<DigitalSignatureInventory> {
        let signatures = signatures(&self.package)?;
        let part_uri = part_uri.trim_start_matches('/');
        let is_wanted = |found: &&String| found.eq_ignore_ascii_case(part_uri);
        let Some(signature) = signatures.iter().find(is_wanted) else {
            return Err(OmError::invalid_argument(format!(
                "the workbook has no signature {part_uri}"
            )));
        };
        if signatures.len() == 1 {
            return self.remove_digital_signatures();
        }
        let mut removed = parts_owned_by(&self.package, signature)?;
        let is_of_signatures = |part_uri: &str| {
            let part = self.package.part(part_uri);
            part.is_some_and(is_signature_part)
        };
        removed.retain(|part_uri| is_of_signatures(part_uri));
        removed.insert(signature.clone());
        self.remove_signature_parts(removed, false)
    }

    /// Takes all signatures away, valid ones or not, with everything that belongs to them. The
    /// workbook can be saved after that.
    ///
    /// The result names the parts that went, and those with relationships that did. Nothing
    /// changes where this fails.
    pub fn remove_digital_signatures(&mut self) -> OmResult<DigitalSignatureInventory> {
        let parts = self.package.parts().iter();
        let parts = parts.filter(|part| is_signature_part(part) && part.name != CONTENT_TYPES);
        let removed = parts.map(|part| part.name.clone()).collect();
        self.remove_signature_parts(removed, true)
    }

    fn remove_signature_parts(
        &mut self,
        mut removed: BTreeSet<String>,
        is_all: bool,
    ) -> OmResult<DigitalSignatureInventory> {
        let mut package = self.package.clone();
        let mut removed_ids = BTreeMap::<String, BTreeSet<String>>::new();
        for relationship in collect_package_relationship_entries(&package)? {
            let source = relationship.owner_part_uri.as_ref();
            if source.is_some_and(|source| removed.contains(source)) {
                removed_ids
                    .entry(relationship.relationship_part_uri)
                    .or_default();
                continue;
            }
            let entry = relationship.entry;
            let target = package.part(&entry.target);
            let is_removed = !relationship_is_external(&entry)
                && target.is_some_and(|target| removed.contains(&target.name));
            let is_of_signatures = is_digital_signature_relationship_type(&entry.relationship_type);
            if is_of_signatures && (is_all || is_removed) {
                let ids = removed_ids.entry(relationship.relationship_part_uri);
                ids.or_default().insert(entry.id);
            } else if is_removed {
                return Err(OmError::invalid_state(format!(
                    "the part {} of a signature also belongs to {}",
                    entry.target,
                    source.map_or("the package", String::as_str)
                )));
            }
        }
        for (part_uri, ids) in &removed_ids {
            let Some(part) = package.part(part_uri) else {
                continue;
            };
            let root = parse_node(&part.bytes, None)?;
            let edits = without_children(&root, "Id", |id| ids.contains(id));
            let xml = replace_spans(&part.bytes, edits);
            package.replace_part_bytes(part_uri, xml)?;
        }
        for part_uri in &removed {
            remove_part(&mut package, part_uri)?;
        }
        if is_all && let Some(part) = package.part(CONTENT_TYPES) {
            let root = parse_node(&part.bytes, None)?;
            let edits = without_children(&root, "ContentType", is_digital_signature_content_type);
            let xml = replace_spans(&part.bytes, edits);
            package.replace_part_bytes(CONTENT_TYPES, xml)?;
        }
        let left = collect_digital_signature_inventory(&package)?;
        if is_all && left.has_artifacts() {
            return Err(OmError::invalid_state(
                "a part that is no signature is marked as one",
            ));
        }
        // The relationships of a part go with it.
        let gone = |part: &&OpcPart| !package.contains(&part.name);
        let gone = self.package.parts().iter().filter(gone);
        removed.extend(gone.map(|part| part.name.clone()));
        let is_kept = |uri: &str| !removed.contains(uri.trim_start_matches('/'));
        self.state.opaque_parts.retain(|part| is_kept(&part.uri));
        self.package = package;
        self.digital_signature_inventory = left;
        Ok(DigitalSignatureInventory {
            part_uris: removed.into_iter().collect(),
            relationship_part_uris: removed_ids.into_keys().collect(),
        })
    }
}

/// The parts that have the content type of a signature, or a relationship that says so.
fn signatures(package: &OpcPackage) -> OmResult<Vec<String>> {
    let relationships = collect_package_relationship_entries(package)?;
    let targets = relationships.iter().filter(|relationship| {
        let kind = relationship.entry.relationship_type.to_ascii_lowercase();
        is_digital_signature_relationship_type(&kind)
            && kind.ends_with("/signature")
            && !relationship_is_external(&relationship.entry)
    });
    let targets = targets.filter_map(|relationship| package.part(&relationship.entry.target));
    let typed = package.parts().iter().filter(|part| {
        let content_type = part.content_type.as_deref();
        content_type.is_some_and(|found| media_type(found) == XML_SIGNATURE_CONTENT_TYPE)
    });
    let found = targets.chain(typed).map(|part| part.name.clone());
    let mut signatures = found
        .collect::<BTreeSet<_>>()
        .into_iter()
        .collect::<Vec<_>>();
    signatures.sort_by_key(|name| name.len());
    Ok(signatures)
}

fn media_type(content_type: &str) -> String {
    let media_type = content_type.split(';').next().unwrap_or_default();
    media_type.trim().to_ascii_lowercase()
}

pub(super) fn collect_digital_signature_inventory(
    package: &OpcPackage,
) -> OmResult<DigitalSignatureInventory> {
    let mut part_uris = BTreeSet::new();
    let mut relationship_part_uris = BTreeSet::new();

    for part in package.parts() {
        if is_signature_part(part) {
            part_uris.insert(part.name.clone());
        }
        if is_relationships_part(part)
            && relationships_part_has_signature_type(part.bytes.as_slice())?
        {
            relationship_part_uris.insert(part.name.clone());
        }
    }

    Ok(DigitalSignatureInventory {
        part_uris: part_uris.into_iter().collect(),
        relationship_part_uris: relationship_part_uris.into_iter().collect(),
    })
}

fn is_signature_part(part: &OpcPart) -> bool {
    part.name
        .split('/')
        .next()
        .is_some_and(|segment| segment.eq_ignore_ascii_case("_xmlsignatures"))
        || part
            .content_type
            .as_deref()
            .is_some_and(is_digital_signature_content_type)
}

fn is_relationships_part(part: &OpcPart) -> bool {
    part.name
        .rsplit_once('.')
        .is_some_and(|(_, extension)| extension.eq_ignore_ascii_case("rels"))
        || part.content_type.as_deref().is_some_and(|content_type| {
            content_type
                .split_once(';')
                .map_or(content_type, |(media_type, _)| media_type)
                .trim()
                .eq_ignore_ascii_case(RELATIONSHIPS_CONTENT_TYPE)
        })
}

fn is_digital_signature_content_type(content_type: &str) -> bool {
    DIGITAL_SIGNATURE_CONTENT_TYPES.contains(&media_type(content_type).as_str())
}

fn relationships_part_has_signature_type(xml: &[u8]) -> OmResult<bool> {
    let mut reader = Reader::from_reader(Cursor::new(xml));
    reader.config_mut().trim_text(true);
    let mut buffer = Vec::new();

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element)) | Ok(Event::Empty(element))
                if xml_local_name(element.name().as_ref()) == b"Relationship" =>
            {
                for attribute in element.attributes() {
                    let attribute = attribute.map_err(xml_error)?;
                    if attribute.key.as_ref() != b"Type" {
                        continue;
                    }
                    let relationship_type = attribute
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(xml_error)?;
                    if is_digital_signature_relationship_type(relationship_type.as_ref()) {
                        return Ok(true);
                    }
                }
            }
            Ok(Event::Eof) => return Ok(false),
            Ok(_) => {}
            Err(error) => return Err(xml_error(error)),
        }
        buffer.clear();
    }
}

fn is_digital_signature_relationship_type(relationship_type: &str) -> bool {
    DIGITAL_SIGNATURE_RELATIONSHIP_PREFIXES
        .iter()
        .any(|prefix| {
            DIGITAL_SIGNATURE_RELATIONSHIP_SUFFIXES
                .iter()
                .any(|suffix| {
                    relationship_type.len() == prefix.len() + suffix.len()
                        && relationship_type
                            .get(..prefix.len())
                            .is_some_and(|value| value.eq_ignore_ascii_case(prefix))
                        && relationship_type
                            .get(prefix.len()..)
                            .is_some_and(|value| value.eq_ignore_ascii_case(suffix))
                })
        })
}

#[cfg(test)]
mod tests {
    use super::is_digital_signature_relationship_type;

    #[test]
    fn signature_relationship_types_accept_standard_and_legacy_package_namespaces_only() {
        for relationship_type in [
            "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin",
            "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature",
            "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/certificate",
            "http://schemas.microsoft.com/package/2006/relationships/digital-signature/origin",
        ] {
            assert!(
                is_digital_signature_relationship_type(relationship_type),
                "{relationship_type}"
            );
        }
        for relationship_type in [
            "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin/extra",
            "http://example.com/package/2006/relationships/digital-signature/origin",
            "서명",
        ] {
            assert!(
                !is_digital_signature_relationship_type(relationship_type),
                "{relationship_type}"
            );
        }
    }
}
