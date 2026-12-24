//! The parts of a package and how they refer to each other.

use crate::records::damaged;
use office_common::OmResult;
use office_opc::{OpcPackage, OpcPart};
use quick_xml::Reader;
use quick_xml::events::Event;
use std::collections::BTreeMap;

const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const RELATIONSHIPS_TYPE: &str = "application/vnd.openxmlformats-package.relationships+xml";
const CONTENT_TYPES: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const CONTENT_TYPES_PART: &str = "[Content_Types].xml";

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Relationship {
    pub id: String,
    /// A web address, whose last part says what the target is.
    pub kind: String,
    target: String,
    is_external: bool,
    /// The number of the part that it leads to.
    pub part: Option<usize>,
}

impl Relationship {
    pub fn new(id: String, kind: String, target: String, is_external: bool) -> Self {
        Self {
            id,
            kind,
            target,
            is_external,
            part: None,
        }
    }

    pub fn name(&self) -> &str {
        self.kind.rsplit('/').next().unwrap_or_default()
    }
}

/// What becomes of a part.
#[derive(Debug)]
pub(super) enum Outcome {
    Kept,
    Replaced {
        content_type: &'static str,
        bytes: Vec<u8>,
    },
    LeftOut,
}

/// The parts of a package by their numbers.
#[derive(Debug)]
pub(super) struct Parts<'a> {
    parts: &'a [OpcPart],
    /// The relationships of the package itself.
    pub root: Vec<Relationship>,
    relationships: Vec<Vec<Relationship>>,
}

fn attribute(element: &quick_xml::events::BytesStart<'_>, name: &str) -> OmResult<Option<String>> {
    let attribute = element.try_get_attribute(name);
    let attribute = attribute.map_err(|_| damaged("a relationship cannot be read"))?;
    attribute
        .map(|attribute| {
            let value = attribute.unescape_value();
            let value = value.map_err(|_| damaged("a relationship cannot be read"))?;
            Ok(value.into_owned())
        })
        .transpose()
}

/// The name of a part that a target leads to from the folder of its source.
fn resolved(folder: &str, target: &str) -> String {
    let mut segments = Vec::new();
    if !target.starts_with('/') {
        segments.extend(folder.split('/').filter(|segment| !segment.is_empty()));
    }
    for segment in target.split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                segments.pop();
            }
            segment => segments.push(segment),
        }
    }
    segments.join("/")
}

fn folder(name: &str) -> &str {
    name.rsplit_once('/').map_or("", |(folder, _)| folder)
}

/// The name of the part that has the relationships of another.
fn relationships_name(name: &str) -> String {
    let (folder, name) = name.rsplit_once('/').unwrap_or(("", name));
    let separator = if folder.is_empty() { "" } else { "/" };
    format!("{folder}{separator}_rels/{name}.rels")
}

impl<'a> Parts<'a> {
    pub fn read(package: &'a OpcPackage) -> OmResult<Self> {
        let parts = package.parts();
        let mut numbers = BTreeMap::new();
        for (number, part) in parts.iter().enumerate() {
            numbers.insert(OpcPackage::canonical_part_identity(&part.name)?, number);
        }
        let number = |name: &str| {
            let identity = OpcPackage::canonical_part_identity(name).ok()?;
            numbers.get(&identity).copied()
        };
        let relationships = |name: &str| -> OmResult<Vec<Relationship>> {
            let Some(part) = number(&relationships_name(name)) else {
                return Ok(Vec::new());
            };
            let mut read = Vec::new();
            let mut reader = Reader::from_reader(parts[part].bytes.as_slice());
            loop {
                let event = reader.read_event();
                let event = event.map_err(|_| damaged("a relationship cannot be read"))?;
                let element = match event {
                    Event::Start(element) | Event::Empty(element) => element,
                    Event::Eof => return Ok(read),
                    _ => continue,
                };
                if element.local_name().as_ref() != b"Relationship" {
                    continue;
                }
                let target = attribute(&element, "Target")?.unwrap_or_default();
                let mode = attribute(&element, "TargetMode")?;
                let is_external = mode.is_some_and(|mode| mode == "External");
                let part = (!is_external).then(|| number(&resolved(folder(name), &target)));
                read.push(Relationship {
                    id: attribute(&element, "Id")?.unwrap_or_default(),
                    kind: attribute(&element, "Type")?.unwrap_or_default(),
                    target,
                    is_external,
                    part: part.flatten(),
                });
            }
        };
        Ok(Self {
            parts,
            root: relationships("")?,
            relationships: (parts.iter())
                .map(|part| relationships(&part.name))
                .collect::<OmResult<_>>()?,
        })
    }

    pub fn count(&self) -> usize {
        self.parts.len()
    }

    pub fn bytes(&self, part: usize) -> &'a [u8] {
        &self.parts[part].bytes
    }

    pub fn name(&self, part: usize) -> &'a str {
        &self.parts[part].name
    }

    /// The relationships of a part.
    pub fn of(&self, part: usize) -> &[Relationship] {
        &self.relationships[part]
    }

    /// The first part that a part leads to by relationships of a kind.
    pub fn target(&self, part: usize, name: &str) -> Option<usize> {
        let mut relationships = self.of(part).iter();
        relationships
            .find_map(|relationship| relationship.part.filter(|_| relationship.name() == name))
    }

    /// Builds the package. `shared_strings` are the texts of a workbook that had no part for
    /// them, whose number is `workbook`.
    pub fn finish(
        self,
        mut outcomes: Vec<Outcome>,
        workbook: usize,
        shared_strings: Option<(&'static str, Vec<u8>)>,
    ) -> OmResult<OpcPackage> {
        let names = self.new_names(&outcomes);
        let mut parts = Vec::<OpcPart>::new();
        // The package has relationships too, so there is a source without a number.
        let sources = std::iter::once(None).chain((0..self.count()).map(Some));
        let mut written = Vec::new();
        for source in sources {
            let (name, relationships) = match source {
                None => ("", &self.root),
                Some(part) => match &names[part] {
                    Some(name) => (name.as_str(), &self.relationships[part]),
                    None => continue,
                },
            };
            let mut xml = Vec::new();
            for relationship in relationships {
                let target = match relationship.part {
                    None => relationship.target.clone(),
                    Some(part) => match &names[part] {
                        Some(name) => {
                            let file = name.rsplit('/').next().unwrap_or_default();
                            let folder = relationship.target.rsplit_once('/');
                            folder.map_or_else(
                                || file.to_string(),
                                |(folder, _)| format!("{folder}/{file}"),
                            )
                        }
                        None => continue,
                    },
                };
                xml.push(Relationship {
                    target,
                    ..relationship.clone()
                });
            }
            if source == Some(workbook)
                && let Some((content_type, bytes)) = &shared_strings
            {
                let name = self.unused_name(&names, "xl/sharedStrings.xml");
                xml.push(Relationship {
                    id: unused_id(&xml),
                    kind: format!("{}/sharedStrings", crate::xml::RELATIONSHIPS),
                    target: format!("/{name}"),
                    is_external: false,
                    part: None,
                });
                parts.push(OpcPart {
                    name,
                    content_type: Some((*content_type).to_string()),
                    compression: self.parts[workbook].compression,
                    bytes: bytes.clone().into(),
                });
            }
            if !xml.is_empty() {
                written.push(OpcPart {
                    name: relationships_name(name),
                    content_type: Some(RELATIONSHIPS_TYPE.to_string()),
                    compression: self.parts[workbook].compression,
                    bytes: relationships_part(&xml).into(),
                });
            }
        }
        for (number, name) in names.into_iter().enumerate() {
            let Some(name) = name else { continue };
            let part = &self.parts[number];
            let outcome = std::mem::replace(&mut outcomes[number], Outcome::LeftOut);
            let (content_type, bytes) = match outcome {
                Outcome::Replaced {
                    content_type,
                    bytes,
                } => (Some(content_type.to_string()), bytes.into()),
                _ => (part.content_type.clone(), part.bytes.clone()),
            };
            parts.push(OpcPart {
                name,
                content_type,
                compression: part.compression,
                bytes,
            });
        }
        parts.append(&mut written);
        parts.insert(
            0,
            OpcPart {
                name: CONTENT_TYPES_PART.to_string(),
                content_type: None,
                compression: self.parts[workbook].compression,
                bytes: content_types_part(&parts).into(),
            },
        );
        OpcPackage::try_new(parts)
    }

    /// The names of the parts in the new package. Parts that were binary end in `.xml`.
    fn new_names(&self, outcomes: &[Outcome]) -> Vec<Option<String>> {
        let is_plumbing = |name: &str| {
            name.eq_ignore_ascii_case(CONTENT_TYPES_PART)
                || name.to_ascii_lowercase().ends_with(".rels")
        };
        let mut names = Vec::<Option<String>>::new();
        for (part, outcome) in self.parts.iter().zip(outcomes) {
            names.push(match outcome {
                Outcome::Kept if !is_plumbing(&part.name) => Some(part.name.clone()),
                _ => None,
            });
        }
        for (number, outcome) in outcomes.iter().enumerate() {
            if let Outcome::Replaced { .. } = outcome {
                let name = &self.parts[number].name;
                let (folder, file) = name.rsplit_once('/').unwrap_or(("", name));
                let stem = file.rsplit_once('.').map_or(file, |(stem, _)| stem);
                let separator = if folder.is_empty() { "" } else { "/" };
                let name = format!("{folder}{separator}{stem}.xml");
                names[number] = Some(self.unused_name(&names, &name));
            }
        }
        names
    }

    /// A name that no part has, neither before nor afterwards.
    fn unused_name(&self, names: &[Option<String>], name: &str) -> String {
        let is_used = |name: &str| {
            let old = self.parts.iter().map(|part| part.name.as_str());
            let mut all = old.chain(names.iter().flatten().map(String::as_str));
            all.any(|used| used.eq_ignore_ascii_case(name))
        };
        let (stem, extension) = name.rsplit_once('.').unwrap_or((name, "xml"));
        let numbered = (1..).map(|number| format!("{stem}_{number}.{extension}"));
        let mut candidates = std::iter::once(name.to_string()).chain(numbered);
        candidates.find(|name| !is_used(name)).unwrap_or_default()
    }
}

fn unused_id(relationships: &[Relationship]) -> String {
    let mut ids = (relationships.len() + 1..).map(|number| format!("rId{number}"));
    let is_used = |id: &String| relationships.iter().any(|used| used.id == *id);
    ids.find(|id| !is_used(id)).unwrap_or_default()
}

pub(crate) fn relationships_part(relationships: &[Relationship]) -> Vec<u8> {
    let mut xml = crate::xml::Xml::new();
    xml.start("Relationships").attribute("xmlns", RELATIONSHIPS);
    for relationship in relationships {
        xml.start("Relationship").attribute("Id", &relationship.id);
        xml.attribute("Type", &relationship.kind);
        xml.attribute("Target", &relationship.target);
        if relationship.is_external {
            xml.attribute("TargetMode", "External");
        }
        xml.end();
    }
    xml.end();
    xml.into_bytes()
}

fn extension(name: &str) -> Option<String> {
    let file = name.rsplit('/').next()?;
    Some(file.rsplit_once('.')?.1.to_ascii_lowercase())
}

/// Names the type of each part: by its extension if all parts that end in it are the same.
pub(crate) fn content_types_part(parts: &[OpcPart]) -> Vec<u8> {
    let mut defaults = BTreeMap::<String, Option<&str>>::new();
    for part in parts {
        if let Some(extension) = extension(&part.name) {
            let content_type = part.content_type.as_deref();
            let default = defaults.entry(extension).or_insert(content_type);
            if *default != content_type {
                *default = None;
            }
        }
    }
    defaults.insert("xml".to_string(), Some("application/xml"));
    let mut xml = crate::xml::Xml::new();
    xml.start("Types").attribute("xmlns", CONTENT_TYPES);
    for (extension, content_type) in &defaults {
        if let Some(content_type) = content_type {
            xml.start("Default").attribute("Extension", extension);
            xml.attribute("ContentType", content_type).end();
        }
    }
    for part in parts {
        let default = extension(&part.name).and_then(|extension| defaults[&extension]);
        if let Some(content_type) = &part.content_type
            && default != Some(content_type)
        {
            xml.start("Override");
            xml.attribute("PartName", format!("/{}", part.name));
            xml.attribute("ContentType", content_type).end();
        }
    }
    xml.end();
    xml.into_bytes()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn targets_count_from_the_folder_of_their_source() {
        assert_eq!(
            resolved("xl/worksheets", "../tables/table1.bin"),
            "xl/tables/table1.bin"
        );
        assert_eq!(resolved("xl", "/xl/styles.bin"), "xl/styles.bin");
        assert_eq!(resolved("", "xl/./workbook.bin"), "xl/workbook.bin");
        assert_eq!(resolved("xl", "../../../a.xml"), "a.xml");
    }

    #[test]
    fn relationships_stand_beside_their_source() {
        assert_eq!(relationships_name(""), "_rels/.rels");
        assert_eq!(
            relationships_name("xl/workbook.bin"),
            "xl/_rels/workbook.bin.rels"
        );
    }
}
