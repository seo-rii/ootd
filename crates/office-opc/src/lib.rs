mod compound_file;
mod encryption;

pub use compound_file::{CompoundFile, CompoundItem, CompoundStorage, write_compound_file};
pub use encryption::{
    DEFAULT_PASSWORD, EncryptedPackage, MAX_PASSWORD_LENGTH, encrypt_package, is_encrypted_package,
};

use office_common::{OmError, OmErrorCode, OmResult, SharedBytes};
use quick_xml::events::Event;
use quick_xml::name::ResolveResult;
use quick_xml::{NsReader, Reader};
use std::collections::{BTreeMap, BTreeSet};
use std::io::{Cursor, Read, Write};
pub use zip::CompressionMethod;
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct LoadLimits {
    pub max_archive_bytes: u64,
    pub max_entries: usize,
    pub max_part_name_bytes: usize,
    pub max_entry_uncompressed_bytes: u64,
    pub max_total_uncompressed_bytes: u64,
    pub max_compression_ratio: u64,
    pub max_xml_depth: usize,
    pub max_xml_events: usize,
    pub max_xml_text_bytes: u64,
    pub max_xml_attribute_bytes: u64,
    pub max_xml_attributes_per_element: usize,
}

impl Default for LoadLimits {
    /// Enough for a worksheet of a million rows and sixteen columns with formulas: some 700 MB of
    /// XML, of which Excel makes a file of 120 MB. A program that opens files of strangers with
    /// little memory sets less, since such a workbook needs several times its XML.
    fn default() -> Self {
        Self {
            max_archive_bytes: 512 * 1024 * 1024,
            max_entries: 10_000,
            max_part_name_bytes: 1_024,
            max_entry_uncompressed_bytes: 1024 * 1024 * 1024,
            max_total_uncompressed_bytes: 2048 * 1024 * 1024,
            max_compression_ratio: 1_000,
            max_xml_depth: 256,
            max_xml_events: 128 * 1024 * 1024,
            max_xml_text_bytes: 512 * 1024 * 1024,
            max_xml_attribute_bytes: 512 * 1024 * 1024,
            max_xml_attributes_per_element: 256,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct OpcPart {
    pub name: String,
    pub content_type: Option<String>,
    pub compression: CompressionMethod,
    pub bytes: SharedBytes,
}

const UTF8_BOM: &[u8] = b"\xef\xbb\xbf";

#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct OpcPackage {
    parts: Vec<OpcPart>,
    /// XML parts whose source began with a UTF-8 byte order mark. Part bytes are held without it,
    /// because XML reader offsets do not count it, and serialization writes it back.
    utf8_bom_parts: BTreeSet<String>,
    /// Inconsistencies the package was loaded with. Spreadsheet applications open such packages,
    /// so rewriting one is allowed to keep them but not to add new ones.
    source_defects: BTreeSet<String>,
}

impl OpcPackage {
    /// Returns the canonical, case-folded identity used by package lookup and duplicate checks.
    pub fn canonical_part_identity(name: &str) -> OmResult<String> {
        Ok(canonical_part_name(name, OmErrorCode::InvalidArgument)?.identity)
    }

    /// Validates and normalizes every part name, then constructs a package with unique identities.
    pub fn try_new(mut parts: Vec<OpcPart>) -> OmResult<Self> {
        let canonical_names = canonical_part_names(&parts, OmErrorCode::InvalidArgument)?;
        for (part, canonical_name) in parts.iter_mut().zip(canonical_names) {
            part.name = canonical_name.spelling;
        }
        Ok(Self {
            parts,
            ..Self::default()
        })
    }

    /// Records an inconsistency the package had when it was loaded, under a caller-chosen key.
    pub fn record_source_defect(&mut self, key: impl Into<String>) {
        self.source_defects.insert(key.into());
    }

    /// Whether the package already had this inconsistency when it was loaded.
    pub fn has_source_defect(&self, key: &str) -> bool {
        self.source_defects.contains(key)
    }

    /// Replaces this package's source defects with those of `source`, for a package read back from
    /// bytes that `source` was serialized to.
    pub fn inherit_source_defects(&mut self, source: &Self) {
        self.source_defects.clone_from(&source.source_defects);
    }

    pub fn from_bytes(bytes: &[u8]) -> OmResult<Self> {
        Self::from_bytes_with_limits(bytes, LoadLimits::default())
    }

    pub fn from_bytes_with_limits(bytes: &[u8], limits: LoadLimits) -> OmResult<Self> {
        let archive_bytes = u64::try_from(bytes.len()).unwrap_or(u64::MAX);
        ensure_within_limit("archive bytes", archive_bytes, limits.max_archive_bytes)?;
        let declared_entry_count = preflight_zip_entry_count(bytes)?;
        ensure_within_limit(
            "entry count",
            declared_entry_count,
            u64::try_from(limits.max_entries).unwrap_or(u64::MAX),
        )?;

        let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(zip_error)?;
        let indexed_entry_count = u64::try_from(archive.len()).unwrap_or(u64::MAX);
        if indexed_entry_count != declared_entry_count {
            return Err(OmError::parse(format!(
                "OPC ZIP contains a duplicate ZIP entry name or inconsistent central directory: declared {declared_entry_count}, indexed {indexed_entry_count}"
            )));
        }
        ensure_within_limit(
            "entry count",
            indexed_entry_count,
            u64::try_from(limits.max_entries).unwrap_or(u64::MAX),
        )?;

        let mut declared_total = 0_u64;
        let mut part_identities = BTreeSet::new();
        for index in 0..archive.len() {
            let file = archive.by_index(index).map_err(zip_error)?;
            ensure_within_limit(
                "part name bytes",
                u64::try_from(file.name().len()).unwrap_or(u64::MAX),
                u64::try_from(limits.max_part_name_bytes).unwrap_or(u64::MAX),
            )?;
            if file.is_dir() {
                continue;
            }
            let canonical_name =
                canonical_part_name(&zip_entry_part_name(file.name()), OmErrorCode::Parse)?;
            if !part_identities.insert(canonical_name.identity.clone()) {
                return Err(OmError::parse(format!(
                    "duplicate OPC part identity: {}",
                    canonical_name.spelling
                )));
            }

            let uncompressed_bytes = file.size();
            ensure_within_limit(
                "entry uncompressed bytes",
                uncompressed_bytes,
                limits.max_entry_uncompressed_bytes,
            )?;
            declared_total = declared_total
                .checked_add(uncompressed_bytes)
                .ok_or_else(|| {
                    resource_limit_error(
                        "total uncompressed bytes",
                        u64::MAX,
                        limits.max_total_uncompressed_bytes,
                    )
                })?;
            ensure_within_limit(
                "total uncompressed bytes",
                declared_total,
                limits.max_total_uncompressed_bytes,
            )?;
            ensure_compression_ratio_within_limit(
                uncompressed_bytes,
                file.compressed_size(),
                limits.max_compression_ratio,
            )?;
        }

        let mut parts = Vec::with_capacity(archive.len());
        let mut content_types_xml = None;
        let mut actual_total = 0_u64;

        for index in 0..archive.len() {
            let mut file = archive.by_index(index).map_err(zip_error)?;
            if file.is_dir() {
                continue;
            }
            let name = normalize_part_name(&zip_entry_part_name(file.name()))?;
            let compression = file.compression();
            let mut part_bytes = Vec::new();
            let remaining_total = limits
                .max_total_uncompressed_bytes
                .saturating_sub(actual_total);
            let read_limit = limits
                .max_entry_uncompressed_bytes
                .min(remaining_total)
                .saturating_add(1);
            file.by_ref()
                .take(read_limit)
                .read_to_end(&mut part_bytes)
                .map_err(io_error)?;
            ensure_within_limit(
                "entry uncompressed bytes",
                u64::try_from(part_bytes.len()).unwrap_or(u64::MAX),
                limits.max_entry_uncompressed_bytes,
            )?;
            actual_total = actual_total
                .checked_add(u64::try_from(part_bytes.len()).unwrap_or(u64::MAX))
                .ok_or_else(|| {
                    resource_limit_error(
                        "total uncompressed bytes",
                        u64::MAX,
                        limits.max_total_uncompressed_bytes,
                    )
                })?;
            ensure_within_limit(
                "total uncompressed bytes",
                actual_total,
                limits.max_total_uncompressed_bytes,
            )?;
            if part_identity_key(&name).as_deref() == Some("[content_types].xml") {
                content_types_xml = Some(part_bytes.clone());
            }
            parts.push(OpcPart {
                name,
                content_type: None,
                compression,
                bytes: part_bytes.into(),
            });
        }

        if let Some(content_types_xml) = content_types_xml {
            preflight_xml_part("[Content_Types].xml", &content_types_xml, &limits)?;
            let manifest = parse_content_types(&content_types_xml)?;
            for part in &mut parts {
                part.content_type = manifest.resolve(&part.name);
            }
        }

        let mut utf8_bom_parts = BTreeSet::new();
        for part in &mut parts {
            if !is_xml_bearing_part(&part.name, part.content_type.as_deref()) {
                continue;
            }
            if part.bytes.starts_with(UTF8_BOM) {
                part.bytes.drain(..UTF8_BOM.len());
                utf8_bom_parts.extend(part_identity_key(&part.name));
            }
            match preflight_xml_part(&part.name, &part.bytes, &limits) {
                Err(error)
                    if error.code == OmErrorCode::Parse
                        && is_auxiliary_xml_part(&part.name, part.content_type.as_deref()) => {}
                result => result?,
            }
        }

        let mut package = Self::try_new(parts)
            .map_err(|error| OmError::new(OmErrorCode::Parse, error.message))?;
        package.utf8_bom_parts = utf8_bom_parts;
        if let Ok(manifest) = package.content_types_manifest_for_save() {
            package.source_defects = package
                .content_type_defects(&manifest)
                .into_iter()
                .map(|(key, _)| key)
                .collect();
        }
        Ok(package)
    }

    pub fn to_bytes(&self) -> OmResult<Vec<u8>> {
        let cursor = Cursor::new(Vec::new());
        let mut writer = ZipWriter::new(cursor);
        let canonical_names = canonical_part_names(&self.parts, OmErrorCode::InvalidArgument)?;

        for (part, canonical_name) in self.parts.iter().zip(canonical_names) {
            let options = SimpleFileOptions::DEFAULT.compression_method(part.compression);
            writer
                .start_file(&canonical_name.spelling, options)
                .map_err(zip_error)?;
            if self.utf8_bom_parts.contains(&canonical_name.identity) {
                writer.write_all(UTF8_BOM).map_err(io_error)?;
            }
            writer.write_all(&part.bytes).map_err(io_error)?;
        }

        let cursor = writer.finish().map_err(zip_error)?;
        Ok(cursor.into_inner())
    }

    pub fn contains(&self, name: &str) -> bool {
        let Some(identity) = part_identity_key(name) else {
            return false;
        };
        self.parts
            .iter()
            .any(|part| part_identity_key(&part.name).as_deref() == Some(identity.as_str()))
    }

    pub fn part(&self, name: &str) -> Option<&OpcPart> {
        let identity = part_identity_key(name)?;
        self.parts
            .iter()
            .find(|part| part_identity_key(&part.name).as_deref() == Some(identity.as_str()))
    }

    pub fn parts(&self) -> &[OpcPart] {
        &self.parts
    }

    /// Validates cached part content types before policy code inspects the package.
    pub fn validate_content_type_cache(&self) -> OmResult<()> {
        let manifest = self.content_types_manifest_for_save()?;
        self.validate_content_type_cache_against(&manifest)
    }

    /// Validates the content-types manifest against the current package before serialization.
    pub fn validate_content_types_for_save(&self) -> OmResult<()> {
        const CONTENT_TYPES_PART_NAME: &str = "[Content_Types].xml";

        let manifest = self.content_types_manifest_for_save()?;
        self.validate_content_type_cache_against(&manifest)?;
        let content_types_identity = part_identity_key(CONTENT_TYPES_PART_NAME)
            .expect("the fixed content-types part name is canonical");
        if manifest.overrides.contains_key(&content_types_identity) {
            return Err(OmError::invalid_state(format!(
                "OPC content type Override cannot target the manifest itself: {content_types_identity}"
            )));
        }
        for (key, message) in self.content_type_defects(&manifest) {
            if !self.has_source_defect(&key) {
                return Err(OmError::invalid_state(message));
            }
        }

        Ok(())
    }

    /// Overrides without a part and parts without a content type, as defect keys and messages.
    fn content_type_defects(&self, manifest: &ContentTypesManifest) -> Vec<(String, String)> {
        const CONTENT_TYPES_PART_NAME: &str = "[Content_Types].xml";

        let content_types_identity = part_identity_key(CONTENT_TYPES_PART_NAME)
            .expect("the fixed content-types part name is canonical");
        let identities = self
            .parts
            .iter()
            .filter_map(|part| part_identity_key(&part.name).map(|identity| (identity, part)))
            .filter(|(identity, _)| identity != &content_types_identity)
            .collect::<BTreeMap<_, _>>();
        let orphan_overrides = manifest
            .overrides
            .keys()
            .filter(|identity| {
                *identity != &content_types_identity && !identities.contains_key(*identity)
            })
            .map(|identity| {
                (
                    format!("content-type-override:{identity}"),
                    format!("OPC content type Override targets a missing package part: {identity}"),
                )
            });
        let untyped_parts = identities
            .iter()
            .filter(|(_, part)| manifest.resolve(&part.name).is_none())
            .map(|(identity, part)| {
                (
                    format!("content-type-missing:{identity}"),
                    format!(
                        "OPC package part has no content type in {CONTENT_TYPES_PART_NAME}: {}",
                        part.name
                    ),
                )
            });
        orphan_overrides.chain(untyped_parts).collect()
    }

    fn content_types_manifest_for_save(&self) -> OmResult<ContentTypesManifest> {
        const CONTENT_TYPES_PART_NAME: &str = "[Content_Types].xml";

        let manifest_part = self.part(CONTENT_TYPES_PART_NAME).ok_or_else(|| {
            OmError::invalid_state(format!(
                "OPC package is missing required {CONTENT_TYPES_PART_NAME}"
            ))
        })?;
        preflight_xml_part(
            CONTENT_TYPES_PART_NAME,
            manifest_part.bytes.as_slice(),
            &LoadLimits::default(),
        )
        .map_err(|error| {
            if error.code == OmErrorCode::ResourceLimit {
                error
            } else {
                OmError::invalid_state(format!(
                    "invalid {CONTENT_TYPES_PART_NAME}: {}",
                    error.message
                ))
            }
        })?;
        parse_content_types(manifest_part.bytes.as_slice()).map_err(|error| {
            OmError::invalid_state(format!(
                "invalid {CONTENT_TYPES_PART_NAME}: {}",
                error.message
            ))
        })
    }

    fn validate_content_type_cache_against(&self, manifest: &ContentTypesManifest) -> OmResult<()> {
        const CONTENT_TYPES_PART_NAME: &str = "[Content_Types].xml";
        let content_types_identity = part_identity_key(CONTENT_TYPES_PART_NAME)
            .expect("the fixed content-types part name is canonical");

        for part in &self.parts {
            if part_identity_key(&part.name).as_deref() == Some(content_types_identity.as_str()) {
                continue;
            }
            let resolved_content_type = manifest.resolve(&part.name);
            if part.content_type.as_deref() != resolved_content_type.as_deref() {
                return Err(OmError::invalid_state(format!(
                    "OPC package part {} has cached content type {:?} but {CONTENT_TYPES_PART_NAME} resolves {:?}",
                    part.name, part.content_type, resolved_content_type
                )));
            }
        }

        Ok(())
    }

    /// Declares the content type of relationship parts that were added to a package whose manifest
    /// names each of its own, as LibreOffice writes it, instead of the extension.
    pub fn declare_relationship_parts(&mut self) -> OmResult<()> {
        const CONTENT_TYPES_PART_NAME: &str = "[Content_Types].xml";
        const RELATIONSHIPS: &str = "application/vnd.openxmlformats-package.relationships+xml";

        let manifest = self.content_types_manifest_for_save()?;
        let is_undeclared = |part: &OpcPart| {
            part.content_type.as_deref() == Some(RELATIONSHIPS)
                && part.name.to_ascii_lowercase().ends_with(".rels")
                && manifest.resolve(&part.name).is_none()
        };
        let Some(manifest_part) = self
            .part(CONTENT_TYPES_PART_NAME)
            .filter(|_| self.parts.iter().any(is_undeclared))
        else {
            return Ok(());
        };
        let mut reader = Reader::from_reader(manifest_part.bytes.as_slice());
        loop {
            match reader.read_event().map_err(xml_error)? {
                Event::Start(root) => {
                    let name = root.name();
                    let prefix = name.prefix().map_or_else(String::new, |prefix| {
                        format!("{}:", String::from_utf8_lossy(prefix.as_ref()))
                    });
                    let declaration = format!(
                        "<{prefix}Default Extension=\"rels\" ContentType=\"{RELATIONSHIPS}\"/>"
                    );
                    let position = usize::try_from(reader.buffer_position())
                        .map_err(|_| OmError::invalid_state("the content types are too long"))?;
                    let mut bytes = manifest_part.bytes.clone();
                    bytes.splice(position..position, declaration.into_bytes());
                    return self.replace_part_bytes(CONTENT_TYPES_PART_NAME, bytes);
                }
                Event::Empty(_) | Event::Eof => return Ok(()),
                _ => {}
            }
        }
    }

    pub fn replace_part_bytes(
        &mut self,
        name: &str,
        bytes: impl Into<SharedBytes>,
    ) -> OmResult<()> {
        let canonical_name = canonical_part_name(name, OmErrorCode::InvalidArgument)?;
        let part = self
            .parts
            .iter_mut()
            .find(|part| {
                part_identity_key(&part.name).as_deref() == Some(canonical_name.identity.as_str())
            })
            .ok_or_else(|| {
                OmError::new(
                    OmErrorCode::NotFound,
                    format!("OPC part not found: {}", canonical_name.spelling),
                )
            })?;
        part.bytes = bytes.into();
        Ok(())
    }

    /// Shows `update` the name, the content type, and the bytes of each part, to change the latter
    /// two.
    pub fn update_parts(
        &mut self,
        mut update: impl FnMut(&str, &mut Option<String>, &mut SharedBytes) -> OmResult<()>,
    ) -> OmResult<()> {
        for part in &mut self.parts {
            update(&part.name, &mut part.content_type, &mut part.bytes)?;
        }
        Ok(())
    }

    pub fn add_part(&mut self, mut part: OpcPart) -> OmResult<()> {
        let canonical_name = canonical_part_name(&part.name, OmErrorCode::InvalidArgument)?;
        for existing_name in canonical_part_names(&self.parts, OmErrorCode::InvalidArgument)? {
            if existing_name.identity == canonical_name.identity {
                return Err(OmError::new(
                    OmErrorCode::InvalidArgument,
                    format!("OPC part already exists: {}", canonical_name.spelling),
                ));
            }
        }
        part.name = canonical_name.spelling;
        self.parts.push(part);
        Ok(())
    }

    pub fn remove_part(&mut self, name: &str) -> bool {
        let Some(identity) = part_identity_key(name) else {
            return false;
        };
        let original_len = self.parts.len();
        self.parts
            .retain(|part| part_identity_key(&part.name).as_deref() != Some(identity.as_str()));
        self.parts.len() != original_len
    }
}

fn ensure_within_limit(label: &str, actual: u64, maximum: u64) -> OmResult<()> {
    if actual > maximum {
        return Err(resource_limit_error(label, actual, maximum));
    }
    Ok(())
}

fn ensure_compression_ratio_within_limit(
    uncompressed_bytes: u64,
    compressed_bytes: u64,
    maximum_ratio: u64,
) -> OmResult<()> {
    if uncompressed_bytes == 0 {
        return Ok(());
    }
    let allowed_uncompressed =
        u128::from(compressed_bytes).saturating_mul(u128::from(maximum_ratio));
    if compressed_bytes == 0 || u128::from(uncompressed_bytes) > allowed_uncompressed {
        return Err(OmError::resource_limit(format!(
            "OPC ZIP compression ratio limit exceeded: {uncompressed_bytes} uncompressed bytes, {compressed_bytes} compressed bytes, maximum ratio {maximum_ratio}:1"
        )));
    }
    Ok(())
}

fn resource_limit_error(label: &str, actual: u64, maximum: u64) -> OmError {
    OmError::resource_limit(format!(
        "OPC ZIP {label} limit exceeded: {actual} > {maximum}"
    ))
}

fn is_xml_bearing_part(part_name: &str, content_type: Option<&str>) -> bool {
    let has_xml_extension = part_name
        .rsplit_once('.')
        .map(|(_, extension)| {
            extension.eq_ignore_ascii_case("xml")
                || extension.eq_ignore_ascii_case("rels")
                || extension.eq_ignore_ascii_case("vml")
        })
        .unwrap_or(false);
    has_xml_extension || content_type.is_some_and(content_type_is_xml)
}

fn content_type_is_xml(content_type: &str) -> bool {
    let media_type = content_type
        .split_once(';')
        .map(|(media_type, _)| media_type)
        .unwrap_or(content_type)
        .trim();
    media_type.eq_ignore_ascii_case("application/xml")
        || media_type.eq_ignore_ascii_case("text/xml")
        || media_type
            .get(media_type.len().saturating_sub(4)..)
            .is_some_and(|suffix| suffix.eq_ignore_ascii_case("+xml"))
}

/// Whether a malformed XML part can stay opaque instead of failing the whole package: custom XML
/// data, legacy VML drawings, and document properties, none of which carry workbook content and
/// which applications write in other encodings or with HTML-style markup.
fn is_auxiliary_xml_part(part_name: &str, content_type: Option<&str>) -> bool {
    let name = part_name.to_ascii_lowercase();
    (name.starts_with("customxml/") && !name.ends_with(".rels"))
        || (name.starts_with("docprops/") && !name.ends_with(".rels"))
        || name.ends_with(".vml")
        || content_type.is_some_and(|content_type| {
            content_type
                .eq_ignore_ascii_case("application/vnd.openxmlformats-officedocument.vmlDrawing")
        })
}

/// The part name a ZIP entry stands for. Some producers write Windows path separators, which
/// spreadsheet applications read as `/`.
fn zip_entry_part_name(entry_name: &str) -> String {
    entry_name.replace('\\', "/")
}

fn preflight_xml_part(part_name: &str, xml: &[u8], limits: &LoadLimits) -> OmResult<()> {
    let mut reader = Reader::from_reader(Cursor::new(xml));
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    let mut depth = 0_usize;
    let mut event_count = 0_usize;
    let mut text_bytes = 0_u64;
    let mut attribute_bytes = 0_u64;
    let mut root_seen = false;

    loop {
        let event = reader
            .read_event_into(&mut buffer)
            .map_err(|error| xml_part_parse_error(part_name, error))?;
        if matches!(event, Event::Eof) {
            if depth != 0 {
                return Err(xml_part_parse_error(
                    part_name,
                    format!("document ended with {depth} unclosed element(s)"),
                ));
            }
            if !root_seen {
                return Err(xml_part_parse_error(
                    part_name,
                    "document has no root element",
                ));
            }
            break;
        }

        event_count = event_count.checked_add(1).ok_or_else(|| {
            xml_resource_limit_error(
                part_name,
                "XML events",
                u64::MAX,
                limits.max_xml_events as u64,
            )
        })?;
        if event_count > limits.max_xml_events {
            return Err(xml_resource_limit_error(
                part_name,
                "XML events",
                event_count as u64,
                limits.max_xml_events as u64,
            ));
        }

        match event {
            event @ (Event::Start(_) | Event::Empty(_)) => {
                let (element, remains_open) = match event {
                    Event::Start(element) => (element, true),
                    Event::Empty(element) => (element, false),
                    _ => unreachable!("matched XML element event"),
                };
                let element_depth = depth.checked_add(1).ok_or_else(|| {
                    xml_resource_limit_error(
                        part_name,
                        "XML depth",
                        u64::MAX,
                        limits.max_xml_depth as u64,
                    )
                })?;
                if element_depth > limits.max_xml_depth {
                    return Err(xml_resource_limit_error(
                        part_name,
                        "XML depth",
                        element_depth as u64,
                        limits.max_xml_depth as u64,
                    ));
                }
                if depth == 0 {
                    if root_seen {
                        return Err(xml_part_parse_error(
                            part_name,
                            "document has more than one root element",
                        ));
                    }
                    root_seen = true;
                }

                let mut attributes_on_element = 0_usize;
                for attribute in element.attributes() {
                    let attribute =
                        attribute.map_err(|error| xml_part_parse_error(part_name, error))?;
                    attributes_on_element =
                        attributes_on_element.checked_add(1).ok_or_else(|| {
                            xml_resource_limit_error(
                                part_name,
                                "XML attributes per element",
                                u64::MAX,
                                limits.max_xml_attributes_per_element as u64,
                            )
                        })?;
                    if attributes_on_element > limits.max_xml_attributes_per_element {
                        return Err(xml_resource_limit_error(
                            part_name,
                            "XML attributes per element",
                            attributes_on_element as u64,
                            limits.max_xml_attributes_per_element as u64,
                        ));
                    }

                    let current_attribute_bytes = attribute
                        .key
                        .as_ref()
                        .len()
                        .checked_add(attribute.value.as_ref().len())
                        .and_then(|bytes| u64::try_from(bytes).ok())
                        .unwrap_or(u64::MAX);
                    attribute_bytes = attribute_bytes
                        .checked_add(current_attribute_bytes)
                        .ok_or_else(|| {
                            xml_resource_limit_error(
                                part_name,
                                "XML attribute bytes",
                                u64::MAX,
                                limits.max_xml_attribute_bytes,
                            )
                        })?;
                    if attribute_bytes > limits.max_xml_attribute_bytes {
                        return Err(xml_resource_limit_error(
                            part_name,
                            "XML attribute bytes",
                            attribute_bytes,
                            limits.max_xml_attribute_bytes,
                        ));
                    }
                    attribute
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(|error| xml_part_parse_error(part_name, error))?;
                }

                if remains_open {
                    depth = element_depth;
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    return Err(xml_part_parse_error(
                        part_name,
                        "closing element has no matching start element",
                    ));
                }
                depth -= 1;
            }
            Event::Text(text) => {
                let raw_text: &[u8] = text.as_ref();
                let current_text_bytes = u64::try_from(raw_text.len()).unwrap_or(u64::MAX);
                text_bytes = text_bytes.checked_add(current_text_bytes).ok_or_else(|| {
                    xml_resource_limit_error(
                        part_name,
                        "XML text bytes",
                        u64::MAX,
                        limits.max_xml_text_bytes,
                    )
                })?;
                if text_bytes > limits.max_xml_text_bytes {
                    return Err(xml_resource_limit_error(
                        part_name,
                        "XML text bytes",
                        text_bytes,
                        limits.max_xml_text_bytes,
                    ));
                }
                text.xml_content()
                    .map_err(|error| xml_part_parse_error(part_name, error))?;
                if depth == 0 && !raw_text.iter().all(u8::is_ascii_whitespace) {
                    return Err(xml_part_parse_error(
                        part_name,
                        "non-whitespace text appears outside the root element",
                    ));
                }
            }
            Event::CData(text) => {
                let raw_text: &[u8] = text.as_ref();
                let current_text_bytes = u64::try_from(raw_text.len()).unwrap_or(u64::MAX);
                text_bytes = text_bytes.checked_add(current_text_bytes).ok_or_else(|| {
                    xml_resource_limit_error(
                        part_name,
                        "XML text bytes",
                        u64::MAX,
                        limits.max_xml_text_bytes,
                    )
                })?;
                if text_bytes > limits.max_xml_text_bytes {
                    return Err(xml_resource_limit_error(
                        part_name,
                        "XML text bytes",
                        text_bytes,
                        limits.max_xml_text_bytes,
                    ));
                }
                text.xml_content()
                    .map_err(|error| xml_part_parse_error(part_name, error))?;
                if depth == 0 {
                    return Err(xml_part_parse_error(
                        part_name,
                        "CDATA appears outside the root element",
                    ));
                }
            }
            _ => {}
        }

        buffer.clear();
    }

    Ok(())
}

fn xml_resource_limit_error(part_name: &str, label: &str, actual: u64, maximum: u64) -> OmError {
    OmError::resource_limit(format!(
        "OPC {label} limit exceeded in {part_name}: {actual} > {maximum}"
    ))
}

fn xml_part_parse_error(part_name: &str, error: impl std::fmt::Display) -> OmError {
    OmError::parse(format!("invalid XML OPC part {part_name}: {error}"))
}

fn preflight_zip_entry_count(bytes: &[u8]) -> OmResult<u64> {
    try_preflight_zip_entry_count(bytes).ok_or_else(|| {
        OmError::parse("OPC ZIP end-of-central-directory entry count is missing or malformed")
    })
}

fn try_preflight_zip_entry_count(bytes: &[u8]) -> Option<u64> {
    const EOCD_SIGNATURE: [u8; 4] = [0x50, 0x4b, 0x05, 0x06];
    const ZIP64_EOCD_SIGNATURE: [u8; 4] = [0x50, 0x4b, 0x06, 0x06];
    const ZIP64_LOCATOR_SIGNATURE: [u8; 4] = [0x50, 0x4b, 0x06, 0x07];
    const EOCD_BYTES: usize = 22;
    const MAX_COMMENT_BYTES: usize = u16::MAX as usize;

    if bytes.len() < EOCD_BYTES {
        return None;
    }
    let search_start = bytes.len().saturating_sub(EOCD_BYTES + MAX_COMMENT_BYTES);
    let latest_start = bytes.len() - EOCD_BYTES;
    for offset in (search_start..=latest_start).rev() {
        if bytes.get(offset..offset.checked_add(4)?)? != EOCD_SIGNATURE {
            continue;
        }
        let comment_bytes = read_u16_le(bytes, offset + 20)? as usize;
        if offset.checked_add(EOCD_BYTES)?.checked_add(comment_bytes)? != bytes.len() {
            continue;
        }
        let entries = read_u16_le(bytes, offset + 10)?;
        if entries != u16::MAX {
            return Some(u64::from(entries));
        }

        let locator_offset = offset.checked_sub(20)?;
        if bytes.get(locator_offset..locator_offset.checked_add(4)?)? != ZIP64_LOCATOR_SIGNATURE {
            return None;
        }
        let zip64_offset = usize::try_from(read_u64_le(bytes, locator_offset + 8)?).ok()?;
        if bytes.get(zip64_offset..zip64_offset.checked_add(4)?)? != ZIP64_EOCD_SIGNATURE {
            return None;
        }
        return read_u64_le(bytes, zip64_offset + 32);
    }
    None
}

fn read_u16_le(bytes: &[u8], offset: usize) -> Option<u16> {
    let end = offset.checked_add(2)?;
    Some(u16::from_le_bytes(bytes.get(offset..end)?.try_into().ok()?))
}

fn read_u64_le(bytes: &[u8], offset: usize) -> Option<u64> {
    let end = offset.checked_add(8)?;
    Some(u64::from_le_bytes(bytes.get(offset..end)?.try_into().ok()?))
}

#[derive(Debug, Default)]
struct ContentTypesManifest {
    defaults: BTreeMap<String, String>,
    overrides: BTreeMap<String, String>,
}

impl ContentTypesManifest {
    fn resolve(&self, part_name: &str) -> Option<String> {
        let canonical_name = canonical_part_name(part_name, OmErrorCode::InvalidArgument).ok()?;
        if let Some(content_type) = self.overrides.get(&canonical_name.identity) {
            return Some(content_type.clone());
        }

        let file_name = canonical_name
            .identity
            .rsplit('/')
            .next()
            .expect("a canonical OPC part identity has a final path segment");
        let extension = file_name
            .rsplit_once('.')
            .map(|(_, ext)| ext.to_ascii_lowercase())?;
        self.defaults.get(&extension).cloned()
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct CanonicalPartName {
    spelling: String,
    identity: String,
}

fn canonical_part_names(
    parts: &[OpcPart],
    error_code: OmErrorCode,
) -> OmResult<Vec<CanonicalPartName>> {
    let mut identities = BTreeSet::new();
    let mut canonical_names = Vec::with_capacity(parts.len());
    for part in parts {
        let canonical_name = canonical_part_name(&part.name, error_code)?;
        if !identities.insert(canonical_name.identity.clone()) {
            return Err(OmError::new(
                error_code,
                format!("duplicate OPC part identity: {}", canonical_name.spelling),
            ));
        }
        canonical_names.push(canonical_name);
    }
    Ok(canonical_names)
}

fn normalize_part_name(name: &str) -> OmResult<String> {
    Ok(canonical_part_name(name, OmErrorCode::Parse)?.spelling)
}

fn part_identity_key(name: &str) -> Option<String> {
    canonical_part_name(name, OmErrorCode::InvalidArgument)
        .ok()
        .map(|name| name.identity)
}

fn canonical_part_name(name: &str, error_code: OmErrorCode) -> OmResult<CanonicalPartName> {
    let spelling = name.strip_prefix('/').unwrap_or(name);
    let invalid = |reason: &str| {
        OmError::new(
            error_code,
            format!("invalid OPC part name {name:?}: {reason}"),
        )
    };
    if spelling.is_empty() {
        return Err(invalid("name is empty"));
    }
    if spelling.starts_with('/') || spelling.ends_with('/') {
        return Err(invalid("leading or trailing slash"));
    }
    if spelling
        .chars()
        .any(|ch| ch.is_control() || matches!(ch, '\\' | '?' | '#' | ':'))
    {
        return Err(invalid("forbidden URI character"));
    }

    let mut identity_segments = Vec::new();
    for segment in spelling.split('/') {
        if segment.is_empty() {
            return Err(invalid("empty path segment"));
        }
        let identity_segment = canonical_part_segment_identity(segment)
            .ok_or_else(|| invalid("malformed or forbidden percent encoding"))?;
        if matches!(identity_segment.as_str(), "." | "..") {
            return Err(invalid("dot path segment"));
        }
        if identity_segment.ends_with('.') {
            return Err(invalid("path segment ends with a dot"));
        }
        identity_segments.push(identity_segment);
    }

    Ok(CanonicalPartName {
        spelling: spelling.to_string(),
        identity: identity_segments.join("/"),
    })
}

fn canonical_part_segment_identity(segment: &str) -> Option<String> {
    let bytes = segment.as_bytes();
    let mut identity = Vec::with_capacity(bytes.len());
    let mut index = 0;
    while index < bytes.len() {
        if bytes[index] != b'%' {
            let byte = bytes[index];
            identity.push(if byte.is_ascii_uppercase() {
                byte.to_ascii_lowercase()
            } else {
                byte
            });
            index += 1;
            continue;
        }

        let high = decode_hex(*bytes.get(index + 1)?)?;
        let low = decode_hex(*bytes.get(index + 2)?)?;
        let decoded = (high << 4) | low;
        if decoded == 0 || decoded.is_ascii_control() || matches!(decoded, b'/' | b'\\') {
            return None;
        }
        if decoded.is_ascii_alphanumeric() || matches!(decoded, b'-' | b'.' | b'_' | b'~') {
            identity.push(decoded.to_ascii_lowercase());
        } else {
            identity.push(b'%');
            identity.push(encode_hex(high));
            identity.push(encode_hex(low));
        }
        index += 3;
    }
    String::from_utf8(identity).ok()
}

fn decode_hex(byte: u8) -> Option<u8> {
    match byte {
        b'0'..=b'9' => Some(byte - b'0'),
        b'a'..=b'f' => Some(byte - b'a' + 10),
        b'A'..=b'F' => Some(byte - b'A' + 10),
        _ => None,
    }
}

fn encode_hex(nibble: u8) -> u8 {
    match nibble {
        0..=9 => b'0' + nibble,
        10..=15 => b'A' + nibble - 10,
        _ => unreachable!("hex nibble"),
    }
}

fn parse_content_types(xml: &[u8]) -> OmResult<ContentTypesManifest> {
    const CONTENT_TYPES_NAMESPACE: &[u8] =
        b"http://schemas.openxmlformats.org/package/2006/content-types";

    let mut manifest = ContentTypesManifest::default();
    let mut reader = NsReader::from_reader(Cursor::new(xml));
    reader.config_mut().trim_text(true);
    let mut buffer = Vec::new();
    let mut root_seen = false;
    let mut depth = 0_usize;
    let mut open_declaration = None::<&'static str>;

    loop {
        match reader.read_resolved_event_into(&mut buffer) {
            Ok((namespace, event @ (Event::Start(_) | Event::Empty(_)))) => {
                let (element, remains_open) = match event {
                    Event::Start(element) => (element, true),
                    Event::Empty(element) => (element, false),
                    _ => unreachable!("matched content types element event"),
                };
                let local_name = element.local_name();
                let in_content_types_namespace = matches!(
                    namespace,
                    ResolveResult::Bound(namespace)
                        if namespace.as_ref() == CONTENT_TYPES_NAMESPACE
                );
                let mut direct_declaration = None;

                if depth == 0 {
                    if root_seen {
                        return Err(OmError::parse(
                            "invalid OPC content types root: document has more than one root",
                        ));
                    }
                    if !in_content_types_namespace || local_name.as_ref() != b"Types" {
                        return Err(OmError::parse(
                            "invalid OPC content types root: expected Types in the package content-types namespace",
                        ));
                    }
                    root_seen = true;
                } else if let Some(declaration) = open_declaration {
                    return Err(OmError::parse(format!(
                        "OPC content type {declaration} declaration must not contain child elements"
                    )));
                } else if depth == 1 && in_content_types_namespace {
                    match local_name.as_ref() {
                        b"Default" => {
                            direct_declaration = Some("Default");
                            let mut extension = None;
                            let mut content_type = None;
                            for attr in element.attributes() {
                                let attr = attr.map_err(xml_error)?;
                                let value = attr
                                    .decode_and_unescape_value(reader.decoder())
                                    .map_err(xml_error)?
                                    .into_owned();
                                let (attribute_namespace, attribute_local_name) =
                                    reader.resolver().resolve_attribute(attr.key);
                                if !matches!(attribute_namespace, ResolveResult::Unbound) {
                                    continue;
                                }
                                match attribute_local_name.as_ref() {
                                    b"Extension" => extension = Some(value),
                                    b"ContentType" => content_type = Some(value),
                                    _ => {}
                                }
                            }
                            let (Some(extension), Some(content_type)) = (extension, content_type)
                            else {
                                return Err(OmError::parse(
                                    "OPC content type Default requires Extension and ContentType attributes",
                                ));
                            };
                            if extension.is_empty() {
                                return Err(OmError::parse(
                                    "OPC content type Default requires a non-empty Extension attribute",
                                ));
                            }
                            if content_type.trim().is_empty() {
                                return Err(OmError::parse(
                                    "OPC content type Default requires a non-empty ContentType attribute",
                                ));
                            }
                            let normalized_extension = extension.to_ascii_lowercase();
                            if manifest
                                .defaults
                                .insert(normalized_extension, content_type)
                                .is_some()
                            {
                                return Err(OmError::parse(format!(
                                    "duplicate OPC content type default extension: {extension}"
                                )));
                            }
                        }
                        b"Override" => {
                            direct_declaration = Some("Override");
                            let mut part_name = None;
                            let mut content_type = None;
                            for attr in element.attributes() {
                                let attr = attr.map_err(xml_error)?;
                                let value = attr
                                    .decode_and_unescape_value(reader.decoder())
                                    .map_err(xml_error)?
                                    .into_owned();
                                let (attribute_namespace, attribute_local_name) =
                                    reader.resolver().resolve_attribute(attr.key);
                                if !matches!(attribute_namespace, ResolveResult::Unbound) {
                                    continue;
                                }
                                match attribute_local_name.as_ref() {
                                    b"PartName" => part_name = Some(value),
                                    b"ContentType" => content_type = Some(value),
                                    _ => {}
                                }
                            }
                            let (Some(part_name), Some(content_type)) = (part_name, content_type)
                            else {
                                return Err(OmError::parse(
                                    "OPC content type Override requires PartName and ContentType attributes",
                                ));
                            };
                            if content_type.trim().is_empty() {
                                return Err(OmError::parse(
                                    "OPC content type Override requires a non-empty ContentType attribute",
                                ));
                            }
                            if !part_name.starts_with('/') {
                                return Err(OmError::parse(format!(
                                    "OPC content type Override requires an absolute PartName: {part_name}"
                                )));
                            }
                            let canonical_name =
                                canonical_part_name(&part_name, OmErrorCode::Parse)?;
                            if manifest
                                .overrides
                                .insert(canonical_name.identity, content_type)
                                .is_some()
                            {
                                return Err(OmError::parse(format!(
                                    "duplicate OPC content type override: {part_name}"
                                )));
                            }
                        }
                        _ => {}
                    }
                }

                if remains_open {
                    depth += 1;
                    if direct_declaration.is_some() {
                        open_declaration = direct_declaration;
                    }
                }
            }
            Ok((_, Event::End(_))) => {
                if depth == 0 {
                    return Err(OmError::parse(
                        "invalid OPC content types structure: unmatched closing element",
                    ));
                }
                if depth == 2 && open_declaration.is_some() {
                    open_declaration = None;
                }
                depth -= 1;
            }
            Ok((_, Event::Text(text))) => {
                let text = text.xml_content().map_err(xml_error)?;
                if !text.trim().is_empty() && (depth <= 1 || open_declaration.is_some()) {
                    return Err(OmError::parse(
                        "invalid text in OPC content types manifest structure",
                    ));
                }
            }
            Ok((_, Event::CData(_))) if depth <= 1 || open_declaration.is_some() => {
                return Err(OmError::parse(
                    "invalid CDATA in OPC content types manifest structure",
                ));
            }
            Ok((_, Event::Eof)) => {
                if !root_seen {
                    return Err(OmError::parse(
                        "invalid OPC content types root: Types element is missing",
                    ));
                }
                break;
            }
            Ok(_) => {}
            Err(error) => return Err(xml_error(error)),
        }
        buffer.clear();
    }

    Ok(manifest)
}

fn io_error(error: std::io::Error) -> OmError {
    OmError::new(OmErrorCode::Io, error.to_string())
}

fn zip_error(error: zip::result::ZipError) -> OmError {
    OmError::new(OmErrorCode::Io, error.to_string())
}

fn xml_error(error: impl std::fmt::Display) -> OmError {
    OmError::new(OmErrorCode::Parse, error.to_string())
}

#[cfg(test)]
mod tests {
    use super::{CompressionMethod, LoadLimits, OpcPackage, OpcPart};
    use office_common::OmErrorCode;
    use std::io::{Cursor, Read, Write};
    use zip::write::SimpleFileOptions;
    use zip::{DateTime, ZipArchive, ZipWriter};

    fn test_package(parts: Vec<OpcPart>) -> OpcPackage {
        OpcPackage::try_new(parts).expect("test OPC package should have valid part identities")
    }

    #[test]
    fn serialization_uses_canonical_zip_entry_timestamps() {
        let package = test_package(vec![
            OpcPart {
                name: "one.xml".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: b"<one/>".to_vec().into(),
            },
            OpcPart {
                name: "nested/two.bin".to_string(),
                content_type: None,
                compression: CompressionMethod::Deflated,
                bytes: vec![1, 2, 3].into(),
            },
        ]);

        let bytes = package.to_bytes().expect("package bytes");
        let mut archive =
            ZipArchive::new(Cursor::new(bytes.as_slice())).expect("serialized package");
        for index in 0..archive.len() {
            let file = archive.by_index(index).expect("serialized package entry");
            assert_eq!(
                file.last_modified(),
                Some(DateTime::DEFAULT),
                "{}",
                file.name()
            );
        }
        drop(archive);
        assert_eq!(bytes, package.to_bytes().expect("repeated package bytes"));
    }

    #[test]
    fn resolves_content_types_from_manifest() {
        let package = test_package(vec![
            OpcPart {
                name: "[Content_Types].xml".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
</Types>"#
                    .to_vec().into(),
            },
            OpcPart {
                name: "_rels/.rels".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: b"<Relationships/>".to_vec().into(),
            },
            OpcPart {
                name: "xl/workbook.xml".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: b"<workbook/>".to_vec().into(),
            },
        ]);

        let bytes = package.to_bytes().expect("package bytes");
        let reparsed = OpcPackage::from_bytes(&bytes).expect("package parse");

        assert_eq!(
            reparsed
                .part("_rels/.rels")
                .and_then(|part| part.content_type.clone()),
            Some("application/vnd.openxmlformats-package.relationships+xml".to_string())
        );
        assert_eq!(
            reparsed
                .part("xl/workbook.xml")
                .and_then(|part| part.content_type.clone()),
            Some(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
                    .to_string()
            )
        );
    }

    #[test]
    fn content_types_manifest_accepts_bound_prefixes() {
        let bytes = package_bytes_with_content_types(
            br#"<ct:Types xmlns:ct="http://schemas.openxmlformats.org/package/2006/content-types">
  <ct:Default Extension="xml" ContentType="application/xml"/>
  <ct:Override PartName="/xl/workbook.xml" ContentType="application/workbook"/>
</ct:Types>"#,
        );

        let package = OpcPackage::from_bytes(&bytes).expect("prefixed content types manifest");

        assert_eq!(
            package
                .part("xl/workbook.xml")
                .and_then(|part| part.content_type.as_deref()),
            Some("application/workbook")
        );
    }

    #[test]
    fn content_types_manifest_rejects_wrong_root_or_namespace() {
        let cases: [(&str, &[u8]); 3] = [
            (
                "missing namespace",
                br#"<Types><Default Extension="xml" ContentType="application/xml"/></Types>"#,
            ),
            (
                "wrong namespace",
                br#"<Types xmlns="urn:ootd:wrong"><Default Extension="xml" ContentType="application/xml"/></Types>"#,
            ),
            (
                "wrong root",
                br#"<Manifest xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Manifest>"#,
            ),
        ];

        for (name, manifest) in cases {
            let bytes = package_bytes_with_content_types(manifest);
            let error = OpcPackage::from_bytes(&bytes)
                .expect_err("invalid content types root should fail closed");
            assert_eq!(error.code, OmErrorCode::Parse, "case: {name}");
            assert!(
                error.message.contains("content types root"),
                "case: {name}; error: {error:?}"
            );
        }
    }

    #[test]
    fn content_types_manifest_rejects_ambiguous_typed_declarations() {
        let cases: [(&str, &[u8], &str); 8] = [
            (
                "duplicate default",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/first"/><Default Extension="XML" ContentType="application/second"/></Types>"#,
                "duplicate OPC content type default",
            ),
            (
                "missing default extension",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default ContentType="application/xml"/></Types>"#,
                "Default requires Extension and ContentType",
            ),
            (
                "missing override content type",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/workbook.xml"/></Types>"#,
                "Override requires PartName and ContentType",
            ),
            (
                "non-absolute override part name",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="xl/workbook.xml" ContentType="application/workbook"/></Types>"#,
                "absolute PartName",
            ),
            (
                "canonical duplicate override",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/XL/WORKBOOK.XML" ContentType="application/first"/><Override PartName="/xl/workbook.xml" ContentType="application/second"/></Types>"#,
                "duplicate OPC content type override",
            ),
            (
                "empty default content type",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType=""/></Types>"#,
                "Default requires a non-empty ContentType",
            ),
            (
                "blank override content type",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/workbook.xml" ContentType=" "/></Types>"#,
                "Override requires a non-empty ContentType",
            ),
            (
                "nonempty default declaration",
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"><child/></Default></Types>"#,
                "Default declaration must not contain child elements",
            ),
        ];

        for (name, manifest, expected_message) in cases {
            let bytes = package_bytes_with_content_types(manifest);
            let error = OpcPackage::from_bytes(&bytes)
                .expect_err("ambiguous content type declaration should fail closed");
            assert_eq!(error.code, OmErrorCode::Parse, "case: {name}");
            assert!(
                error.message.contains(expected_message),
                "case: {name}; error: {error:?}"
            );
        }
    }

    #[test]
    fn content_types_manifest_ignores_typed_names_nested_in_opaque_extensions() {
        let bytes = package_bytes_with_content_types(
            br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types" data-root="preserve">
  <Default Extension="xml" ContentType="application/xml"/>
  <extension preserve="true">
    <Default Extension="xml" ContentType="application/poison"/>
  </extension>
</Types>"#,
        );

        let package = OpcPackage::from_bytes(&bytes).expect("opaque content types extension");

        assert_eq!(
            package
                .part("xl/workbook.xml")
                .and_then(|part| part.content_type.as_deref()),
            Some("application/xml")
        );
    }

    #[test]
    fn replaces_part_bytes_without_touching_other_parts() {
        let mut package = test_package(vec![
            OpcPart {
                name: "[Content_Types].xml".to_string(),
                content_type: Some(
                    "application/vnd.openxmlformats-package.content-types+xml".to_string(),
                ),
                compression: CompressionMethod::Stored,
                bytes: b"<Types/>".to_vec().into(),
            },
            OpcPart {
                name: "xl/workbook.xml".to_string(),
                content_type: Some(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
                        .to_string(),
                ),
                compression: CompressionMethod::Stored,
                bytes: b"<old/>".to_vec().into(),
            },
            OpcPart {
                name: "customXml/item1.xml".to_string(),
                content_type: Some("application/xml".to_string()),
                compression: CompressionMethod::Stored,
                bytes: b"<custom/>".to_vec().into(),
            },
        ]);

        package
            .replace_part_bytes("xl/workbook.xml", b"<new/>".to_vec())
            .expect("replace workbook part");

        assert_eq!(
            package
                .part("xl/workbook.xml")
                .expect("workbook part")
                .bytes
                .as_slice(),
            b"<new/>"
        );
        assert_eq!(
            package
                .part("customXml/item1.xml")
                .expect("custom part")
                .bytes
                .as_slice(),
            b"<custom/>"
        );
    }

    #[test]
    fn replaces_part_bytes_with_leading_slash_lookup() {
        let mut package = test_package(vec![OpcPart {
            name: "xl/worksheets/sheet1.xml".to_string(),
            content_type: Some(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
                    .to_string(),
            ),
            compression: CompressionMethod::Stored,
            bytes: b"<old/>".to_vec().into(),
        }]);

        package
            .replace_part_bytes("/xl/worksheets/sheet1.xml", b"<new/>".to_vec())
            .expect("replace part");

        assert_eq!(
            package
                .part("xl/worksheets/sheet1.xml")
                .expect("sheet part")
                .bytes
                .as_slice(),
            b"<new/>"
        );
    }

    #[test]
    fn adds_new_part_with_normalized_name() {
        let mut package = test_package(vec![OpcPart {
            name: "xl/workbook.xml".to_string(),
            content_type: Some(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
                    .to_string(),
            ),
            compression: CompressionMethod::Stored,
            bytes: b"<workbook/>".to_vec().into(),
        }]);

        package
            .add_part(OpcPart {
                name: "/xl/worksheets/sheet2.xml".to_string(),
                content_type: Some(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
                        .to_string(),
                ),
                compression: CompressionMethod::Stored,
                bytes: b"<worksheet/>".to_vec().into(),
            })
            .expect("add worksheet part");

        assert!(package.contains("xl/worksheets/sheet2.xml"));
        assert_eq!(
            package
                .part("xl/worksheets/sheet2.xml")
                .expect("worksheet part")
                .bytes
                .as_slice(),
            b"<worksheet/>"
        );
    }

    #[test]
    fn add_part_rejects_duplicate_part_names() {
        let mut package = test_package(vec![OpcPart {
            name: "xl/workbook.xml".to_string(),
            content_type: Some(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
                    .to_string(),
            ),
            compression: CompressionMethod::Stored,
            bytes: b"<workbook/>".to_vec().into(),
        }]);

        let error = package
            .add_part(OpcPart {
                name: "/xl/workbook.xml".to_string(),
                content_type: Some(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
                        .to_string(),
                ),
                compression: CompressionMethod::Stored,
                bytes: b"<other/>".to_vec().into(),
            })
            .expect_err("duplicate part should be rejected");

        assert_eq!(error.code, OmErrorCode::InvalidArgument);
        assert!(error.message.contains("xl/workbook.xml"));
    }

    #[test]
    fn removes_part_bytes_with_normalized_lookup() {
        let mut package = test_package(vec![
            OpcPart {
                name: "xl/workbook.xml".to_string(),
                content_type: Some(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
                        .to_string(),
                ),
                compression: CompressionMethod::Stored,
                bytes: b"<workbook/>".to_vec().into(),
            },
            OpcPart {
                name: "xl/calcChain.xml".to_string(),
                content_type: Some(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"
                        .to_string(),
                ),
                compression: CompressionMethod::Stored,
                bytes: b"<calcChain/>".to_vec().into(),
            },
        ]);

        assert!(package.remove_part("/xl/calcChain.xml"));
        assert!(!package.contains("xl/calcChain.xml"));
        assert!(!package.remove_part("xl/calcChain.xml"));
        assert!(package.contains("xl/workbook.xml"));
    }

    #[test]
    fn ignores_directory_entries_when_loading_zip() {
        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        writer
            .add_directory("xl/", SimpleFileOptions::default())
            .expect("directory");
        writer
            .start_file(
                "[Content_Types].xml",
                SimpleFileOptions::default().compression_method(CompressionMethod::Stored),
            )
            .expect("content types");
        writer
            .write_all(
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>"#,
            )
            .expect("write content types");
        writer
            .start_file(
                "xl/workbook.xml",
                SimpleFileOptions::default().compression_method(CompressionMethod::Stored),
            )
            .expect("workbook");
        writer.write_all(br#"<workbook/>"#).expect("write workbook");
        let bytes = writer.finish().expect("finish zip").into_inner();

        let package = OpcPackage::from_bytes(&bytes).expect("package parse");

        assert_eq!(package.parts().len(), 2);
        assert!(package.contains("[Content_Types].xml"));
        assert!(package.contains("xl/workbook.xml"));
    }

    #[test]
    fn removes_part_with_leading_slash_lookup() {
        let mut package = test_package(vec![
            OpcPart {
                name: "xl/workbook.xml".to_string(),
                content_type: Some(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
                        .to_string(),
                ),
                compression: CompressionMethod::Stored,
                bytes: b"<workbook/>".to_vec().into(),
            },
            OpcPart {
                name: "xl/calcChain.xml".to_string(),
                content_type: Some(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"
                        .to_string(),
                ),
                compression: CompressionMethod::Stored,
                bytes: b"<calcChain/>".to_vec().into(),
            },
        ]);

        assert!(package.remove_part("/xl/calcChain.xml"));
        assert!(!package.contains("xl/calcChain.xml"));
        assert!(package.contains("xl/workbook.xml"));
        assert!(!package.remove_part("xl/missing.xml"));
    }

    #[test]
    fn override_content_type_takes_precedence_over_default_extension_mapping() {
        let package = test_package(vec![
            OpcPart {
                name: "[Content_Types].xml".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
</Types>"#
                    .to_vec().into(),
            },
            OpcPart {
                name: "xl/workbook.xml".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: b"<workbook/>".to_vec().into(),
            },
        ]);

        let reparsed = OpcPackage::from_bytes(&package.to_bytes().expect("package bytes"))
            .expect("package parse");

        assert_eq!(
            reparsed
                .part("xl/workbook.xml")
                .and_then(|part| part.content_type.clone()),
            Some(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
                    .to_string()
            )
        );
    }

    #[test]
    fn resolves_default_content_type_case_insensitively_for_extensions() {
        let package = test_package(vec![
            OpcPart {
                name: "[Content_Types].xml".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="XML" ContentType="application/xml"/>
</Types>"#
                    .to_vec()
                    .into(),
            },
            OpcPart {
                name: "customXml/item1.XML".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: b"<custom/>".to_vec().into(),
            },
        ]);

        let reparsed = OpcPackage::from_bytes(&package.to_bytes().expect("package bytes"))
            .expect("package parse");

        assert_eq!(
            reparsed
                .part("customXml/item1.XML")
                .and_then(|part| part.content_type.clone()),
            Some("application/xml".to_string())
        );
    }

    #[test]
    fn resolves_default_content_type_from_canonical_percent_aliased_extension() {
        for part_name in ["custom/item.%78ml", "custom/item%2Exml"] {
            let package = test_package(vec![
                OpcPart {
                    name: "[Content_Types].xml".to_string(),
                    content_type: None,
                    compression: CompressionMethod::Stored,
                    bytes: br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>"#.to_vec().into(),
                },
                OpcPart {
                    name: part_name.to_string(),
                    content_type: None,
                    compression: CompressionMethod::Stored,
                    bytes: b"<custom/>".to_vec().into(),
                },
            ]);

            let reparsed = OpcPackage::from_bytes(&package.to_bytes().expect("package bytes"))
                .expect("package parse");

            assert_eq!(
                reparsed
                    .part(part_name)
                    .and_then(|part| part.content_type.as_deref()),
                Some("application/xml"),
                "part: {part_name}"
            );
        }
    }

    #[test]
    fn default_content_type_does_not_treat_dotted_parent_as_part_extension() {
        let package = test_package(vec![
            OpcPart {
                name: "[Content_Types].xml".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="v1/item" ContentType="application/vnd.ootd.false-positive"/></Types>"#.to_vec().into(),
            },
            OpcPart {
                name: "custom.v1/item".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: b"opaque".to_vec().into(),
            },
        ]);

        let reparsed = OpcPackage::from_bytes(&package.to_bytes().expect("package bytes"))
            .expect("package parse");

        assert_eq!(
            reparsed
                .part("custom.v1/item")
                .and_then(|part| part.content_type.as_deref()),
            None
        );
    }

    #[test]
    fn content_type_save_validation_rejects_manifest_self_override() {
        let package = test_package(vec![OpcPart {
            name: "[Content_Types].xml".to_string(),
            content_type: None,
            compression: CompressionMethod::Stored,
            bytes: br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/[Content_Types].xml" ContentType="application/vnd.ootd.invalid-manifest"/></Types>"#.to_vec().into(),
        }]);

        let error = package
            .validate_content_types_for_save()
            .expect_err("the content-types manifest is not an OPC part target");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("[content_types].xml"));
        assert!(error.message.contains("Override"));
    }

    #[test]
    fn content_type_save_validation_distinguishes_cache_drift_from_final_coverage() {
        let manifest = OpcPart {
            name: "[Content_Types].xml".to_string(),
            content_type: None,
            compression: CompressionMethod::Stored,
            bytes: br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>"#.to_vec().into(),
        };
        let coherent = test_package(vec![
            manifest.clone(),
            OpcPart {
                name: "custom/item.xml".to_string(),
                content_type: Some("application/xml".to_string()),
                compression: CompressionMethod::Stored,
                bytes: b"<custom/>".to_vec().into(),
            },
        ]);
        coherent
            .validate_content_type_cache()
            .expect("coherent cache");
        coherent
            .validate_content_types_for_save()
            .expect("complete content type graph");

        let missing_cache = test_package(vec![
            manifest.clone(),
            OpcPart {
                name: "custom/item.xml".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: b"<custom/>".to_vec().into(),
            },
        ]);
        let error = missing_cache
            .validate_content_type_cache()
            .expect_err("resolved content type requires an exact cache");
        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("cached content type"));

        let uncovered = test_package(vec![
            manifest,
            OpcPart {
                name: "custom/item.ootd".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: b"opaque".to_vec().into(),
            },
        ]);
        uncovered
            .validate_content_type_cache()
            .expect("unresolved part has no fabricated cache");
        let error = uncovered
            .validate_content_types_for_save()
            .expect_err("final validation requires content type coverage");
        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("custom/item.ootd"));
    }

    #[test]
    fn preserves_part_order_and_compression_across_round_trip() {
        let package = test_package(vec![
            OpcPart {
                name: "docProps/core.xml".to_string(),
                content_type: Some(
                    "application/vnd.openxmlformats-package.core-properties+xml".to_string(),
                ),
                compression: CompressionMethod::Deflated,
                bytes: b"<core/>".to_vec().into(),
            },
            OpcPart {
                name: "xl/workbook.xml".to_string(),
                content_type: Some(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
                        .to_string(),
                ),
                compression: CompressionMethod::Stored,
                bytes: b"<workbook/>".to_vec().into(),
            },
        ]);

        let reparsed = OpcPackage::from_bytes(&package.to_bytes().expect("package bytes"))
            .expect("package parse");

        assert_eq!(
            reparsed
                .parts()
                .iter()
                .map(|part| part.name.as_str())
                .collect::<Vec<_>>(),
            vec!["docProps/core.xml", "xl/workbook.xml"]
        );
        assert_eq!(reparsed.parts()[0].compression, CompressionMethod::Deflated);
        assert_eq!(reparsed.parts()[1].compression, CompressionMethod::Stored);
    }

    #[test]
    fn replace_part_bytes_returns_not_found_for_missing_part() {
        let mut package = test_package(vec![OpcPart {
            name: "xl/workbook.xml".to_string(),
            content_type: Some(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
                    .to_string(),
            ),
            compression: CompressionMethod::Stored,
            bytes: b"<workbook/>".to_vec().into(),
        }]);

        let error = package
            .replace_part_bytes("xl/missing.xml", b"<missing/>".to_vec())
            .expect_err("missing part should fail");

        assert_eq!(error.code, OmErrorCode::NotFound);
        assert!(error.message.contains("xl/missing.xml"));
    }

    #[test]
    fn malformed_content_types_manifest_returns_parse_error() {
        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        writer
            .start_file(
                "[Content_Types].xml",
                SimpleFileOptions::default().compression_method(CompressionMethod::Stored),
            )
            .expect("content types");
        writer
            .write_all(br#"<Types><Default Extension="xml""#)
            .expect("write malformed content types");
        writer
            .start_file(
                "xl/workbook.xml",
                SimpleFileOptions::default().compression_method(CompressionMethod::Stored),
            )
            .expect("workbook");
        writer.write_all(br#"<workbook/>"#).expect("write workbook");
        let bytes = writer.finish().expect("finish zip").into_inner();

        let error = OpcPackage::from_bytes(&bytes).expect_err("malformed manifest should fail");

        assert_eq!(error.code, OmErrorCode::Parse);
    }

    #[test]
    fn bounded_load_rejects_archive_bytes_over_limit() {
        let bytes = zip_bytes(&[("xl/workbook.xml", CompressionMethod::Stored, b"<workbook/>")]);
        let limits = LoadLimits {
            max_archive_bytes: bytes.len() as u64 - 1,
            ..LoadLimits::default()
        };

        let error = OpcPackage::from_bytes_with_limits(&bytes, limits)
            .expect_err("oversized archive should fail");

        assert_eq!(error.code, OmErrorCode::ResourceLimit);
        assert!(error.message.contains("archive bytes"));
    }

    #[test]
    fn bounded_load_rejects_entry_count_over_limit() {
        let bytes = zip_bytes(&[
            ("xl/workbook.xml", CompressionMethod::Stored, b"<workbook/>"),
            (
                "xl/worksheets/sheet1.xml",
                CompressionMethod::Stored,
                b"<worksheet/>",
            ),
        ]);
        let limits = LoadLimits {
            max_entries: 1,
            ..LoadLimits::default()
        };

        let error = OpcPackage::from_bytes_with_limits(&bytes, limits)
            .expect_err("entry flood should fail");

        assert_eq!(error.code, OmErrorCode::ResourceLimit);
        assert!(error.message.contains("entry count"));
    }

    #[test]
    fn bounded_load_rejects_part_name_over_limit() {
        let bytes = zip_bytes(&[("xl/workbook.xml", CompressionMethod::Stored, b"<workbook/>")]);
        let limits = LoadLimits {
            max_part_name_bytes: 8,
            ..LoadLimits::default()
        };

        let error = OpcPackage::from_bytes_with_limits(&bytes, limits)
            .expect_err("long part name should fail");

        assert_eq!(error.code, OmErrorCode::ResourceLimit);
        assert!(error.message.contains("part name bytes"));
    }

    #[test]
    fn bounded_load_rejects_single_and_total_uncompressed_bytes_over_limit() {
        let bytes = zip_bytes(&[
            ("one.bin", CompressionMethod::Stored, b"12345"),
            ("two.bin", CompressionMethod::Stored, b"67890"),
        ]);
        let entry_error = OpcPackage::from_bytes_with_limits(
            &bytes,
            LoadLimits {
                max_entry_uncompressed_bytes: 4,
                ..LoadLimits::default()
            },
        )
        .expect_err("oversized entry should fail");
        let total_error = OpcPackage::from_bytes_with_limits(
            &bytes,
            LoadLimits {
                max_total_uncompressed_bytes: 9,
                ..LoadLimits::default()
            },
        )
        .expect_err("oversized total should fail");

        assert_eq!(entry_error.code, OmErrorCode::ResourceLimit);
        assert!(entry_error.message.contains("entry uncompressed bytes"));
        assert_eq!(total_error.code, OmErrorCode::ResourceLimit);
        assert!(total_error.message.contains("total uncompressed bytes"));
    }

    #[test]
    fn bounded_load_rejects_compression_ratio_over_limit() {
        let repeated = vec![0_u8; 16 * 1024];
        let bytes = zip_bytes(&[(
            "xl/worksheets/sheet1.xml",
            CompressionMethod::Deflated,
            repeated.as_slice(),
        )]);
        let limits = LoadLimits {
            max_compression_ratio: 2,
            ..LoadLimits::default()
        };

        let error = OpcPackage::from_bytes_with_limits(&bytes, limits)
            .expect_err("compression bomb should fail");

        assert_eq!(error.code, OmErrorCode::ResourceLimit);
        assert!(error.message.contains("compression ratio"));
    }

    #[test]
    fn bounded_load_accepts_values_exactly_at_each_limit() {
        let bytes = zip_bytes(&[("one.bin", CompressionMethod::Stored, b"12345")]);
        let limits = LoadLimits {
            max_archive_bytes: bytes.len() as u64,
            max_entries: 1,
            max_part_name_bytes: "one.bin".len(),
            max_entry_uncompressed_bytes: 5,
            max_total_uncompressed_bytes: 5,
            max_compression_ratio: 1,
            ..LoadLimits::default()
        };

        let package = OpcPackage::from_bytes_with_limits(&bytes, limits)
            .expect("exact limits should be accepted");

        assert_eq!(package.parts().len(), 1);
        assert_eq!(package.parts()[0].bytes, b"12345");
    }

    #[test]
    fn bounded_load_rejects_xml_depth_over_limit() {
        let bytes = zip_bytes(&[(
            "xl/workbook.xml",
            CompressionMethod::Stored,
            b"<root><first><second/></first></root>",
        )]);
        let limits = LoadLimits {
            max_xml_depth: 2,
            ..LoadLimits::default()
        };

        let error =
            OpcPackage::from_bytes_with_limits(&bytes, limits).expect_err("deep XML should fail");

        assert_eq!(error.code, OmErrorCode::ResourceLimit);
        assert!(error.message.contains("XML depth"));
    }

    #[test]
    fn bounded_load_rejects_xml_event_count_over_limit() {
        let bytes = zip_bytes(&[(
            "xl/workbook.xml",
            CompressionMethod::Stored,
            b"<root><first/><second/></root>",
        )]);
        let limits = LoadLimits {
            max_xml_events: 3,
            ..LoadLimits::default()
        };

        let error = OpcPackage::from_bytes_with_limits(&bytes, limits)
            .expect_err("XML event flood should fail");

        assert_eq!(error.code, OmErrorCode::ResourceLimit);
        assert!(error.message.contains("XML events"));
    }

    #[test]
    fn bounded_load_rejects_cumulative_xml_text_and_cdata_over_limit() {
        let bytes = zip_bytes(&[(
            "xl/workbook.xml",
            CompressionMethod::Stored,
            b"<root>abc<![CDATA[def]]></root>",
        )]);
        let limits = LoadLimits {
            max_xml_text_bytes: 5,
            ..LoadLimits::default()
        };

        let error = OpcPackage::from_bytes_with_limits(&bytes, limits)
            .expect_err("large XML text should fail");

        assert_eq!(error.code, OmErrorCode::ResourceLimit);
        assert!(error.message.contains("XML text bytes"));
    }

    #[test]
    fn bounded_load_rejects_xml_attribute_budgets_over_limit() {
        let bytes = zip_bytes(&[(
            "xl/workbook.xml",
            CompressionMethod::Stored,
            br#"<root first="123" second="456"/>"#,
        )]);
        let byte_error = OpcPackage::from_bytes_with_limits(
            &bytes,
            LoadLimits {
                max_xml_attribute_bytes: 16,
                ..LoadLimits::default()
            },
        )
        .expect_err("large XML attributes should fail");
        let count_error = OpcPackage::from_bytes_with_limits(
            &bytes,
            LoadLimits {
                max_xml_attributes_per_element: 1,
                ..LoadLimits::default()
            },
        )
        .expect_err("many XML attributes should fail");

        assert_eq!(byte_error.code, OmErrorCode::ResourceLimit);
        assert!(byte_error.message.contains("XML attribute bytes"));
        assert_eq!(count_error.code, OmErrorCode::ResourceLimit);
        assert!(count_error.message.contains("XML attributes per element"));
    }

    #[test]
    fn bounded_load_accepts_xml_values_exactly_at_each_limit() {
        let bytes = zip_bytes(&[(
            "xl/workbook.xml",
            CompressionMethod::Stored,
            br#"<root a="x">text</root>"#,
        )]);
        let limits = LoadLimits {
            max_xml_depth: 1,
            max_xml_events: 3,
            max_xml_text_bytes: 4,
            max_xml_attribute_bytes: 2,
            max_xml_attributes_per_element: 1,
            ..LoadLimits::default()
        };

        let package = OpcPackage::from_bytes_with_limits(&bytes, limits)
            .expect("exact XML limits should be accepted");

        assert_eq!(package.parts().len(), 1);
    }

    #[test]
    fn load_rejects_malformed_xml_bearing_part_extensions() {
        for name in [
            "xl/workbook.xml",
            "xl/_rels/workbook.xml.rels",
            "customXml/_rels/item1.xml.rels",
        ] {
            let bytes = zip_bytes(&[(name, CompressionMethod::Stored, b"<root>")]);
            let error =
                OpcPackage::from_bytes(&bytes).expect_err("unclosed XML element should fail");

            assert_eq!(error.code, OmErrorCode::Parse, "name: {name}");
            assert!(error.message.contains(name), "name: {name}");
        }
    }

    #[test]
    fn load_keeps_malformed_auxiliary_xml_parts_opaque() {
        for name in [
            "xl/drawings/vmlDrawing1.vml",
            "customXml/item1.xml",
            "docProps/app.xml",
        ] {
            let bytes = zip_bytes(&[(name, CompressionMethod::Stored, b"<div>a<br>b</div>")]);
            let package = OpcPackage::from_bytes(&bytes).expect("auxiliary part should load");

            assert_eq!(
                package.part(name).expect("auxiliary part").bytes,
                b"<div>a<br>b</div>",
                "name: {name}"
            );
        }
    }

    #[test]
    fn xml_parts_lose_their_byte_order_mark_in_memory_and_keep_it_on_save() {
        let bytes = zip_bytes(&[
            (
                "xl/workbook.xml",
                CompressionMethod::Stored,
                b"\xef\xbb\xbf<root/>",
            ),
            ("xl/other.xml", CompressionMethod::Stored, b"<root/>"),
            ("xl/data.bin", CompressionMethod::Stored, b"\xef\xbb\xbfraw"),
        ]);
        let mut package = OpcPackage::from_bytes(&bytes).expect("package");
        assert_eq!(package.part("xl/workbook.xml").unwrap().bytes, b"<root/>");
        assert_eq!(
            package.part("xl/data.bin").unwrap().bytes,
            b"\xef\xbb\xbfraw"
        );

        package
            .replace_part_bytes("xl/workbook.xml", b"<root><a/></root>".to_vec())
            .expect("replace");
        let saved = package.to_bytes().expect("save");
        let mut archive = ZipArchive::new(Cursor::new(saved)).expect("archive");
        for (name, expected) in [
            ("xl/workbook.xml", &b"\xef\xbb\xbf<root><a/></root>"[..]),
            ("xl/other.xml", b"<root/>"),
            ("xl/data.bin", b"\xef\xbb\xbfraw"),
        ] {
            let mut contents = Vec::new();
            archive
                .by_name(name)
                .expect("entry")
                .read_to_end(&mut contents)
                .expect("read");
            assert_eq!(contents, expected, "name: {name}");
        }
    }

    #[test]
    fn zip_entries_with_windows_separators_name_the_same_parts() {
        let bytes = zip_bytes(&[(
            "xl\\worksheets\\sheet1.xml",
            CompressionMethod::Stored,
            b"<root/>",
        )]);
        let package = OpcPackage::from_bytes(&bytes).expect("package");
        assert!(package.contains("xl/worksheets/sheet1.xml"));
    }

    #[test]
    fn save_keeps_content_type_defects_of_the_source_and_refuses_new_ones() {
        let manifest = br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/missing.xml" ContentType="application/xml"/></Types>"#;
        let bytes = zip_bytes(&[
            ("[Content_Types].xml", CompressionMethod::Stored, manifest),
            ("xl/item.xml", CompressionMethod::Stored, b"<root/>"),
            ("xl/untyped.dat", CompressionMethod::Stored, b"raw"),
        ]);
        let mut package = OpcPackage::from_bytes(&bytes).expect("package");
        package
            .validate_content_types_for_save()
            .expect("source defects may stay");

        package
            .add_part(OpcPart {
                name: "xl/new.dat".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: b"raw".to_vec().into(),
            })
            .expect("insert part");
        let error = package
            .validate_content_types_for_save()
            .expect_err("a new untyped part is refused");
        assert!(error.message.contains("xl/new.dat"), "{}", error.message);
    }

    #[test]
    fn load_preflights_parts_with_xml_content_types() {
        let bytes = zip_bytes(&[
            (
                "[Content_Types].xml",
                CompressionMethod::Stored,
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/custom/item.bin" ContentType="application/vnd.example.data+xml"/></Types>"#,
            ),
            ("custom/item.bin", CompressionMethod::Stored, b"<root>"),
        ]);

        let error = OpcPackage::from_bytes(&bytes)
            .expect_err("XML content type should trigger well-formedness preflight");

        assert_eq!(error.code, OmErrorCode::Parse);
        assert!(error.message.contains("custom/item.bin"));
    }

    #[test]
    fn load_preserves_non_xml_opaque_parts_without_xml_preflight() {
        let bytes = zip_bytes(&[(
            "custom/item.bin",
            CompressionMethod::Stored,
            b"<not-closed>",
        )]);

        let package = OpcPackage::from_bytes(&bytes).expect("opaque binary part should load");

        assert_eq!(
            package.part("custom/item.bin").expect("opaque part").bytes,
            b"<not-closed>"
        );
    }

    #[test]
    fn bounded_load_rejects_duplicate_raw_zip_entry_names() {
        let mut bytes = zip_bytes(&[
            ("one.bin", CompressionMethod::Stored, b"one"),
            ("two.bin", CompressionMethod::Stored, b"two"),
        ]);
        for offset in 0..=bytes.len() - b"two.bin".len() {
            if bytes[offset..].starts_with(b"two.bin") {
                bytes[offset..offset + b"two.bin".len()].copy_from_slice(b"one.bin");
            }
        }

        let error = OpcPackage::from_bytes(&bytes).expect_err("duplicate names should fail");

        assert_eq!(error.code, OmErrorCode::Parse);
        assert!(error.message.contains("duplicate ZIP entry name"));
    }

    #[test]
    fn load_rejects_noncanonical_opc_part_names() {
        for name in [
            "xl/../evil.xml",
            "xl//evil.xml",
            "xl\\..\\evil.xml",
            "xl/workbook.xml.",
            "xl/%GG.xml",
            "xl/%2F.xml",
            "xl/item.xml#fragment",
            "xl/item.xml?query",
            "https:evil.xml",
        ] {
            let bytes = zip_bytes(&[(name, CompressionMethod::Stored, b"opaque")]);
            let error =
                OpcPackage::from_bytes(&bytes).expect_err("noncanonical OPC part name should fail");

            assert_eq!(error.code, OmErrorCode::Parse, "name: {name}");
            assert!(error.message.contains("OPC part name"), "name: {name}");
        }
    }

    #[test]
    fn load_rejects_case_or_percent_equivalent_part_identities() {
        for second_name in ["XL/WORKBOOK.XML", "xl/%77orkbook.xml"] {
            let bytes = zip_bytes(&[
                ("xl/workbook.xml", CompressionMethod::Stored, b"first"),
                (second_name, CompressionMethod::Stored, b"second"),
            ]);
            let error = OpcPackage::from_bytes(&bytes)
                .expect_err("equivalent OPC part identities should fail");

            assert_eq!(error.code, OmErrorCode::Parse, "name: {second_name}");
            assert!(error.message.contains("duplicate OPC part identity"));
        }
    }

    #[test]
    fn fallible_package_construction_rejects_invalid_and_duplicate_part_identities() {
        let invalid_name = OpcPackage::try_new(vec![OpcPart {
            name: "xl/../evil.xml".to_string(),
            content_type: None,
            compression: CompressionMethod::Stored,
            bytes: b"opaque".to_vec().into(),
        }])
        .expect_err("invalid in-memory part name should fail construction");
        assert_eq!(invalid_name.code, OmErrorCode::InvalidArgument);
        assert!(invalid_name.message.contains("OPC part name"));

        let duplicate_identity = OpcPackage::try_new(vec![
            OpcPart {
                name: "xl/workbook.xml".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: b"first".to_vec().into(),
            },
            OpcPart {
                name: "XL/%77ORKBOOK.XML".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: b"second".to_vec().into(),
            },
        ])
        .expect_err("equivalent in-memory part identities should fail construction");
        assert_eq!(duplicate_identity.code, OmErrorCode::InvalidArgument);
        assert!(
            duplicate_identity
                .message
                .contains("duplicate OPC part identity")
        );
    }

    #[test]
    fn fallible_package_construction_normalizes_root_relative_part_names() {
        let package = OpcPackage::try_new(vec![OpcPart {
            name: "/xl/workbook.xml".to_string(),
            content_type: Some("application/xml".to_string()),
            compression: CompressionMethod::Stored,
            bytes: b"<workbook/>".to_vec().into(),
        }])
        .expect("root-relative OPC part name");

        assert_eq!(package.parts()[0].name, "xl/workbook.xml");
        assert!(package.part("/XL/WORKBOOK.XML").is_some());
    }

    #[test]
    fn part_lookup_and_add_are_case_insensitive() {
        let mut package = test_package(vec![OpcPart {
            name: "xl/workbook.xml".to_string(),
            content_type: Some("application/xml".to_string()),
            compression: CompressionMethod::Stored,
            bytes: b"<workbook/>".to_vec().into(),
        }]);

        assert!(package.contains("/XL/WORKBOOK.XML"));
        assert!(package.part("xl/%77orkbook.xml").is_some());

        let error = package
            .add_part(OpcPart {
                name: "XL/WORKBOOK.XML".to_string(),
                content_type: Some("application/xml".to_string()),
                compression: CompressionMethod::Stored,
                bytes: b"<other/>".to_vec().into(),
            })
            .expect_err("case-equivalent duplicate should fail");
        assert_eq!(error.code, OmErrorCode::InvalidArgument);
    }

    #[test]
    fn canonical_part_identity_normalizes_case_and_percent_aliases() {
        assert_eq!(
            OpcPackage::canonical_part_identity("/customXml/%5Frels/item.xml.%72els")
                .expect("valid percent-aliased part name"),
            "customxml/_rels/item.xml.rels"
        );

        let error = OpcPackage::canonical_part_identity("xl/../evil.xml")
            .expect_err("invalid part names have no canonical identity");
        assert_eq!(error.code, OmErrorCode::InvalidArgument);
    }

    #[test]
    fn content_type_override_lookup_uses_canonical_part_identity() {
        let package = test_package(vec![
            OpcPart {
                name: "[Content_Types].xml".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/XL/WORKBOOK.XML" ContentType="application/workbook"/></Types>"#.to_vec().into(),
            },
            OpcPart {
                name: "xl/workbook.xml".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: b"<workbook/>".to_vec().into(),
            },
        ]);

        let reparsed = OpcPackage::from_bytes(&package.to_bytes().expect("package bytes"))
            .expect("package parse");

        assert_eq!(
            reparsed
                .part("xl/workbook.xml")
                .and_then(|part| part.content_type.as_deref()),
            Some("application/workbook")
        );
    }

    #[test]
    fn serialization_revalidates_internally_corrupted_packages() {
        let package = OpcPackage {
            parts: vec![OpcPart {
                name: "xl/../evil.xml".to_string(),
                content_type: None,
                compression: CompressionMethod::Stored,
                bytes: b"opaque".to_vec().into(),
            }],
            ..OpcPackage::default()
        };

        let error = package
            .to_bytes()
            .expect_err("invalid in-memory part name should not serialize");

        assert_eq!(error.code, OmErrorCode::InvalidArgument);
        assert!(error.message.contains("OPC part name"));
    }

    fn zip_bytes(entries: &[(&str, CompressionMethod, &[u8])]) -> Vec<u8> {
        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        for (name, compression, bytes) in entries {
            writer
                .start_file(
                    *name,
                    SimpleFileOptions::default().compression_method(*compression),
                )
                .expect("start ZIP entry");
            writer.write_all(bytes).expect("write ZIP entry");
        }
        writer.finish().expect("finish ZIP").into_inner()
    }

    fn package_bytes_with_content_types(content_types: &[u8]) -> Vec<u8> {
        zip_bytes(&[
            (
                "[Content_Types].xml",
                CompressionMethod::Stored,
                content_types,
            ),
            ("xl/workbook.xml", CompressionMethod::Stored, b"<workbook/>"),
        ])
    }
}
