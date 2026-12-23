//! Numbers in the parts of a sheet that goes into another workbook.
//!
//! Cells name their formats, their texts, and what is special about them by numbers of the
//! workbook. The parts of a copied sheet get the numbers of the workbook that they are in now.

use super::package_parts::{PartRelationships, add_part, unused_part_uri};
use super::sheet_reading::{shared_strings_part_uri, workbook_relationships};
use super::xml_tree::{Node, appended, parse_node, replace_spans, with_attributes};
use super::{
    LoadedXlsxWorkbook, OoxmlRelationshipKind, discover_workbook_main_document,
    ensure_dynamic_array_cell_metadata, relationship_type, xml_error,
};
use office_common::{OmError, OmResult, StyleId};
use office_opc::OpcPackage;
use quick_xml::Reader;
use quick_xml::escape::escape;
use quick_xml::events::Event;
use std::collections::{BTreeMap, BTreeSet};

const SHARED_STRINGS_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";

/// What a number in a part of a sheet is one of.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
enum NumberKind {
    CellFormat,
    DifferentialFormat,
    CellMetadata,
    ValueMetadata,
    Text,
    NumberFormat,
}

const DIFFERENTIAL_ATTRIBUTES: [&str; 7] = [
    "dxfId",
    "headerRowDxfId",
    "dataDxfId",
    "totalsRowDxfId",
    "headerRowBorderDxfId",
    "tableBorderDxfId",
    "totalsRowBorderDxfId",
];

fn kind_of_attribute(element: &[u8], name: &str) -> Option<NumberKind> {
    match (element, name) {
        (b"c" | b"row", "s") | (b"col", "style") => Some(NumberKind::CellFormat),
        (b"c", "cm") => Some(NumberKind::CellMetadata),
        (b"c", "vm") => Some(NumberKind::ValueMetadata),
        (_, "numFmtId") => Some(NumberKind::NumberFormat),
        _ if DIFFERENTIAL_ATTRIBUTES.contains(&name) => Some(NumberKind::DifferentialFormat),
        _ => None,
    }
}

/// The part with other numbers. `number` gets each of them and returns its new one, or none to
/// take it out.
fn with_numbers(
    xml: &[u8],
    mut number: impl FnMut(NumberKind, u32) -> Option<u32>,
) -> OmResult<Vec<u8>> {
    let mut reader = Reader::from_reader(xml);
    let mut edits = Vec::new();
    let mut is_text_cell = false;
    let mut is_value = false;
    let position = |reader: &Reader<&[u8]>| usize::try_from(reader.buffer_position());
    let mut start = 0;
    loop {
        let event = reader.read_event().map_err(xml_error)?;
        let end = position(&reader).unwrap_or(xml.len());
        match &event {
            Event::Start(element) | Event::Empty(element) => {
                let local_name = element.local_name();
                let mut changes = Vec::new();
                if local_name.as_ref() == b"c" {
                    is_text_cell = false;
                }
                for attribute in element.attributes() {
                    let attribute = attribute.map_err(xml_error)?;
                    let name = std::str::from_utf8(attribute.key.as_ref()).unwrap_or_default();
                    if local_name.as_ref() == b"c" && name == "t" {
                        is_text_cell = attribute.value.as_ref() == b"s";
                    }
                    let Some(kind) = kind_of_attribute(local_name.as_ref(), name) else {
                        continue;
                    };
                    let text = String::from_utf8_lossy(&attribute.value);
                    let Ok(old) = text.trim().parse::<u32>() else {
                        continue;
                    };
                    let new = number(kind, old);
                    if new != Some(old) {
                        changes.push((name.to_string(), new.map(|new| new.to_string())));
                    }
                }
                if !changes.is_empty() {
                    let changes = changes
                        .iter()
                        .map(|(name, value)| (name.as_str(), value.clone()))
                        .collect::<Vec<_>>();
                    edits.push((start..end, with_attributes(&xml[start..end], &changes)?));
                }
                is_value = is_text_cell && local_name.as_ref() == b"v";
            }
            Event::Text(text) if is_value => {
                let old = String::from_utf8_lossy(text).trim().parse::<u32>();
                if let Ok(old) = old {
                    let new = number(NumberKind::Text, old).unwrap_or(old);
                    if new != old {
                        edits.push((start..end, new.to_string().into_bytes()));
                    }
                }
            }
            Event::End(_) => is_value = false,
            Event::Eof => break,
            _ => {}
        }
        start = end;
    }
    Ok(replace_spans(xml, edits))
}

/// The items of a shared strings part, with the namespaces of the part that they need.
struct SharedTexts {
    xml: Vec<u8>,
    root: Node,
    namespaces: Vec<(String, String)>,
}

fn is_namespace(name: &str) -> bool {
    name == "xmlns" || name.starts_with("xmlns:")
}

/// The namespaces that the tag of a root element declares.
fn namespaces_of(tag: &[u8]) -> OmResult<Vec<(String, String)>> {
    let mut reader = Reader::from_reader(tag);
    let event = reader.read_event().map_err(xml_error)?;
    let (Event::Start(element) | Event::Empty(element)) = event else {
        return Err(OmError::parse("an XML start tag was expected"));
    };
    let mut namespaces = Vec::new();
    for attribute in element.attributes() {
        let attribute = attribute.map_err(xml_error)?;
        let name = String::from_utf8_lossy(attribute.key.as_ref()).into_owned();
        if is_namespace(&name) {
            let value = attribute.unescape_value().map_err(xml_error)?;
            namespaces.push((name, value.into_owned()));
        }
    }
    Ok(namespaces)
}

impl SharedTexts {
    fn of(xml: &[u8]) -> OmResult<Self> {
        let root = parse_node(xml, None)?;
        let namespaces = namespaces_of(&xml[root.open.clone()])?;
        Ok(Self {
            xml: xml.to_vec(),
            root,
            namespaces,
        })
    }

    fn items(&self) -> impl Iterator<Item = &Node> {
        self.root.children.iter().filter(|child| child.is("si"))
    }

    /// An item as it stands in another part that declares `namespaces`.
    fn item_for(&self, item: &Node, namespaces: &[(String, String)]) -> OmResult<Vec<u8>> {
        let xml = &self.xml[item.span.clone()];
        let tag = &self.xml[item.open.clone()];
        let own = namespaces_of(tag)?;
        let missing = self
            .namespaces
            .iter()
            .filter(|namespace| {
                !namespaces.contains(namespace) && own.iter().all(|(name, _)| *name != namespace.0)
            })
            .map(|(name, value)| (name.as_str(), Some(value.clone())))
            .collect::<Vec<_>>();
        if missing.is_empty() {
            return Ok(xml.to_vec());
        }
        let mut output = with_attributes(tag, &missing)?;
        output.extend_from_slice(&xml[tag.len()..]);
        Ok(output)
    }
}

/// Puts texts into the shared strings of a workbook, each one only once, and returns their
/// numbers there.
struct SharedTextMerge {
    part_uri: String,
    source: SharedTexts,
    target: SharedTexts,
}

impl SharedTextMerge {
    /// Nothing where the workbooks have the same texts under the same numbers.
    fn of(source: &OpcPackage, target: &mut OpcPackage) -> OmResult<Option<Self>> {
        let part_of = |package: &OpcPackage| {
            let document = discover_workbook_main_document(package)?;
            let relationships = workbook_relationships(package, &document)?;
            shared_strings_part_uri(package, &document, &relationships)
        };
        let Some(source_uri) = part_of(source)? else {
            return Ok(None);
        };
        let source_xml = source.part(&source_uri).map(|part| part.bytes.as_slice());
        let source_xml = source_xml.unwrap_or_default();
        let part_uri = match part_of(target)? {
            Some(part_uri) => part_uri,
            None => add_shared_strings(target)?,
        };
        let target_xml = target.part(&part_uri).map(|part| part.bytes.as_slice());
        let target_xml = target_xml.unwrap_or_default();
        if source_xml == target_xml {
            return Ok(None);
        }
        Ok(Some(Self {
            part_uri,
            source: SharedTexts::of(source_xml)?,
            target: SharedTexts::of(target_xml)?,
        }))
    }

    fn merge(
        self,
        package: &mut OpcPackage,
        used: &BTreeMap<u32, usize>,
    ) -> OmResult<BTreeMap<u32, u32>> {
        let target = &self.target;
        let items = target.items().map(|item| &target.xml[item.span.clone()]);
        let mut known = BTreeMap::<Vec<u8>, u32>::new();
        let mut count = 0_u32;
        for item in items {
            known.entry(item.to_vec()).or_insert(count);
            count += 1;
        }
        let mut numbers = BTreeMap::new();
        let mut added = Vec::new();
        for (old, item) in (0_u32..).zip(self.source.items()) {
            if !used.contains_key(&old) {
                continue;
            }
            let item = self.source.item_for(item, &target.namespaces)?;
            let new = *known.entry(item).or_insert_with_key(|item| {
                added.extend_from_slice(item);
                count += 1;
                count - 1
            });
            numbers.insert(old, new);
        }
        let references = used.values().sum::<usize>();
        let total = target.root.number::<usize>("count");
        let open = target.root.open.clone();
        let changes = [
            ("count", total.map(|total| (total + references).to_string())),
            (
                "uniqueCount",
                target
                    .root
                    .attribute("uniqueCount")
                    .map(|_| count.to_string()),
            ),
        ];
        let (span, content) = appended(&target.xml, &target.root, added)?;
        let xml = if span == target.root.span {
            // The part had nothing in it, and the content has the tag before it.
            let xml = replace_spans(&target.xml, vec![(span.clone(), content)]);
            let open = span.start..span.start + super::xml_tree::start_tag_end(&xml[span.start..])?;
            let tag = with_attributes(&xml[open.clone()], &changes)?;
            replace_spans(&xml, vec![(open, tag)])
        } else {
            let tag = with_attributes(&target.xml[open.clone()], &changes)?;
            replace_spans(&target.xml, vec![(open, tag), (span, content)])
        };
        package.replace_part_bytes(&self.part_uri, xml)?;
        Ok(numbers)
    }
}

/// Gives a workbook a part for shared strings, with none in it.
fn add_shared_strings(package: &mut OpcPackage) -> OmResult<String> {
    let document = discover_workbook_main_document(package)?;
    let directory = document
        .part_uri
        .rsplit_once('/')
        .map_or(String::new(), |(directory, _)| format!("{directory}/"));
    let usual = format!("{directory}sharedStrings.xml");
    let part_uri = if package.contains(&usual) {
        unused_part_uri(package, &format!("{directory}sharedStrings"), "xml")
    } else {
        usual
    };
    let namespace = document.dialect.spreadsheetml_namespace();
    let xml = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
         <sst xmlns=\"{}\" count=\"0\" uniqueCount=\"0\"/>",
        escape(namespace)
    );
    add_part(
        package,
        &part_uri,
        SHARED_STRINGS_CONTENT_TYPE,
        xml.into_bytes(),
    )?;
    let kind = relationship_type(document.dialect, OoxmlRelationshipKind::SharedStrings)
        .ok_or_else(|| OmError::unsupported("the dialect has no shared strings"))?;
    let mut relationships = PartRelationships::of(package, &document.part_uri)?;
    relationships.add_part(kind, &part_uri);
    relationships.save(package)?;
    Ok(part_uri)
}

/// A worksheet without the views that people of its workbook have of it.
fn without_custom_views(xml: &[u8]) -> OmResult<Vec<u8>> {
    let children = super::worksheet::worksheet_children(xml)?;
    let views = children
        .iter()
        .filter(|child| child.local_name == b"customSheetViews");
    let edits = views
        .map(|views| (views.span.clone(), Vec::new()))
        .collect();
    Ok(replace_spans(xml, edits))
}

impl LoadedXlsxWorkbook {
    /// Gives parts that came from a worksheet of `source` the numbers of this workbook.
    pub(super) fn translate_numbers(&mut self, source: &Self, parts: &[String]) -> OmResult<()> {
        let mut used = BTreeMap::<NumberKind, BTreeMap<u32, usize>>::new();
        let mut contents = Vec::new();
        for part_uri in parts {
            let Some(part) = self.package.part(part_uri) else {
                continue;
            };
            let xml = without_custom_views(&part.bytes)?;
            with_numbers(&xml, |kind, number| {
                *used.entry(kind).or_default().entry(number).or_default() += 1;
                Some(number)
            })?;
            contents.push((part_uri, xml));
        }
        let mut used_of = |kind| used.remove(&kind).unwrap_or_default();
        let styles = used_of(NumberKind::CellFormat).into_keys();
        let styles = self.import_styles(source, &styles.map(|id| StyleId(id.into())).collect())?;
        let styles = styles
            .into_iter()
            .filter_map(|(old, new)| Some((u32::try_from(old.0).ok()?, u32::try_from(new.0).ok()?)))
            .collect::<BTreeMap<_, _>>();
        let formats = used_of(NumberKind::DifferentialFormat).into_keys();
        let formats = self.import_differential_formats(source, &formats.collect())?;
        let number_formats = used_of(NumberKind::NumberFormat).into_keys();
        let number_formats = self.import_number_formats(source, &number_formats.collect())?;
        let used_texts = used_of(NumberKind::Text);
        let texts = match SharedTextMerge::of(&source.package, &mut self.package)? {
            Some(merge) if !used_texts.is_empty() => {
                Some(merge.merge(&mut self.package, &used_texts)?)
            }
            _ => None,
        };
        let arrays = &source.support_parts.cell_metadata.dynamic_array_indices;
        let array_index = self.dynamic_array_index(arrays, &used_of(NumberKind::CellMetadata))?;
        for (part_uri, xml) in contents {
            let xml = with_numbers(&xml, |kind, number| match kind {
                NumberKind::CellFormat => styles.get(&number).copied(),
                NumberKind::DifferentialFormat => formats.get(&number).copied().flatten(),
                NumberKind::Text => match &texts {
                    Some(texts) => texts.get(&number).copied(),
                    None => Some(number),
                },
                NumberKind::NumberFormat => number_formats.get(&number).copied(),
                NumberKind::CellMetadata => array_index.filter(|_| arrays.contains(&number)),
                // Such a cell has a value for programs that know nothing more about it.
                NumberKind::ValueMetadata => None,
            })?;
            self.package.replace_part_bytes(part_uri, xml)?;
        }
        Ok(())
    }

    /// The number here for cells with a dynamic array, if there are any among the copied ones.
    fn dynamic_array_index(
        &mut self,
        arrays: &BTreeSet<u32>,
        used: &BTreeMap<u32, usize>,
    ) -> OmResult<Option<u32>> {
        if !used.keys().any(|number| arrays.contains(number)) {
            return Ok(None);
        }
        let document = discover_workbook_main_document(&self.package)?;
        self.support_parts.cell_metadata = ensure_dynamic_array_cell_metadata(
            &mut self.package,
            &document,
            &self.support_parts.cell_metadata,
        )?;
        Ok(self.support_parts.cell_metadata.dynamic_array_index())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn numbers_change_where_they_are_ones_of_the_workbook() {
        let xml = br#"<worksheet><cols><col min="1" max="1" style="3"/></cols><sheetData><row r="1" s="3" ht="3"><c r="A1" s="3" t="s"><v>3</v></c><c r="B1" cm="3" vm="3"><f>s</f><v>3</v></c><c t="s" r="C1"><v>4</v></c></row></sheetData><conditionalFormatting><cfRule dxfId="3" priority="3"/></conditionalFormatting></worksheet>"#;
        let changed = with_numbers(xml, |kind, number| match kind {
            NumberKind::ValueMetadata => None,
            _ => Some(number + 10 * (kind as u32 + 1)),
        })
        .expect("numbers");
        assert_eq!(
            String::from_utf8_lossy(&changed),
            r#"<worksheet><cols><col min="1" max="1" style="13"/></cols><sheetData><row r="1" s="13" ht="3"><c r="A1" s="13" t="s"><v>53</v></c><c r="B1" cm="33"><f>s</f><v>3</v></c><c t="s" r="C1"><v>54</v></c></row></sheetData><conditionalFormatting><cfRule dxfId="23" priority="3"/></conditionalFormatting></worksheet>"#
        );
    }
}
