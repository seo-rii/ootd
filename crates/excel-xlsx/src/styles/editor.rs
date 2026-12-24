//! Adds entries to a stylesheet part and leaves the rest of its bytes alone.
//!
//! An entry is derived from the one a style has now, so attributes and extensions that no typed
//! format holds stay with the cell. An entry like one the stylesheet already has is not repeated.

use super::super::xml::root_element_prefix;
use super::super::xml_error;
use super::super::xml_tree::{
    Element, parse_root, replace_spans, with_attributes, with_fallback_content,
};
use super::super::{CellFormatSummary, StylesheetSummary};
use super::colors::color_attributes;
use super::differential::{DifferentialFont, DifferentialFormat};
use super::{
    BorderLine, CellAlignment, CellBorders, CellFill, CellFont, CellFormat, NumberFormat,
    SoughtColor, StyleColor, WorkbookColors,
};
use office_common::{OmError, OmResult, StyleId};
use quick_xml::events::Event;
use quick_xml::name::ResolveResult;
use quick_xml::{NsReader, Reader};
use std::collections::HashMap;
use std::ops::Range;

/// The most cell formats that Excel keeps in a workbook.
const MAX_CELL_FORMATS: usize = 65_490;
/// The first number of a custom number format.
const FIRST_CUSTOM_FORMAT: u64 = 164;

/// The order of the containers in a stylesheet.
const CONTAINERS: [&str; 8] = [
    "numFmts",
    "fonts",
    "fills",
    "borders",
    "cellStyleXfs",
    "cellXfs",
    "cellStyles",
    "dxfs",
];

const FONT_CHILDREN: [&str; 15] = [
    "b",
    "i",
    "strike",
    "condense",
    "extend",
    "outline",
    "shadow",
    "u",
    "vertAlign",
    "sz",
    "color",
    "name",
    "family",
    "charset",
    "scheme",
];
const BORDER_CHILDREN: [&str; 9] = [
    "start",
    "left",
    "end",
    "right",
    "top",
    "bottom",
    "diagonal",
    "vertical",
    "horizontal",
];
const FORMAT_CHILDREN: [&str; 3] = ["alignment", "protection", "extLst"];

const DEFAULT_FONT: &str = r#"<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>"#;
const DEFAULT_FILL: &str = r#"<fill><patternFill patternType="none"/></fill>"#;
const SECOND_FILL: &str = r#"<fill><patternFill patternType="gray125"/></fill>"#;
const DEFAULT_BORDER: &str = "<border><left/><right/><top/><bottom/><diagonal/></border>";
const DEFAULT_FORMAT: &str = r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>"#;

/// The stylesheet of a workbook that has none.
pub(super) fn default_stylesheet(namespace: &str) -> Vec<u8> {
    format!(
        concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            "\n",
            r#"<styleSheet xmlns="{namespace}"><fonts count="1">{font}</fonts>"#,
            r#"<fills count="2">{fill}{second_fill}</fills><borders count="1">{border}</borders>"#,
            r#"<cellStyleXfs count="1">{format}</cellStyleXfs>"#,
            r#"<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>"#,
            r#"<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>"#,
            "</styleSheet>"
        ),
        namespace = namespace,
        font = DEFAULT_FONT,
        fill = DEFAULT_FILL,
        second_fill = SECOND_FILL,
        border = DEFAULT_BORDER,
        format = DEFAULT_FORMAT,
    )
    .into_bytes()
}

#[derive(Debug, Clone, PartialEq)]
enum Content {
    Node(Node),
    /// Text, references, and comments as they are spelled.
    Raw(Vec<u8>),
}

/// An element of an entry. Names keep their prefix and values their escapes.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct Node {
    name: String,
    attributes: Vec<(String, String)>,
    content: Vec<Content>,
}

fn local_name(name: &str) -> &str {
    name.rsplit_once(':').map_or(name, |(_, local)| local)
}

fn node_error() -> OmError {
    OmError::parse("a stylesheet entry is not one XML element")
}

impl Node {
    fn new(name: String) -> Self {
        Self {
            name,
            attributes: Vec::new(),
            content: Vec::new(),
        }
    }

    fn parse(xml: &[u8]) -> OmResult<Self> {
        let mut reader = Reader::from_reader(xml);
        let mut open = Vec::<Self>::new();
        loop {
            let position = |reader: &Reader<&[u8]>| {
                usize::try_from(reader.buffer_position()).unwrap_or(xml.len())
            };
            let start = position(&reader);
            let event = reader.read_event().map_err(xml_error)?;
            let closed = match &event {
                Event::Start(element) | Event::Empty(element) => {
                    let text = |bytes: &[u8]| String::from_utf8_lossy(bytes).into_owned();
                    let mut node = Self::new(text(element.name().as_ref()));
                    for attribute in element.attributes() {
                        let attribute = attribute.map_err(xml_error)?;
                        node.attributes.push((
                            text(attribute.key.as_ref()),
                            text(&attribute.value).replace('"', "&quot;"),
                        ));
                    }
                    if matches!(event, Event::Start(_)) {
                        open.push(node);
                        continue;
                    }
                    node
                }
                Event::End(_) => open.pop().ok_or_else(node_error)?,
                Event::Eof => return Err(node_error()),
                _ => {
                    let raw = &xml[start..position(&reader)];
                    if let Some(parent) = open.last_mut()
                        && !raw.iter().all(u8::is_ascii_whitespace)
                    {
                        parent.content.push(Content::Raw(raw.to_vec()));
                    }
                    continue;
                }
            };
            match open.last_mut() {
                Some(parent) => parent.content.push(Content::Node(closed)),
                None => return Ok(closed),
            }
        }
    }

    fn write(&self, output: &mut Vec<u8>, sorted: bool) {
        let mut attributes = self.attributes.iter().collect::<Vec<_>>();
        if sorted {
            attributes.sort();
        }
        output.extend(format!("<{}", self.name).bytes());
        for (name, value) in attributes {
            output.extend(format!(" {name}=\"{value}\"").bytes());
        }
        if self.content.is_empty() {
            output.extend(b"/>");
            return;
        }
        output.push(b'>');
        for content in &self.content {
            match content {
                Content::Node(node) => node.write(output, sorted),
                Content::Raw(raw) => output.extend(raw),
            }
        }
        output.extend(format!("</{}>", self.name).bytes());
    }

    fn to_xml(&self) -> Vec<u8> {
        let mut output = Vec::new();
        self.write(&mut output, false);
        output
    }

    /// The same bytes for every element that says the same.
    fn key(&self) -> Vec<u8> {
        let mut output = Vec::new();
        self.write(&mut output, true);
        output
    }

    fn set(&mut self, name: &str, value: Option<String>) {
        let place = self.attributes.iter().position(|(key, _)| key == name);
        match (place, value) {
            (Some(place), Some(value)) => self.attributes[place].1 = value,
            (Some(place), None) => {
                self.attributes.remove(place);
            }
            (None, Some(value)) => self.attributes.push((name.to_string(), value)),
            (None, None) => {}
        }
    }

    fn child(&self, name: &str) -> Option<&Node> {
        match &self.content[self.child_place(name)?] {
            Content::Node(node) => Some(node),
            Content::Raw(_) => None,
        }
    }

    fn attribute(&self, name: &str) -> Option<&str> {
        self.attributes
            .iter()
            .find(|(key, _)| key == name)
            .map(|(_, value)| value.as_str())
    }

    fn child_place(&self, name: &str) -> Option<usize> {
        self.content.iter().position(
            |content| matches!(content, Content::Node(node) if local_name(&node.name) == name),
        )
    }

    fn remove_child(&mut self, name: &str) {
        while let Some(place) = self.child_place(name) {
            self.content.remove(place);
        }
    }

    /// The child of that name, put where `order` wants it when there is none.
    fn child_mut(&mut self, prefix: &str, name: &str, order: &[&str]) -> &mut Node {
        let place = self.child_place(name).unwrap_or_else(|| {
            let rank = |name: &str| order.iter().position(|known| *known == name);
            let new_rank = rank(name);
            let place = self
                .content
                .iter()
                .position(|content| {
                    matches!(content, Content::Node(node) if rank(local_name(&node.name)) > new_rank)
                })
                .unwrap_or(self.content.len());
            self.content
                .insert(place, Content::Node(Self::new(format!("{prefix}{name}"))));
            place
        });
        match &mut self.content[place] {
            Content::Node(node) => node,
            Content::Raw(_) => unreachable!("the place is that of an element"),
        }
    }

    /// Gives every element another prefix and drops what only its own part can explain:
    /// attributes and elements of other namespaces.
    fn with_prefix(&self, old: &str, new: &str) -> Option<Self> {
        let name = self.name.strip_prefix(old)?;
        if name.contains(':') || name == "extLst" {
            return None;
        }
        Some(Self {
            name: format!("{new}{name}"),
            attributes: self
                .attributes
                .iter()
                .filter(|(name, _)| !name.contains(':') && name != "xmlns")
                .cloned()
                .collect(),
            content: self
                .content
                .iter()
                .filter_map(|content| match content {
                    Content::Node(node) => node.with_prefix(old, new).map(Content::Node),
                    raw => Some(raw.clone()),
                })
                .collect(),
        })
    }
}

/// `numFmts`, `fonts`, `fills`, `borders`, or `cellXfs`.
struct Container {
    entries: Vec<Vec<u8>>,
    source_len: usize,
    /// Where new entries may start. Entries before it that the source lacks are referred to
    /// all the same, so they are filled with copies of the first.
    first_free: usize,
    defaults: &'static [&'static str],
    places: Option<HashMap<Vec<u8>, usize>>,
}

impl Container {
    fn new(
        xml: &[u8],
        element: Option<&Element>,
        first_free: usize,
        defaults: &'static [&'static str],
    ) -> Self {
        let entries = element
            .into_iter()
            .flat_map(|element| &element.children)
            .map(|entry| xml[entry.span.clone()].to_vec())
            .collect::<Vec<_>>();
        Self {
            source_len: entries.len(),
            entries,
            first_free,
            defaults,
            places: None,
        }
    }

    fn default_entry(&self, place: usize, prefix: &str) -> Vec<u8> {
        self.defaults
            .get(place)
            .or(self.defaults.first())
            .unwrap_or(&"<dxf/>")
            .replace("</", "\u{0}")
            .replace('<', &format!("<{prefix}"))
            .replace('\u{0}', &format!("</{prefix}"))
            .into_bytes()
    }

    fn entry(&self, place: usize, prefix: &str) -> OmResult<Node> {
        match self.entries.get(place).or(self.entries.first()) {
            Some(entry) => Node::parse(entry),
            None => Node::parse(&self.default_entry(0, prefix)),
        }
    }

    fn find_or_add(&mut self, node: &Node, prefix: &str) -> OmResult<usize> {
        if self.places.is_none() {
            let mut places = HashMap::new();
            for (place, entry) in self.entries.iter().enumerate() {
                places.entry(Node::parse(entry)?.key()).or_insert(place);
            }
            self.places = Some(places);
        }
        let key = node.key();
        if let Some(place) = self.places.as_ref().and_then(|places| places.get(&key)) {
            return Ok(*place);
        }
        self.fill_to(self.first_free.max(self.defaults.len()), prefix);
        self.entries.push(node.to_xml());
        let place = self.entries.len() - 1;
        self.places
            .get_or_insert_with(HashMap::new)
            .insert(key, place);
        Ok(place)
    }

    fn fill_to(&mut self, count: usize, prefix: &str) {
        while self.entries.len() < count {
            let filler = match self.entries.first() {
                Some(first)
                    if self.entries.len() >= self.defaults.len() && !self.defaults.is_empty() =>
                {
                    first.clone()
                }
                _ => self.default_entry(self.entries.len(), prefix),
            };
            self.entries.push(filler);
        }
    }

    fn added(&self) -> &[Vec<u8>] {
        &self.entries[self.source_len..]
    }
}

/// The first style and the first differential format that nothing uses.
#[derive(Debug, Clone, Copy, Default)]
pub(super) struct FirstFree {
    pub(super) styles: Option<usize>,
    pub(super) differential_formats: usize,
}

pub(super) struct StylesheetEditor<'a> {
    xml: &'a [u8],
    summary: &'a StylesheetSummary,
    prefix: String,
    number_formats: Container,
    fonts: Container,
    fills: Container,
    borders: Container,
    formats: Container,
    differential: Container,
    new_codes: HashMap<String, u64>,
    next_code: u64,
}

fn escaped(value: &str) -> String {
    quick_xml::escape::escape(value).into_owned()
}

fn flag(value: bool) -> Option<String> {
    value.then(|| "1".to_string())
}

fn number(value: u32) -> Option<String> {
    (value != 0).then(|| value.to_string())
}

impl<'a> StylesheetEditor<'a> {
    /// `first_free` has the first numbers that new entries may take, where they are past the end.
    pub(super) fn new(
        xml: &'a [u8],
        summary: &'a StylesheetSummary,
        first_free: FirstFree,
    ) -> OmResult<Self> {
        let visible = with_fallback_content(xml)?;
        let root = parse_root(&visible, |name| {
            CONTAINERS
                .iter()
                .any(|container| container.as_bytes() == name)
        })?
        .ok_or_else(|| OmError::parse("the styles part has no root element"))?;
        // An entry that a format refers to but the stylesheet lacks must not become a new one.
        let after = |id: fn(&CellFormatSummary) -> usize, len: usize| {
            summary
                .cell_xfs
                .iter()
                .chain(&summary.cell_style_xfs)
                .map(id)
                .filter(|id| *id >= len)
                .max()
                .map_or(0, |id| id.saturating_add(1))
        };
        let container = |name: &str, first_free, defaults| {
            Container::new(&visible, root.child(name.as_bytes()), first_free, defaults)
        };
        let number_formats = container("numFmts", 0, &[]);
        let next_code = visible
            .windows(NUMBER_FORMAT_ID.len())
            .enumerate()
            .filter(|(_, name)| name == &NUMBER_FORMAT_ID)
            .filter_map(|(start, _)| {
                let digits = visible[start + NUMBER_FORMAT_ID.len()..]
                    .iter()
                    .skip_while(|byte| matches!(byte, b'=' | b'"' | b'\'' | b' '))
                    .take_while(|byte| byte.is_ascii_digit())
                    .copied()
                    .collect::<Vec<_>>();
                String::from_utf8(digits).ok()?.parse::<u64>().ok()
            })
            .max()
            .map_or(FIRST_CUSTOM_FORMAT, |last| {
                last.saturating_add(1).max(FIRST_CUSTOM_FORMAT)
            });
        let editor = Self {
            fonts: container(
                "fonts",
                after(|format| format.font_id, summary.fonts.len()),
                &[DEFAULT_FONT],
            ),
            fills: container(
                "fills",
                after(|format| format.fill_id, summary.fills.len()),
                &[DEFAULT_FILL, SECOND_FILL],
            ),
            borders: container(
                "borders",
                after(|format| format.border_id, summary.borders.len()),
                &[DEFAULT_BORDER],
            ),
            formats: container("cellXfs", first_free.styles.unwrap_or(0), &[DEFAULT_FORMAT]),
            differential: container("dxfs", first_free.differential_formats, &[]),
            number_formats,
            prefix: String::from_utf8_lossy(&root_element_prefix(xml)).into_owned(),
            xml,
            summary,
            new_codes: HashMap::new(),
            next_code,
        };
        for container in [
            &editor.fonts,
            &editor.fills,
            &editor.borders,
            &editor.formats,
            &editor.differential,
        ] {
            if container.first_free > container.source_len + MAX_CELL_FORMATS {
                return Err(OmError::unsupported(
                    "the stylesheet refers to entries far past its end, so none can be added",
                ));
            }
        }
        Ok(editor)
    }

    fn base_format(&self, style: StyleId) -> OmResult<(Node, usize, usize, usize)> {
        let node = self.formats.entry(style.0 as usize, &self.prefix)?;
        let format = self.summary.cell_xf(style);
        Ok((
            node,
            format.map_or(0, |format| format.font_id),
            format.map_or(0, |format| format.fill_id),
            format.map_or(0, |format| format.border_id),
        ))
    }

    /// The style whose format is that of `style` with a change.
    pub(super) fn derive(
        &mut self,
        style: StyleId,
        change: &dyn Fn(&mut CellFormat),
    ) -> OmResult<StyleId> {
        let old = self.summary.cell_format(style);
        let mut new = old.clone();
        change(&mut new);
        if new == old {
            return Ok(style);
        }
        let (mut format, font, fill, border) = self.base_format(style)?;
        let prefix = self.prefix.clone();
        if new.number_format != old.number_format {
            let id = self.number_format_id(&new.number_format)?;
            format.set("numFmtId", Some(id.to_string()));
            format.set("applyNumberFormat", flag(true));
        }
        if new.font != old.font {
            let mut node = self.fonts.entry(font, &prefix)?;
            change_font(&mut node, &prefix, &old.font, &new.font);
            let id = self.fonts.find_or_add(&node, &prefix)?;
            format.set("fontId", Some(id.to_string()));
            format.set("applyFont", flag(true));
        }
        if new.fill != old.fill {
            let known = self
                .summary
                .fills
                .iter()
                .position(|fill| super::cell_fill(fill) == new.fill);
            let id = match known {
                Some(id) => id,
                None => {
                    let node = fill_node(&prefix, &new.fill, self.fills.entry(fill, &prefix)?);
                    self.fills.find_or_add(&node, &prefix)?
                }
            };
            format.set("fillId", Some(id.to_string()));
            format.set("applyFill", flag(true));
        }
        if new.borders != old.borders {
            let mut node = self.borders.entry(border, &prefix)?;
            change_borders(&mut node, &prefix, &old.borders, &new.borders);
            let id = self.borders.find_or_add(&node, &prefix)?;
            format.set("borderId", Some(id.to_string()));
            format.set("applyBorder", flag(true));
        }
        if new.alignment != old.alignment {
            let node = format.child_mut(&prefix, "alignment", &FORMAT_CHILDREN);
            change_alignment(node, &old.alignment, &new.alignment);
            if node.attributes.is_empty() {
                format.remove_child("alignment");
            }
            format.set("applyAlignment", flag(true));
        }
        if new.protection != old.protection {
            let node = format.child_mut(&prefix, "protection", &FORMAT_CHILDREN);
            node.set("locked", (!new.protection.locked).then(|| "0".to_string()));
            node.set("hidden", flag(new.protection.formula_hidden));
            if node.attributes.is_empty() {
                format.remove_child("protection");
            }
            format.set("applyProtection", flag(true));
        }
        if new.quote_prefix != old.quote_prefix {
            format.set("quotePrefix", flag(new.quote_prefix));
        }
        if new.pivot_button != old.pivot_button {
            format.set("pivotButton", flag(new.pivot_button));
        }
        self.add_format(&format)
    }

    /// Gives a stylesheet without them the entries that a cell format refers to.
    fn add_default_parts(&mut self) {
        for container in [&mut self.fonts, &mut self.fills, &mut self.borders] {
            if container.entries.is_empty() {
                container.fill_to(container.defaults.len(), &self.prefix);
            }
        }
    }

    fn add_format(&mut self, format: &Node) -> OmResult<StyleId> {
        self.add_default_parts();
        let id = self.formats.find_or_add(format, &self.prefix)?;
        if id >= MAX_CELL_FORMATS {
            return Err(OmError::unsupported(format!(
                "a workbook holds at most {MAX_CELL_FORMATS} cell formats"
            )));
        }
        Ok(StyleId(id as u64))
    }

    pub(super) fn number_format_id(&mut self, format: &NumberFormat) -> OmResult<u64> {
        let code = match format {
            NumberFormat::BuiltIn(id) => return Ok(*id),
            NumberFormat::Custom(code) => code,
        };
        let known = self
            .summary
            .custom_num_fmts
            .iter()
            .find(|(_, known)| *known == code)
            .map(|(id, _)| *id)
            .or_else(|| self.new_codes.get(code).copied());
        if let Some(id) = known {
            return Ok(id);
        }
        let id = self.next_code;
        self.next_code += 1;
        let mut node = Node::new(format!("{}numFmt", self.prefix));
        node.set("numFmtId", Some(id.to_string()));
        node.set("formatCode", Some(escaped(code)));
        self.number_formats.find_or_add(&node, &self.prefix)?;
        self.new_codes.insert(code.clone(), id);
        Ok(id)
    }

    fn foreign_number_format_id(&mut self, format: NumberFormat) -> OmResult<u64> {
        match format {
            // This stylesheet may give the number another meaning.
            NumberFormat::BuiltIn(id) if self.summary.custom_num_fmts.contains_key(&id) => Ok(0),
            format => self.number_format_id(&format),
        }
    }

    /// The number of the format that has a number in another stylesheet.
    pub(super) fn import_number_format(
        &mut self,
        source: &StylesheetEditor<'_>,
        id: u32,
    ) -> OmResult<u32> {
        let format = source.summary.number_format(id.into());
        let new = self.foreign_number_format_id(format)?;
        u32::try_from(new).map_err(|_| OmError::unsupported("there is no number for a format"))
    }

    /// The style that looks like one of another stylesheet. It belongs to the Normal cell style,
    /// so what follows the default style there follows the default style here.
    pub(super) fn import(
        &mut self,
        source: &StylesheetEditor<'_>,
        colors: &WorkbookColors,
        style: StyleId,
    ) -> OmResult<StyleId> {
        const DEFAULT: StyleId = StyleId(0);
        if style == DEFAULT {
            return Ok(DEFAULT);
        }
        let (format, font, fill, border) = source.base_format(style)?;
        let has_own_font = font != source.base_format(DEFAULT)?.1;
        let prefix = self.prefix.clone();
        let translate = |node: Node| {
            let mut node = node
                .with_prefix(&source.prefix, &prefix)
                .ok_or_else(node_error)?;
            make_colors_portable(&mut node, colors);
            Ok::<_, OmError>(node)
        };
        let font = if has_own_font {
            let font = translate(source.fonts.entry(font, &source.prefix)?)?;
            self.fonts.find_or_add(&font, &prefix)?
        } else {
            self.base_format(DEFAULT)?.1
        };
        let fill = translate(source.fills.entry(fill, &source.prefix)?)?;
        let border = translate(source.borders.entry(border, &source.prefix)?)?;
        let mut format = translate(format)?;
        let number_format = source.summary.cell_format(style).number_format;
        let ids = [
            ("numFmtId", self.foreign_number_format_id(number_format)?),
            ("fontId", font as u64),
            ("fillId", self.fills.find_or_add(&fill, &prefix)? as u64),
            (
                "borderId",
                self.borders.find_or_add(&border, &prefix)? as u64,
            ),
        ];
        for (name, id) in ids {
            format.set(name, Some(id.to_string()));
        }
        let has_cell_styles = !self.summary.cell_style_xfs.is_empty();
        format.set("xfId", has_cell_styles.then(|| "0".to_string()));
        for name in [
            "applyNumberFormat",
            "applyFont",
            "applyFill",
            "applyBorder",
            "applyAlignment",
            "applyProtection",
        ] {
            format.set(name, flag(name != "applyFont" || has_own_font));
        }
        self.add_format(&format)
    }

    /// The part with the new entries, or `None` when there are none.
    pub(super) fn finish(self) -> OmResult<Option<Vec<u8>>> {
        let containers = [
            ("numFmts", &self.number_formats),
            ("fonts", &self.fonts),
            ("fills", &self.fills),
            ("borders", &self.borders),
            ("cellXfs", &self.formats),
            ("dxfs", &self.differential),
        ];
        if containers
            .iter()
            .all(|(_, container)| container.added().is_empty())
        {
            return Ok(None);
        }
        let root = parse_root(self.xml, |_| true)?.ok_or_else(node_error)?;
        let mut xml = self.xml.to_vec();
        if root.open == root.span {
            // `<styleSheet/>` has no inside to add to.
            let name = root_name(&self.xml[root.open.clone()]);
            let mut open = self.xml[root.open.start..root.open.end - 2].to_vec();
            open.extend(format!("></{name}>").bytes());
            xml = replace_spans(self.xml, vec![(root.span.clone(), open)]);
            return finish_containers(&xml, &self.prefix, &containers).map(Some);
        }
        let output = finish_containers(&xml, &self.prefix, &containers)?;
        if self.xml.windows(3).any(|bytes| bytes == b"mc:") {
            ensure_prefixes_are_declared(&output)?;
        }
        Ok(Some(output))
    }
}

const NUMBER_FORMAT_ID: &[u8] = b"numFmtId";

fn root_name(tag: &[u8]) -> String {
    let name = tag[1..]
        .iter()
        .take_while(|byte| !byte.is_ascii_whitespace() && !matches!(byte, b'/' | b'>'))
        .copied()
        .collect::<Vec<_>>();
    String::from_utf8_lossy(&name).into_owned()
}

fn finish_containers(
    xml: &[u8],
    prefix: &str,
    containers: &[(&str, &Container)],
) -> OmResult<Vec<u8>> {
    let root = parse_root(xml, |_| true)?.ok_or_else(node_error)?;
    let mut edits = Vec::<(Range<usize>, Vec<u8>)>::new();
    for (name, container) in containers {
        let added = container.added();
        if added.is_empty() {
            continue;
        }
        let count = [("count", Some(container.entries.len().to_string()))];
        match root.child(name.as_bytes()) {
            Some(element) if element.open != element.span => {
                let open = &xml[element.open.clone()];
                edits.push((element.open.clone(), with_attributes(open, &count)?));
                let end = element
                    .children
                    .last()
                    .map_or_else(|| element.open.end, |last| last.span.end);
                edits.push((end..end, added.concat()));
            }
            element => {
                let new = format!("<{prefix}{name}/>");
                let (span, tag) = match element {
                    Some(element) => (element.span.clone(), &xml[element.span.clone()]),
                    None => {
                        let place = new_container_place(&root, name);
                        (place..place, new.as_bytes())
                    }
                };
                let mut content = with_attributes(tag, &count)?;
                content.truncate(content.len() - 2);
                content.push(b'>');
                content.extend(added.concat());
                content.extend(format!("</{prefix}{name}>").bytes());
                edits.push((span, content));
            }
        }
    }
    Ok(replace_spans(xml, edits))
}

/// The end of the last container that comes before one of that name.
fn new_container_place(root: &Element, name: &str) -> usize {
    let before = CONTAINERS
        .iter()
        .take_while(|container| **container != name)
        .collect::<Vec<_>>();
    root.children
        .iter()
        .filter(|child| {
            before
                .iter()
                .any(|container| container.as_bytes() == child.local_name)
        })
        .map(|child| child.span.end)
        .max()
        .unwrap_or(root.open.end)
}

/// An entry that came out of an `mc:AlternateContent` may use a prefix that only it declared.
fn ensure_prefixes_are_declared(xml: &[u8]) -> OmResult<()> {
    let mut reader = NsReader::from_reader(xml);
    loop {
        match reader.read_resolved_event().map_err(xml_error)? {
            (ResolveResult::Unknown(_), _) => {
                return Err(OmError::unsupported(
                    "a format inside an alternative cannot be changed outside it",
                ));
            }
            (_, Event::Eof) => return Ok(()),
            _ => {}
        }
    }
}

fn change_font(node: &mut Node, prefix: &str, old: &CellFont, new: &CellFont) {
    let mut set = |name: &str, value: Option<Option<String>>| match value {
        Some(value) => node
            .child_mut(prefix, name, &FONT_CHILDREN)
            .set("val", value),
        None => node.remove_child(name),
    };
    if new.bold != old.bold {
        set("b", new.bold.then_some(None));
    }
    if new.italic != old.italic {
        set("i", new.italic.then_some(None));
    }
    if new.strikethrough != old.strikethrough {
        set("strike", new.strikethrough.then_some(None));
    }
    if new.underline != old.underline {
        let underline = new.underline.as_deref();
        set(
            "u",
            underline.map(|value| (value != "single").then(|| escaped(value))),
        );
    }
    if new.vertical_align != old.vertical_align {
        set(
            "vertAlign",
            new.vertical_align
                .as_deref()
                .map(|value| Some(escaped(value))),
        );
    }
    if new.size != old.size {
        set("sz", new.size.map(|size| Some(size.to_string())));
    }
    if new.name != old.name {
        set("name", new.name.as_deref().map(|name| Some(escaped(name))));
        // These describe the old font. A font of the theme would come back with its scheme.
        for name in ["family", "charset", "scheme"] {
            set(name, None);
        }
    }
    if new.color != old.color {
        match &new.color {
            Some(color) => {
                node.child_mut(prefix, "color", &FONT_CHILDREN).attributes =
                    color_attributes(color);
            }
            None => node.remove_child("color"),
        }
    }
}

fn color_node(prefix: &str, name: &str, color: &StyleColor) -> Content {
    let mut node = Node::new(format!("{prefix}{name}"));
    node.attributes = color_attributes(color);
    Content::Node(node)
}

fn fill_node(prefix: &str, fill: &CellFill, old: Node) -> Node {
    let mut pattern_node = Node::new(format!("{prefix}patternFill"));
    match fill {
        CellFill::None => pattern_node.set("patternType", Some("none".to_string())),
        CellFill::Pattern {
            pattern,
            foreground,
            background,
        } => {
            pattern_node.set("patternType", Some(escaped(pattern)));
            for (name, color) in [("fgColor", foreground), ("bgColor", background)] {
                pattern_node
                    .content
                    .extend(color.as_ref().map(|color| color_node(prefix, name, color)));
            }
        }
        // Only a fill that is one already can be a gradient.
        CellFill::Gradient { .. } => return old,
    }
    let mut node = Node::new(format!("{prefix}fill"));
    node.content.push(Content::Node(pattern_node));
    node
}

fn change_borders(node: &mut Node, prefix: &str, old: &CellBorders, new: &CellBorders) {
    let mut set = |names: [&str; 2], old: &Option<BorderLine>, new: &Option<BorderLine>| {
        if old == new {
            return;
        }
        let name = names
            .into_iter()
            .find(|name| node.child_place(name).is_some())
            .unwrap_or(names[0]);
        let child = node.child_mut(prefix, name, &BORDER_CHILDREN);
        child.set("style", new.as_ref().map(|line| escaped(&line.style)));
        child.content.clear();
        if let Some(BorderLine {
            color: Some(color), ..
        }) = new
        {
            child.content.push(color_node(prefix, "color", color));
        }
    };
    set(["left", "start"], &old.left, &new.left);
    set(["right", "end"], &old.right, &new.right);
    set(["top", "top"], &old.top, &new.top);
    set(["bottom", "bottom"], &old.bottom, &new.bottom);
    set(["diagonal", "diagonal"], &old.diagonal, &new.diagonal);
    if new.diagonal_up != old.diagonal_up {
        node.set("diagonalUp", flag(new.diagonal_up));
    }
    if new.diagonal_down != old.diagonal_down {
        node.set("diagonalDown", flag(new.diagonal_down));
    }
}

fn change_alignment(node: &mut Node, old: &CellAlignment, new: &CellAlignment) {
    if new.horizontal != old.horizontal {
        node.set("horizontal", new.horizontal.as_deref().map(escaped));
    }
    if new.vertical != old.vertical {
        node.set("vertical", new.vertical.as_deref().map(escaped));
    }
    if new.rotation != old.rotation {
        node.set("textRotation", number(new.rotation));
    }
    if new.wrap != old.wrap {
        node.set("wrapText", flag(new.wrap));
    }
    if new.shrink != old.shrink {
        node.set("shrinkToFit", flag(new.shrink));
    }
    if new.indent != old.indent {
        node.set("indent", number(new.indent));
    }
    if new.reading_order != old.reading_order {
        node.set("readingOrder", number(new.reading_order));
    }
}

/// Spells out palette colors where the other workbook has its own palette.
fn make_colors_portable(node: &mut Node, colors: &WorkbookColors) {
    if matches!(local_name(&node.name), "color" | "fgColor" | "bgColor") {
        let attributes = node.attributes.iter().cloned().collect();
        if let Some(color) = super::color(&attributes) {
            let portable = colors.portable(&color);
            if portable != color {
                node.attributes = color_attributes(&portable);
            }
        }
    }
    for content in &mut node.content {
        if let Content::Node(node) = content {
            make_colors_portable(node, colors);
        }
    }
}

const DIFFERENTIAL_CHILDREN: [&str; 7] = [
    "font",
    "numFmt",
    "fill",
    "alignment",
    "border",
    "protection",
    "extLst",
];

impl StylesheetEditor<'_> {
    /// The number of the differential format that a change makes of this one, or `None` when it
    /// says nothing any more.
    pub(super) fn derive_differential(
        &mut self,
        format: Option<u32>,
        change: &dyn Fn(&mut DifferentialFormat),
    ) -> OmResult<Option<u32>> {
        let prefix = self.prefix.clone();
        let entry = format.and_then(|id| self.differential.entries.get(id as usize));
        let mut node = match entry {
            Some(entry) => Node::parse(entry)?,
            None => Node::new(format!("{prefix}dxf")),
        };
        self.change_differential(&mut node, &prefix, change)?;
        self.add_differential(&node)
    }

    fn add_differential(&mut self, node: &Node) -> OmResult<Option<u32>> {
        if node.content.is_empty() {
            return Ok(None);
        }
        // Some readers pass over a stylesheet without a cell format.
        if self.formats.entries.is_empty() {
            self.add_default_parts();
            self.formats
                .fill_to(self.formats.defaults.len(), &self.prefix);
        }
        let id = self.differential.find_or_add(node, &self.prefix)?;
        Ok(Some(id as u32))
    }

    /// The number of the format that a filter or a sort order looks for a color with. Excel states
    /// the color in the foreground, and in the background another one or the same again.
    pub(super) fn sought_format(&mut self, color: SoughtColor) -> OmResult<Option<u32>> {
        let prefix = self.prefix.clone();
        let mut pattern = Node::new(format!("{prefix}patternFill"));
        match color {
            SoughtColor::None => pattern.set("patternType", Some("none".to_string())),
            SoughtColor::Rgb(rgb) => {
                let color = StyleColor::rgb(rgb);
                pattern.set("patternType", Some("solid".to_string()));
                pattern
                    .content
                    .extend(["fgColor", "bgColor"].map(|name| color_node(&prefix, name, &color)));
            }
        }
        let mut fill = Node::new(format!("{prefix}fill"));
        fill.content.push(Content::Node(pattern));
        let mut format = Node::new(format!("{prefix}dxf"));
        format.content.push(Content::Node(fill));
        self.add_differential(&format)
    }

    pub(super) fn change_differential(
        &mut self,
        node: &mut Node,
        prefix: &str,
        change: &dyn Fn(&mut DifferentialFormat),
    ) -> OmResult<()> {
        let old = DifferentialFormat::of(node);
        let mut new = old.clone();
        change(&mut new);
        if new.font != old.font {
            let child = node.child_mut(prefix, "font", &DIFFERENTIAL_CHILDREN);
            change_differential_font(child, prefix, &old.font, &new.font);
        }
        if new.number_format != old.number_format {
            node.remove_child("numFmt");
            if let Some(code) = &new.number_format {
                let id = self.number_of_code(code);
                let child = node.child_mut(prefix, "numFmt", &DIFFERENTIAL_CHILDREN);
                child.set("numFmtId", Some(id.to_string()));
                child.set("formatCode", Some(escaped(code)));
            }
        }
        if new.fill != old.fill {
            match &new.fill {
                None => node.remove_child("fill"),
                Some(fill) => {
                    let child = node.child_mut(prefix, "fill", &DIFFERENTIAL_CHILDREN);
                    *child = differential_fill(prefix, fill, child.clone());
                }
            }
        }
        if new.borders != old.borders {
            let child = node.child_mut(prefix, "border", &DIFFERENTIAL_CHILDREN);
            change_borders(child, prefix, &old.borders, &new.borders);
        }
        for name in ["font", "border"] {
            let is_empty = node.child(name).is_some_and(|child| {
                child.attributes.is_empty()
                    && child.content.iter().all(|content| {
                        matches!(content, Content::Node(line)
                            if name == "border" && line.attributes.is_empty() && line.content.is_empty())
                    })
            });
            if is_empty {
                node.remove_child(name);
            }
        }
        Ok(())
    }

    /// The number of a code that a differential format states with it.
    fn number_of_code(&mut self, code: &str) -> u64 {
        let known = self
            .summary
            .custom_num_fmts
            .iter()
            .find(|(_, known)| *known == code)
            .map(|(id, _)| *id)
            .or_else(|| self.new_codes.get(code).copied());
        known.unwrap_or_else(|| {
            let id = self.next_code;
            self.next_code += 1;
            id
        })
    }

    /// The number of a differential format like one of another stylesheet.
    pub(super) fn import_differential(
        &mut self,
        source: &StylesheetEditor<'_>,
        colors: &WorkbookColors,
        format: u32,
    ) -> OmResult<Option<u32>> {
        let Some(entry) = source.differential.entries.get(format as usize) else {
            return Ok(None);
        };
        let mut node = Node::parse(entry)?
            .with_prefix(&source.prefix, &self.prefix)
            .ok_or_else(node_error)?;
        make_colors_portable(&mut node, colors);
        if let Some(code) = DifferentialFormat::of(&node).number_format {
            let id = self.number_of_code(&code).to_string();
            node.child_mut("", "numFmt", &DIFFERENTIAL_CHILDREN)
                .set("numFmtId", Some(id));
        }
        self.add_differential(&node)
    }
}

/// What a differential format states between its tags. A prefix that the names have stays.
pub(super) fn inline_content(node: &Node) -> Vec<u8> {
    let mut output = Vec::new();
    for content in &node.content {
        match content {
            Content::Node(node) => node.write(&mut output, false),
            Content::Raw(raw) => output.extend(raw),
        }
    }
    output
}

pub(super) fn inline_node(content: &[u8]) -> OmResult<Node> {
    Node::parse(&[b"<dxf>", content, b"</dxf>"].concat())
}

pub(super) fn portable_inline(content: &[u8], colors: &WorkbookColors) -> OmResult<Vec<u8>> {
    let mut node = inline_node(content)?;
    make_colors_portable(&mut node, colors);
    Ok(inline_content(&node))
}

/// A differential format of a stylesheet as an extension states it.
pub(super) fn stated_inline(xml: &[u8], format: u32) -> OmResult<Option<Vec<u8>>> {
    let xml = with_fallback_content(xml)?;
    let root = parse_root(&xml, |name| name == b"dxfs")?;
    let entry = root
        .as_ref()
        .and_then(|root| root.child(b"dxfs"))
        .and_then(|container| container.children.get(format as usize));
    let Some(entry) = entry else {
        return Ok(None);
    };
    let prefix = String::from_utf8_lossy(&root_element_prefix(&xml)).into_owned();
    let node = Node::parse(&xml[entry.span.clone()])?
        .with_prefix(&prefix, "")
        .ok_or_else(node_error)?;
    Ok(Some(inline_content(&node)))
}

impl DifferentialFormat {
    fn of(node: &Node) -> Self {
        let text = |value: &str| {
            quick_xml::escape::unescape(value).map_or_else(|_| value.to_string(), Into::into)
        };
        let stated = |node: &Node, name: &str| node.attribute(name).map(text);
        let color = |node: Option<&Node>| {
            let node = node?;
            super::colors::stated_color(|name| node.attribute(name))
        };
        let mut format = Self::default();
        if let Some(font) = node.child("font") {
            let is_on = |name: &str| {
                let child = font.child(name)?;
                Some(
                    child
                        .attribute("val")
                        .is_none_or(|value| matches!(value, "1" | "true")),
                )
            };
            let value = |name: &str| stated(font.child(name)?, "val");
            format.font = DifferentialFont {
                name: value("name"),
                size: value("sz").and_then(|size| size.trim().parse().ok()),
                bold: is_on("b"),
                italic: is_on("i"),
                strikethrough: is_on("strike"),
                underline: font
                    .child("u")
                    .map(|line| stated(line, "val").unwrap_or_else(|| "single".to_string())),
                vertical_align: value("vertAlign"),
                color: color(font.child("color")),
            };
        }
        format.number_format = node
            .child("numFmt")
            .and_then(|number| stated(number, "formatCode"));
        if let Some(fill) = node.child("fill") {
            format.fill = match (fill.child("patternFill"), fill.child("gradientFill")) {
                (Some(pattern), _) => {
                    let (foreground, background) = (
                        color(pattern.child("fgColor")),
                        color(pattern.child("bgColor")),
                    );
                    match pattern.attribute("patternType").unwrap_or("solid") {
                        "none" => Some(CellFill::None),
                        // Unlike that of a cell, a solid fill has the background color.
                        "solid" => background.or(foreground).map(|color| CellFill::Pattern {
                            pattern: "solid".to_string(),
                            foreground: Some(color),
                            background: None,
                        }),
                        pattern => Some(CellFill::Pattern {
                            pattern: text(pattern),
                            foreground,
                            background,
                        }),
                    }
                }
                (None, Some(gradient)) => Some(CellFill::Gradient {
                    rectangular: gradient.attribute("type") == Some("path"),
                }),
                (None, None) => None,
            };
        }
        if let Some(border) = node.child("border") {
            let line = |names: [&str; 2]| {
                let line = names.iter().find_map(|name| border.child(name))?;
                let style = stated(line, "style").filter(|style| style != "none")?;
                Some(BorderLine {
                    style,
                    color: color(line.child("color")),
                })
            };
            let is_on = |name: &str| {
                border
                    .attribute(name)
                    .is_some_and(|value| matches!(value, "1" | "true"))
            };
            format.borders = CellBorders {
                left: line(["left", "start"]),
                right: line(["right", "end"]),
                top: line(["top", "top"]),
                bottom: line(["bottom", "bottom"]),
                diagonal: line(["diagonal", "diagonal"]),
                diagonal_up: is_on("diagonalUp"),
                diagonal_down: is_on("diagonalDown"),
            };
        }
        format
    }
}

/// The differential formats of a stylesheet.
pub(crate) fn read_differential_formats(xml: &[u8]) -> OmResult<Vec<DifferentialFormat>> {
    let root = parse_root(xml, |name| name == b"dxfs")?;
    let Some(container) = root.as_ref().and_then(|root| root.child(b"dxfs")) else {
        return Ok(Vec::new());
    };
    container
        .children
        .iter()
        .map(|entry| {
            Ok(DifferentialFormat::of(&Node::parse(
                &xml[entry.span.clone()],
            )?))
        })
        .collect()
}

fn change_differential_font(
    node: &mut Node,
    prefix: &str,
    old: &DifferentialFont,
    new: &DifferentialFont,
) {
    let mut set = |name: &str, value: Option<Option<String>>| match value {
        Some(value) => node
            .child_mut(prefix, name, &FONT_CHILDREN)
            .set("val", value),
        None => node.remove_child(name),
    };
    for (name, old, new) in [
        ("b", old.bold, new.bold),
        ("i", old.italic, new.italic),
        ("strike", old.strikethrough, new.strikethrough),
    ] {
        if new != old {
            set(name, new.map(|on| (!on).then(|| "0".to_string())));
        }
    }
    if new.underline != old.underline {
        let underline = new.underline.as_deref();
        set(
            "u",
            underline.map(|value| (value != "single").then(|| escaped(value))),
        );
    }
    if new.color != old.color {
        match &new.color {
            Some(color) => {
                node.child_mut(prefix, "color", &FONT_CHILDREN).attributes =
                    color_attributes(color);
            }
            None => node.remove_child("color"),
        }
    }
}

fn differential_fill(prefix: &str, fill: &CellFill, old: Node) -> Node {
    match fill {
        CellFill::Pattern {
            pattern,
            foreground,
            ..
        } if pattern == "solid" => {
            let mut pattern_node = Node::new(format!("{prefix}patternFill"));
            pattern_node.content.extend(
                foreground
                    .as_ref()
                    .map(|color| color_node(prefix, "bgColor", color)),
            );
            let mut node = Node::new(format!("{prefix}fill"));
            node.content.push(Content::Node(pattern_node));
            node
        }
        _ => fill_node(prefix, fill, old),
    }
}

#[cfg(test)]
mod tests;
