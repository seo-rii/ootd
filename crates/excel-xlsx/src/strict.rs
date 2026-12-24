//! Strict workbooks are handled as Transitional ones.
//!
//! A Strict package has other names for the namespaces and relationship types of Office Open XML,
//! and may write a percentage of DrawingML as `75%` instead of `75000`. Both are translated when a
//! package is read, so that everything else knows one dialect only, and back when it is saved.
//! Parts that did not change get back the bytes that they were read from.

use super::dialect::{
    OoxmlDialect, STRICT_MAIN_CONTENT_TYPE, TRANSITIONAL_DRAWINGML_NAMESPACE,
    TRANSITIONAL_SPREADSHEETML_NAMESPACE, XLSX_MAIN_CONTENT_TYPE,
    validate_known_relationship_dialect,
};
use super::xml_tree::{parse_node, replace_spans, with_attributes};
use super::{LoadedXlsxWorkbook, discover_workbook_main_document};
use memchr::{memchr, memmem, memrchr2};
use office_common::{OmError, OmResult, SharedBytes};
use office_opc::OpcPackage;
use quick_xml::NsReader;
use quick_xml::events::Event;
use quick_xml::name::ResolveResult;
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

const STRICT_BASE: &str = "http://purl.oclc.org/ooxml/";
const TRANSITIONAL_BASE: &str = "http://schemas.openxmlformats.org/";
const TRANSITIONAL_CHART_NAMESPACE: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const CONTENT_TYPES: &str = "[Content_Types].xml";

/// What the names of both dialects start with after their base.
const FAMILIES: [&str; 6] = [
    "drawingml",
    "officeDocument",
    "presentationml",
    "schemaLibrary",
    "spreadsheetml",
    "wordprocessingml",
];

/// Last segments that are spelled in another way, Transitional and Strict.
const SPELLINGS: [(&str, &str); 2] = [
    ("extended-properties", "extendedProperties"),
    ("custom-properties", "customProperties"),
];

/// Names that Strict does not have. Excel writes the relationship type of VML as it is.
const TRANSITIONAL_ONLY: [&str; 4] = [
    "drawingml/2006/compatibility",
    "officeDocument/2006/relationships/attachedToolbars",
    "officeDocument/2006/relationships/dialogsheet",
    "officeDocument/2006/relationships/vmlDrawing",
];

/// The elements of DrawingML with attributes that are percentages.
const DRAWING_PERCENTAGES: [(&str, &[&str]); 47] = [
    ("alpha", &["val"]),
    ("alphaBiLevel", &["thresh"]),
    ("alphaMod", &["val"]),
    ("alphaModFix", &["amt"]),
    ("alphaOff", &["val"]),
    ("alphaRepl", &["a"]),
    ("biLevel", &["thresh"]),
    ("blue", &["val"]),
    ("blueMod", &["val"]),
    ("blueOff", &["val"]),
    ("buSzPct", &["val"]),
    ("camera", &["zoom"]),
    ("defRPr", &["baseline"]),
    ("ds", &["d", "sp"]),
    ("endParaRPr", &["baseline"]),
    ("fillRect", &["b", "l", "r", "t"]),
    ("fillToRect", &["b", "l", "r", "t"]),
    ("green", &["val"]),
    ("greenMod", &["val"]),
    ("greenOff", &["val"]),
    ("gs", &["pos"]),
    ("hsl", &["lum", "sat"]),
    ("hslClr", &["lum", "sat"]),
    ("hueMod", &["val"]),
    ("lum", &["bright", "contrast", "val"]),
    ("lumMod", &["val"]),
    ("lumOff", &["val"]),
    ("miter", &["lim"]),
    ("normAutofit", &["fontScale", "lnSpcReduction"]),
    ("outerShdw", &["sx", "sy"]),
    ("rPr", &["baseline"]),
    ("red", &["val"]),
    ("redMod", &["val"]),
    ("redOff", &["val"]),
    (
        "reflection",
        &["endA", "endPos", "stA", "stPos", "sx", "sy"],
    ),
    ("relOff", &["tx", "ty"]),
    ("sat", &["val"]),
    ("satMod", &["val"]),
    ("satOff", &["val"]),
    ("scrgbClr", &["b", "g", "r"]),
    ("shade", &["val"]),
    ("spcPct", &["val"]),
    ("srcRect", &["b", "l", "r", "t"]),
    ("tile", &["sx", "sy"]),
    ("tileRect", &["b", "l", "r", "t"]),
    ("tint", &["amt", "val"]),
    ("xfrm", &["sx", "sy"]),
];

/// The elements of a chart whose `val` is a percentage. It counts whole percents.
const CHART_PERCENTAGES: [&str; 10] = [
    "bubbleScale",
    "depthPercent",
    "gapDepth",
    "gapWidth",
    "hPercent",
    "holeSize",
    "lblOffset",
    "overlap",
    "secondPieSize",
    "thickness",
];

/// How a Strict package was written.
#[derive(Debug, Clone, Default)]
pub(crate) struct StrictSource {
    parts: BTreeMap<String, StrictPart>,
    /// The workbook has the content type of the standard, and not the one that Excel writes.
    has_own_content_type: bool,
}

/// A part that the translation changed.
#[derive(Debug, Clone)]
struct StrictPart {
    source: SharedBytes,
    translated: SharedBytes,
    spelling: Spelling,
}

/// What a part writes in another way than Excel does.
#[derive(Debug, Clone, Default)]
struct Spelling {
    /// Names that it has in their Transitional form.
    transitional_names: BTreeSet<String>,
    /// Excel 2010 writes the numbers of the Transitional dialect into Strict drawings.
    has_plain_drawing_percentages: bool,
    has_chart_percent_signs: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Percentage {
    Drawing,
    Chart,
}

impl Percentage {
    /// The Transitional number of `75%`, if it is a whole one.
    fn number(self, text: &str) -> Option<String> {
        let digits = text.strip_suffix('%')?;
        let (sign, digits) = match digits.strip_prefix('-') {
            Some(digits) => ("-", digits),
            None => ("", digits),
        };
        let (whole, fraction) = digits.split_once('.').unwrap_or((digits, ""));
        let fraction = fraction.trim_end_matches('0');
        let places = match self {
            Self::Drawing => 3,
            Self::Chart => 0,
        };
        let is_number = |text: &str| text.bytes().all(|byte| byte.is_ascii_digit());
        if whole.is_empty() || !is_number(whole) || !is_number(fraction) || fraction.len() > places
        {
            return None;
        }
        let number = format!("{whole}{fraction:0<places$}");
        match number.trim_start_matches('0') {
            "" => Some("0".to_string()),
            number => Some(format!("{sign}{number}")),
        }
    }

    /// `75%` for a Transitional number.
    fn with_sign(self, number: &str) -> Option<String> {
        let number = number.parse::<i64>().ok()?;
        let Self::Drawing = self else {
            return Some(format!("{number}%"));
        };
        let sign = if number < 0 { "-" } else { "" };
        let (whole, fraction) = (number.unsigned_abs() / 1000, number.unsigned_abs() % 1000);
        let fraction = format!(".{fraction:03}");
        let fraction = fraction.trim_end_matches('0').trim_end_matches('.');
        Some(format!("{sign}{whole}{fraction}%"))
    }
}

/// The Transitional form of a Strict name.
fn transitional_name(name: &str) -> Option<String> {
    let (family, rest) = name.strip_prefix(STRICT_BASE)?.split_once('/')?;
    if !FAMILIES.contains(&family) || rest.is_empty() {
        return None;
    }
    let respelled = SPELLINGS
        .iter()
        .find_map(|(transitional, strict)| Some((rest.strip_suffix(strict)?, *transitional)))
        .filter(|(parent, _)| matches!(*parent, "" | "relationships/"));
    let (parent, last) = respelled.unwrap_or((rest, ""));
    Some(format!("{TRANSITIONAL_BASE}{family}/2006/{parent}{last}"))
}

/// The Strict form of a Transitional name, if there is one.
fn strict_name(name: &str) -> Option<String> {
    let path = name.strip_prefix(TRANSITIONAL_BASE)?;
    let (family, rest) = path.split_once("/2006/")?;
    if !FAMILIES.contains(&family) || rest.is_empty() || TRANSITIONAL_ONLY.contains(&path) {
        return None;
    }
    let respelled = SPELLINGS
        .iter()
        .find_map(|(transitional, strict)| Some((rest.strip_suffix(transitional)?, *strict)))
        .filter(|(parent, _)| matches!(*parent, "" | "relationships/"));
    let (parent, last) = respelled.unwrap_or((rest, ""));
    Some(format!("{STRICT_BASE}{family}/{parent}{last}"))
}

/// The names that begin with `base`, and where they are: namespace declarations, types of
/// relationships, and the `uri` of graphic data. The same text in a cell or as the target of a
/// link is none.
fn names<'a>(xml: &'a [u8], base: &str) -> Vec<(Range<usize>, &'a str)> {
    let name_at = |start: usize| {
        let (before, quote) = xml[..start].split_last_chunk::<1>()?;
        if !matches!(quote, b"\"" | b"'") {
            return None;
        }
        let tag = memrchr2(b'<', b'>', before).filter(|place| before[*place] == b'<')?;
        let before = before[tag..].trim_ascii_end().strip_suffix(b"=")?;
        let attribute = before
            .trim_ascii_end()
            .rsplit(u8::is_ascii_whitespace)
            .next()?;
        let names_something =
            matches!(attribute, b"xmlns" | b"Type" | b"uri") || attribute.starts_with(b"xmlns:");
        let end = start + memchr(quote[0], &xml[start..])?;
        let name = std::str::from_utf8(&xml[start..end]).ok()?;
        names_something.then_some((start..end, name))
    };
    memmem::find_iter(xml, base).filter_map(name_at).collect()
}

/// The percentages of a part, and where they are. A part that cannot be read has none.
fn percentages(xml: &[u8]) -> Vec<(Percentage, Range<usize>, &str)> {
    let has = |namespace: &str| memmem::find(xml, namespace.as_bytes()).is_some();
    let mut found = Vec::new();
    if !has(TRANSITIONAL_DRAWINGML_NAMESPACE) && !has(TRANSITIONAL_CHART_NAMESPACE) {
        return found;
    }
    let mut reader = NsReader::from_reader(xml);
    loop {
        let start = usize::try_from(reader.buffer_position()).unwrap_or(xml.len());
        let (namespace, element) = match reader.read_resolved_event() {
            Ok((ResolveResult::Bound(name), Event::Start(element) | Event::Empty(element))) => {
                (name, element)
            }
            Ok((_, Event::Eof)) => return found,
            Ok(_) => continue,
            Err(_) => return Vec::new(),
        };
        let local_name = element.local_name();
        let is_called = |name: &&str| name.as_bytes() == local_name.as_ref();
        let (kind, names) = if namespace.as_ref() == TRANSITIONAL_DRAWINGML_NAMESPACE.as_bytes() {
            let known = DRAWING_PERCENTAGES.iter().find(|(name, _)| is_called(name));
            (Percentage::Drawing, known.map_or(&[][..], |known| known.1))
        } else if namespace.as_ref() == TRANSITIONAL_CHART_NAMESPACE.as_bytes()
            && CHART_PERCENTAGES.iter().any(is_called)
        {
            (Percentage::Chart, &["val"][..])
        } else {
            continue;
        };
        for attribute in element.attributes().flatten() {
            let name = attribute.key.as_ref();
            if names.iter().any(|known| known.as_bytes() == name) {
                // The value is a piece of the tag, whose name begins one byte after `start`.
                let offset = attribute.value.as_ptr().addr() - element.as_ptr().addr();
                let place = start + 1 + offset..start + 1 + offset + attribute.value.len();
                if let Some(Ok(text)) = xml.get(place.clone()).map(std::str::from_utf8) {
                    found.push((kind, place, text));
                }
            }
        }
    }
}

/// Translates a part, or `None` if it is the same in both dialects.
fn part_to_transitional(xml: &[u8]) -> Option<(Vec<u8>, Spelling)> {
    let edits = names(xml, STRICT_BASE)
        .into_iter()
        .filter_map(|(place, name)| Some((place, transitional_name(name)?.into_bytes())))
        .collect::<Vec<_>>();
    if edits.is_empty() {
        return None;
    }
    let mut spelling = Spelling {
        transitional_names: names(xml, TRANSITIONAL_BASE)
            .into_iter()
            .filter(|(_, name)| strict_name(name).is_some())
            .map(|(_, name)| name.to_string())
            .collect(),
        ..Spelling::default()
    };
    let xml = replace_spans(xml, edits);
    let mut edits = Vec::new();
    for (kind, place, text) in percentages(&xml) {
        match (kind, kind.number(text)) {
            (Percentage::Drawing, None) if !matches!(text, "0") => {
                spelling.has_plain_drawing_percentages |= !text.ends_with('%');
            }
            (_, None) => {}
            (kind, Some(number)) => {
                spelling.has_chart_percent_signs |= kind == Percentage::Chart;
                edits.push((place, number.into_bytes()));
            }
        }
    }
    let xml = replace_spans(&xml, edits);
    Some((xml, spelling))
}

fn part_to_strict(xml: &[u8], spelling: &Spelling) -> Option<Vec<u8>> {
    let edits = percentages(xml)
        .into_iter()
        .filter(|(kind, _, _)| match kind {
            Percentage::Drawing => !spelling.has_plain_drawing_percentages,
            Percentage::Chart => spelling.has_chart_percent_signs,
        })
        .filter_map(|(kind, place, text)| Some((place, kind.with_sign(text)?.into_bytes())))
        .collect::<Vec<_>>();
    let signed = (!edits.is_empty()).then(|| replace_spans(xml, edits));
    let edits = names(signed.as_deref().unwrap_or(xml), TRANSITIONAL_BASE)
        .into_iter()
        .filter(|(_, name)| !spelling.transitional_names.contains(*name))
        .filter_map(|(place, name)| Some((place, strict_name(name)?.into_bytes())))
        .collect::<Vec<_>>();
    if edits.is_empty() {
        return signed;
    }
    Some(replace_spans(signed.as_deref().unwrap_or(xml), edits))
}

/// The first place of `text`, replaced.
fn replaced(bytes: &[u8], text: &str, replacement: &str) -> Option<Vec<u8>> {
    let start = memmem::find(bytes, text.as_bytes())?;
    let edit = (start..start + text.len(), replacement.as_bytes().to_vec());
    Some(replace_spans(bytes, vec![edit]))
}

impl LoadedXlsxWorkbook {
    /// Has the workbook saved in the Transitional dialect from now on.
    pub fn leave_strict_dialect(&mut self) -> OmResult<()> {
        if self.strict_source.take().is_none() {
            return Ok(());
        }
        let main_part = discover_workbook_main_document(&self.package)?.part_uri;
        let part = self.package.part(&main_part);
        let xml = part.map(|part| part.bytes.clone()).unwrap_or_default();
        let root = parse_node(&xml, None)?;
        let properties = root.child("workbookPr");
        // What only the schema of the Strict dialect knows.
        let known = [
            (Some(&root), "conformance"),
            (properties, "dateCompatibility"),
        ];
        let mut edits = Vec::new();
        for (node, name) in known {
            if let Some(node) = node.filter(|node| node.attribute(name).is_some()) {
                let tag = with_attributes(&xml[node.open.clone()], &[(name, None)])?;
                edits.push((node.open.clone(), tag));
            }
        }
        self.package
            .replace_part_bytes(&main_part, replace_spans(&xml, edits))?;
        Ok(())
    }
}

fn is_xml(bytes: &[u8]) -> bool {
    bytes.trim_ascii_start().starts_with(b"<")
}

impl StrictSource {
    /// Translates a Strict package to the Transitional dialect.
    pub(crate) fn translate(package: &mut OpcPackage) -> OmResult<Self> {
        let mut strict = Self::default();
        package.update_parts(|part_name, content_type, bytes| {
            let translated = if part_name == CONTENT_TYPES {
                replaced(bytes, STRICT_MAIN_CONTENT_TYPE, XLSX_MAIN_CONTENT_TYPE)
                    .map(|bytes| (bytes, Spelling::default()))
            } else if is_xml(bytes) {
                let transitional = names(bytes, TRANSITIONAL_BASE);
                let transitional = || transitional.iter().map(|(_, name)| *name);
                validate_known_relationship_dialect(
                    OoxmlDialect::Strict,
                    transitional(),
                    part_name,
                )?;
                if transitional().any(|name| name == TRANSITIONAL_SPREADSHEETML_NAMESPACE) {
                    return Err(OmError::parse(format!(
                        "{part_name} is a Transitional part of a Strict workbook"
                    )));
                }
                part_to_transitional(bytes)
            } else {
                None
            };
            if content_type.as_deref() == Some(STRICT_MAIN_CONTENT_TYPE) {
                *content_type = Some(XLSX_MAIN_CONTENT_TYPE.to_string());
                strict.has_own_content_type = true;
            }
            if let Some((translated, spelling)) = translated {
                let source = std::mem::replace(bytes, translated.into());
                let part = StrictPart {
                    source,
                    translated: bytes.clone(),
                    spelling,
                };
                strict.parts.insert(part_name.to_string(), part);
            }
            Ok(())
        })?;
        Ok(strict)
    }

    /// Translates a package back.
    pub(crate) fn restore(&self, package: &mut OpcPackage) -> OmResult<()> {
        package.update_parts(|part_name, content_type, bytes| {
            let known = self.parts.get(part_name);
            if let Some(known) = known.filter(|known| known.translated == *bytes) {
                *bytes = known.source.clone();
            } else if part_name == CONTENT_TYPES {
                if self.has_own_content_type
                    && let Some(translated) =
                        replaced(bytes, XLSX_MAIN_CONTENT_TYPE, STRICT_MAIN_CONTENT_TYPE)
                {
                    *bytes = translated.into();
                }
            } else if is_xml(bytes) {
                let usual = Spelling::default();
                let spelling = known.map_or(&usual, |known| &known.spelling);
                if let Some(translated) = part_to_strict(bytes, spelling) {
                    *bytes = translated.into();
                }
            }
            if self.has_own_content_type && content_type.as_deref() == Some(XLSX_MAIN_CONTENT_TYPE)
            {
                *content_type = Some(STRICT_MAIN_CONTENT_TYPE.to_string());
            }
            Ok(())
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use office_opc::{CompressionMethod, OpcPart};

    const STRICT_OFFICE: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    #[test]
    fn names_have_a_form_in_each_dialect() {
        for (transitional, strict) in [
            ("spreadsheetml/2006/main", "spreadsheetml/main"),
            ("drawingml/2006/chart", "drawingml/chart"),
            (
                "drawingml/2006/spreadsheetDrawing",
                "drawingml/spreadsheetDrawing",
            ),
            (
                "officeDocument/2006/relationships",
                "officeDocument/relationships",
            ),
            (
                "officeDocument/2006/relationships/image",
                "officeDocument/relationships/image",
            ),
            (
                "officeDocument/2006/docPropsVTypes",
                "officeDocument/docPropsVTypes",
            ),
            (
                "officeDocument/2006/extended-properties",
                "officeDocument/extendedProperties",
            ),
            (
                "officeDocument/2006/relationships/extended-properties",
                "officeDocument/relationships/extendedProperties",
            ),
            (
                "officeDocument/2006/relationships/custom-properties",
                "officeDocument/relationships/customProperties",
            ),
        ] {
            let transitional = format!("{TRANSITIONAL_BASE}{transitional}");
            let strict = format!("{STRICT_BASE}{strict}");
            assert_eq!(strict_name(&transitional).as_ref(), Some(&strict));
            assert_eq!(transitional_name(&strict).as_ref(), Some(&transitional));
        }
        for only in [
            "http://schemas.openxmlformats.org/package/2006/relationships",
            "http://schemas.openxmlformats.org/markup-compatibility/2006",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/dialogsheet",
            "http://schemas.microsoft.com/office/drawing/2014/chart",
        ] {
            assert_eq!(strict_name(only), None);
        }
        assert_eq!(
            transitional_name("http://purl.oclc.org/ooxml/other/main"),
            None
        );
    }

    #[test]
    fn only_names_are_translated() {
        let strict = format!(
            r#"<a xmlns="{STRICT_BASE}spreadsheetml/main" xmlns:r = '{STRICT_OFFICE}' other="{STRICT_OFFICE}" Target="{STRICT_OFFICE}/image" Type="{STRICT_OFFICE}/image">xmlns="{STRICT_OFFICE}" {STRICT_OFFICE}</a>"#
        );
        let (translated, spelling) = part_to_transitional(strict.as_bytes()).expect("translated");
        assert_eq!(
            String::from_utf8_lossy(&translated),
            format!(
                r#"<a xmlns="{TRANSITIONAL_SPREADSHEETML_NAMESPACE}" xmlns:r = '{OFFICE}' other="{STRICT_OFFICE}" Target="{STRICT_OFFICE}/image" Type="{OFFICE}/image">xmlns="{STRICT_OFFICE}" {STRICT_OFFICE}</a>"#
            )
        );
        let back = part_to_strict(&translated, &spelling).expect("translated back");
        assert_eq!(String::from_utf8_lossy(&back), strict);
    }

    #[test]
    fn a_name_that_was_transitional_stays_so() {
        let strict = format!(
            r#"<Relationships><Relationship Id="rId1" Type="{STRICT_OFFICE}/officeDocument"/><Relationship Id="rId2" Type="{OFFICE}/extended-properties"/></Relationships>"#
        );
        let (translated, spelling) = part_to_transitional(strict.as_bytes()).expect("translated");
        let back = part_to_strict(&translated, &spelling).expect("translated back");
        assert_eq!(String::from_utf8_lossy(&back), strict);
    }

    #[test]
    fn percentages_become_numbers_and_come_back() {
        for (kind, strict, number) in [
            (Percentage::Drawing, "75%", "75000"),
            (Percentage::Drawing, "78.431%", "78431"),
            (Percentage::Drawing, "0.5%", "500"),
            (Percentage::Drawing, "-0.5%", "-500"),
            (Percentage::Drawing, "0%", "0"),
            (Percentage::Drawing, "-80%", "-80000"),
            (Percentage::Chart, "150%", "150"),
            (Percentage::Chart, "-25%", "-25"),
        ] {
            assert_eq!(kind.number(strict).as_deref(), Some(number));
            assert_eq!(kind.with_sign(number).as_deref(), Some(strict));
        }
        for text in ["75000", "%", "1.2345%", "1e3%", "--1%", "+1%", "a%", ".5%"] {
            assert_eq!(Percentage::Drawing.number(text), None, "{text}");
        }
        assert_eq!(Percentage::Chart.number("1.5%"), None);
        assert_eq!(Percentage::Drawing.with_sign("75%"), None);
    }

    #[test]
    fn a_part_keeps_its_way_to_write_percentages() {
        let chart = |shade: &str, gap: &str| {
            format!(
                r#"<c:chartSpace xmlns:c="{STRICT_BASE}drawingml/chart" xmlns:a="{STRICT_BASE}drawingml/main"><c:gapWidth val="{gap}"/><c:numFmt formatCode="0%"/><a:schemeClr val="accent1"><a:shade val="{shade}"/></a:schemeClr><a:t>50%</a:t></c:chartSpace>"#
            )
        };
        for (shade, gap) in [("50%", "150"), ("50000", "150"), ("50%", "150%")] {
            let strict = chart(shade, gap);
            let (translated, spelling) =
                part_to_transitional(strict.as_bytes()).expect("translated");
            let text = String::from_utf8_lossy(&translated);
            assert!(text.contains(r#"<a:shade val="50000"/>"#), "{text}");
            assert!(text.contains(r#"<c:gapWidth val="150"/>"#), "{text}");
            assert!(text.contains(r#"formatCode="0%""#) && text.contains("<a:t>50%</a:t>"));
            let back = part_to_strict(&translated, &spelling).expect("translated back");
            assert_eq!(String::from_utf8_lossy(&back), strict);
        }
        // A part that was not in the file is written as Excel writes it.
        let new = format!(
            r#"<c:chartSpace xmlns:c="{TRANSITIONAL_CHART_NAMESPACE}" xmlns:a="{TRANSITIONAL_DRAWINGML_NAMESPACE}"><c:gapWidth val="150"/><c:numFmt formatCode="0%"/><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr><a:t>50%</a:t></c:chartSpace>"#
        );
        let strict = part_to_strict(new.as_bytes(), &Spelling::default()).expect("translated");
        assert_eq!(String::from_utf8_lossy(&strict), chart("50%", "150"));
    }

    #[test]
    fn a_package_comes_back_byte_for_byte() {
        let part = |name: &str, content_type: &str, content: String| OpcPart {
            name: name.to_string(),
            content_type: Some(content_type.to_string()),
            compression: CompressionMethod::Stored,
            bytes: content.into_bytes().into(),
        };
        let sheet = format!(r#"<worksheet xmlns="{STRICT_BASE}spreadsheetml/main"/>"#);
        let source = OpcPackage::try_new(vec![
            part(
                CONTENT_TYPES,
                "application/xml",
                format!(
                    r#"<Types><Override PartName="/xl/workbook.xml" ContentType="{STRICT_MAIN_CONTENT_TYPE}"/></Types>"#
                ),
            ),
            part("xl/workbook.xml", STRICT_MAIN_CONTENT_TYPE, sheet.clone()),
            part("xl/worksheets/sheet1.xml", "application/xml", sheet.clone()),
            part("xl/media/image1.png", "image/png", STRICT_OFFICE.to_string()),
        ])
        .expect("package");
        let mut package = source.clone();
        let strict = StrictSource::translate(&mut package).expect("translate");
        let workbook = package.part("xl/workbook.xml").expect("workbook");
        assert_eq!(
            workbook.content_type.as_deref(),
            Some(XLSX_MAIN_CONTENT_TYPE)
        );
        assert!(names(&workbook.bytes, STRICT_BASE).is_empty());
        let mut restored = package.clone();
        strict.restore(&mut restored).expect("restore");
        assert_eq!(restored, source);

        let changed =
            format!(r#"<worksheet xmlns="{TRANSITIONAL_SPREADSHEETML_NAMESPACE}"> </worksheet>"#);
        package
            .replace_part_bytes("xl/worksheets/sheet1.xml", changed.into_bytes())
            .expect("change");
        strict.restore(&mut package).expect("restore");
        let bytes = &package
            .part("xl/worksheets/sheet1.xml")
            .expect("sheet")
            .bytes;
        assert_eq!(
            String::from_utf8_lossy(bytes),
            format!(r#"<worksheet xmlns="{STRICT_BASE}spreadsheetml/main"> </worksheet>"#)
        );
    }
}
