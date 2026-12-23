//! Reads and writes the data validation of a worksheet, in its own element and among the
//! extensions.

use super::cell_text::{decode_cell_text, encode_attribute_text};
use super::cells::{parse_bounded_a1_rect, rect_reference};
use super::extensions::ExtensionRules;
use super::filters::{Tag, element_xml};
use super::formula_grammar::{file_formula_to_model, model_formula_to_file};
use super::layout_changes::{Child, Edits, child_edit};
use crate::xml_tree::{Node, Space, parse_node, replace_spans, with_attributes};
use excel_model::{
    DataValidation, RuleOperator, ValidationAlert, ValidationKind, ValidationTexts, WorksheetData,
};
use office_common::{OmError, OmResult, Rect};
use quick_xml::escape::partial_escape;
use std::collections::BTreeSet;

/// The elements that come before `dataValidations` in a worksheet.
const BEFORE_VALIDATIONS: [&[u8]; 12] = [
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
];

const KINDS: [(&str, ValidationKind); 7] = [
    ("whole", ValidationKind::Whole),
    ("decimal", ValidationKind::Decimal),
    ("list", ValidationKind::List),
    ("date", ValidationKind::Date),
    ("time", ValidationKind::Time),
    ("textLength", ValidationKind::TextLength),
    ("custom", ValidationKind::Custom),
];

const ALERTS: [(&str, ValidationAlert); 2] = [
    ("warning", ValidationAlert::Warning),
    ("information", ValidationAlert::Information),
];

/// The names of the comparisons, which `between` goes without.
pub(super) const OPERATORS: [(&str, RuleOperator); 8] = [
    ("between", RuleOperator::Between),
    ("notBetween", RuleOperator::NotBetween),
    ("equal", RuleOperator::Equal),
    ("notEqual", RuleOperator::NotEqual),
    ("greaterThan", RuleOperator::Greater),
    ("lessThan", RuleOperator::Less),
    ("greaterThanOrEqual", RuleOperator::GreaterOrEqual),
    ("lessThanOrEqual", RuleOperator::LessOrEqual),
];

/// The names of the input methods, in the order of `XlIMEMode`.
const IME_MODES: [&str; 11] = [
    "noControl",
    "on",
    "off",
    "disabled",
    "hiragana",
    "fullKatakana",
    "halfKatakana",
    "fullAlpha",
    "halfAlpha",
    "fullHangul",
    "halfHangul",
];

pub(super) fn named<T: Copy>(names: &[(&str, T)], name: Option<&str>) -> Option<T> {
    let name = name?;
    names
        .iter()
        .find(|(found, _)| *found == name)
        .map(|(_, value)| *value)
}

pub(super) fn name_of<T: Copy + PartialEq>(
    names: &[(&'static str, T)],
    value: T,
) -> Option<&'static str> {
    names
        .iter()
        .find(|(_, found)| *found == value)
        .map(|(name, _)| *name)
}

/// The ranges of a `sqref`, which must name some.
pub(super) fn parse_ranges(text: &str, part_uri: &str, owner: &str) -> OmResult<Vec<Rect>> {
    let ranges = text
        .split_ascii_whitespace()
        .map(|reference| parse_bounded_a1_rect(reference, part_uri, owner))
        .collect::<OmResult<Vec<_>>>()?;
    if ranges.is_empty() {
        return Err(OmError::parse(format!(
            "{part_uri}: {owner} has an empty sqref range list"
        )));
    }
    Ok(ranges)
}

pub(super) fn ranges_text(ranges: &[Rect]) -> String {
    ranges
        .iter()
        .map(rect_reference)
        .collect::<Vec<_>>()
        .join(" ")
}

/// A formula in the grammar that users type, or `None` for an empty element.
pub(super) fn formula_from_file(text: &str) -> Option<String> {
    let text = text.trim();
    let text = text.strip_prefix('=').unwrap_or(text);
    (!text.is_empty()).then(|| file_formula_to_model(text))
}

/// The XML content of a formula.
pub(super) fn formula_content(formula: &str) -> String {
    partial_escape(model_formula_to_file(formula, "")).into_owned()
}

/// The text of an extension's formula or list of ranges, which is in an element of its own.
pub(super) fn extension_text<'a>(
    node: &'a Node,
    name: &str,
    part_uri: &str,
    owner: &str,
) -> OmResult<Option<&'a str>> {
    let mut values = node
        .children
        .iter()
        .filter(|child| child.is_in(Space::Xm, name));
    let value = values.next();
    if values.next().is_some() {
        return Err(OmError::parse(format!(
            "{part_uri}: {owner} has duplicate xm:{name} values"
        )));
    }
    if value.is_some_and(|value| !value.children.is_empty()) {
        return Err(OmError::parse(format!(
            "{part_uri}: {owner} value contains nested XML"
        )));
    }
    Ok(value.map(|value| value.text.as_str()))
}

/// Reads the validations of a worksheet whose elements are in `root`.
pub(super) fn read_validations(
    root: &Node,
    xml: &[u8],
    part_uri: &str,
) -> OmResult<Vec<DataValidation>> {
    let mut validations = Vec::new();
    for container in &root.children {
        if container.is_in(Space::Main, "dataValidations") {
            for node in &container.children {
                if node.is_in(Space::Main, "dataValidation") {
                    validations.push(parse_validation(node, xml, part_uri, Space::Main)?);
                }
            }
        }
        if !container.is_in(Space::Main, "extLst") {
            continue;
        }
        let containers = container
            .children
            .iter()
            .filter(|extension| extension.is_in(Space::Main, "ext"))
            .flat_map(|extension| &extension.children)
            .filter(|child| child.is_in(Space::X14, "dataValidations"));
        for container in containers {
            let count = validations.len();
            for node in &container.children {
                if node.is_in(Space::X14, "dataValidation") {
                    validations.push(parse_validation(node, xml, part_uri, Space::X14)?);
                }
            }
            if validations.len() == count {
                return Err(OmError::parse(format!(
                    "{part_uri}: worksheet x14:dataValidations has no dataValidation owners"
                )));
            }
        }
    }
    Ok(validations)
}

fn parse_validation(
    node: &Node,
    xml: &[u8],
    part_uri: &str,
    space: Space,
) -> OmResult<DataValidation> {
    let is_extension = space == Space::X14;
    let owner = if is_extension {
        "worksheet x14:dataValidation"
    } else {
        "worksheet dataValidation"
    };
    let ranges = if is_extension {
        extension_text(node, "sqref", part_uri, owner)?.ok_or_else(|| {
            OmError::parse(format!(
                "{part_uri}: {owner} is missing an xm:sqref range list"
            ))
        })?
    } else {
        node.attribute("sqref").ok_or_else(|| {
            OmError::parse(format!(
                "{part_uri}: {owner} is missing an sqref range list"
            ))
        })?
    };
    let ranges = parse_ranges(ranges, part_uri, owner)?;
    let formula = |name: &str| -> OmResult<Option<String>> {
        let Some(formula) = formula_node(node, space, name) else {
            return Ok(None);
        };
        if !is_extension {
            if !formula.children.is_empty() {
                return Err(OmError::parse(format!(
                    "{part_uri}: {owner} formula contains nested XML"
                )));
            }
            return Ok(formula_from_file(&formula.text));
        }
        if formula
            .children
            .iter()
            .any(|child| !child.is_in(Space::Xm, "f"))
        {
            return Err(OmError::parse(format!(
                "{part_uri}: {owner} formula contains a non-xm:f child"
            )));
        }
        let text = extension_text(formula, "f", part_uri, owner)?.ok_or_else(|| {
            OmError::parse(format!(
                "{part_uri}: {owner} formula is missing an xm:f value"
            ))
        })?;
        Ok(formula_from_file(text))
    };
    let text = |name: &str| {
        node.attribute(name)
            .map_or(String::new(), |text| decode_cell_text(text.to_string()))
    };
    let ime_mode = node
        .attribute("imeMode")
        .and_then(|name| IME_MODES.iter().position(|mode| *mode == name));
    Ok(DataValidation {
        ranges,
        kind: named(&KINDS, node.attribute("type")).unwrap_or_default(),
        alert: named(&ALERTS, node.attribute("errorStyle")).unwrap_or_default(),
        operator: named(&OPERATORS, node.attribute("operator")).unwrap_or_default(),
        first: formula("formula1")?,
        second: formula("formula2")?,
        ignores_blank: node.flag("allowBlank", false),
        shows_list: !node.flag("showDropDown", false),
        shows_input: node.flag("showInputMessage", false),
        shows_error: node.flag("showErrorMessage", false),
        texts: ValidationTexts {
            input_title: text("promptTitle"),
            input_message: text("prompt"),
            error_title: text("errorTitle"),
            error_message: text("error"),
        },
        ime_mode: ime_mode.map_or(0, |mode| mode as u8),
        extension: is_extension,
        source: Some(xml[node.span.clone()].to_vec()),
    })
}

/// The element of an operand. Excel states a list whose values have commas or quotes twice: in a
/// way of its own, and as a fallback for others.
fn formula_node<'a>(node: &'a Node, space: Space, name: &str) -> Option<&'a Node> {
    let direct = node.children.iter().find(|child| child.is_in(space, name));
    direct.or_else(|| {
        node.children
            .iter()
            .filter(|child| child.local_name == b"AlternateContent")
            .flat_map(|alternatives| &alternatives.children)
            .filter(|choice| choice.local_name == b"Fallback")
            .flat_map(|fallback| &fallback.children)
            .find(|child| child.is_in(space, name))
    })
}

/// Whether two elements say that they are the same one, as the parts of a rule that was split do.
pub(super) fn is_repeated(tag: &[u8], seen: &mut BTreeSet<Vec<u8>>) -> bool {
    const NAME: &[u8] = b" xr:uid=\"";
    tag.windows(NAME.len())
        .position(|part| part == NAME)
        .and_then(|start| tag[start + NAME.len()..].split(|byte| *byte == b'"').next())
        .is_some_and(|id| !seen.insert(id.to_vec()))
}

/// The element that a validation was read from, with its ranges and formulas as they are now.
fn patched(
    validation: &DataValidation,
    source: &[u8],
    seen: &mut BTreeSet<Vec<u8>>,
) -> OmResult<Option<Vec<u8>>> {
    let node = parse_node(source, None)?;
    let child = |node: &Node, name: &[u8]| {
        node.children
            .iter()
            .find(|child| child.local_name == name)
            .map(|child| (child.open.clone(), child.span.clone(), child.text.clone()))
    };
    let mut edits = Edits::new();
    let mut attributes = Vec::new();
    // Replaces what is between the start and the end tag of an element.
    let mut set_text = |place: Option<(std::ops::Range<usize>, std::ops::Range<usize>, String)>,
                        is_same: &dyn Fn(&str) -> bool,
                        new: String| {
        let Some((open, span, old)) = place else {
            return false;
        };
        if is_same(&old) {
            return true;
        }
        let Some(close) = source[open.end..span.end]
            .iter()
            .rposition(|byte| *byte == b'<')
        else {
            return false;
        };
        edits.push((open.end..open.end + close, new.into_bytes()));
        true
    };
    let ranges = ranges_text(&validation.ranges);
    if validation.extension {
        let is_same = |old: &str| old.split_ascii_whitespace().eq(ranges.split(' '));
        if !set_text(child(&node, b"sqref"), &is_same, ranges.clone()) {
            return Ok(None);
        }
    } else {
        let old = node.attribute("sqref").unwrap_or_default();
        if !old
            .replace('$', "")
            .split_ascii_whitespace()
            .eq(ranges.split(' '))
        {
            attributes.push(("sqref", Some(ranges.clone())));
        }
    }
    for (name, formula) in [
        ("formula1", &validation.first),
        ("formula2", &validation.second),
    ] {
        let Some(formula) = formula else { continue };
        let is_same = |old: &str| formula_from_file(old).as_ref() == Some(formula);
        let direct = node
            .children
            .iter()
            .find(|child| child.local_name == name.as_bytes());
        let place = match direct {
            Some(direct) if validation.extension => child(direct, b"f"),
            Some(_) => child(&node, name.as_bytes()),
            // The two ways to state a list stay when it is the same list.
            None if parse_validation_operand(&node, name).as_ref() == Some(formula) => continue,
            None => None,
        };
        if !set_text(place, &is_same, formula_content(formula)) {
            return Ok(None);
        }
    }
    if is_repeated(&source[node.open.clone()], seen) {
        attributes.push(("xr:uid", None));
    }
    if !attributes.is_empty() {
        edits.push((
            node.open.clone(),
            with_attributes(&source[node.open.clone()], &attributes)?,
        ));
    }
    Ok(Some(replace_spans(source, edits)))
}

fn parse_validation_operand(node: &Node, name: &str) -> Option<String> {
    let alternatives = node
        .children
        .iter()
        .find(|child| child.local_name == b"AlternateContent")?;
    let fallback = alternatives
        .children
        .iter()
        .find(|child| child.local_name == b"Fallback")?;
    let formula = fallback
        .children
        .iter()
        .find(|child| child.local_name == name.as_bytes())?;
    formula_from_file(&formula.text)
}

/// The XML of a validation, with `prefix` for its names.
fn validation_xml(
    validation: &DataValidation,
    prefix: &str,
    seen: &mut BTreeSet<Vec<u8>>,
) -> OmResult<Vec<u8>> {
    if let Some(source) = &validation.source
        && let Some(patched) = patched(validation, source, seen)?
    {
        return Ok(patched);
    }
    let text = |text: &str| (!text.is_empty()).then(|| encode_attribute_text(text));
    let ime_mode = usize::from(validation.ime_mode);
    let ime_mode = IME_MODES.get(ime_mode).filter(|_| ime_mode != 0);
    let operator = Some(validation.operator).filter(|operator| *operator != RuleOperator::Between);
    let ranges = ranges_text(&validation.ranges);
    let tag = Tag::new(prefix, "dataValidation")
        .with_some("type", name_of(&KINDS, validation.kind))
        .with_some("errorStyle", name_of(&ALERTS, validation.alert))
        .with_some("imeMode", ime_mode)
        .with_some(
            "operator",
            operator.and_then(|operator| name_of(&OPERATORS, operator)),
        )
        .with_flag("allowBlank", validation.ignores_blank)
        .with_flag("showDropDown", !validation.shows_list)
        .with_flag("showInputMessage", validation.shows_input)
        .with_flag("showErrorMessage", validation.shows_error)
        .with_some("errorTitle", text(&validation.texts.error_title))
        .with_some("error", text(&validation.texts.error_message))
        .with_some("promptTitle", text(&validation.texts.input_title))
        .with_some("prompt", text(&validation.texts.input_message))
        .with_some("sqref", (!validation.extension).then_some(&ranges));
    let mut content = String::new();
    for (name, formula) in [
        ("formula1", &validation.first),
        ("formula2", &validation.second),
    ] {
        let Some(formula) = formula else { continue };
        let formula = formula_content(formula);
        content += &if validation.extension {
            format!("<{prefix}{name}><xm:f>{formula}</xm:f></{prefix}{name}>")
        } else {
            format!("<{prefix}{name}>{formula}</{prefix}{name}>")
        };
    }
    if validation.extension {
        content += &format!("<xm:sqref>{ranges}</xm:sqref>");
    }
    Ok(tag.around(prefix, "dataValidation", &content).into_bytes())
}

/// Writes the validations of a worksheet where the model changed them, and returns those that go
/// among its extensions.
pub(super) fn write_validations<'a>(
    xml: &[u8],
    children: &[Child],
    worksheet: &'a WorksheetData,
    prefix: &str,
    edits: &mut Edits,
) -> OmResult<Option<ExtensionRules<'a>>> {
    if !worksheet.layout_changes.validations {
        return Ok(None);
    }
    let validations = worksheet.validations();
    let mut seen = BTreeSet::new();
    let mut content = Vec::new();
    let mut count = 0;
    for validation in validations
        .iter()
        .filter(|validation| !validation.extension)
    {
        content.extend(validation_xml(validation, prefix, &mut seen)?);
        count += 1;
    }
    let old = children
        .iter()
        .find(|child| child.local_name == b"dataValidations")
        .map(|child| {
            let xml = &xml[child.span.clone()];
            Ok::<_, OmError>((parse_node(xml, None)?, xml))
        })
        .transpose()?;
    let element = if count == 0 {
        Vec::new()
    } else {
        element_xml(
            "dataValidations",
            old.as_ref().map(|(node, xml)| (node, *xml)),
            &[("count", Some(count.to_string()))],
            content,
            prefix,
        )?
    };
    edits.extend(child_edit(
        children,
        b"dataValidations",
        &BEFORE_VALIDATIONS,
        element,
    ));
    Ok(Some(ExtensionRules {
        uri: "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}",
        container: "dataValidations",
        item: "dataValidation",
        counts_items: true,
        items: Box::new(move |prefix| {
            let mut seen = BTreeSet::new();
            validations
                .iter()
                .filter(|validation| validation.extension)
                .map(|validation| validation_xml(validation, prefix, &mut seen))
                .collect()
        }),
    }))
}
