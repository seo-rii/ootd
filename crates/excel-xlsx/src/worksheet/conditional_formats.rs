//! Reads and writes the conditional formats of a worksheet, in its own elements and among the
//! extensions. A data bar has a part in both, which name each other.

use super::cell_text::{decode_cell_text, encode_attribute_text};
use super::cells::parse_bounded_a1_rect;
use super::extensions::ExtensionRules;
use super::filters::Tag;
use super::layout_changes::{Child, Edits};
use super::validations::{
    OPERATORS, extension_text, formula_content, formula_from_file, is_repeated, name_of, named,
    ranges_text,
};
use crate::dialect::TRANSITIONAL_SPREADSHEETML_NAMESPACE;
use crate::styles::{color_attributes, stated_color};
use crate::xml_tree::{
    Node, Space, X14_NAMESPACE, XM_NAMESPACE, parse_node, replace_spans, with_attributes,
};
use excel_model::{
    BarAxis, BarDirection, ColorPoint, ConditionKind, ConditionalFormat, DataBar, DatePeriod,
    ExtendedBar, IconChoice, IconSet, RuleFormat, StyleColor, TextCondition, Threshold,
    ThresholdKind, WorksheetData, icon_count,
};
use office_common::{OmError, OmResult, Rect};
use quick_xml::escape::escape;
use std::collections::BTreeSet;
use std::ops::Range;

const OWNER: &str = "conditional-format";

/// The elements that come before `conditionalFormatting` in a worksheet.
const BEFORE_FORMATS: [&[u8]; 11] = [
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
];

/// The extension that names the part of a data bar among the extensions.
const LINK_URI: &str = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";

const TEXT_CONDITIONS: [(&str, TextCondition); 4] = [
    ("containsText", TextCondition::Contains),
    ("notContainsText", TextCondition::DoesNotContain),
    ("beginsWith", TextCondition::BeginsWith),
    ("endsWith", TextCondition::EndsWith),
];

const PERIODS: [(&str, DatePeriod); 10] = [
    ("today", DatePeriod::Today),
    ("yesterday", DatePeriod::Yesterday),
    ("last7Days", DatePeriod::LastSevenDays),
    ("thisWeek", DatePeriod::ThisWeek),
    ("lastWeek", DatePeriod::LastWeek),
    ("lastMonth", DatePeriod::LastMonth),
    ("tomorrow", DatePeriod::Tomorrow),
    ("nextWeek", DatePeriod::NextWeek),
    ("nextMonth", DatePeriod::NextMonth),
    ("thisMonth", DatePeriod::ThisMonth),
];

const THRESHOLDS: [(&str, ThresholdKind); 8] = [
    ("num", ThresholdKind::Number),
    ("min", ThresholdKind::Lowest),
    ("max", ThresholdKind::Highest),
    ("percent", ThresholdKind::Percent),
    ("percentile", ThresholdKind::Percentile),
    ("formula", ThresholdKind::Formula),
    ("autoMin", ThresholdKind::AutomaticLow),
    ("autoMax", ThresholdKind::AutomaticHigh),
];

/// The icon sets in the order of `XlIconSet`, from 1.
const ICON_SETS: [&str; 20] = [
    "3Arrows",
    "3ArrowsGray",
    "3Flags",
    "3TrafficLights1",
    "3TrafficLights2",
    "3Signs",
    "3Symbols",
    "3Symbols2",
    "4Arrows",
    "4ArrowsGray",
    "4RedToBlack",
    "4Rating",
    "4TrafficLights",
    "5Arrows",
    "5ArrowsGray",
    "5Rating",
    "5Quarters",
    "3Stars",
    "3Triangles",
    "5Boxes",
];
pub(super) const NO_ICONS: &str = "NoIcons";
const DEFAULT_ICONS: &str = "3TrafficLights1";

const DIRECTIONS: [(&str, BarDirection); 3] = [
    ("context", BarDirection::Context),
    ("leftToRight", BarDirection::LeftToRight),
    ("rightToLeft", BarDirection::RightToLeft),
];
const AXES: [(&str, BarAxis); 3] = [
    ("automatic", BarAxis::Automatic),
    ("middle", BarAxis::Middle),
    ("none", BarAxis::None),
];

/// Data bars without extensions leave a part of the cell free.
const PLAIN_LENGTHS: (u32, u32) = (10, 90);
const EXTENDED_LENGTHS: (u32, u32) = (0, 100);

/// The names of the simple conditions, whose rules state nothing else.
const SIMPLE: [(&str, ConditionKind); 6] = [
    ("uniqueValues", ConditionKind::Unique),
    ("duplicateValues", ConditionKind::Duplicate),
    ("containsBlanks", ConditionKind::Blanks),
    ("notContainsBlanks", ConditionKind::NoBlanks),
    ("containsErrors", ConditionKind::Errors),
    ("notContainsErrors", ConditionKind::NoErrors),
];

/// Reads the conditional formats of a worksheet whose elements are in `root`.
pub(super) fn read_conditional_formats(
    root: &Node,
    xml: &[u8],
    part_uri: &str,
) -> OmResult<Vec<ConditionalFormat>> {
    let ranges = |text: &str| {
        text.split_ascii_whitespace()
            .map(|reference| parse_bounded_a1_rect(reference, part_uri, OWNER))
            .collect::<OmResult<Vec<_>>>()
    };
    let mut rules = Vec::new();
    for block in &root.children {
        if block.is_in(Space::Main, "conditionalFormatting") {
            let ranges = ranges(block.attribute("sqref").unwrap_or_default())?;
            rules.extend(block_rules(block, xml, part_uri, Space::Main, ranges)?);
        }
    }
    let blocks = root
        .children
        .iter()
        .filter(|child| child.is_in(Space::Main, "extLst"))
        .flat_map(|list| &list.children)
        .filter(|extension| extension.is_in(Space::Main, "ext"))
        .flat_map(|extension| &extension.children)
        .filter(|child| child.is_in(Space::X14, "conditionalFormattings"))
        .flat_map(|container| &container.children)
        .filter(|child| child.is_in(Space::X14, "conditionalFormatting"));
    for block in blocks {
        let ranges = ranges(extension_text(block, "sqref", part_uri, OWNER)?.unwrap_or_default())?;
        let has_usual_names = has_usual_names(&xml[block.open.clone()]);
        for mut rule in block_rules(block, xml, part_uri, Space::X14, ranges)? {
            if !has_usual_names && rule.kind != ConditionKind::Unknown {
                rule.source = None;
            }
            let linked = rules.iter_mut().find(|other: &&mut ConditionalFormat| {
                !other.extension
                    && other.link.is_some()
                    && other.link == rule.link
                    && matches!(other.kind, ConditionKind::DataBar(_))
            });
            match (linked, rule.kind) {
                (Some(linked), ConditionKind::DataBar(bar)) => {
                    if let ConditionKind::DataBar(linked) = &mut linked.kind {
                        let color = linked.color;
                        **linked = *bar;
                        linked.color = color;
                    }
                    linked.linked_source = rule.source;
                }
                (_, kind) => {
                    rule.kind = kind;
                    rules.push(rule);
                }
            }
        }
    }
    Ok(rules)
}

/// Whether the elements inside a tag can go into another with only the usual prefixes declared.
fn has_usual_names(tag: &[u8]) -> bool {
    let tag = String::from_utf8_lossy(tag);
    let declarations = tag.match_indices("xmlns").count();
    let usual = [("xm", XM_NAMESPACE), ("x14", X14_NAMESPACE)]
        .iter()
        .filter(|(prefix, namespace)| {
            tag.contains(&format!("xmlns:{prefix}=\"{namespace}\""))
                || tag.contains(&format!("xmlns:{prefix}='{namespace}'"))
        })
        .count();
    declarations == usual
}

fn block_rules(
    block: &Node,
    xml: &[u8],
    part_uri: &str,
    space: Space,
    ranges: Vec<Rect>,
) -> OmResult<Vec<ConditionalFormat>> {
    block
        .children
        .iter()
        .filter(|child| child.is_in(space, "cfRule"))
        .map(|node| {
            let kind = read_kind(node, space, part_uri)?;
            let (formula, formula_space) = formula_name(space);
            let formulas = node
                .children
                .iter()
                .filter(|child| child.is_in(formula_space, formula))
                .map(|child| formula_from_file(&child.text).unwrap_or_default())
                .collect();
            let is_extension = space == Space::X14;
            let format = if is_extension {
                node.children
                    .iter()
                    .find(|child| child.is_in(Space::X14, "dxf"))
                    .map(|child| content_of(child, xml))
                    .filter(|content| !content.is_empty())
                    .map_or(RuleFormat::None, |content| {
                        RuleFormat::Inline(content.to_vec())
                    })
            } else {
                node.number("dxfId")
                    .map_or(RuleFormat::None, RuleFormat::Stylesheet)
            };
            Ok(ConditionalFormat {
                priority: node.number("priority").unwrap_or(0),
                stops: node.flag("stopIfTrue", false),
                format,
                pivot: block.flag("pivot", false),
                extension: is_extension,
                link: if is_extension {
                    node.attribute("id").map(str::to_string)
                } else {
                    link_node(node).map(|link| link.text.trim().to_string())
                },
                source: Some(xml[node.span.clone()].to_vec()),
                ..ConditionalFormat::new(ranges.clone(), kind, formulas)
            })
        })
        .collect()
}

fn formula_name(space: Space) -> (&'static str, Space) {
    match space {
        Space::X14 => ("f", Space::Xm),
        _ => ("formula", Space::Main),
    }
}

/// What is between the tags of an element.
fn content_of<'a>(node: &Node, xml: &'a [u8]) -> &'a [u8] {
    let inside = &xml[node.open.end..node.span.end];
    let end = inside.iter().rposition(|byte| *byte == b'<').unwrap_or(0);
    &inside[..end]
}

fn link_node(node: &Node) -> Option<&Node> {
    let list = node
        .children
        .iter()
        .find(|child| child.local_name == b"extLst")?;
    list.children
        .iter()
        .flat_map(|extension| &extension.children)
        .find(|child| child.local_name == b"id")
}

/// The scale, bar, or icon set of a rule.
fn scale_node(node: &Node) -> Option<&Node> {
    node.children.iter().find(|child| {
        [&b"colorScale"[..], b"dataBar", b"iconSet"].contains(&child.local_name.as_slice())
    })
}

fn threshold_nodes(scale: &Node) -> impl Iterator<Item = &Node> {
    scale
        .children
        .iter()
        .filter(|child| child.local_name == b"cfvo")
}

fn color_of(node: &Node, name: &str) -> Option<StyleColor> {
    let child = node
        .children
        .iter()
        .find(|child| child.local_name == name.as_bytes())?;
    stated_color(|name| child.attribute(name))
}

fn read_kind(node: &Node, space: Space, part_uri: &str) -> OmResult<ConditionKind> {
    let thresholds = |scale: &Node| -> OmResult<Option<Vec<Threshold>>> {
        threshold_nodes(scale)
            .map(|node| {
                let Some(kind) = named(&THRESHOLDS, node.attribute("type")) else {
                    return Ok(None);
                };
                let value = if space == Space::X14 {
                    extension_text(node, "f", part_uri, OWNER)?
                } else {
                    node.attribute("val")
                };
                Ok(Some(Threshold {
                    kind,
                    value: value
                        .filter(|_| kind.takes_value())
                        .and_then(formula_from_file),
                    includes_equal: node.flag("gte", true),
                }))
            })
            .collect()
    };
    let name = node.attribute("type");
    let scale = scale_node(node);
    let number = |name: &str| node.number::<u32>(name);
    let kind = match name.unwrap_or_default() {
        "cellIs" => {
            let operator = node.attribute("operator");
            named(&OPERATORS, operator).map(ConditionKind::CellValue)
        }
        "expression" => Some(ConditionKind::Expression),
        "colorScale" => match scale {
            Some(scale) => thresholds(scale)?.and_then(|thresholds| {
                let colors = scale
                    .children
                    .iter()
                    .filter(|child| child.local_name == b"color")
                    .map(|child| stated_color(|name| child.attribute(name)))
                    .collect::<Option<Vec<_>>>()?;
                (colors.len() == thresholds.len() && (2..=3).contains(&colors.len())).then(|| {
                    let points = thresholds.into_iter().zip(colors);
                    ConditionKind::ColorScale(
                        points
                            .map(|(threshold, color)| ColorPoint { threshold, color })
                            .collect(),
                    )
                })
            }),
            None => None,
        },
        "dataBar" => match scale {
            Some(scale) => thresholds(scale)?.and_then(|thresholds| {
                let [low, high] = <[Threshold; 2]>::try_from(thresholds).ok()?;
                read_bar(scale, space, low, high)
            }),
            None => None,
        },
        "iconSet" => match scale {
            Some(scale) => thresholds(scale)?.and_then(|thresholds| read_icons(scale, thresholds)),
            None => None,
        },
        "top10" => Some(ConditionKind::Top {
            rank: number("rank").unwrap_or(10),
            percent: node.flag("percent", false),
            bottom: node.flag("bottom", false),
        }),
        "aboveAverage" => Some(ConditionKind::Average {
            below: !node.flag("aboveAverage", true),
            includes_equal: node.flag("equalAverage", false),
            deviations: number("stdDev").unwrap_or(0),
        }),
        "timePeriod" => named(&PERIODS, node.attribute("timePeriod")).map(ConditionKind::Period),
        _ => named(&TEXT_CONDITIONS, name)
            .map(|condition| ConditionKind::Text {
                condition,
                text: node
                    .attribute("text")
                    .map_or(String::new(), |text| decode_cell_text(text.to_string())),
            })
            .or_else(|| {
                let simple = SIMPLE.iter().find(|(known, _)| Some(*known) == name);
                simple.map(|(_, kind)| kind.clone())
            }),
    };
    Ok(kind.unwrap_or(ConditionKind::Unknown))
}

fn read_bar(scale: &Node, space: Space, low: Threshold, high: Threshold) -> Option<ConditionKind> {
    let is_extension = space == Space::X14;
    let (color, lengths) = if is_extension {
        // The rule outside the extensions has the color.
        let color = color_of(scale, "fillColor").unwrap_or(StyleColor::rgb(0));
        (color, EXTENDED_LENGTHS)
    } else {
        (color_of(scale, "color")?, PLAIN_LENGTHS)
    };
    let extended = is_extension.then(|| {
        let border = color_of(scale, "borderColor").filter(|_| scale.flag("border", false));
        ExtendedBar {
            gradient: scale.flag("gradient", true),
            border,
            direction: named(&DIRECTIONS, scale.attribute("direction")).unwrap_or_default(),
            negative_color: color_of(scale, "negativeFillColor")
                .filter(|_| !scale.flag("negativeBarColorSameAsPositive", false)),
            negative_border: color_of(scale, "negativeBorderColor")
                .filter(|_| !scale.flag("negativeBarBorderColorSameAsPositive", true)),
            axis: named(&AXES, scale.attribute("axisPosition")).unwrap_or_default(),
            axis_color: color_of(scale, "axisColor"),
        }
    });
    Some(ConditionKind::DataBar(Box::new(DataBar {
        low,
        high,
        color,
        shows_value: scale.flag("showValue", true),
        shortest: scale.number("minLength").unwrap_or(lengths.0),
        longest: scale.number("maxLength").unwrap_or(lengths.1),
        extended,
    })))
}

pub(super) fn icon_set_number(name: &str) -> Option<u8> {
    let place = ICON_SETS.iter().position(|known| *known == name)?;
    u8::try_from(place + 1).ok()
}

pub(super) fn icon_set_name(set: u8) -> &'static str {
    ICON_SETS
        .get(usize::from(set).wrapping_sub(1))
        .copied()
        .unwrap_or(DEFAULT_ICONS)
}

fn read_icons(scale: &Node, thresholds: Vec<Threshold>) -> Option<ConditionKind> {
    let set = icon_set_number(scale.attribute("iconSet").unwrap_or(DEFAULT_ICONS))?;
    let mut icons = Vec::new();
    if scale.flag("custom", false) {
        for node in &scale.children {
            if node.local_name != b"cfIcon" {
                continue;
            }
            let name = node.attribute("iconSet")?;
            icons.push(IconChoice {
                set: if name == NO_ICONS {
                    None
                } else {
                    Some(icon_set_number(name)?)
                },
                place: node.number("iconId")?,
            });
        }
        if icons.len() != thresholds.len() {
            return None;
        }
    }
    (thresholds.len() == icon_count(set)).then(|| {
        ConditionKind::IconSet(IconSet {
            set,
            thresholds,
            shows_value: scale.flag("showValue", true),
            reversed: scale.flag("reverse", false),
            icons,
        })
    })
}

/// Which of the two places of a rule is written.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Part {
    /// Its rule among the worksheet's own elements.
    Own,
    /// Its rule among the extensions, or the part that a data bar has there.
    Extension,
}

/// Whether a rule has a part among the extensions.
fn is_extended(rule: &ConditionalFormat) -> bool {
    rule.extension || matches!(&rule.kind, ConditionKind::DataBar(bar) if bar.extended.is_some())
}

/// What each rule with a part among the extensions is known by there. Copies of a rule get names
/// of their own.
fn links(rules: &[ConditionalFormat]) -> Vec<Option<String>> {
    let mut seen = BTreeSet::new();
    let used = rules
        .iter()
        .filter_map(|rule| rule.link.clone())
        .collect::<BTreeSet<_>>();
    let mut new = (1..)
        .map(|number: u64| format!("{{0E1C5D3A-7B42-4F60-9D18-{number:012X}}}"))
        .filter(|name| !used.contains(name));
    rules
        .iter()
        .map(|rule| {
            if !is_extended(rule) {
                return None;
            }
            match &rule.link {
                Some(link) if seen.insert(link.clone()) => Some(link.clone()),
                _ => new.next(),
            }
        })
        .collect()
}

/// The element that a rule was read from, with what the model changes in place as it is now.
fn patched(
    rule: &ConditionalFormat,
    source: &[u8],
    part: Part,
    link: Option<&str>,
    seen: &mut BTreeSet<Vec<u8>>,
) -> OmResult<Option<Vec<u8>>> {
    let node = parse_node(source, None)?;
    let mut edits = Edits::new();
    let mut attributes = Vec::<(&'static str, Option<String>)>::new();
    let is_part_of_bar = part == Part::Extension && !rule.extension;
    let priority = node.number::<u32>("priority");
    if priority.unwrap_or(0) != rule.priority && !(is_part_of_bar && priority.is_none()) {
        attributes.push(("priority", Some(rule.priority.to_string())));
    }
    if node.flag("stopIfTrue", false) != rule.stops {
        attributes.push(("stopIfTrue", rule.stops.then(|| "1".to_string())));
    }
    if part == Part::Own {
        let format = match rule.format {
            RuleFormat::Stylesheet(id) => Some(id),
            _ => None,
        };
        if node.number::<u32>("dxfId") != format {
            attributes.push(("dxfId", format.map(|id| id.to_string())));
        }
        match (link_node(&node), link) {
            (Some(node), Some(link)) if node.text.trim() != link => {
                let Some(edit) = text_edit(node, source, link) else {
                    return Ok(None);
                };
                edits.push(edit);
            }
            (Some(_), Some(_)) | (None, None) => {}
            _ => return Ok(None),
        }
    } else if node.attribute("id") != link {
        attributes.push(("id", link.map(str::to_string)));
    }
    let name = match part {
        Part::Own => &b"formula"[..],
        Part::Extension => b"f",
    };
    let formulas = node
        .children
        .iter()
        .filter(|child| child.local_name == name)
        .collect::<Vec<_>>();
    if !is_part_of_bar {
        if formulas.len() != rule.formulas.len() {
            return Ok(None);
        }
        for (node, formula) in formulas.into_iter().zip(&rule.formulas) {
            if formula_from_file(&node.text).unwrap_or_default() == *formula {
                continue;
            }
            let Some(edit) = text_edit(node, source, &formula_content(formula)) else {
                return Ok(None);
            };
            edits.push(edit);
        }
    }
    let thresholds = rule.kind.thresholds();
    let nodes = scale_node(&node)
        .into_iter()
        .flat_map(threshold_nodes)
        .collect::<Vec<_>>();
    if thresholds.len() != nodes.len() && rule.kind != ConditionKind::Unknown {
        return Ok(None);
    }
    for (threshold, node) in thresholds.into_iter().zip(nodes) {
        let Some(value) = &threshold.value else {
            continue;
        };
        let is_same_kind =
            named(&THRESHOLDS, node.attribute("type")).is_some_and(ThresholdKind::takes_value);
        if !is_same_kind {
            continue;
        }
        if part == Part::Own {
            let old = node.attribute("val").and_then(formula_from_file);
            if old.as_ref() != Some(value) {
                let value = [("val", Some(threshold_text(value)))];
                let tag = with_attributes(&source[node.open.clone()], &value)?;
                edits.push((node.open.clone(), tag));
            }
            continue;
        }
        let Some(node) = node.children.iter().find(|child| child.local_name == b"f") else {
            return Ok(None);
        };
        if formula_from_file(&node.text).as_ref() != Some(value) {
            let Some(edit) = text_edit(node, source, &formula_content(value)) else {
                return Ok(None);
            };
            edits.push(edit);
        }
    }
    if is_repeated(&source[node.open.clone()], seen) {
        attributes.push(("xr:uid", None));
    }
    if !attributes.is_empty() {
        let tag = with_attributes(&source[node.open.clone()], &attributes)?;
        edits.push((node.open.clone(), tag));
    }
    Ok(Some(replace_spans(source, edits)))
}

/// Replaces what is between the tags of an element that has both.
fn text_edit(node: &Node, source: &[u8], content: &str) -> Option<(Range<usize>, Vec<u8>)> {
    let close = source[node.open.end..node.span.end]
        .iter()
        .rposition(|byte| *byte == b'<')?;
    Some((
        node.open.end..node.open.end + close,
        content.as_bytes().to_vec(),
    ))
}

/// The value of an attribute that states a number or a formula. The attribute is escaped later.
fn threshold_text(formula: &str) -> String {
    super::formula_grammar::model_formula_to_file(formula, "").to_string()
}

fn rule_xml(
    rule: &ConditionalFormat,
    part: Part,
    prefix: &str,
    link: Option<&str>,
    seen: &mut BTreeSet<Vec<u8>>,
) -> OmResult<Vec<u8>> {
    let source = match part {
        Part::Extension if !rule.extension => &rule.linked_source,
        _ => &rule.source,
    };
    if let Some(source) = source
        && let Some(patched) = patched(rule, source, part, link, seen)?
    {
        return Ok(patched);
    }
    let name = kind_name(&rule.kind).ok_or_else(|| {
        OmError::unsupported("a conditional format of an unknown kind can only be kept")
    })?;
    let is_part_of_bar = part == Part::Extension && !rule.extension;
    let mut tag = Tag::new(prefix, "cfRule").with("type", name);
    if let (RuleFormat::Stylesheet(id), Part::Own) = (&rule.format, part) {
        tag = tag.with("dxfId", id.to_string());
    }
    if !is_part_of_bar {
        tag = tag
            .with("priority", rule.priority.to_string())
            .with_flag("stopIfTrue", rule.stops);
    }
    tag = match &rule.kind {
        ConditionKind::CellValue(operator) => {
            tag.with_some("operator", name_of(&OPERATORS, *operator))
        }
        ConditionKind::Top {
            rank,
            percent,
            bottom,
        } => tag
            .with_flag("percent", *percent)
            .with_flag("bottom", *bottom)
            .with("rank", rank.to_string()),
        ConditionKind::Average {
            below,
            includes_equal,
            deviations,
        } => tag
            .with_some("aboveAverage", below.then_some("0"))
            .with_some("stdDev", (*deviations != 0).then_some(deviations))
            .with_flag("equalAverage", *includes_equal),
        ConditionKind::Text { condition, text } => {
            let operator = match condition {
                TextCondition::DoesNotContain => "notContains",
                _ => name,
            };
            tag.with("operator", operator)
                .with("text", encode_attribute_text(text))
        }
        ConditionKind::Period(period) => tag.with_some("timePeriod", name_of(&PERIODS, *period)),
        _ => tag,
    };
    if part == Part::Extension {
        tag = tag.with_some("id", link);
    }
    let mut content = Vec::new();
    if !is_part_of_bar {
        for formula in &rule.formulas {
            let formula = formula_content(formula);
            content.extend(
                match part {
                    Part::Own => format!("<{prefix}formula>{formula}</{prefix}formula>"),
                    Part::Extension => format!("<xm:f>{formula}</xm:f>"),
                }
                .bytes(),
            );
        }
    }
    content.extend(scale_xml(&rule.kind, part, prefix, !is_part_of_bar).bytes());
    match (&rule.format, part) {
        (RuleFormat::Inline(format), Part::Extension) => {
            // The names inside have no prefix.
            content.extend(
                format!("<{prefix}dxf xmlns=\"{TRANSITIONAL_SPREADSHEETML_NAMESPACE}\">").bytes(),
            );
            content.extend(format);
            content.extend(format!("</{prefix}dxf>").bytes());
        }
        (RuleFormat::Inline(_), Part::Own) | (RuleFormat::Stylesheet(_), Part::Extension) => {
            return Err(OmError::invalid_state(
                "the format of a conditional format is not where the rule is",
            ));
        }
        _ => {}
    }
    if let (Part::Own, Some(link)) = (part, link) {
        content.extend(
            format!(
                "<{prefix}extLst><{prefix}ext xmlns:x14=\"{X14_NAMESPACE}\" uri=\"{LINK_URI}\"><x14:id>{}</x14:id></{prefix}ext></{prefix}extLst>",
                escape(link)
            )
            .bytes(),
        );
    }
    if content.is_empty() {
        return Ok(tag.closed().into_bytes());
    }
    let start = tag.around(prefix, "cfRule", "\u{0}");
    let (start, end) = start.split_once('\u{0}').unwrap_or((&start, ""));
    Ok([start.as_bytes(), &content, end.as_bytes()].concat())
}

fn kind_name(kind: &ConditionKind) -> Option<&'static str> {
    Some(match kind {
        ConditionKind::CellValue(_) => "cellIs",
        ConditionKind::Expression => "expression",
        ConditionKind::ColorScale(_) => "colorScale",
        ConditionKind::DataBar(_) => "dataBar",
        ConditionKind::IconSet(_) => "iconSet",
        ConditionKind::Top { .. } => "top10",
        ConditionKind::Average { .. } => "aboveAverage",
        ConditionKind::Text { condition, .. } => name_of(&TEXT_CONDITIONS, *condition)?,
        ConditionKind::Period(_) => "timePeriod",
        ConditionKind::Unknown => return None,
        simple => SIMPLE.iter().find(|(_, known)| known == simple)?.0,
    })
}

fn color_xml(prefix: &str, name: &str, color: &StyleColor) -> String {
    let mut tag = Tag::new(prefix, name);
    for (name, value) in color_attributes(color) {
        tag = tag.with(&name, value);
    }
    tag.closed()
}

fn threshold_xml(threshold: &Threshold, part: Part, prefix: &str) -> String {
    let kind = match (threshold.kind, part) {
        // Only extensions have the automatic ones.
        (ThresholdKind::AutomaticLow, Part::Own) => ThresholdKind::Lowest,
        (ThresholdKind::AutomaticHigh, Part::Own) => ThresholdKind::Highest,
        (kind, _) => kind,
    };
    let tag = Tag::new(prefix, "cfvo").with_some("type", name_of(&THRESHOLDS, kind));
    let tag = tag.with_some("gte", (!threshold.includes_equal).then_some("0"));
    let value = threshold.value.as_ref().filter(|_| kind.takes_value());
    match (value, part) {
        (Some(value), Part::Own) => {
            let mut tag = tag;
            tag = tag.with("val", threshold_text(value));
            tag.closed()
        }
        (Some(value), Part::Extension) => {
            let value = format!("<xm:f>{}</xm:f>", formula_content(value));
            tag.around(prefix, "cfvo", &value)
        }
        (None, _) => tag.closed(),
    }
}

/// `has_color` tells that no other part of a data bar states its color.
fn scale_xml(kind: &ConditionKind, part: Part, prefix: &str, has_color: bool) -> String {
    let mut content = kind
        .thresholds()
        .into_iter()
        .map(|threshold| threshold_xml(threshold, part, prefix))
        .collect::<String>();
    let no = |value: bool| (!value).then_some("0");
    match kind {
        ConditionKind::ColorScale(points) => {
            content.extend(
                points
                    .iter()
                    .map(|point| color_xml(prefix, "color", &point.color)),
            );
            Tag::new(prefix, "colorScale").around(prefix, "colorScale", &content)
        }
        ConditionKind::DataBar(bar) => {
            let mut tag = Tag::new(prefix, "dataBar");
            let color = bar.color;
            let lengths = (bar.shortest, bar.longest);
            let default = match bar.extended {
                Some(_) => EXTENDED_LENGTHS,
                None => PLAIN_LENGTHS,
            };
            if part == Part::Extension || lengths != default {
                tag = tag
                    .with("minLength", lengths.0.to_string())
                    .with("maxLength", lengths.1.to_string());
            }
            tag = tag.with_some("showValue", no(bar.shows_value));
            if let (Part::Extension, Some(bar)) = (part, &bar.extended) {
                let direction =
                    Some(bar.direction).filter(|value| *value != BarDirection::default());
                let axis = Some(bar.axis).filter(|value| *value != BarAxis::default());
                tag = tag
                    .with_flag("border", bar.border.is_some())
                    .with_some("gradient", no(bar.gradient))
                    .with_some(
                        "direction",
                        direction.and_then(|value| name_of(&DIRECTIONS, value)),
                    )
                    .with_flag(
                        "negativeBarColorSameAsPositive",
                        bar.negative_color.is_none(),
                    )
                    .with_some(
                        "negativeBarBorderColorSameAsPositive",
                        no(bar.negative_border.is_none()),
                    )
                    .with_some("axisPosition", axis.and_then(|value| name_of(&AXES, value)));
                if has_color {
                    content += &color_xml(prefix, "fillColor", &color);
                }
                for (name, color) in [
                    ("borderColor", &bar.border),
                    ("negativeFillColor", &bar.negative_color),
                    ("negativeBorderColor", &bar.negative_border),
                    ("axisColor", &bar.axis_color),
                ] {
                    content.extend(color.as_ref().map(|color| color_xml(prefix, name, color)));
                }
            } else {
                content += &color_xml(prefix, "color", &color);
            }
            tag.around(prefix, "dataBar", &content)
        }
        ConditionKind::IconSet(icons) => {
            let name = icon_set_name(icons.set);
            let tag = Tag::new(prefix, "iconSet")
                .with_some("iconSet", (name != DEFAULT_ICONS).then_some(name))
                .with_some("showValue", no(icons.shows_value))
                .with_flag("reverse", icons.reversed)
                .with_flag("custom", !icons.icons.is_empty());
            for icon in &icons.icons {
                content += &Tag::new(prefix, "cfIcon")
                    .with("iconSet", icon.set.map_or(NO_ICONS, icon_set_name))
                    .with("iconId", icon.place.to_string())
                    .closed();
            }
            tag.around(prefix, "iconSet", &content)
        }
        _ => String::new(),
    }
}

type LinkedRule<'a, 'l> = (&'a ConditionalFormat, Option<&'l str>);

/// Rules one after another that apply to the same cells.
fn blocks<'a, 'l>(rules: impl Iterator<Item = LinkedRule<'a, 'l>>) -> Vec<Vec<LinkedRule<'a, 'l>>> {
    let mut blocks = Vec::<Vec<LinkedRule<'a, 'l>>>::new();
    for (rule, link) in rules.filter(|(rule, _)| !rule.ranges.is_empty()) {
        match blocks.last_mut() {
            Some(block) if (&block[0].0.ranges, block[0].0.pivot) == (&rule.ranges, rule.pivot) => {
                block.push((rule, link));
            }
            _ => blocks.push(vec![(rule, link)]),
        }
    }
    blocks
}

/// Writes the conditional formats of a worksheet where the model changed them, and returns those
/// that go among its extensions.
pub(super) fn write_conditional_formats<'a>(
    children: &[Child],
    worksheet: &'a WorksheetData,
    prefix: &str,
    edits: &mut Edits,
) -> OmResult<Option<ExtensionRules<'a>>> {
    if !worksheet.layout_changes.conditional_formats {
        return Ok(None);
    }
    let rules = worksheet.conditional_formats();
    let links = links(rules);
    let links = &links;
    let linked = |part: Part| {
        rules
            .iter()
            .zip(links)
            .filter(move |(rule, _)| match part {
                Part::Own => !rule.extension,
                Part::Extension => is_extended(rule),
            })
            .map(|(rule, link)| (rule, link.as_deref()))
    };
    let mut seen = BTreeSet::new();
    let mut content = Vec::new();
    for block in blocks(linked(Part::Own)) {
        let tag = Tag::new(prefix, "conditionalFormatting")
            .with_flag("pivot", block[0].0.pivot)
            .with("sqref", ranges_text(&block[0].0.ranges));
        let around = tag.around(prefix, "conditionalFormatting", "\u{0}");
        let (start, end) = around.split_once('\u{0}').unwrap_or((&around, ""));
        content.extend(start.bytes());
        for (rule, link) in block {
            content.extend(rule_xml(rule, Part::Own, prefix, link, &mut seen)?);
        }
        content.extend(end.bytes());
    }
    let mut old = children
        .iter()
        .filter(|child| child.local_name == b"conditionalFormatting")
        .map(|child| child.span.clone())
        .collect::<Vec<_>>()
        .into_iter();
    let place = old.next().or_else(|| {
        let end = children
            .iter()
            .filter(|child| BEFORE_FORMATS.contains(&child.local_name.as_slice()))
            .map(|child| child.span.end)
            .max()?;
        (!content.is_empty()).then_some(end..end)
    });
    edits.extend(place.map(|place| (place, content)));
    edits.extend(old.map(|span| (span, Vec::new())));

    let mut seen = BTreeSet::new();
    let mut items = Vec::new();
    for block in blocks(linked(Part::Extension)) {
        let ranges = ranges_text(&block[0].0.ranges);
        items.push((block[0].0.pivot, ranges, Vec::new()));
        for (rule, link) in block {
            let link = link.map(str::to_string);
            // A rule that cannot be written is found before anything is.
            rule_xml(rule, Part::Extension, "x14:", link.as_deref(), &mut seen)?;
            if let Some((_, _, rules)) = items.last_mut() {
                rules.push((rule, link));
            }
        }
    }
    Ok(Some(ExtensionRules {
        uri: "{78C0D931-6437-407d-A8EE-F0AAD7539E65}",
        container: "conditionalFormattings",
        item: "conditionalFormatting",
        counts_items: false,
        items: Box::new(move |prefix| {
            let mut seen = BTreeSet::new();
            items
                .iter()
                .map(|(pivot, ranges, rules)| {
                    let mut item = format!("<{prefix}conditionalFormatting");
                    if *pivot {
                        item += " pivot=\"1\"";
                    }
                    let mut item = (item + ">").into_bytes();
                    for (rule, link) in rules {
                        let link = link.as_deref();
                        item.extend(rule_xml(rule, Part::Extension, prefix, link, &mut seen)?);
                    }
                    item.extend(
                        format!("<xm:sqref>{ranges}</xm:sqref></{prefix}conditionalFormatting>")
                            .bytes(),
                    );
                    Ok(item)
                })
                .collect()
        }),
    }))
}

#[cfg(test)]
mod tests;
