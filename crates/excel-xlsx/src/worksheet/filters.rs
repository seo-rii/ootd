//! Reads and writes `autoFilter` and `sortState`, which worksheets and tables have.

use std::fmt::Write as _;

use excel_model::{
    AutoFilter, DateGroup, FilterColumn, FilterCondition, FilterCriteria, FilterOperator,
    IconChoice, SortBy, SortCondition, SortState, WorksheetData, WorksheetStructuralOwners,
};
use office_common::{OmError, OmResult, Rect};
use quick_xml::escape::escape;

use super::cell_text::{decode_cell_text, encode_attribute_text};
use super::cells::{parse_bounded_a1_rect, rect_reference};
use super::conditional_formats::{NO_ICONS, icon_set_name, icon_set_number};
use super::frame::outside_sheet_data;
use super::layout_changes::{Child, Edits, child_edit, worksheet_children};
use crate::xml_tree::{COMPATIBILITY_NAMESPACE, Node, X14_NAMESPACE, parse_node, with_attributes};

/// The set of an icon that names none.
const FIRST_ICONS: &str = "3Arrows";
/// The last set of icons that the elements of the first version can name.
const LAST_PLAIN_ICONS: u8 = 17;

/// The elements that come before `autoFilter` in a worksheet, and before `sortState`.
const BEFORE_FILTER: [&[u8]; 5] = [
    b"sheetData",
    b"sheetCalcPr",
    b"sheetProtection",
    b"protectedRanges",
    b"scenarios",
];
const BEFORE_SORT: [&[u8]; 6] = [
    b"sheetData",
    b"sheetCalcPr",
    b"sheetProtection",
    b"protectedRanges",
    b"scenarios",
    b"autoFilter",
];

/// Reads the filter and the sort order that a worksheet has outside its tables. What cannot be
/// read stays in the file, and the worksheet counts as one without it.
pub(super) fn read_worksheet_filters(xml: &[u8], owners: &mut WorksheetStructuralOwners) {
    let xml = outside_sheet_data(xml);
    let has = |name: &str| std::str::from_utf8(&xml).is_ok_and(|xml| xml.contains(name));
    if !has("filterMode") && !has("autoFilter") && !has("sortState") {
        return;
    }
    let Ok(children) = worksheet_children(&xml) else {
        return;
    };
    let node = |name: &[u8]| {
        let child = children.iter().find(|child| child.local_name == name)?;
        let xml = &xml[child.span.clone()];
        Some((parse_node(xml, None).ok()?, xml))
    };
    owners.filter_mode =
        node(b"sheetPr").is_some_and(|(properties, _)| properties.flag("filterMode", false));
    owners.auto_filter =
        node(b"autoFilter").and_then(|(node, xml)| parse_auto_filter(&node, xml, "worksheet").ok());
    owners.sort_state =
        node(b"sortState").and_then(|(node, _)| parse_sort_state(&node, "worksheet").ok());
}

/// Writes the worksheet's own filter and its last sort order where the model changed them.
pub(super) fn write_worksheet_filters(
    xml: &[u8],
    children: &[Child],
    worksheet: &WorksheetData,
    prefix: &str,
    edits: &mut Edits,
) -> OmResult<()> {
    let owners = &worksheet.structural_owners;
    let old_node = |name: &[u8]| -> OmResult<Option<(Node, &[u8])>> {
        let Some(child) = children.iter().find(|child| child.local_name == name) else {
            return Ok(None);
        };
        let xml = &xml[child.span.clone()];
        Ok(Some((parse_node(xml, None)?, xml)))
    };
    if worksheet.layout_changes.filter {
        let mode = [("filterMode", owners.filter_mode.then(|| "1".to_string()))];
        let properties = children.iter().find(|child| child.local_name == b"sheetPr");
        match (properties, children.first()) {
            (Some(old), _) => {
                let tag = with_attributes(&xml[old.open.clone()], &mode)?;
                edits.push((old.open.clone(), tag));
            }
            (None, Some(first)) if owners.filter_mode => {
                let tag = with_attributes(format!("<{prefix}sheetPr/>").as_bytes(), &mode)?;
                edits.push((first.span.start..first.span.start, tag));
            }
            _ => {}
        }
        let old = old_node(b"autoFilter")?;
        let element = owners
            .auto_filter
            .as_ref()
            .map(|filter| {
                auto_filter_xml(filter, old.as_ref().map(|(node, xml)| (node, *xml)), prefix)
            })
            .transpose()?;
        edits.extend(child_edit(
            children,
            b"autoFilter",
            &BEFORE_FILTER,
            element.unwrap_or_default(),
        ));
    }
    if worksheet.layout_changes.sort {
        let old = old_node(b"sortState")?;
        let element = owners
            .sort_state
            .as_ref()
            .map(|sort| sort_state_xml(sort, old.as_ref().map(|(node, xml)| (node, *xml)), prefix))
            .transpose()?;
        edits.extend(child_edit(
            children,
            b"sortState",
            &BEFORE_SORT,
            element.unwrap_or_default(),
        ));
    }
    Ok(())
}

fn reference(node: &Node, part_uri: &str) -> OmResult<Rect> {
    let reference = node.attribute("ref").ok_or_else(|| {
        OmError::parse(format!(
            "{part_uri}: {} has no ref attribute",
            String::from_utf8_lossy(&node.local_name)
        ))
    })?;
    parse_bounded_a1_rect(&reference.replace('$', ""), part_uri, "filter or sort")
}

/// Reads an `autoFilter`, whose bytes are in `xml`.
pub(crate) fn parse_auto_filter(node: &Node, xml: &[u8], part_uri: &str) -> OmResult<AutoFilter> {
    let mut filter = AutoFilter::new(reference(node, part_uri)?);
    for column in node
        .children
        .iter()
        .filter(|child| child.is("filterColumn"))
    {
        let index = column.number("colId").ok_or_else(|| {
            OmError::parse(format!("{part_uri}: filterColumn has no colId attribute"))
        })?;
        let criteria = column
            .children
            .iter()
            .find(|child| child.local_name != b"extLst")
            .map(parse_criteria);
        filter.columns.insert(
            index,
            FilterColumn {
                criteria,
                shows_button: !column.flag("hiddenButton", false)
                    && column.flag("showButton", true),
                source: Some(xml[column.span.clone()].to_vec()),
            },
        );
    }
    filter.sort_state = node
        .child("sortState")
        .map(|sort| parse_sort_state(sort, part_uri))
        .transpose()?;
    Ok(filter)
}

/// The icon of a filter or a sort order, or `None` for one of a set that is not known.
fn icon(node: &Node) -> Option<IconChoice> {
    let Some(place) = node.number("iconId") else {
        return Some(IconChoice::NONE);
    };
    let name = node.attribute("iconSet").unwrap_or(FIRST_ICONS);
    if name == NO_ICONS {
        return Some(IconChoice::NONE);
    }
    Some(IconChoice {
        set: Some(icon_set_number(name)?),
        place,
    })
}

/// An element that Excel 2010 changed, which stands in the first choice of an `AlternateContent`.
/// A part of a file may have lost the declaration of its prefix, so the name has to do.
fn newer<'n>(node: &'n Node, name: &str) -> Option<&'n Node> {
    let named = |node: &'n Node, name: &str| {
        let mut children = node.children.iter();
        children.find(|child| child.local_name == name.as_bytes())
    };
    (node.local_name == b"AlternateContent").then_some(())?;
    named(named(node, "Choice")?, name)
}

/// An element for readers that know the icons of Excel 2010, and another one for the rest.
fn with_fallback(newer: Tag, fallback: &str) -> String {
    format!(
        r#"<mc:AlternateContent xmlns:mc="{COMPATIBILITY_NAMESPACE}"><mc:Choice xmlns:x14="{X14_NAMESPACE}" Requires="x14">{}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"#,
        newer.closed()
    )
}

fn is_newer(icon: IconChoice) -> bool {
    icon.set.is_some_and(|set| set > LAST_PLAIN_ICONS)
}

fn parse_criteria(node: &Node) -> FilterCriteria {
    if let Some(filter) = newer(node, "iconFilter") {
        return icon(filter).map_or(FilterCriteria::Unknown, FilterCriteria::Icon);
    }
    if !node.is_known {
        return FilterCriteria::Unknown;
    }
    match node.local_name.as_slice() {
        b"filters" => FilterCriteria::Values {
            blank: node.flag("blank", false),
            values: node
                .children
                .iter()
                .filter(|child| child.is("filter"))
                .filter_map(|child| Some(decode_cell_text(child.attribute("val")?.to_string())))
                .collect(),
            dates: node
                .children
                .iter()
                .filter(|child| child.is("dateGroupItem"))
                .filter_map(|child| {
                    let level = match child.attribute("dateTimeGrouping")? {
                        "year" => 0,
                        "month" => 1,
                        "day" => 2,
                        "hour" => 3,
                        "minute" => 4,
                        _ => 5,
                    };
                    let part = |index: usize, name: &str| {
                        (index <= level).then(|| child.number(name).unwrap_or(0))
                    };
                    Some(DateGroup {
                        year: child.number("year")?,
                        month: part(1, "month"),
                        day: part(2, "day"),
                        hour: part(3, "hour"),
                        minute: part(4, "minute"),
                        second: part(5, "second"),
                    })
                })
                .collect(),
        },
        b"customFilters" => {
            let mut conditions = node
                .children
                .iter()
                .filter(|child| child.is("customFilter"))
                .map(|child| FilterCondition {
                    operator: match child.attribute("operator") {
                        Some("notEqual") => FilterOperator::NotEqual,
                        Some("lessThan") => FilterOperator::Less,
                        Some("lessThanOrEqual") => FilterOperator::LessOrEqual,
                        Some("greaterThan") => FilterOperator::Greater,
                        Some("greaterThanOrEqual") => FilterOperator::GreaterOrEqual,
                        _ => FilterOperator::Equal,
                    },
                    operand: decode_cell_text(
                        child.attribute("val").unwrap_or_default().to_string(),
                    ),
                });
            match conditions.next() {
                Some(first) => FilterCriteria::Custom {
                    first,
                    second: conditions
                        .next()
                        .map(|second| (second, node.flag("and", false))),
                },
                None => FilterCriteria::Unknown,
            }
        }
        b"top10" => FilterCriteria::Top {
            largest: node.flag("top", true),
            percent: node.flag("percent", false),
            count: node.number("val").unwrap_or(10.0),
            limit: node.number("filterVal"),
        },
        b"dynamicFilter" => FilterCriteria::Dynamic {
            kind: node.attribute("type").unwrap_or_default().to_string(),
            low: node.number("val"),
            high: node.number("maxVal"),
        },
        b"colorFilter" => FilterCriteria::Color {
            format: node.number("dxfId"),
            is_font: !node.flag("cellColor", true),
        },
        b"iconFilter" => icon(node).map_or(FilterCriteria::Unknown, FilterCriteria::Icon),
        _ => FilterCriteria::Unknown,
    }
}

/// Reads a `sortState`.
pub(crate) fn parse_sort_state(node: &Node, part_uri: &str) -> OmResult<SortState> {
    let conditions = node
        .children
        .iter()
        .filter_map(|child| {
            let is_plain = child.is("sortCondition");
            let newer = || newer(child, "sortCondition");
            is_plain.then_some(child).or_else(newer)
        })
        .map(|condition| {
            let format = || condition.number("dxfId");
            Ok(SortCondition {
                range: reference(condition, part_uri)?,
                descending: condition.flag("descending", false),
                by: match condition.attribute("sortBy") {
                    Some("cellColor") => SortBy::CellColor(format()),
                    Some("fontColor") => SortBy::FontColor(format()),
                    Some("icon") => SortBy::Icon(icon(condition).unwrap_or(IconChoice::NONE)),
                    _ => SortBy::Value,
                },
                custom_list: condition
                    .attribute("customList")
                    .map(|list| decode_cell_text(list.to_string())),
            })
        })
        .collect::<OmResult<Vec<_>>>()?;
    Ok(SortState {
        range: reference(node, part_uri)?,
        conditions,
        case_sensitive: node.flag("caseSensitive", false),
        sorts_columns: node.flag("columnSort", false),
        by_stroke: node.attribute("sortMethod") == Some("stroke"),
    })
}

/// An element as it is put together.
pub(super) struct Tag(String);

impl Tag {
    pub(super) fn new(prefix: &str, name: &str) -> Self {
        Self(format!("<{prefix}{name}"))
    }

    pub(super) fn with(mut self, name: &str, value: impl AsRef<str>) -> Self {
        let _ = write!(self.0, " {name}=\"{}\"", escape(value.as_ref()));
        self
    }

    pub(super) fn with_some(self, name: &str, value: Option<impl ToString>) -> Self {
        match value {
            Some(value) => self.with(name, value.to_string()),
            None => self,
        }
    }

    pub(super) fn with_flag(self, name: &str, value: bool) -> Self {
        if value { self.with(name, "1") } else { self }
    }

    pub(super) fn closed(self) -> String {
        self.0 + "/>"
    }

    pub(super) fn around(self, prefix: &str, name: &str, content: &str) -> String {
        if content.is_empty() {
            return self.closed();
        }
        format!("{}>{content}</{prefix}{name}>", self.0)
    }
}

fn criteria_xml(criteria: &FilterCriteria, prefix: &str) -> OmResult<String> {
    Ok(match criteria {
        FilterCriteria::Values {
            blank,
            values,
            dates,
        } => {
            let mut content = String::new();
            for value in values {
                content += &Tag::new(prefix, "filter")
                    .with("val", encode_attribute_text(value))
                    .closed();
            }
            for date in dates {
                let parts = [
                    ("month", date.month),
                    ("day", date.day),
                    ("hour", date.hour),
                    ("minute", date.minute),
                    ("second", date.second),
                ];
                let mut grouping = "year";
                let mut tag = Tag::new(prefix, "dateGroupItem").with("year", date.year.to_string());
                for (name, value) in parts {
                    let Some(value) = value else { break };
                    tag = tag.with(name, value.to_string());
                    grouping = name;
                }
                content += &tag.with("dateTimeGrouping", grouping).closed();
            }
            Tag::new(prefix, "filters")
                .with_flag("blank", *blank)
                .around(prefix, "filters", &content)
        }
        FilterCriteria::Custom { first, second } => {
            let condition = |condition: &FilterCondition| {
                let operator = match condition.operator {
                    FilterOperator::Equal => None,
                    FilterOperator::NotEqual => Some("notEqual"),
                    FilterOperator::Less => Some("lessThan"),
                    FilterOperator::LessOrEqual => Some("lessThanOrEqual"),
                    FilterOperator::Greater => Some("greaterThan"),
                    FilterOperator::GreaterOrEqual => Some("greaterThanOrEqual"),
                };
                Tag::new(prefix, "customFilter")
                    .with_some("operator", operator)
                    .with("val", encode_attribute_text(&condition.operand))
                    .closed()
            };
            let mut content = condition(first);
            if let Some((second, _)) = second {
                content += &condition(second);
            }
            Tag::new(prefix, "customFilters")
                .with_flag("and", second.as_ref().is_some_and(|(_, both)| *both))
                .around(prefix, "customFilters", &content)
        }
        FilterCriteria::Top {
            largest,
            percent,
            count,
            limit,
        } => Tag::new(prefix, "top10")
            .with_some("top", (!largest).then_some("0"))
            .with_flag("percent", *percent)
            .with("val", count.to_string())
            .with_some("filterVal", *limit)
            .closed(),
        FilterCriteria::Dynamic { kind, low, high } => Tag::new(prefix, "dynamicFilter")
            .with("type", kind)
            .with_some("val", *low)
            .with_some("maxVal", *high)
            .closed(),
        FilterCriteria::Color { format, is_font } => Tag::new(prefix, "colorFilter")
            .with_some("dxfId", *format)
            .with_some("cellColor", is_font.then_some("0"))
            .closed(),
        FilterCriteria::Icon(icon) => {
            let tag = |prefix: &str| {
                Tag::new(prefix, "iconFilter")
                    .with("iconSet", icon.set.map_or(FIRST_ICONS, icon_set_name))
                    .with_some("iconId", icon.set.map(|_| icon.place))
            };
            if is_newer(*icon) {
                let condition = Tag::new(prefix, "customFilter").with("val", "").closed();
                let filters = Tag::new(prefix, "customFilters");
                let fallback = filters.around(prefix, "customFilters", &condition);
                with_fallback(tag("x14:"), &fallback)
            } else {
                tag(prefix).closed()
            }
        }
        FilterCriteria::Unknown => {
            return Err(OmError::invalid_state(
                "a filter that was not read cannot be written anew",
            ));
        }
    })
}

/// The XML of a filter. What the old element has and the model does not know stays.
pub(crate) fn auto_filter_xml(
    filter: &AutoFilter,
    old: Option<(&Node, &[u8])>,
    prefix: &str,
) -> OmResult<Vec<u8>> {
    let mut content = Vec::new();
    for (index, column) in &filter.columns {
        let index = index.to_string();
        if let Some(source) = &column.source {
            let open = crate::xml_tree::start_tag_end(source)?;
            content.extend(with_attributes(&source[..open], &[("colId", Some(index))])?);
            content.extend(&source[open..]);
            continue;
        }
        let criteria = match &column.criteria {
            Some(criteria) => criteria_xml(criteria, prefix)?,
            None => String::new(),
        };
        content.extend(
            Tag::new(prefix, "filterColumn")
                .with("colId", index)
                .with_flag("hiddenButton", !column.shows_button)
                .around(prefix, "filterColumn", &criteria)
                .bytes(),
        );
    }
    if let Some(sort) = &filter.sort_state {
        let old = old.and_then(|(node, xml)| Some((node.child("sortState")?, xml)));
        content.extend(sort_state_xml(sort, old, prefix)?);
    }
    let others = old.into_iter().flat_map(|(node, xml)| {
        let others = node
            .children
            .iter()
            .filter(|child| !child.is("filterColumn") && !child.is("sortState"));
        others.map(|child| &xml[child.span.clone()])
    });
    for other in others {
        content.extend(other);
    }
    element_xml(
        "autoFilter",
        old,
        &[("ref", Some(rect_reference(&filter.range)))],
        content,
        prefix,
    )
}

/// A key of a sort order.
fn condition_tag(condition: &SortCondition, prefix: &str) -> Tag {
    let tag = Tag::new(prefix, "sortCondition").with_flag("descending", condition.descending);
    let tag = match &condition.by {
        SortBy::Value => tag,
        SortBy::CellColor(_) => tag.with("sortBy", "cellColor"),
        SortBy::FontColor(_) => tag.with("sortBy", "fontColor"),
        SortBy::Icon(_) => tag.with("sortBy", "icon"),
    };
    let tag = tag.with("ref", rect_reference(&condition.range)).with_some(
        "customList",
        condition.custom_list.as_deref().map(encode_attribute_text),
    );
    match &condition.by {
        SortBy::Value => tag,
        SortBy::CellColor(format) | SortBy::FontColor(format) => tag.with_some("dxfId", *format),
        SortBy::Icon(icon) => tag
            .with_some("iconSet", icon.set.map(icon_set_name))
            .with_some("iconId", icon.set.map(|_| icon.place)),
    }
}

/// The XML of a sort order.
pub(crate) fn sort_state_xml(
    sort: &SortState,
    old: Option<(&Node, &[u8])>,
    prefix: &str,
) -> OmResult<Vec<u8>> {
    let flag = |value: bool| value.then(|| "1".to_string());
    let mut content = String::new();
    for condition in &sort.conditions {
        content += &match condition.by {
            SortBy::Icon(icon) if is_newer(icon) => {
                let without_icon = SortCondition {
                    by: SortBy::Icon(IconChoice::NONE),
                    ..condition.clone()
                };
                let fallback = condition_tag(&without_icon, prefix).closed();
                with_fallback(condition_tag(condition, "x14:"), &fallback)
            }
            _ => condition_tag(condition, prefix).closed(),
        };
    }
    element_xml(
        "sortState",
        old,
        &[
            ("columnSort", flag(sort.sorts_columns)),
            ("caseSensitive", flag(sort.case_sensitive)),
            ("sortMethod", sort.by_stroke.then(|| "stroke".to_string())),
            ("ref", Some(rect_reference(&sort.range))),
        ],
        content.into_bytes(),
        prefix,
    )
}

/// An element with new content and some attributes changed, or a new element.
pub(crate) fn element_xml(
    name: &str,
    old: Option<(&Node, &[u8])>,
    attributes: &[(&'static str, Option<String>)],
    content: Vec<u8>,
    prefix: &str,
) -> OmResult<Vec<u8>> {
    let new = format!("<{prefix}{name}>");
    let open = old.map_or(new.as_bytes(), |(node, xml)| &xml[node.open.clone()]);
    let mut element = with_attributes(open, attributes)?;
    let is_closed = element.ends_with(b"/>");
    if content.is_empty() {
        if !is_closed {
            element.pop();
            element.extend(b"/>");
        }
        return Ok(element);
    }
    if is_closed {
        element.truncate(element.len() - 2);
        element.push(b'>');
    }
    element.extend(content);
    let tag_name = element[1..]
        .split(|byte| matches!(byte, b' ' | b'>'))
        .next()
        .unwrap_or_default()
        .to_vec();
    element.extend(b"</");
    element.extend(tag_name);
    element.push(b'>');
    Ok(element)
}
