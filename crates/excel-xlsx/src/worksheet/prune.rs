//! Removing the worksheet containers a structural deletion left without content.
//!
//! The rewriter streams a worksheet, so it learns that every hyperlink or validation is gone only
//! after it wrote the element around them, and that an extension rule lost its ranges only when
//! it reaches the rule's last child. This pass takes those elements out.

use super::super::xml_error;
use super::super::xml_tree::{Element, parse_root, replace_spans};
use office_common::OmResult;
use quick_xml::events::BytesStart;
use std::ops::Range;

/// Drops the containers that a deletion emptied, extension rules and sparklines without ranges,
/// and the extension elements that held only them, and corrects `count` attributes.
pub(super) fn prune_emptied_containers(xml: Vec<u8>) -> OmResult<Vec<u8>> {
    let worksheet = parse_root(&xml, |local_name| {
        matches!(
            local_name,
            b"cols"
                | b"protectedRanges"
                | b"scenarios"
                | b"customSheetViews"
                | b"mergeCells"
                | b"dataValidations"
                | b"hyperlinks"
                | b"rowBreaks"
                | b"colBreaks"
                | b"cellWatches"
                | b"ignoredErrors"
                | b"extLst"
        )
    })?;
    let mut edits = Vec::new();
    for container in worksheet.iter().flat_map(|worksheet| &worksheet.children) {
        collect_edits(&xml, container, &mut edits)?;
    }
    if edits.is_empty() {
        return Ok(xml);
    }
    Ok(replace_spans(&xml, edits))
}

/// Records the edits for an element, and whether it stays.
fn collect_edits(
    xml: &[u8],
    element: &Element,
    edits: &mut Vec<(Range<usize>, Vec<u8>)>,
) -> OmResult<bool> {
    let first_edit = edits.len();
    let mut remaining = 0;
    let mut manual = 0;
    let mut lost_ranges = false;
    let mut lost_sparklines = false;
    for child in &element.children {
        if collect_edits(xml, child, edits)? {
            remaining += 1;
            manual += usize::from(is_manual(&xml[child.open.clone()]));
        } else {
            lost_sparklines |= child.local_name == b"sparklines";
        }
        lost_ranges |= child.local_name == b"sqref" && child.children.is_empty() && !child.has_text;
    }
    let removed = match element.local_name.as_slice() {
        b"dataValidation" | b"conditionalFormatting" | b"sparkline" => lost_ranges,
        b"ignoredError" => lost_ranges,
        b"sparklineGroup" => lost_sparklines,
        b"cols"
        | b"protectedRanges"
        | b"scenario"
        | b"scenarios"
        | b"mergeCells"
        | b"dataValidations"
        | b"hyperlinks"
        | b"rowBreaks"
        | b"colBreaks"
        | b"cellWatches"
        | b"ignoredErrors"
        | b"conditionalFormattings"
        | b"sparklines"
        | b"sparklineGroups" => remaining == 0,
        // Extensions that never had such content stay as they are.
        b"ext" | b"extLst" => remaining == 0 && !element.children.is_empty(),
        _ => false,
    };
    if removed {
        edits.truncate(first_edit);
        edits.push((element.span.clone(), Vec::new()));
        return Ok(false);
    }
    if matches!(
        element.local_name.as_slice(),
        b"mergeCells" | b"dataValidations" | b"rowBreaks" | b"colBreaks" | b"scenario"
    ) && let Some(open) = with_counts(&xml[element.open.clone()], remaining, manual)?
    {
        edits.push((element.open.clone(), open));
    }
    Ok(true)
}

/// Whether the tag of a page break says that the user set it.
fn is_manual(tag: &[u8]) -> bool {
    [b" man=\"1\"".as_slice(), b" man=\"true\"", b" man='1'"]
        .iter()
        .any(|flag| tag.windows(flag.len()).any(|window| window == *flag))
}

/// A start tag with its `count` and `manualBreakCount` attributes set, unless it has none or they
/// are right already.
fn with_counts(tag: &[u8], count: usize, manual: usize) -> OmResult<Option<Vec<u8>>> {
    let content = tag
        .strip_prefix(b"<")
        .and_then(|tag| tag.strip_suffix(b">"))
        .unwrap_or(tag);
    let text = String::from_utf8_lossy(content);
    let element = BytesStart::from_content(text.as_ref(), xml_name_length(content));
    let (count, manual) = (count.to_string(), manual.to_string());
    let mut changed =
        BytesStart::new(String::from_utf8_lossy(element.name().as_ref()).into_owned());
    let mut differs = false;
    for attribute in element.attributes() {
        let attribute = attribute.map_err(xml_error)?;
        let (name, value) = match attribute.key.as_ref() {
            b"count" => ("count", &count),
            b"manualBreakCount" => ("manualBreakCount", &manual),
            _ => {
                changed.push_attribute(attribute);
                continue;
            }
        };
        differs |= attribute.value.as_ref() != value.as_bytes();
        changed.push_attribute((name, value.as_str()));
    }
    Ok(differs.then(|| [b"<".as_slice(), changed.as_ref(), b">"].concat()))
}

fn xml_name_length(content: &[u8]) -> usize {
    content
        .iter()
        .position(u8::is_ascii_whitespace)
        .unwrap_or(content.len())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn prune(xml: &str) -> String {
        String::from_utf8(prune_emptied_containers(xml.as_bytes().to_vec()).unwrap()).unwrap()
    }

    #[test]
    fn empty_containers_and_rangeless_rules_go() {
        assert_eq!(
            prune(
                r#"<worksheet><sheetData><row r="1"/></sheetData><mergeCells count="1"></mergeCells><dataValidations count="2"><dataValidation sqref="A1"/></dataValidations><hyperlinks></hyperlinks><pageMargins left="1"/><extLst><ext uri="v"><x14:dataValidations count="1"><x14:dataValidation><xm:sqref></xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>"#
            ),
            r#"<worksheet><sheetData><row r="1"/></sheetData><dataValidations count="1"><dataValidation sqref="A1"/></dataValidations><pageMargins left="1"/></worksheet>"#
        );
    }

    #[test]
    fn other_content_keeps_its_bytes() {
        let xml = r#"<worksheet><sheetData/><hyperlinks><hyperlink ref="A1"/></hyperlinks><extLst><ext uri="a"/><ext uri="v"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule id="{1}"/><xm:sqref>A1</xm:sqref></x14:conditionalFormatting><x14:conditionalFormatting><xm:sqref/></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>"#;
        assert_eq!(
            prune(xml),
            xml.replace(
                "<x14:conditionalFormatting><xm:sqref/></x14:conditionalFormatting>",
                ""
            )
        );
    }
}
