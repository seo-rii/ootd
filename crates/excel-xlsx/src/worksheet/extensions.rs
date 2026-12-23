//! The extension list of a worksheet, where Excel 2010 and later put the rules that the first
//! version of the format has no place for.

use super::layout_changes::Child;
use crate::xml_tree::{Node, X14_NAMESPACE, XM_NAMESPACE, parse_node, with_attributes};
use office_common::OmResult;
use std::ops::Range;

/// Writes the items with the prefix that the names of the extension have.
type WriteItems<'a> = dyn Fn(&str) -> OmResult<Vec<Vec<u8>>> + 'a;

/// The rules of one kind, as they go into the extension list.
pub(super) struct ExtensionRules<'a> {
    /// What the `ext` element is known by.
    pub(super) uri: &'static str,
    /// The element around the rules, and the rules.
    pub(super) container: &'static str,
    pub(super) item: &'static str,
    pub(super) counts_items: bool,
    /// Writes the rules with this prefix for the extension's names.
    pub(super) items: Box<WriteItems<'a>>,
}

fn name_prefix(tag: &[u8]) -> String {
    let name = tag[1..]
        .split(|byte| byte.is_ascii_whitespace() || matches!(byte, b'>' | b'/'))
        .next()
        .unwrap_or_default();
    name.iter()
        .position(|byte| *byte == b':')
        .map_or(String::new(), |end| {
            String::from_utf8_lossy(&name[..=end]).into_owned()
        })
}

fn container_xml(
    rules: &ExtensionRules<'_>,
    old: Option<(&Node, &[u8])>,
) -> OmResult<Option<Vec<u8>>> {
    let prefix = old.map_or("x14:".to_string(), |(node, xml)| {
        name_prefix(&xml[node.open.clone()])
    });
    let items = (rules.items)(&prefix)?;
    if items.is_empty() {
        return Ok(None);
    }
    let new = format!("<{prefix}{}>", rules.container);
    let open = old.map_or(new.as_bytes(), |(node, xml)| &xml[node.open.clone()]);
    let mut attributes = vec![("xmlns:xm", Some(XM_NAMESPACE.to_string()))];
    if rules.counts_items {
        attributes.push(("count", Some(items.len().to_string())));
    }
    let mut element = with_attributes(open, &attributes)?;
    if element.ends_with(b"/>") {
        element.truncate(element.len() - 2);
        element.push(b'>');
    }
    element.extend(items.concat());
    if let Some((node, xml)) = old {
        let others = node
            .children
            .iter()
            .filter(|child| child.local_name != rules.item.as_bytes());
        for other in others {
            element.extend(&xml[other.span.clone()]);
        }
    }
    element.extend(format!("</{prefix}{}>", rules.container).bytes());
    Ok(Some(element))
}

/// The edit that gives the extension list these rules in the place of those that it has.
pub(super) fn extension_edit(
    xml: &[u8],
    children: &[Child],
    prefix: &str,
    wanted: &[ExtensionRules<'_>],
) -> OmResult<Option<(Range<usize>, Vec<u8>)>> {
    let Some(last) = children.last() else {
        return Ok(None);
    };
    let old = children.iter().find(|child| child.local_name == b"extLst");
    let list = old
        .map(|old| {
            let xml = &xml[old.span.clone()];
            Ok::<_, office_common::OmError>((parse_node(xml, None)?, xml))
        })
        .transpose()?;
    let mut extensions = Vec::<Vec<u8>>::new();
    let mut placed = vec![false; wanted.len()];
    if let Some((list, xml)) = &list {
        for extension in &list.children {
            let found = wanted.iter().enumerate().find_map(|(index, rules)| {
                let container = extension
                    .children
                    .iter()
                    .find(|child| child.local_name == rules.container.as_bytes())?;
                Some((index, rules, container))
            });
            let Some((index, rules, container)) = found else {
                extensions.push(xml[extension.span.clone()].to_vec());
                continue;
            };
            let is_first = !std::mem::replace(&mut placed[index], true);
            let new = if is_first {
                container_xml(rules, Some((container, xml)))?
            } else {
                None
            };
            if new.is_none() && extension.children.len() == 1 {
                continue;
            }
            extensions.push(
                [
                    &xml[extension.span.start..container.span.start],
                    &new.unwrap_or_default(),
                    &xml[container.span.end..extension.span.end],
                ]
                .concat(),
            );
        }
    }
    let mut added = Vec::new();
    for (rules, _) in wanted.iter().zip(placed).filter(|(_, placed)| !placed) {
        if let Some(container) = container_xml(rules, None)? {
            let open = format!(
                "<{prefix}ext uri=\"{}\" xmlns:x14=\"{X14_NAMESPACE}\">",
                rules.uri
            );
            let close = format!("</{prefix}ext>");
            added.push([open.as_bytes(), &container, close.as_bytes()].concat());
        }
    }
    added.extend(extensions);
    let span = old.map_or(last.span.end..last.span.end, |old| old.span.clone());
    if added.is_empty() {
        return Ok((!span.is_empty()).then_some((span, Vec::new())));
    }
    let new = format!("<{prefix}extLst>");
    let mut element = match &list {
        Some((list, xml)) => {
            let mut open = xml[list.open.clone()].to_vec();
            if open.ends_with(b"/>") {
                open.truncate(open.len() - 2);
                open.push(b'>');
            }
            open
        }
        None => new.into_bytes(),
    };
    let list_prefix = name_prefix(&element);
    element.extend(added.concat());
    element.extend(format!("</{list_prefix}extLst>").bytes());
    Ok(Some((span, element)))
}
