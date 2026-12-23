//! Reads and writes the sparklines of a worksheet, which are among its extensions.

use super::cells::{parse_bounded_a1_rect, rect_reference};
use super::extensions::ExtensionRules;
use super::layout_changes::Child;
use super::validations::{formula_content, formula_from_file};
use crate::xml_tree::{Node, Space, parse_node, replace_spans};
use excel_model::{Sparkline, SparklineGroup, SparklineLook, WorksheetData, derived_guid};
use office_common::{OmResult, Rect};
use quick_xml::escape::escape;

const GROUP_ID_NAMESPACE: &str = "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2";

/// Reads the sparklines of a worksheet whose elements are in `root`.
pub(super) fn read_sparklines(root: &Node, xml: &[u8]) -> Vec<SparklineGroup> {
    let extensions = root
        .children
        .iter()
        .filter(|child| child.is_in(Space::Main, "extLst"))
        .flat_map(|list| &list.children)
        .flat_map(|extension| &extension.children);
    let groups = extensions
        .filter(|child| child.is_in(Space::X14, "sparklineGroups"))
        .flat_map(|container| &container.children)
        .filter(|child| child.is_in(Space::X14, "sparklineGroup"));
    let groups = groups.zip(1..).map(|(node, key)| SparklineGroup {
        key,
        source: Some(xml[node.span.clone()].to_vec()),
        ..read_group(node)
    });
    groups.collect()
}

fn named<'a>(node: &'a Node, name: &str) -> Option<&'a Node> {
    let mut children = node.children.iter();
    children.find(|child| child.local_name == name.as_bytes())
}

/// A group as the file has it, by names without namespaces, for elements on their own.
fn read_group(node: &Node) -> SparklineGroup {
    let colors = node.children.iter().filter_map(|child| {
        let name = std::str::from_utf8(&child.local_name).ok()?;
        let attributes = child.own_attributes().cloned().collect();
        name.starts_with("color")
            .then(|| (name.to_string(), attributes))
    });
    let formula = |node: &Node| named(node, "f").and_then(|node| formula_from_file(&node.text));
    let sparklines = named(node, "sparklines").into_iter();
    let sparklines = sparklines.flat_map(|sparklines| &sparklines.children);
    let sparklines = sparklines.filter_map(|node| {
        Some(Sparkline {
            cell: cell_of(node)?,
            data: formula(node),
        })
    });
    SparklineGroup {
        key: 0,
        look: SparklineLook {
            attributes: node.own_attributes().cloned().collect(),
            colors: colors.collect(),
        },
        dates: formula(node),
        sparklines: sparklines.collect(),
        source: None,
    }
}

/// The one cell that a sparkline is in. An element that names none is no sparkline.
fn cell_of(node: &Node) -> Option<(u32, u32)> {
    if node.local_name != b"sparkline" {
        return None;
    }
    let place = named(node, "sqref")?.text.trim();
    let range = parse_bounded_a1_rect(place, "", "sparkline").ok()?;
    let cell = (range.row_first, range.col_first);
    (range == Rect::single_cell(cell.0, cell.1)).then_some(cell)
}

fn sparkline_xml(sparkline: &Sparkline, prefix: &str) -> String {
    let (row, col) = sparkline.cell;
    let cell = rect_reference(&Rect::single_cell(row, col));
    let data = formula_xml(sparkline.data.as_deref());
    format!("<{prefix}sparkline>{data}<xm:sqref>{cell}</xm:sqref></{prefix}sparkline>")
}

fn formula_xml(formula: Option<&str>) -> String {
    formula.map_or(String::new(), |formula| {
        format!("<xm:f>{}</xm:f>", formula_content(formula))
    })
}

fn list_xml(sparklines: String, prefix: &str) -> String {
    format!("<{prefix}sparklines>{sparklines}</{prefix}sparklines>")
}

/// The element that a group was read from, with its formulas and sparklines as they are now.
fn patched(group: &SparklineGroup, source: &[u8], prefix: &str) -> OmResult<Vec<u8>> {
    let node = parse_node(source, None)?;
    let old = read_group(&node);
    let mut edits = Vec::new();
    if old.dates != group.dates
        && let Some(dates) = named(&node, "f")
    {
        let new = formula_xml(group.dates.as_deref());
        edits.push((dates.span.clone(), new.into_bytes()));
    }
    if old.sparklines != group.sparklines
        && let Some(list) = named(&node, "sparklines")
    {
        let xml = |node: &Node| String::from_utf8_lossy(&source[node.span.clone()]).into_owned();
        let nodes = list.children.iter();
        let (known, unknown) = nodes.partition::<Vec<_>, _>(|node| cell_of(node).is_some());
        // The sparklines that did not change keep their elements.
        let mut known = old.sparklines.iter().zip(known).peekable();
        let mut sparklines = String::new();
        for sparkline in &group.sparklines {
            while known.next_if(|(old, _)| *old != sparkline).is_some() {}
            sparklines += &match known.next() {
                Some((_, node)) => xml(node),
                None => sparkline_xml(sparkline, prefix),
            };
        }
        sparklines.extend(unknown.into_iter().map(xml));
        edits.push((list.span.clone(), list_xml(sparklines, prefix).into_bytes()));
    }
    Ok(replace_spans(source, edits))
}

/// The XML of a group that is new on the worksheet.
fn group_xml(group: &SparklineGroup, id: Option<(&str, String)>, prefix: &str) -> String {
    let attributes = |attributes: &[(String, String)]| {
        let attributes = attributes.iter();
        let attributes =
            attributes.map(|(name, value)| format!(" {name}=\"{}\"", escape(value.as_str())));
        attributes.collect::<String>()
    };
    let look = &group.look;
    let id = id.map_or(String::new(), |(prefix, id)| {
        format!(" xmlns:{prefix}=\"{GROUP_ID_NAMESPACE}\" {prefix}:uid=\"{id}\"")
    });
    let colors = look.colors.iter();
    let colors = colors.map(|(name, color)| format!("<{prefix}{name}{}/>", attributes(color)));
    let sparklines = group.sparklines.iter();
    let sparklines = sparklines.map(|sparkline| sparkline_xml(sparkline, prefix));
    format!(
        "<{prefix}sparklineGroup{}{id}>{}{}{}</{prefix}sparklineGroup>",
        attributes(&look.attributes),
        colors.collect::<String>(),
        formula_xml(group.dates.as_deref()),
        list_xml(sparklines.collect(), prefix),
    )
}

/// The prefix that a worksheet has for the identifiers of its groups. All have one, or none has.
fn id_prefix(xml: &[u8], children: &[Child]) -> Option<String> {
    let list = children
        .iter()
        .find(|child| child.local_name == b"extLst")?;
    let xml = String::from_utf8_lossy(&xml[list.span.clone()]);
    let (_, rest) = xml.split_once("sparklineGroup ")?;
    let (tag, _) = rest.split_once('>')?;
    let (before, _) = tag.split_once(":uid=")?;
    let prefix = before.rsplit(char::is_whitespace).next()?;
    Some(prefix.to_string())
}

/// The sparklines of a worksheet for the list of its extensions, where the model changed them.
pub(super) fn write_sparklines<'a>(
    xml: &[u8],
    children: &[Child],
    worksheet: &'a WorksheetData,
) -> Option<ExtensionRules<'a>> {
    if !worksheet.layout_changes.sparklines {
        return None;
    }
    let id_prefix = id_prefix(xml, children);
    let groups = worksheet.sparkline_groups();
    Some(ExtensionRules {
        uri: "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}",
        container: "sparklineGroups",
        item: "sparklineGroup",
        counts_items: false,
        items: Box::new(move |prefix| {
            let items = groups.iter().map(|group| match &group.source {
                Some(source) => patched(group, source, prefix),
                None => {
                    let xml = group_xml(group, None, prefix);
                    let id = id_prefix.as_deref().map(|name| {
                        let key = group.key.to_string();
                        (name, derived_guid([xml.as_bytes(), key.as_bytes()]))
                    });
                    Ok(group_xml(group, id, prefix).into_bytes())
                }
            });
            items.collect()
        }),
    })
}

#[cfg(test)]
mod tests {
    use super::super::layout_changes::write_layout_changes;
    use super::*;
    use crate::xml_tree::{X14_NAMESPACE, XM_NAMESPACE};
    use excel_model::CopyPath;

    fn worksheet_xml(attributes: &str, groups: &str) -> String {
        format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"{attributes}><sheetData/>{groups}</worksheet>"#
        )
    }

    fn list(groups: &str) -> String {
        format!(
            r#"<extLst><ext uri="{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}" xmlns:x14="{X14_NAMESPACE}"><x14:sparklineGroups xmlns:xm="{XM_NAMESPACE}">{groups}</x14:sparklineGroups></ext></extLst>"#
        )
    }

    fn read(xml: &str) -> WorksheetData {
        let root = parse_node(xml.as_bytes(), None).unwrap();
        let mut worksheet = WorksheetData::default();
        worksheet.structural_owners.sparkline_groups = read_sparklines(&root, xml.as_bytes());
        worksheet
    }

    fn written(xml: &str, worksheet: &WorksheetData) -> String {
        let xml = write_layout_changes(xml.as_bytes().to_vec(), worksheet).unwrap();
        String::from_utf8(xml).unwrap()
    }

    fn cells(row_first: u32, row_last: u32) -> Rect {
        Rect {
            row_first,
            row_last,
            col_first: 7,
            col_last: 7,
        }
    }

    #[test]
    fn only_the_sparklines_that_change_are_written() {
        let first = r#"<x14:sparklineGroup type="column" new="1"><x14:colorSeries rgb="FF00B050"/><xm:f>S!A1:C1</xm:f><x14:sparklines><x14:sparkline><xm:f>S!A2:C2</xm:f><xm:sqref>$G$2</xm:sqref></x14:sparkline> <x14:sparkline><xm:sqref>$G$3</xm:sqref></x14:sparkline><x14:sparkline><xm:f>S!A2:C2</xm:f><xm:sqref>H1 H2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>"#;
        let second = r#"<x14:sparklineGroup high='1'><x14:sparklines><x14:sparkline><xm:f>S!A5:C5</xm:f><xm:sqref>I5</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>"#;
        let xml = worksheet_xml("", &list(&format!("{first}{second}")));
        let mut worksheet = read(&xml);
        assert_eq!(worksheet.sparkline_groups().len(), 2);
        assert_eq!(worksheet.sparkline_groups()[0].sparklines.len(), 2);
        assert_eq!(written(&xml, &worksheet), xml);

        let path = CopyPath::between(cells(2, 2), cells(4, 4), false);
        let copies = worksheet.copied_sparklines(&path);
        worksheet.put_sparklines(&[cells(3, 4)], copies);
        let changed = first.replace(
            r#" <x14:sparkline><xm:sqref>$G$3</xm:sqref></x14:sparkline>"#,
            r#"<x14:sparkline><xm:f>S!A4:C4</xm:f><xm:sqref>G4</xm:sqref></x14:sparkline>"#,
        );
        assert_eq!(
            written(&xml, &worksheet),
            worksheet_xml("", &list(&format!("{changed}{second}")))
        );

        worksheet.clear_sparklines(&[Rect {
            row_first: 1,
            row_last: 9,
            col_first: 1,
            col_last: 9,
        }]);
        assert_eq!(written(&xml, &worksheet), worksheet_xml("", ""));
    }

    #[test]
    fn groups_go_to_worksheets_with_other_prefixes_and_identifiers() {
        let names =
            r#" xmlns:xr2="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2""#;
        let xml = worksheet_xml(
            names,
            &list(
                r#"<x14:sparklineGroup displayEmptyCellsAs="gap" xr2:uid="{1}"><x14:colorLow theme="4" tint="0.4"/><xm:f>S!A1:C1</xm:f><x14:sparklines><x14:sparkline><xm:f>'A&amp;B'!A2:C2</xm:f><xm:sqref>G2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>"#,
            ),
        );
        let source = read(&xml);
        let path = CopyPath::between(cells(2, 2), cells(8, 8), false);
        let copies = source.copied_sparklines(&path).into_iter();
        let copies = copies.map(SparklineGroup::detached).collect::<Vec<_>>();

        let plain = worksheet_xml("", "");
        let mut worksheet = read(&plain);
        worksheet.put_sparklines(&[cells(8, 8)], copies.clone());
        let copy = r#"<x14:sparklineGroup displayEmptyCellsAs="gap"><x14:colorLow theme="4" tint="0.4"/><xm:f>S!A1:C1</xm:f><x14:sparklines><x14:sparkline><xm:f>'A&amp;B'!A8:C8</xm:f><xm:sqref>G8</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>"#;
        assert_eq!(written(&plain, &worksheet), worksheet_xml("", &list(copy)));

        let mut worksheet = read(&xml);
        worksheet.put_sparklines(&[cells(8, 8)], copies);
        let xml = written(&xml, &worksheet);
        assert_eq!(xml.matches(" xr2:uid=\"{").count(), 2, "{xml}");
        assert_eq!(xml.matches("xr2:uid=\"{1}\"").count(), 1, "{xml}");
        assert_eq!(read(&xml).sparkline_groups().len(), 2);
    }
}
