//! Colors that filters and sort orders look for, which files keep as differential formats.

use std::collections::BTreeMap;

use excel_model::{FilterCriteria, SortBy, SortState, StyleColor, WorksheetData};
use office_common::{OmError, OmResult, RichTextValue};

use super::super::xml_tree::parse_node;
use super::super::{DxfSummary, LoadedXlsxWorkbook};
use super::{WorkbookColors, stated_color};

/// What a filter or a sort order looks for in the fill or the font of cells.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SoughtColor {
    /// Cells without a fill.
    None,
    /// `0xRRGGBB`.
    Rgb(u32),
}

/// The child of a format's child, and its place among the others.
fn part<'f>(
    format: &'f DxfSummary,
    child: &str,
    part: &str,
) -> Option<(usize, usize, &'f BTreeMap<String, String>)> {
    let first = format.child_names.iter().position(|name| name == child)?;
    let names = format.nested_child_names.get(first)?;
    let second = names.iter().position(|name| name == part)?;
    let attributes = format.nested_child_attr_maps.get(first)?.get(second)?;
    Some((first, second, attributes))
}

fn stated(attributes: &BTreeMap<String, String>) -> Option<StyleColor> {
    stated_color(|name| attributes.get(name).map(String::as_str))
}

/// The color of a format. That of a font is written as a fill too, and unlike in the formats of
/// rules a fill has it in the foreground.
fn color_of(format: &DxfSummary, colors: &WorkbookColors) -> Option<SoughtColor> {
    let Some((fill, pattern, attributes)) = part(format, "fill", "patternFill") else {
        let (_, _, color) = part(format, "font", "color")?;
        return colors.rgb(&stated(color)?).map(SoughtColor::Rgb);
    };
    match attributes.get("patternType").map(String::as_str) {
        Some("none") => return Some(SoughtColor::None),
        Some("solid") | None => {}
        Some(_) => return None,
    }
    let names = format.grandchild_names.get(fill)?.get(pattern)?;
    let color = ["fgColor", "bgColor"].iter().find_map(|wanted| {
        let place = names.iter().position(|name| name == wanted)?;
        let attributes = format.grandchild_attr_maps.get(fill)?.get(pattern)?;
        stated(attributes.get(place)?)
    })?;
    colors.rgb(&color).map(SoughtColor::Rgb)
}

/// The formats of the filters and sort orders of a worksheet.
pub(super) fn sought_formats(worksheet: &WorksheetData) -> impl Iterator<Item = u32> + '_ {
    let owners = &worksheet.structural_owners;
    let tables = &owners.tables;
    let filters = || {
        let of_tables = tables.iter().filter_map(|table| table.auto_filter.as_ref());
        owners.auto_filter.iter().chain(of_tables)
    };
    let of_filters = filters()
        .flat_map(|filter| filter.columns.values())
        .filter_map(|column| match column.criteria {
            Some(FilterCriteria::Color { format, .. }) => format,
            _ => None,
        });
    let of_order = |by: &SortBy| match by {
        SortBy::CellColor(format) | SortBy::FontColor(format) => *format,
        _ => None,
    };
    let of_orders = filters()
        .filter_map(|filter| filter.sort_state.as_ref())
        .chain(tables.iter().filter_map(|table| table.sort_state.as_ref()))
        .chain(&owners.sort_state)
        .flat_map(|order: &SortState| &order.conditions)
        .filter_map(move |condition| of_order(&condition.by));
    let of_drafts = owners
        .sort_drafts
        .values()
        .flat_map(|draft| &draft.keys)
        .filter_map(move |key| of_order(&key.condition.by));
    of_filters.chain(of_orders).chain(of_drafts)
}

/// The font colors that the parts of a text state, and `None` for a part that leaves it to the cell.
pub fn text_colors(text: &RichTextValue) -> Vec<Option<StyleColor>> {
    let Ok(item) = parse_node(text.raw_item_xml(), None) else {
        return vec![None];
    };
    let runs = item.children.iter().filter(|child| child.is("r"));
    let colors = runs
        .map(|run| {
            let color = run.child("rPr")?.child("color")?;
            stated_color(|name| color.attribute(name))
        })
        .collect::<Vec<_>>();
    if colors.is_empty() {
        vec![None]
    } else {
        colors
    }
}

impl LoadedXlsxWorkbook {
    /// The color that a filter or a sort order looks for with a format, or `None` for a format
    /// that states no single color.
    pub fn sought_color(&self, format: u32) -> Option<SoughtColor> {
        let styles = self.support_parts.styles_summary.as_ref()?;
        let colors = WorkbookColors::new(&self.support_parts);
        color_of(styles.dxfs.get(format as usize)?, &colors)
    }

    /// The format that looks for a color. The stylesheet gains it where it has none like it.
    pub fn sought_color_format(&mut self, color: SoughtColor) -> OmResult<u32> {
        let format = self.edit_styles(|editor| editor.sought_format(color))?;
        format.ok_or_else(|| OmError::invalid_state("there is no format for a color"))
    }
}
