//! Cell formats: what a style of the stylesheet says, and styles for formats derived from it.
//!
//! [`CellFormat`] is the typed part of a `cellXfs` entry with its font, fill, and borders in place
//! of their indices. Values that the file names in words keep the file's names, so that one this
//! module does not know passes through.

mod colors;
mod differential;
mod editor;
mod sought_colors;

pub use colors::{ColorBase, StyleColor, WorkbookColors};
pub(crate) use colors::{color_attributes, stated_color};
pub use differential::{DifferentialFont, DifferentialFormat};
pub(crate) use editor::read_differential_formats;
pub use sought_colors::{SoughtColor, text_colors};

use super::chart_graph;
use super::dialect::{
    OoxmlRelationshipKind, TRANSITIONAL_SPREADSHEETML_NAMESPACE, relationship_type,
};
use super::{
    BorderSummary, CellFormatSummary, FillSummary, FontSummary, LoadedXlsxWorkbook,
    StylesheetSummary, WorkbookSupportRelationship, parse_stylesheet_summary,
};
use editor::{FirstFree, StylesheetEditor};
use excel_model::RuleFormat;
use office_common::{OmError, OmResult, StyleId};
use office_opc::{CompressionMethod, OpcPart};
use std::collections::{BTreeMap, BTreeSet};

const STYLES_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";

/// The number format of a style.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum NumberFormat {
    /// A format that has a number but no code in the stylesheet.
    BuiltIn(u64),
    Custom(String),
}

#[derive(Debug, Clone, PartialEq, Default)]
pub struct CellFont {
    pub name: Option<String>,
    pub size: Option<f64>,
    pub bold: bool,
    pub italic: bool,
    pub strikethrough: bool,
    /// `single`, `double`, `singleAccounting`, or `doubleAccounting`.
    pub underline: Option<String>,
    /// `superscript` or `subscript`.
    pub vertical_align: Option<String>,
    pub color: Option<StyleColor>,
}

#[derive(Debug, Clone, PartialEq, Default)]
pub enum CellFill {
    #[default]
    None,
    /// A solid fill shows its foreground. Other patterns draw their foreground on their background.
    Pattern {
        pattern: String,
        foreground: Option<StyleColor>,
        background: Option<StyleColor>,
    },
    Gradient {
        rectangular: bool,
    },
}

#[derive(Debug, Clone, PartialEq)]
pub struct BorderLine {
    pub style: String,
    pub color: Option<StyleColor>,
}

#[derive(Debug, Clone, PartialEq, Default)]
pub struct CellBorders {
    pub left: Option<BorderLine>,
    pub right: Option<BorderLine>,
    pub top: Option<BorderLine>,
    pub bottom: Option<BorderLine>,
    /// One line for both diagonals, of which either may be off.
    pub diagonal: Option<BorderLine>,
    pub diagonal_up: bool,
    pub diagonal_down: bool,
}

#[derive(Debug, Clone, PartialEq, Default)]
pub struct CellAlignment {
    pub horizontal: Option<String>,
    pub vertical: Option<String>,
    /// `0..=90` turns the text up, `91..=180` down by that less 90, and 255 stacks it.
    pub rotation: u32,
    pub wrap: bool,
    pub shrink: bool,
    pub indent: u32,
    /// 0 follows the text, 1 reads left to right, and 2 right to left.
    pub reading_order: u32,
}

#[derive(Debug, Clone, PartialEq)]
pub struct CellProtection {
    pub locked: bool,
    pub formula_hidden: bool,
}

impl Default for CellProtection {
    fn default() -> Self {
        Self {
            locked: true,
            formula_hidden: false,
        }
    }
}

#[derive(Debug, Clone, PartialEq)]
pub struct CellFormat {
    pub number_format: NumberFormat,
    pub font: CellFont,
    pub fill: CellFill,
    pub borders: CellBorders,
    pub alignment: CellAlignment,
    pub protection: CellProtection,
    /// Whether the content was typed with a `'` before it, which keeps it text.
    pub quote_prefix: bool,
    /// Whether the cell has the button that opens the items of a pivot table's field.
    pub pivot_button: bool,
}

impl Default for CellFormat {
    /// The format of a cell in a workbook without a stylesheet.
    fn default() -> Self {
        Self {
            number_format: NumberFormat::BuiltIn(0),
            font: CellFont {
                name: Some("Calibri".to_string()),
                size: Some(11.0),
                ..CellFont::default()
            },
            fill: CellFill::None,
            borders: CellBorders::default(),
            alignment: CellAlignment::default(),
            protection: CellProtection::default(),
            quote_prefix: false,
            pivot_button: false,
        }
    }
}

type Attributes = BTreeMap<String, String>;

fn is_true(value: Option<&String>) -> bool {
    value.is_some_and(|value| value == "1" || value == "true")
}

fn color(attributes: &Attributes) -> Option<StyleColor> {
    stated_color(|name| attributes.get(name).map(String::as_str))
}

fn cell_font(font: &FontSummary) -> CellFont {
    let child = |name: &str| {
        let index = font.child_names.iter().position(|child| child == name)?;
        font.child_attr_maps.get(index)
    };
    let value = |name: &str| child(name)?.get("val");
    let is_on = |name: &str| {
        child(name).is_some_and(|attributes| {
            attributes.get("val").is_none() || is_true(attributes.get("val"))
        })
    };
    CellFont {
        name: value("name").cloned(),
        size: value("sz").and_then(|size| size.trim().parse().ok()),
        bold: is_on("b"),
        italic: is_on("i"),
        strikethrough: is_on("strike"),
        underline: child("u")
            .map(|attributes| {
                attributes
                    .get("val")
                    .map_or_else(|| "single".to_string(), Clone::clone)
            })
            .filter(|underline| underline != "none"),
        vertical_align: value("vertAlign")
            .filter(|align| *align != "baseline")
            .cloned(),
        color: child("color").and_then(color),
    }
}

fn cell_fill(fill: &FillSummary) -> CellFill {
    let Some(name) = fill.child_names.first() else {
        return CellFill::None;
    };
    let attributes = fill.child_attr_maps.first();
    if name == "gradientFill" {
        return CellFill::Gradient {
            rectangular: attributes
                .and_then(|attributes| attributes.get("type"))
                .is_some_and(|kind| kind == "path"),
        };
    }
    let pattern = attributes
        .and_then(|attributes| attributes.get("patternType"))
        .map_or("none", String::as_str);
    if pattern == "none" {
        return CellFill::None;
    }
    let nested = |name: &str| {
        let index = fill
            .nested_child_names
            .first()?
            .iter()
            .position(|child| child == name)?;
        color(fill.nested_child_attr_maps.first()?.get(index)?)
    };
    CellFill::Pattern {
        pattern: pattern.to_string(),
        foreground: nested("fgColor"),
        background: nested("bgColor"),
    }
}

fn cell_borders(border: &BorderSummary, attributes: Option<&Attributes>) -> CellBorders {
    // Strict files may call the left and right borders `start` and `end`.
    let line = |names: [&str; 2]| {
        let index = border
            .child_names
            .iter()
            .position(|child| names.contains(&child.as_str()))?;
        let style = border.child_attr_maps.get(index)?.get("style")?;
        (style != "none").then(|| BorderLine {
            style: style.clone(),
            color: border
                .nested_child_names
                .get(index)
                .and_then(|names| names.iter().position(|name| name == "color"))
                .and_then(|nested| border.nested_child_attr_maps.get(index)?.get(nested))
                .and_then(color),
        })
    };
    let is_on = |name: &str| is_true(attributes.and_then(|attributes| attributes.get(name)));
    CellBorders {
        left: line(["left", "start"]),
        right: line(["right", "end"]),
        top: line(["top", "top"]),
        bottom: line(["bottom", "bottom"]),
        diagonal: line(["diagonal", "diagonal"]),
        diagonal_up: is_on("diagonalUp"),
        diagonal_down: is_on("diagonalDown"),
    }
}

fn cell_alignment(attributes: &Attributes) -> CellAlignment {
    let number = |name: &str| {
        attributes
            .get(name)
            .and_then(|value| value.trim().parse().ok())
            .unwrap_or(0)
    };
    CellAlignment {
        horizontal: attributes
            .get("horizontal")
            .filter(|value| *value != "general")
            .cloned(),
        vertical: attributes
            .get("vertical")
            .filter(|value| *value != "bottom")
            .cloned(),
        rotation: number("textRotation"),
        wrap: is_true(attributes.get("wrapText")),
        shrink: is_true(attributes.get("shrinkToFit")),
        indent: number("indent"),
        reading_order: number("readingOrder"),
    }
}

impl StylesheetSummary {
    pub fn cell_xf(&self, style: StyleId) -> Option<&CellFormatSummary> {
        // A cell whose style the stylesheet does not have shows the default one.
        self.cell_xfs
            .get(style.0 as usize)
            .or_else(|| self.cell_xfs.first())
    }

    /// The number format that has a number.
    pub fn number_format(&self, id: u64) -> NumberFormat {
        match self.custom_num_fmts.get(&id) {
            Some(code) => NumberFormat::Custom(code.clone()),
            None => NumberFormat::BuiltIn(id),
        }
    }

    /// What a style says.
    pub fn cell_format(&self, style: StyleId) -> CellFormat {
        let default = CellFormat::default();
        let Some(xf) = self.cell_xf(style) else {
            return default;
        };
        CellFormat {
            number_format: self.number_format(xf.num_fmt_id),
            font: self.fonts.get(xf.font_id).map_or(default.font, cell_font),
            fill: self.fills.get(xf.fill_id).map_or(default.fill, cell_fill),
            borders: self
                .borders
                .get(xf.border_id)
                .map_or(default.borders, |border| {
                    cell_borders(border, self.border_entry_attr_maps.get(xf.border_id))
                }),
            alignment: xf
                .alignment_attrs
                .as_ref()
                .map_or(default.alignment, cell_alignment),
            protection: xf
                .protection_attrs
                .as_ref()
                .map_or(default.protection, |attributes| CellProtection {
                    locked: attributes
                        .get("locked")
                        .is_none_or(|locked| is_true(Some(locked))),
                    formula_hidden: is_true(attributes.get("hidden")),
                }),
            quote_prefix: is_true(xf.attr_map.get("quotePrefix")),
            pivot_button: is_true(xf.attr_map.get("pivotButton")),
        }
    }
}

/// The styles that changes have led to, so that repeating one does not read the stylesheet again.
/// A stylesheet only grows, so they stay right.
#[derive(Debug, Clone, Default)]
pub(crate) struct DerivedStyles(BTreeMap<StyleId, Vec<(CellFormat, StyleId)>>);

/// What a stylesheet says does not depend on how often it was changed.
impl PartialEq for DerivedStyles {
    fn eq(&self, _: &Self) -> bool {
        true
    }
}

impl Eq for DerivedStyles {}

impl DerivedStyles {
    fn get(&self, style: StyleId, format: &CellFormat) -> Option<StyleId> {
        let known = self.0.get(&style)?;
        known
            .iter()
            .find(|known| known.0 == *format)
            .map(|known| known.1)
    }
}

/// Styles to derive formats from, and what to change in each.
pub struct StyleRequest<'a> {
    pub styles: BTreeSet<StyleId>,
    pub change: &'a dyn Fn(&mut CellFormat),
}

impl LoadedXlsxWorkbook {
    /// What a style of this workbook says.
    pub fn cell_format(&self, style: StyleId) -> CellFormat {
        self.support_parts
            .styles_summary
            .as_ref()
            .map_or_else(CellFormat::default, |styles| styles.cell_format(style))
    }

    /// The styles whose formats differ from the requested ones only by the change. The stylesheet
    /// gains an entry where it has none like it, and everything already in it stays.
    pub fn derive_styles(
        &mut self,
        requests: &[StyleRequest<'_>],
    ) -> OmResult<Vec<BTreeMap<StyleId, StyleId>>> {
        let changed = |styles: &LoadedXlsxWorkbook, style: StyleId, request: &StyleRequest<'_>| {
            let old = styles.cell_format(style);
            let mut new = old.clone();
            (request.change)(&mut new);
            (new != old).then_some(new)
        };
        let derived = self
            .support_parts
            .styles_summary
            .as_ref()
            .map(|summary| &summary.derived);
        let known = requests
            .iter()
            .map(|request| {
                request
                    .styles
                    .iter()
                    .map(|&style| match changed(self, style, request) {
                        Some(format) => Some((style, derived?.get(style, &format)?)),
                        None => Some((style, style)),
                    })
                    .collect::<Option<BTreeMap<_, _>>>()
            })
            .collect::<Option<Vec<_>>>();
        if let Some(known) = known {
            return Ok(known);
        }
        let results = self.edit_styles(|editor| {
            requests
                .iter()
                .map(|request| {
                    request
                        .styles
                        .iter()
                        .map(|&style| Ok((style, editor.derive(style, request.change)?)))
                        .collect::<OmResult<BTreeMap<_, _>>>()
                })
                .collect::<OmResult<Vec<_>>>()
        })?;
        for (request, result) in requests.iter().zip(&results) {
            for (&style, &new) in result {
                let Some(format) = changed(self, style, request) else {
                    continue;
                };
                if let Some(summary) = &mut self.support_parts.styles_summary
                    && summary.derived.get(style, &format).is_none()
                {
                    summary
                        .derived
                        .0
                        .entry(style)
                        .or_default()
                        .push((format, new));
                }
            }
        }
        Ok(results)
    }

    /// Styles of this workbook that look like the given ones of another workbook. Theme colors
    /// keep their place in the theme, as when Excel pastes into another workbook.
    pub fn import_styles(
        &mut self,
        source: &LoadedXlsxWorkbook,
        styles: &BTreeSet<StyleId>,
    ) -> OmResult<BTreeMap<StyleId, StyleId>> {
        if let Some(summary) = self.same_stylesheet(source)
            && let Some(StyleId(last)) = styles.last()
            && (*last as usize) < summary.cell_xfs.len()
        {
            return Ok(styles.iter().map(|&style| (style, style)).collect());
        }
        self.edit_styles_from(source, |editor, source, colors| {
            styles
                .iter()
                .map(|&style| Ok((style, editor.import(source, colors, style)?)))
                .collect()
        })
    }

    /// Differential formats of this workbook that say the same as those of another workbook, or
    /// `None` for one that says nothing.
    pub(super) fn import_differential_formats(
        &mut self,
        source: &LoadedXlsxWorkbook,
        formats: &BTreeSet<u32>,
    ) -> OmResult<BTreeMap<u32, Option<u32>>> {
        if formats.is_empty() {
            return Ok(BTreeMap::new());
        }
        if let Some(summary) = self.same_stylesheet(source)
            && let Some(last) = formats.last()
            && (*last as usize) < summary.dxfs.len()
        {
            let same = |&format| (format, Some(format));
            return Ok(formats.iter().map(same).collect());
        }
        self.edit_styles_from(source, |editor, source, colors| {
            formats
                .iter()
                .map(|&format| {
                    let new = editor.import_differential(source, colors, format)?;
                    Ok((format, new))
                })
                .collect()
        })
    }

    /// The number that a format has in the stylesheet, which gains the format if it is not there.
    pub fn number_format_id(&mut self, format: &NumberFormat) -> OmResult<u32> {
        let id = self.edit_styles(|editor| editor.number_format_id(format))?;
        u32::try_from(id).map_err(|_| OmError::unsupported("there is no number for a format"))
    }

    /// Number formats of this workbook that are the same as those of another workbook.
    pub(super) fn import_number_formats(
        &mut self,
        source: &LoadedXlsxWorkbook,
        formats: &BTreeSet<u32>,
    ) -> OmResult<BTreeMap<u32, u32>> {
        if formats.is_empty() || self.same_stylesheet(source).is_some() {
            return Ok(formats.iter().map(|&format| (format, format)).collect());
        }
        self.edit_styles_from(source, |editor, source, _| {
            let formats = formats.iter();
            formats
                .map(|&format| Ok((format, editor.import_number_format(source, format)?)))
                .collect()
        })
    }

    /// The stylesheet, if that of another workbook is the same to the letter, as it is after
    /// [`Self::empty_workbook`]. Its numbers mean the same in both.
    fn same_stylesheet(&self, other: &Self) -> Option<&StylesheetSummary> {
        let own = self.support_parts.styles_part_uri.as_deref()?;
        let others = other.support_parts.styles_part_uri.as_deref()?;
        let summary = self.support_parts.styles_summary.as_ref()?;
        let is_same = styles_bytes(self, own).ok()? == styles_bytes(other, others).ok()?;
        is_same.then_some(summary)
    }

    fn edit_styles_from<T>(
        &mut self,
        source: &LoadedXlsxWorkbook,
        edit: impl FnOnce(
            &mut StylesheetEditor<'_>,
            &StylesheetEditor<'_>,
            &WorkbookColors,
        ) -> OmResult<T>,
    ) -> OmResult<T> {
        let source_colors = WorkbookColors::new(&source.support_parts);
        let default_xml;
        let source_summary;
        let (source_xml, source_styles) = match (
            source.support_parts.styles_part_uri.as_deref(),
            source.support_parts.styles_summary.as_ref(),
        ) {
            (Some(part_uri), Some(summary)) => (styles_bytes(source, part_uri)?, summary),
            _ => {
                default_xml = editor::default_stylesheet(TRANSITIONAL_SPREADSHEETML_NAMESPACE);
                source_summary = parse_stylesheet_summary(&default_xml)?;
                (&default_xml[..], &source_summary)
            }
        };
        let source_editor = StylesheetEditor::new(source_xml, source_styles, FirstFree::default())?;
        self.edit_styles(|editor| edit(editor, &source_editor, &source_colors))
    }

    fn edit_styles<T>(
        &mut self,
        edit: impl FnOnce(&mut StylesheetEditor<'_>) -> OmResult<T>,
    ) -> OmResult<T> {
        let default_xml;
        let default_summary;
        let part_uri = self.support_parts.styles_part_uri.as_deref();
        let (xml, summary) = match (part_uri, self.support_parts.styles_summary.as_ref()) {
            (Some(part_uri), Some(summary)) => (styles_bytes(self, part_uri)?, summary),
            _ => {
                default_xml = editor::default_stylesheet(TRANSITIONAL_SPREADSHEETML_NAMESPACE);
                default_summary = parse_stylesheet_summary(&default_xml)?;
                (&default_xml[..], &default_summary)
            }
        };
        let mut editor = StylesheetEditor::new(xml, summary, self.first_free_entries())?;
        let result = edit(&mut editor)?;
        let Some(xml) = editor.finish()? else {
            return Ok(result);
        };
        let mut new_summary = parse_stylesheet_summary(&xml)?;
        new_summary.derived = summary.derived.clone();
        match part_uri {
            Some(part_uri) => {
                let part_uri = part_uri.to_string();
                self.package.replace_part_bytes(&part_uri, xml)?;
            }
            None => self.add_styles_part(xml)?,
        }
        self.support_parts.styles_summary = Some(new_summary);
        Ok(result)
    }

    /// The first numbers that no cell, row, column, or rule uses, where some use one that the
    /// stylesheet does not have. New entries start there so that those cells keep their look.
    fn first_free_entries(&self) -> FirstFree {
        let Some(summary) = self.support_parts.styles_summary.as_ref() else {
            return FirstFree::default();
        };
        let worksheets = self.state.worksheet_data().values();
        let styles = worksheets
            .clone()
            .flat_map(|data| {
                let owners = &data.structural_owners;
                data.cells
                    .values()
                    .filter_map(|cell| cell.style_id)
                    .chain(owners.row_styles.values().copied())
                    .chain(owners.column_styles.iter().map(|(_, style)| *style))
            })
            .map(|style| style.0 as usize)
            .filter(|style| *style >= summary.cell_xfs.len())
            .max()
            .map(|style| style + 1);
        let differential_formats = worksheets
            .flat_map(|data| {
                let rules = data.conditional_formats().iter();
                rules
                    .filter_map(|rule| match rule.format {
                        RuleFormat::Stylesheet(format) => Some(format),
                        _ => None,
                    })
                    .chain(sought_colors::sought_formats(data))
            })
            .map(|format| format as usize)
            .filter(|format| *format >= summary.dxfs.len())
            .max()
            .map_or(0, |format| format.saturating_add(1));
        FirstFree {
            styles,
            differential_formats,
        }
    }

    fn add_styles_part(&mut self, xml: Vec<u8>) -> OmResult<()> {
        let support = &self.support_parts;
        let missing = || OmError::invalid_state("the workbook part has no relationships");
        let workbook_part = support.workbook_part_uri.as_deref().ok_or_else(missing)?;
        let relationships_part = support
            .workbook_relationships_part_uri
            .clone()
            .ok_or_else(missing)?;
        let relationship_type = relationship_type(OoxmlRelationshipKind::Styles);
        let directory = workbook_part
            .rsplit_once('/')
            .map_or(String::new(), |(directory, _)| format!("{directory}/"));
        let part_uri = std::iter::once(format!("{directory}styles.xml"))
            .chain((1..).map(|index| format!("{directory}styles{index}.xml")))
            .find(|candidate| !self.package.contains(candidate))
            .expect("the search for a part name is unbounded");
        let target = chart_graph::relative_relationship_target(workbook_part, &part_uri);
        let bytes_of = |name: &str| {
            self.package
                .part(name)
                .map(|part| part.bytes.clone())
                .ok_or_else(|| OmError::invalid_state(format!("the package has no {name}")))
        };
        let content_types = chart_graph::append_content_type_override_if_missing(
            &bytes_of("[Content_Types].xml")?,
            &part_uri,
            STYLES_CONTENT_TYPE,
        )?;
        let relationships = bytes_of(&relationships_part)?;
        let mut used_ids = chart_graph::relationship_ids(&relationships)?;
        let id = chart_graph::next_relationship_id(&mut used_ids);
        let relationships =
            chart_graph::append_relationship(&relationships, &id, relationship_type, &target)?;
        self.package.add_part(OpcPart {
            name: part_uri.clone(),
            content_type: Some(STYLES_CONTENT_TYPE.to_string()),
            compression: CompressionMethod::Deflated,
            bytes: xml.into(),
        })?;
        self.package
            .replace_part_bytes("[Content_Types].xml", content_types)?;
        self.package
            .replace_part_bytes(&relationships_part, relationships)?;
        self.support_parts.styles_relationship = Some(WorkbookSupportRelationship {
            id,
            target: part_uri.clone(),
        });
        self.support_parts.styles_part_uri = Some(part_uri);
        chart_graph::invalidate_changed_preservation_snapshots(self);
        Ok(())
    }
}

fn styles_bytes<'a>(workbook: &'a LoadedXlsxWorkbook, part_uri: &str) -> OmResult<&'a [u8]> {
    workbook
        .package
        .part(part_uri)
        .map(|part| part.bytes.as_slice())
        .ok_or_else(|| OmError::invalid_state(format!("styles part is missing: {part_uri}")))
}
