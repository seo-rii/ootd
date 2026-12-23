//! The formats of rules, which state only what differs from the cell's own format.

use super::super::LoadedXlsxWorkbook;
use super::editor::{
    inline_content, inline_node, portable_inline, read_differential_formats, stated_inline,
};
use super::{CellBorders, CellFill, CellFormat, NumberFormat, StyleColor, WorkbookColors};
use excel_model::{ConditionKind, ConditionalFormat, RuleFormat};
use office_common::{OmError, OmResult};

/// What a rule says about the font. Excel does not let rules change its name and size, but files
/// may state them.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct DifferentialFont {
    pub name: Option<String>,
    pub size: Option<f64>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub strikethrough: Option<bool>,
    /// `none` takes the line of the cell's own font away.
    pub underline: Option<String>,
    pub vertical_align: Option<String>,
    pub color: Option<StyleColor>,
}

#[derive(Debug, Clone, PartialEq, Default)]
pub struct DifferentialFormat {
    pub font: DifferentialFont,
    pub number_format: Option<String>,
    /// The color of a solid fill is its foreground, as in a cell's format.
    pub fill: Option<CellFill>,
    pub borders: CellBorders,
}

/// Tints are finite.
impl Eq for DifferentialFormat {}

impl DifferentialFormat {
    /// Puts what the rule says over a cell's format.
    pub fn apply(&self, format: &mut CellFormat) {
        let font = &mut format.font;
        let stated = &self.font;
        font.name = stated.name.clone().or(font.name.take());
        font.size = stated.size.or(font.size);
        font.bold = stated.bold.unwrap_or(font.bold);
        font.italic = stated.italic.unwrap_or(font.italic);
        font.strikethrough = stated.strikethrough.unwrap_or(font.strikethrough);
        if let Some(underline) = &stated.underline {
            font.underline = Some(underline.clone()).filter(|line| line != "none");
        }
        if let Some(align) = &stated.vertical_align {
            font.vertical_align = Some(align.clone()).filter(|align| align != "baseline");
        }
        font.color = stated.color.or(font.color);
        if let Some(code) = &self.number_format {
            format.number_format = NumberFormat::Custom(code.clone());
        }
        if let Some(fill) = &self.fill {
            format.fill = fill_over(fill, &format.fill);
        }
        let (lines, stated) = (&mut format.borders, &self.borders);
        for (line, stated) in [
            (&mut lines.left, &stated.left),
            (&mut lines.right, &stated.right),
            (&mut lines.top, &stated.top),
            (&mut lines.bottom, &stated.bottom),
        ] {
            if stated.is_some() {
                line.clone_from(stated);
            }
        }
    }
}

/// The fill of a rule over that of a cell, which keeps the colors that the rule leaves open.
fn fill_over(fill: &CellFill, own: &CellFill) -> CellFill {
    let CellFill::Pattern {
        pattern,
        foreground,
        background,
    } = fill
    else {
        return fill.clone();
    };
    let (own_foreground, own_background) = match own {
        CellFill::Pattern {
            pattern: own,
            foreground,
            background,
        } => {
            // The color behind the pattern is the foreground of a solid fill only.
            if (own == "solid") == (pattern == "solid") {
                (*foreground, *background)
            } else {
                (*background, *foreground)
            }
        }
        _ => (None, None),
    };
    CellFill::Pattern {
        pattern: pattern.clone(),
        foreground: foreground.or(own_foreground),
        background: background.or(own_background),
    }
}

impl LoadedXlsxWorkbook {
    /// What the format of a rule says.
    pub fn rule_format(&self, format: &RuleFormat) -> DifferentialFormat {
        match format {
            RuleFormat::None => DifferentialFormat::default(),
            RuleFormat::Stylesheet(id) => self
                .support_parts
                .styles_summary
                .as_ref()
                .and_then(|styles| styles.differential_formats.get(*id as usize).cloned())
                .unwrap_or_default(),
            RuleFormat::Inline(content) => read_differential_formats(
                &[
                    b"<styleSheet><dxfs><dxf>",
                    &content[..],
                    b"</dxf></dxfs></styleSheet>",
                ]
                .concat(),
            )
            .ok()
            .and_then(|formats| formats.into_iter().next())
            .unwrap_or_default(),
        }
    }

    /// The format of a rule after a change. The stylesheet gains an entry where it has none like
    /// it. `is_inline` tells that the rule is among a worksheet's extensions, which state their
    /// formats themselves.
    pub fn derive_rule_format(
        &mut self,
        format: &RuleFormat,
        is_inline: bool,
        change: &dyn Fn(&mut DifferentialFormat),
    ) -> OmResult<RuleFormat> {
        if !is_inline {
            let id = match format {
                RuleFormat::Stylesheet(id) => Some(*id),
                RuleFormat::None => None,
                RuleFormat::Inline(_) => {
                    return Err(OmError::invalid_state(
                        "a rule outside the extensions states its own format",
                    ));
                }
            };
            let id = self.edit_styles(|editor| editor.derive_differential(id, change))?;
            return Ok(id.map_or(RuleFormat::None, RuleFormat::Stylesheet));
        }
        let content = match self.inline_rule_format(format)? {
            RuleFormat::Inline(content) => content,
            _ => Vec::new(),
        };
        let content = self.edit_styles(|editor| {
            let mut node = inline_node(&content)?;
            editor.change_differential(&mut node, "", change)?;
            Ok(inline_content(&node))
        })?;
        Ok(if content.is_empty() {
            RuleFormat::None
        } else {
            RuleFormat::Inline(content)
        })
    }

    /// The same format as an extension states it.
    pub fn inline_rule_format(&self, format: &RuleFormat) -> OmResult<RuleFormat> {
        let RuleFormat::Stylesheet(id) = format else {
            return Ok(format.clone());
        };
        let part_uri = self.support_parts.styles_part_uri.as_deref();
        let Some(xml) = part_uri.and_then(|part_uri| self.package.part(part_uri)) else {
            return Ok(RuleFormat::None);
        };
        let content = stated_inline(&xml.bytes, *id)?;
        Ok(content.map_or(RuleFormat::None, RuleFormat::Inline))
    }

    /// The same rules for this workbook: with formats of its stylesheet, and with colors that mean
    /// the same here.
    pub fn import_conditional_formats(
        &mut self,
        source: &LoadedXlsxWorkbook,
        rules: &mut [ConditionalFormat],
    ) -> OmResult<()> {
        let colors = WorkbookColors::new(&source.support_parts);
        let used = rules
            .iter()
            .filter_map(|rule| match rule.format {
                RuleFormat::Stylesheet(id) => Some(id),
                _ => None,
            })
            .collect::<std::collections::BTreeSet<_>>();
        let imported = self.import_differential_formats(source, &used)?;
        for rule in rules {
            rule.format = match &rule.format {
                RuleFormat::None => RuleFormat::None,
                RuleFormat::Stylesheet(id) => imported
                    .get(id)
                    .copied()
                    .flatten()
                    .map_or(RuleFormat::None, RuleFormat::Stylesheet),
                RuleFormat::Inline(content) => {
                    RuleFormat::Inline(portable_inline(content, &colors)?)
                }
            };
            let mut stated = Vec::new();
            match &mut rule.kind {
                ConditionKind::ColorScale(points) => {
                    stated.extend(points.iter_mut().map(|point| &mut point.color));
                }
                ConditionKind::DataBar(bar) => {
                    stated.push(&mut bar.color);
                    if let Some(bar) = &mut bar.extended {
                        let others = [
                            &mut bar.border,
                            &mut bar.negative_color,
                            &mut bar.negative_border,
                            &mut bar.axis_color,
                        ];
                        stated.extend(others.into_iter().flatten());
                    }
                }
                _ => {}
            }
            for color in stated {
                *color = colors.portable(color);
            }
        }
        Ok(())
    }
}
