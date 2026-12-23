//! The format that a rule gives the cells that meet it: `Font`, `Interior`, `Borders`, and
//! `NumberFormat`. It states only what differs from the cell's own format, and what it does not
//! state reads as null.

use super::super::super::ExcelRuntime;
use super::super::super::calc::CellFormats;
use super::super::arguments::{integer_arg, refused, text_arg};
use super::super::formats::values;
use super::{RulePart, RulePlace, is_scale};
use excel_xlsx::{
    BorderLine, CellBorders, CellFill, CellFormat, DifferentialFormat, NumberFormat, WorkbookColors,
};
use office_common::{OmError, OmResult, OmValue};

/// A side of the cells of a rule.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum RuleBorder {
    Left,
    Right,
    Top,
    Bottom,
}

const BORDERS: [RuleBorder; 4] = [
    RuleBorder::Left,
    RuleBorder::Right,
    RuleBorder::Top,
    RuleBorder::Bottom,
];

/// The lines that Excel lets a rule draw.
const THIN_LINES: [&str; 6] = ["thin", "hair", "dashed", "dotted", "dashDot", "dashDotDot"];

impl RuleBorder {
    /// The side that `xlLeft`, `xlEdgeLeft`, and the like name.
    pub(super) fn from_args(args: &[OmValue]) -> OmResult<Self> {
        let [index] = args else {
            return Err(OmError::invalid_argument(
                "Borders.Item takes one Index argument",
            ));
        };
        Ok(match integer_arg(index, "Borders.Item Index")? {
            1 | 7 | -4131 => Self::Left,
            2 | 10 | -4152 => Self::Right,
            3 | 8 | -4160 => Self::Top,
            4 | 9 | -4107 => Self::Bottom,
            _ => {
                return Err(refused(
                    "Borders.Item Index",
                    "must be a side of the cell in a conditional format",
                ));
            }
        })
    }

    fn line(self, borders: &mut CellBorders) -> &mut Option<BorderLine> {
        match self {
            Self::Left => &mut borders.left,
            Self::Right => &mut borders.right,
            Self::Top => &mut borders.top,
            Self::Bottom => &mut borders.bottom,
        }
    }
}

/// Whether the rule says something about what a member of its font tells.
fn states_font(look: &DifferentialFormat, member: &str) -> bool {
    let font = &look.font;
    match member {
        "Name" => font.name.is_some(),
        "Size" => font.size.is_some(),
        "Bold" => font.bold.is_some(),
        "Italic" => font.italic.is_some(),
        "FontStyle" => font.bold.is_some() || font.italic.is_some(),
        "Strikethrough" => font.strikethrough.is_some(),
        "Underline" => font.underline.is_some(),
        "Superscript" | "Subscript" => font.vertical_align.is_some(),
        member if values::is_color_member(member) => font.color.is_some(),
        // Members that do not exist are told apart later.
        _ => true,
    }
}

/// Takes from a changed format what the member of the font is about.
fn state_font(look: &mut DifferentialFormat, format: CellFormat, member: &str) {
    let (stated, font) = (&mut look.font, format.font);
    match member {
        "Bold" => stated.bold = Some(font.bold),
        "Italic" => stated.italic = Some(font.italic),
        "FontStyle" => {
            stated.bold = Some(font.bold);
            stated.italic = Some(font.italic);
        }
        "Strikethrough" => stated.strikethrough = Some(font.strikethrough),
        "Underline" => stated.underline = font.underline.or_else(|| Some("none".to_string())),
        _ => stated.color = font.color,
    }
}

impl ExcelRuntime {
    /// The format of a rule that gives its cells one.
    pub(super) fn rule_look_of(&self, place: RulePlace) -> OmResult<DifferentialFormat> {
        let rule = self.rule(place)?;
        if is_scale(&rule.kind) {
            return Err(OmError::unsupported(
                "scales, bars, and icons give their cells no format",
            ));
        }
        Ok(self
            .runtime_workbook(place.workbook)?
            .loaded
            .rule_format(&rule.format))
    }

    fn change_rule_look(
        &mut self,
        place: RulePlace,
        change: &dyn Fn(&mut DifferentialFormat),
    ) -> OmResult<()> {
        let mut rule = self.rule(place)?.clone();
        rule.format = self
            .editable_workbook(place.workbook)?
            .loaded
            .derive_rule_format(&rule.format, rule.extension, change)?;
        self.store_rule(place, rule)
    }

    /// A member of the font, the fill, or the borders of a rule, or `None` where they have no
    /// such one.
    pub(super) fn rule_look_member(
        &self,
        place: RulePlace,
        part: RulePart,
        member: &str,
    ) -> OmResult<Option<OmValue>> {
        let mut look = self.rule_look_of(place)?;
        let runtime = self.runtime_workbook(place.workbook)?;
        let colors = WorkbookColors::new(&runtime.loaded.support_parts);
        let mut format = CellFormat::default();
        look.apply(&mut format);
        let side = match part {
            RulePart::Font => {
                return Ok(if states_font(&look, member) {
                    values::font_value(&format.font, &colors, member)
                } else {
                    Some(OmValue::Null)
                });
            }
            RulePart::Interior => {
                let value = values::interior_value(&format.fill, &colors, member)?;
                return Ok(value.map(|value| match look.fill {
                    Some(_) => value,
                    None => OmValue::Null,
                }));
            }
            RulePart::Border(side) => Some(side),
            _ => None,
        };
        if side.is_none() && member == "Count" {
            return Ok(Some(OmValue::Number(BORDERS.len() as f64)));
        }
        let mut value = None;
        for border in BORDERS {
            if side.is_some_and(|side| side != border) {
                continue;
            }
            let line = border.line(&mut look.borders).as_ref();
            let Some(shown) = values::border_value(line, &colors, member) else {
                return Ok(None);
            };
            let shown = if line.is_some() { shown } else { OmValue::Null };
            if *value.get_or_insert_with(|| shown.clone()) != shown {
                return Ok(Some(OmValue::Null));
            }
        }
        Ok(value)
    }

    /// Sets a member of the font, the fill, or the borders of a rule. False where they have no
    /// such one that a rule can set.
    pub(super) fn set_rule_look(
        &mut self,
        place: RulePlace,
        part: RulePart,
        member: &str,
        value: &OmValue,
    ) -> OmResult<bool> {
        self.rule_look_of(place)?;
        let runtime = self.runtime_workbook(place.workbook)?;
        let colors = WorkbookColors::new(&runtime.loaded.support_parts);
        let laid_out = |look: &DifferentialFormat| {
            let mut format = CellFormat::default();
            look.apply(&mut format);
            format
        };
        let side = match part {
            RulePart::Font => {
                if matches!(member, "Name" | "Size" | "Superscript" | "Subscript") {
                    return Err(refused(
                        &format!("Font.{member}"),
                        "cannot be changed by a conditional format",
                    ));
                }
                let Some(change) = values::font_change(member, value, &colors)? else {
                    return Ok(false);
                };
                self.change_rule_look(place, &|look| {
                    let mut format = laid_out(look);
                    change(&mut format);
                    state_font(look, format, member);
                })?;
                return Ok(true);
            }
            RulePart::Interior => {
                let Some(change) = values::interior_change(member, value, &colors)? else {
                    return Ok(false);
                };
                let can_empty = matches!(member, "Pattern" | "ColorIndex");
                self.change_rule_look(place, &|look| {
                    let mut format = laid_out(look);
                    change(&mut format);
                    if look.fill.is_some() || can_empty || format.fill != CellFill::None {
                        look.fill = Some(format.fill);
                    }
                })?;
                return Ok(true);
            }
            RulePart::Border(side) => Some(side),
            _ => None,
        };
        let Some(change) = values::border_change(member, value, &colors)? else {
            return Ok(false);
        };
        let sides = BORDERS
            .into_iter()
            .filter(|border| side.is_none_or(|side| side == *border))
            .collect::<Vec<_>>();
        let mut look = self.rule_look_of(place)?;
        for side in &sides {
            let line = change(side.line(&mut look.borders).as_ref());
            if line.is_some_and(|line| !THIN_LINES.contains(&line.style.as_str())) {
                return Err(refused(
                    &format!("Border.{member}"),
                    "must give a thin or a hair line in a conditional format",
                ));
            }
        }
        self.change_rule_look(place, &|look| {
            for side in &sides {
                let line = side.line(&mut look.borders);
                *line = change(line.as_ref());
            }
        })?;
        Ok(true)
    }

    pub(super) fn set_rule_number_format(
        &mut self,
        place: RulePlace,
        value: &OmValue,
        label: &str,
    ) -> OmResult<()> {
        let code = text_arg(value, label)?;
        let runtime = self.runtime_workbook(place.workbook)?;
        let formats = CellFormats::new(
            runtime.loaded.support_parts.styles_summary.as_ref(),
            self.calc_context(place.workbook)?,
        );
        let code = match formats.number_format_of(&code) {
            Some(NumberFormat::Custom(code)) => code,
            Some(NumberFormat::BuiltIn(_)) => code,
            None => return Err(refused(label, "is not a number format")),
        };
        self.change_rule_look(place, &|look| look.number_format = Some(code.clone()))
    }
}
