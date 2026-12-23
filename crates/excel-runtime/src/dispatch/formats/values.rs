//! Members of `Font`, `Interior`, `Border`, and the alignment of a range as values of a cell
//! format, in Excel's numbers.

use excel_xlsx::{
    BorderLine, CellAlignment, CellFill, CellFont, CellFormat, ColorBase, StyleColor,
    WorkbookColors,
};
use office_common::{OmError, OmErrorCode, OmResult, OmValue};

pub(super) type ChangeRef<'a> = Box<dyn Fn(&mut CellFormat) + 'a>;
pub(super) type Change = ChangeRef<'static>;

pub(super) const XL_NONE: i32 = -4142;
const XL_AUTOMATIC: i32 = -4105;
const XL_CONTINUOUS: i32 = 1;
const XL_DOUBLE: i32 = -4119;
const XL_SOLID: i32 = 1;
const XL_LINEAR_GRADIENT: i32 = 4000;
const XL_RECTANGULAR_GRADIENT: i32 = 4001;
pub(super) const XL_THIN: i32 = 2;
const XL_GENERAL: i32 = 1;
const XL_LEFT: i32 = -4131;
const XL_BOTTOM: i32 = -4107;
const XL_HORIZONTAL: i32 = -4128;
const XL_VERTICAL: i32 = -4166;
const XL_UPWARD: i32 = -4171;
const XL_DOWNWARD: i32 = -4170;
const XL_READING_ORDERS: [i32; 3] = [-5002, -5003, -5004];

/// The palette places that stand for the text and background colors of the system.
const SYSTEM_TEXT: ColorBase = ColorBase::Indexed(64);
const SYSTEM_BACKGROUND: ColorBase = ColorBase::Indexed(65);
const WHITE: u32 = 0xFF_FF_FF;

/// Line styles with the `LineStyle` and `Weight` that Excel gives them.
const LINES: [(&str, i32, i32); 13] = [
    ("thin", XL_CONTINUOUS, XL_THIN),
    ("hair", XL_CONTINUOUS, 1),
    ("medium", XL_CONTINUOUS, -4138),
    ("thick", XL_CONTINUOUS, 4),
    ("dashed", -4115, XL_THIN),
    ("mediumDashed", -4115, -4138),
    ("dotted", -4118, XL_THIN),
    ("double", XL_DOUBLE, 4),
    ("dashDot", 4, XL_THIN),
    ("mediumDashDot", 4, -4138),
    ("dashDotDot", 5, XL_THIN),
    ("mediumDashDotDot", 5, -4138),
    ("slantDashDot", 13, -4138),
];

const PATTERNS: [(&str, i32); 18] = [
    ("solid", XL_SOLID),
    ("mediumGray", -4125),
    ("darkGray", -4126),
    ("lightGray", -4124),
    ("gray125", 17),
    ("gray0625", 18),
    ("darkHorizontal", -4128),
    ("darkVertical", -4166),
    ("darkDown", -4121),
    ("darkUp", -4162),
    ("darkGrid", 9),
    ("darkTrellis", 10),
    ("lightHorizontal", 11),
    ("lightVertical", 12),
    ("lightDown", 13),
    ("lightUp", 14),
    ("lightGrid", 15),
    ("lightTrellis", 16),
];

const HORIZONTAL: [(&str, i32); 7] = [
    ("left", XL_LEFT),
    ("center", -4108),
    ("right", -4152),
    ("fill", 5),
    ("justify", -4130),
    ("centerContinuous", 7),
    ("distributed", -4117),
];

const VERTICAL: [(&str, i32); 4] = [
    ("top", -4160),
    ("center", -4108),
    ("justify", -4130),
    ("distributed", -4117),
];

const UNDERLINES: [(&str, i32); 4] = [
    ("single", 2),
    ("double", XL_DOUBLE),
    ("singleAccounting", 4),
    ("doubleAccounting", 5),
];

fn number(value: impl Into<f64>) -> OmValue {
    OmValue::Number(value.into())
}

/// Excel's number for a name in the file, or the one for no name.
fn number_of(names: &[(&str, i32)], name: Option<&str>, none: i32) -> OmValue {
    let known = name.and_then(|name| names.iter().find(|(known, _)| *known == name));
    number(known.map_or(none, |(_, value)| *value))
}

fn name_of(names: &[(&'static str, i32)], value: i32, member: &str) -> OmResult<&'static str> {
    names
        .iter()
        .find(|(_, known)| *known == value)
        .map(|(name, _)| *name)
        .ok_or_else(|| refused(member, "does not have that value"))
}

pub(super) fn refused(member: &str, detail: &str) -> OmError {
    OmError::new(OmErrorCode::InvalidArgument, format!("{member} {detail}"))
}

pub(super) fn number_arg(value: &OmValue, member: &str) -> OmResult<f64> {
    match value {
        OmValue::Number(number) if number.is_finite() => Ok(*number),
        OmValue::Bool(value) => Ok(if *value { -1.0 } else { 0.0 }),
        OmValue::Text(text) => text
            .trim()
            .parse::<f64>()
            .ok()
            .filter(|number| number.is_finite())
            .ok_or_else(|| OmError::type_mismatch(format!("{member} must be a number"))),
        _ => Err(OmError::type_mismatch(format!("{member} must be a number"))),
    }
}

pub(super) fn integer_arg(value: &OmValue, member: &str) -> OmResult<i32> {
    let number = number_arg(value, member)?.round_ties_even();
    if number.abs() > f64::from(i32::MAX) {
        return Err(refused(member, "is out of range"));
    }
    Ok(number as i32)
}

pub(super) fn bool_arg(value: &OmValue, member: &str) -> OmResult<bool> {
    Ok(number_arg(value, member)? != 0.0)
}

fn text_arg(value: &OmValue, member: &str) -> OmResult<String> {
    match value {
        OmValue::Text(text) if !text.is_empty() => Ok(text.clone()),
        _ => Err(OmError::type_mismatch(format!("{member} must be text"))),
    }
}

/// Between `0xRRGGBB` and the order in which Excel's object model counts.
fn swapped(rgb: u32) -> u32 {
    (rgb & 0xFF) << 16 | rgb & 0xFF00 | rgb >> 16 & 0xFF
}

fn system(base: ColorBase) -> StyleColor {
    StyleColor { base, tint: 0.0 }
}

/// `Color`, `ColorIndex`, `ThemeColor`, or `TintAndShade` of a color that may be left to the
/// system.
fn color_value(
    color: Option<&StyleColor>,
    colors: &WorkbookColors,
    automatic: u32,
    member: &str,
) -> OmValue {
    let rgb = color.and_then(|color| colors.rgb(color));
    match member {
        "Color" => number(swapped(rgb.unwrap_or(automatic))),
        "ColorIndex" => rgb.map_or(number(XL_AUTOMATIC), |rgb| {
            number(colors.closest_color_index(rgb))
        }),
        "ThemeColor" => match color.map(|color| color.base) {
            Some(ColorBase::Theme(place)) => number(place + 1),
            _ => OmValue::Empty,
        },
        _ => number(color.map_or(0.0, |color| color.tint)),
    }
}

/// A new value of one of a color's members.
#[derive(Clone, Copy)]
enum ColorChange {
    To(StyleColor),
    Automatic,
    None,
    Tint(f64),
}

fn color_change(
    kind: &str,
    value: &OmValue,
    colors: &WorkbookColors,
    member: &str,
) -> OmResult<ColorChange> {
    Ok(match kind {
        "Color" => {
            let rgb = integer_arg(value, member)?;
            let rgb = u32::try_from(rgb)
                .ok()
                .filter(|rgb| *rgb <= WHITE)
                .ok_or_else(|| refused(member, "must be a color from 0 to 16777215"))?;
            ColorChange::To(StyleColor::rgb(swapped(rgb)))
        }
        "ColorIndex" => match integer_arg(value, member)? {
            XL_NONE => ColorChange::None,
            XL_AUTOMATIC | 0 => ColorChange::Automatic,
            index => u32::try_from(index)
                .ok()
                .and_then(|index| colors.palette_color(index))
                .map(|rgb| ColorChange::To(StyleColor::rgb(rgb)))
                .ok_or_else(|| refused(member, "must be an index from 1 to 56"))?,
        },
        "ThemeColor" => {
            let place = integer_arg(value, member)?;
            if !(1..=12).contains(&place) {
                return Err(refused(member, "must be a theme color from 1 to 12"));
            }
            ColorChange::To(system(ColorBase::Theme(place as u32 - 1)))
        }
        _ => {
            let tint = number_arg(value, member)?;
            if !(-1.0..=1.0).contains(&tint) {
                return Err(refused(member, "must be from -1 to 1"));
            }
            ColorChange::Tint(tint)
        }
    })
}

/// A color after a change, where `automatic` is what a system color is called there.
fn changed_color(
    color: Option<StyleColor>,
    change: ColorChange,
    automatic: Option<StyleColor>,
) -> Option<StyleColor> {
    match change {
        ColorChange::To(color) => Some(color),
        ColorChange::Automatic | ColorChange::None => automatic,
        ColorChange::Tint(tint) => color.map(|color| StyleColor { tint, ..color }),
    }
}

fn is_color_member(member: &str) -> bool {
    matches!(
        member,
        "Color" | "ColorIndex" | "ThemeColor" | "TintAndShade"
    )
}

pub(super) fn font_value(
    font: &CellFont,
    colors: &WorkbookColors,
    member: &str,
) -> Option<OmValue> {
    Some(match member {
        "Name" => OmValue::Text(font.name.clone().unwrap_or_default()),
        "Size" => number(font.size.unwrap_or(11.0)),
        "Bold" => OmValue::Bool(font.bold),
        "Italic" => OmValue::Bool(font.italic),
        "Strikethrough" => OmValue::Bool(font.strikethrough),
        "Superscript" => OmValue::Bool(font.vertical_align.as_deref() == Some("superscript")),
        "Subscript" => OmValue::Bool(font.vertical_align.as_deref() == Some("subscript")),
        "Underline" => number_of(&UNDERLINES, font.underline.as_deref(), XL_NONE),
        "FontStyle" => OmValue::Text(
            match (font.bold, font.italic) {
                (true, true) => "Bold Italic",
                (true, false) => "Bold",
                (false, true) => "Italic",
                (false, false) => "Regular",
            }
            .to_string(),
        ),
        member if is_color_member(member) => color_value(font.color.as_ref(), colors, 0, member),
        _ => return None,
    })
}

pub(super) fn font_change(
    member: &str,
    value: &OmValue,
    colors: &WorkbookColors,
) -> OmResult<Option<Change>> {
    let label = format!("Font.{member}");
    Ok(Some(match member {
        "Name" => {
            let name = text_arg(value, &label)?;
            Box::new(move |format| format.font.name = Some(name.clone()))
        }
        "Size" => {
            let size = number_arg(value, &label)?;
            if !(1.0..=409.0).contains(&size) {
                return Err(refused(&label, "must be from 1 to 409"));
            }
            Box::new(move |format| format.font.size = Some(size))
        }
        "Bold" => {
            let is_on = bool_arg(value, &label)?;
            Box::new(move |format| format.font.bold = is_on)
        }
        "Italic" => {
            let is_on = bool_arg(value, &label)?;
            Box::new(move |format| format.font.italic = is_on)
        }
        "Strikethrough" => {
            let is_on = bool_arg(value, &label)?;
            Box::new(move |format| format.font.strikethrough = is_on)
        }
        "Superscript" | "Subscript" => {
            let is_on = bool_arg(value, &label)?;
            let align = member.to_lowercase();
            Box::new(move |format| {
                let current = &mut format.font.vertical_align;
                if is_on {
                    *current = Some(align.clone());
                } else if current.as_ref() == Some(&align) {
                    *current = None;
                }
            })
        }
        "Underline" => {
            let underline = match (value, integer_arg(value, &label)?) {
                (OmValue::Bool(true), _) => Some("single"),
                (OmValue::Bool(false), _) | (_, XL_NONE) => None,
                (_, value) => Some(name_of(&UNDERLINES, value, &label)?),
            };
            Box::new(move |format| format.font.underline = underline.map(str::to_string))
        }
        "FontStyle" => {
            let style = text_arg(value, &label)?.to_lowercase();
            let (bold, italic) = match style.as_str() {
                "regular" => (false, false),
                "bold" => (true, false),
                "italic" => (false, true),
                "bold italic" => (true, true),
                _ => {
                    return Err(refused(
                        &label,
                        "must be Regular, Bold, Italic, or Bold Italic",
                    ));
                }
            };
            Box::new(move |format| {
                format.font.bold = bold;
                format.font.italic = italic;
            })
        }
        member if is_color_member(member) => {
            let change = color_change(member, value, colors, &label)?;
            Box::new(move |format| {
                format.font.color = changed_color(format.font.color, change, None);
            })
        }
        _ => return Ok(None),
    }))
}

/// The color that a fill shows behind the text, and the color its pattern is drawn in. A solid
/// fill is drawn in the first one only.
fn fill_colors(fill: &CellFill) -> (Option<StyleColor>, Option<StyleColor>) {
    match fill {
        CellFill::Pattern {
            pattern,
            foreground,
            background,
        } if pattern == "solid" => (*foreground, *background),
        CellFill::Pattern {
            foreground,
            background,
            ..
        } => (*background, *foreground),
        CellFill::None | CellFill::Gradient { .. } => (None, None),
    }
}

fn pattern_fill(
    pattern: &str,
    color: Option<StyleColor>,
    pattern_color: Option<StyleColor>,
) -> CellFill {
    let (foreground, background) = if pattern == "solid" {
        (
            color.or(Some(system(SYSTEM_BACKGROUND))),
            pattern_color.or(Some(system(SYSTEM_TEXT))),
        )
    } else {
        (pattern_color, color)
    };
    CellFill::Pattern {
        pattern: pattern.to_string(),
        foreground,
        background,
    }
}

pub(super) fn interior_value(
    fill: &CellFill,
    colors: &WorkbookColors,
    member: &str,
) -> OmResult<Option<OmValue>> {
    let (color, pattern_color) = fill_colors(fill);
    Ok(Some(match member {
        "Pattern" => match fill {
            CellFill::None => number(XL_NONE),
            CellFill::Gradient { rectangular: false } => number(XL_LINEAR_GRADIENT),
            CellFill::Gradient { rectangular: true } => number(XL_RECTANGULAR_GRADIENT),
            CellFill::Pattern { pattern, .. } => number_of(&PATTERNS, Some(pattern), XL_NONE),
        },
        _ if matches!(fill, CellFill::Gradient { .. }) => {
            return Err(OmError::unsupported(format!(
                "Interior.{member} of a gradient fill is not implemented"
            )));
        }
        "ColorIndex" | "PatternColorIndex" if *fill == CellFill::None => number(XL_NONE),
        "PatternColor" => color_value(pattern_color.as_ref(), colors, 0, "Color"),
        "PatternColorIndex" => color_value(pattern_color.as_ref(), colors, 0, "ColorIndex"),
        "PatternThemeColor" => color_value(pattern_color.as_ref(), colors, 0, "ThemeColor"),
        "PatternTintAndShade" => color_value(pattern_color.as_ref(), colors, 0, "TintAndShade"),
        member if is_color_member(member) => color_value(color.as_ref(), colors, WHITE, member),
        _ => return Ok(None),
    }))
}

pub(super) fn interior_change(
    member: &str,
    value: &OmValue,
    colors: &WorkbookColors,
) -> OmResult<Option<Change>> {
    let label = format!("Interior.{member}");
    if member == "Pattern" {
        let pattern = match integer_arg(value, &label)? {
            XL_NONE => None,
            XL_AUTOMATIC => Some("solid"),
            value => Some(name_of(&PATTERNS, value, &label)?),
        };
        return Ok(Some(Box::new(move |format| {
            let (color, pattern_color) = fill_colors(&format.fill);
            format.fill = pattern.map_or(CellFill::None, |pattern| {
                pattern_fill(pattern, color, pattern_color)
            });
        })));
    }
    let (is_pattern, kind) = match member {
        "PatternColor" => (true, "Color"),
        "PatternColorIndex" => (true, "ColorIndex"),
        "PatternThemeColor" => (true, "ThemeColor"),
        "PatternTintAndShade" => (true, "TintAndShade"),
        member if is_color_member(member) => (false, member),
        _ => return Ok(None),
    };
    let change = color_change(kind, value, colors, &label)?;
    Ok(Some(Box::new(move |format| {
        let (color, pattern_color) = fill_colors(&format.fill);
        let pattern = match &format.fill {
            CellFill::Pattern { pattern, .. } => Some(pattern.clone()),
            CellFill::None | CellFill::Gradient { .. } => None,
        };
        format.fill = match (is_pattern, change, pattern) {
            (false, ColorChange::None | ColorChange::Automatic, _) => CellFill::None,
            (false, change @ ColorChange::To(_), pattern) => pattern_fill(
                pattern.as_deref().unwrap_or("solid"),
                changed_color(color, change, None),
                pattern_color,
            ),
            (false, change, Some(pattern)) => {
                pattern_fill(&pattern, changed_color(color, change, None), pattern_color)
            }
            (true, change, Some(pattern)) => {
                pattern_fill(&pattern, color, changed_color(pattern_color, change, None))
            }
            // Without a pattern there is nothing to draw in the color or to shade.
            (_, _, None) => return,
        };
    })))
}

/// `LineStyle` and `Weight` of a line in the file.
fn line_numbers(line: Option<&BorderLine>) -> (i32, i32) {
    let Some(line) = line else {
        return (XL_NONE, XL_THIN);
    };
    LINES
        .iter()
        .find(|(name, _, _)| *name == line.style)
        .map_or((XL_CONTINUOUS, XL_THIN), |(_, style, weight)| {
            (*style, *weight)
        })
}

pub(super) fn border_value(
    line: Option<&BorderLine>,
    colors: &WorkbookColors,
    member: &str,
) -> Option<OmValue> {
    Some(match member {
        "LineStyle" | "Value" | "_Default" => number(line_numbers(line).0),
        "Weight" => number(line_numbers(line).1),
        "ColorIndex" if line.is_none() => number(XL_NONE),
        member if is_color_member(member) => {
            color_value(line.and_then(|line| line.color.as_ref()), colors, 0, member)
        }
        _ => return None,
    })
}

pub(super) type LineChange = Box<dyn Fn(Option<&BorderLine>) -> Option<BorderLine>>;

pub(super) fn border_change(
    member: &str,
    value: &OmValue,
    colors: &WorkbookColors,
) -> OmResult<Option<LineChange>> {
    let label = format!("Border.{member}");
    let line_color = |line: Option<&BorderLine>| match line {
        Some(line) => line.color,
        None => Some(system(SYSTEM_TEXT)),
    };
    Ok(Some(match member {
        "LineStyle" | "Value" | "_Default" => {
            let style = match integer_arg(value, &label)? {
                XL_NONE | 0 => return Ok(Some(Box::new(|_| None))),
                XL_AUTOMATIC => XL_CONTINUOUS,
                style => style,
            };
            if !LINES.iter().any(|(_, known, _)| *known == style) {
                return Err(refused(&label, "does not have that value"));
            }
            Box::new(move |line| {
                let (_, weight) = line_numbers(line);
                let mut names = LINES.iter().filter(|(_, known, _)| *known == style);
                let name = names
                    .clone()
                    .find(|(_, _, known)| *known == weight)
                    .or_else(|| names.next())?
                    .0;
                Some(BorderLine {
                    style: name.to_string(),
                    color: line_color(line),
                })
            })
        }
        "Weight" => {
            let weight = integer_arg(value, &label)?;
            if ![1, XL_THIN, -4138, 4].contains(&weight) {
                return Err(refused(&label, "does not have that value"));
            }
            Box::new(move |line| {
                let (style, _) = line_numbers(line);
                // A weight that the line style does not come in makes the line continuous.
                let name = LINES
                    .iter()
                    .find(|(_, known, known_weight)| *known == style && *known_weight == weight)
                    .or_else(|| {
                        LINES.iter().find(|(_, known, known_weight)| {
                            *known == XL_CONTINUOUS && *known_weight == weight
                        })
                    })?
                    .0;
                Some(BorderLine {
                    style: name.to_string(),
                    color: line_color(line),
                })
            })
        }
        member if is_color_member(member) => {
            let change = color_change(member, value, colors, &label)?;
            Box::new(move |line| {
                if matches!(change, ColorChange::None)
                    || (line.is_none() && matches!(change, ColorChange::Tint(_)))
                {
                    return None;
                }
                Some(BorderLine {
                    style: line.map_or("thin", |line| &line.style).to_string(),
                    color: changed_color(line_color(line), change, Some(system(SYSTEM_TEXT))),
                })
            })
        }
        _ => return Ok(None),
    }))
}

pub(super) fn cell_value(format: &CellFormat, member: &str) -> Option<OmValue> {
    let alignment = &format.alignment;
    Some(match member {
        "HorizontalAlignment" => {
            number_of(&HORIZONTAL, alignment.horizontal.as_deref(), XL_GENERAL)
        }
        "VerticalAlignment" => number_of(&VERTICAL, alignment.vertical.as_deref(), XL_BOTTOM),
        "WrapText" => OmValue::Bool(alignment.wrap),
        "ShrinkToFit" => OmValue::Bool(alignment.shrink),
        "IndentLevel" => number(alignment.indent),
        "Orientation" => number(match alignment.rotation {
            0 => XL_HORIZONTAL,
            90 => XL_UPWARD,
            180 => XL_DOWNWARD,
            255 => XL_VERTICAL,
            angle if angle < 90 => angle as i32,
            angle => 90 - angle as i32,
        }),
        "ReadingOrder" => number(
            XL_READING_ORDERS
                .get(alignment.reading_order as usize)
                .copied()
                .unwrap_or(XL_READING_ORDERS[0]),
        ),
        "Locked" => OmValue::Bool(format.protection.locked),
        "FormulaHidden" => OmValue::Bool(format.protection.formula_hidden),
        _ => return None,
    })
}

pub(super) fn cell_change(member: &str, value: &OmValue) -> OmResult<Option<Change>> {
    let label = format!("Range.{member}");
    let align = |change: Box<dyn Fn(&mut CellAlignment)>| -> Change {
        Box::new(move |format| change(&mut format.alignment))
    };
    Ok(Some(match member {
        "HorizontalAlignment" => {
            let horizontal = match integer_arg(value, &label)? {
                XL_GENERAL => None,
                value => Some(name_of(&HORIZONTAL, value, &label)?),
            };
            align(Box::new(move |alignment| {
                alignment.horizontal = horizontal.map(str::to_string);
                // Only these alignments leave room at an edge.
                if !matches!(horizontal, Some("left" | "right" | "distributed")) {
                    alignment.indent = 0;
                }
            }))
        }
        "VerticalAlignment" => {
            let vertical = match integer_arg(value, &label)? {
                XL_BOTTOM => None,
                value => Some(name_of(&VERTICAL, value, &label)?),
            };
            align(Box::new(move |alignment| {
                alignment.vertical = vertical.map(str::to_string);
            }))
        }
        "WrapText" => {
            let is_on = bool_arg(value, &label)?;
            align(Box::new(move |alignment| alignment.wrap = is_on))
        }
        "ShrinkToFit" => {
            let is_on = bool_arg(value, &label)?;
            align(Box::new(move |alignment| alignment.shrink = is_on))
        }
        "IndentLevel" => {
            let indent = u32::try_from(integer_arg(value, &label)?)
                .ok()
                .filter(|indent| *indent <= 250)
                .ok_or_else(|| refused(&label, "must be from 0 to 250"))?;
            align(Box::new(move |alignment| {
                alignment.indent = indent;
                let has_edge = matches!(
                    alignment.horizontal.as_deref(),
                    Some("left" | "right" | "distributed")
                );
                if indent > 0 && !has_edge {
                    alignment.horizontal = Some("left".to_string());
                }
            }))
        }
        "Orientation" => {
            let rotation = match integer_arg(value, &label)? {
                XL_HORIZONTAL => 0,
                XL_VERTICAL => 255,
                XL_UPWARD => 90,
                XL_DOWNWARD => 180,
                angle @ 0..=90 => angle as u32,
                angle @ -90..=-1 => (90 - angle) as u32,
                _ => return Err(refused(&label, "must be from -90 to 90 degrees")),
            };
            align(Box::new(move |alignment| alignment.rotation = rotation))
        }
        "ReadingOrder" => {
            let value = integer_arg(value, &label)?;
            let order = XL_READING_ORDERS
                .iter()
                .position(|known| *known == value)
                .ok_or_else(|| refused(&label, "does not have that value"))?;
            align(Box::new(move |alignment| {
                alignment.reading_order = order as u32;
            }))
        }
        "Locked" => {
            let is_on = bool_arg(value, &label)?;
            Box::new(move |format| format.protection.locked = is_on)
        }
        "FormulaHidden" => {
            let is_on = bool_arg(value, &label)?;
            Box::new(move |format| format.protection.formula_hidden = is_on)
        }
        _ => return Ok(None),
    }))
}
