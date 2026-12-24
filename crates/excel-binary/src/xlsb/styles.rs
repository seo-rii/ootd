//! `styles.bin`: formats of cells, named styles, formats of rules, and styles of tables.

use super::{Report, children, kind, records_of};
use crate::records::{Record, Values, damaged};
use crate::xml::{MAIN, Xml, number, xstring};
use office_common::OmResult;

const PATTERNS: [&str; 19] = [
    "none",
    "solid",
    "mediumGray",
    "darkGray",
    "lightGray",
    "darkHorizontal",
    "darkVertical",
    "darkDown",
    "darkUp",
    "darkGrid",
    "darkTrellis",
    "lightHorizontal",
    "lightVertical",
    "lightDown",
    "lightUp",
    "lightGrid",
    "lightTrellis",
    "gray125",
    "gray0625",
];

const BORDERS: [&str; 14] = [
    "none",
    "thin",
    "medium",
    "dashed",
    "dotted",
    "thick",
    "double",
    "hair",
    "mediumDashed",
    "dashDot",
    "mediumDashDot",
    "dashDotDot",
    "mediumDashDotDot",
    "slantDashDot",
];

const HORIZONTAL: [&str; 8] = [
    "general",
    "left",
    "center",
    "right",
    "fill",
    "justify",
    "centerContinuous",
    "distributed",
];

const VERTICAL: [&str; 5] = ["top", "center", "bottom", "justify", "distributed"];

const TABLE_ELEMENTS: [&str; 28] = [
    "wholeTable",
    "headerRow",
    "totalRow",
    "firstColumn",
    "lastColumn",
    "firstRowStripe",
    "secondRowStripe",
    "firstColumnStripe",
    "secondColumnStripe",
    "firstHeaderCell",
    "lastHeaderCell",
    "firstTotalCell",
    "lastTotalCell",
    "firstSubtotalColumn",
    "secondSubtotalColumn",
    "thirdSubtotalColumn",
    "firstSubtotalRow",
    "secondSubtotalRow",
    "thirdSubtotalRow",
    "blankRow",
    "firstColumnSubheading",
    "secondColumnSubheading",
    "thirdColumnSubheading",
    "firstRowSubheading",
    "secondRowSubheading",
    "thirdRowSubheading",
    "pageFieldLabels",
    "pageFieldValues",
];

fn named(names: &'static [&'static str], index: u32, what: &str) -> OmResult<&'static str> {
    let name = names.get(index as usize).copied();
    name.ok_or_else(|| damaged(&format!("there is no {what} {index}")))
}

/// The records of the formats that the rules of later versions name by their numbers.
pub(super) fn later_formats(part: &[u8]) -> OmResult<Vec<&[u8]>> {
    let records = records_of(part)?;
    let formats = records.iter().filter(|record| record.kind == kind::DXF14);
    Ok(formats.map(|record| record.data).collect())
}

/// The records of the fonts, which formatted texts name by their numbers.
pub(super) fn fonts(part: &[u8]) -> OmResult<Vec<&[u8]>> {
    let records = records_of(part)?;
    let start = records
        .iter()
        .position(|record| record.kind == kind::BEGIN_FONTS);
    let Some(mut position) = start else {
        return Ok(Vec::new());
    };
    let fonts = children(&records, &mut position, kind::END_FONTS).iter();
    let fonts = fonts.filter(|record| record.kind == kind::FONT);
    Ok(fonts.map(|record| record.data).collect())
}

pub(super) fn styles(part: &[u8], report: &mut Report) -> OmResult<Vec<u8>> {
    let records = records_of(part)?;
    let mut xml = Xml::new();
    xml.start("styleSheet").attribute("xmlns", MAIN);
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        let (list, item, end): (_, fn(&mut Xml, Values<'_>) -> OmResult<()>, _) = match record.kind
        {
            kind::BEGIN_STYLE_SHEET | kind::END_STYLE_SHEET => continue,
            kind::BEGIN_FMTS => ("numFmts", number_format, kind::END_FMTS),
            kind::BEGIN_FONTS => ("fonts", font, kind::END_FONTS),
            kind::BEGIN_FILLS => ("fills", fill, kind::END_FILLS),
            kind::BEGIN_BORDERS => ("borders", border, kind::END_BORDERS),
            kind::BEGIN_CELL_STYLE_XFS => ("cellStyleXfs", xf, kind::END_CELL_STYLE_XFS),
            kind::BEGIN_CELL_XFS => ("cellXfs", xf, kind::END_CELL_XFS),
            kind::BEGIN_STYLES => ("cellStyles", named_style, kind::END_STYLES),
            kind::BEGIN_DXFS => ("dxfs", difference, kind::END_DXFS),
            kind::BEGIN_TABLE_STYLES => {
                let inner = children(&records, &mut position, kind::END_TABLE_STYLES);
                table_styles(&mut xml, record.values(), inner)?;
                continue;
            }
            kind::BEGIN_COLOR_PALETTE => {
                let inner = children(&records, &mut position, kind::END_COLOR_PALETTE);
                palette(&mut xml, inner)?;
                continue;
            }
            // The styles of slicers and timelines that Excel offers anyway.
            kind::FRT_BEGIN => {
                let inner = children(&records, &mut position, kind::FRT_END);
                for record in inner {
                    if matches!(
                        record.kind,
                        kind::BEGIN_SLICER_STYLE | kind::BEGIN_TIMELINE_STYLE | kind::DXF
                    ) {
                        report.leave_out("styles of slicers and timelines");
                    }
                }
                continue;
            }
            other => {
                report.leave_out_kind("styles", other);
                continue;
            }
        };
        let inner = children(&records, &mut position, end);
        let mut items = Xml::piece();
        for record in inner {
            item(&mut items, record.values())?;
        }
        if !inner.is_empty() || list == "dxfs" {
            xml.start(list).attribute("count", inner.len());
            xml.insert(items).end();
        }
    }
    xml.end();
    Ok(xml.into_bytes())
}

fn number_format(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let id = values.u16()?;
    let code = values.text()?;
    xml.start("numFmt").attribute("numFmtId", id);
    xml.attribute("formatCode", xstring(&code)).end();
    Ok(())
}

/// What colors are of: automatic, a number in the palette, red, green, and blue, or a number in
/// the theme.
pub(super) fn color(xml: &mut Xml, name: &'static str, values: &mut Values<'_>) -> OmResult<()> {
    let kind = values.u8()? >> 1;
    let index = values.u8()?;
    let tint = values.i16()?;
    let (red, green, blue, alpha) = (values.u8()?, values.u8()?, values.u8()?, values.u8()?);
    xml.start(name);
    match kind {
        1 => xml.attribute("indexed", index),
        2 => xml.attribute("rgb", format!("{alpha:02X}{red:02X}{green:02X}{blue:02X}")),
        3 => xml.attribute("theme", index),
        _ => xml.attribute("auto", 1),
    };
    if tint != 0 && matches!(kind, 1..=3) {
        xml.attribute("tint", number(f64::from(tint) / 32767.0));
    }
    xml.end();
    Ok(())
}

/// Whether a color is given at all. Rules can leave it open.
fn is_color(values: Values<'_>) -> bool {
    values.rest().first().is_some_and(|kind| kind >> 1 < 4)
}

fn underline(xml: &mut Xml, code: u16) {
    match code {
        0x01 => xml.start("u").end(),
        0x02 => xml.value("u", "double"),
        0x21 => xml.value("u", "singleAccounting"),
        0x22 => xml.value("u", "doubleAccounting"),
        _ => xml,
    };
}

/// The kind of a font. Some programs write it the way Windows does, in the upper half of the
/// number, and some leave a number there that means nothing.
fn family_of(family: u8) -> u8 {
    match family {
        0..=14 => family,
        16..96 => family >> 4,
        _ => 0,
    }
}

pub(super) fn font(xml: &mut Xml, values: Values<'_>) -> OmResult<()> {
    font_with(xml, "font", "name", values)
}

/// Writes a font, whose elements have other names in runs of text.
pub(super) fn font_with(
    xml: &mut Xml,
    element: &'static str,
    name_element: &'static str,
    mut values: Values<'_>,
) -> OmResult<()> {
    let height = values.u16()?;
    let flags = values.u16()?;
    let weight = values.u16()?;
    let script = values.u16()?;
    let line = values.u8()?;
    let family = family_of(values.u8()?);
    let charset = values.u8()?;
    values.skip(1)?;
    let mut font_color = Xml::piece();
    color(&mut font_color, "color", &mut values)?;
    let scheme = values.u8()?;
    let name = values.text()?;
    xml.start(element);
    if weight >= 600 {
        xml.start("b").end();
    }
    for (bit, name) in [
        (0x02, "i"),
        (0x08, "strike"),
        (0x40, "condense"),
        (0x80, "extend"),
        (0x10, "outline"),
        (0x20, "shadow"),
    ] {
        if flags & bit != 0 {
            xml.start(name).end();
        }
    }
    underline(xml, u16::from(line));
    match script {
        1 => xml.value("vertAlign", "superscript"),
        2 => xml.value("vertAlign", "subscript"),
        _ => xml,
    };
    xml.value("sz", number(f64::from(height) / 20.0));
    xml.insert(font_color);
    xml.value(name_element, xstring(&name));
    if family != 0 {
        xml.value("family", family);
    }
    if charset != 0 {
        xml.value("charset", charset);
    }
    match scheme {
        1 => xml.value("scheme", "major"),
        2 => xml.value("scheme", "minor"),
        _ => xml,
    };
    xml.end();
    Ok(())
}

fn fill(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let pattern = values.u32()?;
    xml.start("fill");
    if pattern == 0x28 {
        values.skip(16)?;
        gradient_start(xml, &mut values)?;
        let count = values.count(16)?;
        for _ in 0..count {
            let mut stop = Values::new(values.take(16)?);
            let mut stop_color = Values::new(stop.take(8)?);
            xml.start("stop").attribute("position", number(stop.f64()?));
            color(xml, "color", &mut stop_color)?;
            xml.end();
        }
        xml.end();
    } else {
        xml.start("patternFill");
        xml.attribute("patternType", named(&PATTERNS, pattern, "fill pattern")?);
        let (fore, back) = (values.take(8)?, values.take(8)?);
        // The second fill of every workbook has the colors that a fill has anyway.
        let is_usual = matches!(fore, [0 | 1, ..] | [2 | 3, 64, ..])
            && matches!(back, [0 | 1, ..] | [2 | 3, 65, ..]);
        if pattern > 0 && !(pattern == 0x11 && is_usual) {
            color(xml, "fgColor", &mut Values::new(fore))?;
            color(xml, "bgColor", &mut Values::new(back))?;
        }
        xml.end();
    }
    xml.end();
    Ok(())
}

/// Starts a gradient, which its stops follow.
fn gradient_start(xml: &mut Xml, values: &mut Values<'_>) -> OmResult<()> {
    let is_path = values.u32()? == 1;
    let degree = values.f64()?;
    xml.start("gradientFill");
    if is_path {
        xml.attribute("type", "path");
    } else if degree != 0.0 {
        xml.attribute("degree", number(degree));
    }
    for side in ["left", "right", "top", "bottom"] {
        let edge = values.f64()?;
        if is_path && edge != 0.0 {
            xml.attribute(side, number(edge));
        }
    }
    Ok(())
}

fn border_line(
    xml: &mut Xml,
    side: &'static str,
    style: u32,
    line_color: &mut Values<'_>,
) -> OmResult<()> {
    xml.start(side);
    if style != 0 {
        xml.attribute("style", named(&BORDERS, style, "border line")?);
        color(xml, "color", line_color)?;
    }
    xml.end();
    Ok(())
}

fn border(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let diagonals = values.u8()?;
    let mut lines = Vec::new();
    for _ in 0..5 {
        let mut line = Values::new(values.take(10)?);
        let style = u32::from(line.u8()?);
        line.skip(1)?;
        lines.push((style, line));
    }
    xml.start("border");
    xml.flag("diagonalUp", diagonals & 2 != 0, false);
    xml.flag("diagonalDown", diagonals & 1 != 0, false);
    // The format wants another order than the record has.
    for (side, line) in [
        ("left", 2),
        ("right", 3),
        ("top", 0),
        ("bottom", 1),
        ("diagonal", 4),
    ] {
        let (style, mut line_color) = lines[line];
        border_line(xml, side, style, &mut line_color)?;
    }
    xml.end();
    Ok(())
}

fn xf(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let parent = values.u16()?;
    let is_style = parent == u16::MAX;
    let (format, font) = (values.u16()?, values.u16()?);
    let (fill, border) = (values.u16()?, values.u16()?);
    let (rotation, indent) = (values.u8()?, values.u8()?);
    let flags = values.u32()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    xml.start("xf");
    xml.attribute("numFmtId", format).attribute("fontId", font);
    xml.attribute("fillId", fill).attribute("borderId", border);
    if !is_style {
        xml.attribute("xfId", parent);
    }
    xml.flag("quotePrefix", has(15), false);
    xml.flag("pivotButton", has(14), false);
    // A style has all formats unless it says otherwise, and a cell has none.
    for (bit, name) in [
        (16, "applyNumberFormat"),
        (17, "applyFont"),
        (20, "applyFill"),
        (19, "applyBorder"),
        (18, "applyAlignment"),
        (21, "applyProtection"),
    ] {
        xml.flag(name, has(bit) != is_style, is_style);
    }
    let horizontal = named(&HORIZONTAL, flags & 7, "alignment")?;
    let vertical = named(&VERTICAL, flags >> 3 & 7, "alignment")?;
    let reading_order = flags >> 10 & 3;
    let is_aligned = horizontal != "general"
        || vertical != "bottom"
        || (rotation, indent, reading_order) != (0, 0, 0)
        || has(6)
        || has(7)
        || has(8);
    if is_aligned {
        xml.start("alignment");
        if horizontal != "general" {
            xml.attribute("horizontal", horizontal);
        }
        if vertical != "bottom" {
            xml.attribute("vertical", vertical);
        }
        if rotation != 0 {
            xml.attribute("textRotation", rotation);
        }
        xml.flag("wrapText", has(6), false);
        if indent != 0 {
            xml.attribute("indent", indent);
        }
        xml.flag("justifyLastLine", has(7), false);
        xml.flag("shrinkToFit", has(8), false);
        if reading_order != 0 {
            xml.attribute("readingOrder", reading_order);
        }
        xml.end();
    }
    if !has(12) || has(13) {
        xml.start("protection");
        xml.flag("locked", has(12), true);
        xml.flag("hidden", has(13), false).end();
    }
    xml.end();
    Ok(())
}

fn named_style(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let xf = values.u32()?;
    let flags = values.u16()?;
    let (id, level) = (values.u8()?, values.u8()?);
    let name = values.text()?;
    xml.start("cellStyle").attribute("name", xstring(&name));
    xml.attribute("xfId", xf);
    if flags & 1 != 0 {
        xml.attribute("builtinId", id);
        // Only the styles of outline levels have a level.
        if matches!(id, 1 | 2) {
            xml.attribute("iLevel", level);
        }
    }
    xml.flag("hidden", flags & 2 != 0, false);
    xml.flag("customBuiltin", flags & 4 != 0, false).end();
    Ok(())
}

/// The properties that a rule or a table style gives a cell ([MS-XLSB] 2.5.159).
#[derive(Default)]
struct Properties<'a> {
    list: Vec<(u16, Values<'a>)>,
}

impl<'a> Properties<'a> {
    fn read(values: &mut Values<'a>) -> OmResult<Self> {
        values.skip(2)?;
        let count = values.u16()?;
        let mut list = Vec::new();
        for _ in 0..count {
            let kind = values.u16()?;
            let size = usize::from(values.u16()?);
            let size = size.checked_sub(4);
            let size = size.ok_or_else(|| damaged("a format property is too short"))?;
            list.push((kind, Values::new(values.take(size)?)));
        }
        Ok(Self { list })
    }

    fn get(&self, kind: u16) -> Option<Values<'a>> {
        let mut properties = self.list.iter();
        Some(properties.find(|property| property.0 == kind)?.1)
    }

    fn byte(&self, kind: u16) -> OmResult<Option<u8>> {
        self.get(kind).map(|mut value| value.u8()).transpose()
    }

    fn word(&self, kind: u16) -> OmResult<Option<u16>> {
        self.get(kind).map(|mut value| value.u16()).transpose()
    }

    fn color(&self, xml: &mut Xml, kind: u16, name: &'static str) -> OmResult<()> {
        match self.get(kind).filter(|value| is_color(*value)) {
            Some(mut value) => color(xml, name, &mut value),
            None => Ok(()),
        }
    }
}

/// A text after its length in two bytes.
fn short_text(mut values: Values<'_>) -> OmResult<String> {
    let length = usize::from(values.u16()?);
    values.characters(length)
}

pub(super) fn difference(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    values.skip(2)?;
    difference_with(xml, "dxf", &mut values)
}

/// Writes the format of a rule from its properties.
pub(super) fn difference_with(
    xml: &mut Xml,
    name: &'static str,
    values: &mut Values<'_>,
) -> OmResult<()> {
    let properties = Properties::read(values)?;
    xml.start(name);
    let font = difference_font(&properties)?;
    if !font.is_empty() {
        xml.start("font").insert(font).end();
    }
    if let Some(code) = properties.get(0x26) {
        let id = properties.word(0x29)?.unwrap_or(0);
        xml.start("numFmt").attribute("numFmtId", id);
        xml.attribute("formatCode", xstring(&short_text(code)?))
            .end();
    }
    difference_fill(xml, &properties)?;
    difference_alignment(xml, &properties)?;
    difference_border(xml, &properties)?;
    let (locked, hidden) = (properties.byte(0x2B)?, properties.byte(0x2C)?);
    if locked.is_some() || hidden.is_some() {
        xml.start("protection").optional("locked", locked);
        xml.optional("hidden", hidden).end();
    }
    xml.end();
    Ok(())
}

fn difference_font(properties: &Properties<'_>) -> OmResult<Xml> {
    let mut xml = Xml::piece();
    let flag = |xml: &mut Xml, name: &'static str, value: bool| {
        xml.start(name);
        if !value {
            xml.attribute("val", 0);
        }
        xml.end();
    };
    if let Some(weight) = properties.word(0x19)? {
        flag(&mut xml, "b", weight >= 600);
    }
    for (kind, name) in [
        (0x1C, "i"),
        (0x1D, "strike"),
        (0x20, "condense"),
        (0x21, "extend"),
        (0x1E, "outline"),
        (0x1F, "shadow"),
    ] {
        if let Some(value) = properties.byte(kind)? {
            flag(&mut xml, name, value != 0);
        }
    }
    match properties.word(0x1A)? {
        Some(0) => {
            xml.value("u", "none");
        }
        Some(code) => underline(&mut xml, code),
        None => {}
    }
    match properties.word(0x1B)? {
        Some(1) => xml.value("vertAlign", "superscript"),
        Some(2) => xml.value("vertAlign", "subscript"),
        Some(_) => xml.value("vertAlign", "baseline"),
        None => &mut xml,
    };
    if let Some(mut height) = properties.get(0x24) {
        xml.value("sz", number(f64::from(height.u32()?) / 20.0));
    }
    properties.color(&mut xml, 0x05, "color")?;
    if let Some(name) = properties.get(0x18) {
        xml.value("name", xstring(&short_text(name)?));
    }
    if let Some(family) = properties.byte(0x23)? {
        xml.value("family", family_of(family));
    }
    if let Some(charset) = properties.byte(0x22)? {
        xml.value("charset", charset);
    }
    match properties.byte(0x25)? {
        Some(0) => xml.value("scheme", "none"),
        Some(1) => xml.value("scheme", "major"),
        Some(2) => xml.value("scheme", "minor"),
        _ => &mut xml,
    };
    Ok(xml)
}

fn difference_fill(xml: &mut Xml, properties: &Properties<'_>) -> OmResult<()> {
    if let Some(mut gradient) = properties.get(0x03) {
        xml.start("fill");
        gradient_start(xml, &mut gradient)?;
        for (_, stop) in properties.list.iter().filter(|property| property.0 == 0x04) {
            let mut stop = *stop;
            stop.skip(2)?;
            let position = stop.f64()?;
            xml.start("stop").attribute("position", number(position));
            color(xml, "color", &mut stop)?;
            xml.end();
        }
        xml.end().end();
        return Ok(());
    }
    let pattern = properties.byte(0x00)?;
    let mut colors = Xml::piece();
    properties.color(&mut colors, 0x01, "fgColor")?;
    properties.color(&mut colors, 0x02, "bgColor")?;
    if pattern.is_none() && colors.is_empty() {
        return Ok(());
    }
    xml.start("fill").start("patternFill");
    if let Some(pattern) = pattern {
        let pattern = named(&PATTERNS, u32::from(pattern), "fill pattern")?;
        xml.attribute("patternType", pattern);
    }
    xml.insert(colors).end().end();
    Ok(())
}

fn difference_alignment(xml: &mut Xml, properties: &Properties<'_>) -> OmResult<()> {
    if !(0x0F..=0x16)
        .chain([0x2A])
        .any(|kind| properties.get(kind).is_some())
    {
        return Ok(());
    }
    xml.start("alignment");
    if let Some(horizontal) = properties.byte(0x0F)? {
        let horizontal = named(&HORIZONTAL, u32::from(horizontal), "alignment")?;
        xml.attribute("horizontal", horizontal);
    }
    if let Some(vertical) = properties.byte(0x10)? {
        let vertical = named(&VERTICAL, u32::from(vertical), "alignment")?;
        xml.attribute("vertical", vertical);
    }
    xml.optional("textRotation", properties.byte(0x11)?);
    xml.optional("wrapText", properties.byte(0x14)?);
    xml.optional("indent", properties.word(0x12)?);
    if let Some(mut indent) = properties.get(0x2A) {
        xml.attribute("relativeIndent", indent.i16()?);
    }
    xml.optional("justifyLastLine", properties.byte(0x15)?);
    xml.optional("shrinkToFit", properties.byte(0x16)?);
    xml.optional("readingOrder", properties.byte(0x13)?);
    xml.end();
    Ok(())
}

fn difference_border(xml: &mut Xml, properties: &Properties<'_>) -> OmResult<()> {
    if !(0x06..=0x0E).any(|kind| properties.get(kind).is_some()) {
        return Ok(());
    }
    xml.start("border");
    xml.optional("diagonalUp", properties.byte(0x0D)?);
    xml.optional("diagonalDown", properties.byte(0x0E)?);
    for (kind, side) in [
        (0x08, "left"),
        (0x09, "right"),
        (0x06, "top"),
        (0x07, "bottom"),
        (0x0A, "diagonal"),
        (0x0B, "vertical"),
        (0x0C, "horizontal"),
    ] {
        if let Some(mut line) = properties.get(kind) {
            let mut line_color = Values::new(line.take(8)?);
            let style = u32::from(line.u16()?);
            border_line(xml, side, style, &mut line_color)?;
        }
    }
    xml.end();
    Ok(())
}

fn table_styles(xml: &mut Xml, mut values: Values<'_>, inner: &[Record<'_>]) -> OmResult<()> {
    values.skip(4)?;
    let (tables, pivots) = (values.optional_text()?, values.optional_text()?);
    let count = inner.iter();
    let count = count.filter(|record| record.kind == kind::BEGIN_TABLE_STYLE);
    xml.start("tableStyles").attribute("count", count.count());
    xml.optional("defaultTableStyle", tables);
    xml.optional("defaultPivotStyle", pivots);
    let mut position = 0;
    while let Some(record) = inner.get(position) {
        position += 1;
        if record.kind != kind::BEGIN_TABLE_STYLE {
            continue;
        }
        let elements = children(inner, &mut position, kind::END_TABLE_STYLE).iter();
        let elements = elements.filter(|record| record.kind == kind::TABLE_STYLE_ELEMENT);
        let mut values = record.values();
        let flags = values.u16()?;
        values.skip(4)?;
        xml.start("tableStyle")
            .attribute("name", xstring(&values.text()?));
        xml.flag("pivot", flags & 2 != 0, true);
        xml.flag("table", flags & 4 != 0, true);
        xml.attribute("count", elements.clone().count());
        for record in elements {
            let mut values = record.values();
            let (element, size) = (values.u32()?, values.u32()?);
            let format = values.u32()?;
            xml.start("tableStyleElement");
            xml.attribute("type", named(&TABLE_ELEMENTS, element, "part of a table")?);
            // Only stripes have a size.
            if matches!(element, 5..=8) && size != 1 {
                xml.attribute("size", size);
            }
            if format != u32::MAX {
                xml.attribute("dxfId", format);
            }
            xml.end();
        }
        xml.end();
    }
    xml.end();
    Ok(())
}

fn palette(xml: &mut Xml, inner: &[Record<'_>]) -> OmResult<()> {
    let of = |kind: u16| inner.iter().filter(move |record| record.kind == kind);
    xml.start("colors");
    if of(kind::INDEXED_COLOR).next().is_some() {
        xml.start("indexedColors");
        for record in of(kind::INDEXED_COLOR) {
            let mut values = record.values();
            let (red, green, blue) = (values.u8()?, values.u8()?, values.u8()?);
            let color = format!("00{red:02X}{green:02X}{blue:02X}");
            xml.start("rgbColor").attribute("rgb", color).end();
        }
        xml.end();
    }
    if of(kind::MRU_COLOR).next().is_some() {
        xml.start("mruColors");
        for record in of(kind::MRU_COLOR) {
            color(xml, "color", &mut record.values())?;
        }
        xml.end();
    }
    xml.end();
    Ok(())
}
