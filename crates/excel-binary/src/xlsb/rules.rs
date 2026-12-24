//! Conditional formats and data validation, in both of the ways to write them: the one of Excel
//! 2007, and the one of later versions for what the first cannot express.

use super::filters::icon_set;
use super::future::Header;
use super::styles::{color, difference_with};
use super::worksheet::Shared;
use super::{children, kind};
use crate::formula::{Place, Tokens, formula_text};
use crate::records::{Range, Record, Values, addresses, damaged};
use crate::xml::{Xml, number, xstring};
use office_common::OmResult;

pub(super) const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
pub(super) const XM: &str = "http://schemas.microsoft.com/office/excel/2006/main";
const MARKUP: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const X12AC: &str = "http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac";

/// The cell from which a rule counts the cells that its formulas name: the upper left corner of
/// the box around its ranges.
fn base(ranges: &[Range], sheet: usize) -> Place {
    Place {
        sheet: Some(sheet),
        row: ranges
            .iter()
            .map(|range| range.first_row)
            .min()
            .unwrap_or(0),
        column: ranges
            .iter()
            .map(|range| range.first_column)
            .min()
            .unwrap_or(0),
        is_rule: true,
    }
}

/// The names of the elements in one of the two ways.
struct Names {
    is_extension: bool,
    rule: &'static str,
    formula: &'static str,
    scale: &'static str,
    bar: &'static str,
    icons: &'static str,
    threshold: &'static str,
}

const FIRST: Names = Names {
    is_extension: false,
    rule: "cfRule",
    formula: "formula",
    scale: "colorScale",
    bar: "dataBar",
    icons: "iconSet",
    threshold: "cfvo",
};

const EXTENSION: Names = Names {
    is_extension: true,
    rule: "x14:cfRule",
    formula: "xm:f",
    scale: "x14:colorScale",
    bar: "x14:dataBar",
    icons: "x14:iconSet",
    threshold: "x14:cfvo",
};

/// Writes the rules of some ranges. `inner` are the records between their start and their end.
pub(super) fn conditional_format(
    xml: &mut Xml,
    mut values: Values<'_>,
    inner: &[Record<'_>],
    sheet: usize,
    shared: &mut Shared<'_>,
) -> OmResult<()> {
    let (_, is_for_pivot) = (values.u32()?, values.u32()? != 0);
    let ranges = values.ranges()?;
    let mut list = Xml::piece();
    rules(&mut list, inner, &FIRST, &ranges, sheet, shared)?;
    if !list.is_empty() && !ranges.is_empty() {
        xml.start("conditionalFormatting");
        xml.flag("pivot", is_for_pivot, false);
        xml.attribute("sqref", addresses(&ranges));
        xml.insert(list).end();
    }
    Ok(())
}

/// Writes the rules that only later versions know.
pub(super) fn later_conditional_formats(
    xml: &mut Xml,
    records: &[Record<'_>],
    sheet: usize,
    shared: &mut Shared<'_>,
) -> OmResult<()> {
    let mut position = 0;
    let mut all = Xml::piece();
    while let Some(record) = records.get(position) {
        position += 1;
        if record.kind != kind::BEGIN_CONDITIONAL_FORMATTING14 {
            shared
                .report
                .leave_out_kind("conditional formats", record.kind);
            continue;
        }
        let inner = children(records, &mut position, kind::END_CONDITIONAL_FORMATTING14);
        let mut values = record.values();
        let header = Header::read(&mut values)?;
        let (_, is_for_pivot) = (values.u32()?, values.u32()? != 0);
        let ranges = header.first_ranges();
        let mut list = Xml::piece();
        rules(&mut list, inner, &EXTENSION, ranges, sheet, shared)?;
        if !list.is_empty() {
            all.start("x14:conditionalFormatting")
                .attribute("xmlns:xm", XM);
            all.flag("pivot", is_for_pivot, false).insert(list);
            if !ranges.is_empty() {
                all.element("xm:sqref", &addresses(ranges));
            }
            all.end();
        }
    }
    if !all.is_empty() {
        xml.start("ext").attribute("xmlns:x14", X14);
        xml.attribute("uri", "{78C0D931-6437-407d-A8EE-F0AAD7539E65}");
        xml.start("x14:conditionalFormattings").insert(all);
        xml.end().end();
    }
    Ok(())
}

fn rules(
    xml: &mut Xml,
    records: &[Record<'_>],
    names: &Names,
    ranges: &[Range],
    sheet: usize,
    shared: &mut Shared<'_>,
) -> OmResult<()> {
    let end = if names.is_extension {
        kind::END_CF_RULE14
    } else {
        kind::END_CF_RULE
    };
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        if !matches!(record.kind, kind::BEGIN_CF_RULE | kind::BEGIN_CF_RULE14) {
            shared
                .report
                .leave_out_kind("conditional formats", record.kind);
            continue;
        }
        let inner = children(records, &mut position, end);
        let mut piece = Xml::piece();
        match rule(
            &mut piece,
            record,
            inner,
            names,
            base(ranges, sheet),
            shared,
        )? {
            None => {
                xml.insert(piece);
            }
            Some(why) => {
                let what = format!("a conditional format of {}: {why}", addresses(ranges));
                shared.report.leave_out(what);
            }
        }
    }
    Ok(())
}

/// Writes a rule, or says why it cannot be written.
fn rule(
    xml: &mut Xml,
    record: &Record<'_>,
    inner: &[Record<'_>],
    names: &Names,
    place: Place,
    shared: &mut Shared<'_>,
) -> OmResult<Option<String>> {
    let mut values = record.values();
    let header = if names.is_extension {
        Header::read(&mut values)?
    } else {
        Header::default()
    };
    let (kind, template) = (values.u32()?, values.u32()?);
    let format = values.u32()?;
    let priority = values.i32()?;
    let parameter = values.u32()?;
    values.skip(8)?;
    let flags = values.u16()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    let sizes = [values.u32()?, values.u32()?, values.u32()?];
    let mut id = None;
    if names.is_extension {
        values.skip(4)?;
        let guid = values.guid()?;
        id = Some(guid).filter(|_| values.u32().is_ok_and(|has_id| has_id != 0));
    }
    let text = values.optional_text()?;
    let mut formulas = header.formulas;
    if !names.is_extension {
        for size in sizes {
            if size != 0 {
                formulas.push(Tokens::read(&mut values)?);
            }
        }
    }

    xml.start(names.rule);
    let name = match (kind, template) {
        (1, _) => "cellIs",
        (3, _) => "colorScale",
        (4, _) => "dataBar",
        (5, _) => "top10",
        (6, _) => "iconSet",
        (_, 0x07) => "uniqueValues",
        (_, 0x08) => match parameter {
            0 => "containsText",
            1 => "notContainsText",
            2 => "beginsWith",
            _ => "endsWith",
        },
        (_, 0x09) => "containsBlanks",
        (_, 0x0A) => "notContainsBlanks",
        (_, 0x0B) => "containsErrors",
        (_, 0x0C) => "notContainsErrors",
        (_, 0x0F..=0x18) => "timePeriod",
        (_, 0x19 | 0x1A | 0x1D | 0x1E) => "aboveAverage",
        (_, 0x1B) => "duplicateValues",
        _ => "expression",
    };
    xml.attribute("type", name);
    if format != u32::MAX && !names.is_extension {
        xml.attribute("dxfId", format);
    }
    if priority >= 0 {
        xml.attribute("priority", priority);
    }
    xml.flag("stopIfTrue", has(1), false);
    match name {
        "cellIs" => {
            const COMPARISONS: [&str; 8] = [
                "between",
                "notBetween",
                "equal",
                "notEqual",
                "greaterThan",
                "lessThan",
                "greaterThanOrEqual",
                "lessThanOrEqual",
            ];
            let comparison = (parameter as usize).checked_sub(1);
            let comparison = comparison.and_then(|index| COMPARISONS.get(index));
            let comparison =
                comparison.ok_or_else(|| damaged("a rule compares in an unknown way"))?;
            xml.attribute("operator", comparison);
        }
        "top10" => {
            xml.flag("percent", has(4), false);
            xml.flag("bottom", has(3), false);
            xml.attribute("rank", parameter);
        }
        "aboveAverage" => {
            xml.flag("aboveAverage", matches!(template, 0x19 | 0x1D), true);
            xml.flag("equalAverage", matches!(template, 0x1D | 0x1E), false);
            if parameter != 0 {
                xml.attribute("stdDev", parameter);
            }
        }
        "containsText" | "notContainsText" | "beginsWith" | "endsWith" => {
            let operator = if name == "notContainsText" {
                "notContains"
            } else {
                name
            };
            xml.attribute("operator", operator);
            xml.optional("text", text.map(|text| xstring(&text)));
        }
        "timePeriod" => {
            const PERIODS: [&str; 10] = [
                "today",
                "tomorrow",
                "yesterday",
                "last7Days",
                "lastMonth",
                "nextMonth",
                "thisWeek",
                "nextWeek",
                "lastWeek",
                "thisMonth",
            ];
            xml.attribute("timePeriod", PERIODS[template as usize - 0x0F]);
        }
        _ => {}
    }
    xml.optional("id", id);
    // The other rules are about all cells of their ranges, and say enough without a formula.
    let has_formulas = !matches!(
        name,
        "colorScale"
            | "dataBar"
            | "iconSet"
            | "top10"
            | "aboveAverage"
            | "uniqueValues"
            | "duplicateValues"
    );
    if has_formulas {
        for tokens in formulas {
            match formula_text(tokens, shared.references, place) {
                Ok(text) => {
                    xml.element(names.formula, &text);
                }
                Err(why) => return Ok(Some(why.0)),
            }
        }
    }
    let mut extension = None;
    let mut position = 0;
    while let Some(record) = inner.get(position) {
        position += 1;
        let end = match record.kind {
            kind::BEGIN_COLOR_SCALE => kind::END_COLOR_SCALE,
            kind::BEGIN_COLOR_SCALE14 => kind::END_COLOR_SCALE14,
            kind::BEGIN_DATABAR => kind::END_DATABAR,
            kind::BEGIN_DATABAR14 => kind::END_DATABAR14,
            kind::BEGIN_ICON_SET => kind::END_ICON_SET,
            kind::BEGIN_ICON_SET14 => kind::END_ICON_SET14,
            kind::CF_RULE_EXT => {
                let mut values = record.values();
                values.skip(4)?;
                extension = Some(values.guid()?);
                continue;
            }
            kind::FRT_BEGIN | kind::FRT_END => continue,
            other => {
                shared.report.leave_out_kind("conditional formats", other);
                continue;
            }
        };
        let parts = children(inner, &mut position, end);
        if let Some(why) = measure(xml, record, parts, names, place, shared)? {
            return Ok(Some(why));
        }
    }
    if names.is_extension
        && let Some(format) = shared.later_formats.get(format as usize)
    {
        let mut values = Values::new(format);
        values.skip(6)?;
        difference_with(xml, "x14:dxf", &mut values)?;
    }
    if let Some(id) = extension {
        xml.start("extLst").start("ext").attribute("xmlns:x14", X14);
        xml.attribute("uri", "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}");
        xml.element("x14:id", &id).end().end();
    }
    xml.end();
    Ok(None)
}

/// Writes a scale of colors, bars, or icons, or says why it cannot be written.
fn measure(
    xml: &mut Xml,
    record: &Record<'_>,
    parts: &[Record<'_>],
    names: &Names,
    place: Place,
    shared: &mut Shared<'_>,
) -> OmResult<Option<String>> {
    let mut values = record.values();
    if names.is_extension {
        values.skip(4)?;
    }
    // What the colors are for, in their order.
    let mut colors = Vec::new();
    match record.kind {
        kind::BEGIN_COLOR_SCALE | kind::BEGIN_COLOR_SCALE14 => {
            xml.start(names.scale);
            let name = if names.is_extension {
                "x14:color"
            } else {
                "color"
            };
            colors = vec![name; 3];
        }
        kind::BEGIN_DATABAR => {
            let (shortest, longest) = (values.u8()?, values.u8()?);
            let shows_value = values.u8()? != 0;
            xml.start(names.bar);
            if shortest != 10 {
                xml.attribute("minLength", shortest);
            }
            if longest != 90 {
                xml.attribute("maxLength", longest);
            }
            xml.flag("showValue", shows_value, true);
            colors.push("color");
        }
        kind::BEGIN_DATABAR14 => {
            let (shortest, longest) = (values.u8()?, values.u8()?);
            let shows_value = values.u8()? != 0;
            let (direction, axis) = (values.u8()?, values.u8()?);
            let flags = values.u16()?;
            let has = |bit: u32| flags >> bit & 1 != 0;
            xml.start(names.bar);
            xml.attribute("minLength", shortest)
                .attribute("maxLength", longest);
            xml.flag("showValue", shows_value, true);
            xml.flag("border", has(0), false);
            xml.flag("gradient", has(1), true);
            match direction {
                1 => xml.attribute("direction", "leftToRight"),
                2 => xml.attribute("direction", "rightToLeft"),
                _ => xml,
            };
            xml.flag("negativeBarColorSameAsPositive", !has(2), false);
            xml.flag("negativeBarBorderColorSameAsPositive", !has(3), true);
            match axis {
                1 => xml.attribute("axisPosition", "middle"),
                2 => xml.attribute("axisPosition", "none"),
                _ => xml,
            };
            let given = parts.iter();
            let given = given.filter(|part| part.kind == kind::COLOR14).count();
            let later = usize::from(has(0))
                + usize::from(has(2))
                + usize::from(has(0) && has(3))
                + usize::from(axis != 2);
            // A bar that says more about one of the first kind has its color there.
            if given > later {
                colors.push("x14:fillColor");
            }
            if has(0) {
                colors.push("x14:borderColor");
            }
            if has(2) {
                colors.push("x14:negativeFillColor");
            }
            if has(0) && has(3) {
                colors.push("x14:negativeBorderColor");
            }
            if axis != 2 {
                colors.push("x14:axisColor");
            }
        }
        _ => {
            let set = values.u32()?;
            let flags = values.u16()?;
            xml.start(names.icons);
            if set != 3 {
                xml.attribute("iconSet", icon_set(set)?);
            }
            xml.flag("showValue", flags & 2 == 0, true);
            xml.flag("reverse", flags & 4 != 0, false);
            xml.flag("custom", names.is_extension && flags & 1 != 0, false);
        }
    }
    let mut colors = colors.into_iter();
    for part in parts {
        let mut values = part.values();
        match part.kind {
            kind::CFVO | kind::CFVO14 => {
                if let Some(why) = threshold(xml, values, names, place, shared)? {
                    return Ok(Some(why));
                }
            }
            kind::COLOR | kind::COLOR14 => {
                if part.kind == kind::COLOR14 {
                    values.skip(4)?;
                }
                let name = colors.next();
                let name = name.ok_or_else(|| damaged("a rule has too many colors"))?;
                color(xml, name, &mut values)?;
            }
            kind::CF_ICON => {
                values.skip(4)?;
                let (set, icon) = (values.u32()?, values.i32()?);
                xml.start("x14:cfIcon").attribute("iconSet", icon_set(set)?);
                xml.attribute("iconId", icon.max(0)).end();
            }
            other => shared.report.leave_out_kind("conditional formats", other),
        }
    }
    xml.end();
    Ok(None)
}

/// Writes where a color, a bar, or an icon starts, or says why it cannot be written.
fn threshold(
    xml: &mut Xml,
    mut values: Values<'_>,
    names: &Names,
    place: Place,
    shared: &mut Shared<'_>,
) -> OmResult<Option<String>> {
    let mut formula = None;
    if names.is_extension {
        formula = Header::read(&mut values)?.formulas.pop();
    }
    let kind = match values.u32()? {
        1 => "num",
        2 => "min",
        3 => "max",
        4 => "percent",
        5 => "percentile",
        7 => "formula",
        8 => "autoMin",
        9 => "autoMax",
        _ => return Err(damaged("a rule has an unknown kind of limit")),
    };
    let value = values.f64()?;
    let (is_told, is_included) = (values.u32()? != 0, values.u32()? != 0);
    if values.u32()? != 0 && !names.is_extension {
        formula = Some(Tokens::read(&mut values)?);
    }
    let value = match formula {
        Some(tokens) => match formula_text(tokens, shared.references, place) {
            Ok(text) => Some(text),
            Err(why) => return Ok(Some(why.0)),
        },
        None => Some(number(value)),
    };
    let value = value.filter(|_| !matches!(kind, "min" | "max" | "autoMin" | "autoMax"));
    xml.start(names.threshold).attribute("type", kind);
    if !names.is_extension {
        xml.optional("val", value.as_deref());
    }
    xml.flag("gte", !is_told || is_included, true);
    if names.is_extension
        && let Some(value) = value
    {
        xml.element("xm:f", &value);
    }
    xml.end();
    Ok(None)
}

/// Writes the validation of a sheet. `inner` are the records between its start and its end.
pub(super) fn validations(
    xml: &mut Xml,
    mut values: Values<'_>,
    inner: &[Record<'_>],
    sheet: usize,
    is_extension: bool,
    shared: &mut Shared<'_>,
) -> OmResult<()> {
    if is_extension {
        values.skip(4)?;
    }
    let is_disabled = values.u16()? & 1 != 0;
    let (left, top) = (values.u32()?, values.u32()?);
    let mut list = Xml::piece();
    let mut count = 0;
    let mut entries = None;
    for record in inner {
        match record.kind {
            kind::D_VAL_LIST => entries = Some(record.values().text()?),
            kind::D_VAL | kind::D_VAL14 => {
                let mut piece = Xml::piece();
                let entries = entries.take();
                let values = record.values();
                match validation(&mut piece, values, entries, sheet, is_extension, shared)? {
                    None => {
                        list.insert(piece);
                        count += 1;
                    }
                    Some(why) => shared.report.leave_out(why),
                }
            }
            other => shared.report.leave_out_kind("data validation", other),
        }
    }
    if count == 0 {
        return Ok(());
    }
    if is_extension {
        xml.start("ext").attribute("xmlns:x14", X14);
        xml.attribute("uri", "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}");
        xml.start("x14:dataValidations").attribute("xmlns:xm", XM);
    } else {
        xml.start("dataValidations");
    }
    xml.flag("disablePrompts", is_disabled, false);
    if (left, top) != (0, 0) {
        xml.attribute("xWindow", left).attribute("yWindow", top);
    }
    xml.attribute("count", count).insert(list).end();
    if is_extension {
        xml.end();
    }
    Ok(())
}

/// Writes one validation, or says why it cannot be written.
fn validation(
    xml: &mut Xml,
    mut values: Values<'_>,
    entries: Option<String>,
    sheet: usize,
    is_extension: bool,
    shared: &mut Shared<'_>,
) -> OmResult<Option<String>> {
    const KINDS: [&str; 8] = [
        "none",
        "whole",
        "decimal",
        "list",
        "date",
        "time",
        "textLength",
        "custom",
    ];
    const INPUT_MODES: [&str; 11] = [
        "noControl",
        "on",
        "off",
        "disabled",
        "hiragana",
        "fullKatakana",
        "halfKatakana",
        "fullAlpha",
        "halfAlpha",
        "fullHangul",
        "halfHangul",
    ];
    const COMPARISONS: [&str; 8] = [
        "between",
        "notBetween",
        "equal",
        "notEqual",
        "greaterThan",
        "lessThan",
        "greaterThanOrEqual",
        "lessThanOrEqual",
    ];
    let mut header = if is_extension {
        Header::read(&mut values)?
    } else {
        Header::default()
    };
    let flags = values.u32()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    let ranges = if is_extension {
        header.first_ranges().to_vec()
    } else {
        values.ranges()?
    };
    let texts = [
        ("errorTitle", values.optional_text()?),
        ("error", values.optional_text()?),
        ("promptTitle", values.optional_text()?),
        ("prompt", values.optional_text()?),
    ];
    let mut formulas = [None, None];
    if is_extension {
        let mut given = header.formulas.drain(..);
        for (bit, formula) in [24, 25].into_iter().zip(&mut formulas) {
            if has(bit) {
                *formula = given.next();
            }
        }
    } else {
        for formula in &mut formulas {
            let tokens = Tokens::read(&mut values)?;
            *formula = Some(tokens).filter(|tokens| !tokens.tokens.is_empty());
        }
    }
    let name = |names: &[&'static str], index: u32, what| {
        let name = names.get(index as usize).copied();
        name.ok_or_else(|| damaged(what))
    };
    let kind = name(&KINDS, flags & 0xF, "a validation has an unknown kind")?;
    let mode = name(
        &INPUT_MODES,
        flags >> 10 & 0xFF,
        "a validation has an unknown input mode",
    )?;
    let comparison = name(
        &COMPARISONS,
        flags >> 20 & 0xF,
        "a validation compares in an unknown way",
    )?;
    xml.start(if is_extension {
        "x14:dataValidation"
    } else {
        "dataValidation"
    });
    if kind != "none" {
        xml.attribute("type", kind);
    }
    match flags >> 4 & 7 {
        1 => xml.attribute("errorStyle", "warning"),
        2 => xml.attribute("errorStyle", "information"),
        _ => xml,
    };
    if mode != "noControl" {
        xml.attribute("imeMode", mode);
    }
    if comparison != "between" {
        xml.attribute("operator", comparison);
    }
    xml.flag("allowBlank", has(8), false);
    xml.flag("showDropDown", has(9), false);
    xml.flag("showInputMessage", has(18), false);
    xml.flag("showErrorMessage", has(19), false);
    for (name, text) in texts {
        let text = text.filter(|text| !text.is_empty());
        let text = text.map(|text| xstring(&text).replace('\n', "_x000a_"));
        xml.optional(name, text);
    }
    if !is_extension {
        xml.attribute("sqref", addresses(&ranges));
    }
    let place = base(&ranges, sheet);
    let mut entries = entries.filter(|_| !is_extension);
    for (index, tokens) in formulas.into_iter().enumerate() {
        let Some(tokens) = tokens else { continue };
        let text = match formula_text(tokens, shared.references, place) {
            Ok(text) => text,
            Err(why) => {
                let ranges = addresses(&ranges);
                return Ok(Some(format!("a validation of {ranges}: {}", why.0)));
            }
        };
        let name = ["formula1", "formula2"][index];
        if is_extension {
            xml.start(["x14:formula1", "x14:formula2"][index]);
            xml.element("xm:f", &text).end();
        } else if let Some(entries) = entries.take() {
            // Entries with commas are told apart in a way of their own.
            xml.start("mc:AlternateContent")
                .attribute("xmlns:x12ac", X12AC);
            xml.attribute("xmlns:mc", MARKUP);
            xml.start("mc:Choice").attribute("Requires", "x12ac");
            xml.element("x12ac:list", &entries).end();
            xml.start("mc:Fallback").element(name, &text);
            xml.end().end();
        } else {
            xml.element(name, &text);
        }
    }
    if is_extension {
        xml.element("xm:sqref", &addresses(&ranges));
    }
    xml.end();
    Ok(None)
}
