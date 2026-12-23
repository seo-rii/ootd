//! Filters of ranges and tables, and how they are sorted.

use super::{Report, children, kind};
use crate::records::{Record, Values, damaged};
use crate::xml::{Xml, number, xstring};
use office_common::OmResult;

/// Writes the filter of a range. `inner` are the records between its start and its end.
pub(super) fn filter(
    xml: &mut Xml,
    mut values: Values<'_>,
    inner: &[Record<'_>],
    report: &mut Report,
) -> OmResult<()> {
    xml.start("autoFilter").attribute("ref", values.range()?);
    let mut position = 0;
    while let Some(record) = inner.get(position) {
        position += 1;
        match record.kind {
            kind::BEGIN_FILTER_COLUMN => {
                let criteria = children(inner, &mut position, kind::END_FILTER_COLUMN);
                column(xml, record.values(), criteria, report)?;
            }
            kind::BEGIN_SORT_STATE => {
                let conditions = children(inner, &mut position, kind::END_SORT_STATE);
                sort_state(xml, record.values(), conditions, report)?;
            }
            other => report.leave_out_kind("a filter", other),
        }
    }
    xml.end();
    Ok(())
}

fn column(
    xml: &mut Xml,
    mut values: Values<'_>,
    criteria: &[Record<'_>],
    report: &mut Report,
) -> OmResult<()> {
    let column = values.u32()?;
    let flags = values.u16()?;
    xml.start("filterColumn").attribute("colId", column);
    xml.flag("hiddenButton", flags & 1 != 0, false);
    xml.flag("showButton", flags & 2 == 0, true);
    let mut position = 0;
    while let Some(record) = criteria.get(position) {
        position += 1;
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_FILTERS => {
                let shows_blanks = values.u32()? != 0;
                xml.start("filters").flag("blank", shows_blanks, false);
                for record in children(criteria, &mut position, kind::END_FILTERS) {
                    let mut values = record.values();
                    match record.kind {
                        kind::FILTER => {
                            xml.value("filter", xstring(&values.text()?));
                        }
                        kind::A_FILTER_DATE_GROUP_ITEM => date_group(xml, values)?,
                        other => report.leave_out_kind("a filter", other),
                    }
                }
                xml.end();
            }
            kind::BEGIN_CUSTOM_FILTERS => {
                let needs_all = values.u32()? == 0;
                let filters = children(criteria, &mut position, kind::END_CUSTOM_FILTERS);
                xml.start("customFilters");
                xml.flag("and", needs_all && filters.len() > 1, false);
                for record in filters {
                    match record.kind {
                        kind::CUSTOM_FILTER => custom_filter(xml, record.values())?,
                        other => report.leave_out_kind("a filter", other),
                    }
                }
                xml.end();
            }
            kind::COLOR_FILTER => {
                let (format, is_fill) = (values.u32()?, values.u32()? != 0);
                xml.start("colorFilter").attribute("dxfId", format);
                xml.flag("cellColor", is_fill, true).end();
            }
            kind::DYNAMIC_FILTER => dynamic_filter(xml, values)?,
            kind::TOP10FILTER => {
                let flags = values.u8()?;
                let (count, value) = (values.f64()?, values.f64()?);
                xml.start("top10").flag("top", flags & 1 != 0, true);
                xml.flag("percent", flags & 2 != 0, false);
                xml.attribute("val", number(count));
                if flags & 4 != 0 {
                    xml.attribute("filterVal", number(value));
                }
                xml.end();
            }
            kind::ICON_FILTER => {
                let (set, icon) = (values.u32()?, values.i32()?);
                xml.start("iconFilter");
                xml.attribute("iconSet", icon_set(set)?);
                if icon >= 0 {
                    xml.attribute("iconId", icon);
                }
                xml.end();
            }
            other => report.leave_out_kind("a filter", other),
        }
    }
    xml.end();
    Ok(())
}

fn date_group(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let (year, month) = (u32::from(values.u16()?), u32::from(values.u16()?));
    let day = values.u32()?;
    let (hour, minute) = (u32::from(values.u16()?), u32::from(values.u16()?));
    let second = u32::from(values.u16()?);
    values.skip(6)?;
    let depth = values.u32()? as usize;
    const NAMES: [&str; 6] = ["year", "month", "day", "hour", "minute", "second"];
    let grouping = NAMES.get(depth);
    let grouping = grouping.ok_or_else(|| damaged("a filter groups dates in an unknown way"))?;
    xml.start("dateGroupItem");
    let numbers = [year, month, day, hour, minute, second];
    for (name, number) in NAMES.into_iter().zip(numbers).take(depth + 1) {
        xml.attribute(name, number);
    }
    xml.attribute("dateTimeGrouping", grouping).end();
    Ok(())
}

fn custom_filter(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let (kind, comparison) = (values.u8()?, values.u8()?);
    let mut value = Values::new(values.take(8)?);
    let text = values.optional_text().unwrap_or_default();
    xml.start("customFilter");
    match comparison {
        1 => xml.attribute("operator", "lessThan"),
        3 => xml.attribute("operator", "lessThanOrEqual"),
        4 => xml.attribute("operator", "greaterThan"),
        5 => xml.attribute("operator", "notEqual"),
        6 => xml.attribute("operator", "greaterThanOrEqual"),
        _ if kind == 0x0E => xml.attribute("operator", "notEqual"),
        _ => xml,
    };
    let value = match kind {
        0x04 => number(value.f64()?),
        0x06 => xstring(&text.unwrap_or_default()),
        0x08 => if value.u8()? != 0 { "TRUE" } else { "FALSE" }.to_string(),
        // Blank cells, and all others.
        0x0C | 0x0E => " ".to_string(),
        _ => return Err(damaged("a filter compares with an unknown value")),
    };
    xml.attribute("val", value).end();
    Ok(())
}

fn dynamic_filter(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    const DATES: [&str; 16] = [
        "tomorrow",
        "today",
        "yesterday",
        "nextWeek",
        "thisWeek",
        "lastWeek",
        "nextMonth",
        "thisMonth",
        "lastMonth",
        "nextQuarter",
        "thisQuarter",
        "lastQuarter",
        "nextYear",
        "thisYear",
        "lastYear",
        "yearToDate",
    ];
    let kind = values.u32()?;
    let is_applied = values.u8()? & 1 != 0;
    let (value, maximum) = (values.f64()?, values.f64()?);
    let name = match kind {
        0 => "null".to_string(),
        1 => "aboveAverage".to_string(),
        2 => "belowAverage".to_string(),
        0x08..=0x17 => DATES[kind as usize - 8].to_string(),
        0x18..=0x1B => format!("Q{}", kind - 0x17),
        0x1C..=0x27 => format!("M{}", kind - 0x1B),
        _ => return Err(damaged("a filter has an unknown kind")),
    };
    xml.start("dynamicFilter").attribute("type", name);
    if is_applied && (1..=0x17).contains(&kind) {
        xml.attribute("val", number(value));
        if kind >= 0x08 {
            xml.attribute("maxVal", number(maximum));
        }
    }
    xml.end();
    Ok(())
}

/// The name of a set of icons ([MS-XLSB] 2.5.86 and 2.5.87).
pub(super) fn icon_set(set: u32) -> OmResult<&'static str> {
    const NAMES: [&str; 20] = [
        "3Arrows",
        "3ArrowsGray",
        "3Flags",
        "3TrafficLights1",
        "3TrafficLights2",
        "3Signs",
        "3Symbols",
        "3Symbols2",
        "4Arrows",
        "4ArrowsGray",
        "4RedToBlack",
        "4Rating",
        "4TrafficLights",
        "5Arrows",
        "5ArrowsGray",
        "5Rating",
        "5Quarters",
        "3Stars",
        "3Triangles",
        "5Boxes",
    ];
    if set == u32::MAX {
        return Ok("NoIcons");
    }
    let name = NAMES.get(set as usize).copied();
    name.ok_or_else(|| damaged("there is no such set of icons"))
}

/// Writes how a range was sorted. `inner` are the records between its start and its end.
pub(super) fn sort_state(
    xml: &mut Xml,
    mut values: Values<'_>,
    inner: &[Record<'_>],
    report: &mut Report,
) -> OmResult<()> {
    let flags = values.u16()?;
    xml.start("sortState");
    xml.flag("columnSort", flags & 1 != 0, false);
    xml.flag("caseSensitive", flags & 2 != 0, false);
    if flags & 4 != 0 {
        xml.attribute("sortMethod", "stroke");
    }
    xml.attribute("ref", values.range()?);
    for record in inner {
        match record.kind {
            kind::BEGIN_SORT_COND => sort_condition(xml, record.values())?,
            kind::END_SORT_COND => {}
            other => report.leave_out_kind("how a range was sorted", other),
        }
    }
    xml.end();
    Ok(())
}

fn sort_condition(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let flags = values.u16()?;
    let range = values.range()?;
    let (first, second) = (values.u32()?, values.i32()?);
    let list = values.optional_text()?;
    xml.start("sortCondition");
    xml.flag("descending", flags & 1 != 0, false);
    let sorted_by = flags >> 1 & 0xF;
    match sorted_by {
        1 => xml.attribute("sortBy", "cellColor"),
        2 => xml.attribute("sortBy", "fontColor"),
        3 => xml.attribute("sortBy", "icon"),
        _ => xml,
    };
    xml.attribute("ref", range);
    xml.optional("customList", list.map(|list| xstring(&list)));
    match sorted_by {
        1 | 2 => {
            xml.attribute("dxfId", first);
        }
        3 => {
            xml.attribute("iconSet", icon_set(first)?);
            if second >= 0 {
                xml.attribute("iconId", second);
            }
        }
        _ => {}
    }
    xml.end();
    Ok(())
}
