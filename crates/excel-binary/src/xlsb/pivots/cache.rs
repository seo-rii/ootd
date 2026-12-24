//! `pivotCacheDefinition1.bin` and `pivotCacheRecords1.bin`: where the data of pivot tables come
//! from, and the values that were kept of them.

use super::areas::area;
use super::is_known_later;
use crate::formula::{Tokens, error_text, field_name, pivot_formula_text};
use crate::records::{Record, Values, damaged};
use crate::xlsb::tables::name_text;
use crate::xlsb::{Report, children, kind, records_of};
use crate::xml::{MAIN, RELATIONSHIPS, Xml, number, xstring};
use office_common::OmResult;

const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

/// How the records of a cache hold the values of a field.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Column {
    /// By their places among the items of the field.
    Items,
    Numbers,
    Moments,
    Texts,
}

/// What stands in the field of a record, or in the list of a field.
#[derive(Debug, Clone, PartialEq)]
enum Item {
    Missing,
    Number(f64),
    Truth(bool),
    Error(&'static str),
    Text(String),
    Moment(String),
    /// The place of an item in the list of the field.
    Place(u32),
}

impl Item {
    /// Reads the value of a record that has one, and says whether more is told about it.
    fn read(record: &Record<'_>, values: &mut Values<'_>) -> OmResult<Option<(Self, bool)>> {
        let first = if (kind::PCDIA_MISSING..=kind::PCDIA_DATETIME).contains(&record.kind) {
            kind::PCDIA_MISSING
        } else {
            kind::PCDI_MISSING
        };
        let item = match record.kind.wrapping_sub(first) {
            0 => Self::Missing,
            1 => Self::Number(values.f64()?),
            2 => Self::Truth(values.u8()? != 0),
            3 => Self::error(values.u8()?)?,
            4 => Self::Text(values.text()?),
            5 => Self::Moment(moment(values)?),
            6 if first == kind::PCDI_MISSING => Self::Place(values.u32()?),
            _ => return Ok(None),
        };
        Ok(Some((item, first == kind::PCDIA_MISSING)))
    }

    fn error(code: u8) -> OmResult<Self> {
        let error = error_text(code).ok_or_else(|| damaged("there is no such error"))?;
        Ok(Self::Error(error))
    }

    fn start<'x>(&self, xml: &'x mut Xml) -> &'x mut Xml {
        match self {
            Self::Missing => xml.start("m"),
            Self::Number(value) => xml.start("n").attribute("v", number(*value)),
            Self::Truth(value) => xml.start("b").attribute("v", u8::from(*value)),
            Self::Error(error) => xml.start("e").attribute("v", error),
            Self::Text(text) => xml.start("s").attribute("v", name_text(text)),
            Self::Moment(moment) => xml.start("d").attribute("v", moment),
            Self::Place(place) => xml.start("x").attribute("v", place),
        }
    }

    /// What formulas call an item.
    fn name(&self) -> Option<String> {
        Some(match self {
            Self::Number(value) => number(*value),
            Self::Truth(value) => if *value { "TRUE" } else { "FALSE" }.to_string(),
            Self::Error(error) => (*error).to_string(),
            Self::Text(text) => text.clone(),
            Self::Missing | Self::Moment(_) | Self::Place(_) => return None,
        })
    }
}

/// A day and a time of the calendar that the XML format has, by the days since the end of 1899.
/// Dates before March 1900 are a day earlier there than Excel shows them.
fn moment_text(days: i64, seconds: i64) -> String {
    // The civil calendar, counted from the first of March of the year 0.
    let days = days - 25_569 + 719_468;
    let era = days.div_euclid(146_097);
    let day_of_era = days.rem_euclid(146_097);
    let year_of_era =
        (day_of_era - day_of_era / 1_460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let shifted_month = (5 * day_of_year + 2) / 153;
    let day = day_of_year - (153 * shifted_month + 2) / 5 + 1;
    let month = (shifted_month + 2) % 12 + 1;
    let year = year_of_era + era * 400 + i64::from(month <= 2);
    let (hour, minute, second) = (seconds / 3_600, seconds / 60 % 60, seconds % 60);
    format!("{year:04}-{month:02}-{day:02}T{hour:02}:{minute:02}:{second:02}")
}

/// A date and a time that is stored as a number.
fn serial_moment(serial: f64, is_1904: bool) -> OmResult<String> {
    if !(0.0..2_958_466.0).contains(&serial) {
        return Err(damaged("a date lies outside the calendar"));
    }
    let seconds = (serial * 86_400.0).round();
    // It is less than 2^38 and has no sign.
    #[allow(clippy::cast_possible_truncation)]
    let seconds = seconds as i64;
    let start = if is_1904 { 1_462 } else { 0 };
    Ok(moment_text(start + seconds / 86_400, seconds % 86_400))
}

/// A date and a time that is stored by its parts (`PCDIDateTime`).
fn moment(values: &mut Values<'_>) -> OmResult<String> {
    let (year, month) = (values.u16()?, values.u16()?);
    let mut parts = [0_u8; 4];
    for part in &mut parts {
        *part = values.u8()?;
    }
    let [day, hour, minute, second] = parts;
    let is_date = (1900..=9999).contains(&year) && (1..=12).contains(&month) && day <= 31;
    if !is_date || hour > 23 || minute > 59 || second > 59 {
        return Err(damaged("a date lies outside the calendar"));
    }
    if year > 1900 || month > 2 {
        return Ok(format!(
            "{year:04}-{month:02}-{day:02}T{hour:02}:{minute:02}:{second:02}"
        ));
    }
    let days = i64::from(day) + if month == 2 { 31 } else { 0 };
    let seconds = i64::from(hour) * 3_600 + i64::from(minute) * 60 + i64::from(second);
    Ok(moment_text(days, seconds))
}

/// The items in the list of a field.
fn items(records: &[Record<'_>], mut take: impl FnMut(Item, Values<'_>, bool)) -> OmResult<bool> {
    let mut is_known = true;
    for record in records {
        let mut values = record.values();
        if record.kind == kind::BEGIN_PCDI_RUN {
            let kind = values.u16()?;
            for _ in 0..values.u32()? {
                let item = match kind {
                    0x01 => Item::Number(values.f64()?),
                    0x02 => Item::Text(values.text()?),
                    0x10 => Item::error(values.u8()?)?,
                    0x20 => Item::Moment(moment(&mut values)?),
                    _ => return Err(damaged("items of a pivot cache have no kind")),
                };
                take(item, Values::new(&[]), false);
            }
        } else if let Some((item, has_more)) = Item::read(record, &mut values)? {
            take(item, values, has_more);
        } else if record.kind != kind::END_PCDI_RUN {
            is_known = false;
        }
    }
    Ok(is_known)
}

/// Writes the items of a field, and says whether nothing else stands between them.
fn write_items(xml: &mut Xml, records: &[Record<'_>]) -> OmResult<bool> {
    let mut list = Xml::piece();
    let mut result = Ok(());
    let is_known = items(records, |item, mut values, has_more| {
        item.start(&mut list);
        if has_more {
            let about = values.u16().and_then(|flags| {
                list.flag("u", flags & 1 != 0, false);
                list.flag("f", flags & 2 != 0, false);
                if flags & 4 != 0 {
                    list.attribute("c", name_text(&values.text()?));
                }
                Ok(())
            });
            if result.is_ok() {
                result = about;
            }
        }
        list.end();
    })?;
    result?;
    xml.insert(list);
    Ok(is_known)
}

/// What formulas know about a field: its name, and what its items are called.
struct Field {
    name: String,
    items: Vec<Option<String>>,
}

/// The names of the fields and their items.
fn fields(records: &[Record<'_>]) -> OmResult<Vec<Field>> {
    let mut fields = Vec::new();
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        if record.kind != kind::BEGIN_PCD_FIELD {
            continue;
        }
        let mut values = record.values();
        values.skip(20)?;
        let name = values.text()?;
        let mut names = Vec::new();
        let inner = children(records, &mut position, kind::END_PCD_FIELD);
        for (list, end) in [
            (kind::BEGIN_PCDF_ATBL, kind::END_PCDF_ATBL),
            (kind::BEGIN_PCDFG_ITEMS, kind::END_PCDFG_ITEMS),
        ] {
            if let Some(start) = inner.iter().position(|record| record.kind == list) {
                let list = children(inner, &mut (start + 1), end);
                names.clear();
                items(list, |item, _, _| names.push(item.name()))?;
            }
        }
        fields.push(Field { name, items: names });
    }
    Ok(fields)
}

/// The names that a formula of a cache knows by number.
fn names(records: &[Record<'_>], fields: &[Field]) -> OmResult<Vec<String>> {
    let field = |number: usize| {
        let field = fields.get(number);
        field.ok_or_else(|| damaged("a formula refers to a field that does not exist"))
    };
    let mut names = Vec::new();
    for record in records {
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_P_NAME => {
                let number = values.u32()?;
                values.skip(1)?;
                let is_error = values.u8()? != 0;
                names.push(match number {
                    // Another record says which item it is.
                    u32::MAX if !is_error => String::new(),
                    u32::MAX => "#NAME?".to_string(),
                    number => field_name(&field(number as usize)?.name),
                });
            }
            kind::BEGIN_PN_PAIR => {
                let flags = values.u8()?;
                let field = field(values.count(0)?)?;
                let number = values.i32()?;
                let item = match flags & 3 {
                    0 => {
                        let name = usize::try_from(number).ok();
                        let name = name.and_then(|number| field.items.get(number)?.as_ref());
                        let name = name
                            .ok_or_else(|| damaged("a formula refers to an item without a name"))?;
                        field_name(name)
                    }
                    1 => (number + 1).to_string(),
                    _ => format!("{number:+}"),
                };
                if let Some(name) = names.last_mut() {
                    *name = format!("{}[{item}]", field_name(&field.name));
                }
            }
            _ => {}
        }
    }
    Ok(names)
}

fn formula(values: &mut Values<'_>, records: &[Record<'_>], fields: &[Field]) -> OmResult<String> {
    let tokens = Tokens::read(values)?;
    let names = names(records, fields)?;
    pivot_formula_text(tokens, &names).map_err(|error| damaged(&error.0))
}

/// Translates the definition of a cache, and says how its records hold the values.
pub(super) fn definition(
    part: &[u8],
    is_1904: bool,
    report: &mut Report,
) -> OmResult<(Vec<u8>, Vec<Column>)> {
    let records = records_of(part)?;
    let mut xml = Xml::new();
    let mut columns = Vec::new();
    let mut extensions = Xml::piece();
    let mut position = 0;
    let first = records.first();
    let first = first.filter(|first| first.kind == kind::BEGIN_PIVOT_CACHE_DEF);
    let first = first.ok_or_else(|| damaged("a pivot cache has no start"))?;
    start(&mut xml, first.values())?;
    let fields = fields(&records)?;
    while let Some(record) = records.get(position) {
        position += 1;
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_PIVOT_CACHE_DEF => {}
            kind::END_PIVOT_CACHE_DEF => break,
            kind::BEGIN_PCD_SOURCE => {
                let inner = children(&records, &mut position, kind::END_PCD_SOURCE);
                source(&mut xml, values, inner, report)?;
            }
            kind::BEGIN_PCD_FIELDS => {
                let inner = children(&records, &mut position, kind::END_PCD_FIELDS);
                xml.start("cacheFields").attribute("count", values.u32()?);
                let mut position = 0;
                while let Some(record) = inner.get(position) {
                    position += 1;
                    if record.kind != kind::BEGIN_PCD_FIELD {
                        return Err(damaged("a field of a pivot cache has no start"));
                    }
                    let inner = children(inner, &mut position, kind::END_PCD_FIELD);
                    let context = (&fields[..], is_1904);
                    columns.extend(field(&mut xml, record.values(), inner, context, report)?);
                }
                xml.end();
            }
            kind::BEGIN_PCD_CALC_ITEMS => {
                let inner = children(&records, &mut position, kind::END_PCD_CALC_ITEMS);
                xml.start("calculatedItems");
                xml.attribute("count", values.u32()?);
                let mut position = 0;
                while let Some(record) = inner.get(position) {
                    position += 1;
                    let inner = children(inner, &mut position, kind::END_PCD_CALC_ITEM);
                    let mut values = record.values();
                    values.skip(4)?;
                    let formula = formula(&mut values, inner, &fields)?;
                    xml.start("calculatedItem");
                    xml.attribute("formula", name_text(&formula));
                    area(&mut xml, inner)?;
                    xml.end();
                }
                xml.end();
            }
            kind::FRT_BEGIN => {
                for record in children(&records, &mut position, kind::FRT_END) {
                    if record.kind == kind::BEGIN_PCD14 {
                        let mut values = record.values();
                        values.skip(5)?;
                        extensions.start("ext").attribute("xmlns:x14", X14);
                        extensions.attribute("uri", "{725AE2AE-9491-48be-B2B4-4EB974FC3084}");
                        extensions.start("x14:pivotCacheDefinition");
                        let id = values.i32()?;
                        extensions.optional("pivotCacheId", (id > 0).then_some(id));
                        extensions.end().end();
                    } else if !is_known_later(record.kind) {
                        report.leave_out_kind("a pivot cache", record.kind);
                    }
                }
            }
            // Data of a server that knows them by names and levels.
            _ => return Err(damaged("a pivot cache holds what is not supported")),
        }
    }
    if !extensions.is_empty() {
        xml.start("extLst").insert(extensions).end();
    }
    xml.end();
    Ok((xml.into_bytes(), columns))
}

fn start(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let (refreshed, minimum, created) = (values.u8()?, values.u8()?, values.u8()?);
    let flags = values.u8()?;
    let kept_items = values.i32()?;
    let date = values.f64()?;
    let more = values.u8()?;
    let count = values.u32()?;
    if flags & 1 << 7 != 0 || more & 1 << 3 != 0 {
        return Err(damaged("a pivot cache holds what is not supported"));
    }
    let who = (more & 1 != 0).then(|| values.text()).transpose()?;
    let records = (more & 2 != 0).then(|| values.text()).transpose()?;
    xml.start("pivotCacheDefinition").attribute("xmlns", MAIN);
    xml.attribute("xmlns:r", RELATIONSHIPS);
    xml.optional("r:id", records);
    let has = |bit: u8| flags >> bit & 1 != 0;
    xml.flag("saveData", has(0), true);
    xml.flag("invalid", has(1), false);
    xml.flag("refreshOnLoad", has(2), false);
    xml.flag("optimizeMemory", has(3), false);
    xml.flag("enableRefresh", has(4), true);
    xml.optional("refreshedBy", who.map(|who| xstring(&who)));
    if date.is_finite() && date > 0.0 {
        xml.attribute("refreshedDate", number(date));
    }
    xml.flag("backgroundQuery", has(5), false);
    xml.optional("missingItemsLimit", u32::try_from(kept_items).ok());
    for (name, version) in [
        ("createdVersion", created),
        ("refreshedVersion", refreshed),
        ("minRefreshableVersion", minimum),
    ] {
        xml.optional(name, (version > 0).then_some(version));
    }
    xml.attribute("recordCount", count);
    xml.flag("upgradeOnRefresh", has(6), false);
    Ok(())
}

/// Where the data come from.
fn source(
    xml: &mut Xml,
    mut values: Values<'_>,
    records: &[Record<'_>],
    report: &mut Report,
) -> OmResult<()> {
    let (source, connection) = (values.u32()?, values.u32()?);
    let source = match source {
        0 => "worksheet",
        1 => "external",
        2 => "consolidation",
        3 => "scenario",
        _ => return Err(damaged("a pivot cache has an unknown source")),
    };
    xml.start("cacheSource").attribute("type", source);
    if source == "external" {
        xml.attribute("connectionId", connection);
    }
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_PCDS_RANGE => {
                let (is_name, _) = (values.u8()? & 1 != 0, values.u8()?);
                xml.start("worksheetSource");
                place(xml, &mut values, is_name)?;
                xml.end();
            }
            kind::BEGIN_PCDS_CONSOL => {
                let inner = children(records, &mut position, kind::END_PCDS_CONSOL);
                xml.start("consolidation");
                xml.flag("autoPage", values.u16()? & 1 != 0, true);
                consolidation(xml, inner, report)?;
                xml.end();
            }
            kind::FRT_BEGIN => {
                for record in children(records, &mut position, kind::FRT_END) {
                    if !is_known_later(record.kind) {
                        report.leave_out_kind("the source of a pivot cache", record.kind);
                    }
                }
            }
            kind::END_PCDS_RANGE => {}
            other => report.leave_out_kind("the source of a pivot cache", other),
        }
    }
    xml.end();
    Ok(())
}

/// Ranges whose data are put together.
fn consolidation(xml: &mut Xml, records: &[Record<'_>], report: &mut Report) -> OmResult<()> {
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_PCDSC_PAGES => {
                let inner = children(records, &mut position, kind::END_PCDSC_PAGES);
                xml.start("pages").attribute("count", values.u32()?);
                pages(xml, inner)?;
                xml.end();
            }
            kind::BEGIN_PCDSC_SETS => {
                let inner = children(records, &mut position, kind::END_PCDSC_SETS);
                xml.start("rangeSets").attribute("count", values.u32()?);
                for record in inner {
                    if record.kind == kind::BEGIN_PCDSC_SET {
                        range_set(xml, record.values())?;
                    }
                }
                xml.end();
            }
            other => report.leave_out_kind("the source of a pivot cache", other),
        }
    }
    Ok(())
}

fn range_set(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let mut items = [None; 4];
    for item in &mut items {
        *item = Some(values.u32()?).filter(|item| *item != u32::MAX);
    }
    let (is_name, _) = (values.u8()? & 1 != 0, values.u8()?);
    xml.start("rangeSet");
    for (name, item) in ["i1", "i2", "i3", "i4"].iter().zip(items) {
        xml.optional(name, item);
    }
    place(xml, &mut values, is_name)?;
    xml.end();
    Ok(())
}

/// A range or a name in this workbook or in another one.
fn place(xml: &mut Xml, values: &mut Values<'_>, is_name: bool) -> OmResult<()> {
    let flags = values.u8()?;
    let sheet = (flags & 2 != 0).then(|| values.text()).transpose()?;
    let book = (flags & 1 != 0).then(|| values.text()).transpose()?;
    if is_name {
        xml.attribute("name", xstring(&values.text()?));
    } else {
        xml.attribute("ref", values.range()?);
    }
    xml.optional("sheet", sheet.map(|sheet| xstring(&sheet)));
    xml.optional("r:id", book);
    Ok(())
}

fn pages(xml: &mut Xml, records: &[Record<'_>]) -> OmResult<()> {
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        if record.kind != kind::BEGIN_PCDSC_PAGE {
            continue;
        }
        xml.start("page");
        xml.attribute("count", record.values().u32()?);
        for item in children(records, &mut position, kind::END_PCDSC_PAGE) {
            if item.kind == kind::BEGIN_PCDSCP_ITEM {
                xml.start("pageItem");
                xml.attribute("name", xstring(&item.values().text()?)).end();
            }
        }
        xml.end();
    }
    Ok(())
}

/// Writes a field, and says how records hold its values if they do.
fn field(
    xml: &mut Xml,
    mut values: Values<'_>,
    records: &[Record<'_>],
    (fields, is_1904): (&[Field], bool),
    report: &mut Report,
) -> OmResult<Option<Column>> {
    let flags = values.u16()?;
    let format = values.u32()?;
    let data_type = values.u16()?;
    let (hierarchy, level) = (values.u32()?, values.u32()?);
    let is_in_records = flags & 4 != 0;
    if values.u32()? > 0 || flags & 1 << 4 != 0 {
        return Err(damaged("a pivot cache holds what is not supported"));
    }
    let name = values.text()?;
    let caption = (flags & 8 != 0).then(|| values.text()).transpose()?;
    xml.start("cacheField").attribute("name", name_text(&name));
    xml.optional("caption", caption.map(|caption| name_text(&caption)));
    xml.flag("serverField", flags & 1 != 0, false);
    xml.flag("uniqueList", flags & 2 == 0, true);
    xml.attribute("numFmtId", format);
    if flags & 1 << 8 != 0 {
        let formula = formula(&mut values, records, fields)?;
        xml.attribute("formula", name_text(&formula));
    }
    xml.optional("sqlType", (data_type != 0).then_some(data_type));
    xml.optional("hierarchy", (hierarchy != 0).then_some(hierarchy));
    xml.optional("level", (level != 0).then_some(level));
    xml.flag("databaseField", is_in_records, true);

    let mut column = Column::Texts;
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        let values = record.values();
        match record.kind {
            // The formula has used them already.
            kind::BEGIN_P_NAMES => {
                children(records, &mut position, kind::END_P_NAMES);
            }
            kind::BEGIN_PCDF_ATBL => {
                let inner = children(records, &mut position, kind::END_PCDF_ATBL);
                column = shared_items(xml, values, inner, is_1904, report)?;
            }
            kind::BEGIN_PCDF_GROUP => {
                let inner = children(records, &mut position, kind::END_PCDF_GROUP);
                group(xml, values, inner, is_1904, report)?;
            }
            kind::FRT_BEGIN => {
                for record in children(records, &mut position, kind::FRT_END) {
                    if !is_known_later(record.kind) {
                        report.leave_out_kind("a pivot cache", record.kind);
                    }
                }
            }
            other => report.leave_out_kind("a pivot cache", other),
        }
    }
    xml.end();
    Ok(is_in_records.then_some(column))
}

/// What kinds of values a field has, and those that are different from each other.
fn shared_items(
    xml: &mut Xml,
    mut values: Values<'_>,
    records: &[Record<'_>],
    is_1904: bool,
    report: &mut Report,
) -> OmResult<Column> {
    let flags = values.u16()?;
    let has = |bit: u16| flags >> bit & 1 != 0;
    let count = values.u32()?;
    let limits = has(8).then(|| Ok([values.f64()?, values.f64()?]));
    let limits = limits.transpose()?;
    let (has_dates, is_mixed) = (has(2), has(5));
    xml.start("sharedItems");
    xml.flag("containsSemiMixedTypes", has(0), true);
    xml.flag("containsNonDate", has(1), true);
    xml.flag("containsDate", has_dates, false);
    xml.flag("containsString", has(3), true);
    xml.flag("containsBlank", has(4), false);
    xml.flag("containsMixedTypes", is_mixed, false);
    xml.flag("containsNumber", has(6), false);
    xml.flag("containsInteger", has(7), false);
    match limits {
        Some(limits) if has(6) => {
            for (name, limit) in ["minValue", "maxValue"].iter().zip(limits) {
                xml.attribute(name, number(limit));
            }
        }
        Some(limits) if has_dates && !is_mixed => {
            if let [Ok(first), Ok(last)] = limits.map(|limit| serial_moment(limit, is_1904)) {
                xml.attribute("minDate", first).attribute("maxDate", last);
            }
        }
        _ => {}
    }
    xml.optional("count", (count > 0).then_some(count));
    xml.flag("longText", has(9), false);
    if !write_items(xml, records)? {
        report.leave_out("what else stands among the items of a pivot cache");
    }
    xml.end();
    Ok(if count > 0 {
        Column::Items
    } else if has(6) {
        Column::Numbers
    } else if has_dates && !has(3) {
        Column::Moments
    } else {
        Column::Texts
    })
}

/// How the items of a field are put together to groups.
fn group(
    xml: &mut Xml,
    mut values: Values<'_>,
    records: &[Record<'_>],
    is_1904: bool,
    report: &mut Report,
) -> OmResult<()> {
    let (parent, base) = (values.i32()?, values.i32()?);
    xml.start("fieldGroup");
    xml.optional("par", u32::try_from(parent).ok());
    xml.optional("base", u32::try_from(base).ok());
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_PCDFG_RANGE => {
                let by = values.u8()?;
                let flags = values.u8()?;
                let (start, end) = (values.f64()?, values.f64()?);
                let step = values.f64()?;
                let names = [
                    "range", "seconds", "minutes", "hours", "days", "months", "quarters", "years",
                ];
                let name = names.get(usize::from(by));
                let name = name.ok_or_else(|| damaged("a field is grouped by nothing"))?;
                xml.start("rangePr");
                xml.flag("autoStart", flags & 1 != 0, true);
                xml.flag("autoEnd", flags & 2 != 0, true);
                xml.optional("groupBy", (by != 0).then_some(name));
                if flags & 4 != 0 {
                    xml.attribute("startDate", serial_moment(start, is_1904)?);
                    xml.attribute("endDate", serial_moment(end, is_1904)?);
                } else {
                    xml.attribute("startNum", number(start));
                    xml.attribute("endNum", number(end));
                }
                let step = Some(step).filter(|step| *step > 0.0 && *step != 1.0);
                xml.optional("groupInterval", step.map(number));
                xml.end();
            }
            kind::BEGIN_PCDFG_DISCRETE => {
                let inner = children(records, &mut position, kind::END_PCDFG_DISCRETE);
                xml.start("discretePr");
                xml.attribute("count", values.u32()?);
                write_items(xml, inner)?;
                xml.end();
            }
            kind::BEGIN_PCDFG_ITEMS => {
                let inner = children(records, &mut position, kind::END_PCDFG_ITEMS);
                xml.start("groupItems");
                xml.attribute("count", values.u32()?);
                write_items(xml, inner)?;
                xml.end();
            }
            kind::END_PCDFG_RANGE => {}
            other => report.leave_out_kind("a pivot cache", other),
        }
    }
    xml.end();
    Ok(())
}

/// Translates the records of a cache.
pub(super) fn cache_records(part: &[u8], columns: &[Column]) -> OmResult<Vec<u8>> {
    let records = records_of(part)?;
    let mut xml = Xml::new();
    let mut is_open = false;
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_PIVOT_CACHE_RECORDS if !is_open => {
                is_open = true;
                xml.start("pivotCacheRecords").attribute("xmlns", MAIN);
                xml.attribute("xmlns:r", RELATIONSHIPS);
                xml.attribute("count", values.u32()?);
            }
            _ if !is_open => return Err(damaged("the records of a pivot cache have no start")),
            kind::END_PIVOT_CACHE_RECORDS => break,
            kind::PCR_RECORD => {
                xml.start("r");
                for column in columns {
                    let item = match column {
                        Column::Items => Item::Place(values.u32()?),
                        Column::Numbers => Item::Number(values.f64()?),
                        Column::Moments => Item::Moment(moment(&mut values)?),
                        Column::Texts => Item::Text(values.text()?),
                    };
                    item.start(&mut xml).end();
                }
                xml.end();
            }
            kind::PCR_RECORD_DT => {
                xml.start("r");
                for _ in columns {
                    let item = records.get(position);
                    let item = item.ok_or_else(|| damaged("a record of a pivot cache ends"))?;
                    position += 1;
                    let item = Item::read(item, &mut item.values())?;
                    let (item, _) = item.ok_or_else(|| damaged("a record holds no value"))?;
                    item.start(&mut xml).end();
                }
                xml.end();
            }
            kind::FRT_BEGIN => {
                children(&records, &mut position, kind::FRT_END);
            }
            _ => return Err(damaged("a record of a pivot cache cannot be read")),
        }
    }
    if !is_open {
        return Err(damaged("the records of a pivot cache have no start"));
    }
    xml.end();
    Ok(xml.into_bytes())
}
