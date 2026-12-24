//! What a file says about the workbook as a document, such as its title and its author
//! ([MS-OLEPS] and [MS-OSHARED] 2.3.3).

use super::Report;
use super::build::Package;
use crate::records::{Values, damaged};
use crate::xml::{Xml, number, xstring};
use encoding_rs::Encoding;
use office_common::OmResult;
use std::collections::BTreeMap;

const PACKAGE_METADATA: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata";
const TYPES: &str = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";

/// The kind of the set with the properties that users define.
const USER_DEFINED: [u8; 4] = [0x05, 0xD5, 0xCD, 0xD5];

/// In this set, a property with this bit names the cells that another one gets its value from.
const IS_LINK: u32 = 1 << 24;

#[derive(Debug, Clone, PartialEq)]
enum Value {
    Whole(i32),
    Number(f64),
    Truth(bool),
    Text(String),
    /// Tenths of a microsecond, since the year 1601 if it is a point in time.
    Time(u64),
}

#[derive(Default)]
struct PropertySet {
    values: BTreeMap<u32, Value>,
    names: BTreeMap<u32, String>,
}

/// The encoding of a code page of Windows. The first one is what Excel used most.
fn encoding(page: u16) -> &'static Encoding {
    match page {
        874 => encoding_rs::WINDOWS_874,
        932 | 10001 => encoding_rs::SHIFT_JIS,
        936 | 10008 => encoding_rs::GBK,
        949 | 10003 => encoding_rs::EUC_KR,
        950 | 10002 => encoding_rs::BIG5,
        1200 => encoding_rs::UTF_16LE,
        1250 => encoding_rs::WINDOWS_1250,
        1251 => encoding_rs::WINDOWS_1251,
        1253 => encoding_rs::WINDOWS_1253,
        1254 => encoding_rs::WINDOWS_1254,
        1255 => encoding_rs::WINDOWS_1255,
        1256 => encoding_rs::WINDOWS_1256,
        1257 => encoding_rs::WINDOWS_1257,
        1258 => encoding_rs::WINDOWS_1258,
        10000 => encoding_rs::MACINTOSH,
        10007 => encoding_rs::X_MAC_CYRILLIC,
        65001 => encoding_rs::UTF_8,
        _ => encoding_rs::WINDOWS_1252,
    }
}

/// A text up to the zero that ends it.
fn decoded(bytes: &[u8], page: u16) -> String {
    let (text, _) = encoding(page).decode_without_bom_handling(bytes);
    let end = text.find('\0').unwrap_or(text.len());
    text[..end].to_string()
}

impl PropertySet {
    /// Reads the set that begins with its size and the places of its values.
    fn read(set: &[u8]) -> OmResult<Self> {
        let mut values = Values::new(set);
        values.skip(4)?;
        let count = values.count(8)?;
        let mut places = Vec::with_capacity(count);
        for _ in 0..count {
            places.push((values.u32()?, values.u32()? as usize));
        }
        let at = |place: usize| Values::new(set.get(place..).unwrap_or_default());
        let mut page = 1252;
        if let Some((_, place)) = places.iter().find(|(id, _)| *id == 1) {
            let mut value = at(*place);
            value.skip(4)?;
            page = value.u16()?;
        }
        let mut read = Self::default();
        for (id, place) in places {
            // A value that is damaged does not cost the others.
            match id {
                0 => read.names = names(at(place), page).unwrap_or_default(),
                1 => {}
                _ => {
                    if let Ok(Some(value)) = value(at(place), page) {
                        read.values.insert(id, value);
                    }
                }
            }
        }
        Ok(read)
    }

    fn text(&self, id: u32) -> Option<String> {
        match self.values.get(&id)? {
            Value::Text(text) if !text.is_empty() => Some(xstring(text)),
            _ => None,
        }
    }

    fn time(&self, id: u32) -> Option<u64> {
        match self.values.get(&id)? {
            Value::Time(time) if *time > 0 => Some(*time),
            _ => None,
        }
    }

    fn whole(&self, id: u32) -> Option<i32> {
        match self.values.get(&id)? {
            Value::Whole(value) => Some(*value),
            _ => None,
        }
    }

    fn truth(&self, id: u32) -> Option<bool> {
        match self.values.get(&id)? {
            Value::Truth(value) => Some(*value),
            _ => None,
        }
    }
}

fn names(mut values: Values<'_>, page: u16) -> OmResult<BTreeMap<u32, String>> {
    let count = values.count(8)?;
    let mut names = BTreeMap::new();
    for _ in 0..count {
        let id = values.u32()?;
        let length = values.count(1)?;
        let is_wide = page == 1200;
        let size = if is_wide { length * 2 } else { length };
        names.insert(id, decoded(values.take(size)?, page));
        if is_wide && size % 4 != 0 {
            values.skip(4 - size % 4)?;
        }
    }
    Ok(names)
}

/// A value of one of the kinds that properties of documents have.
fn value(mut values: Values<'_>, page: u16) -> OmResult<Option<Value>> {
    let kind = values.u16()?;
    values.skip(2)?;
    Ok(Some(match kind {
        0x02 => Value::Whole(values.i16()?.into()),
        0x03 | 0x16 => Value::Whole(values.i32()?),
        0x05 => Value::Number(values.f64()?),
        0x0B => Value::Truth(values.u16()? != 0),
        0x1E => {
            let size = values.count(1)?;
            Value::Text(decoded(values.take(size)?, page))
        }
        0x1F => {
            let length = values.count(2)?;
            Value::Text(decoded(values.take(length * 2)?, 1200))
        }
        0x40 => {
            let (low, high) = (values.u32()?, values.u32()?);
            Value::Time(u64::from(high) << 32 | u64::from(low))
        }
        _ => return Ok(None),
    }))
}

/// The sets of a stream, each with the start of its kind.
fn property_sets(stream: &[u8]) -> OmResult<Vec<([u8; 4], PropertySet)>> {
    let mut values = Values::new(stream);
    if values.u16()? != 0xFFFE {
        return Err(damaged(
            "the properties of the document begin in an unknown way",
        ));
    }
    values.skip(22)?;
    let count = values.count(20)?;
    let mut sets = Vec::new();
    for _ in 0..count.min(2) {
        let kind = values.take(16)?;
        let kind = [kind[0], kind[1], kind[2], kind[3]];
        let place = values.u32()? as usize;
        let set = PropertySet::read(stream.get(place..).unwrap_or_default())?;
        sets.push((kind, set));
    }
    Ok(sets)
}

/// A point in time as `[ISO 8601]` writes it.
fn moment(time: u64) -> String {
    let seconds = time / 10_000_000;
    let (days, seconds) = (seconds / 86_400, seconds % 86_400);
    // The calendar repeats after 400 years. They begin in March here, so that the days that only
    // leap years have are the last ones, and are counted from the year 0.
    let days = days + 584_694;
    let (era, day) = (days / 146_097, days % 146_097);
    let year = (day - day / 1_460 + day / 36_524 - day / 146_096) / 365;
    let day = day - (365 * year + year / 4 - year / 100);
    let month = (5 * day + 2) / 153;
    let date = day - (153 * month + 2) / 5 + 1;
    let (month, next) = if month < 10 {
        (month + 3, 0)
    } else {
        (month - 9, 1)
    };
    let year = era * 400 + year + next;
    let (hour, minute, second) = (seconds / 3_600, seconds / 60 % 60, seconds % 60);
    format!("{year:04}-{month:02}-{date:02}T{hour:02}:{minute:02}:{second:02}Z")
}

fn core_part(summary: &PropertySet, more: &PropertySet) -> Vec<u8> {
    let mut xml = Xml::new();
    xml.start("cp:coreProperties");
    for (prefix, address) in [
        (
            "cp",
            "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
        ),
        ("dc", "http://purl.org/dc/elements/1.1/"),
        ("dcterms", "http://purl.org/dc/terms/"),
        ("dcmitype", "http://purl.org/dc/dcmitype/"),
        ("xsi", "http://www.w3.org/2001/XMLSchema-instance"),
    ] {
        xml.attribute(&format!("xmlns:{prefix}"), address);
    }
    for (name, text) in [
        ("dc:title", summary.text(2)),
        ("dc:subject", summary.text(3)),
        ("dc:creator", summary.text(4)),
        ("cp:keywords", summary.text(5)),
        ("dc:description", summary.text(6)),
        ("cp:lastModifiedBy", summary.text(8)),
        ("cp:revision", summary.text(9)),
        ("cp:lastPrinted", summary.time(11).map(moment)),
    ] {
        if let Some(text) = text {
            xml.element(name, &text);
        }
    }
    for (name, id) in [("dcterms:created", 12), ("dcterms:modified", 13)] {
        if let Some(time) = summary.time(id) {
            xml.start(name).attribute("xsi:type", "dcterms:W3CDTF");
            xml.text(&moment(time)).end();
        }
    }
    for (name, id) in [
        ("cp:category", 2),
        ("cp:contentStatus", 27),
        ("dc:language", 28),
        ("cp:version", 29),
    ] {
        if let Some(text) = more.text(id) {
            xml.element(name, &text);
        }
    }
    xml.end();
    xml.into_bytes()
}

fn application_part(summary: &PropertySet, more: &PropertySet) -> Vec<u8> {
    let mut xml = Xml::new();
    xml.start("Properties").attribute(
        "xmlns",
        "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
    );
    let truth = |id: u32| more.truth(id).map(|value| value.to_string());
    // The time that people worked on it, in minutes.
    let minutes = summary.time(10).map(|time| time / 600_000_000);
    // The two halves of the version.
    let version = more.whole(23).filter(|version| *version > 0);
    let version = version.map(|version| format!("{}.{:04}", version >> 16, version & 0xFFFF));
    for (name, text) in [
        ("Template", summary.text(7)),
        ("TotalTime", minutes.map(|minutes| minutes.to_string())),
        ("Application", summary.text(18)),
        (
            "DocSecurity",
            summary.whole(19).map(|value| value.to_string()),
        ),
        ("ScaleCrop", truth(11)),
        ("Manager", more.text(14)),
        ("Company", more.text(15)),
        ("LinksUpToDate", truth(16)),
        ("SharedDoc", truth(19)),
        ("HyperlinksChanged", truth(22)),
        ("AppVersion", version),
    ] {
        if let Some(text) = text {
            xml.element(name, &text);
        }
    }
    xml.end();
    xml.into_bytes()
}

/// The properties that users define, if there are any.
fn user_defined_part(set: &PropertySet) -> Option<Vec<u8>> {
    let mut xml = Xml::new();
    xml.start("Properties").attribute(
        "xmlns",
        "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
    );
    xml.attribute("xmlns:vt", TYPES);
    let mut number_of_property = 2;
    for (id, value) in set.values.range(..IS_LINK) {
        // Excel has properties of its own here, about links and the like.
        let name = set.names.get(id);
        let Some(name) = name.filter(|name| !name.is_empty() && !name.starts_with("_PID_")) else {
            continue;
        };
        xml.start("property");
        xml.attribute("fmtid", "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}");
        xml.attribute("pid", number_of_property);
        number_of_property += 1;
        xml.attribute("name", xstring(name));
        if let Some(Value::Text(source)) = set.values.get(&(id | IS_LINK)) {
            xml.attribute("linkTarget", xstring(source));
        }
        match value {
            Value::Whole(value) => xml.element("vt:i4", &value.to_string()),
            Value::Number(value) => xml.element("vt:r8", &number(*value)),
            Value::Truth(value) => xml.element("vt:bool", &value.to_string()),
            Value::Text(text) => xml.element("vt:lpwstr", &xstring(text)),
            Value::Time(time) => xml.element("vt:filetime", &moment(*time)),
        };
        xml.end();
    }
    xml.end();
    (number_of_property > 2).then(|| xml.into_bytes())
}

/// Adds the parts with the properties of the document. `streams` are the two that have them.
pub(super) fn add_properties(
    streams: &[Option<Vec<u8>>; 2],
    package: &mut Package,
    report: &mut Report,
) {
    let mut sets = [const { Vec::new() }; 2];
    for (sets, stream) in sets.iter_mut().zip(streams) {
        if let Some(stream) = stream {
            match property_sets(stream) {
                Ok(read) => *sets = read,
                Err(_) => report.leave_out("properties of the document"),
            }
        }
    }
    if sets.iter().all(Vec::is_empty) {
        return;
    }
    let [summary, more] = sets;
    let user_defined = more.iter().find(|(kind, _)| *kind == USER_DEFINED);
    let user_defined = user_defined.and_then(|(_, set)| user_defined_part(set));
    let first = |sets: Vec<([u8; 4], PropertySet)>| {
        let mut sets = sets.into_iter();
        let set = sets.find(|(kind, _)| *kind != USER_DEFINED);
        set.map(|(_, set)| set).unwrap_or_default()
    };
    let (summary, more) = (first(summary), first(more));
    let mut add = |name: &str, relationship: &str, content_type: &'static str, bytes| {
        let part = package.add(format!("docProps/{name}.xml"), content_type, bytes);
        package.relate_root(relationship, part);
    };
    add(
        "core",
        &format!("{PACKAGE_METADATA}/core-properties"),
        "application/vnd.openxmlformats-package.core-properties+xml",
        core_part(&summary, &more),
    );
    add(
        "app",
        "extended-properties",
        "application/vnd.openxmlformats-officedocument.extended-properties+xml",
        application_part(&summary, &more),
    );
    if let Some(bytes) = user_defined {
        add(
            "custom",
            "custom-properties",
            "application/vnd.openxmlformats-officedocument.custom-properties+xml",
            bytes,
        );
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn moments_have_the_calendar_of_today() {
        const DAY: u64 = 86_400 * 10_000_000;
        assert_eq!(moment(0), "1601-01-01T00:00:00Z");
        assert_eq!(moment(58 * DAY), "1601-02-28T00:00:00Z");
        assert_eq!(moment(59 * DAY), "1601-03-01T00:00:00Z");
        assert_eq!(moment(134_774 * DAY), "1970-01-01T00:00:00Z");
        assert_eq!(moment(145_790 * DAY), "2000-02-29T00:00:00Z");
        assert_eq!(moment(145_791 * DAY - 1), "2000-02-29T23:59:59Z");
    }

    fn padded(mut bytes: Vec<u8>) -> Vec<u8> {
        bytes.resize(bytes.len().next_multiple_of(4), 0);
        bytes
    }

    fn typed(kind: u32, value: &[u8]) -> Vec<u8> {
        padded([&kind.to_le_bytes()[..], value].concat())
    }

    fn text(bytes: &[u8]) -> Vec<u8> {
        let size = u32::try_from(bytes.len() + 1).unwrap();
        typed(0x1E, &[&size.to_le_bytes()[..], bytes, &[0]].concat())
    }

    fn set(values: &[(u32, Vec<u8>)]) -> Vec<u8> {
        let mut place = 8 + 8 * u32::try_from(values.len()).unwrap();
        let mut places = Vec::new();
        for (id, value) in values {
            places.extend([id.to_le_bytes(), place.to_le_bytes()].concat());
            place += u32::try_from(value.len()).unwrap();
        }
        let count = u32::try_from(values.len()).unwrap();
        let mut set = [place.to_le_bytes(), count.to_le_bytes()].concat();
        set.extend(places);
        set.extend(values.iter().flat_map(|(_, value)| value.clone()));
        set
    }

    #[test]
    fn properties_are_read_in_their_code_page() {
        let page = typed(0x02, &949_u16.to_le_bytes());
        let summary = set(&[
            (1, page.clone()),
            (4, text(&[0xC8, 0xAB, b'!'])),
            (
                12,
                typed(0x40, &(134_774 * 864_000_000_000_u64).to_le_bytes()),
            ),
            (19, typed(0x03, &[0; 4])),
        ]);
        let read = PropertySet::read(&summary).expect("set");
        assert_eq!(read.text(4).as_deref(), Some("홍!"));
        let part = core_part(&read, &PropertySet::default());
        let part = String::from_utf8(part).expect("text");
        assert!(part.contains("<dc:creator>홍!</dc:creator>"), "{part}");
        assert!(
            part.contains("\"dcterms:W3CDTF\">1970-01-01T00:00:00Z<"),
            "{part}"
        );

        let names = [
            &3_u32.to_le_bytes()[..],
            &[2, 0, 0, 0, 5, 0, 0, 0],
            b"Paid\0",
            &[3, 0, 0, 0, 5, 0, 0, 0],
            b"Rate\0",
            &[4, 0, 0, 0, 9, 0, 0, 0],
            b"_PID_GID\0",
        ]
        .concat();
        let user_defined = set(&[
            (0, padded(names)),
            (1, page),
            (2, typed(0x0B, &[0xFF, 0xFF])),
            (3, typed(0x05, &1.5_f64.to_le_bytes())),
            (4, text(b"x")),
            (3 | IS_LINK, text(b"Rates")),
        ]);
        let read = PropertySet::read(&user_defined).expect("set");
        let part = String::from_utf8(user_defined_part(&read).expect("part")).expect("text");
        assert!(
            part.contains(r#"pid="2" name="Paid"><vt:bool>true<"#),
            "{part}"
        );
        assert!(part.contains(r#"name="Rate" linkTarget="Rates"><vt:r8>1.5<"#));
        assert!(!part.contains("_PID"));
        for size in 0..user_defined.len() {
            let _ = PropertySet::read(&user_defined[..size]);
        }
    }
}
