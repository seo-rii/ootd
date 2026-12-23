//! Connections to data outside of the workbook, and the tables that show such data.

use super::filters::sort_state;
use super::{Report, children, kind, records_of};
use crate::records::{Record, Values, damaged};
use crate::xml::{MAIN, Xml, xstring};
use office_common::OmResult;

pub(super) fn connections(part: &[u8], report: &mut Report) -> OmResult<Vec<u8>> {
    let records = records_of(part)?;
    let mut xml = Xml::new();
    xml.start("connections").attribute("xmlns", MAIN);
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        match record.kind {
            kind::BEGIN_EXT_CONNECTIONS | kind::END_EXT_CONNECTIONS => {}
            kind::BEGIN_EXT_CONNECTION => {
                let inner = children(&records, &mut position, kind::END_EXT_CONNECTION);
                connection(&mut xml, record.values(), inner, report)?;
            }
            other => report.leave_out_kind("connections", other),
        }
    }
    xml.end();
    Ok(xml.into_bytes())
}

fn connection(
    xml: &mut Xml,
    mut values: Values<'_>,
    inner: &[Record<'_>],
    report: &mut Report,
) -> OmResult<()> {
    let (refreshed, least) = (values.u8()?, values.u8()?);
    let password = values.u8()?;
    values.skip(1)?;
    let interval = values.u16()?;
    let (flags, given) = (values.u16()?, values.u16()?);
    let has = |bit: u32| flags >> bit & 1 != 0;
    let kind = values.u32()?;
    let (reconnects, id) = (values.u32()?, values.u32()?);
    let credentials = values.u8()?;
    let mut optional = |bit: u32| {
        let is_given = given >> bit & 1 != 0;
        is_given.then(|| values.text()).transpose()
    };
    let (source, file, description) = (optional(0)?, optional(1)?, optional(2)?);
    let name = values.text()?;
    let sign_on = if given >> 4 & 1 != 0 {
        Some(values.text()?)
    } else {
        None
    };
    xml.start("connection").attribute("id", id);
    xml.optional("sourceFile", source.map(|text| xstring(&text)));
    xml.optional("odcFile", file.map(|text| xstring(&text)));
    xml.flag("keepAlive", has(0), false);
    if interval != 0 {
        xml.attribute("interval", interval);
    }
    xml.attribute("name", xstring(&name));
    xml.optional("description", description.map(|text| xstring(&text)));
    xml.attribute("type", kind);
    if matches!(reconnects, 2 | 3) {
        xml.attribute("reconnectionMethod", reconnects);
    }
    xml.attribute("refreshedVersion", refreshed);
    if least != 0 {
        xml.attribute("minRefreshableVersion", least);
    }
    xml.flag("savePassword", password == 1, false);
    xml.flag("new", has(1), false);
    xml.flag("deleted", has(2), false);
    xml.flag("onlyUseConnectionFile", has(3), false);
    xml.flag("background", has(4), false);
    xml.flag("refreshOnLoad", has(5), false);
    xml.flag("saveData", has(6), false);
    match credentials {
        1 => xml.attribute("credentials", "none"),
        2 => xml.attribute("credentials", "stored"),
        3 => xml.attribute("credentials", "prompt"),
        _ => xml,
    };
    xml.optional("singleSignOnId", sign_on.map(|text| xstring(&text)));
    let mut position = 0;
    while let Some(record) = inner.get(position) {
        position += 1;
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_EC_DB_PROPS => {
                let (command_kind, given) = (values.u32()?, values.u8()?);
                let connection = values.text()?;
                let command = if given & 2 != 0 {
                    Some(values.text()?)
                } else {
                    None
                };
                let on_server = if given & 1 != 0 {
                    Some(values.text()?)
                } else {
                    None
                };
                xml.start("dbPr")
                    .attribute("connection", xstring(&connection));
                xml.optional("command", command.map(|text| xstring(&text)));
                xml.optional("serverCommand", on_server.map(|text| xstring(&text)));
                if command_kind != 2 {
                    xml.attribute("commandType", command_kind);
                }
                xml.end();
            }
            kind::BEGIN_EC_OLAP_PROPS => {
                let flags = values.u16()?;
                let has = |bit: u32| flags >> bit & 1 != 0;
                let rows = values.u32()?;
                let connection = if values.u8()? & 1 != 0 {
                    Some(values.text()?)
                } else {
                    None
                };
                xml.start("olapPr").flag("local", has(0), false);
                xml.optional("localConnection", connection.map(|text| xstring(&text)));
                xml.flag("localRefresh", !has(1), true);
                xml.flag("sendLocale", has(6), false);
                if rows != 0 {
                    xml.attribute("rowDrillCount", rows);
                }
                xml.flag("serverFill", has(2), true);
                xml.flag("serverNumberFormat", has(5), true);
                xml.flag("serverFont", has(4), true);
                xml.flag("serverFontColor", has(3), true).end();
            }
            kind::BEGIN_EC_WEB_PROPS => web_page(xml, values)?,
            kind::BEGIN_EC_TXT_WIZ => {
                let fields = children(inner, &mut position, kind::END_EC_TXT_WIZ);
                text_file(xml, values, fields)?;
            }
            kind::END_EC_DB_PROPS | kind::END_EC_OLAP_PROPS | kind::END_EC_WEB_PROPS => {}
            other => report.leave_out_kind(&format!("the connection {name}"), other),
        }
    }
    xml.end();
    Ok(())
}

fn web_page(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let formats = values.u8()?;
    let bytes = values.take(3)?;
    let flags = u16::from_le_bytes([bytes[0], bytes[1]]);
    let has = |bit: u32| flags >> bit & 1 != 0;
    let given = values.u8()?;
    let mut optional = |bit: u32| {
        let is_given = given >> bit & 1 != 0;
        is_given.then(|| values.text()).transpose()
    };
    let (address, post, edited) = (optional(2)?, optional(0)?, optional(1)?);
    xml.start("webPr").flag("xml", has(0), false);
    xml.flag("sourceData", has(1), false);
    xml.flag("parsePre", has(2), false);
    xml.flag("consecutive", has(3), false);
    xml.flag("firstRow", has(4), false);
    xml.flag("xl97", has(5), false);
    xml.flag("textDates", has(6), false);
    xml.flag("xl2000", has(7), false);
    xml.optional("url", address.map(|text| xstring(&text)));
    xml.optional("post", post.map(|text| xstring(&text)));
    xml.flag("htmlTables", has(8), false);
    match formats {
        1 => xml.attribute("htmlFormat", "rtf"),
        2 => xml.attribute("htmlFormat", "all"),
        _ => xml,
    };
    xml.optional("editPage", edited.map(|text| xstring(&text)));
    xml.end();
    Ok(())
}

fn text_file(xml: &mut Xml, mut values: Values<'_>, fields: &[Record<'_>]) -> OmResult<()> {
    const FIELDS: [&str; 10] = [
        "general", "text", "MDY", "DMY", "YMD", "MYD", "DYM", "YDM", "skip", "EMD",
    ];
    let flags = values.u32()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    // The numbers up to 2 are not code pages, but say for which system the file was written.
    let (system, code_page) = (flags & 3, flags >> 2 & 0x3FF);
    let delimiter = values.characters(1)?;
    let first_row = values.u32()?;
    let (point, separator) = (char::from(values.u8()?), char::from(values.u8()?));
    let source = values.text()?;
    xml.start("textPr").flag("prompt", has(20), true);
    match system {
        0 => xml.attribute("fileType", "mac"),
        2 => xml.attribute("fileType", "dos"),
        _ => xml,
    };
    if code_page > 2 {
        xml.attribute("codePage", code_page);
    }
    if first_row != 1 {
        xml.attribute("firstRow", first_row);
    }
    xml.attribute("sourceFile", xstring(&source));
    xml.flag("delimited", has(12), true);
    if point != '.' && point != '\0' {
        xml.attribute("decimal", point);
    }
    if separator != ',' && separator != '\0' {
        xml.attribute("thousands", separator);
    }
    xml.flag("tab", has(13), true);
    xml.flag("space", has(14), false);
    xml.flag("comma", has(15), false);
    xml.flag("semicolon", has(16), false);
    xml.flag("consecutive", has(17), false);
    match flags >> 18 & 3 {
        1 => xml.attribute("qualifier", "singleQuote"),
        2 | 3 => xml.attribute("qualifier", "none"),
        _ => xml,
    };
    if has(21) {
        xml.attribute("delimiter", xstring(&delimiter));
    }
    let mut list = Xml::piece();
    let mut count = 0;
    for record in fields {
        if record.kind == kind::BEGIN_EC_TW_FLD_INFO {
            let mut values = record.values();
            let (kind, start) = (values.u32()?, values.u32()?);
            let name = FIELDS.get(kind as usize);
            let name = name.ok_or_else(|| damaged("a field of a text has an unknown kind"))?;
            list.start("textField");
            if kind != 0 {
                list.attribute("type", name);
            }
            if start != 0 {
                list.attribute("position", start);
            }
            list.end();
            count += 1;
        }
    }
    if count > 0 {
        xml.start("textFields").attribute("count", count);
        xml.insert(list).end();
    }
    xml.end();
    Ok(())
}

/// A table whose data come from a connection.
pub(super) fn query_table(part: &[u8], report: &mut Report) -> OmResult<Vec<u8>> {
    let records = records_of(part)?;
    let mut xml = Xml::new();
    let mut position = 0;
    let start = records
        .iter()
        .position(|record| record.kind == kind::BEGIN_QSI);
    let start = start.ok_or_else(|| damaged("a query table has no start"))?;
    let mut values = records[start].values();
    let flags = values.u32()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    let format = values.u16()?;
    let connection = values.u32()?;
    let name = values.text()?;
    xml.start("queryTable").attribute("xmlns", MAIN);
    xml.attribute("name", xstring(&name));
    xml.flag("headers", has(0), true);
    xml.flag("rowNumbers", has(1), false);
    xml.flag("disableRefresh", has(2), false);
    xml.flag("backgroundRefresh", has(3), true);
    xml.flag("firstBackgroundRefresh", has(4), false);
    xml.flag("refreshOnLoad", has(5), false);
    match (has(6), has(7)) {
        (false, true) => xml.attribute("growShrinkType", "overwriteClear"),
        (false, false) => xml.attribute("growShrinkType", "insertClear"),
        _ => &mut xml,
    };
    xml.flag("fillFormulas", has(8), false);
    xml.flag("removeDataOnSave", !has(9), false);
    xml.flag("disableEdit", has(10), false);
    xml.flag("preserveFormatting", has(11), true);
    xml.flag("adjustColumnWidth", has(12), true);
    xml.flag("intermediate", has(13), false);
    xml.attribute("connectionId", connection);
    xml.attribute("autoFormatId", format);
    for (bit, name) in [
        (14, "applyNumberFormats"),
        (15, "applyFontFormats"),
        (16, "applyAlignmentFormats"),
        (17, "applyBorderFormats"),
        (18, "applyPatternFormats"),
        (19, "applyWidthHeightFormats"),
    ] {
        xml.attribute(name, u8::from(has(bit)));
    }
    let records = &records[start + 1..];
    while let Some(record) = records.get(position) {
        position += 1;
        match record.kind {
            kind::BEGIN_QSIR => {
                let inner = children(records, &mut position, kind::END_QSIR);
                refresh(&mut xml, record.values(), inner, report)?;
            }
            kind::END_QSI => break,
            kind::FRT_BEGIN => {
                children(records, &mut position, kind::FRT_END);
            }
            other => report.leave_out_kind("a query table", other),
        }
    }
    xml.end();
    Ok(xml.into_bytes())
}

fn refresh(
    xml: &mut Xml,
    mut values: Values<'_>,
    inner: &[Record<'_>],
    report: &mut Report,
) -> OmResult<()> {
    let flags = values.u16()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    let next_field = values.u32()?;
    let (left, right) = (values.u16()?, values.u16()?);
    xml.start("queryTableRefresh");
    xml.flag("preserveSortFilterLayout", has(0), true);
    xml.flag("fieldIdWrapped", has(3), false);
    xml.flag("headersInLastRefresh", has(4), true);
    if flags >> 5 & 0x1F != 0 {
        xml.attribute("minimumVersion", flags >> 5 & 0x1F);
    }
    xml.attribute("nextId", next_field);
    if left != 0 {
        xml.attribute("unboundColumnsLeft", left);
    }
    if right != 0 {
        xml.attribute("unboundColumnsRight", right);
    }
    let mut position = 0;
    while let Some(record) = inner.get(position) {
        position += 1;
        match record.kind {
            kind::BEGIN_QSI_FS => {
                let fields = children(inner, &mut position, kind::END_QSI_FS).iter();
                let fields = fields.filter(|record| record.kind == kind::BEGIN_QSIF);
                xml.start("queryTableFields");
                xml.attribute("count", fields.clone().count());
                for record in fields {
                    let mut values = record.values();
                    let flags = values.u32()?;
                    let has = |bit: u32| flags >> bit & 1 != 0;
                    let (id, column) = (values.u32()?, values.u32()?);
                    xml.start("queryTableField").attribute("id", id);
                    if has(4) {
                        xml.attribute("name", xstring(&values.text()?));
                    }
                    xml.flag("dataBound", !has(0), true);
                    xml.flag("rowNumbers", has(2), false);
                    xml.flag("fillFormulas", has(1), false);
                    xml.flag("clipped", has(3), false);
                    if column != 0 {
                        xml.attribute("tableColumnId", column);
                    }
                    xml.end();
                }
                xml.end();
            }
            kind::BEGIN_DELETED_NAMES => {
                let names = children(inner, &mut position, kind::END_DELETED_NAMES).iter();
                let names = names.filter(|record| record.kind == kind::BEGIN_DELETED_NAME);
                xml.start("queryTableDeletedFields");
                xml.attribute("count", names.clone().count());
                for record in names {
                    let name = record.values().text()?;
                    xml.start("deletedField").attribute("name", xstring(&name));
                    xml.end();
                }
                xml.end();
            }
            kind::BEGIN_SORT_STATE => {
                let conditions = children(inner, &mut position, kind::END_SORT_STATE);
                sort_state(xml, record.values(), conditions, report)?;
            }
            other => report.leave_out_kind("a query table", other),
        }
    }
    xml.end();
    Ok(())
}
