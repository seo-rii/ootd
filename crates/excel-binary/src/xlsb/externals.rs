//! `externalLink1.bin`: another workbook that formulas read, or a program that sends data.

use super::{Report, children, kind, records_of};
use crate::formula::{Book, DefinedName, corner_text, error_text};
use crate::records::{Record, Values, address, damaged};
use crate::xml::{MAIN, RELATIONSHIPS, Xml, number, xstring};
use office_common::{OmResult, sheet_qualifier_text};

/// The sheets and names of another workbook, which formulas count.
pub(super) fn book(part: &[u8], number: usize) -> OmResult<Book> {
    let records = records_of(part)?;
    let mut names = Vec::<DefinedName>::new();
    let mut sheets = Vec::new();
    for record in &records {
        let mut values = record.values();
        match record.kind {
            kind::SUP_TABS => sheets = sheet_names(values)?,
            kind::SUP_NAME_START => names.push(DefinedName {
                text: values.text()?,
                sheet: None,
            }),
            kind::SUP_NAME_BITS => {
                values.skip(2)?;
                let sheet = values.u32()?;
                if let Some(name) = names.last_mut() {
                    name.sheet = (sheet != 0).then(|| sheet as usize - 1);
                }
            }
            _ => {}
        }
    }
    Ok(Book::Other {
        number,
        sheets,
        names,
    })
}

fn sheet_names(mut values: Values<'_>) -> OmResult<Vec<String>> {
    let count = values.count(4)?;
    (0..count).map(|_| values.text()).collect()
}

pub(super) fn external_link(part: &[u8], report: &mut Report) -> OmResult<Vec<u8>> {
    let records = records_of(part)?;
    let mut xml = Xml::new();
    xml.start("externalLink").attribute("xmlns", MAIN);
    xml.attribute("xmlns:r", RELATIONSHIPS);
    let first = records.iter();
    let mut first = first.filter(|record| record.kind == kind::BEGIN_SUP_BOOK);
    let first = first
        .next()
        .ok_or_else(|| damaged("a link names no source"))?;
    let mut values = first.values();
    match values.u16()? {
        0 => {
            let id = values.optional_text()?.unwrap_or_default();
            xml.start("externalBook").attribute("r:id", id);
            other_workbook(&mut xml, &records, report)?;
        }
        1 => {
            let (service, topic) = (values.text()?, values.text()?);
            xml.start("ddeLink")
                .attribute("ddeService", xstring(&service));
            xml.attribute("ddeTopic", xstring(&topic));
            items(&mut xml, &records, ("ddeItems", "ddeItem"))?;
        }
        2 => {
            let id = values.optional_text()?.unwrap_or_default();
            let program = values.text()?;
            xml.start("oleLink").attribute("r:id", id);
            xml.attribute("progId", xstring(&program));
            items(&mut xml, &records, ("oleItems", "oleItem"))?;
        }
        _ => return Err(damaged("a link has an unknown source")),
    }
    xml.end().end();
    Ok(xml.into_bytes())
}

/// The one reference that a name of another workbook can have.
fn external_reference(mut values: Values<'_>, sheets: &[String]) -> OmResult<Option<String>> {
    if values.u32()? == 0 {
        return Ok(None);
    }
    let token = values.u8()?;
    if token == 0x1C {
        return Ok(Some("#REF!".to_string()));
    }
    let tabs = (values.i16()?, values.i16()?);
    let name = |tab: i16| sheets.get(usize::try_from(tab).ok()?);
    let sheet = match (name(tabs.0), name(tabs.1)) {
        (Some(first), Some(last)) if first == last => sheet_qualifier_text(first),
        (Some(first), Some(last)) => {
            let names = format!("{first}:{last}").replace('\'', "''");
            format!("'{names}'!")
        }
        _ => "#REF!".to_string(),
    };
    Ok(Some(match token {
        0x3A => {
            let row = u32::from(values.u16()?);
            sheet + &corner_text(row, values.u16()?)
        }
        0x3B => {
            let rows = (u32::from(values.u16()?), u32::from(values.u16()?));
            let first = corner_text(rows.0, values.u16()?);
            format!("{sheet}{first}:{}", corner_text(rows.1, values.u16()?))
        }
        _ => sheet + "#REF!",
    }))
}

fn other_workbook(xml: &mut Xml, records: &[Record<'_>], report: &mut Report) -> OmResult<()> {
    let mut sheets = Vec::new();
    let mut names = Xml::piece();
    let mut tables = Xml::piece();
    let mut position = 0;
    let mut name = None;
    while let Some(record) = records.get(position) {
        position += 1;
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_SUP_BOOK | kind::END_SUP_BOOK | kind::SUP_NAME_END => {}
            kind::SUP_TABS => sheets = sheet_names(values)?,
            kind::SUP_NAME_START => name = Some((values.text()?, None)),
            kind::SUP_NAME_FMLA => {
                if let Some(name) = &mut name {
                    name.1 = external_reference(values, &sheets)?;
                }
            }
            kind::SUP_NAME_BITS => {
                values.skip(2)?;
                let sheet = values.u32()?;
                if let Some((name, reference)) = name.take() {
                    names.start("definedName").attribute("name", xstring(&name));
                    names.optional("refersTo", reference.map(|text| format!("={text}")));
                    if sheet != 0 {
                        names.attribute("sheetId", sheet - 1);
                    }
                    names.end();
                }
            }
            kind::EXTERN_TABLE_START => {
                let sheet = values.u32()?;
                let has_failed = values.u8()? & 1 != 0;
                let inner = children(records, &mut position, kind::EXTERN_TABLE_END);
                tables.start("sheetData").attribute("sheetId", sheet);
                tables.flag("refreshError", has_failed, false);
                remembered_cells(&mut tables, inner)?;
                tables.end();
            }
            other => report.leave_out_kind("a link to another workbook", other),
        }
    }
    if !sheets.is_empty() {
        xml.start("sheetNames");
        for sheet in &sheets {
            xml.value("sheetName", xstring(sheet));
        }
        xml.end();
    }
    for (element, list) in [("definedNames", names), ("sheetDataSet", tables)] {
        if !list.is_empty() {
            xml.start(element).insert(list).end();
        }
    }
    Ok(())
}

/// Writes what the workbook remembers of the cells that its formulas read.
fn remembered_cells(xml: &mut Xml, records: &[Record<'_>]) -> OmResult<()> {
    let mut row = None;
    for record in records {
        let mut values = record.values();
        if record.kind == kind::EXTERN_ROW_HDR {
            if row.is_some() {
                xml.end();
            }
            let number = values.u32()?;
            xml.start("row").attribute("r", u64::from(number) + 1);
            row = Some(number);
            continue;
        }
        let (kind, is_text) = match record.kind {
            kind::EXTERN_CELL_BLANK => continue,
            kind::EXTERN_CELL_REAL => (None, false),
            kind::EXTERN_CELL_BOOL => (Some("b"), false),
            kind::EXTERN_CELL_ERROR => (Some("e"), false),
            kind::EXTERN_CELL_STRING => (Some("str"), true),
            _ => continue,
        };
        let row = row.ok_or_else(|| damaged("a cell stands before the first row"))?;
        let column = values.u32()?;
        xml.start("cell").attribute("r", address(row, column));
        xml.optional("t", kind);
        let value = match kind {
            _ if is_text => xstring(&values.text()?),
            Some("b") => u8::from(values.u8()? != 0).to_string(),
            Some(_) => error_text(values.u8()?).unwrap_or("#N/A").to_string(),
            None => number(values.f64()?),
        };
        xml.element("v", &value).end();
    }
    if row.is_some() {
        xml.end();
    }
    Ok(())
}

/// What another program sends, and what it sent last.
fn items(
    xml: &mut Xml,
    records: &[Record<'_>],
    (list, item): (&'static str, &'static str),
) -> OmResult<()> {
    let mut written = Xml::piece();
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        if record.kind != kind::SUP_NAME_START {
            continue;
        }
        let name = record.values().text()?;
        let inner = children(records, &mut position, kind::SUP_NAME_END);
        written.start(item).attribute("name", xstring(&name));
        let mut inner_position = 0;
        while let Some(record) = inner.get(inner_position) {
            inner_position += 1;
            let mut values = record.values();
            match record.kind {
                kind::SUP_NAME_BITS => {
                    let flags = values.u16()?;
                    let has = |bit: u32| flags >> bit & 1 != 0;
                    if item == "ddeItem" {
                        written.flag("ole", has(3), false);
                    } else {
                        written.flag("icon", has(5), false);
                    }
                    written.flag("advise", has(1), false);
                    written.flag("preferPic", has(2), false);
                }
                kind::SUP_NAME_VALUE_START => {
                    let (rows, columns) = (values.u32()?, values.u32()?);
                    let end = kind::SUP_NAME_VALUE_END;
                    let sent = children(inner, &mut inner_position, end);
                    // Programs that link objects send no values that Excel could use.
                    if item == "ddeItem" {
                        written.start("values");
                        written.attribute("rows", rows).attribute("cols", columns);
                        for record in sent {
                            sent_value(&mut written, record)?;
                        }
                        written.end();
                    }
                }
                _ => {}
            }
        }
        written.end();
    }
    if !written.is_empty() {
        xml.start(list).insert(written).end();
    }
    Ok(())
}

fn sent_value(xml: &mut Xml, record: &Record<'_>) -> OmResult<()> {
    let mut values = record.values();
    let (kind, value) = match record.kind {
        kind::SUP_NAME_NUM => ("n", number(values.f64()?)),
        kind::SUP_NAME_BOOL => ("b", u8::from(values.u8()? != 0).to_string()),
        kind::SUP_NAME_ERR => {
            let error = error_text(values.u8()?).unwrap_or("#N/A");
            ("e", error.to_string())
        }
        kind::SUP_NAME_ST => ("str", xstring(&values.text()?)),
        _ => ("nil", String::new()),
    };
    xml.start("value").attribute("t", kind);
    xml.element("val", &value).end();
    Ok(())
}
