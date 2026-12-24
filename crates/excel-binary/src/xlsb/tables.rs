//! `table1.bin`: tables of worksheets.

use super::filters::{filter, sort_state};
use super::worksheet::Shared;
use super::{children, kind, records_of};
use crate::formula::{Place, TableNames, Tokens, formula_text};
use crate::records::{Range, Record, Values, damaged};
use crate::xml::{MAIN, Xml, xstring};
use office_common::OmResult;

const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

/// A text in an attribute that can have several lines.
pub(super) fn name_text(text: &str) -> String {
    xstring(text).replace('\n', "_x000a_")
}

/// The number of a table, and what formulas call it and its columns.
pub(super) fn table_names(part: &[u8]) -> OmResult<Option<(u32, TableNames)>> {
    let mut found = None;
    for record in records_of(part)? {
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_LIST => {
                values.skip(20)?;
                let id = values.u32()?;
                values.skip(10 * 4)?;
                let (name, shown_name) = (values.optional_text()?, values.optional_text()?);
                let name = shown_name.or(name).unwrap_or_default();
                let columns = Vec::new();
                found = Some((id, TableNames { name, columns }));
            }
            kind::BEGIN_LIST_COL => {
                values.skip(24)?;
                let (name, caption) = (values.optional_text()?, values.optional_text()?);
                if let Some((_, table)) = &mut found {
                    table.columns.push(caption.or(name).unwrap_or_default());
                }
            }
            _ => {}
        }
    }
    Ok(found)
}

/// Writes the number of a format, unless there is none.
fn format_ids(xml: &mut Xml, values: &mut Values<'_>, names: &[&str]) -> OmResult<()> {
    for name in names {
        let id = values.u32()?;
        if id != u32::MAX {
            xml.attribute(name, id);
        }
    }
    Ok(())
}

fn style_names(xml: &mut Xml, values: &mut Values<'_>, names: &[&str]) -> OmResult<()> {
    for name in names {
        let style = values.optional_text()?.filter(|style| !style.is_empty());
        xml.optional(name, style.map(|style| xstring(&style)));
    }
    Ok(())
}

/// Writes a table of a sheet, whose number is `sheet`.
pub(super) fn table(part: &[u8], sheet: usize, shared: &mut Shared<'_>) -> OmResult<Vec<u8>> {
    let records = records_of(part)?;
    let mut xml = Xml::new();
    let mut position = 0;
    let mut range = None;
    let mut extensions = Xml::piece();
    while let Some(record) = records.get(position) {
        position += 1;
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_LIST if range.is_none() => range = Some(table_start(&mut xml, values)?),
            _ if range.is_none() => return Err(damaged("a table has no start")),
            kind::END_LIST => break,
            kind::BEGIN_A_FILTER => {
                let inner = children(&records, &mut position, kind::END_A_FILTER);
                filter(&mut xml, values, inner, &mut shared.report)?;
            }
            kind::BEGIN_SORT_STATE => {
                let inner = children(&records, &mut position, kind::END_SORT_STATE);
                sort_state(&mut xml, values, inner, &mut shared.report)?;
            }
            kind::BEGIN_LIST_COLS => {
                let inner = children(&records, &mut position, kind::END_LIST_COLS);
                let place = Place {
                    sheet: Some(sheet),
                    row: range.map_or(0, |(row, _)| row),
                    column: range.map_or(0, |(_, column)| column),
                    ..Place::default()
                };
                columns(&mut xml, inner, place, shared)?;
            }
            kind::TABLE_STYLE_CLIENT => {
                let flags = values.u16()?;
                let name = values.optional_text()?.filter(|name| !name.is_empty());
                xml.start("tableStyleInfo");
                xml.optional("name", name.map(|name| xstring(&name)));
                for (bit, name) in [
                    "showFirstColumn",
                    "showLastColumn",
                    "showRowStripes",
                    "showColumnStripes",
                ]
                .into_iter()
                .enumerate()
                {
                    xml.attribute(name, flags >> bit & 1);
                }
                xml.end();
            }
            kind::FRT_BEGIN => {
                for record in children(&records, &mut position, kind::FRT_END) {
                    if record.kind == kind::LIST14 {
                        let mut values = record.values();
                        values.skip(4)?;
                        let (text, summary) = (values.optional_text()?, values.optional_text()?);
                        extensions.start("ext").attribute("xmlns:x14", X14);
                        extensions.attribute("uri", "{504A1905-F514-4f6f-8877-14C23A59335A}");
                        extensions.start("x14:table");
                        extensions.optional("altText", text.map(|text| name_text(&text)));
                        let summary = summary.map(|text| name_text(&text));
                        extensions.optional("altTextSummary", summary).end().end();
                    } else {
                        shared.report.leave_out_kind("a table", record.kind);
                    }
                }
            }
            other => shared.report.leave_out_kind("a table", other),
        }
    }
    if range.is_none() {
        return Err(damaged("a table has no start"));
    }
    if !extensions.is_empty() {
        xml.start("extLst").insert(extensions).end();
    }
    xml.end();
    Ok(xml.into_bytes())
}

/// Starts a table, and gives the first cell of its data.
fn table_start(xml: &mut Xml, mut values: Values<'_>) -> OmResult<(u32, u32)> {
    let range = values.range()?;
    let (source, id) = (values.u32()?, values.u32()?);
    let (headers, totals) = (values.u32()?, values.u32()?);
    let flags = values.u32()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    let mut formats = Values::new(values.take(24)?);
    let connection = values.u32()?;
    let (name, shown_name) = (values.optional_text()?, values.optional_text()?);
    let comment = values.optional_text()?.filter(|text| !text.is_empty());
    xml.start("table").attribute("xmlns", MAIN);
    xml.attribute("id", id);
    xml.optional("name", name.map(|name| name_text(&name)));
    let shown_name = shown_name.map(|name| name_text(&name));
    xml.attribute("displayName", shown_name.unwrap_or_default());
    xml.optional("comment", comment.map(|text| name_text(&text)));
    xml.attribute("ref", range);
    match source {
        2 => xml.attribute("tableType", "xml"),
        3 => xml.attribute("tableType", "queryTable"),
        _ => xml,
    };
    xml.flag("insertRow", has(2), false);
    xml.flag("insertRowShift", has(3), false);
    xml.flag("headerRowCount", headers != 0, true);
    if totals != 0 {
        xml.attribute("totalsRowCount", 1);
    }
    xml.flag("totalsRowShown", has(0) || totals != 0, true);
    xml.flag("published", has(4), false);
    format_ids(
        xml,
        &mut formats,
        &[
            "headerRowDxfId",
            "dataDxfId",
            "totalsRowDxfId",
            "tableBorderDxfId",
            "headerRowBorderDxfId",
            "totalsRowBorderDxfId",
        ],
    )?;
    let names = ["headerRowCellStyle", "dataCellStyle", "totalsRowCellStyle"];
    style_names(xml, &mut values, &names)?;
    if connection != 0 {
        xml.attribute("connectionId", connection);
    }
    let Range {
        first_row,
        first_column,
        ..
    } = range;
    Ok((first_row + u32::from(headers != 0), first_column))
}

const TOTALS: [&str; 10] = [
    "none",
    "average",
    "count",
    "countNums",
    "max",
    "min",
    "sum",
    "stdDev",
    "var",
    "custom",
];

fn columns(
    xml: &mut Xml,
    records: &[Record<'_>],
    first: Place,
    shared: &mut Shared<'_>,
) -> OmResult<()> {
    let count = records.iter();
    let count = count.filter(|record| record.kind == kind::BEGIN_LIST_COL);
    xml.start("tableColumns").attribute("count", count.count());
    let mut position = 0;
    let mut place = first;
    while let Some(record) = records.get(position) {
        position += 1;
        if record.kind != kind::BEGIN_LIST_COL {
            shared.report.leave_out_kind("a table", record.kind);
            continue;
        }
        let inner = children(records, &mut position, kind::END_LIST_COL);
        let mut values = record.values();
        let (id, total) = (values.u32()?, values.u32()?);
        let mut formats = Values::new(values.take(12)?);
        let field = values.u32()?;
        let (name, caption) = (values.optional_text()?, values.optional_text()?);
        let label = values.optional_text()?;
        // Tables have one name for a column. Query tables tell it from the text in the sheet.
        let (unique_name, name) = match caption {
            Some(caption) => (name, caption),
            None => (None, name.unwrap_or_default()),
        };
        xml.start("tableColumn").attribute("id", id);
        xml.optional("uniqueName", unique_name.map(|name| name_text(&name)));
        xml.attribute("name", name_text(&name));
        if total != 0 {
            xml.optional("totalsRowFunction", TOTALS.get(total as usize));
        }
        xml.optional("totalsRowLabel", label.map(|label| name_text(&label)));
        if field != 0 {
            xml.attribute("queryTableFieldId", field);
        }
        let names = ["headerRowDxfId", "dataDxfId", "totalsRowDxfId"];
        format_ids(xml, &mut formats, &names)?;
        let names = ["headerRowCellStyle", "dataCellStyle", "totalsRowCellStyle"];
        style_names(xml, &mut values, &names)?;
        for record in inner {
            let element = match record.kind {
                kind::LIST_CC_FMLA => "calculatedColumnFormula",
                kind::LIST_TR_FMLA => "totalsRowFormula",
                kind::BEGIN_LIST_XML_C_PR => {
                    mapped_column(xml, record.values())?;
                    continue;
                }
                kind::END_LIST_XML_C_PR => continue,
                other => {
                    shared.report.leave_out_kind("a table", other);
                    continue;
                }
            };
            let mut values = record.values();
            let is_array = values.u8()? & 2 != 0;
            let tokens = Tokens::read(&mut values)?;
            match formula_text(tokens, shared.references, place) {
                Ok(text) => {
                    xml.start(element).flag("array", is_array, false);
                    xml.text(&text).end();
                }
                Err(why) => {
                    let what = format!("the formula of the column {name}: {}", why.0);
                    shared.report.leave_out(what);
                }
            }
        }
        xml.end();
        place.column += 1;
    }
    xml.end();
    Ok(())
}

/// Writes which element of XML data a column shows.
fn mapped_column(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let map = values.u32()?;
    let flags = values.u32()?;
    let data_type = values.u32()?;
    let path = values.text()?;
    xml.start("xmlColumnPr").attribute("mapId", map);
    xml.attribute("xpath", xstring(&path));
    xml.flag("denormalized", flags & 2 != 0, false);
    xml.attribute("xmlDataType", xml_data_type(data_type)).end();
    Ok(())
}

fn xml_data_type(code: u32) -> &'static str {
    const NAMES: [&str; 46] = [
        "",
        "string",
        "normalizedString",
        "token",
        "byte",
        "unsignedByte",
        "base64Binary",
        "hexBinary",
        "integer",
        "positiveInteger",
        "negativeInteger",
        "nonPositiveInteger",
        "nonNegativeInteger",
        "int",
        "unsignedInt",
        "long",
        "unsignedLong",
        "short",
        "unsignedShort",
        "decimal",
        "float",
        "double",
        "boolean",
        "time",
        "dateTime",
        "duration",
        "date",
        "gMonth",
        "gYear",
        "gYearMonth",
        "gDay",
        "gMonthDay",
        "Name",
        "QName",
        "NCName",
        "anyURI",
        "language",
        "ID",
        "IDREF",
        "IDREFS",
        "ENTITY",
        "ENTITIES",
        "NOTATION",
        "NMTOKEN",
        "NMTOKENS",
        "anyType",
    ];
    let name = NAMES.get(code as usize).filter(|name| !name.is_empty());
    name.copied().unwrap_or("string")
}
