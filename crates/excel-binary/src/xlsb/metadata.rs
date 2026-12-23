//! `metadata.bin`: what cells are besides their values, such as the results of dynamic arrays.

use super::{kind, records_of};
use crate::xml::{MAIN, Xml, xstring};
use office_common::OmResult;

const DYNAMIC_ARRAYS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";
const RICH_DATA: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";

/// Translates the part, unless it has something that is not known. The numbers in the cells count
/// from its start, so that it is needed as a whole.
pub(super) fn metadata(part: &[u8]) -> OmResult<Option<Vec<u8>>> {
    const TRAITS: [(u32, &str); 26] = [
        (0, "ghostRow"),
        (1, "ghostCol"),
        (2, "edit"),
        (3, "delete"),
        (4, "copy"),
        (5, "pasteAll"),
        (6, "pasteFormulas"),
        (7, "pasteValues"),
        (8, "pasteFormats"),
        (9, "pasteComments"),
        (10, "pasteDataValidation"),
        (11, "pasteBorders"),
        (12, "pasteColWidths"),
        (13, "pasteNumberFormats"),
        (14, "merge"),
        (15, "splitFirst"),
        (16, "splitAll"),
        (17, "rowColShift"),
        (18, "clearAll"),
        (19, "clearFormats"),
        (20, "clearContents"),
        (21, "clearComments"),
        (22, "assign"),
        (28, "coerce"),
        (29, "adjust"),
        (30, "cellMeta"),
    ];
    let mut xml = Xml::new();
    xml.start("metadata").attribute("xmlns", MAIN);
    // The end of each list that is open, so that one can stand only where it belongs.
    let mut open = Vec::new();
    for record in records_of(part)? {
        let mut values = record.values();
        let end = match (record.kind, open.last()) {
            (kind::BEGIN_METADATA | kind::END_METADATA, None) => continue,
            (kind::BEGIN_ESMDTINFO, None) => {
                xml.start("metadataTypes").attribute("count", values.u32()?);
                kind::END_ESMDTINFO
            }
            (kind::MDTINFO, Some(&kind::END_ESMDTINFO)) => {
                let (flags, version) = (values.u32()?, values.u32()?);
                xml.start("metadataType");
                xml.attribute("name", xstring(&values.text()?));
                xml.attribute("minSupportedVersion", version);
                for (bit, name) in TRAITS {
                    xml.flag(name, flags >> bit & 1 != 0, false);
                }
                xml.end();
                continue;
            }
            (kind::BEGIN_ESFMD, None) => {
                let count = values.u32()?;
                xml.start("futureMetadata");
                xml.attribute("name", xstring(&values.text()?));
                xml.attribute("count", count);
                kind::END_ESFMD
            }
            (kind::BEGIN_FMD, Some(&kind::END_ESFMD)) => {
                xml.start("bk").start("extLst");
                kind::END_FMD
            }
            (
                kind::FRT_BEGIN | kind::FRT_END | kind::BEGIN_DYNAMIC_ARRAY_PR,
                Some(&kind::END_FMD),
            ) => continue,
            (kind::END_DYNAMIC_ARRAY_PR, Some(&kind::END_FMD)) => {
                let flags = values.u16()?;
                xml.start("ext");
                xml.attribute("uri", "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}");
                xml.start("xda:dynamicArrayProperties");
                xml.attribute("xmlns:xda", DYNAMIC_ARRAYS);
                xml.attribute("fDynamic", flags & 1);
                xml.attribute("fCollapsed", flags >> 1 & 1).end().end();
                continue;
            }
            (kind::BEGIN_RICH_VALUE_BLOCK, Some(&kind::END_FMD)) => {
                values.skip(4)?;
                xml.start("ext");
                xml.attribute("uri", "{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}");
                xml.start("xlrd:rvb").attribute("xmlns:xlrd", RICH_DATA);
                xml.attribute("i", values.u32()?).end().end();
                continue;
            }
            (kind::END_RICH_VALUE_BLOCK, Some(&kind::END_FMD)) => continue,
            (kind::BEGIN_ESMDB, None) => {
                let (count, is_for_cells) = (values.u32()?, values.u32()? != 0);
                xml.start(if is_for_cells {
                    "cellMetadata"
                } else {
                    "valueMetadata"
                });
                xml.attribute("count", count);
                kind::END_ESMDB
            }
            (kind::MDB, Some(&kind::END_ESMDB)) => {
                xml.start("bk");
                for _ in 0..values.count(8)? {
                    xml.start("rc").attribute("t", values.u32()?);
                    xml.attribute("v", values.u32()?).end();
                }
                xml.end();
                continue;
            }
            (ended, Some(end)) if ended == *end => {
                open.pop();
                if ended == kind::END_FMD {
                    xml.end();
                }
                xml.end();
                continue;
            }
            _ => return Ok(None),
        };
        open.push(end);
    }
    if !open.is_empty() {
        return Ok(None);
    }
    xml.end();
    Ok(Some(xml.into_bytes()))
}
