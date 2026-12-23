//! Parts of worksheets that few workbooks have.

use super::kind;
use super::passwords::PasswordHash;
use super::worksheet::Shared;
use crate::formula::{Place, Tokens, formula_text};
use crate::records::{Record, Values, address, addresses, damaged};
use crate::xml::{Xml, xstring};
use office_common::OmResult;
use std::collections::BTreeSet;

/// Writes a range that a password opens in a protected sheet.
pub(super) fn protected_range(
    xml: &mut Xml,
    mut values: Values<'_>,
    password: Option<&Record<'_>>,
) -> OmResult<()> {
    let verifier = values.u16()?;
    let ranges = values.ranges()?;
    let name = values.text()?;
    let has_users = values.u32()? != 0;
    xml.start("protectedRange");
    if let Some(password) = password {
        let mut values = password.values();
        let spins = values.u32()?;
        values.ranges()?;
        values.text()?;
        let size = values.count(1)?;
        values.skip(size)?;
        PasswordHash::read(&mut values)?.write(xml, "", spins);
    } else if verifier != 0 {
        xml.attribute("password", format!("{verifier:04X}"));
    }
    xml.attribute("sqref", addresses(&ranges));
    xml.attribute("name", xstring(&name)).end();
    if has_users {
        return Err(damaged("only some users can edit a range"));
    }
    Ok(())
}

/// Writes the scenarios of a sheet: values for some of its cells.
pub(super) fn scenarios(
    xml: &mut Xml,
    mut values: Values<'_>,
    inner: &[Record<'_>],
) -> OmResult<()> {
    let (current, shown) = (values.u16()?, values.u16()?);
    let results = if values.rest().starts_with(&[0xFF; 4]) {
        Vec::new()
    } else {
        values.ranges()?
    };
    xml.start("scenarios").attribute("current", current);
    xml.attribute("show", shown);
    if !results.is_empty() {
        xml.attribute("sqref", addresses(&results));
    }
    let mut is_open = false;
    for record in inner {
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_SCT => {
                if std::mem::replace(&mut is_open, true) {
                    xml.end();
                }
                let count = values.u16()?;
                let (is_locked, is_hidden) = (values.u32()? != 0, values.u32()? != 0);
                let (name, comment) = (values.text()?, values.text()?);
                let user = values.text()?;
                xml.start("scenario").attribute("name", xstring(&name));
                xml.flag("locked", is_locked, false);
                xml.flag("hidden", is_hidden, false);
                xml.attribute("count", count);
                if !user.is_empty() {
                    xml.attribute("user", xstring(&user));
                }
                if !comment.is_empty() {
                    xml.attribute("comment", xstring(&comment));
                }
            }
            kind::SLC if is_open => {
                let (row, column) = (values.u32()?, values.u32()?);
                values.skip(8)?;
                let format = values.u16()?;
                let value = values.text()?;
                xml.start("inputCells").attribute("r", address(row, column));
                xml.attribute("val", xstring(&value));
                if format != 0 {
                    xml.attribute("numFmtId", format);
                }
                xml.end();
            }
            kind::END_SCT if std::mem::take(&mut is_open) => {
                xml.end();
            }
            _ => {}
        }
    }
    if is_open {
        xml.end();
    }
    xml.end();
    Ok(())
}

/// Writes the embedded and linked objects of a sheet.
pub(super) fn objects(
    xml: &mut Xml,
    records: &[Record<'_>],
    shared: &mut Shared<'_>,
) -> OmResult<()> {
    let nowhere = Place {
        sheet: None,
        row: 0,
        column: 0,
    };
    let mut list = Xml::piece();
    for record in records {
        if record.kind != kind::OLE_OBJECT {
            continue;
        }
        let mut values = record.values();
        let (aspect, update) = (values.u32()?, values.u32()?);
        let shape = values.u32()?;
        let flags = values.u16()?;
        let program = values.text()?;
        let mut object = Xml::piece();
        object.start("oleObject");
        object.attribute("progId", xstring(&program));
        if aspect == 4 {
            object.attribute("dvAspect", "DVASPECT_ICON");
        }
        if flags & 1 != 0 {
            let link = Tokens::read(&mut values)?;
            match formula_text(link, shared.references, nowhere) {
                Ok(link) => object.attribute("link", xstring(&link)),
                Err(why) => {
                    let what = format!("the linked object {shape}: {}", why.0);
                    shared.report.leave_out(what);
                    continue;
                }
            };
            object.attribute(
                "oleUpdate",
                if update == 1 {
                    "OLEUPDATE_ALWAYS"
                } else {
                    "OLEUPDATE_ONCALL"
                },
            );
        }
        object.flag("autoLoad", flags & 2 != 0, false);
        object.attribute("shapeId", shape);
        if flags & 1 == 0 {
            object.attribute("r:id", xstring(&values.text()?));
        }
        object.end();
        list.insert(object);
    }
    if !list.is_empty() {
        xml.start("oleObjects").insert(list).end();
    }
    Ok(())
}

/// Writes the ActiveX controls of a sheet.
pub(super) fn controls(xml: &mut Xml, records: &[Record<'_>]) -> OmResult<()> {
    xml.start("controls");
    for record in records {
        if record.kind == kind::ACTIVE_X {
            let mut values = record.values();
            let shape = values.u32()?;
            let (relationship, name) = (values.text()?, values.text()?);
            xml.start("control").attribute("shapeId", shape);
            xml.attribute("r:id", xstring(&relationship));
            if !name.is_empty() {
                xml.attribute("name", xstring(&name));
            }
            xml.end();
        }
    }
    xml.end();
    Ok(())
}

/// Writes the cells that the watch window shows.
pub(super) fn watched_cells(xml: &mut Xml, records: &[Record<'_>]) -> OmResult<()> {
    xml.start("cellWatches");
    for record in records {
        let mut values = record.values();
        let (row, column) = (values.u32()?, values.u32()?);
        xml.start("cellWatch").attribute("r", address(row, column));
        xml.end();
    }
    xml.end();
    Ok(())
}

/// Writes which parts are the tables of a sheet.
pub(super) fn table_parts(
    xml: &mut Xml,
    records: &[Record<'_>],
    missing: &BTreeSet<String>,
) -> OmResult<()> {
    let mut parts = Vec::new();
    for record in records {
        if record.kind == kind::LIST_PART {
            parts.push(record.values().text()?);
        }
    }
    parts.retain(|part| !missing.contains(part));
    if !parts.is_empty() {
        xml.start("tableParts").attribute("count", parts.len());
        for part in parts {
            xml.start("tablePart")
                .attribute("r:id", xstring(&part))
                .end();
        }
        xml.end();
    }
    Ok(())
}
