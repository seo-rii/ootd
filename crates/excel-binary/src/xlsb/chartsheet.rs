//! Sheets that consist of a chart.

use super::passwords::PasswordHash;
use super::worksheet::{header_footer, margins, related, resolutions, tab_color};
use super::{Report, children, kind, records_of};
use crate::records::{Record, Values};
use crate::xml::{MAIN, RELATIONSHIPS, Xml, xstring};
use office_common::OmResult;

pub(super) fn chartsheet(part: &[u8], name: &str, report: &mut Report) -> OmResult<Vec<u8>> {
    let records = records_of(part)?;
    let mut xml = Xml::new();
    xml.start("chartsheet").attribute("xmlns", MAIN);
    xml.attribute("xmlns:r", RELATIONSHIPS);
    let mut position = 0;
    let mut password = None;
    while let Some(record) = records.get(position) {
        position += 1;
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_SHEET | kind::END_SHEET => {}
            kind::CS_PROP => {
                let flags = values.u16()?;
                let mut tab = Xml::piece();
                tab_color(&mut tab, &mut values)?;
                let name = values.text()?;
                xml.start("sheetPr").flag("published", flags & 1 != 0, true);
                if !name.is_empty() {
                    xml.attribute("codeName", xstring(&name));
                }
                xml.insert(tab).end();
            }
            kind::BEGIN_CS_VIEWS => {
                let inner = children(&records, &mut position, kind::END_CS_VIEWS);
                xml.start("sheetViews");
                for record in inner {
                    if record.kind == kind::BEGIN_CS_VIEW {
                        view(&mut xml, record.values())?;
                    }
                }
                xml.end();
            }
            kind::CS_PROTECTION_ISO => password = Some(record),
            kind::CS_PROTECTION => protection(&mut xml, values, password.take())?,
            kind::MARGINS => margins(&mut xml, values)?,
            kind::CS_PAGE_SETUP => page_setup(&mut xml, values)?,
            kind::BEGIN_HEADER_FOOTER => {
                children(&records, &mut position, kind::END_HEADER_FOOTER);
                header_footer(&mut xml, values)?;
            }
            kind::DRAWING => related(&mut xml, "drawing", values)?,
            kind::LEGACY_DRAWING => related(&mut xml, "legacyDrawing", values)?,
            kind::LEGACY_DRAWING_HF => related(&mut xml, "legacyDrawingHF", values)?,
            kind::BK_HIM => related(&mut xml, "picture", values)?,
            other => report.leave_out_kind(name, other),
        }
    }
    xml.end();
    Ok(xml.into_bytes())
}

fn view(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let flags = values.u16()?;
    let (scale, window) = (values.u32()?, values.u32()?);
    xml.start("sheetView");
    xml.flag("tabSelected", flags & 1 != 0, false);
    if scale == 0 {
        xml.attribute("zoomToFit", 1);
    } else if scale != 100 {
        xml.attribute("zoomScale", scale);
    }
    xml.attribute("workbookViewId", window).end();
    Ok(())
}

fn protection(
    xml: &mut Xml,
    mut values: Values<'_>,
    password: Option<&Record<'_>>,
) -> OmResult<()> {
    let verifier = values.u16()?;
    let (content, objects) = (values.u32()? != 0, values.u32()? != 0);
    if !content && !objects {
        return Ok(());
    }
    xml.start("sheetProtection");
    if let Some(record) = password {
        let mut values = record.values();
        let spins = values.u32()?;
        values.skip(8)?;
        PasswordHash::read(&mut values)?.write(xml, "", spins);
    } else if verifier != 0 {
        xml.attribute("password", format!("{verifier:04X}"));
    }
    xml.flag("content", content, false);
    xml.flag("objects", objects, false).end();
    Ok(())
}

fn page_setup(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let paper = values.u32()?;
    let resolution = (values.u32()?, values.u32()?);
    let copies = values.u32()?;
    let first_page = values.i16()?;
    let flags = values.u16()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    let settings = values.optional_text()?;
    xml.start("pageSetup");
    if paper > 1 {
        xml.attribute("paperSize", paper);
    }
    if has(4) {
        xml.attribute("firstPageNumber", i32::from(first_page).cast_unsigned());
    }
    if !has(3) {
        let orientation = if has(0) { "landscape" } else { "portrait" };
        xml.attribute("orientation", orientation);
    }
    xml.flag("blackAndWhite", has(2), false);
    xml.flag("draft", has(5), false);
    xml.flag("useFirstPageNumber", has(4), false);
    resolutions(xml, resolution);
    if copies > 1 {
        xml.attribute("copies", copies);
    }
    xml.optional("r:id", settings).end();
    Ok(())
}
