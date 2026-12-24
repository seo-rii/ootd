//! Sheets that consist of a chart.

use crate::records::Values;
use crate::xls::build::{Bytes, Records};
use crate::xls::drawn::{Drawn, write_chart_alone};
use crate::xls::kind;
use crate::xls::page::Page;
use crate::xls::sheet::{Context, Properties, Protection, without_custom_views};
use crate::xls::sizes::{Box, Sizes};
use crate::xls::stream::Substream;
use crate::xlsb::kind as new;
use office_common::OmResult;

/// The record `Chart`.
const CHART: u16 = 0x1002;
/// The record `ShtProps`.
const SHEET_PROPERTIES: u16 = 0x1044;

/// One point in the unit of `DrawingML`, and in the fixed-point numbers of the old format.
const POINT: i64 = 12_700;
const ONE: i64 = 1 << 16;

/// Translates a chart sheet.
pub(in crate::xls) fn sheet(
    stream: &Substream<'_>,
    context: &mut Context<'_>,
) -> OmResult<Records> {
    let mut page = Page::default();
    let mut properties = Properties::default();
    let mut protection = Protection::default();
    let mut drawn = Drawn::default();
    let mut views = Vec::new();
    let mut fits_window = true;
    // A page in the usual size, if the chart does not say its own.
    let mut size = [720 * POINT, 480 * POINT];
    for record in without_custom_views(&stream.records, context.report) {
        let mut values = record.pieces();
        let taken = match record.kind {
            kind::CODE_NAME => values.text().map(|name| properties.code_name = name),
            kind::SHEET_EXT => properties.extend(values),
            kind::PROTECT => values.u16().map(|flag| protection.is_locked = flag != 0),
            kind::OBJ_PROTECT => values
                .u16()
                .map(|flag| protection.are_objects_locked = flag != 0),
            kind::PASSWORD => values.u16().map(|verifier| protection.verifier = verifier),
            kind::WINDOW2 => values.u16().map(|flags| views.push((flags, 100))),
            kind::SCL => scale(values.rest()).map(|scale| {
                if let Some(view) = views.last_mut() {
                    view.1 = scale;
                }
            }),
            CHART => frame(values.rest()).map(|frame| {
                if let Some(frame) = frame {
                    size = frame;
                }
            }),
            SHEET_PROPERTIES => values.u16().map(|flags| fits_window = flags & 4 == 0),
            // The pictures of the header and those behind the chart.
            kind::HF_PICTURE | kind::BK_HIM => drawn.take(record, context.report).map(|_| ()),
            _ => page.take(record).map(|_| ()),
        };
        if taken.is_err() {
            let what = format!("a damaged record of the kind {:04X}", record.kind);
            let name = context.name;
            context.report.leave_out(format!("{what} in {name}"));
        }
    }

    let mut out = Records::default();
    out.mark(new::BEGIN_SHEET);
    let data = Bytes::default().u16(1_u16).bytes(&properties.color);
    out.add(new::CS_PROP, &data.text(&properties.code_name));
    let count = context.globals.window_count().max(1);
    if !views.is_empty() {
        out.mark(new::BEGIN_CS_VIEWS);
        for (window, (flags, scale)) in views.into_iter().take(count).enumerate() {
            let scale = if fits_window { 0 } else { scale };
            let data = Bytes::default().u16(flags >> 9 & 1).u32(scale);
            out.add(new::BEGIN_CS_VIEW, &data.count(window));
            out.mark(new::END_CS_VIEW);
        }
        out.mark(new::END_CS_VIEWS);
    }
    let protected = [protection.is_locked, protection.are_objects_locked];
    if protected.contains(&true) {
        let data = Bytes::default().u16(protection.verifier);
        let [content, objects] = protected.map(u32::from);
        out.add(new::CS_PROTECTION, &data.u32(content).u32(objects));
    }
    page.write_for_chart(&mut out, context);
    let place = Box {
        x: 0,
        y: 0,
        width: size[0],
        height: size[1],
    };
    if let Some(id) = write_chart_alone(stream, place, context) {
        out.add(new::DRAWING, &Bytes::default().text(&id));
    } else {
        context.report.leave_out("charts without their data");
    }
    drawn.write(&mut out, &[], Sizes::default, context);
    out.mark(new::END_SHEET);
    Ok(out)
}

fn scale(data: &[u8]) -> OmResult<u32> {
    let mut values = Values::new(data);
    let (part, whole) = (values.u16()?, values.u16()?.max(1));
    Ok((u32::from(part) * 100 / u32::from(whole)).clamp(10, 400))
}

/// The width and the height of the chart, if it has any.
fn frame(data: &[u8]) -> OmResult<Option<[i64; 2]>> {
    let mut values = Values::new(data);
    values.skip(8)?;
    let mut size = [0; 2];
    for value in &mut size {
        *value = i64::from(values.u32()?.cast_signed()) * POINT / ONE;
    }
    Ok(size.iter().all(|value| *value > 0).then_some(size))
}
