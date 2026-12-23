//! Small charts in cells.

use super::future::Header;
use super::rules::{X14, XM};
use super::styles::color;
use super::worksheet::Shared;
use super::{children, kind};
use crate::formula::{Place, Tokens, formula_text};
use crate::records::{Record, Values, addresses, damaged};
use crate::xml::{Xml, number};
use office_common::OmResult;

/// Writes the groups of sparklines of a sheet.
pub(super) fn sparklines(
    xml: &mut Xml,
    records: &[Record<'_>],
    sheet: usize,
    shared: &mut Shared<'_>,
) -> OmResult<()> {
    let mut position = 0;
    let mut groups = Xml::piece();
    while let Some(record) = records.get(position) {
        position += 1;
        if record.kind != kind::BEGIN_SPARKLINE_GROUP {
            shared.report.leave_out_kind("sparklines", record.kind);
            continue;
        }
        let inner = children(records, &mut position, kind::END_SPARKLINE_GROUP);
        let mut piece = Xml::piece();
        if group(&mut piece, record.values(), inner, sheet, shared)? {
            groups.insert(piece);
        }
    }
    if !groups.is_empty() {
        xml.start("ext").attribute("xmlns:x14", X14);
        xml.attribute("uri", "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}");
        xml.start("x14:sparklineGroups").attribute("xmlns:xm", XM);
        xml.insert(groups).end().end();
    }
    Ok(())
}

/// Writes a group, unless it has no sparklines.
fn group(
    xml: &mut Xml,
    mut values: Values<'_>,
    inner: &[Record<'_>],
    sheet: usize,
    shared: &mut Shared<'_>,
) -> OmResult<bool> {
    let place = Place {
        sheet: Some(sheet),
        row: 0,
        column: 0,
    };
    let dates = Header::read(&mut values)?.formulas.pop();
    let flags = values.u16()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    let mut colors = Xml::piece();
    for name in [
        "x14:colorSeries",
        "x14:colorNegative",
        "x14:colorAxis",
        "x14:colorMarkers",
        "x14:colorFirst",
        "x14:colorLast",
        "x14:colorHigh",
        "x14:colorLow",
    ] {
        color(&mut colors, name, &mut values)?;
    }
    let (maximum, minimum, weight) = (values.f64()?, values.f64()?, values.f64()?);
    let kind = values.u32()?;
    let limit = |is_own: bool, is_common: bool| match (is_own, is_common) {
        (true, _) => None,
        (_, true) => Some("group"),
        _ => Some("custom"),
    };
    let (highest, lowest) = (limit(has(11), has(13)), limit(has(12), has(14)));
    xml.start("x14:sparklineGroup");
    if highest == Some("custom") {
        xml.attribute("manualMax", number(maximum));
    }
    if lowest == Some("custom") {
        xml.attribute("manualMin", number(minimum));
    }
    if weight != 0.75 {
        xml.attribute("lineWeight", number(weight));
    }
    match kind {
        1 => xml.attribute("type", "column"),
        2 => xml.attribute("type", "stacked"),
        0 => xml,
        _ => return Err(damaged("sparklines have an unknown kind")),
    };
    xml.flag("dateAxis", has(0), false);
    match flags >> 1 & 3 {
        1 => xml.attribute("displayEmptyCellsAs", "gap"),
        2 => xml.attribute("displayEmptyCellsAs", "span"),
        _ => xml,
    };
    for (bit, name) in [
        (3, "markers"),
        (4, "high"),
        (5, "low"),
        (6, "first"),
        (7, "last"),
        (8, "negative"),
        (9, "displayXAxis"),
        (10, "displayHidden"),
    ] {
        xml.flag(name, has(bit), false);
    }
    xml.optional("minAxisType", lowest);
    xml.optional("maxAxisType", highest);
    xml.flag("rightToLeft", has(15), false);
    xml.insert(colors);
    let mut write =
        |xml: &mut Xml, tokens: Tokens<'_>| match formula_text(tokens, shared.references, place) {
            Ok(text) => {
                xml.element("xm:f", &text);
            }
            Err(why) => shared
                .report
                .leave_out(format!("what a sparkline shows: {}", why.0)),
        };
    if let Some(dates) = dates.filter(|_| has(0)) {
        write(xml, dates);
    }
    let mut list = Xml::piece();
    for record in inner {
        if record.kind == kind::SPARKLINE {
            let mut header = Header::read(&mut record.values())?;
            list.start("x14:sparkline");
            if let Some(tokens) = header.formulas.pop() {
                write(&mut list, tokens);
            }
            list.element("xm:sqref", &addresses(header.first_ranges()))
                .end();
        }
    }
    let has_any = !list.is_empty();
    xml.start("x14:sparklines").insert(list).end().end();
    Ok(has_any)
}
