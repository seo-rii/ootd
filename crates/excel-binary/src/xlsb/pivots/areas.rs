//! Which cells of a pivot table a format, a rule, or a calculated item is about.

use crate::records::{Record, damaged};
use crate::xlsb::{children, kind};
use crate::xml::Xml;
use office_common::OmResult;

/// The functions of subtotals, as attributes name them. The first is the one that Excel chooses.
pub(super) const SUBTOTALS: [&str; 12] = [
    "defaultSubtotal",
    "sumSubtotal",
    "countASubtotal",
    "avgSubtotal",
    "maxSubtotal",
    "minSubtotal",
    "productSubtotal",
    "countSubtotal",
    "stdDevSubtotal",
    "stdDevPSubtotal",
    "varSubtotal",
    "varPSubtotal",
];

/// The axes by the bits that stand for them.
pub(super) fn axis(bits: u8) -> Option<&'static str> {
    let axes = ["axisRow", "axisCol", "axisPage", "axisValues"];
    let mut axes = axes.iter().enumerate();
    axes.find_map(|(bit, name)| (bits >> bit & 1 != 0).then_some(*name))
}

/// Writes all areas that stand among records.
pub(super) fn areas(xml: &mut Xml, records: &[Record<'_>]) -> OmResult<u32> {
    let mut count = 0;
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        if record.kind == kind::BEGIN_P_RULE {
            let inner = children(records, &mut position, kind::END_P_RULE);
            write_area(xml, record, inner)?;
            count += 1;
        }
    }
    Ok(count)
}

/// Writes the only area that stands among records.
pub(super) fn area(xml: &mut Xml, records: &[Record<'_>]) -> OmResult<()> {
    let mut piece = Xml::piece();
    if areas(&mut piece, records)? != 1 {
        return Err(damaged("a part of a pivot table has no area"));
    }
    xml.insert(piece);
    Ok(())
}

fn write_area(xml: &mut Xml, rule: &Record<'_>, records: &[Record<'_>]) -> OmResult<()> {
    let mut values = rule.values();
    let field = values.i32()?;
    let kinds = [
        "none", "normal", "data", "all", "origin", "button", "topEnd", "topRight",
    ];
    let kind = kinds.get(usize::from(values.u8()?));
    let kind = kind.ok_or_else(|| damaged("an area of a pivot table has no kind"))?;
    let flags = values.u8()?;
    let position = values.u16()?;
    let has = |bit: u8| flags >> bit & 1 != 0;
    xml.start("pivotArea");
    xml.optional("field", (field != -1).then_some(field));
    xml.optional("type", (*kind != "normal").then_some(kind));
    xml.flag("dataOnly", has(0), true);
    xml.flag("labelOnly", has(1), false);
    xml.flag("grandRow", has(2), false);
    xml.flag("grandCol", has(3), false);
    xml.flag("cacheIndex", has(4), false);
    xml.flag("outline", has(5), true);
    if has(6) {
        xml.attribute("offset", values.range()?);
    }
    xml.flag("collapsedLevelsAreSubtotals", has(7), false);
    xml.optional("axis", axis(position.to_le_bytes()[0] & 0x0F));
    xml.attribute("fieldPosition", position >> 4 & 0xFF);
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        if record.kind == kind::BEGIN_PR_FILTERS {
            let inner = children(records, &mut position, kind::END_PR_FILTERS);
            xml.start("references");
            xml.attribute("count", record.values().u32()?);
            references(xml, inner)?;
            xml.end();
        }
    }
    xml.end();
    Ok(())
}

/// The fields of an area, and the items that it is about.
fn references(xml: &mut Xml, records: &[Record<'_>]) -> OmResult<()> {
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        if record.kind != kind::BEGIN_PR_FILTER {
            continue;
        }
        let mut values = record.values();
        let (field, count) = (values.u32()?, values.u32()?);
        let flags = values.u16()?;
        let has = |bit: u16| flags >> bit & 1 != 0;
        xml.start("reference").attribute("field", field);
        xml.attribute("count", count);
        xml.flag("selected", has(14), true);
        for (bit, name) in (1..).zip(SUBTOTALS) {
            xml.flag(name, has(bit), false);
        }
        for item in children(records, &mut position, kind::END_PR_FILTER) {
            if item.kind == kind::BEGIN_PRF_ITEM {
                xml.start("x").attribute("v", item.values().u32()?).end();
            }
        }
        xml.end();
    }
    Ok(())
}
