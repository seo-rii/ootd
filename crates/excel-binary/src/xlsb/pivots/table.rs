//! `pivotTable1.bin`: how a sheet shows the data of a pivot cache.

use super::areas::{SUBTOTALS, area, areas, axis};
use super::is_known_later;
use crate::records::{Record, Values, damaged};
use crate::xlsb::filters::filter;
use crate::xlsb::tables::name_text;
use crate::xlsb::{Report, children, kind, records_of};
use crate::xml::{MAIN, Xml, xstring};
use office_common::OmResult;

const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

/// The kinds of items and lines.
const ITEMS: [&str; 15] = [
    "data", "default", "sum", "countA", "avg", "max", "min", "product", "count", "stdDev",
    "stdDevP", "var", "varP", "grand", "blank",
];

/// Yes or no answers that stand one after the other, from the lowest bit.
#[derive(Clone, Copy)]
struct Bits<'a>(&'a [u8]);

impl Bits<'_> {
    fn has(self, bit: usize) -> bool {
        self.0
            .get(bit / 8)
            .is_some_and(|byte| byte >> (bit % 8) & 1 != 0)
    }
}

fn one_of(names: &'static [&'static str], number: u32, what: &str) -> OmResult<&'static str> {
    let name = names.get(number as usize);
    name.copied()
        .ok_or_else(|| damaged(&format!("{what} is unknown")))
}

/// The number of the cache that a table shows.
pub(super) fn cache_number(part: &[u8]) -> OmResult<u32> {
    let records = records_of(part)?;
    let mut records = records.iter();
    let view = records.find(|record| record.kind == kind::BEGIN_SX_VIEW);
    let view = view.ok_or_else(|| damaged("a pivot table has no start"))?;
    let mut values = view.values();
    values.skip(28)?;
    values.u32()
}

/// Translates a pivot table.
pub(super) fn table(part: &[u8], report: &mut Report) -> OmResult<Vec<u8>> {
    let records = records_of(part)?;
    let mut xml = Xml::new();
    let mut extensions = Xml::piece();
    let mut position = 0;
    let mut is_open = false;
    while let Some(record) = records.get(position) {
        position += 1;
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_SX_VIEW if !is_open => {
                is_open = true;
                start(&mut xml, values)?;
            }
            _ if !is_open => return Err(damaged("a pivot table has no start")),
            kind::END_SX_VIEW => break,
            kind::BEGIN_SX_LOCATION => {
                let range = values.range()?;
                xml.start("location").attribute("ref", range);
                let (row, column) = (range.first_row, range.first_column);
                for (name, first) in [
                    ("firstHeaderRow", row),
                    ("firstDataRow", row),
                    ("firstDataCol", column),
                ] {
                    xml.attribute(name, values.u32()?.saturating_sub(first));
                }
                for name in ["rowPageCount", "colPageCount"] {
                    let count = values.u32()?;
                    xml.optional(name, (count > 0).then_some(count));
                }
                xml.end();
            }
            kind::END_SX_LOCATION
            | kind::END_ISXVD_RWS
            | kind::END_ISXVD_COLS
            | kind::END_SXVDS
            | kind::END_SXPIS
            | kind::END_SXDIS
            | kind::END_SX_FORMATS
            | kind::END_SX_COND_FMTS
            | kind::END_SX_CRT_FORMATS
            | kind::END_SX_FILTERS => {}
            kind::BEGIN_SXVDS => {
                let inner = children(&records, &mut position, kind::END_SXVDS);
                xml.start("pivotFields").attribute("count", values.u32()?);
                each(
                    inner,
                    kind::BEGIN_SXVD,
                    kind::END_SXVD,
                    |record, records| field(&mut xml, record.values(), records, report),
                )?;
                xml.end();
            }
            kind::BEGIN_ISXVD_RWS | kind::BEGIN_ISXVD_COLS => {
                let is_rows = record.kind == kind::BEGIN_ISXVD_RWS;
                let count = values.count(4)?;
                xml.start(if is_rows { "rowFields" } else { "colFields" });
                xml.attribute("count", count);
                for _ in 0..count {
                    xml.start("field").attribute("x", values.i32()?).end();
                }
                xml.end();
            }
            kind::BEGIN_SXLI_RWS => {
                let inner = children(&records, &mut position, kind::END_SXLI_RWS);
                xml.start("rowItems").attribute("count", values.u32()?);
                lines(&mut xml, inner)?;
                xml.end();
            }
            kind::BEGIN_SXLI_COLS => {
                let inner = children(&records, &mut position, kind::END_SXLI_COLS);
                xml.start("colItems").attribute("count", values.u32()?);
                lines(&mut xml, inner)?;
                xml.end();
            }
            kind::BEGIN_SXPIS => {
                let inner = children(&records, &mut position, kind::END_SXPIS);
                xml.start("pageFields").attribute("count", values.u32()?);
                each(inner, kind::BEGIN_SXPI, kind::END_SXPI, |record, _| {
                    page_field(&mut xml, record.values())
                })?;
                xml.end();
            }
            kind::BEGIN_SXDIS => {
                let inner = children(&records, &mut position, kind::END_SXDIS);
                xml.start("dataFields").attribute("count", values.u32()?);
                each(
                    inner,
                    kind::BEGIN_SXDI,
                    kind::END_SXDI,
                    |record, records| data_field(&mut xml, record.values(), records, report),
                )?;
                xml.end();
            }
            kind::BEGIN_SX_FORMATS => {
                let inner = children(&records, &mut position, kind::END_SX_FORMATS);
                xml.start("formats").attribute("count", values.u32()?);
                let (start, end) = (kind::BEGIN_SX_FORMAT, kind::END_SX_FORMAT);
                each(inner, start, end, |record, records| {
                    let mut values = record.values();
                    let is_set = values.u16()? != 0;
                    let format = Some(values.u32()?).filter(|format| *format != u32::MAX);
                    xml.start("format");
                    xml.optional("action", (!is_set).then_some("blank"));
                    xml.optional("dxfId", format);
                    area(&mut xml, records)?;
                    xml.end();
                    Ok(())
                })?;
                xml.end();
            }
            kind::BEGIN_SX_COND_FMTS => {
                let inner = children(&records, &mut position, kind::END_SX_COND_FMTS);
                xml.start("conditionalFormats");
                xml.attribute("count", values.u32()?);
                let (start, end) = (kind::BEGIN_SX_COND_FMT, kind::END_SX_COND_FMT);
                each(inner, start, end, |record, records| {
                    rule(&mut xml, record.values(), records)
                })?;
                xml.end();
            }
            kind::BEGIN_SX_CRT_FORMATS => {
                let inner = children(&records, &mut position, kind::END_SX_CRT_FORMATS);
                xml.start("chartFormats").attribute("count", values.u32()?);
                let (start, end) = (kind::BEGIN_SX_CRT_FORMAT, kind::END_SX_CRT_FORMAT);
                each(inner, start, end, |record, records| {
                    let mut values = record.values();
                    xml.start("chartFormat");
                    xml.attribute("chart", values.u32()?);
                    xml.attribute("format", values.u32()?);
                    xml.flag("series", values.u32()? != 0, false);
                    area(&mut xml, records)?;
                    xml.end();
                    Ok(())
                })?;
                xml.end();
            }
            kind::TABLE_STYLE_CLIENT => {
                let flags = values.u16()?;
                let name = values.optional_text()?.filter(|name| !name.is_empty());
                xml.start("pivotTableStyleInfo");
                xml.optional("name", name.map(|name| xstring(&name)));
                for (bit, name) in [
                    (4, "showRowHeaders"),
                    (5, "showColHeaders"),
                    (2, "showRowStripes"),
                    (3, "showColStripes"),
                    (1, "showLastColumn"),
                ] {
                    xml.attribute(name, flags >> bit & 1);
                }
                xml.end();
            }
            kind::BEGIN_SX_FILTERS => {
                let inner = children(&records, &mut position, kind::END_SX_FILTERS);
                xml.start("filters").attribute("count", values.u32()?);
                let (start, end) = (kind::BEGIN_SX_FILTER, kind::END_SX_FILTER);
                each(inner, start, end, |record, records| {
                    table_filter(&mut xml, record.values(), records, report)
                })?;
                xml.end();
            }
            kind::FRT_BEGIN => {
                for record in children(&records, &mut position, kind::FRT_END) {
                    match record.kind {
                        kind::BEGIN_SX_VIEW14 => later(&mut extensions, record.values())?,
                        kind if is_known_later(kind) => {}
                        other => report.leave_out_kind("a pivot table", other),
                    }
                }
            }
            // Data of a server that knows them by names and levels.
            _ => return Err(damaged("a pivot table shows what is not supported")),
        }
    }
    if !is_open {
        return Err(damaged("a pivot table has no start"));
    }
    if !extensions.is_empty() {
        xml.start("extLst").insert(extensions).end();
    }
    xml.end();
    Ok(xml.into_bytes())
}

/// Goes through things that each have a record at their start and one at their end.
fn each<'a>(
    records: &[Record<'a>],
    start: u16,
    end: u16,
    mut take: impl FnMut(&Record<'a>, &[Record<'a>]) -> OmResult<()>,
) -> OmResult<()> {
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        if record.kind == start {
            take(record, children(records, &mut position, end))?;
        } else if record.kind == kind::FRT_BEGIN {
            children(records, &mut position, kind::FRT_END);
        } else {
            return Err(damaged("a part of a pivot table has no start"));
        }
    }
    Ok(())
}

fn start(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let created = values.u8()?;
    let flags = Bits(values.take(11)?);
    let (data_axis, wrap) = (values.u8()?, values.u8()?);
    let (updated, minimum) = (values.u8()?, values.u8()?);
    let data_position = values.i32()?;
    let (auto_format, _) = (values.u16()?, values.u16()?);
    let (chart_format, cache) = (values.u32()?, values.u32()?);
    let name = values.text()?;
    let mut text = |exists: bool| exists.then(|| values.text()).transpose();
    let data_caption = text(flags.has(43))?;
    let total_caption = text(flags.has(44))?;
    let error_caption = text(!flags.has(62))?;
    let missing_caption = text(!flags.has(63))?;
    let page_style = text(flags.has(45))?;
    let table_style = text(flags.has(46))?;
    let vacated_style = text(flags.has(47))?;
    let tag = text(flags.has(54))?;
    let column_caption = text(flags.has(67))?;
    let row_caption = text(flags.has(66))?;

    xml.start("pivotTableDefinition").attribute("xmlns", MAIN);
    xml.attribute("name", name_text(&name));
    xml.attribute("cacheId", cache);
    xml.flag("dataOnRows", data_axis & 1 != 0, false);
    xml.optional("dataPosition", u32::try_from(data_position).ok());
    // The first one stands for no format of the table's own.
    let auto_format = Some(auto_format).filter(|format| flags.has(32) && *format != 1);
    xml.optional("autoFormatId", auto_format);
    for (bit, name) in [
        (48, "applyNumberFormats"),
        (51, "applyBorderFormats"),
        (49, "applyFontFormats"),
        (52, "applyPatternFormats"),
        (50, "applyAlignmentFormats"),
        (53, "applyWidthHeightFormats"),
    ] {
        xml.attribute(name, u8::from(flags.has(bit)));
    }
    xml.attribute("dataCaption", name_text(&data_caption.unwrap_or_default()));
    let texts = [
        ("grandTotalCaption", total_caption),
        ("errorCaption", error_caption),
        ("missingCaption", missing_caption),
        ("pageStyle", page_style),
        ("pivotTableStyle", table_style),
        ("vacatedStyle", vacated_style),
        ("tag", tag),
        ("colHeaderCaption", column_caption),
        ("rowHeaderCaption", row_caption),
    ];
    for (name, text) in texts {
        let text = text.filter(|text| !text.is_empty());
        xml.optional(name, text.map(|text| name_text(&text)));
    }
    for (name, version) in [
        ("updatedVersion", updated),
        ("minRefreshableVersion", minimum),
        ("createdVersion", created),
    ] {
        xml.optional(name, (version > 0).then_some(version));
    }
    // Which bit says so, whether it says the opposite, and what goes without saying. Some more
    // are only about data of a server.
    for (bit, name, is_opposite, default) in [
        (33, "showError", false, false),
        (34, "showMissing", false, true),
        (0, "showItems", false, true),
        (1, "editData", false, false),
        (2, "disableFieldList", false, false),
        (4, "showCalcMbrs", true, true),
        (5, "visualTotals", true, true),
        (6, "showMultipleLabel", false, true),
        (8, "showDataDropDown", true, true),
        (12, "showDrill", true, true),
        (13, "printDrill", false, false),
        (14, "showMemberPropertyTips", false, true),
        (15, "showDataTips", true, true),
        (28, "enableWizard", false, true),
        (29, "enableDrill", false, true),
        (30, "enableFieldProperties", false, true),
        (31, "preserveFormatting", false, true),
        (32, "useAutoFormatting", false, false),
        (35, "pageOverThenDown", false, false),
        (36, "subtotalHiddenItems", false, false),
        (37, "rowGrandTotals", false, true),
        (38, "colGrandTotals", false, true),
        (39, "fieldPrintTitles", false, false),
        (41, "itemPrintTitles", false, false),
        (42, "mergeItem", false, false),
        (24, "showDropZones", true, true),
        (26, "showEmptyRow", false, false),
        (27, "showEmptyCol", false, false),
        (23, "showHeaders", true, true),
        (56, "compact", false, true),
        (57, "outline", false, false),
        (58, "outlineData", false, false),
        (59, "compactData", false, true),
        (61, "published", false, false),
        (60, "gridDropZones", true, false),
        (64, "immersive", true, true),
        (65, "multipleFieldFilters", true, true),
        (68, "fieldListSortAscending", false, false),
        (70, "customListSort", true, true),
    ] {
        xml.flag(name, flags.has(bit) != is_opposite, default);
    }
    xml.optional("pageWrap", (wrap > 0).then_some(wrap));
    let indent = (16..23).map(|bit| u32::from(flags.has(bit)) << (bit - 16));
    let indent = indent.sum::<u32>();
    xml.optional("indent", (indent != 1).then_some(indent));
    xml.optional("chartFormat", (chart_format > 0).then_some(chart_format));
    Ok(())
}

fn field(
    xml: &mut Xml,
    mut values: Values<'_>,
    records: &[Record<'_>],
    report: &mut Report,
) -> OmResult<()> {
    let axes = values.u8()?;
    let subtotals = Bits(values.take(3)?);
    let format = values.u32()?;
    let flags = Bits(values.take(4)?);
    let (shown_items, rank) = (values.i32()?, values.i32()?);
    let mut text = |exists: bool| exists.then(|| values.text()).transpose();
    let name = text(subtotals.has(21))?;
    let subtotal = text(subtotals.has(22))?;
    let member = text(subtotals.has(19))?;
    xml.start("pivotField");
    xml.optional("name", name.map(|name| name_text(&name)));
    xml.optional("axis", axis(axes & 7));
    xml.flag("dataField", axes & 8 != 0, false);
    xml.optional("subtotalCaption", subtotal.map(|text| name_text(&text)));
    xml.optional("uniqueMemberProperty", member.map(|text| name_text(&text)));
    xml.optional("numFmtId", (format != 0).then_some(format));
    for (bits, bit, name, is_opposite, default) in [
        (subtotals, 17, "showDropDowns", true, true),
        (subtotals, 18, "hiddenLevel", false, false),
        (subtotals, 20, "compact", false, true),
        (subtotals, 16, "allDrilled", false, false),
        (subtotals, 23, "dataSourceSort", false, false),
        (flags, 6, "outline", false, true),
        (flags, 8, "subtotalTop", false, true),
        (flags, 0, "dragToRow", false, true),
        (flags, 1, "dragToCol", false, true),
        (flags, 19, "multipleItemSelectionAllowed", false, false),
        (flags, 2, "dragToPage", false, true),
        (flags, 4, "dragToData", false, true),
        (flags, 3, "dragOff", false, true),
        (flags, 5, "showAll", false, true),
        (flags, 7, "insertBlankRow", false, false),
        (flags, 9, "serverField", false, false),
        (flags, 11, "insertPageBreak", false, false),
        (flags, 14, "autoShow", false, false),
        (flags, 15, "topAutoShow", false, true),
        (flags, 16, "hideNewItems", false, false),
        (flags, 17, "measureFilter", false, false),
        (flags, 18, "includeNewItemsInFilter", true, false),
        (flags, 20, "nonAutoSortDefault", false, false),
        (flags, 21, "showPropCell", false, false),
        (flags, 22, "showPropTip", false, false),
        (flags, 23, "showPropAsCaption", false, false),
        (flags, 24, "defaultAttributeDrillState", false, false),
    ] {
        xml.flag(name, bits.has(bit) != is_opposite, default);
    }
    let shown_items = u32::try_from(shown_items).ok().filter(|count| *count != 10);
    xml.optional("itemPageCount", shown_items);
    if flags.has(12) {
        let is_descending = flags.has(13);
        let sort = if is_descending {
            "descending"
        } else {
            "ascending"
        };
        xml.attribute("sortType", sort);
    }
    xml.optional("rankBy", u32::try_from(rank).ok());
    for (bit, name) in SUBTOTALS.iter().enumerate() {
        xml.flag(name, subtotals.has(bit), bit == 0);
    }

    let mut position = 0;
    let mut repeats_labels = false;
    while let Some(record) = records.get(position) {
        position += 1;
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_SXVIS => {
                let inner = children(records, &mut position, kind::END_SXVIS);
                xml.start("items").attribute("count", values.u32()?);
                each(inner, kind::BEGIN_SXVI, kind::END_SXVI, |record, _| {
                    item(xml, record.values())
                })?;
                xml.end();
            }
            kind::BEGIN_AUTO_SORT_SCOPE => {
                let inner = children(records, &mut position, kind::END_AUTO_SORT_SCOPE);
                xml.start("autoSortScope");
                area(xml, inner)?;
                xml.end();
            }
            kind::FRT_BEGIN => {
                for record in children(records, &mut position, kind::FRT_END) {
                    match record.kind {
                        kind::SXVD14 => {
                            let mut values = record.values();
                            values.skip(4)?;
                            repeats_labels = values.u32()? != 0;
                        }
                        kind if is_known_later(kind) => {}
                        other => report.leave_out_kind("a pivot table", other),
                    }
                }
            }
            other => report.leave_out_kind("a pivot table", other),
        }
    }
    if repeats_labels {
        xml.start("extLst").start("ext").attribute("xmlns:x14", X14);
        xml.attribute("uri", "{2946ED86-A175-432a-8AC1-64E0C546D7DE}");
        xml.start("x14:pivotField").attribute("fillDownLabels", 1);
        xml.end().end().end();
    }
    xml.end();
    Ok(())
}

fn item(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let kind = one_of(&ITEMS, values.u8()?.into(), "a kind of an item")?;
    let flags = values.u16()?;
    let place = values.i32()?;
    let has = |bit: u16| flags >> bit & 1 != 0;
    let name = has(4).then(|| values.text()).transpose()?;
    xml.start("item");
    xml.optional("n", name.map(|name| name_text(&name)));
    xml.optional("t", (kind != "data").then_some(kind));
    xml.flag("h", has(0), false);
    xml.flag("sd", !has(1), true);
    xml.flag("f", has(2), false);
    xml.flag("m", has(3), false);
    xml.optional("x", u32::try_from(place).ok());
    xml.end();
    Ok(())
}

/// The rows or columns of a table: for each the items that it shows.
fn lines(xml: &mut Xml, records: &[Record<'_>]) -> OmResult<()> {
    each(
        records,
        kind::BEGIN_SXLI,
        kind::END_SXLI,
        |record, records| {
            let mut values = record.values();
            let repeated = values.u16()?;
            let kind = one_of(&ITEMS, values.u16()?.into(), "a kind of a line")?;
            let count = values.u32()?;
            let data_field = values.u32()?;
            xml.start("i");
            xml.optional("t", (kind != "data").then_some(kind));
            xml.optional("r", (repeated > 0).then_some(repeated));
            xml.optional("i", (data_field > 0).then_some(data_field));
            let list = records.iter();
            let list = list.filter(|record| record.kind == kind::BEGIN_ISXVIS);
            for record in list {
                let mut values = record.values();
                for _ in 0..count.min(u32::from(u16::MAX)) {
                    let item = values.u32()?;
                    xml.start("x");
                    xml.optional("v", (item > 0).then_some(item)).end();
                }
            }
            xml.end();
            Ok(())
        },
    )
}

fn page_field(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let (field, item, hierarchy) = (values.i32()?, values.u32()?, values.i32()?);
    let flags = values.u8()?;
    let name = (flags & 1 != 0).then(|| values.text()).transpose()?;
    let caption = (flags & 2 != 0).then(|| values.text()).transpose()?;
    xml.start("pageField").attribute("fld", field);
    // More than there can be stands for all items.
    xml.optional("item", (item < 0x10_0000).then_some(item));
    xml.attribute("hier", hierarchy);
    xml.optional("name", name.map(|name| name_text(&name)));
    xml.optional("cap", caption.map(|caption| name_text(&caption)));
    xml.end();
    Ok(())
}

fn data_field(
    xml: &mut Xml,
    mut values: Values<'_>,
    records: &[Record<'_>],
    report: &mut Report,
) -> OmResult<()> {
    let functions = &[
        "sum",
        "count",
        "average",
        "max",
        "min",
        "product",
        "countNums",
        "stdDev",
        "stdDevp",
        "var",
        "varp",
    ];
    let kinds = &[
        "normal",
        "difference",
        "percent",
        "percentDiff",
        "runTotal",
        "percentOfRow",
        "percentOfCol",
        "percentOfTotal",
        "index",
    ];
    let later_kinds = &[
        "percentOfParentRow",
        "percentOfParentCol",
        "percentOfParent",
        "percentOfRunningTotal",
        "rankAscending",
        "rankDescending",
    ];
    let field = values.u32()?;
    let function = one_of(functions, values.u32()?, "a function of a pivot table")?;
    let kind = one_of(kinds, values.u32()?, "how a pivot table shows its values")?;
    let (base_field, base_item) = (values.i32()?, values.u32()?);
    let format = values.u32()?;
    let name = (values.u8()? != 0).then(|| values.text()).transpose()?;
    xml.start("dataField");
    xml.optional("name", name.map(|name| name_text(&name)));
    xml.attribute("fld", field);
    xml.optional("subtotal", (function != "sum").then_some(function));
    xml.optional("showDataAs", (kind != "normal").then_some(kind));
    xml.optional("baseField", (base_field != -1).then_some(base_field));
    xml.optional("baseItem", (base_item != 0x10_0100).then_some(base_item));
    xml.optional("numFmtId", (format != 0).then_some(format));
    let mut later_kind = None;
    for record in records {
        if record.kind == kind::SXDI14 {
            let mut values = record.values();
            values.skip(4)?;
            let number = values.u32()?;
            if let Some(number) = number.checked_sub(9) {
                let what = "how a pivot table shows its values";
                later_kind = Some(one_of(later_kinds, number, what)?);
            }
        } else if !is_known_later(record.kind)
            && !matches!(record.kind, kind::FRT_BEGIN | kind::FRT_END)
        {
            report.leave_out_kind("a pivot table", record.kind);
        }
    }
    if let Some(kind) = later_kind {
        xml.start("extLst").start("ext").attribute("xmlns:x14", X14);
        xml.attribute("uri", "{E15A36E0-9728-4e99-A89B-3F7291B0FE68}");
        xml.start("x14:dataField").attribute("pivotShowAs", kind);
        xml.end().end().end();
    }
    xml.end();
    Ok(())
}

/// Where a rule of the sheet applies in the table.
fn rule(xml: &mut Xml, mut values: Values<'_>, records: &[Record<'_>]) -> OmResult<()> {
    let scopes = &["selection", "data", "field"];
    let kinds = &["none", "all", "row", "column"];
    let scope = one_of(scopes, values.u32()?, "where a rule applies")?;
    let kind = one_of(kinds, values.u32()?, "how a rule is evaluated")?;
    let priority = values.u32()?;
    xml.start("conditionalFormat");
    xml.optional("scope", (scope != "selection").then_some(scope));
    xml.optional("type", (kind != "none").then_some(kind));
    xml.attribute("priority", priority);
    let mut list = Xml::piece();
    let count = areas(&mut list, records)?;
    xml.start("pivotAreas").attribute("count", count);
    xml.insert(list).end().end();
    Ok(())
}

fn table_filter(
    xml: &mut Xml,
    mut values: Values<'_>,
    records: &[Record<'_>],
    report: &mut Report,
) -> OmResult<()> {
    let (field, member) = (values.u32()?, values.i32()?);
    let kind = one_of(&FILTERS, values.u32()?, "a filter of a pivot table")?;
    values.skip(4)?;
    let id = values.u32()?;
    let (data_field, hierarchy) = (values.i32()?, values.i32()?);
    let flags = values.u16()?;
    let mut text = |bit: u16| (flags >> bit & 1 != 0).then(|| values.text()).transpose();
    let texts = [text(0)?, text(1)?, text(2)?, text(3)?];
    xml.start("filter").attribute("fld", field);
    xml.optional("mpFld", u32::try_from(member).ok());
    xml.attribute("type", kind).attribute("id", id);
    xml.optional("iMeasureHier", u32::try_from(hierarchy).ok());
    xml.optional("iMeasureFld", u32::try_from(data_field).ok());
    let names = ["name", "description", "stringValue1", "stringValue2"];
    for (name, text) in names.into_iter().zip(texts) {
        xml.optional(name, text.map(|text| name_text(&text)));
    }
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        match record.kind {
            kind::BEGIN_A_FILTER => {
                let inner = children(records, &mut position, kind::END_A_FILTER);
                filter(xml, record.values(), inner, report)?;
            }
            kind::FRT_BEGIN => {
                for record in children(records, &mut position, kind::FRT_END) {
                    if !is_known_later(record.kind) {
                        report.leave_out_kind("a filter of a pivot table", record.kind);
                    }
                }
            }
            other => report.leave_out_kind("a filter of a pivot table", other),
        }
    }
    xml.end();
    Ok(())
}

const FILTERS: [&str; 66] = [
    "unknown",
    "count",
    "percent",
    "sum",
    "captionEqual",
    "captionNotEqual",
    "captionBeginsWith",
    "captionNotBeginsWith",
    "captionEndsWith",
    "captionNotEndsWith",
    "captionContains",
    "captionNotContains",
    "captionGreaterThan",
    "captionGreaterThanOrEqual",
    "captionLessThan",
    "captionLessThanOrEqual",
    "captionBetween",
    "captionNotBetween",
    "valueEqual",
    "valueNotEqual",
    "valueGreaterThan",
    "valueGreaterThanOrEqual",
    "valueLessThan",
    "valueLessThanOrEqual",
    "valueBetween",
    "valueNotBetween",
    "dateEqual",
    "dateOlderThan",
    "dateNewerThan",
    "dateBetween",
    "tomorrow",
    "today",
    "yesterday",
    "nextWeek",
    "thisWeek",
    "lastWeek",
    "nextMonth",
    "thisMonth",
    "lastMonth",
    "nextQuarter",
    "thisQuarter",
    "lastQuarter",
    "nextYear",
    "thisYear",
    "lastYear",
    "yearToDate",
    "Q1",
    "Q2",
    "Q3",
    "Q4",
    "M1",
    "M2",
    "M3",
    "M4",
    "M5",
    "M6",
    "M7",
    "M8",
    "M9",
    "M10",
    "M11",
    "M12",
    "dateNotEqual",
    "dateOlderThanOrEqual",
    "dateNewerThanOrEqual",
    "dateNotBetween",
];

/// What Excel 2010 added to a table.
fn later(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    values.skip(4)?;
    let flags = values.u32()?;
    values.skip(4)?;
    let texts = [values.optional_text()?, values.optional_text()?];
    let has = |bit: u32| flags >> bit & 1 != 0;
    xml.start("ext").attribute("xmlns:x14", X14);
    xml.attribute("uri", "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}");
    xml.start("x14:pivotTableDefinition");
    xml.flag("fillDownLabelsDefault", has(0), false);
    xml.flag("visualTotalsForSets", has(1), false);
    xml.flag("enableEdit", has(2), false);
    xml.flag("autoApply", has(3), false);
    xml.flag("hideValuesRow", !has(4), false);
    for (name, text) in ["altText", "altTextSummary"].into_iter().zip(texts) {
        xml.optional(name, text.map(|text| name_text(&text)));
    }
    xml.end().end();
    Ok(())
}
