//! Worksheets, macro sheets, and dialog sheets.

use super::filters::{filter, sort_state};
use super::passwords::PasswordHash;
use super::rules::{conditional_format, later_conditional_formats, validations};
use super::sparklines::sparklines;
use super::strings::{SharedStrings, phonetic_properties};
use super::styles::color;
use super::{Report, Sheet, SheetKind, children, extras, kind, records_of};
use crate::formula::{Place, Tokens, error_text, formula_text};
use crate::records::{Range, Record, Values, address, addresses, damaged, short_number};
use crate::xml::{MAIN, RELATIONSHIPS, Xml, number, xstring};
use office_common::OmResult;
use std::collections::{BTreeMap, BTreeSet};

const MACRO_SHEETS: &str = "http://schemas.microsoft.com/office/excel/2006/main";

/// What the sheets of a workbook share while they are converted.
pub(super) struct Shared<'a> {
    pub references: &'a crate::formula::References,
    pub strings: SharedStrings,
    pub fonts: Vec<&'a [u8]>,
    /// The formats of rules that only versions after Excel 2007 know.
    pub later_formats: Vec<&'a [u8]>,
    /// Whether there is a part that says what the cells are besides their values.
    pub has_metadata: bool,
    /// The relationships of the sheet that is written to tables that were left out.
    pub missing_tables: BTreeSet<String>,
    pub report: Report,
}

impl Shared<'_> {
    /// Writes something that the workbook can do without, unless it is damaged.
    fn attempt(
        &mut self,
        xml: &mut Xml,
        what: &str,
        write: impl FnOnce(&mut Xml, &mut Self) -> OmResult<()>,
    ) {
        let mut piece = Xml::piece();
        match write(&mut piece, self) {
            Ok(()) => {
                xml.insert(piece);
            }
            Err(_) => self.report.leave_out(what),
        }
    }
}

pub(super) fn worksheet(
    part: &[u8],
    sheet: &Sheet<'_>,
    index: usize,
    shared: &mut Shared<'_>,
) -> OmResult<Vec<u8>> {
    let records = records_of(part)?;
    let mut xml = Xml::new();
    let root = match sheet.kind {
        SheetKind::Macro | SheetKind::InternationalMacro => "xm:macrosheet",
        SheetKind::Dialog => "dialogsheet",
        _ => "worksheet",
    };
    xml.start(root).attribute("xmlns", MAIN);
    xml.attribute("xmlns:r", RELATIONSHIPS);
    if root == "xm:macrosheet" {
        xml.attribute("xmlns:xm", MACRO_SHEETS);
    }
    let mut default_height = 0;
    let mut position = 0;
    // The record before this one of a password that goes with it.
    let mut password = None;
    let mut extensions = Xml::piece();
    let name = sheet.name;
    while let Some(record) = records.get(position) {
        position += 1;
        let mut values = record.values();
        match record.kind {
            kind::BEGIN_SHEET | kind::END_SHEET => {}
            kind::WS_PROP => {
                shared.attempt(&mut xml, &format!("properties of {name}"), |xml, _| {
                    properties(xml, values)
                });
            }
            kind::WS_DIM => {
                // Excel finds the used cells by itself.
                if let Ok(range) = values.range() {
                    xml.start("dimension").attribute("ref", range).end();
                }
            }
            kind::BEGIN_WS_VIEWS => {
                let inner = children(&records, &mut position, kind::END_WS_VIEWS);
                views(&mut xml, inner, &mut shared.report)?;
            }
            kind::WS_FMT_INFO => default_height = default_format(&mut xml, values)?,
            kind::BEGIN_COL_INFOS => {
                let inner = children(&records, &mut position, kind::END_COL_INFOS);
                if !inner.is_empty() {
                    xml.start("cols");
                    for record in inner {
                        column(&mut xml, record.values())?;
                    }
                    xml.end();
                }
            }
            kind::BEGIN_SHEET_DATA => {
                let inner = children(&records, &mut position, kind::END_SHEET_DATA);
                let mut cells = Cells {
                    shared,
                    sheet: index,
                    sheet_name: sheet.name,
                    groups: BTreeMap::new(),
                    group_count: 0,
                };
                cells.write(&mut xml, inner, default_height)?;
            }
            kind::SHEET_CALC_PROP => {
                if values.u8()? & 1 != 0 {
                    xml.start("sheetCalcPr").attribute("fullCalcOnLoad", 1);
                    xml.end();
                }
            }
            kind::SHEET_PROTECTION_ISO | kind::RANGE_PROTECTION_ISO => password = Some(record),
            kind::SHEET_PROTECTION => {
                protection(&mut xml, values, password.take())?;
            }
            kind::BEGIN_MERGE_CELLS => {
                let inner = children(&records, &mut position, kind::END_MERGE_CELLS);
                xml.start("mergeCells").attribute("count", inner.len());
                for record in inner {
                    let range = record.values().range()?;
                    xml.start("mergeCell").attribute("ref", range).end();
                }
                xml.end();
            }
            kind::RANGE_PROTECTION => {
                // Ranges follow each other without a frame of their own.
                let what = format!("ranges of {name} that a password opens");
                shared.attempt(&mut xml, &what, |xml, _| {
                    xml.start("protectedRanges");
                    extras::protected_range(xml, values, password.take())?;
                    while let Some(next) = records.get(position) {
                        match next.kind {
                            kind::RANGE_PROTECTION_ISO => password = Some(next),
                            kind::RANGE_PROTECTION => {
                                extras::protected_range(xml, next.values(), password.take())?;
                            }
                            _ => break,
                        }
                        position += 1;
                    }
                    xml.end();
                    Ok(())
                });
            }
            kind::BEGIN_SCEN_MAN => {
                let inner = children(&records, &mut position, kind::END_SCEN_MAN);
                shared.attempt(&mut xml, &format!("the scenarios of {name}"), |xml, _| {
                    extras::scenarios(xml, values, inner)
                });
            }
            kind::BEGIN_A_FILTER => {
                let inner = children(&records, &mut position, kind::END_A_FILTER);
                shared.attempt(&mut xml, &format!("the filter of {name}"), |xml, shared| {
                    filter(xml, values, inner, &mut shared.report)
                });
            }
            kind::BEGIN_SORT_STATE => {
                let inner = children(&records, &mut position, kind::END_SORT_STATE);
                let what = format!("how {name} was sorted");
                shared.attempt(&mut xml, &what, |xml, shared| {
                    sort_state(xml, values, inner, &mut shared.report)
                });
            }
            kind::BEGIN_CONDITIONAL_FORMATTING => {
                let end = kind::END_CONDITIONAL_FORMATTING;
                let inner = children(&records, &mut position, end);
                let what = format!("a conditional format of {name}");
                shared.attempt(&mut xml, &what, |xml, shared| {
                    conditional_format(xml, values, inner, index, shared)
                });
            }
            kind::BEGIN_D_VALS => {
                let inner = children(&records, &mut position, kind::END_D_VALS);
                let what = format!("the data validation of {name}");
                shared.attempt(&mut xml, &what, |xml, shared| {
                    validations(xml, values, inner, index, false, shared)
                });
            }
            kind::PHONETIC_INFO => {
                let font = values.u16()?;
                let (characters, alignment) = (values.u32()?, values.u32()?);
                phonetic_properties(&mut xml, font, characters, alignment);
            }
            kind::H_LINK => {
                // Links follow each other without a frame of their own.
                xml.start("hyperlinks");
                hyperlink(&mut xml, values)?;
                while let Some(next) = records.get(position) {
                    if next.kind != kind::H_LINK {
                        break;
                    }
                    hyperlink(&mut xml, next.values())?;
                    position += 1;
                }
                xml.end();
            }
            kind::PRINT_OPTIONS => print_options(&mut xml, values)?,
            kind::MARGINS => margins(&mut xml, values)?,
            kind::PAGE_SETUP => page_setup(&mut xml, values)?,
            kind::BEGIN_HEADER_FOOTER => {
                children(&records, &mut position, kind::END_HEADER_FOOTER);
                header_footer(&mut xml, values)?;
            }
            kind::BEGIN_RW_BRK => {
                let inner = children(&records, &mut position, kind::END_RW_BRK);
                breaks(&mut xml, "rowBreaks", inner)?;
            }
            kind::BEGIN_COL_BRK => {
                let inner = children(&records, &mut position, kind::END_COL_BRK);
                breaks(&mut xml, "colBreaks", inner)?;
            }
            kind::BIG_NAME => {
                // Properties follow each other without a frame of their own.
                xml.start("customProperties");
                custom_property(&mut xml, values)?;
                while let Some(next) = records.get(position) {
                    if next.kind != kind::BIG_NAME {
                        break;
                    }
                    custom_property(&mut xml, next.values())?;
                    position += 1;
                }
                xml.end();
            }
            kind::BEGIN_CELL_WATCHES => {
                let inner = children(&records, &mut position, kind::END_CELL_WATCHES);
                shared.attempt(&mut xml, "watched cells", |xml, _| {
                    extras::watched_cells(xml, inner)
                });
            }
            kind::BEGIN_CELL_IGNORE_ECS => {
                let inner = children(&records, &mut position, kind::END_CELL_IGNORE_ECS);
                ignored_errors(&mut xml, inner)?;
            }
            kind::DRAWING => related(&mut xml, "drawing", values)?,
            kind::LEGACY_DRAWING => related(&mut xml, "legacyDrawing", values)?,
            kind::LEGACY_DRAWING_HF => related(&mut xml, "legacyDrawingHF", values)?,
            kind::BK_HIM => related(&mut xml, "picture", values)?,
            kind::BEGIN_OLE_OBJECTS => {
                let inner = children(&records, &mut position, kind::END_OLE_OBJECTS);
                let what = format!("embedded objects of {name}");
                shared.attempt(&mut xml, &what, |xml, shared| {
                    extras::objects(xml, inner, shared)
                });
            }
            kind::BEGIN_ACTIVE_X_CONTROLS => {
                let inner = children(&records, &mut position, kind::END_ACTIVE_X_CONTROLS);
                shared.attempt(&mut xml, &format!("the controls of {name}"), |xml, _| {
                    extras::controls(xml, inner)
                });
            }
            kind::BEGIN_LIST_PARTS => {
                let inner = children(&records, &mut position, kind::END_LIST_PARTS);
                extras::table_parts(&mut xml, inner, &shared.missing_tables)?;
            }
            kind::FRT_BEGIN => {
                let inner = children(&records, &mut position, kind::FRT_END);
                later_records(&mut extensions, inner, name, index, shared);
            }
            kind::BEGIN_USER_SH_VIEWS => {
                children(&records, &mut position, kind::END_USER_SH_VIEWS);
                shared.report.leave_out("the views that users saved");
            }
            kind::BEGIN_SMART_TAGS => {
                // Excel no longer knows them.
                children(&records, &mut position, kind::END_SMART_TAGS);
            }
            kind::BEGIN_WEB_PUB_ITEMS => {
                children(&records, &mut position, kind::END_WEB_PUB_ITEMS);
                shared
                    .report
                    .leave_out("how the workbook becomes a web page");
            }
            kind::BEGIN_D_CON => {
                children(&records, &mut position, kind::END_D_CON);
                shared
                    .report
                    .leave_out(format!("from where {name} is consolidated"));
            }
            other => shared.report.leave_out_kind(name, other),
        }
    }
    if !extensions.is_empty() {
        xml.start("extLst").insert(extensions).end();
    }
    xml.end();
    Ok(xml.into_bytes())
}

/// Writes what only versions after Excel 2007 know about a sheet.
fn later_records(
    xml: &mut Xml,
    records: &[Record<'_>],
    name: &str,
    sheet: usize,
    shared: &mut Shared<'_>,
) {
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        let values = record.values();
        match record.kind {
            kind::BEGIN_CONDITIONAL_FORMATTINGS => {
                let end = kind::END_CONDITIONAL_FORMATTINGS;
                let inner = children(records, &mut position, end);
                let what = format!("conditional formats of {name}");
                shared.attempt(xml, &what, |xml, shared| {
                    later_conditional_formats(xml, inner, sheet, shared)
                });
            }
            kind::BEGIN_D_VALS14 => {
                let inner = children(records, &mut position, kind::END_D_VALS14);
                let what = format!("data validation of {name} with cells of other sheets");
                shared.attempt(xml, &what, |xml, shared| {
                    validations(xml, values, inner, sheet, true, shared)
                });
            }
            kind::BEGIN_SPARKLINE_GROUPS => {
                let inner = children(records, &mut position, kind::END_SPARKLINE_GROUPS);
                shared.attempt(xml, &format!("the sparklines of {name}"), |xml, shared| {
                    sparklines(xml, inner, sheet, shared)
                });
            }
            kind::BEGIN_SLICERS_EX => {
                children(records, &mut position, kind::END_SLICERS_EX);
                shared.report.leave_out(format!("the slicers of {name}"));
            }
            kind::BEGIN_TIMELINES_EX => {
                children(records, &mut position, kind::END_TIMELINES_EX);
                shared.report.leave_out(format!("the timelines of {name}"));
            }
            other => shared.report.leave_out_kind(name, other),
        }
    }
}

fn custom_property(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let (name, relationship) = (values.text()?, values.text()?);
    xml.start("customPr").attribute("name", xstring(&name));
    xml.attribute("r:id", xstring(&relationship)).end();
    Ok(())
}

/// An element that only names a relationship.
pub(super) fn related(xml: &mut Xml, name: &'static str, mut values: Values<'_>) -> OmResult<()> {
    if let Some(id) = values.optional_text()? {
        xml.start(name).attribute("r:id", id).end();
    }
    Ok(())
}

/// Writes the color of a sheet's tab, if it has one.
pub(super) fn tab_color(xml: &mut Xml, values: &mut Values<'_>) -> OmResult<()> {
    let is_given = values.rest().first().is_some_and(|kind| kind >> 1 != 0);
    if is_given {
        color(xml, "tabColor", values)
    } else {
        values.skip(8)
    }
}

fn properties(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let bytes = values.take(3)?;
    let flags = u32::from_le_bytes([bytes[0], bytes[1], bytes[2], 0]);
    let has = |bit: u32| flags >> bit & 1 != 0;
    let mut tab = Xml::piece();
    tab_color(&mut tab, &mut values)?;
    let (row, column) = (values.u32()?, values.u32()?);
    let name = values.text()?;
    xml.start("sheetPr");
    xml.flag("syncHorizontal", has(12), false);
    xml.flag("syncVertical", has(13), false);
    if row != u32::MAX && column != u32::MAX && (row, column) != (0, 0) {
        xml.attribute("syncRef", address(row, column));
    }
    xml.flag("transitionEvaluation", has(14), false);
    xml.flag("transitionEntry", has(15), false);
    xml.flag("published", has(3), true);
    if !name.is_empty() {
        xml.attribute("codeName", xstring(&name));
    }
    xml.flag("filterMode", has(16), false);
    xml.flag("enableFormatConditionsCalculation", has(17), true);
    xml.insert(tab);
    if has(5) || !has(6) || !has(7) || !has(10) {
        xml.start("outlinePr").flag("applyStyles", has(5), false);
        xml.flag("summaryBelow", has(6), true);
        xml.flag("summaryRight", has(7), true);
        xml.flag("showOutlineSymbols", has(10), true).end();
    }
    if !has(0) || has(8) {
        xml.start("pageSetUpPr")
            .flag("autoPageBreaks", has(0), true);
        xml.flag("fitToPage", has(8), false).end();
    }
    xml.end();
    Ok(())
}

const PANES: [&str; 4] = ["bottomRight", "topRight", "bottomLeft", "topLeft"];

fn views(xml: &mut Xml, records: &[Record<'_>], report: &mut Report) -> OmResult<()> {
    let mut list = Xml::piece();
    let mut position = 0;
    while let Some(record) = records.get(position) {
        position += 1;
        if record.kind != kind::BEGIN_WS_VIEW {
            report.leave_out_kind("the views of a sheet", record.kind);
            continue;
        }
        view(&mut list, record.values())?;
        let inner = children(records, &mut position, kind::END_WS_VIEW);
        let mut position = 0;
        while let Some(record) = inner.get(position) {
            position += 1;
            match record.kind {
                // Which part of a pivot table was selected does not matter to anyone later.
                kind::BEGIN_SX_SELECT => {
                    children(inner, &mut position, kind::END_SX_SELECT);
                }
                kind::PANE => pane(&mut list, record.values())?,
                kind::SEL => selection(&mut list, record.values())?,
                other => report.leave_out_kind("the view of a sheet", other),
            }
        }
        list.end();
    }
    if !list.is_empty() {
        xml.start("sheetViews").insert(list).end();
    }
    Ok(())
}

fn pane(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let (x, y) = (values.f64()?, values.f64()?);
    let (row, column) = (values.u32()?, values.u32()?);
    let active = values.u32()?;
    let flags = values.u8()?;
    xml.start("pane");
    for (name, split) in [("xSplit", x), ("ySplit", y)] {
        if split != 0.0 {
            xml.attribute(name, number(split));
        }
    }
    xml.attribute("topLeftCell", address(row, column));
    xml.optional("activePane", PANES.get(active as usize));
    match flags & 3 {
        3 => xml.attribute("state", "frozen"),
        1 => xml.attribute("state", "frozenSplit"),
        _ => xml,
    };
    xml.end();
    Ok(())
}

fn selection(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let pane = values.u32()?;
    let (row, column) = (values.u32()?, values.u32()?);
    let active = values.u32()?;
    let ranges = values.ranges()?;
    xml.start("selection");
    if pane != 3 {
        xml.optional("pane", PANES.get(pane as usize));
    }
    xml.attribute("activeCell", address(row, column));
    if active != 0 {
        xml.attribute("activeCellId", active);
    }
    xml.attribute("sqref", addresses(&ranges)).end();
    Ok(())
}

/// Starts a view. Its panes and selections follow.
fn view(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let flags = values.u16()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    let kind = values.u32()?;
    let (row, column) = (values.u32()?, values.u32()?);
    let line_color = values.u8()?;
    values.skip(3)?;
    let mut scales = [0; 4];
    for scale in &mut scales {
        *scale = values.u16()?;
    }
    let window = values.u32()?;
    xml.start("sheetView");
    xml.flag("windowProtection", has(0), false);
    xml.flag("showFormulas", has(1), false);
    xml.flag("showGridLines", has(2), true);
    xml.flag("showRowColHeaders", has(3), true);
    xml.flag("showZeros", has(4), true);
    xml.flag("rightToLeft", has(5), false);
    xml.flag("tabSelected", has(6), false);
    xml.flag("showRuler", has(7), true);
    xml.flag("showOutlineSymbols", has(8), true);
    xml.flag("defaultGridColor", has(9), true);
    xml.flag("showWhiteSpace", !has(10), true);
    match kind {
        1 => xml.attribute("view", "pageBreakPreview"),
        2 => xml.attribute("view", "pageLayout"),
        _ => xml,
    };
    if (row, column) != (0, 0) {
        xml.attribute("topLeftCell", address(row, column));
    }
    if !has(9) {
        xml.attribute("colorId", line_color);
    }
    for (name, scale, default) in [
        ("zoomScale", scales[0], 100),
        ("zoomScaleNormal", scales[1], 0),
        ("zoomScaleSheetLayoutView", scales[2], 0),
        ("zoomScalePageLayoutView", scales[3], 0),
    ] {
        if scale != default && scale != 0 {
            xml.attribute(name, scale);
        }
    }
    xml.attribute("workbookViewId", window);
    Ok(())
}

/// Writes the sizes of rows and columns that have none, and gives the height.
fn default_format(xml: &mut Xml, mut values: Values<'_>) -> OmResult<u16> {
    let width = values.u32()?;
    let characters = values.u16()?;
    let height = values.u16()?;
    let flags = values.u16()?;
    let (rows, columns) = (values.u8()?, values.u8()?);
    xml.start("sheetFormatPr");
    if characters != 8 {
        xml.attribute("baseColWidth", characters);
    }
    if width != u32::MAX {
        xml.attribute("defaultColWidth", number(f64::from(width) / 256.0));
    }
    xml.attribute("defaultRowHeight", number(f64::from(height) / 20.0));
    for (bit, name) in ["customHeight", "zeroHeight", "thickTop", "thickBottom"]
        .into_iter()
        .enumerate()
    {
        xml.flag(name, flags >> bit & 1 != 0, false);
    }
    if rows != 0 {
        xml.attribute("outlineLevelRow", rows);
    }
    if columns != 0 {
        xml.attribute("outlineLevelCol", columns);
    }
    xml.end();
    Ok(height)
}

fn column(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let (first, last) = (values.u32()?, values.u32()?);
    let width = values.u32()?;
    let style = values.u32()?;
    let flags = values.u16()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    if first > last || last >= crate::records::COLUMNS {
        return Err(damaged("a column lies outside the worksheet"));
    }
    xml.start("col");
    xml.attribute("min", first + 1).attribute("max", last + 1);
    xml.attribute("width", number(f64::from(width) / 256.0));
    if style != 0 {
        xml.attribute("style", style);
    }
    xml.flag("hidden", has(0), false);
    xml.flag("bestFit", has(2), false);
    xml.flag("customWidth", has(1), false);
    xml.flag("phonetic", has(3), false);
    if flags >> 8 & 7 != 0 {
        xml.attribute("outlineLevel", flags >> 8 & 7);
    }
    xml.flag("collapsed", has(12), false).end();
    Ok(())
}

/// What the cells of a group have in common.
#[derive(Debug, Clone, Copy)]
enum Group {
    /// A formula that is written once, with its number.
    Shared(usize),
    /// An array formula, which only its first cell shows, or a table of what-if results.
    Array,
    /// A formula that has no text.
    Lost,
}

struct Cells<'a, 'b> {
    shared: &'a mut Shared<'b>,
    sheet: usize,
    sheet_name: &'a str,
    /// Shared and array formulas by the cells that their members name.
    groups: BTreeMap<(u32, u32), Group>,
    group_count: usize,
}

impl Cells<'_, '_> {
    fn write(
        &mut self,
        xml: &mut Xml,
        records: &[Record<'_>],
        default_height: u16,
    ) -> OmResult<()> {
        xml.start("sheetData");
        let mut row = None;
        let mut next_column = 0;
        let mut metadata = (None, None);
        for (index, record) in records.iter().enumerate() {
            let mut values = record.values();
            match record.kind {
                kind::ROW_HDR => {
                    let number = row_start(xml, values, row, default_height)?;
                    row = Some(number);
                    next_column = 0;
                }
                kind::CELL_META => metadata.0 = Some(values.i32()?),
                kind::VALUE_META => metadata.1 = Some(values.i32()?),
                kind::CELL_BLANK..=kind::FMLA_ERROR
                | kind::SHORT_BLANK..=kind::SHORT_ISST
                | kind::CELL_R_STRING => {
                    let row = row.ok_or_else(|| damaged("a cell stands before the first row"))?;
                    let is_short = matches!(record.kind, kind::SHORT_BLANK..=kind::SHORT_ISST);
                    let column = if is_short { next_column } else { values.u32()? };
                    if column < next_column || column >= crate::records::COLUMNS {
                        return Err(damaged("the cells of a row are not in their order"));
                    }
                    next_column = column + 1;
                    let style = values.u32()?;
                    xml.start("c").attribute("r", address(row, column));
                    if style & 0x00FF_FFFF != 0 {
                        xml.attribute("s", style & 0x00FF_FFFF);
                    }
                    let kind = if is_short {
                        record.kind - kind::SHORT_BLANK + kind::CELL_BLANK
                    } else {
                        record.kind
                    };
                    let group = records.get(index + 1);
                    let mut metadata = std::mem::take(&mut metadata);
                    if !self.shared.has_metadata {
                        metadata = (None, None);
                    }
                    let place = (row, column);
                    self.content(
                        xml,
                        kind,
                        values,
                        place,
                        group,
                        metadata,
                        style >> 24 & 1 != 0,
                    )?;
                    xml.end();
                }
                // These belong to the cell before them, which has looked at them.
                kind::SHR_FMLA | kind::ARR_FMLA | kind::TABLE => {}
                other => self.shared.report.leave_out_kind(self.sheet_name, other),
            }
        }
        if row.is_some() {
            xml.end();
        }
        xml.end();
        Ok(())
    }

    #[expect(clippy::too_many_arguments)]
    fn content(
        &mut self,
        xml: &mut Xml,
        kind: u16,
        mut values: Values<'_>,
        place: (u32, u32),
        group: Option<&Record<'_>>,
        (cell_metadata, value_metadata): (Option<i32>, Option<i32>),
        shows_phonetic: bool,
    ) -> OmResult<()> {
        let kind_attribute = |xml: &mut Xml, kind: Option<&str>| {
            xml.optional("t", kind);
            xml.optional("cm", cell_metadata)
                .optional("vm", value_metadata);
            xml.flag("ph", shows_phonetic, false);
        };
        let is_formula = matches!(kind, kind::FMLA_STRING..=kind::FMLA_ERROR);
        let mut value = match kind {
            kind::CELL_BLANK => {
                kind_attribute(xml, None);
                return Ok(());
            }
            kind::CELL_RK => {
                kind_attribute(xml, None);
                number(short_number(values.u32()?))
            }
            kind::CELL_REAL | kind::FMLA_NUM => {
                let value = values.f64()?;
                // Some programs write what is no number, which the XML format cannot say.
                let is_number = value.is_finite();
                kind_attribute(xml, (!is_number).then_some("e"));
                if is_number {
                    number(value)
                } else {
                    "#NUM!".to_string()
                }
            }
            kind::CELL_BOOL | kind::FMLA_BOOL => {
                kind_attribute(xml, Some("b"));
                u8::from(values.u8()? != 0).to_string()
            }
            kind::CELL_ERROR | kind::FMLA_ERROR => {
                kind_attribute(xml, Some("e"));
                let code = values.u8()?;
                let text = error_text(code);
                let text = text.ok_or_else(|| damaged("a cell has an unknown error"))?;
                text.to_string()
            }
            kind::CELL_ISST => {
                kind_attribute(xml, Some("s"));
                let index = values.u32()?;
                if index as usize >= self.shared.strings.count() {
                    return Err(damaged("a cell has a text that does not exist"));
                }
                index.to_string()
            }
            kind::CELL_ST => {
                kind_attribute(xml, Some("s"));
                self.shared.strings.add(&values.text()?).to_string()
            }
            kind::CELL_R_STRING => {
                kind_attribute(xml, Some("s"));
                let fonts = &self.shared.fonts;
                let index = self.shared.strings.add_rich(&mut values, fonts)?;
                index.to_string()
            }
            _ => {
                kind_attribute(xml, Some("str"));
                xstring(&values.text()?)
            }
        };
        if is_formula {
            let always = values.u16()? & 2 != 0;
            let tokens = Tokens::read(&mut values)?;
            self.formula(xml, tokens, always, place, group)?;
        }
        // Excel leaves out the value of a formula that gives an empty text.
        if value.is_empty() {
            xml.start("v").end();
        } else {
            let value = std::mem::take(&mut value);
            xml.start("v").text(&value).end();
        }
        Ok(())
    }

    fn formula(
        &mut self,
        xml: &mut Xml,
        tokens: Tokens<'_>,
        always: bool,
        (row, column): (u32, u32),
        group: Option<&Record<'_>>,
    ) -> OmResult<()> {
        let place = Place {
            sheet: Some(self.sheet),
            row,
            column,
            ..Place::default()
        };
        let Some(first) = tokens.shared_with() else {
            if let Some(text) = self.text(tokens, place) {
                xml.start("f").flag("ca", always, false).text(&text).end();
            }
            return Ok(());
        };
        let group = match group.map(|record| (record.kind, record.values())) {
            Some((kind::SHR_FMLA, mut values)) => {
                let range = values.range()?;
                let text = self.text(Tokens::read(&mut values)?, place);
                let number = self.group_count;
                if let Some(text) = &text {
                    xml.start("f").attribute("t", "shared");
                    xml.attribute("ref", range).attribute("si", number);
                    xml.flag("ca", always, false).text(text).end();
                    self.group_count += 1;
                }
                text.map_or(Group::Lost, |_| Group::Shared(number))
            }
            Some((kind::ARR_FMLA, mut values)) => {
                let range = values.range()?;
                let always = values.u8()? & 1 != 0;
                let text = self.text(Tokens::read(&mut values)?, place);
                if let Some(text) = &text {
                    xml.start("f").attribute("t", "array");
                    xml.attribute("ref", range);
                    xml.flag("ca", always, false).text(text).end();
                }
                text.map_or(Group::Lost, |_| Group::Array)
            }
            Some((kind::TABLE, values)) => {
                data_table(xml, values)?;
                Group::Array
            }
            _ => {
                match self.groups.get(&first) {
                    Some(Group::Shared(number)) => {
                        xml.start("f").attribute("t", "shared");
                        xml.attribute("si", number);
                        xml.flag("ca", always, false).end();
                    }
                    Some(Group::Array | Group::Lost) => {}
                    None => self.leave_out((row, column), "its shared formula is missing"),
                }
                return Ok(());
            }
        };
        self.groups.insert(first, group);
        Ok(())
    }

    fn text(&mut self, tokens: Tokens<'_>, place: Place) -> Option<String> {
        match formula_text(tokens, self.shared.references, place) {
            Ok(text) => Some(text),
            Err(why) => {
                self.leave_out((place.row, place.column), &why.0);
                None
            }
        }
    }

    fn leave_out(&mut self, (row, column): (u32, u32), why: &str) {
        self.shared.report.leave_out(format!(
            "the formula of {}!{}: {why}",
            self.sheet_name,
            address(row, column)
        ));
    }
}

/// Starts a row after the one before it, and gives its number.
fn row_start(
    xml: &mut Xml,
    mut values: Values<'_>,
    previous: Option<u32>,
    default_height: u16,
) -> OmResult<u32> {
    let row = values.u32()?;
    let style = values.u32()?;
    let height = values.u16()?;
    let bytes = values.take(3)?;
    if row >= crate::records::ROWS || previous.is_some_and(|previous| previous >= row) {
        return Err(damaged("the rows are not in their order"));
    }
    if previous.is_some() {
        xml.end();
    }
    let has = |bit: u32| bytes[1] >> bit & 1 != 0;
    xml.start("row").attribute("r", row + 1);
    if has(6) {
        xml.attribute("s", style).attribute("customFormat", 1);
    }
    if has(5) || height != default_height {
        xml.attribute("ht", number(f64::from(height) / 20.0));
    }
    xml.flag("hidden", has(4), false);
    xml.flag("customHeight", has(5), false);
    if bytes[1] & 7 != 0 {
        xml.attribute("outlineLevel", bytes[1] & 7);
    }
    xml.flag("collapsed", has(3), false);
    xml.flag("thickTop", bytes[0] & 1 != 0, false);
    xml.flag("thickBot", bytes[0] & 2 != 0, false);
    xml.flag("ph", bytes[2] & 1 != 0, false);
    Ok(row)
}

fn data_table(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let range = values.range()?;
    let first = (values.u32()?, values.u32()?);
    let second = (values.u32()?, values.u32()?);
    let flags = values.u8()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    xml.start("f").attribute("t", "dataTable");
    xml.attribute("ref", range);
    xml.flag("dt2D", has(1), false);
    xml.flag("dtr", has(0), false);
    xml.flag("del1", has(2), false);
    xml.flag("del2", has(3), false);
    if !has(2) {
        xml.attribute("r1", address(first.0, first.1));
    }
    if has(1) && !has(3) {
        xml.attribute("r2", address(second.0, second.1));
    }
    xml.flag("ca", has(4), false).end();
    Ok(())
}

fn protection(
    xml: &mut Xml,
    mut values: Values<'_>,
    password: Option<&Record<'_>>,
) -> OmResult<()> {
    let verifier = values.u16()?;
    if values.u32()? == 0 {
        return Ok(());
    }
    xml.start("sheetProtection");
    if let Some(record) = password {
        let mut values = record.values();
        let spins = values.u32()?;
        values.skip(16 * 4)?;
        PasswordHash::read(&mut values)?.write(xml, "", spins);
    } else if verifier != 0 {
        xml.attribute("password", format!("{verifier:04X}"));
    }
    xml.attribute("sheet", 1);
    // The record says what is allowed, and the attributes say what is not.
    for (name, default) in [
        ("objects", false),
        ("scenarios", false),
        ("formatCells", true),
        ("formatColumns", true),
        ("formatRows", true),
        ("insertColumns", true),
        ("insertRows", true),
        ("insertHyperlinks", true),
        ("deleteColumns", true),
        ("deleteRows", true),
        ("selectLockedCells", false),
        ("sort", true),
        ("autoFilter", true),
        ("pivotTables", true),
        ("selectUnlockedCells", false),
    ] {
        xml.flag(name, values.u32()? == 0, default);
    }
    xml.end();
    Ok(())
}

fn hyperlink(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let range = values.range()?;
    let id = values.optional_text()?;
    let (location, tip) = (values.text()?, values.text()?);
    let display = values.text()?;
    xml.start("hyperlink").attribute("ref", range);
    xml.optional("r:id", id.filter(|id| !id.is_empty()));
    for (name, text) in [
        ("location", location),
        ("tooltip", tip),
        ("display", display),
    ] {
        if !text.is_empty() {
            xml.attribute(name, xstring(&text));
        }
    }
    xml.end();
    Ok(())
}

fn print_options(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let flags = values.u16()? & 0xF;
    if flags != 0 {
        xml.start("printOptions");
        for (bit, name) in [
            "horizontalCentered",
            "verticalCentered",
            "headings",
            "gridLines",
        ]
        .into_iter()
        .enumerate()
        {
            xml.flag(name, flags >> bit & 1 != 0, false);
        }
        xml.end();
    }
    Ok(())
}

pub(super) fn margins(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    xml.start("pageMargins");
    for side in ["left", "right", "top", "bottom", "header", "footer"] {
        xml.attribute(side, number(values.f64()?));
    }
    xml.end();
    Ok(())
}

fn page_setup(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let (paper, scale) = (values.u32()?, values.u32()?);
    let resolution = (values.u32()?, values.u32()?);
    let (copies, first_page) = (values.u32()?, values.i32()?);
    let (width, height) = (values.u32()?, values.u32()?);
    let flags = values.u16()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    let settings = values.optional_text()?;
    xml.start("pageSetup");
    for (name, value, default) in [("paperSize", paper, 1), ("scale", scale, 100)] {
        if value != default && value != 0 {
            xml.attribute(name, value);
        }
    }
    if has(7) {
        xml.attribute("firstPageNumber", first_page.cast_unsigned());
    }
    for (name, value) in [("fitToWidth", width), ("fitToHeight", height)] {
        if value != 1 {
            xml.attribute(name, value);
        }
    }
    if has(0) {
        xml.attribute("pageOrder", "overThenDown");
    }
    if !has(6) {
        let orientation = if has(1) { "landscape" } else { "portrait" };
        xml.attribute("orientation", orientation);
    }
    xml.flag("blackAndWhite", has(3), false);
    xml.flag("draft", has(4), false);
    if has(5) {
        xml.attribute("cellComments", if has(8) { "atEnd" } else { "asDisplayed" });
    }
    xml.flag("useFirstPageNumber", has(7), false);
    match flags >> 9 & 3 {
        1 => xml.attribute("errors", "blank"),
        2 => xml.attribute("errors", "dash"),
        3 => xml.attribute("errors", "NA"),
        _ => xml,
    };
    resolutions(xml, resolution);
    if copies > 1 {
        xml.attribute("copies", copies);
    }
    xml.optional("r:id", settings).end();
    Ok(())
}

/// Writes how finely a printer prints. Values below zero name a quality instead.
pub(super) fn resolutions(xml: &mut Xml, (horizontal, vertical): (u32, u32)) {
    for (name, value) in [("horizontalDpi", horizontal), ("verticalDpi", vertical)] {
        if value != 600 {
            xml.attribute(name, value);
        }
    }
}

pub(super) fn header_footer(xml: &mut Xml, mut values: Values<'_>) -> OmResult<()> {
    let flags = values.u16()?;
    let has = |bit: u32| flags >> bit & 1 != 0;
    let mut texts = Vec::new();
    for name in [
        "oddHeader",
        "oddFooter",
        "evenHeader",
        "evenFooter",
        "firstHeader",
        "firstFooter",
    ] {
        if let Some(text) = values.optional_text()? {
            texts.push((name, text));
        }
    }
    if texts.is_empty() && flags & 0xF == 0xC {
        return Ok(());
    }
    xml.start("headerFooter");
    xml.flag("differentOddEven", has(0), false);
    xml.flag("differentFirst", has(1), false);
    xml.flag("scaleWithDoc", has(2), true);
    xml.flag("alignWithMargins", has(3), true);
    for (name, text) in texts {
        xml.element(name, &xstring(&text));
    }
    xml.end();
    Ok(())
}

fn breaks(xml: &mut Xml, name: &'static str, records: &[Record<'_>]) -> OmResult<()> {
    let mut manual = 0;
    let mut list = Xml::piece();
    for record in records {
        let mut values = record.values();
        let (id, first, last) = (values.u32()?, values.u32()?, values.u32()?);
        let (is_manual, is_pivot) = (values.u32()? != 0, values.u32()? != 0);
        manual += usize::from(is_manual);
        list.start("brk").attribute("id", id);
        if first != 0 {
            list.attribute("min", first);
        }
        list.attribute("max", last);
        list.flag("man", is_manual, false);
        list.flag("pt", is_pivot, false).end();
    }
    if !records.is_empty() {
        xml.start(name).attribute("count", records.len());
        xml.attribute("manualBreakCount", manual);
        xml.insert(list).end();
    }
    Ok(())
}

fn ignored_errors(xml: &mut Xml, records: &[Record<'_>]) -> OmResult<()> {
    xml.start("ignoredErrors");
    for record in records {
        if record.kind != kind::CELL_IGNORE_EC {
            continue;
        }
        let mut values = record.values();
        let flags = values.u32()?;
        let ranges: Vec<Range> = values.ranges()?;
        xml.start("ignoredError");
        xml.attribute("sqref", addresses(&ranges));
        for (bit, name) in [
            "evalError",
            "emptyCellReference",
            "numberStoredAsText",
            "formulaRange",
            "formula",
            "twoDigitTextYear",
            "unlockedFormula",
            "listDataValidation",
            "calculatedColumn",
        ]
        .into_iter()
        .enumerate()
        {
            xml.flag(name, flags >> bit & 1 != 0, false);
        }
        xml.end();
    }
    xml.end();
    Ok(())
}
