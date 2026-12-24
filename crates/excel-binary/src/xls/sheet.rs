//! A worksheet, a macro sheet, or a dialog: what is not in its cells, and in which order the new
//! format has it.

use super::art::Shape;
use super::build::{Bytes, Package, Records};
use super::cells::Cells;
use super::colors::Look;
use super::drawn::{Art, Drawn};
use super::embedded::Companions;
use super::filters::Filters;
use super::formula::{OLD_COLUMNS, OLD_ROWS, Place, Scope, Widened, whole, widen};
use super::globals::{Calculation, Globals};
use super::hyperlinks::Hyperlinks;
use super::objects::Tokens;
use super::page::Page;
use super::pivots::{Caches, Tables};
use super::rules::Rules;
use super::sizes::Sizes;
use super::stream::{Biff, Pieces, Substream};
use super::styles::{AUTOMATIC, Color, Styles, indexed, rule_color};
use super::{Report, kind};
use crate::formula::{self, References, formula_text};
use crate::records::{COLUMNS, ROWS, Range, damaged};
use crate::xlsb::kind as new;
use office_common::OmResult;
use std::collections::BTreeMap;

/// What sheets need to know, and where they put what stands elsewhere.
pub(super) struct Context<'a> {
    pub globals: &'a Globals,
    pub scope: &'a Scope,
    pub references: &'a References,
    pub art: &'a mut Art,
    pub companions: &'a Companions,
    pub styles: &'a mut Styles,
    pub caches: &'a mut Caches,
    /// How many texts the cells of the workbook share.
    pub text_count: usize,
    pub package: &'a mut Package,
    /// The part of the sheet.
    pub part: usize,
    /// The numbers of the sheet in the old and in the new workbook.
    pub old_number: usize,
    pub number: usize,
    pub name: &'a str,
    pub report: &'a mut Report,
}

impl Context<'_> {
    /// How a shape looks, with what it leaves to the workbook.
    pub fn look<'s>(&'s self, shape: &'s Shape) -> Look<'s> {
        Look {
            properties: &shape.properties,
            defaults: &self.art.group().defaults,
            palette: self.styles.palette(),
        }
    }

    /// The part with a picture, by the number that shapes give it.
    pub fn picture(&mut self, number: u32) -> Option<usize> {
        let (pictures, media) = self.art.store();
        pictures.part(number, media, self.package)
    }

    /// The tokens of a formula of an object, in the new format.
    pub fn widened(&self, tokens: &Tokens) -> Option<Widened> {
        widen(tokens, &[], Place::Name, self.scope).ok()
    }

    /// The text of a formula of an object.
    pub fn formula(&self, tokens: &Tokens) -> Option<String> {
        let widened = self.widened(tokens)?;
        let tokens = formula::Tokens {
            tokens: &widened.tokens,
            extra: &widened.extra,
        };
        formula_text(tokens, self.references, formula::Place::default()).ok()
    }

    /// The name of a macro, which stands after the number of its workbook.
    pub fn macro_name(&self, tokens: &Tokens) -> Option<String> {
        let name = self.formula(tokens)?;
        Some(if name.starts_with('[') || name.starts_with("'[") {
            name
        } else {
            format!("[0]!{name}")
        })
    }
}

/// A range that must lie in the worksheet.
fn checked(rows: (u16, u16), columns: (u16, u16)) -> OmResult<Range> {
    let range = Range::try_new(
        rows.0.into(),
        rows.1.into(),
        columns.0.into(),
        columns.1.into(),
    );
    range
        .filter(|range| range.last_column < OLD_COLUMNS)
        .ok_or_else(|| damaged("a range lies outside the worksheet"))
}

/// A range whose columns have two bytes (`Ref8`).
pub(super) fn range(values: &mut Pieces<'_>) -> OmResult<Range> {
    let rows = (values.u16()?, values.u16()?);
    checked(rows, (values.u16()?, values.u16()?))
}

/// A range whose columns have one byte (`RefU`).
pub(super) fn small_range(values: &mut Pieces<'_>) -> OmResult<Range> {
    let rows = (values.u16()?, values.u16()?);
    checked(rows, (values.u8()?.into(), values.u8()?.into()))
}

/// Ranges after their number (`SqRef`). Those over a whole old worksheet reach over a new one.
pub(super) fn ranges(values: &mut Pieces<'_>) -> OmResult<Vec<Range>> {
    let count = values.u16()?;
    (0..count).map(|_| range(values).map(widened)).collect()
}

/// The range in a worksheet that is larger now.
pub(super) fn widened(range: Range) -> Range {
    let (first_row, last_row) = whole(range.first_row, range.last_row, OLD_ROWS, ROWS);
    let columns = (range.first_column, range.last_column);
    let (first_column, last_column) = whole(columns.0, columns.1, OLD_COLUMNS, COLUMNS);
    Range {
        first_row,
        last_row,
        first_column,
        last_column,
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
struct Column {
    width: u16,
    format: u16,
    flags: u16,
}

/// A window that shows the sheet.
struct View {
    flags: u16,
    top_left: (u16, u16),
    line_color: u16,
    /// The current scale, and those of the normal view, the page breaks, and the pages.
    scales: [u16; 4],
    pages: u16,
    pane: Option<Bytes>,
    selections: Vec<Selection>,
}

struct Selection {
    pane: u8,
    cell: (u32, u32),
    active: usize,
    ranges: Vec<Range>,
}

pub(super) struct Properties {
    /// As in the record `WsBool`.
    flags: u16,
    pub color: Color,
    synchronized: Option<(u16, u16)>,
    pub code_name: String,
    computes_rules: bool,
    is_published: bool,
}

#[derive(Default)]
pub(super) struct Protection {
    pub is_locked: bool,
    pub are_objects_locked: bool,
    are_scenarios_locked: bool,
    pub verifier: u16,
    /// What is allowed, by the order in the new format.
    allowed: Option<u32>,
}

#[derive(Default)]
struct Sheet {
    cells: Cells,
    used: Option<Range>,
    columns: Vec<Option<Column>>,
    /// In 1/256 of a character, and in characters.
    default_width: (Option<u16>, Option<u16>),
    /// The height and its flags.
    default_height: Option<(u16, u16)>,
    levels: [u16; 2],
    views: Vec<View>,
    properties: Properties,
    protection: Protection,
    protected_ranges: Records,
    ignored_errors: Records,
    merged: Vec<Range>,
    /// The font and the flags of texts that say how others are read aloud, and where they show.
    phonetic: Option<(u16, u16, Vec<Range>)>,
    scenarios: Option<(Bytes, Vec<Records>)>,
    is_filtered: bool,
}

impl Default for Properties {
    fn default() -> Self {
        Self {
            flags: 0x04C1,
            color: AUTOMATIC,
            synchronized: None,
            code_name: String::new(),
            computes_rules: true,
            is_published: true,
        }
    }
}

/// The records of a sheet without those of the views that users have saved.
pub(super) fn without_custom_views<'a, 'b>(
    records: &'b [Biff<'a>],
    report: &mut Report,
) -> Vec<&'b Biff<'a>> {
    let mut is_inside = false;
    let mut list = Vec::with_capacity(records.len());
    for record in records {
        match record.kind {
            kind::USER_S_VIEW_BEGIN => {
                is_inside = true;
                report.leave_out("custom views");
            }
            kind::USER_S_VIEW_END => is_inside = false,
            _ if is_inside => {}
            _ => list.push(record),
        }
    }
    list
}

/// Translates a sheet and gives how it says that formulas are calculated.
pub(super) fn sheet(
    stream: &Substream<'_>,
    context: &mut Context<'_>,
) -> OmResult<(Records, Calculation)> {
    let records = without_custom_views(&stream.records, context.report);
    let mut sheet = Sheet::default();
    let mut page = Page::default();
    let mut links = Hyperlinks::default();
    let mut rules = Rules::default();
    let mut filters = Filters::default();
    let mut drawn = Drawn::default();
    let mut calculation = Calculation::default();
    let mut tables = Tables::default();
    for record in records {
        if tables.take(record) {
            continue;
        }
        let taken = sheet
            .cells
            .take(record)
            .and_then(|taken| Ok(taken || calculation.take(record)?))
            .and_then(|taken| Ok(taken || page.take(record)?))
            .and_then(|taken| Ok(taken || links.take(record, context.report)?))
            .and_then(|taken| Ok(taken || rules.take(record, context)?))
            .and_then(|taken| Ok(taken || filters.take(record, context)?))
            .and_then(|taken| Ok(taken || drawn.take(record, context.report)?))
            .and_then(|taken| Ok(taken || sheet.take(record, context)?));
        match taken {
            Ok(true) => {}
            Ok(false) => leave_out(record.kind, context.report),
            // One record that is damaged should not cost all others.
            Err(_) => {
                let what = format!("a damaged record of the kind {:04X}", record.kind);
                context
                    .report
                    .leave_out(format!("{what} in {}", context.name));
            }
        }
        if record.kind == kind::OBJ {
            // A chart follows the object that shows it.
            let mut charts = stream.charts.iter();
            let chart = charts.find(|(place, _)| {
                let before = place
                    .checked_sub(1)
                    .and_then(|place| stream.records.get(place));
                before.is_some_and(|before| std::ptr::eq(before, record))
            });
            drawn.add_chart(chart.map(|(_, chart)| chart));
        }
    }

    let heights = sheet.cells.heights();
    let mut out = Records::default();
    out.mark(new::BEGIN_SHEET);
    sheet.write_start(&mut out, context);
    filters.write(&mut out, context);
    sheet.write_middle(&mut out, context);
    rules.write(&mut out, context.report);
    links.write(&mut out, context);
    page.write(&mut out, context);
    if !sheet.ignored_errors.is_empty() {
        out.mark(new::BEGIN_CELL_IGNORE_ECS);
        out.append(std::mem::take(&mut sheet.ignored_errors));
        out.mark(new::END_CELL_IGNORE_ECS);
    }
    drawn.write(&mut out, &stream.drawing, || sheet.sizes(heights), context);
    out.mark(new::END_SHEET);
    tables.write(context);
    Ok((out, calculation))
}

/// Says what a record is about that has no counterpart yet.
fn leave_out(kind: u16, report: &mut Report) {
    let what = match kind {
        // What only helps to read the file faster, or says again what other records say.
        kind::INDEX
        | kind::DB_CELL
        | kind::GRID_SET
        | kind::COUNTRY
        | kind::INTL
        | kind::WINDOW1
        | kind::CODE_PAGE
        | kind::ENT_EX_U2
        | kind::DROP_DOWN_OBJ_IDS
        | kind::MSO_DRAWING_SELECTION
        | kind::SX_ADDL
        | kind::QSI_SX_TAG
        | kind::SX_VIEW_EX9
        | kind::EXTERN_SHEET
        | kind::WIN_PROTECT => return,
        // What dialogs remember.
        kind::SORT | kind::D_CON_REF => return,
        // Excel writes these, but the specification does not know them.
        0x0000 | 0x0016 | 0x0034 | 0x0094 | 0x00AB | 0x08C8..=0x08CB | 0x08D6 => return,
        kind::SX_VIEW
        | kind::SXVD
        | kind::SXVI
        | kind::SXVD_EX
        | kind::SX_IVD
        | kind::SXDI
        | kind::SXLI
        | kind::SX_EX
        | kind::SXPI
        | kind::SX_RULE
        | kind::SX_FORMAT
        | kind::SX_DXF
        | kind::SX_FILT
        | kind::SX_ITM
        | kind::SX_SELECT => crate::xlsb::PIVOT_TABLES.to_string(),
        kind::QSI
        | kind::QSIR
        | kind::QSIF
        | kind::DB_OR_PARAM_QRY
        | kind::DB_QUERY_EXT
        | kind::EXT_STRING
        | kind::OLE_DB_CONN
        | kind::TXT_QRY
        | kind::SX_STRING => "query tables".to_string(),
        kind::FEAT_HDR11 | kind::FEATURE11 | kind::FEATURE12 | kind::LIST12 => {
            "tables, whose cells stay as they are".to_string()
        }
        kind::CELL_WATCH => "watched cells".to_string(),
        kind::D_CON => "what a sheet consolidates".to_string(),
        other => format!("records of the kind {other:04X} in sheets"),
    };
    report.leave_out(what);
}

impl Calculation {
    fn take(&mut self, record: &Biff<'_>) -> OmResult<bool> {
        let mut values = record.pieces();
        match record.kind {
            kind::CALC_MODE => self.mode = values.u16()?,
            kind::CALC_COUNT => self.iterations = values.u16()?,
            kind::CALC_REF_MODE => self.has_letters = values.u16()? != 0,
            kind::CALC_ITER => self.iterates = values.u16()? != 0,
            kind::CALC_DELTA => self.change = values.f64()?,
            kind::CALC_SAVE_RECALC => self.saves_calculated = values.u16()? != 0,
            kind::UNCALCED => self.is_uncalculated = true,
            _ => return Ok(false),
        }
        Ok(true)
    }
}

impl Sheet {
    fn take(&mut self, record: &Biff<'_>, context: &mut Context<'_>) -> OmResult<bool> {
        let mut values = record.pieces();
        match record.kind {
            kind::DIMENSIONS => {
                let rows = (values.u32()?, values.u32()?);
                let columns = (u32::from(values.u16()?), u32::from(values.u16()?));
                // The last row and the last column are those after the cells.
                let last = (rows.1.saturating_sub(1), columns.1.saturating_sub(1));
                self.used = Range::try_new(rows.0, last.0, columns.0, last.1);
            }
            kind::WS_BOOL => self.properties.flags = values.u16()?,
            kind::CODE_NAME => self.properties.code_name = values.text()?,
            kind::SYNC => {
                self.properties.synchronized = Some((values.u16()?, values.u16()?));
            }
            kind::SHEET_EXT => self.properties.extend(values)?,
            kind::COL_INFO => {
                let (first, last) = (values.u16()?, values.u16()?);
                let column = Column {
                    width: values.u16()?,
                    format: values.u16()?,
                    flags: values.u16()?,
                };
                self.columns.resize(OLD_COLUMNS as usize, None);
                for place in first..=last.min(255) {
                    self.columns[usize::from(place)] = Some(column);
                }
            }
            kind::DX_G_COL => self.default_width.0 = Some(values.u16()?),
            kind::DEF_COL_WIDTH => self.default_width.1 = Some(values.u16()?),
            kind::DEFAULT_ROW_HEIGHT => {
                let flags = values.u16()?;
                self.default_height = Some((values.u16()?, flags));
            }
            kind::GUTS => {
                values.skip(4)?;
                self.levels = [values.u16()?, values.u16()?];
            }
            kind::WINDOW2 => self.views.push(View::read(values)?),
            kind::PLV | kind::SCL | kind::PANE | kind::SELECTION => {
                if let Some(view) = self.views.last_mut() {
                    view.read_more(record.kind, values)?;
                }
            }
            kind::PROTECT => self.protection.is_locked = values.u16()? != 0,
            kind::OBJ_PROTECT => self.protection.are_objects_locked = values.u16()? != 0,
            kind::SCENARIO_PROTECT => {
                self.protection.are_scenarios_locked = values.u16()? != 0;
            }
            kind::PASSWORD => self.protection.verifier = values.u16()?,
            kind::FEAT_HDR => {
                values.skip(12)?;
                let feature = values.u16()?;
                values.skip(1)?;
                let has_more = values.u32()? != 0;
                if feature == 2 && has_more {
                    self.protection.allowed = Some(values.u32()?);
                }
            }
            kind::FEAT => self.feature(values, context.report)?,
            kind::MERGE_CELLS => {
                let count = values.u16()?;
                for _ in 0..count {
                    self.merged.push(range(&mut values)?);
                }
            }
            kind::PHONETIC_INFO => {
                let (font, flags) = (values.u16()?, values.u16()?);
                let shown = ranges(&mut values).unwrap_or_default();
                self.phonetic = Some((font, flags, shown));
            }
            kind::SCEN_MAN => {
                values.skip(2)?;
                let (current, shown) = (values.u16()?, values.u16()?);
                let results = ranges(&mut values).unwrap_or_default();
                let data = Bytes::default().u16(current).u16(shown);
                self.scenarios = Some((data.ranges(&results), Vec::new()));
            }
            kind::SCENARIO => {
                let scenario = scenario(values)?;
                if let Some((_, list)) = &mut self.scenarios {
                    list.push(scenario);
                }
            }
            kind::FILTER_MODE => self.is_filtered = true,
            _ => return Ok(false),
        }
        Ok(true)
    }

    /// Reads what belongs to ranges: who can edit them, and what is no error in them.
    fn feature(&mut self, mut values: Pieces<'_>, report: &mut Report) -> OmResult<()> {
        values.skip(12)?;
        let feature = values.u16()?;
        values.skip(5)?;
        let count = values.u16()?;
        values.skip(6)?;
        let ranges = (0..count).map(|_| range(&mut values).map(widened));
        let ranges = ranges.collect::<OmResult<Vec<_>>>()?;
        match feature {
            2 => {
                let has_users = values.u32()? & 1;
                let verifier = values.u32()?;
                let title = values.text()?;
                let data = Bytes::default().bytes(&verifier.to_le_bytes()[..2]);
                let data = data.ranges(&ranges).text(&title).u32(has_users);
                self.protected_ranges.add(new::RANGE_PROTECTION, &data);
            }
            3 => {
                let data = Bytes::default().u32(values.u32()?).ranges(&ranges);
                self.ignored_errors.add(new::CELL_IGNORE_EC, &data);
            }
            4 => report.leave_out("smart tags"),
            other => report.leave_out(format!("a feature {other} of ranges")),
        }
        Ok(())
    }

    /// Everything up to what protects the cells.
    fn write_start(&mut self, out: &mut Records, context: &mut Context<'_>) {
        let is_filtered = self.is_filtered;
        out.add(new::WS_PROP, &self.properties.bytes(is_filtered));
        let used = self.used.or_else(|| self.cells.used_range());
        if let Some(used) = used {
            out.add(new::WS_DIM, &Bytes::default().range(used));
        }
        self.write_views(out, context);

        let (height, height_flags) = self.default_height.unwrap_or((255, 0));
        let width = self.default_width.0.map_or(u32::MAX, u32::from);
        let characters = self.default_width.1.unwrap_or(8);
        let [rows, columns] = self.levels.map(|count| {
            let level = count.saturating_sub(1).min(7);
            level.to_le_bytes()[0]
        });
        let data = Bytes::default().u32(width).u16(characters).u16(height);
        let data = data.u16(height_flags & 0xF).u8(rows).u8(columns);
        out.add(new::WS_FMT_INFO, &data);
        self.write_columns(out, context);

        let shown = self.phonetic.as_ref().map(|(_, _, shown)| shown.clone());
        let cells = std::mem::take(&mut self.cells);
        let cells = cells.write(height, &shown.unwrap_or_default(), context);
        out.mark(new::BEGIN_SHEET_DATA).append(cells);
        out.mark(new::END_SHEET_DATA);
        self.protection.write(out);
        out.append(std::mem::take(&mut self.protected_ranges));
        if let Some((manager, scenarios)) = self.scenarios.take()
            && !scenarios.is_empty()
        {
            out.add(new::BEGIN_SCEN_MAN, &manager);
            for scenario in scenarios {
                out.append(scenario);
            }
            out.mark(new::END_SCEN_MAN);
        }
    }

    /// What stands between the filter and the rules.
    fn write_middle(&mut self, out: &mut Records, context: &Context<'_>) {
        let merged = std::mem::take(&mut self.merged).into_iter();
        let merged = merged.filter(|range| {
            (range.first_row, range.first_column) != (range.last_row, range.last_column)
        });
        let merged = merged.collect::<Vec<_>>();
        if !merged.is_empty() {
            out.mark(new::BEGIN_MERGE_CELLS);
            for range in merged {
                out.add(new::MERGE_CELL, &Bytes::default().range(range));
            }
            out.mark(new::END_MERGE_CELLS);
        }
        if let Some((font, flags, _)) = &self.phonetic {
            let data = Bytes::default().u16(context.styles.font(*font));
            let data = data.u32(flags & 3).u32(flags >> 2 & 3);
            out.add(new::PHONETIC_INFO, &data);
        }
    }

    fn write_views(&self, out: &mut Records, context: &Context<'_>) {
        // Views name the windows of the workbook, which has at least one.
        let count = context.globals.window_count().max(1);
        let views = self.views.iter().take(count).enumerate();
        if self.views.is_empty() {
            return;
        }
        out.mark(new::BEGIN_WS_VIEWS);
        for (window, view) in views {
            out.add(new::BEGIN_WS_VIEW, &view.bytes(window));
            if let Some(pane) = &view.pane {
                out.add(new::PANE, pane);
            }
            for selection in &view.selections {
                out.add(new::SEL, &selection.bytes());
            }
            out.mark(new::END_WS_VIEW);
        }
        out.mark(new::END_WS_VIEWS);
    }

    fn write_columns(&self, out: &mut Records, context: &mut Context<'_>) {
        if self.columns.iter().all(Option::is_none) {
            return;
        }
        out.mark(new::BEGIN_COL_INFOS);
        let mut first = 0;
        for same in self.columns.chunk_by(|left, right| left == right) {
            let last = first + same.len() - 1;
            if let Some(column) = same[0] {
                let style = context.styles.cell_format(column.format & 0x0FFF);
                let data = Bytes::default().count(first).count(last);
                let data = data.u32(column.width).u32(style);
                out.add(new::COL_INFO, &data.u16(column.flags & 0x170F));
            }
            first = last + 1;
        }
        out.mark(new::END_COL_INFOS);
    }

    /// How large columns and rows are where a character of the usual font has seven pixels.
    fn sizes(&self, heights: BTreeMap<u32, u32>) -> Sizes {
        let default = match self.default_width {
            (Some(width), _) => u32::from(width),
            (None, characters) => {
                // Excel makes the width with its margins a multiple of eight pixels.
                let pixels = u32::from(characters.unwrap_or(8)) * 7 + 5;
                pixels.div_ceil(8) * 8 * 256 / 7
            }
        };
        let width = |column: usize| match self.columns.get(column) {
            Some(Some(column)) if column.flags & 1 != 0 => 0,
            Some(Some(column)) => u32::from(column.width),
            _ => default,
        };
        let widths = (0..OLD_COLUMNS as usize).map(|column| (width(column) * 7 + 128) / 256);
        let height = self.default_height.map_or(255, |(height, _)| height);
        Sizes {
            widths: widths.collect(),
            heights,
            height: u32::from(height) / 15,
        }
    }
}

impl Properties {
    pub fn extend(&mut self, mut values: Pieces<'_>) -> OmResult<()> {
        values.skip(12)?;
        let size = values.u32()?;
        let index = values.u32()? & 0x7F;
        if (0x08..0x40).contains(&index) {
            self.color = indexed(u16::try_from(index).expect("seven bits"));
        }
        if size == 0x28 {
            let flags = values.u32()?;
            self.computes_rules = flags >> 7 & 1 != 0;
            self.is_published = flags >> 8 & 1 == 0;
            // An earlier version can have given the tab another color since.
            if flags & 0x7F == index
                && let Some(color) = rule_color(&mut values)?
            {
                self.color = color;
            }
        }
        Ok(())
    }

    fn bytes(&self, is_filtered: bool) -> Bytes {
        let flags = u32::from(self.flags & 0xF5E1)
            | u32::from(self.is_published) << 3
            | u32::from(is_filtered) << 16
            | u32::from(self.computes_rules) << 17;
        let data = Bytes::default().bytes(&flags.to_le_bytes()[..3]);
        let (row, column) = match self.synchronized {
            Some((row, column)) => (u32::from(row), u32::from(column)),
            None => (u32::MAX, u32::MAX),
        };
        let data = data.bytes(&self.color).u32(row).u32(column);
        data.text(&self.code_name)
    }
}

impl Protection {
    fn write(&self, out: &mut Records) {
        if !self.is_locked {
            return;
        }
        // Versions before Excel 2002 allow nothing but selecting cells.
        let allowed = self.allowed.unwrap_or(1 << 10 | 1 << 14) & !3
            | u32::from(!self.are_objects_locked)
            | u32::from(!self.are_scenarios_locked) << 1;
        let data = Bytes::default().u16(self.verifier).u32(1_u32);
        let data = (0..15).fold(data, |data, bit| data.u32(allowed >> bit & 1));
        out.add(new::SHEET_PROTECTION, &data);
    }
}

impl View {
    fn read(mut values: Pieces<'_>) -> OmResult<Self> {
        let flags = values.u16()?;
        let top_left = (values.u16()?, values.u16()? & 0xFF);
        let line_color = values.u16().unwrap_or(64);
        // Charts have less.
        let _ = values.skip(2);
        let breaks = values.u16().unwrap_or(0);
        let normal = values.u16().unwrap_or(0);
        let current = if flags & 1 << 11 != 0 { breaks } else { normal };
        Ok(Self {
            flags,
            top_left,
            line_color,
            scales: [current, normal, breaks, 0],
            pages: 0,
            pane: None,
            selections: Vec::new(),
        })
    }

    fn read_more(&mut self, kind: u16, mut values: Pieces<'_>) -> OmResult<()> {
        match kind {
            kind::PLV => {
                values.skip(12)?;
                self.scales[3] = values.u16()?;
                self.pages = values.u16()?;
            }
            kind::SCL => {
                let (over, under) = (u32::from(values.u16()?), u32::from(values.u16()?));
                if over > 0 && under > 0 {
                    let scale = (over * 100 + under / 2) / under;
                    self.scales[0] = u16::try_from(scale.clamp(10, 400)).expect("at most 400");
                }
            }
            kind::PANE => {
                let (x, y) = (values.u16()?, values.u16()?);
                let (mut row, mut column) = (values.u16()?, values.u16()? & 0xFF);
                // Anything can stand here for a direction that is not split.
                if x == 0 {
                    column = self.top_left.1;
                }
                if y == 0 {
                    row = self.top_left.0;
                }
                let active = values.u8()? & 3;
                let is_frozen = self.flags >> 3 & 1;
                let has_no_split = self.flags >> 8 & 1;
                let flags = is_frozen | (is_frozen & has_no_split) << 1;
                let data = Bytes::default().f64(x.into()).f64(y.into());
                let data = data.u32(row).u32(column).u32(active);
                self.pane = Some(data.u8(flags.to_le_bytes()[0]));
            }
            _ => {
                let pane = values.u8()? & 3;
                let cell = (values.u16()?.into(), (values.u16()? & 0xFF).into());
                let active = usize::from(values.u16()?);
                let count = values.u16()?;
                let ranges = (0..count).map(|_| small_range(&mut values).map(widened));
                let ranges = ranges.collect::<OmResult<Vec<_>>>()?;
                match self.selections.last_mut() {
                    // Many ranges take several records.
                    Some(last) if last.pane == pane => last.ranges.extend(ranges),
                    _ => self.selections.push(Selection {
                        pane,
                        cell,
                        active,
                        ranges,
                    }),
                }
            }
        }
        Ok(())
    }

    fn bytes(&self, window: usize) -> Bytes {
        let has = |bit: u32| self.flags >> bit & 1;
        let is_pages = self.pages & 1 != 0;
        let flags = has(0) << 1
            | has(1) << 2
            | has(2) << 3
            | has(4) << 4
            | has(6) << 5
            | has(9) << 6
            | u16::from(!is_pages || self.pages & 2 != 0) << 7
            | has(7) << 8
            | has(5) << 9
            | (self.pages >> 2 & 1) << 10;
        let kind = match (is_pages, has(11)) {
            (true, _) => 2_u32,
            (false, 1) => 1,
            _ => 0,
        };
        let line_color = if has(5) != 0 { 64 } else { self.line_color };
        let data = Bytes::default().u16(flags).u32(kind);
        let data = data.u32(self.top_left.0).u32(self.top_left.1);
        let data = data.u8(line_color.to_le_bytes()[0]).bytes(&[0; 3]);
        let [current, others @ ..] = self.scales.map(|scale| match scale {
            0 => 0,
            scale => scale.clamp(10, 400),
        });
        let current = if current == 0 { 100 } else { current };
        let data = others
            .iter()
            .fold(data.u16(current), |data, scale| data.u16(*scale));
        data.count(window)
    }
}

impl Selection {
    fn bytes(&self) -> Bytes {
        let (row, column) = self.cell;
        let has_cell = |range: &Range| range.contains(row, column);
        let named = self.ranges.get(self.active).is_some_and(has_cell);
        let active = if named {
            Some(self.active)
        } else {
            self.ranges.iter().position(has_cell)
        };
        let data = Bytes::default().u32(self.pane).u32(row).u32(column);
        match active {
            Some(active) => data.count(active).ranges(&self.ranges),
            None => {
                let cell = Range::try_new(row, row, column, column);
                data.u32(0_u32).ranges(cell.as_slice())
            }
        }
    }
}

/// Values for some cells, under a name.
fn scenario(mut values: Pieces<'_>) -> OmResult<Records> {
    let count = values.u16()?;
    let (is_locked, is_hidden) = (values.u8()?, values.u8()?);
    let lengths = [values.u8()?, values.u8()?, values.u8()?];
    let name = values.text_of(lengths[0].into())?;
    let mut user = String::new();
    let mut comment = String::new();
    if lengths[2] > 0 {
        user = values.text()?;
    }
    if lengths[1] > 0 {
        comment = values.text()?;
    }
    let mut cells = Vec::new();
    for _ in 0..count {
        cells.push((values.u16()?, values.u16()?));
    }
    let mut out = Records::default();
    let data = Bytes::default().u16(count);
    let data = data.u32(is_locked & 1).u32(is_hidden & 1);
    out.add(new::BEGIN_SCT, &data.text(&name).text(&comment).text(&user));
    for (row, column) in cells {
        let data = Bytes::default().u32(row).u32(column).bytes(&[0; 8]);
        out.add(new::SLC, &data.u16(0).text(&values.text()?));
    }
    out.mark(new::END_SCT);
    Ok(out)
}
