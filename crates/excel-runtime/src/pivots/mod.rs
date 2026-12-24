//! Pivot tables: what is in their rows, columns, and cells, from the records of their caches.

mod cells;
mod charts;
mod data;
mod editing;
mod filters;
mod groups;
mod labels;
mod languages;
mod lines;
mod parts;
mod places;
mod placing;
mod record_filters;
mod records;
mod refresh;
mod shown_as;
mod source;
mod totals;

use excel_model::{PivotCache, PivotItemKind, PivotTable, PivotValue};
use office_common::{CellError, CellValue, OmResult, SheetId, WorkbookHandle};
use std::cell::RefCell;

use crate::calc::{CellFormats, FormulaEvaluator};

pub(crate) use charts::{ChartedCells, chart_data};
pub(crate) use data::{data_field_named, field_named, item_named, value_cell};
pub(crate) use editing::{EditedTable, Named, TableEditor};
pub(crate) use labels::{data_field_name, field_name};
pub(crate) use languages::data_caption;
pub use lines::PivotLayout;
pub(crate) use parts::{PivotParts, PivotReport, whole_range};
pub(crate) use places::{Areas, runs};
pub(crate) use placing::{Before, CellLook, LabelPlace, PlacedTable, placed};
pub(crate) use record_filters::{items_with_data, source_field};
pub(crate) use records::records_of_item;
pub(crate) use refresh::{other_cache, refreshed_cache, refreshed_table, sorted_places};

/// What pivot tables need to know about their workbook.
pub(crate) trait PivotTexts {
    fn is_1904(&self) -> bool;

    /// The result of a formula without references.
    fn evaluate(&self, formula: &str) -> PivotValue;

    /// A value as a label shows it.
    fn text(&self, value: &PivotValue, number_format_id: Option<u32>) -> String;

    /// Whether a text fits a pattern with `*` and `?`. Both are in lower case.
    fn is_like(&self, text: &str, pattern: &str) -> bool;

    /// Whether a date is in a period such as `thisMonth`, `None` for a name that is not known.
    fn is_in_period(&self, kind: &str, serial: f64) -> Option<bool>;
}

/// What an item of a field stands for.
pub(crate) fn item_value<'c>(
    table: &PivotTable,
    cache: &'c PivotCache,
    field: usize,
    item: usize,
) -> Option<&'c PivotValue> {
    let PivotItemKind::Data(number) = table.fields.get(field)?.items.get(item)?.kind else {
        return None;
    };
    let field = cache.fields.get(field)?;
    let groups = field
        .group
        .as_ref()
        .filter(|group| group.grouping.is_some());
    let items = groups.map_or(&field.shared_items, |group| &group.items);
    items.get(number)
}

/// The label of an item of a field.
pub(crate) fn item_text(
    table: &PivotTable,
    cache: &PivotCache,
    texts: &dyn PivotTexts,
    field: usize,
    item: usize,
) -> String {
    let caption = table.fields[field].items.get(item);
    if let Some(caption) = caption.and_then(|item| item.caption.clone()) {
        return caption;
    }
    let format = cache
        .fields
        .get(field)
        .and_then(|field| field.number_format_id);
    match item_value(table, cache, field, item) {
        None | Some(PivotValue::Missing) => "(blank)".to_string(),
        Some(value) => texts.text(value, format),
    }
}

/// The numbers of the formats that dates have where their field has none.
const DATE_FORMAT: u64 = 14;
const TIME_FORMAT: u64 = 19;
const DATE_TIME_FORMAT: u64 = 22;

/// The texts and formulas of a workbook.
struct WorkbookTexts<'a> {
    formats: CellFormats<'a>,
    evaluator: RefCell<FormulaEvaluator<'a>>,
    sheet_id: SheetId,
    is_1904: bool,
}

impl PivotTexts for WorkbookTexts<'_> {
    fn is_1904(&self) -> bool {
        self.is_1904
    }

    fn evaluate(&self, formula: &str) -> PivotValue {
        let mut evaluator = self.evaluator.borrow_mut();
        let result = evaluator.evaluate_formula_text(self.sheet_id, formula, None);
        let value = result.or_else(|error| error.into_cell_value().ok_or(()));
        match value {
            Ok(CellValue::Number(number)) => PivotValue::Number(number),
            Ok(CellValue::Bool(flag)) => PivotValue::Number(f64::from(u8::from(flag))),
            Ok(CellValue::Error(error)) => PivotValue::Error(error),
            Ok(CellValue::Blank) => PivotValue::Number(0.0),
            Ok(_) => PivotValue::Error(CellError::Value),
            Err(()) => PivotValue::Error(CellError::Name),
        }
    }

    fn text(&self, value: &PivotValue, number_format_id: Option<u32>) -> String {
        let own = number_format_id.map_or(0, u64::from);
        let number_format = match value {
            PivotValue::Date(date) if own == 0 && *date < 1.0 => TIME_FORMAT,
            PivotValue::Date(date) if own == 0 && date.fract() != 0.0 => DATE_TIME_FORMAT,
            PivotValue::Date(_) if own == 0 => DATE_FORMAT,
            _ => own,
        };
        self.formats.value_text(&cell_value(value), number_format)
    }

    fn is_like(&self, text: &str, pattern: &str) -> bool {
        crate::calc::text_fits(text, pattern)
    }

    fn is_in_period(&self, kind: &str, serial: f64) -> Option<bool> {
        self.formats.is_in_period(kind, serial)
    }
}

/// A value of a pivot table as a cell has it.
pub(crate) fn cell_value(value: &PivotValue) -> CellValue {
    match value {
        PivotValue::Missing => CellValue::Blank,
        PivotValue::Number(number) | PivotValue::Date(number) if number.is_finite() => {
            CellValue::Number(*number)
        }
        PivotValue::Number(_) | PivotValue::Date(_) => CellValue::Error(CellError::Num),
        PivotValue::Text(text) => CellValue::Text(text.clone()),
        PivotValue::Bool(flag) => CellValue::Bool(*flag),
        PivotValue::Error(error) => CellValue::Error(error.clone()),
    }
}

impl crate::ExcelRuntime {
    /// The pivot tables of a workbook as their parts have them, with their caches.
    #[doc(hidden)]
    pub fn stored_pivot_tables(
        &self,
        workbook: WorkbookHandle,
    ) -> OmResult<Vec<(PivotTable, Option<OmResult<PivotCache>>)>> {
        let loaded = &self.runtime_workbook(workbook)?.loaded;
        let mut found = Vec::new();
        for sheet in loaded.state.worksheets() {
            let Some(part_uri) = sheet.part_uri.as_deref() else {
                continue;
            };
            for part in loaded.pivot_table_parts(part_uri)? {
                let table = loaded.read_pivot_table(&part, sheet.id)?;
                let cache = table.cache_part_uri.as_deref();
                let cache = cache.map(|cache| loaded.read_pivot_cache(cache));
                found.push((table, cache));
            }
        }
        Ok(found)
    }

    /// Runs something that needs the texts and formulas of a workbook, on one of its sheets.
    pub(crate) fn with_pivot_texts<T>(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        run: impl FnOnce(&dyn PivotTexts) -> OmResult<T>,
    ) -> OmResult<T> {
        let loaded = &self.runtime_workbook(workbook)?.loaded;
        let context = self.calc_context(workbook)?;
        let styles = loaded.support_parts.styles_summary.as_ref();
        run(&WorkbookTexts {
            formats: CellFormats::new(styles, self.calc_context(workbook)?),
            evaluator: RefCell::new(FormulaEvaluator::new(&loaded.state, &context)),
            sheet_id,
            is_1904: loaded.state.model().date1904,
        })
    }

    /// What a pivot table shows, made anew from its cache, and the cells of that and of its pages.
    #[doc(hidden)]
    pub fn pivot_layout(
        &self,
        workbook: WorkbookHandle,
        table: &PivotTable,
        cache: &PivotCache,
    ) -> OmResult<(PivotLayout, labels::Grid, Vec<[CellValue; 2]>)> {
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        self.with_pivot_texts(workbook, table.sheet_id, |texts| {
            let layout = lines::pivot_layout(table, cache, texts)?;
            let place = table.location.range;
            let at = |row: i64, column: i64| {
                let row = u32::try_from(i64::from(place.row_first) + row).ok()?;
                let column = u32::try_from(i64::from(place.col_first) + column).ok()?;
                match &state.cell(table.sheet_id, row, column)?.value {
                    CellValue::Text(text) => Some(text.clone()),
                    CellValue::RichText(text) => Some(text.as_str().to_string()),
                    _ => None,
                }
            };
            let captions = labels::Captions::of(table, cache, texts, &at);
            let labels = labels::Labels {
                table,
                cache,
                texts,
                captions: &captions,
            };
            let grid = labels.grid(&layout, labels::Extent::stored(table));
            Ok((layout, grid, labels.pages()))
        })
    }
}
