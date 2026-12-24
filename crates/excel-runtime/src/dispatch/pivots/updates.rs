//! Refreshing pivot tables from their sources, and laying changed ones out on their sheets.

use super::super::super::calc::CellFormats;
use super::super::super::pivots::{
    Before, CellLook, ChartedCells, LabelPlace, PlacedTable, chart_data, placed, refreshed_cache,
    refreshed_table, whole_range,
};
use super::super::super::{ExcelRuntime, RangeProjection};
use super::slicers::ensure_controls_stay_right;
use excel_model::{
    EnteredCell, PivotCache, PivotChanges, PivotSource, PivotTable, WorksheetData, add_range,
    without,
};
use excel_xlsx::{CellFormat, PivotChartData, StyleRequest};
use office_common::{
    CellValue, OmError, OmErrorCode, OmResult, Rect, SheetId, StyleId, WorkbookHandle,
};
use std::collections::{BTreeMap, BTreeSet};
use std::sync::Arc;

/// A pivot table before and after a change that is not on its sheet yet.
pub(super) struct TableChange {
    pub(super) old: Arc<PivotTable>,
    pub(super) new: PivotTable,
    pub(super) changes: PivotChanges,
}

type CellKey = (u32, u32);

/// A pivot table before a change, as it is laid out after it, and what changed.
struct LaidOut {
    old: Arc<PivotTable>,
    placed: PlacedTable,
    changes: PivotChanges,
    /// The conditional formats that the areas of the table are for.
    rules: Vec<u32>,
}

fn encloses(outer: &Rect, inner: &Rect) -> bool {
    outer.contains(inner.row_first, inner.col_first)
        && outer.contains(inner.row_last, inner.col_last)
}

fn is_filled(value: &excel_model::CellData) -> bool {
    value.formula.is_some() || value.value != CellValue::Blank
}

fn blocked(detail: &str) -> OmError {
    OmError::new(OmErrorCode::InvalidState, detail)
}

/// The text of a cell, if it has one.
fn text_at(worksheet: &WorksheetData, key: CellKey) -> Option<String> {
    match &worksheet.cells.get(&key)?.value {
        CellValue::Text(text) => Some(text.clone()),
        CellValue::RichText(text) => Some(text.as_str().to_string()),
        _ => None,
    }
}

/// The cells of a sheet with a pivot table that charts show.
struct SheetCells<'a> {
    worksheet: &'a WorksheetData,
    formats: CellFormats<'a>,
}

impl ChartedCells for SheetCells<'_> {
    fn value(&self, row: u32, column: u32) -> Option<&CellValue> {
        Some(&self.worksheet.cells.get(&(row, column))?.value)
    }

    fn number_format(&self, row: u32, column: u32) -> String {
        let style = self.worksheet.effective_style((row, column));
        self.formats.style_number_format(style).to_string()
    }
}

impl ExcelRuntime {
    /// The pivot tables of a workbook that show a cache.
    pub(super) fn tables_of_cache(
        &self,
        workbook: WorkbookHandle,
        cache_uri: &str,
    ) -> OmResult<Vec<Arc<PivotTable>>> {
        let runtime = self.runtime_workbook(workbook)?;
        let mut tables = Vec::new();
        for sheet in runtime.loaded.state.worksheets() {
            for part in runtime.pivot_table_parts(sheet.id)? {
                let table = runtime.pivot_table(sheet.id, &part)?;
                if table.cache_part_uri.as_deref() == Some(cache_uri) {
                    tables.push(table);
                }
            }
        }
        Ok(tables)
    }

    /// Takes the data of a pivot cache from its source again and lays its pivot tables out anew.
    pub(super) fn refresh_pivot_cache(
        &mut self,
        workbook: WorkbookHandle,
        cache_uri: &str,
    ) -> OmResult<()> {
        self.editable_workbook(workbook)?;
        self.in_one_edit(workbook, |runtime| {
            runtime.refresh_cache_parts(workbook, cache_uri, true)?;
            runtime.finish_edit(workbook, true)
        })
    }

    /// `keeps_items` tells whether items that the source does not have any more may stay, as far
    /// as the cache allows that.
    pub(super) fn refresh_cache_parts(
        &mut self,
        workbook: WorkbookHandle,
        cache_uri: &str,
        keeps_items: bool,
    ) -> OmResult<()> {
        let runtime = self.runtime_workbook(workbook)?;
        let loaded = &runtime.loaded;
        let mut old = runtime.pivot_cache(cache_uri)?;
        let limit = old.missing_items_limit;
        if !keeps_items {
            Arc::make_mut(&mut old).missing_items_limit = Some(0);
        }
        let tables = self.tables_of_cache(workbook, cache_uri)?;
        for table in &tables {
            if !table.timelines.is_empty() {
                // It has a cache of its own with the dates.
                return Err(OmError::unsupported(format!(
                    "the pivot table '{}' has a timeline, which cannot be refreshed yet",
                    table.name
                )));
            }
        }
        let source = loaded.current_pivot_source(cache_uri)?;
        let is_1904 = loaded.state.model().date1904;
        let columns = self.pivot_source_columns(workbook, &source)?;
        let is_listed = |field: usize| {
            let mut fields = tables.iter().filter_map(|table| table.fields.get(field));
            fields.any(|field| !field.items.is_empty())
        };
        let mut refreshed = refreshed_cache(&old, columns, &is_listed, is_1904)?;
        let context = self.calc_context(workbook)?;
        refreshed.cache.missing_items_limit = limit;
        refreshed.cache.refreshed_date = context.now();
        self.commit_calc_context(&context);
        refreshed.cache.refreshed_by = Some(self.user_name.clone()).filter(|name| !name.is_empty());
        let mut changes = Vec::with_capacity(tables.len());
        for table in tables {
            let (new, table_changes) =
                self.with_pivot_texts(workbook, table.sheet_id, |texts| {
                    Ok(refreshed_table(&table, &refreshed, texts))
                })?;
            ensure_controls_stay_right(&table, &new, &refreshed.cache)?;
            changes.push(TableChange {
                old: table,
                new,
                changes: table_changes,
            });
        }
        let loaded = &mut self.editable_workbook(workbook)?.loaded;
        loaded.write_pivot_cache(&refreshed.cache, &refreshed.fields)?;
        self.lay_out_pivot_tables(workbook, changes, &old, &refreshed.cache)
    }

    /// `Workbook.RefreshAll`: all pivot tables whose data are in the workbook. Other data that
    /// would have to come from elsewhere are refused before anything changes.
    pub(crate) fn refresh_all(&mut self, workbook: WorkbookHandle) -> OmResult<()> {
        let runtime = self.runtime_workbook(workbook)?;
        let loaded = &runtime.loaded;
        let mut caches = Vec::new();
        for (_, cache_uri) in loaded.pivot_cache_parts()? {
            let source = loaded.current_pivot_source(&cache_uri)?;
            if !matches!(source, PivotSource::Cells { .. } | PivotSource::Name { .. }) {
                return Err(OmError::unsupported(
                    "Workbook.RefreshAll cannot refresh pivot tables with data from elsewhere",
                ));
            }
            if runtime.pivot_cache(&cache_uri)?.enable_refresh {
                caches.push(cache_uri);
            }
        }
        if loaded.has_connections() {
            return Err(OmError::unsupported(
                "Workbook.RefreshAll cannot refresh data connections",
            ));
        }
        if caches.is_empty() {
            return Ok(());
        }
        self.editable_workbook(workbook)?;
        self.in_one_edit(workbook, |runtime| {
            for cache_uri in &caches {
                runtime.refresh_cache_parts(workbook, cache_uri, true)?;
            }
            runtime.finish_edit(workbook, true)
        })
    }

    /// Lays changed pivot tables of one cache out on their sheets, each from the first cell that
    /// it has, and writes them into their parts.
    pub(super) fn lay_out_pivot_tables(
        &mut self,
        workbook: WorkbookHandle,
        tables: Vec<TableChange>,
        old_cache: &PivotCache,
        cache: &PivotCache,
    ) -> OmResult<()> {
        let mut laid_out = Vec::with_capacity(tables.len());
        for TableChange { old, new, changes } in tables {
            let sheet_id = old.sheet_id;
            let worksheet = self.runtime_workbook(workbook)?.worksheet(sheet_id)?;
            let rules = worksheet.conditional_formats_of(&[old.location.range]);
            let rules = rules.into_iter().filter(|rule| rule.pivot);
            let (rules, areas) = rules
                .map(|rule| (rule.key, rule.ranges.clone()))
                .unzip::<_, _, Vec<_>, Vec<_>>();
            let placed = self.with_pivot_texts(workbook, sheet_id, |texts| {
                let before = Before {
                    table: &old,
                    cache: old_cache,
                    text: &|row, column| text_at(worksheet, (row, column)),
                    style: &|row, column| worksheet.effective_style((row, column)),
                    areas: &areas,
                };
                placed(&before, new, &changes, cache, texts)
            })?;
            laid_out.push(LaidOut {
                old,
                placed,
                changes,
                rules,
            });
        }
        let sheets = laid_out.iter().map(|table| table.old.sheet_id);
        for sheet_id in sheets.collect::<BTreeSet<_>>() {
            let tables = laid_out.iter();
            let tables = tables.filter(|table| table.old.sheet_id == sheet_id);
            let tables = tables.collect::<Vec<_>>();
            self.ensure_pivot_tables_fit(workbook, sheet_id, &tables)?;
            self.write_pivot_cells(workbook, sheet_id, &tables)?;
        }
        for table in &laid_out {
            let new = &table.placed.table;
            self.write_pivot_charts(workbook, (&table.old, &table.changes), new, cache)?;
        }
        let tables = laid_out.iter().map(|table| &table.placed.table);
        self.write_pivot_slicers(workbook, &tables.collect::<Vec<_>>(), cache)
    }

    /// Lets the charts of a pivot table show what is in its cells now.
    fn write_pivot_charts(
        &mut self,
        workbook: WorkbookHandle,
        before: (&PivotTable, &PivotChanges),
        table: &PivotTable,
        cache: &PivotCache,
    ) -> OmResult<()> {
        let loaded = &self.runtime_workbook(workbook)?.loaded;
        if !loaded.has_pivot_charts(table.sheet_id, &table.name)? {
            return Ok(());
        }
        let data = self.pivot_chart_data(workbook, before, table, cache)?;
        let loaded = &mut self.editable_workbook(workbook)?.loaded;
        loaded.write_pivot_chart_series(&data)
    }

    /// What the charts of a pivot table show with the cells that are on its sheet.
    fn pivot_chart_data(
        &self,
        workbook: WorkbookHandle,
        before: (&PivotTable, &PivotChanges),
        table: &PivotTable,
        cache: &PivotCache,
    ) -> OmResult<PivotChartData> {
        let loaded = &self.runtime_workbook(workbook)?.loaded;
        let styles = loaded.support_parts.styles_summary.as_ref();
        let cells = SheetCells {
            worksheet: self.runtime_workbook(workbook)?.worksheet(table.sheet_id)?,
            formats: CellFormats::new(styles, self.calc_context(workbook)?),
        };
        self.with_pivot_texts(workbook, table.sheet_id, |texts| {
            chart_data(before, table, cache, texts, &cells)
        })
    }

    /// Refuses pivot tables that would cover something that Excel does not let them cover, or
    /// that a person would be asked about.
    fn ensure_pivot_tables_fit(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        tables: &[&LaidOut],
    ) -> OmResult<()> {
        let runtime = self.runtime_workbook(workbook)?;
        let mut ranges = Vec::new();
        for part in runtime.pivot_table_parts(sheet_id)? {
            let mut changed = tables.iter().map(|table| &table.placed.table);
            let changed = changed.find(|table| table.part_uri == part);
            let range = match changed {
                Some(table) => whole_range(table),
                None => whole_range(&*runtime.pivot_table(sheet_id, &part)?),
            };
            if ranges.iter().any(|other| range.overlaps(other)) && changed.is_some() {
                return Err(blocked(
                    "a pivot table cannot overlap another pivot table on its sheet",
                ));
            }
            ranges.push(range);
        }
        let worksheet = runtime.worksheet(sheet_id)?;
        let before = tables.iter().map(|table| whole_range(&table.old));
        let before = before.collect::<Vec<_>>();
        for LaidOut { placed, .. } in tables {
            let range = whole_range(&placed.table);
            if before.iter().any(|before| encloses(before, &range)) {
                continue;
            }
            self.ensure_cells_are_free(worksheet, range, &before)?;
        }
        Ok(())
    }

    /// Refuses a pivot table on cells that it cannot have. Those that pivot tables had `before`
    /// are free for it.
    fn ensure_cells_are_free(
        &self,
        worksheet: &WorksheetData,
        range: Rect,
        before: &[Rect],
    ) -> OmResult<()> {
        let mut tables = worksheet.structural_owners.tables.iter();
        if tables.any(|table| table.range.overlaps(&range)) {
            return Err(blocked("a pivot table cannot overlap a table on its sheet"));
        }
        let merges = worksheet.merges_in(range);
        let is_own = |merge: &Rect| before.iter().any(|before| encloses(before, merge));
        if !merges.iter().all(is_own) {
            return Err(blocked("a pivot table cannot cover merged cells"));
        }
        let mut filled = worksheet.stored_cells(range).into_iter();
        let is_in_the_way = |((row, column), cell): (CellKey, &excel_model::CellData)| {
            is_filled(cell) && !before.iter().any(|before| before.contains(row, column))
        };
        if self.display_alerts && filled.any(is_in_the_way) {
            return Err(blocked(
                "the pivot table would replace cells that are not empty: set DisplayAlerts to \
                 False for that",
            ));
        }
        Ok(())
    }

    /// Refuses a new pivot table on cells that it cannot have.
    pub(super) fn ensure_new_pivot_table_fits(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        range: Rect,
    ) -> OmResult<()> {
        let runtime = self.runtime_workbook(workbook)?;
        for part in runtime.pivot_table_parts(sheet_id)? {
            if whole_range(&*runtime.pivot_table(sheet_id, &part)?).overlaps(&range) {
                return Err(blocked(
                    "a pivot table cannot overlap another pivot table on its sheet",
                ));
            }
        }
        self.ensure_cells_are_free(runtime.worksheet(sheet_id)?, range, &[])
    }

    /// The styles for the looks of cells.
    fn new_pivot_styles(
        &mut self,
        workbook: WorkbookHandle,
        looks: BTreeSet<CellLook>,
    ) -> OmResult<BTreeMap<CellLook, StyleId>> {
        let loaded = &mut self.editable_workbook(workbook)?.loaded;
        let mut styles = BTreeMap::new();
        for look in looks {
            let CellLook {
                style,
                number_format_id,
                label,
                has_button,
            } = look;
            let summary = loaded.support_parts.styles_summary.as_ref();
            let format = match (number_format_id, summary) {
                (Some(number), Some(summary)) => Some(summary.number_format(number.into())),
                _ => None,
            };
            let change = |cell: &mut CellFormat| {
                if let Some(format) = &format {
                    cell.number_format.clone_from(format);
                }
                if let Some(label) = label {
                    (cell.alignment.horizontal, cell.alignment.indent) = match label {
                        LabelPlace::Usual => (None, 0),
                        LabelPlace::Left(indent) => (Some("left".to_string()), indent),
                    };
                }
                if let Some(has_button) = has_button {
                    cell.pivot_button = has_button;
                }
            };
            let request = StyleRequest {
                styles: BTreeSet::from([style]),
                change: &change,
            };
            let derived = loaded.derive_styles(&[request])?;
            let derived = derived[0].get(&style).copied();
            styles.insert(look, derived.unwrap_or(style));
        }
        Ok(styles)
    }

    fn write_pivot_cells(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        tables: &[&LaidOut],
    ) -> OmResult<()> {
        let looks = tables.iter().flat_map(|table| &table.placed.looks);
        let pages = tables.iter().flat_map(|table| &table.placed.pages);
        let looks = looks.flatten().chain(pages.flat_map(|page| &page.looks));
        let looks = looks.copied().collect::<BTreeSet<_>>();
        let known = self.new_pivot_styles(workbook, looks)?;
        // What a table does not take any more is empty, unless another table takes it.
        let mut values = BTreeMap::<CellKey, CellValue>::new();
        let mut styles = BTreeMap::<CellKey, Option<StyleId>>::new();
        for LaidOut { old, .. } in tables {
            let range = old.location.range;
            let cells = (range.row_first..=range.row_last).flat_map(|row| {
                (range.col_first..=range.col_last).map(move |column| (row, column))
            });
            let pages = (0..old.page_fields.len()).filter_map(|place| old.page_cell(place));
            let pages = pages.flat_map(|(row, column)| [(row, column), (row, column + 1)]);
            for key in cells.chain(pages) {
                values.insert(key, CellValue::Blank);
                styles.insert(key, None);
            }
        }
        for LaidOut { placed, .. } in tables {
            let table = &placed.table;
            let first = table.location.range;
            for (row, line) in (first.row_first..).zip(placed.grid.iter().zip(&placed.looks)) {
                let cells = line.0.iter().zip(line.1);
                for (column, (value, look)) in (first.col_first..).zip(cells) {
                    let value = value.clone().unwrap_or(CellValue::Blank);
                    values.insert((row, column), value);
                    styles.insert((row, column), known.get(look).copied());
                }
            }
            for (place, page) in placed.pages.iter().enumerate() {
                let Some((row, first)) = table.page_cell(place) else {
                    continue;
                };
                for (column, (value, look)) in (first..).zip(page.values.iter().zip(&page.looks)) {
                    values.insert((row, column), value.clone());
                    styles.insert((row, column), known.get(look).copied());
                }
            }
        }
        let loaded = &mut self.editable_workbook(workbook)?.loaded;
        let cells = values.into_iter();
        let cells = cells.map(|((row, column), value)| EnteredCell::value(row, column, value));
        let changed = loaded.state.enter_cells(sheet_id, cells.collect())?;
        let worksheet = loaded.state.worksheet_data_for_sheet_mut(sheet_id)?;
        worksheet.set_cell_styles(&styles);
        for LaidOut { old, placed, .. } in tables {
            let is_moved = old.location != placed.table.location
                || old.row_lines != placed.table.row_lines
                || old.column_lines != placed.table.column_lines;
            if placed.merges.is_some() || is_moved {
                worksheet.replace_merges(old.location.range, &[]);
            }
        }
        for LaidOut { placed, .. } in tables {
            if let Some(merges) = &placed.merges {
                worksheet.replace_merges(placed.table.location.range, merges);
            }
        }
        for table in tables {
            let place = table.old.location.range;
            for (key, area) in table.rules.iter().zip(&table.placed.areas) {
                let Some(rule) = worksheet.conditional_format(*key) else {
                    continue;
                };
                let mut ranges = without(&rule.ranges, &[place]);
                area.iter().for_each(|part| add_range(&mut ranges, *part));
                // A rule without cells could not be written.
                if !ranges.is_empty() {
                    worksheet.move_conditional_format_to(*key, ranges);
                }
            }
        }
        for table in tables {
            loaded.write_pivot_table(&table.placed.table, &table.changes)?;
        }
        loaded.know_pivot_table_ranges(sheet_id)?;
        if !changed {
            return Ok(());
        }
        for LaidOut { placed, .. } in tables {
            let table = &placed.table;
            let range = whole_range(table);
            if table.options.adjusts_columns {
                let worksheet = self.runtime_workbook(workbook)?.worksheet(sheet_id)?;
                let shown = worksheet.shown_columns(range.col_first, range.col_last);
                let areas = shown.into_iter().map(|(col_first, col_last)| {
                    let area = Rect {
                        col_first,
                        col_last,
                        ..range
                    };
                    (sheet_id, area)
                });
                let areas = areas.collect();
                self.auto_fit(workbook, &areas, RangeProjection::Columns)?;
            }
            self.refit_written_rows(workbook, sheet_id, range)?;
        }
        Ok(())
    }
}
