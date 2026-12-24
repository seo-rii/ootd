//! The pivot tables and caches of an open workbook, read again only where their parts changed.

use excel_model::{PivotCache, PivotTable};
use office_common::{OmResult, Rect, SheetId};
use std::collections::HashMap;
use std::hash::{DefaultHasher, Hash, Hasher};
use std::sync::{Arc, Mutex, MutexGuard, PoisonError};

use crate::RuntimeWorkbook;

/// What was read from a part, with the hash of its bytes then.
type Known<T> = HashMap<String, (u64, Arc<T>)>;

#[derive(Debug, Default)]
struct Read {
    tables: Known<PivotTable>,
    caches: Known<PivotCache>,
    /// The last cache that was read with its records, which can take much room.
    records: Option<(String, u64, Arc<PivotCache>)>,
}

#[derive(Debug, Default)]
pub(crate) struct PivotParts(Mutex<Read>);

impl Clone for PivotParts {
    fn clone(&self) -> Self {
        Self::default()
    }
}

impl PivotParts {
    fn read(&self) -> MutexGuard<'_, Read> {
        self.0.lock().unwrap_or_else(PoisonError::into_inner)
    }
}

/// A pivot table with its cache, whose records are left out.
#[derive(Debug, Clone)]
pub(crate) struct PivotReport {
    pub(crate) table: Arc<PivotTable>,
    pub(crate) cache: Arc<PivotCache>,
}

/// The cells of a pivot table and of its page fields.
pub(crate) fn whole_range(table: &PivotTable) -> Rect {
    let range = table.location.range;
    table.page_range().map_or(range, |pages| Rect {
        row_first: pages.row_first,
        col_last: range.col_last.max(pages.col_last),
        ..range
    })
}

impl RuntimeWorkbook {
    fn part_hash(&self, part_uri: &str) -> u64 {
        self.parts_hash(&[part_uri])
    }

    fn parts_hash(&self, part_uris: &[&str]) -> u64 {
        let mut hasher = DefaultHasher::new();
        for part_uri in part_uris {
            let part = self.loaded.package.part(part_uri);
            part.map(|part| &part.bytes).hash(&mut hasher);
        }
        hasher.finish()
    }

    /// A pivot cache with its records, for edits that often come one after another.
    pub(crate) fn pivot_cache_with_records(&self, part_uri: &str) -> OmResult<Arc<PivotCache>> {
        let records = self.pivot_cache(part_uri)?.records_part_uri.clone();
        let records = records.map(|records| self.part_hash(&records));
        let mut hasher = DefaultHasher::new();
        (self.part_hash(part_uri), records).hash(&mut hasher);
        let hash = hasher.finish();
        if let Some((part, before, cache)) = &self.pivots.read().records
            && part == part_uri
            && *before == hash
        {
            return Ok(Arc::clone(cache));
        }
        let cache = Arc::new(self.loaded.read_pivot_cache(part_uri)?);
        self.pivots.read().records = Some((part_uri.to_string(), hash, Arc::clone(&cache)));
        Ok(cache)
    }

    fn read_once<T>(
        &self,
        (part_uri, hash): (&str, u64),
        known: impl Fn(&mut Read) -> &mut Known<T>,
        read: impl FnOnce() -> OmResult<T>,
    ) -> OmResult<Arc<T>> {
        if let Some((before, value)) = known(&mut self.pivots.read()).get(part_uri)
            && *before == hash
        {
            return Ok(Arc::clone(value));
        }
        let value = Arc::new(read()?);
        let entry = (hash, Arc::clone(&value));
        known(&mut self.pivots.read()).insert(part_uri.to_string(), entry);
        Ok(value)
    }

    /// The pivot table of a part, at the place where it is now.
    pub(crate) fn pivot_table(
        &self,
        sheet_id: SheetId,
        part_uri: &str,
    ) -> OmResult<Arc<PivotTable>> {
        let read = || self.loaded.read_pivot_table(part_uri, sheet_id);
        // Which slicers filter it is in their parts.
        let slicers = self.loaded.slicer_cache_parts()?;
        let parts = slicers.iter().map(String::as_str).chain([part_uri]);
        let hash = self.parts_hash(&parts.collect::<Vec<_>>());
        let mut table = self.read_once((part_uri, hash), |read| &mut read.tables, read)?;
        let range = self.loaded.current_pivot_range(&table);
        if range != table.location.range || table.sheet_id != sheet_id {
            let moved = Arc::make_mut(&mut table);
            moved.location.range = range;
            moved.sheet_id = sheet_id;
        }
        Ok(table)
    }

    /// A pivot cache without its records and with the source that its part states.
    pub(crate) fn pivot_cache(&self, part_uri: &str) -> OmResult<Arc<PivotCache>> {
        let read = || self.loaded.read_pivot_cache_definition(part_uri);
        let part = (part_uri, self.part_hash(part_uri));
        self.read_once(part, |read| &mut read.caches, read)
    }

    /// The parts of the pivot tables of a worksheet, in the order that the worksheet has them in.
    pub(crate) fn pivot_table_parts(&self, sheet_id: SheetId) -> OmResult<Vec<String>> {
        let sheets = self.loaded.state.worksheets();
        let mut sheets = sheets.iter().filter(|sheet| sheet.id == sheet_id);
        match sheets.next().and_then(|sheet| sheet.part_uri.as_deref()) {
            Some(part_uri) => self.loaded.pivot_table_parts(part_uri),
            None => Ok(Vec::new()),
        }
    }

    /// The pivot table with a name on a worksheet.
    pub(crate) fn pivot_table_named(
        &self,
        sheet_id: SheetId,
        name: &str,
    ) -> OmResult<Option<Arc<PivotTable>>> {
        for part in self.pivot_table_parts(sheet_id)? {
            let table = self.pivot_table(sheet_id, &part)?;
            if table.name.to_lowercase() == name.to_lowercase() {
                return Ok(Some(table));
            }
        }
        Ok(None)
    }

    /// The pivot table that a cell belongs to, its page fields included.
    pub(crate) fn pivot_table_over(
        &self,
        sheet_id: SheetId,
        row: u32,
        column: u32,
    ) -> OmResult<Option<Arc<PivotTable>>> {
        for part in self.pivot_table_parts(sheet_id)? {
            let table = self.pivot_table(sheet_id, &part)?;
            let range = whole_range(&table);
            if (range.row_first..=range.row_last).contains(&row)
                && (range.col_first..=range.col_last).contains(&column)
            {
                return Ok(Some(table));
            }
        }
        Ok(None)
    }

    /// A pivot table with its cache, if the workbook has the cache.
    pub(crate) fn pivot_report(&self, table: Arc<PivotTable>) -> OmResult<Option<PivotReport>> {
        let cache = table.cache_part_uri.as_deref();
        let cache = cache.map(|cache| self.pivot_cache(cache)).transpose()?;
        Ok(cache.map(|cache| PivotReport { table, cache }))
    }
}
