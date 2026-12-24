//! Pivot caches and pivot tables that programs make, and other data for those that there are.
//!
//! A cache that a program made is only an object until it has its first pivot table: a workbook
//! keeps no caches that nothing shows.

use super::super::super::pivots::{data_caption, other_cache, refreshed_table};
use super::super::super::{ExcelRuntime, RuntimeObjectKind};
use super::super::arguments::{
    Place, argument, at_most, bool_arg, integer_arg, no_arguments, number, refused, text_arg,
};
use super::caches::{XL_MISSING_ITEMS_DEFAULT, missing_items_limit};
use super::slicers::ensure_controls_stay_right;
use super::updates::TableChange;
use super::{PivotPart, TablePlace, is_same, no_cache};
use excel_model::{PivotChanges, PivotSource, PivotTable};
use excel_xlsx::NewPivotTable;
use office_common::{ObjectHandle, OmError, OmResult, OmValue, SheetId, WorkbookHandle};
use std::collections::BTreeSet;

/// `XlPivotTableSourceType`.
const XL_DATABASE: i32 = 1;
const XL_EXTERNAL: i32 = 2;
const XL_CONSOLIDATION: i32 = 3;

/// `XlPivotTableVersionList`: `xlPivotTableVersion12`, which a cache has if a program names none,
/// and the last one that Excel has.
const DEFAULT_VERSION: u32 = 3;
const LAST_VERSION: u32 = 8;

/// A pivot cache without pivot tables.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct NewCache {
    /// What tells it from others that are alike.
    number: u64,
    source: PivotSource,
    /// How many changes of references came before the source was named.
    known_changes: usize,
    version: u32,
    refresh_on_load: bool,
    enable_refresh: bool,
    missing_items_limit: Option<u32>,
}

fn version_arg(value: &OmValue, label: &str) -> OmResult<u32> {
    let version = u32::try_from(integer_arg(value, label)?).ok();
    let version = version.filter(|version| *version <= LAST_VERSION);
    version.ok_or_else(|| refused(label, "is no version of pivot tables"))
}

impl ExcelRuntime {
    /// `PivotCaches.Create`, and `PivotCaches.Add`, which came before it.
    pub(super) fn new_pivot_cache(
        &mut self,
        workbook: WorkbookHandle,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("PivotCaches.{member}");
        at_most(&label, args, if member == "Add" { 2 } else { 3 })?;
        self.editable_workbook(workbook)?;
        let source_type = argument(args, 0).ok_or_else(|| {
            OmError::invalid_argument(format!("{label} requires a SourceType argument"))
        })?;
        match integer_arg(source_type, &format!("{label} SourceType"))? {
            XL_DATABASE => {}
            XL_EXTERNAL | XL_CONSOLIDATION => {
                return Err(OmError::unsupported(format!(
                    "{label} can only make caches of cells of the workbook"
                )));
            }
            _ => return Err(refused(&label, "cannot make a cache of this SourceType")),
        }
        let source = argument(args, 1).ok_or_else(|| {
            OmError::invalid_argument(format!("{label} requires a SourceData argument"))
        })?;
        let source = self.pivot_source_of(workbook, source, &format!("{label} SourceData"))?;
        let version = match argument(args, 2) {
            Some(version) => version_arg(version, &format!("{label} Version"))?,
            None => DEFAULT_VERSION,
        };
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        let cache = NewCache {
            number: self.next_object_handle,
            source,
            known_changes: state.reference_changes.len(),
            version,
            refresh_on_load: false,
            enable_refresh: true,
            missing_items_limit: None,
        };
        Ok(self.pivot_object(workbook, PivotPart::NewCache(cache)))
    }

    /// The members of a cache that no pivot table shows yet.
    pub(super) fn new_pivot_cache_member(
        &mut self,
        workbook: WorkbookHandle,
        cache: &NewCache,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("PivotCache.{member}");
        no_arguments(&label, args)?;
        Ok(match member {
            "Parent" => {
                let kind = RuntimeObjectKind::Workbook { workbook };
                OmValue::Object(self.register_object(kind))
            }
            "SourceType" => number(XL_DATABASE),
            "SourceData" => OmValue::Text(self.pivot_source_text(&cache.source)?),
            "RefreshOnFileOpen" => OmValue::Bool(cache.refresh_on_load),
            "EnableRefresh" => OmValue::Bool(cache.enable_refresh),
            "SaveData" => OmValue::Bool(true),
            "MissingItemsLimit" => match cache.missing_items_limit {
                Some(limit) => number(limit),
                None => number(XL_MISSING_ITEMS_DEFAULT),
            },
            "OLAP" => OmValue::Bool(false),
            "Index" | "RecordCount" | "RefreshDate" | "RefreshName" | "Refresh" => {
                return Err(OmError::invalid_state(format!(
                    "{label} needs a pivot table that shows the cache"
                )));
            }
            _ => return Err(OmError::unsupported(format!("{label} is not implemented"))),
        })
    }

    pub(super) fn set_new_pivot_cache_member(
        &mut self,
        handle: ObjectHandle,
        (workbook, cache): (WorkbookHandle, &NewCache),
        member: &str,
        value: &OmValue,
    ) -> OmResult<()> {
        let label = format!("PivotCache.{member}");
        let mut cache = cache.clone();
        match member {
            "RefreshOnFileOpen" => cache.refresh_on_load = bool_arg(value, &label)?,
            "EnableRefresh" => cache.enable_refresh = bool_arg(value, &label)?,
            "MissingItemsLimit" => cache.missing_items_limit = missing_items_limit(value, &label)?,
            "SourceData" => {
                cache.source = self.pivot_source_of(workbook, value, &label)?;
                let state = &self.runtime_workbook(workbook)?.loaded.state;
                cache.known_changes = state.reference_changes.len();
            }
            _ => return Err(OmError::unsupported(format!("{label} is not writable"))),
        }
        let part = PivotPart::NewCache(cache);
        let object = RuntimeObjectKind::Pivot { workbook, part };
        self.objects.insert(handle.0, object);
        Ok(())
    }

    /// Puts a new cache into the workbook, with the fields of another one if `like` names one, and
    /// gives its part.
    fn enter_new_cache(
        &mut self,
        workbook: WorkbookHandle,
        new: &NewCache,
        like: Option<&str>,
    ) -> OmResult<String> {
        let loaded = &mut self.editable_workbook(workbook)?.loaded;
        let part_uri = match like {
            Some(like) => loaded.add_pivot_cache_like(like, &new.source, new.known_changes)?,
            None => loaded.add_pivot_cache(&new.source, new.version, new.known_changes)?,
        };
        let mut cache = loaded.read_pivot_cache_definition(&part_uri)?;
        cache.refresh_on_load = new.refresh_on_load;
        cache.enable_refresh = new.enable_refresh;
        cache.missing_items_limit = new.missing_items_limit;
        loaded.write_pivot_cache_options(&cache)?;
        Ok(part_uri)
    }

    /// The objects of a new cache are for its part once it is in the workbook.
    fn settle_new_cache(&mut self, new: &NewCache, part_uri: &str) {
        for object in self.objects.values_mut() {
            if let RuntimeObjectKind::Pivot { part, .. } = object
                && matches!(part, PivotPart::NewCache(own) if own.number == new.number)
            {
                *part = PivotPart::Cache(part_uri.into());
            }
        }
    }

    /// The name of a new pivot table: the one that is wanted, if its sheet does not have it, or
    /// one that the workbook does not have.
    fn new_pivot_table_name(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        wanted: Option<String>,
    ) -> OmResult<String> {
        let runtime = self.runtime_workbook(workbook)?;
        let mut names = BTreeSet::new();
        for sheet in runtime.loaded.state.worksheets() {
            for part in runtime.pivot_table_parts(sheet.id)? {
                let table = runtime.pivot_table(sheet.id, &part)?;
                let has_name = |name: &String| is_same(&table.name, name);
                if sheet.id == sheet_id && wanted.as_ref().is_some_and(has_name) {
                    return Err(OmError::invalid_state(format!(
                        "the worksheet already has a pivot table '{}'",
                        table.name
                    )));
                }
                names.insert(table.name.to_lowercase());
            }
        }
        let mut free = (1_u64..).map(|number| format!("PivotTable{number}"));
        let name = wanted.or_else(|| free.find(|name| !names.contains(&name.to_lowercase())));
        Ok(name.unwrap_or_default())
    }

    /// `PivotCache.CreatePivotTable`, or `PivotTables.Add` with the worksheet that it is for. The
    /// arguments are those after the cache.
    pub(super) fn create_pivot_table(
        &mut self,
        workbook: WorkbookHandle,
        cache: &PivotPart,
        args: &[OmValue],
        (only_sheet, label): (Option<SheetId>, &str),
    ) -> OmResult<OmValue> {
        at_most(label, args, 4)?;
        self.editable_workbook(workbook)?;
        let destination = argument(args, 0).ok_or_else(|| {
            OmError::invalid_argument(format!("{label} requires a TableDestination argument"))
        })?;
        let destination_label = format!("{label} TableDestination");
        let (sheet_id, first_cell) =
            self.pivot_destination(workbook, destination, &destination_label)?;
        if only_sheet.is_some_and(|only| only != sheet_id) {
            return Err(refused(
                &destination_label,
                "must be on the worksheet of the pivot tables",
            ));
        }
        let name = match argument(args, 1) {
            Some(OmValue::Text(name)) if name.is_empty() => None,
            Some(name) => Some(text_arg(name, &format!("{label} TableName"))?),
            None => None,
        };
        let name = self.new_pivot_table_name(workbook, sheet_id, name)?;
        // The records of cells are always read.
        if let Some(read_data) = argument(args, 2) {
            bool_arg(read_data, &format!("{label} ReadData"))?;
        }
        let runtime = self.runtime_workbook(workbook)?;
        let version = match (argument(args, 3), cache) {
            (Some(version), _) => version_arg(version, &format!("{label} DefaultVersion"))?,
            (None, PivotPart::NewCache(cache)) => cache.version,
            (None, PivotPart::Cache(part_uri)) => {
                let version = runtime.pivot_cache(part_uri)?.created_version;
                version.min(LAST_VERSION)
            }
            _ => {
                return Err(OmError::type_mismatch(format!(
                    "{label} needs a PivotCache"
                )));
            }
        };
        let mut captions = Vec::new();
        for sheet in runtime.loaded.state.worksheets() {
            for part in runtime.pivot_table_parts(sheet.id)? {
                let table = runtime.pivot_table(sheet.id, &part)?;
                captions.extend(table.options.data_caption.clone());
            }
        }
        let captions = captions.iter().map(String::as_str);
        let new = NewPivotTable {
            sheet_id,
            name: &name,
            first_cell,
            version,
            data_caption: data_caption(captions, version < DEFAULT_VERSION),
        };
        self.ensure_new_pivot_table_fits(workbook, sheet_id, new.range()?)?;
        let (part_uri, cache_uri) = self.in_one_edit(workbook, |runtime| {
            let (cache_uri, is_new) = match cache {
                PivotPart::NewCache(new) => (runtime.enter_new_cache(workbook, new, None)?, true),
                PivotPart::Cache(part_uri) => {
                    runtime.ensure_pivot_cache(workbook, part_uri)?;
                    (part_uri.to_string(), false)
                }
                _ => return Err(no_cache()),
            };
            let loaded = &mut runtime.editable_workbook(workbook)?.loaded;
            let part_uri = loaded.add_pivot_table(&new, &cache_uri)?;
            if is_new {
                runtime.refresh_cache_parts(workbook, &cache_uri, true)?;
            } else {
                let open = runtime.runtime_workbook(workbook)?;
                let cache = open.pivot_cache(&cache_uri)?;
                let table = open.pivot_table(sheet_id, &part_uri)?;
                let change = TableChange {
                    changes: PivotChanges::none(&table),
                    new: (*table).clone(),
                    old: table,
                };
                runtime.lay_out_pivot_tables(workbook, vec![change], &cache, &cache)?;
            }
            runtime.finish_edit(workbook, true)?;
            Ok((part_uri, cache_uri))
        })?;
        if let PivotPart::NewCache(new) = cache {
            self.settle_new_cache(new, &cache_uri);
        }
        let place = TablePlace {
            sheet_id,
            part_uri: part_uri.as_str().into(),
        };
        Ok(self.pivot_object(workbook, PivotPart::Table(place)))
    }

    /// The cache or pivot table that an argument is.
    fn pivot_part_of(
        &self,
        workbook: WorkbookHandle,
        value: Option<&OmValue>,
        label: &str,
    ) -> OmResult<PivotPart> {
        let expected = || OmError::type_mismatch(format!("{label} needs a PivotCache"));
        let Some(OmValue::Object(handle)) = value else {
            return Err(expected());
        };
        match self.runtime_object(*handle)? {
            RuntimeObjectKind::Pivot {
                workbook: own,
                part,
            } if own == workbook => Ok(part),
            RuntimeObjectKind::Pivot { .. } => Err(OmError::unsupported(format!(
                "{label} cannot use a pivot cache of another workbook"
            ))),
            _ => Err(expected()),
        }
    }

    /// `PivotTables.Add`.
    pub(super) fn add_pivot_table(&mut self, place: Place, args: &[OmValue]) -> OmResult<OmValue> {
        const LABEL: &str = "PivotTables.Add";
        let cache = self.pivot_part_of(place.workbook, args.first(), LABEL)?;
        let context = (Some(place.sheet_id), LABEL);
        self.create_pivot_table(place.workbook, &cache, &args[1..], context)
    }

    // Other data for a pivot table.

    /// `PivotTable.ChangePivotCache`: another cache, or that of another pivot table.
    pub(super) fn change_pivot_cache(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        args: &[OmValue],
    ) -> OmResult<()> {
        const LABEL: &str = "PivotTable.ChangePivotCache";
        let [value] = args else {
            return Err(OmError::invalid_argument(format!(
                "{LABEL} takes one argument"
            )));
        };
        match self.pivot_part_of(workbook, Some(value), LABEL)? {
            PivotPart::NewCache(new) => {
                let cache_uri = self.move_pivot_table_to_new_cache(workbook, place, &new, false)?;
                self.settle_new_cache(&new, &cache_uri);
                Ok(())
            }
            PivotPart::Cache(part_uri) => {
                self.ensure_pivot_cache(workbook, &part_uri)?;
                self.share_pivot_cache(workbook, place, &part_uri, false)
            }
            PivotPart::Table(other) => {
                let other = self.open_pivot_table(workbook, &other)?;
                let cache_uri = other.cache_part_uri.as_deref().ok_or_else(no_cache)?;
                self.share_pivot_cache(workbook, place, cache_uri, false)
            }
            _ => Err(OmError::type_mismatch(format!(
                "{LABEL} needs a PivotCache or a PivotTable"
            ))),
        }
    }

    /// Lets a pivot table show a cache that the workbook does not have yet. Fields with the same
    /// names stay where they are.
    fn move_pivot_table_to_new_cache(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        new: &NewCache,
        keeps_items: bool,
    ) -> OmResult<String> {
        self.editable_workbook(workbook)?;
        let table = self.open_pivot_table(workbook, place)?;
        let old_uri = table.cache_part_uri.clone().ok_or_else(no_cache)?;
        self.ensure_slicers_are_only_for(workbook, &table)?;
        self.in_one_edit(workbook, |runtime| {
            let cache_uri = runtime.enter_new_cache(workbook, new, Some(&old_uri))?;
            let loaded = &mut runtime.editable_workbook(workbook)?.loaded;
            loaded.move_slicers_to_cache(table.sheet_id, &table.name, &cache_uri)?;
            loaded.move_pivot_table_to_cache(&place.part_uri, &cache_uri)?;
            loaded.remove_unused_pivot_caches(&BTreeSet::from([old_uri]))?;
            runtime.refresh_cache_parts(workbook, &cache_uri, keeps_items)?;
            runtime.finish_edit(workbook, true)?;
            Ok(cache_uri)
        })
    }

    /// Lets a pivot table show a cache that the workbook has. `needs_all` is for a cache that has
    /// to have all fields that the table shows.
    pub(super) fn share_pivot_cache(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        cache_uri: &str,
        needs_all: bool,
    ) -> OmResult<()> {
        self.editable_workbook(workbook)?;
        let table = self.open_pivot_table(workbook, place)?;
        let old_uri = table.cache_part_uri.clone().ok_or_else(no_cache)?;
        if old_uri == cache_uri {
            return Ok(());
        }
        self.ensure_slicers_are_only_for(workbook, &table)?;
        let runtime = self.runtime_workbook(workbook)?;
        let old = runtime.pivot_cache(&old_uri)?;
        let new = runtime.pivot_cache_with_records(cache_uri)?;
        for cache in [&old, &new] {
            if matches!(cache.source, PivotSource::External | PivotSource::Unknown) {
                return Err(OmError::invalid_state(
                    "only pivot tables with data from worksheets can get another cache",
                ));
            }
        }
        let is_listed = |field: usize| {
            let field = table.fields.get(field);
            field.is_some_and(|field| !field.items.is_empty())
        };
        let other = other_cache(&old, &new, &is_listed)?;
        if needs_all {
            let is_shown = |field: &usize| shows_field(&table, *field);
            let mut shown = (0..table.fields.len()).filter(is_shown);
            if let Some(missing) = shown.find(|field| !other.fields.contains(&Some(*field))) {
                let name = old.fields.get(missing).map(|field| field.name.as_str());
                return Err(OmError::invalid_state(format!(
                    "the pivot cache has no field '{}', which the pivot table shows",
                    name.unwrap_or_default()
                )));
            }
        }
        let (mut changed, changes) = self.with_pivot_texts(workbook, place.sheet_id, |texts| {
            Ok(refreshed_table(&table, &other, texts))
        })?;
        changed.cache_part_uri = Some(cache_uri.to_string());
        ensure_controls_stay_right(&table, &changed, &other.cache)?;
        self.in_one_edit(workbook, |runtime| {
            let loaded = &mut runtime.editable_workbook(workbook)?.loaded;
            loaded.move_slicers_to_cache(table.sheet_id, &table.name, cache_uri)?;
            loaded.move_pivot_table_to_cache(&place.part_uri, cache_uri)?;
            if other.cache != *new {
                let fields = (0..other.cache.fields.len()).map(Some).collect::<Vec<_>>();
                loaded.write_pivot_cache(&other.cache, &fields)?;
            }
            let change = TableChange {
                old: table,
                new: changed,
                changes,
            };
            runtime.lay_out_pivot_tables(workbook, vec![change], &old, &other.cache)?;
            let loaded = &mut runtime.editable_workbook(workbook)?.loaded;
            loaded.remove_unused_pivot_caches(&BTreeSet::from([old_uri]))?;
            runtime.finish_edit(workbook, true)
        })
    }

    /// Sets `PivotCache.SourceData`: all pivot tables of the cache get the other data.
    pub(super) fn set_pivot_cache_source(
        &mut self,
        workbook: WorkbookHandle,
        cache_uri: &str,
        value: &OmValue,
    ) -> OmResult<()> {
        let source = self.pivot_source_of(workbook, value, "PivotCache.SourceData")?;
        self.in_one_edit(workbook, |runtime| {
            let loaded = &mut runtime.editable_workbook(workbook)?.loaded;
            loaded.set_pivot_source(cache_uri, &source)?;
            runtime.refresh_cache_parts(workbook, cache_uri, true)?;
            runtime.finish_edit(workbook, true)
        })
    }

    /// Sets `PivotTable.SourceData`. Other pivot tables of the same cache keep their data.
    pub(super) fn set_pivot_table_source(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        value: &OmValue,
    ) -> OmResult<()> {
        self.editable_workbook(workbook)?;
        let table = self.open_pivot_table(workbook, place)?;
        let cache_uri = table.cache_part_uri.as_deref().ok_or_else(no_cache)?;
        if self.tables_of_cache(workbook, cache_uri)?.len() == 1 {
            return self.set_pivot_cache_source(workbook, cache_uri, value);
        }
        let source = self.pivot_source_of(workbook, value, "PivotTable.SourceData")?;
        let runtime = self.runtime_workbook(workbook)?;
        let cache = runtime.pivot_cache(cache_uri)?;
        let new = NewCache {
            number: 0,
            source,
            known_changes: runtime.loaded.state.reference_changes.len(),
            version: cache.created_version,
            refresh_on_load: cache.refresh_on_load,
            enable_refresh: cache.enable_refresh,
            missing_items_limit: cache.missing_items_limit,
        };
        self.move_pivot_table_to_new_cache(workbook, place, &new, true)?;
        Ok(())
    }
}

/// Whether a field is on an axis or gives values.
fn shows_field(table: &PivotTable, field: usize) -> bool {
    let number = i64::try_from(field).unwrap_or(i64::MAX);
    let mut axes = table.row_fields.iter().chain(&table.column_fields);
    axes.any(|own| *own == number)
        || table.page_fields.iter().any(|page| page.field == field)
        || table.data_fields.iter().any(|data| data.field == field)
}
