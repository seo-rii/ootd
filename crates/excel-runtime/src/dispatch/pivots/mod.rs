//! Pivot tables and their caches: `Worksheet.PivotTables`, `Workbook.PivotCaches`, their members,
//! and the members of a range that are about them.
//!
//! An object for a pivot table or a cache stands for its part. A field object stands for the
//! field with a name in the source, one for a data field for its place among the data fields, and
//! an item object for a value of its field.

mod caches;
mod changes;
mod creation;
mod fields;
mod filters;
mod items;
mod places;
mod removal;
mod slicers;
mod updates;

use super::super::pivots::{
    Areas, PivotReport, data_field_name, data_field_named, field_name, field_named, item_named,
    value_cell, whole_range,
};
use super::super::{ExcelRuntime, RuntimeObjectKind, XL_CREATOR_CODE};
use super::arguments::{Place, at_most, no_arguments, number, position, refused, text_arg};
use creation::NewCache;
use excel_model::{PIVOT_VALUES_FIELD, PivotTable, PivotValue};
use office_common::{
    CellValue, OmError, OmErrorCode, OmResult, OmValue, RangeArea, RangeSet, Rect, SheetId,
    SheetScope, WorkbookHandle,
};
use std::sync::Arc;

/// `xlDownThenOver` and `xlOverThenDown`.
const XL_DOWN_THEN_OVER: i32 = 1;
const XL_OVER_THEN_DOWN: i32 = 2;

/// The part of a pivot table and the worksheet that it is on.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct TablePlace {
    pub(crate) sheet_id: SheetId,
    pub(crate) part_uri: Arc<str>,
}

/// Which fields of a pivot table a collection has.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum FieldSet {
    All,
    Row,
    Column,
    Page,
    Data,
    Visible,
    Hidden,
    Calculated,
}

/// What a field object stands for.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum FieldKey {
    /// The field with a name in the source.
    Source(String),
    /// A data field, by its place.
    Data(usize),
    /// The names of the data fields, where there are several.
    Values,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ItemSet {
    All,
    Visible,
    Hidden,
}

/// What an item object stands for.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum ItemKey {
    /// All items of a page field, which are an item of their own there.
    Everything,
    /// A value of the source, or a group.
    Value(PivotValue),
    /// A data field, as an item of the field with their names.
    Data(usize),
}

#[derive(Debug, Clone, PartialEq)]
pub(crate) enum PivotPart {
    Caches,
    /// A cache, by its part.
    Cache(Arc<str>),
    /// A cache that no pivot table shows yet.
    NewCache(NewCache),
    Tables(SheetId),
    Table(TablePlace),
    Fields(TablePlace, FieldSet),
    Field(TablePlace, FieldKey),
    Items(TablePlace, FieldKey, ItemSet),
    Item(TablePlace, FieldKey, ItemKey),
    /// The filters by labels and values of a field, or of all fields.
    Filters(TablePlace, Option<FieldKey>),
    /// A filter, by its number.
    Filter(TablePlace, u32),
    SlicerCaches,
    /// The state of a slicer or a timeline, by its part.
    SlicerCache(Arc<str>),
    /// The items of a slicer, all or only those that are selected.
    SlicerItems(Arc<str>, bool),
    /// An item of a slicer, by its value in the source.
    SlicerItem(Arc<str>, PivotValue),
    /// The pivot tables that a slicer filters.
    SlicerTables(Arc<str>),
}

impl PivotPart {
    fn name(&self) -> &'static str {
        match self {
            Self::Caches => "PivotCaches",
            Self::Cache(_) | Self::NewCache(_) => "PivotCache",
            Self::Tables(_) => "PivotTables",
            Self::Table(_) => "PivotTable",
            Self::Fields(_, FieldSet::Calculated) => "CalculatedFields",
            Self::Fields(..) => "PivotFields",
            Self::Field(..) => "PivotField",
            Self::Items(..) => "PivotItems",
            Self::Item(..) => "PivotItem",
            Self::Filters(..) => "PivotFilters",
            Self::Filter(..) => "PivotFilter",
            Self::SlicerCaches => "SlicerCaches",
            Self::SlicerCache(_) => "SlicerCache",
            Self::SlicerItems(..) => "SlicerItems",
            Self::SlicerItem(..) => "SlicerItem",
            Self::SlicerTables(_) => "SlicerPivotTables",
        }
    }

    /// The worksheet that the object is on, if it is on one.
    pub(crate) fn sheet_id(&self) -> Option<SheetId> {
        match self {
            Self::Caches
            | Self::Cache(_)
            | Self::NewCache(_)
            | Self::SlicerCaches
            | Self::SlicerCache(_)
            | Self::SlicerItems(..)
            | Self::SlicerItem(..)
            | Self::SlicerTables(_) => None,
            Self::Tables(sheet_id) => Some(*sheet_id),
            Self::Table(place)
            | Self::Fields(place, _)
            | Self::Field(place, _)
            | Self::Items(place, ..)
            | Self::Item(place, ..)
            | Self::Filters(place, _)
            | Self::Filter(place, _) => Some(place.sheet_id),
        }
    }
}

/// The pivot table objects that a member of a range gives.
const RANGE_MEMBERS: [&str; 3] = ["PivotField", "PivotItem", "PivotTable"];

fn not_found(message: impl Into<String>) -> OmError {
    OmError::new(OmErrorCode::NotFound, message)
}

fn no_cache() -> OmError {
    OmError::invalid_state("the workbook does not have the cache of the pivot table")
}

fn is_same(left: &str, right: &str) -> bool {
    left.to_lowercase() == right.to_lowercase()
}

/// The one argument of `Item`.
fn index_of<'a>(args: &'a [OmValue], label: &str) -> OmResult<&'a OmValue> {
    let [index] = args else {
        return Err(OmError::invalid_argument(format!(
            "{label} takes one Index argument"
        )));
    };
    Ok(index)
}

fn text_or_empty(text: Option<&String>) -> OmValue {
    OmValue::Text(text.cloned().unwrap_or_default())
}

impl ExcelRuntime {
    fn pivot_object(&mut self, workbook: WorkbookHandle, part: PivotPart) -> OmValue {
        let kind = RuntimeObjectKind::Pivot { workbook, part };
        OmValue::Object(self.register_object(kind))
    }

    /// The pivot table members of objects that are no pivot tables, and all members of those that
    /// are.
    pub(crate) fn pivot_member(
        &mut self,
        object: &RuntimeObjectKind,
        member: &str,
        args: &[OmValue],
        is_call: bool,
    ) -> Option<OmResult<OmValue>> {
        Some(match object {
            RuntimeObjectKind::Workbook { workbook } if member == "PivotCaches" => {
                match args.is_empty() {
                    true => Ok(self.pivot_object(*workbook, PivotPart::Caches)),
                    false => self.pivot_cache_item(*workbook, args),
                }
            }
            RuntimeObjectKind::Workbook { workbook } if member == "SlicerCaches" => {
                match args.is_empty() {
                    true => Ok(self.pivot_object(*workbook, PivotPart::SlicerCaches)),
                    false => self.slicer_cache_item(*workbook, args),
                }
            }
            RuntimeObjectKind::Worksheet { workbook, sheet_id } if member == "PivotTables" => {
                self.worksheet_pivot_tables(*workbook, *sheet_id, args)
            }
            RuntimeObjectKind::Range {
                workbook, range, ..
            } if RANGE_MEMBERS.contains(&member) => {
                self.pivot_member_of_range(*workbook, range, member, args)
            }
            RuntimeObjectKind::Pivot { workbook, part } => {
                self.dispatch_pivot(*workbook, part, member, args, is_call)
            }
            _ => return None,
        })
    }

    fn dispatch_pivot(
        &mut self,
        workbook: WorkbookHandle,
        part: &PivotPart,
        member: &str,
        args: &[OmValue],
        _is_call: bool,
    ) -> OmResult<OmValue> {
        let label = format!("{}.{member}", part.name());
        match member {
            "Application" => {
                no_arguments(&label, args)?;
                return Ok(OmValue::Object(self.root_application()));
            }
            "Creator" => {
                no_arguments(&label, args)?;
                return Ok(number(XL_CREATOR_CODE));
            }
            _ => {}
        }
        match part {
            PivotPart::Caches => self.pivot_caches_member(workbook, member, args),
            PivotPart::Cache(_) | PivotPart::NewCache(_) if member == "CreatePivotTable" => {
                self.create_pivot_table(workbook, part, args, (None, &label))
            }
            PivotPart::Cache(part_uri) => self.pivot_cache_member(workbook, part_uri, member, args),
            PivotPart::NewCache(cache) => {
                self.new_pivot_cache_member(workbook, cache, member, args)
            }
            PivotPart::Tables(sheet_id) => {
                let place = Place {
                    workbook,
                    sheet_id: *sheet_id,
                };
                self.pivot_tables_member(place, member, args)
            }
            PivotPart::Table(table) => self.pivot_table_member(workbook, table, member, args),
            PivotPart::Fields(table, set) => {
                self.pivot_fields_member(workbook, table, *set, member, args)
            }
            PivotPart::Field(table, field) => {
                self.pivot_field_member(workbook, table, field, member, args)
            }
            PivotPart::Items(table, field, set) => {
                self.pivot_items_member(workbook, (table, field, *set), member, args)
            }
            PivotPart::Item(table, field, item) => {
                self.pivot_item_member(workbook, (table, field, item), member, args)
            }
            PivotPart::Filters(table, field) => {
                self.pivot_filters_member(workbook, (table, field.as_ref()), member, args)
            }
            PivotPart::Filter(table, id) => {
                self.pivot_filter_member(workbook, (table, *id), member, args)
            }
            PivotPart::SlicerCaches => self.slicer_caches_member(workbook, member, args),
            PivotPart::SlicerCache(slicer) => {
                self.slicer_cache_member(workbook, slicer, member, args)
            }
            PivotPart::SlicerItems(slicer, only_visible) => {
                self.slicer_items_member(workbook, (slicer, *only_visible), member, args)
            }
            PivotPart::SlicerItem(slicer, value) => {
                self.slicer_item_member(workbook, (slicer, value), member, args)
            }
            PivotPart::SlicerTables(slicer) => {
                self.slicer_tables_member(workbook, slicer, member, args)
            }
        }
    }

    /// `Worksheet.PivotTables`, or the pivot table that its argument names.
    fn worksheet_pivot_tables(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        self.ensure_grid_worksheet(workbook, sheet_id, "Worksheet.PivotTables")?;
        if args.is_empty() {
            return Ok(self.pivot_object(workbook, PivotPart::Tables(sheet_id)));
        }
        self.pivot_table_item(Place { workbook, sheet_id }, args)
    }

    fn pivot_table_item(&mut self, place: Place, args: &[OmValue]) -> OmResult<OmValue> {
        let index = index_of(args, "PivotTables.Item")?;
        let runtime = self.runtime_workbook(place.workbook)?;
        let parts = runtime.pivot_table_parts(place.sheet_id)?;
        let part_uri = match index {
            OmValue::Text(name) => {
                let mut found = None;
                for part in &parts {
                    let table = runtime.pivot_table(place.sheet_id, part)?;
                    if is_same(&table.name, name) {
                        found = Some(part);
                        break;
                    }
                }
                let missing = || not_found(format!("the worksheet has no pivot table '{name}'"));
                found.ok_or_else(missing)?
            }
            _ => &parts[position(index, "PivotTables.Item Index", parts.len())?],
        };
        let table = TablePlace {
            sheet_id: place.sheet_id,
            part_uri: part_uri.as_str().into(),
        };
        Ok(self.pivot_object(place.workbook, PivotPart::Table(table)))
    }

    fn pivot_tables_member(
        &mut self,
        place: Place,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let Place { workbook, sheet_id } = place;
        match member {
            "Item" | "_Default" => self.pivot_table_item(place, args),
            "Add" => self.add_pivot_table(place, args),
            "Count" => {
                no_arguments("PivotTables.Count", args)?;
                let parts = self
                    .runtime_workbook(workbook)?
                    .pivot_table_parts(sheet_id)?;
                Ok(number(parts.len() as u32))
            }
            "Parent" => {
                no_arguments("PivotTables.Parent", args)?;
                let sheet = self.register_worksheet_handle(workbook, sheet_id);
                Ok(OmValue::Object(sheet.0))
            }
            _ => Err(OmError::unsupported(format!(
                "PivotTables.{member} is not implemented"
            ))),
        }
    }

    /// The pivot table of a part as it is now.
    fn open_pivot_table(
        &self,
        workbook: WorkbookHandle,
        table: &TablePlace,
    ) -> OmResult<Arc<PivotTable>> {
        let runtime = self.runtime_workbook(workbook)?;
        if !runtime.loaded.package.contains(&table.part_uri) {
            return Err(not_found("the pivot table does not exist any more"));
        }
        runtime.pivot_table(table.sheet_id, &table.part_uri)
    }

    fn open_pivot_report(
        &self,
        workbook: WorkbookHandle,
        table: &TablePlace,
    ) -> OmResult<PivotReport> {
        let table = self.open_pivot_table(workbook, table)?;
        let report = self.runtime_workbook(workbook)?.pivot_report(table)?;
        report.ok_or_else(no_cache)
    }

    /// Areas of a worksheet as one range object, or nothing if there are none.
    fn pivot_range(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        areas: impl IntoIterator<Item = Rect>,
        label: &str,
    ) -> OmResult<OmValue> {
        let areas = areas.into_iter();
        let areas = areas.map(|rect| RangeArea::new(SheetScope::Single(sheet_id), rect));
        let areas = areas.collect::<OmResult<Vec<_>>>()?;
        if areas.is_empty() {
            return Err(OmError::invalid_state(format!("{label} has no cells")));
        }
        let workbook_id = self.workbook_model(workbook)?.id;
        let range = RangeSet::new(workbook_id, areas)?;
        let handle = self.register_range_set_handle(workbook, range);
        Ok(OmValue::Object(handle.0))
    }

    fn pivot_table_member(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("PivotTable.{member}");
        let fields = match member {
            "PivotFields" => Some(FieldSet::All),
            "RowFields" => Some(FieldSet::Row),
            "ColumnFields" => Some(FieldSet::Column),
            "PageFields" => Some(FieldSet::Page),
            "DataFields" => Some(FieldSet::Data),
            "VisibleFields" => Some(FieldSet::Visible),
            "HiddenFields" => Some(FieldSet::Hidden),
            "CalculatedFields" => Some(FieldSet::Calculated),
            _ => None,
        };
        if let Some(set) = fields {
            if !args.is_empty() {
                return self.pivot_field_item(workbook, place, set, args);
            }
            self.open_pivot_report(workbook, place)?;
            return Ok(self.pivot_object(workbook, PivotPart::Fields(place.clone(), set)));
        }
        if member == "GetPivotData" {
            return self.pivot_data(workbook, place, args);
        }
        if member == "ActiveFilters" {
            if !args.is_empty() {
                return self.pivot_filter_item(workbook, (place, None), args);
            }
            let part = PivotPart::Filters(place.clone(), None);
            return Ok(self.pivot_object(workbook, part));
        }
        if let Some(result) = self.pivot_table_method(workbook, place, member, args) {
            return result;
        }
        no_arguments(&label, args)?;
        let table = self.open_pivot_table(workbook, place)?;
        if member == "RefreshTable" {
            let cache = table.cache_part_uri.as_deref().ok_or_else(no_cache)?;
            self.refresh_pivot_cache(workbook, cache)?;
            return Ok(OmValue::Bool(true));
        }
        let options = &table.options;
        let areas = Areas::of(&table);
        let range = match member {
            "TableRange1" => Some(Some(table.location.range)),
            "TableRange2" => Some(Some(whole_range(&table))),
            "DataBodyRange" => Some(areas.body()),
            "RowRange" => Some(areas.rows()),
            "ColumnRange" => Some(areas.columns()),
            "PageRange" => Some(table.page_range()),
            "DataLabelRange" => {
                let report = self.open_pivot_report(workbook, place)?;
                let field = fields::FieldRef::Data(0);
                let cells = fields::label_cells(&report, field)?;
                return self.pivot_range(workbook, place.sheet_id, cells, &label);
            }
            _ => None,
        };
        if let Some(range) = range {
            return self.pivot_range(workbook, place.sheet_id, range, &label);
        }
        Ok(match member {
            "Name" | "Value" | "_Default" => OmValue::Text(table.name.clone()),
            "Parent" => {
                let sheet = self.register_worksheet_handle(workbook, place.sheet_id);
                OmValue::Object(sheet.0)
            }
            "PivotCache" | "CacheIndex" | "SourceData" | "RefreshDate" | "RefreshName"
            | "SaveData" => {
                let part_uri = table.cache_part_uri.as_deref().ok_or_else(no_cache)?;
                if member == "PivotCache" {
                    let part = PivotPart::Cache(part_uri.into());
                    return Ok(self.pivot_object(workbook, part));
                }
                let member = if member == "CacheIndex" {
                    "Index"
                } else {
                    member
                };
                return self.pivot_cache_member(workbook, part_uri, member, args);
            }
            "DataPivotField" => {
                let part = PivotPart::Field(place.clone(), FieldKey::Values);
                self.pivot_object(workbook, part)
            }
            // These are named after the lines that they are in, as the file is after the lines
            // that they add up.
            "RowGrand" => OmValue::Bool(options.has_total_column),
            "ColumnGrand" => OmValue::Bool(options.has_total_row),
            "NullString" => text_or_empty(options.missing_caption.as_ref()),
            "DisplayNullString" => OmValue::Bool(options.show_missing),
            "ErrorString" => text_or_empty(options.error_caption.as_ref()),
            "DisplayErrorString" => OmValue::Bool(options.show_error),
            "GrandTotalName" => {
                let own = options.grand_total_caption.clone();
                OmValue::Text(own.unwrap_or_else(|| "Grand Total".to_string()))
            }
            "CompactLayoutRowHeader" => {
                let own = options.row_header_caption.clone();
                OmValue::Text(own.unwrap_or_else(|| "Row Labels".to_string()))
            }
            "CompactLayoutColumnHeader" => {
                let own = options.column_header_caption.clone();
                OmValue::Text(own.unwrap_or_else(|| "Column Labels".to_string()))
            }
            // The part has what is added to one character.
            "CompactRowIndent" => number(options.indent + 1),
            "TableStyle2" => text_or_empty(table.style.name.as_ref()),
            "ShowTableStyleRowHeaders" => OmValue::Bool(table.style.shows_row_headers),
            "ShowTableStyleColumnHeaders" => OmValue::Bool(table.style.shows_column_headers),
            "ShowTableStyleRowStripes" => OmValue::Bool(table.style.shows_row_stripes),
            "ShowTableStyleColumnStripes" => OmValue::Bool(table.style.shows_column_stripes),
            "ShowTableStyleLastColumn" => OmValue::Bool(table.style.shows_last_column),
            "ShowValuesRow" => OmValue::Bool(!options.hides_values_row),
            "PreserveFormatting" => OmValue::Bool(options.preserve_formatting),
            "HasAutoFormat" => OmValue::Bool(options.adjusts_columns),
            "MergeLabels" => OmValue::Bool(options.merge_items),
            "PageFieldOrder" => number(if options.page_over_then_down {
                XL_OVER_THEN_DOWN
            } else {
                XL_DOWN_THEN_OVER
            }),
            "PageFieldWrapCount" => number(options.page_wrap),
            "SubtotalHiddenPageItems" => OmValue::Bool(options.subtotal_hidden_items),
            "DisplayFieldCaptions" => OmValue::Bool(options.show_headers),
            "DisplayEmptyRow" => OmValue::Bool(options.show_empty_rows),
            "DisplayEmptyColumn" => OmValue::Bool(options.show_empty_columns),
            "InGridDropZones" => OmValue::Bool(options.grid_drop_zones),
            "AllowMultipleFilters" => OmValue::Bool(options.multiple_field_filters),
            "SortUsingCustomLists" => OmValue::Bool(options.custom_list_sort),
            "FieldListSortAscending" => OmValue::Bool(options.field_list_ascending),
            "EnableDrilldown" => OmValue::Bool(options.enable_drill),
            "Version" => number(options.created_version),
            "ManualUpdate" => OmValue::Bool(false),
            _ => {
                return Err(OmError::unsupported(format!("{label} is not implemented")));
            }
        })
    }

    /// `PivotTable.GetPivotData`: the cell with a value, as `GETPIVOTDATA` finds it.
    fn pivot_data(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        const LABEL: &str = "PivotTable.GetPivotData";
        at_most(LABEL, args, 29)?;
        let args = args
            .iter()
            .filter(|arg| !super::super::om_value_is_omitted(arg));
        let args = args.collect::<Vec<_>>();
        let report = self.open_pivot_report(workbook, place)?;
        let (data_field, pairs) = match args.split_first() {
            None => (String::new(), &[][..]),
            Some((data_field, pairs)) => (text_arg(data_field, LABEL)?, pairs),
        };
        let mut named = Vec::new();
        for pair in pairs.chunks(2) {
            let [field, item] = pair else {
                return Err(refused(LABEL, "needs an item for each field"));
            };
            let item = match item {
                OmValue::Text(text) => CellValue::Text(text.clone()),
                OmValue::Number(number) => CellValue::Number(*number),
                OmValue::Bool(flag) => CellValue::Bool(*flag),
                _ => return Err(OmError::type_mismatch(format!("{LABEL} needs item names"))),
            };
            named.push((text_arg(field, LABEL)?, item));
        }
        let number_of = self.numbers_in_text(workbook)?;
        let item_of = |field: usize, item: &CellValue| match item {
            CellValue::Text(name) => {
                let field = fields::FieldRef::Source(field);
                let items = items::items_in(&report, field, ItemSet::All);
                let item = self.named_pivot_item(workbook, &report, (field, &items), name);
                item.ok().flatten()
            }
            _ => item_named(&report, field, item, &number_of),
        };
        let cell = value_cell(&report, &data_field, &named, &item_of)?;
        let (row, column) = cell.ok_or_else(|| {
            OmError::invalid_state("the pivot table does not show a value for these items")
        })?;
        let cell = Rect::single_cell(row, column);
        self.pivot_range(workbook, place.sheet_id, [cell], LABEL)
    }

    /// Reads a number or a date in a text, as it is typed into a cell.
    fn numbers_in_text(
        &self,
        workbook: WorkbookHandle,
    ) -> OmResult<impl Fn(&str) -> Option<f64> + use<>> {
        let context = self.calc_context(workbook)?;
        let locale = self.environment.locale;
        Ok(move |text: &str| {
            let value = super::super::calc::entered_value(text, &context, locale).value;
            match value {
                CellValue::Number(number) => Some(number),
                _ => None,
            }
        })
    }

    /// `Range.PivotTable`, `Range.PivotField`, and `Range.PivotItem`: what the upper left cell of
    /// a range belongs to.
    fn pivot_member_of_range(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("Range.{member}");
        no_arguments(&label, args)?;
        let area = range.areas()[0];
        let SheetScope::Single(sheet_id) = area.scope else {
            return Err(OmError::unsupported(format!("{label} needs one worksheet")));
        };
        let (row, column) = (area.rect.row_first, area.rect.col_first);
        let runtime = self.runtime_workbook(workbook)?;
        let table = runtime.pivot_table_over(sheet_id, row, column)?;
        let missing = |what: &str| OmError::invalid_state(format!("the cell is in no {what}"));
        let table = table.ok_or_else(|| missing("pivot table"))?;
        let place = TablePlace {
            sheet_id,
            part_uri: table.part_uri.as_str().into(),
        };
        if member == "PivotTable" {
            return Ok(self.pivot_object(workbook, PivotPart::Table(place)));
        }
        let report = runtime.pivot_report(table)?;
        let report = report.ok_or_else(|| missing("pivot table with a cache"))?;
        let part = if member == "PivotField" {
            let field = fields::field_at(&report, row, column)?;
            let field = field.ok_or_else(|| missing("pivot field"))?;
            PivotPart::Field(place, fields::key_of(&report, field))
        } else {
            let label = Areas::of(&report.table).item_labels();
            let mut label = label
                .iter()
                .filter(|cell| (cell.row, cell.column) == (row, column));
            let cell = label.next().ok_or_else(|| missing("pivot item"))?;
            let field = fields::FieldRef::of_axis(cell.field);
            let item = items::key_of(&report, field, cell.item);
            let item = item.ok_or_else(|| missing("pivot item"))?;
            PivotPart::Item(place, fields::key_of(&report, field), item)
        };
        Ok(self.pivot_object(workbook, part))
    }
}
