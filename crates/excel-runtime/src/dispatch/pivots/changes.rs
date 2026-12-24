//! What programs change in pivot tables: the members that can be set, and the methods that do more
//! than one of these at once.

use super::super::super::pivots::{EditedTable, Named, TableEditor, item_text};
use super::super::super::{ExcelRuntime, RuntimeObjectKind};
use super::super::arguments::{
    argument, at_most, bool_arg, integer_arg, no_arguments, position, refused, text_arg,
};
use super::super::tables::PIVOT_STYLES;
use super::caches::missing_items_limit;
use super::fields::{
    CALCULATIONS, FUNCTIONS, FieldRef, XL_AT_BOTTOM, XL_AT_TOP, XL_AUTOMATIC, XL_BOTTOM, XL_MANUAL,
    XL_OUTLINE, XL_TABULAR, XL_TOP, field_of, key_of, orientation,
};
use super::items::{EVERYTHING, items_in, place_of};
use super::updates::TableChange;
use super::{
    FieldKey, ItemKey, ItemSet, PivotPart, TablePlace, XL_DOWN_THEN_OVER, XL_OVER_THEN_DOWN,
    is_same, not_found,
};
use crate::calc::CellFormats;
use excel_model::{
    PIVOT_VALUES_FIELD, PivotAxis, PivotBaseItem, PivotChanges, PivotReportForm, PivotShowAs,
    PivotSort, PivotSubtotal, PivotTable, PivotTop, PivotTopKind,
};
use office_common::{CellValue, ObjectHandle, OmError, OmResult, OmValue, WorkbookHandle};

/// `XlPivotFieldOrientation`.
const XL_HIDDEN: i32 = 0;
const XL_ROW_FIELD: i32 = 1;
const XL_COLUMN_FIELD: i32 = 2;
const XL_PAGE_FIELD: i32 = 3;
const XL_DATA_FIELD: i32 = 4;

/// `XlLayoutRowType`.
const XL_COMPACT_ROW: i32 = 0;
const XL_TABULAR_ROW: i32 = 1;
const XL_OUTLINE_ROW: i32 = 2;

/// `XlPivotFieldRepeatLabels`.
const XL_DO_NOT_REPEAT_LABELS: i32 = 1;
const XL_REPEAT_LABELS: i32 = 2;

/// The number of the format `0.00%`, which shares of a total get.
const PERCENT_FORMAT: u32 = 10;
/// The most characters that labels can be indented by.
const LARGEST_INDENT: i32 = 127;

fn not_writable(label: &str) -> OmError {
    OmError::unsupported(format!("{label} is not writable"))
}

/// A text that can also be given as a number or a truth value.
pub(super) fn any_text(value: &OmValue, label: &str) -> OmResult<String> {
    match value {
        OmValue::Text(text) => Ok(text.clone()),
        OmValue::Number(number) => Ok(CellValue::number_lexical(*number)),
        OmValue::Bool(flag) => Ok(if *flag { "TRUE" } else { "FALSE" }.to_string()),
        _ => Err(OmError::type_mismatch(format!("{label} must be text"))),
    }
}

/// The names in an argument that has one name or an array of them.
fn names_in(value: &OmValue, label: &str) -> OmResult<Vec<String>> {
    match value {
        OmValue::Array(array) => array
            .values
            .iter()
            .map(|name| text_arg(name, label))
            .collect(),
        _ => Ok(vec![text_arg(value, label)?]),
    }
}

/// One of the values of an enumeration, by its number.
fn one_of<T: Copy>(names: &[(T, i32)], value: &OmValue, label: &str) -> OmResult<T> {
    let number = integer_arg(value, label)?;
    let mut names = names.iter();
    let found = names.find(|(_, own)| *own == number);
    found
        .map(|(value, _)| *value)
        .ok_or_else(|| refused(label, "is out of range"))
}

fn shows_percents(show_as: PivotShowAs) -> bool {
    matches!(
        show_as,
        PivotShowAs::Percent
            | PivotShowAs::PercentDifference
            | PivotShowAs::PercentOfRow
            | PivotShowAs::PercentOfColumn
            | PivotShowAs::PercentOfTotal
            | PivotShowAs::PercentOfParentRow
            | PivotShowAs::PercentOfParentColumn
            | PivotShowAs::PercentOfParent
            | PivotShowAs::PercentOfRunningTotal
    )
}

/// The axis of an orientation that is one.
fn axis_of(orientation: i32) -> Option<PivotAxis> {
    match orientation {
        XL_ROW_FIELD => Some(PivotAxis::Row),
        XL_COLUMN_FIELD => Some(PivotAxis::Column),
        XL_PAGE_FIELD => Some(PivotAxis::Page),
        _ => None,
    }
}

impl ExcelRuntime {
    /// Changes one pivot table and makes its cells anew. Nothing is written if nothing changed.
    pub(super) fn change_pivot_table<T>(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        change: impl FnOnce(&mut TableEditor<'_>) -> OmResult<T>,
    ) -> OmResult<T> {
        self.editable_workbook(workbook)?;
        let report = self.open_pivot_report(workbook, place)?;
        let runtime = self.runtime_workbook(workbook)?;
        let cache = runtime.pivot_cache_with_records(&report.cache.part_uri)?;
        let (result, edited) = self.with_pivot_texts(workbook, place.sheet_id, |texts| {
            let mut editor = TableEditor::new(&report.table, &cache, texts);
            let result = change(&mut editor)?;
            Ok((result, editor.finish()))
        })?;
        let EditedTable {
            table,
            changes,
            cache: new_cache,
        } = edited;
        let old = report.table;
        if table == *old && new_cache.is_none() {
            return Ok(result);
        }
        self.ensure_slicers_stay_right(workbook, &old, &table)?;
        let new_places = changes.data_fields.clone();
        self.in_one_edit(workbook, |runtime| {
            if let Some(cache) = &new_cache {
                let fields = (0..cache.fields.len()).map(Some).collect::<Vec<_>>();
                let loaded = &mut runtime.editable_workbook(workbook)?.loaded;
                loaded.write_pivot_cache(cache, &fields)?;
            }
            let change = TableChange {
                old,
                new: table,
                changes,
            };
            let new_cache = new_cache.as_ref().unwrap_or(&cache);
            runtime.lay_out_pivot_tables(workbook, vec![change], &cache, new_cache)?;
            runtime.finish_edit(workbook, true)
        })?;
        self.move_data_field_objects(workbook, place, &new_places);
        Ok(result)
    }

    /// Changes something about a pivot table that its cells do not show.
    fn restate_pivot_table(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        change: impl FnOnce(&mut PivotTable),
    ) -> OmResult<()> {
        self.editable_workbook(workbook)?;
        let old = self.open_pivot_table(workbook, place)?;
        let mut new = (*old).clone();
        change(&mut new);
        if new == *old {
            return Ok(());
        }
        self.in_one_edit(workbook, |runtime| {
            let loaded = &mut runtime.editable_workbook(workbook)?.loaded;
            loaded.write_pivot_table(&new, &PivotChanges::none(&old))?;
            runtime.finish_edit(workbook, true)
        })
    }

    /// Slicers have the items that they show in parts of their own.
    fn ensure_slicers_stay_right(
        &self,
        workbook: WorkbookHandle,
        old: &PivotTable,
        new: &PivotTable,
    ) -> OmResult<()> {
        let mut fields = old.fields.iter().zip(&new.fields);
        let has_same_items = fields.all(|(old, new)| old.items == new.items)
            && old.page_fields == new.page_fields
            && old.filters == new.filters;
        let loaded = &self.runtime_workbook(workbook)?.loaded;
        if has_same_items || !loaded.has_slicers_of(&old.name)? {
            return Ok(());
        }
        Err(OmError::unsupported(format!(
            "the pivot table '{}' has slicers, which cannot follow other items yet",
            old.name
        )))
    }

    /// The objects for data fields stand for places, which can be others after a change.
    fn move_data_field_objects(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        places: &[Option<usize>],
    ) {
        let mut same = places.iter().enumerate();
        if same.all(|(old, new)| *new == Some(old)) {
            return;
        }
        for object in self.objects.values_mut() {
            let RuntimeObjectKind::Pivot {
                workbook: own,
                part,
            } = object
            else {
                continue;
            };
            let (table, data_field) = match part {
                PivotPart::Field(table, FieldKey::Data(data_field))
                | PivotPart::Item(table, _, ItemKey::Data(data_field)) => (table, data_field),
                _ => continue,
            };
            if *own == workbook && table == place {
                let new = places.get(*data_field).copied().flatten();
                // There is no such place for one that is gone.
                *data_field = new.unwrap_or(usize::MAX);
            }
        }
    }

    /// Sets a member of a pivot table object.
    pub(crate) fn set_pivot_member(
        &mut self,
        handle: ObjectHandle,
        (workbook, part): (WorkbookHandle, &PivotPart),
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        let label = format!("{}.{member}", part.name());
        if member != "Subtotals" {
            no_arguments(&label, args)?;
        }
        match part {
            PivotPart::Table(place) => self.set_pivot_table_member(workbook, place, member, value),
            PivotPart::Field(place, key) => {
                let field = (place, key);
                if member == "Orientation" {
                    let key = self.set_orientation(workbook, field, value)?;
                    // The object is for the field in its new place from then on.
                    let part = PivotPart::Field(place.clone(), key);
                    let object = RuntimeObjectKind::Pivot { workbook, part };
                    self.objects.insert(handle.0, object);
                    return Ok(());
                }
                self.set_pivot_field_member(workbook, field, member, value, args)
            }
            PivotPart::Item(place, key, item) => {
                self.set_pivot_item_member(workbook, (place, key, item), member, value)
            }
            PivotPart::Cache(part_uri) => {
                self.set_pivot_cache_member(workbook, part_uri, member, value)
            }
            PivotPart::NewCache(cache) => {
                self.set_new_pivot_cache_member(handle, (workbook, cache), member, value)
            }
            _ => Err(not_writable(&label)),
        }
    }

    // The table.

    fn rename_pivot_table(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        name: &str,
    ) -> OmResult<()> {
        let old = self.open_pivot_table(workbook, place)?;
        if old.name == name {
            return Ok(());
        }
        let runtime = self.runtime_workbook(workbook)?;
        for part in runtime.pivot_table_parts(place.sheet_id)? {
            let other = runtime.pivot_table(place.sheet_id, &part)?;
            if *part != *place.part_uri && is_same(&other.name, name) {
                return Err(OmError::invalid_state(format!(
                    "the worksheet already has a pivot table '{name}'"
                )));
            }
        }
        if runtime.loaded.has_slicers_of(&old.name)? {
            return Err(OmError::unsupported(
                "a pivot table with slicers cannot get another name yet",
            ));
        }
        self.editable_workbook(workbook)?;
        self.in_one_edit(workbook, |runtime| {
            let loaded = &mut runtime.editable_workbook(workbook)?.loaded;
            loaded.rename_pivot_chart_sources(place.sheet_id, &old.name, Some(name))?;
            let mut new = (*old).clone();
            new.name = name.to_string();
            loaded.write_pivot_table(&new, &PivotChanges::none(&old))?;
            runtime.finish_edit(workbook, true)
        })
    }

    fn set_pivot_table_member(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        member: &str,
        value: &OmValue,
    ) -> OmResult<()> {
        let label = format!("PivotTable.{member}");
        let flag = || bool_arg(value, &label);
        // First what the cells do not show.
        match member {
            "Name" | "Value" | "_Default" => {
                return self.rename_pivot_table(workbook, place, &text_arg(value, &label)?);
            }
            "SourceData" => return self.set_pivot_table_source(workbook, place, value),
            "CacheIndex" => {
                let caches = self.pivot_cache_uris(workbook)?;
                let cache = &caches[position(value, &label, caches.len())?];
                return self.share_pivot_cache(workbook, place, cache, true);
            }
            "ManualUpdate" => {
                // Every change is made at once, which leaves nothing for later.
                flag()?;
                self.open_pivot_table(workbook, place)?;
                return Ok(());
            }
            "TableStyle2" => {
                let runtime = self.runtime_workbook(workbook)?;
                let name = runtime.table_style(value, &PIVOT_STYLES, &label)?;
                return self.restate_pivot_table(workbook, place, |table| table.style.name = name);
            }
            _ => {}
        }
        let style: Option<fn(&mut PivotTable) -> &mut bool> = match member {
            "ShowTableStyleRowHeaders" => Some(|table| &mut table.style.shows_row_headers),
            "ShowTableStyleColumnHeaders" => Some(|table| &mut table.style.shows_column_headers),
            "ShowTableStyleRowStripes" => Some(|table| &mut table.style.shows_row_stripes),
            "ShowTableStyleColumnStripes" => Some(|table| &mut table.style.shows_column_stripes),
            "ShowTableStyleLastColumn" => Some(|table| &mut table.style.shows_last_column),
            "HasAutoFormat" => Some(|table| &mut table.options.adjusts_columns),
            "PreserveFormatting" => Some(|table| &mut table.options.preserve_formatting),
            "AllowMultipleFilters" => Some(|table| &mut table.options.multiple_field_filters),
            "SortUsingCustomLists" => Some(|table| &mut table.options.custom_list_sort),
            "FieldListSortAscending" => Some(|table| &mut table.options.field_list_ascending),
            "EnableDrilldown" => Some(|table| &mut table.options.enable_drill),
            _ => None,
        };
        if let Some(own) = style {
            let value = flag()?;
            return self.restate_pivot_table(workbook, place, |table| *own(table) = value);
        }
        self.change_pivot_table(workbook, place, |editor| {
            let options = &mut editor.table.options;
            match member {
                "RowGrand" => options.has_total_column = flag()?,
                "ColumnGrand" => options.has_total_row = flag()?,
                "NullString" => options.missing_caption = Some(any_text(value, &label)?),
                "DisplayNullString" => options.show_missing = flag()?,
                "ErrorString" => options.error_caption = Some(any_text(value, &label)?),
                "DisplayErrorString" => options.show_error = flag()?,
                "GrandTotalName" => options.grand_total_caption = Some(text_arg(value, &label)?),
                "CompactLayoutRowHeader" => {
                    options.row_header_caption = Some(text_arg(value, &label)?);
                }
                "CompactLayoutColumnHeader" => {
                    options.column_header_caption = Some(text_arg(value, &label)?);
                }
                "CompactRowIndent" => {
                    let indent = integer_arg(value, &label)?;
                    if !(1..=LARGEST_INDENT).contains(&indent) {
                        return Err(refused(&label, "is out of range"));
                    }
                    options.indent = indent as u32 - 1;
                }
                "MergeLabels" => options.merge_items = flag()?,
                "DisplayFieldCaptions" => options.show_headers = flag()?,
                "DisplayEmptyRow" => options.show_empty_rows = flag()?,
                "DisplayEmptyColumn" => options.show_empty_columns = flag()?,
                "InGridDropZones" => options.grid_drop_zones = flag()?,
                "ShowValuesRow" => options.hides_values_row = !flag()?,
                "SubtotalHiddenPageItems" => options.subtotal_hidden_items = flag()?,
                "PageFieldOrder" => {
                    let orders = [(false, XL_DOWN_THEN_OVER), (true, XL_OVER_THEN_DOWN)];
                    options.page_over_then_down = one_of(&orders, value, &label)?;
                }
                "PageFieldWrapCount" => {
                    let count = integer_arg(value, &label)?;
                    options.page_wrap =
                        u32::try_from(count).map_err(|_| refused(&label, "is out of range"))?;
                }
                _ => return Err(not_writable(&label)),
            }
            Ok(())
        })
    }

    /// The methods of a pivot table that change it.
    pub(super) fn pivot_table_method(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        member: &str,
        args: &[OmValue],
    ) -> Option<OmResult<OmValue>> {
        let label = format!("PivotTable.{member}");
        let done = |result: OmResult<()>| Some(result.map(|()| OmValue::Empty));
        let one = |args: &[OmValue]| match args {
            [value] => integer_arg(value, &label),
            _ => Err(OmError::invalid_argument(format!(
                "{label} takes one argument"
            ))),
        };
        match member {
            "AddFields" => done(self.add_pivot_fields(workbook, place, args)),
            "AddDataField" => Some(self.add_pivot_data_field(workbook, place, args)),
            "ChangePivotCache" => done(self.change_pivot_cache(workbook, place, args)),
            "ClearTable" | "ClearAllFilters" | "Update" => {
                if let Err(error) = no_arguments(&label, args) {
                    return Some(Err(error));
                }
                done(self.change_pivot_table(workbook, place, |editor| {
                    match member {
                        "ClearTable" => editor.clear(),
                        "ClearAllFilters" => {
                            for field in 0..editor.table.fields.len() {
                                editor.clear_filters(field);
                            }
                        }
                        // The cells are always those of the fields.
                        _ => {}
                    }
                    Ok(())
                }))
            }
            "RowAxisLayout" => {
                let form = match one(args) {
                    Ok(XL_COMPACT_ROW) => PivotReportForm::Compact,
                    Ok(XL_TABULAR_ROW) => PivotReportForm::Tabular,
                    Ok(XL_OUTLINE_ROW) => PivotReportForm::Outline,
                    Ok(_) => return Some(Err(refused(&label, "takes an XlLayoutRowType"))),
                    Err(error) => return Some(Err(error)),
                };
                done(self.change_pivot_table(workbook, place, |editor| {
                    editor.table.set_form(form);
                    Ok(())
                }))
            }
            "SubtotalLocation" | "RepeatAllLabels" => {
                let value = match (member, one(args)) {
                    ("SubtotalLocation", Ok(XL_AT_TOP)) => true,
                    ("SubtotalLocation", Ok(XL_AT_BOTTOM)) => false,
                    ("RepeatAllLabels", Ok(XL_REPEAT_LABELS)) => true,
                    ("RepeatAllLabels", Ok(XL_DO_NOT_REPEAT_LABELS)) => false,
                    (_, Ok(_)) => return Some(Err(refused(&label, "is out of range"))),
                    (_, Err(error)) => return Some(Err(error)),
                };
                done(self.change_pivot_table(workbook, place, |editor| {
                    for field in &mut editor.table.fields {
                        match member {
                            "SubtotalLocation" => field.subtotal_on_top = value,
                            _ => field.repeats_items = value,
                        }
                    }
                    Ok(())
                }))
            }
            _ => None,
        }
    }

    /// `PivotTable.AddFields`.
    fn add_pivot_fields(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        args: &[OmValue],
    ) -> OmResult<()> {
        const LABEL: &str = "PivotTable.AddFields";
        at_most(LABEL, args, 4)?;
        let names = |index: usize| match argument(args, index) {
            Some(value) => names_in(value, LABEL),
            None => Ok(Vec::new()),
        };
        let names = [names(0)?, names(1)?, names(2)?];
        let is_added = argument(args, 3).map(|value| bool_arg(value, LABEL));
        let is_added = is_added.transpose()?.unwrap_or(false);
        self.change_pivot_table(workbook, place, |editor| {
            let fields = |names: &[String]| {
                let fields = names.iter().map(|name| {
                    editor
                        .axis_field_named(name)
                        .ok_or_else(|| not_found(format!("the pivot table has no field '{name}'")))
                });
                fields.collect::<OmResult<Vec<_>>>()
            };
            let [rows, columns, pages] = &names;
            let fields = [
                (PivotAxis::Row, fields(rows)?),
                (PivotAxis::Column, fields(columns)?),
                (PivotAxis::Page, fields(pages)?),
            ];
            editor.add_fields(fields, !is_added)
        })
    }

    /// `PivotTable.AddDataField`, which gives the new data field.
    fn add_pivot_data_field(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        const LABEL: &str = "PivotTable.AddDataField";
        at_most(LABEL, args, 3)?;
        let field = match argument(args, 0) {
            Some(OmValue::Object(handle)) => self.runtime_object(*handle)?,
            _ => {
                return Err(OmError::type_mismatch(format!(
                    "{LABEL} takes a PivotField"
                )));
            }
        };
        let RuntimeObjectKind::Pivot {
            workbook: own,
            part: PivotPart::Field(table, key),
        } = field
        else {
            return Err(OmError::type_mismatch(format!(
                "{LABEL} takes a PivotField"
            )));
        };
        if own != workbook || table != *place {
            return Err(refused(LABEL, "takes a field of the same pivot table"));
        }
        let name = argument(args, 1)
            .map(|name| text_arg(name, LABEL))
            .transpose()?;
        let function = argument(args, 2).map(|value| one_of(&FUNCTIONS, value, LABEL));
        let function = function.transpose()?;
        let report = self.open_pivot_report(workbook, place)?;
        let source = match field_of(&report, &key)? {
            FieldRef::Source(source) => source,
            FieldRef::Data(data) => report.table.data_fields[data].field,
            FieldRef::Values => return Err(refused(LABEL, "takes a field with values")),
        };
        let data = self.change_pivot_table(workbook, place, |editor| {
            editor.add_data_field(source, name, function)
        })?;
        let part = PivotPart::Field(place.clone(), FieldKey::Data(data));
        Ok(self.pivot_object(workbook, part))
    }

    // Fields.

    /// Puts a field somewhere else, and gives what its object stands for then.
    fn set_orientation(
        &mut self,
        workbook: WorkbookHandle,
        (place, key): (&TablePlace, &FieldKey),
        value: &OmValue,
    ) -> OmResult<FieldKey> {
        const LABEL: &str = "PivotField.Orientation";
        let wanted = integer_arg(value, LABEL)?;
        if !(XL_HIDDEN..=XL_DATA_FIELD).contains(&wanted) {
            return Err(refused(LABEL, "is out of range"));
        }
        let report = self.open_pivot_report(workbook, place)?;
        let field = field_of(&report, key)?;
        if orientation(&report, field) == wanted {
            return Ok(key.clone());
        }
        let source_key = |source: usize| key_of(&report, FieldRef::Source(source));
        self.change_pivot_table(workbook, place, |editor| {
            let axis = axis_of(wanted);
            match field {
                FieldRef::Source(source) => {
                    let on_axis = field.on_axis().unwrap_or(PIVOT_VALUES_FIELD);
                    if let Some(axis) = axis {
                        editor.put_on(on_axis, axis, None)?;
                    } else {
                        editor.take_off(on_axis);
                    }
                    if wanted == XL_DATA_FIELD {
                        let data = editor.add_data_field(source, None, None)?;
                        return Ok(FieldKey::Data(data));
                    }
                    Ok(key.clone())
                }
                FieldRef::Data(data) => {
                    let source = editor.table.data_fields[data].field;
                    editor.remove_data_field(data);
                    if let Some(axis) = axis {
                        let source = FieldRef::Source(source).on_axis();
                        editor.put_on(source.unwrap_or(PIVOT_VALUES_FIELD), axis, None)?;
                    }
                    Ok(source_key(source))
                }
                FieldRef::Values => {
                    match (axis, wanted) {
                        (Some(axis), _) => editor.put_on(PIVOT_VALUES_FIELD, axis, None)?,
                        (None, XL_HIDDEN) => editor.remove_data_fields(),
                        _ => return Err(refused(LABEL, "is not for the names of data fields")),
                    }
                    Ok(FieldKey::Values)
                }
            }
        })
    }

    /// The item of a field that a value names.
    fn item_with_name(
        &self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        field: usize,
        name: &str,
    ) -> OmResult<usize> {
        let report = self.open_pivot_report(workbook, place)?;
        let field = FieldRef::Source(field);
        let items = items_in(&report, field, ItemSet::All);
        let item = self.named_pivot_item(workbook, &report, (field, &items), name)?;
        item.ok_or_else(|| not_found(format!("the pivot field has no item '{name}'")))
    }

    fn set_pivot_field_member(
        &mut self,
        workbook: WorkbookHandle,
        (place, key): (&TablePlace, &FieldKey),
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        let label = format!("PivotField.{member}");
        let report = self.open_pivot_report(workbook, place)?;
        let field = field_of(&report, key)?;
        match member {
            "Name" | "Caption" | "Value" | "_Default" => {
                let name = text_arg(value, &label)?;
                return self.rename_pivot_field(workbook, place, field, name);
            }
            "Position" => {
                let axis = axis_of(orientation(&report, field));
                let table = &report.table;
                let count = match (field, axis) {
                    (FieldRef::Data(_), _) => table.data_fields.len(),
                    (_, Some(PivotAxis::Row)) => table.row_fields.len(),
                    (_, Some(PivotAxis::Column)) => table.column_fields.len(),
                    (_, Some(_)) => table.page_fields.len(),
                    _ => return Err(refused(&label, "is only for fields that are shown")),
                };
                let new = position(value, &label, count)?;
                return self.change_pivot_table(workbook, place, |editor| {
                    match (field, axis) {
                        (FieldRef::Data(data), _) if data != new => {
                            editor.move_data_field(data, new);
                        }
                        (FieldRef::Data(_), _) | (_, None) => {}
                        (field, Some(axis)) => {
                            let field = field.on_axis().unwrap_or(PIVOT_VALUES_FIELD);
                            if editor.place_on(field, axis) != Some(new) {
                                editor.put_on(field, axis, Some(new))?;
                            }
                        }
                    }
                    Ok(())
                });
            }
            _ => {}
        }
        match field {
            FieldRef::Source(source) => {
                self.set_source_field_member(workbook, (place, source), member, value, args)
            }
            FieldRef::Data(data) => {
                self.set_data_field_member(workbook, (place, data), member, value)
            }
            FieldRef::Values => Err(not_writable(&label)),
        }
    }

    fn rename_pivot_field(
        &mut self,
        workbook: WorkbookHandle,
        place: &TablePlace,
        field: FieldRef,
        name: String,
    ) -> OmResult<()> {
        self.change_pivot_table(workbook, place, |editor| {
            let named = match field {
                FieldRef::Source(source) => Named::Source(source),
                FieldRef::Data(data) => Named::Data(data),
                FieldRef::Values => Named::Values,
            };
            editor.ensure_name_is_free(&name, named)?;
            match field {
                FieldRef::Source(source) => {
                    let own = editor.cache().fields.get(source);
                    let is_own =
                        own.is_some_and(|field| field.name == name && field.caption.is_none());
                    editor.table.fields[source].name = Some(name).filter(|_| !is_own);
                }
                FieldRef::Data(data) => editor.table.data_fields[data].name = Some(name),
                FieldRef::Values => editor.table.options.data_caption = Some(name),
            }
            Ok(())
        })
    }

    fn set_source_field_member(
        &mut self,
        workbook: WorkbookHandle,
        (place, field): (&TablePlace, usize),
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        let label = format!("PivotField.{member}");
        let flag = || bool_arg(value, &label);
        match member {
            "IncludeNewItemsInFilter" | "LayoutPageBreak" => {
                let value = flag()?;
                return self.restate_pivot_table(workbook, place, |table| {
                    let field = &mut table.fields[field];
                    match member {
                        "LayoutPageBreak" => field.insert_page_break = value,
                        _ => field.includes_new_items = value,
                    }
                });
            }
            "CurrentPage" => {
                let name = any_text(value, &label)?;
                let item = if is_same(&name, EVERYTHING) {
                    None
                } else {
                    Some(self.item_with_name(workbook, place, field, &name)?)
                };
                return self
                    .change_pivot_table(workbook, place, |editor| editor.show_page(field, item));
            }
            "Subtotals" => {
                let subtotals = {
                    let table = self.open_pivot_table(workbook, place)?;
                    changed_subtotals(&table.fields[field].subtotals, value, args, &label)?
                };
                return self.change_pivot_table(workbook, place, |editor| {
                    editor.set_subtotals(field, subtotals);
                    Ok(())
                });
            }
            _ => {}
        }
        self.change_pivot_table(workbook, place, |editor| {
            if member == "EnableMultiplePageItems" {
                editor.allow_multiple_pages(field, flag()?);
                return Ok(());
            }
            let field = &mut editor.table.fields[field];
            match member {
                "ShowAllItems" => field.show_all = flag()?,
                "LayoutForm" => {
                    let forms = [(false, XL_TABULAR), (true, XL_OUTLINE)];
                    field.is_outline = one_of(&forms, value, &label)?;
                }
                "LayoutCompactRow" => field.is_compact = flag()?,
                "LayoutBlankLine" => field.insert_blank_row = flag()?,
                "LayoutSubtotalLocation" => {
                    let locations = [(true, XL_AT_TOP), (false, XL_AT_BOTTOM)];
                    field.subtotal_on_top = one_of(&locations, value, &label)?;
                }
                "RepeatLabels" => field.repeats_items = flag()?,
                "SubtotalName" => field.subtotal_caption = Some(text_arg(value, &label)?),
                "Function" | "Calculation" | "NumberFormat" | "BaseField" | "BaseItem" => {
                    return Err(refused(&label, "is only for data fields"));
                }
                _ => return Err(not_writable(&label)),
            }
            Ok(())
        })
    }

    fn set_data_field_member(
        &mut self,
        workbook: WorkbookHandle,
        (place, data): (&TablePlace, usize),
        member: &str,
        value: &OmValue,
    ) -> OmResult<()> {
        let label = format!("PivotField.{member}");
        match member {
            "NumberFormat" => {
                let code = text_arg(value, &label)?;
                let runtime = self.runtime_workbook(workbook)?;
                let styles = runtime.loaded.support_parts.styles_summary.as_ref();
                let formats = CellFormats::new(styles, self.calc_context(workbook)?);
                let format = formats.number_format_of(&code);
                let format = format.ok_or_else(|| refused(&label, "is not a number format"))?;
                self.editable_workbook(workbook)?;
                self.in_one_edit(workbook, |runtime| {
                    let loaded = &mut runtime.editable_workbook(workbook)?.loaded;
                    let id = loaded.number_format_id(&format)?;
                    runtime.change_pivot_table(workbook, place, |editor| {
                        let data = &mut editor.table.data_fields[data];
                        data.number_format_id = Some(id).filter(|id| *id != 0);
                        Ok(())
                    })
                })
            }
            "Function" => {
                let function = one_of(&FUNCTIONS, value, &label)?;
                self.change_pivot_table(workbook, place, |editor| {
                    editor.table.data_fields[data].function = function;
                    Ok(())
                })
            }
            "Calculation" => {
                let show_as = one_of(&CALCULATIONS, value, &label)?;
                self.change_pivot_table(workbook, place, |editor| {
                    let data = &mut editor.table.data_fields[data];
                    let had_percents = shows_percents(data.show_as);
                    data.show_as = show_as;
                    let format = &mut data.number_format_id;
                    match (had_percents, shows_percents(show_as)) {
                        (false, true) => *format = format.or(Some(PERCENT_FORMAT)),
                        (true, false) => *format = format.filter(|own| *own != PERCENT_FORMAT),
                        _ => {}
                    }
                    Ok(())
                })
            }
            "BaseField" => {
                let name = text_arg(value, &label)?;
                self.change_pivot_table(workbook, place, |editor| {
                    let field = editor.axis_field_named(&name);
                    let field = field.and_then(|field| usize::try_from(field).ok());
                    let field = field.ok_or_else(|| {
                        not_found(format!("the pivot table has no field '{name}'"))
                    })?;
                    let data = &mut editor.table.data_fields[data];
                    if data.base_field != Some(field) {
                        data.base_field = Some(field);
                        data.base_item = PivotBaseItem::Item(0);
                    }
                    Ok(())
                })
            }
            "BaseItem" => {
                let name = any_text(value, &label)?;
                let table = self.open_pivot_table(workbook, place)?;
                let item = match name.to_lowercase().as_str() {
                    "(previous)" => PivotBaseItem::Previous,
                    "(next)" => PivotBaseItem::Next,
                    _ => {
                        let base = table.data_fields[data].base_field;
                        let base = base.filter(|base| *base < table.fields.len());
                        let base = base.ok_or_else(|| refused(&label, "needs a base field"))?;
                        PivotBaseItem::Item(self.item_with_name(workbook, place, base, &name)?)
                    }
                };
                self.change_pivot_table(workbook, place, |editor| {
                    editor.table.data_fields[data].base_item = item;
                    Ok(())
                })
            }
            _ => Err(not_writable(&label)),
        }
    }

    /// The methods of a field of the source that change it.
    pub(super) fn pivot_field_method(
        &mut self,
        workbook: WorkbookHandle,
        (place, field): (&TablePlace, FieldRef),
        member: &str,
        args: &[OmValue],
    ) -> Option<OmResult<OmValue>> {
        let label = format!("PivotField.{member}");
        let is_known = matches!(
            member,
            "AutoSort"
                | "AutoShow"
                | "ClearAllFilters"
                | "ClearLabelFilters"
                | "ClearValueFilters"
                | "ClearManualFilter"
        );
        if !is_known {
            return None;
        }
        let FieldRef::Source(field) = field else {
            return Some(Err(refused(&label, "is only for fields of the source")));
        };
        let result = match member {
            "AutoSort" => self.auto_sort(workbook, (place, field), args),
            "AutoShow" => self.auto_show(workbook, (place, field), args),
            _ => no_arguments(&label, args).and_then(|()| {
                self.change_pivot_table(workbook, place, |editor| {
                    match member {
                        "ClearLabelFilters" => editor.clear_label_filters(field),
                        "ClearValueFilters" => editor.clear_value_filters(field),
                        "ClearManualFilter" => editor.clear_manual_filter(field),
                        _ => editor.clear_filters(field),
                    }
                    Ok(())
                })
            }),
        };
        Some(result.map(|()| OmValue::Empty))
    }

    /// `PivotField.AutoSort`.
    fn auto_sort(
        &mut self,
        workbook: WorkbookHandle,
        (place, field): (&TablePlace, usize),
        args: &[OmValue],
    ) -> OmResult<()> {
        const LABEL: &str = "PivotField.AutoSort";
        at_most(LABEL, args, 4)?;
        let order = argument(args, 0).ok_or_else(|| refused(LABEL, "needs an order"))?;
        let orders = super::fields::SORT_ORDERS;
        let order = one_of(&orders, order, LABEL)?;
        let by = argument(args, 1).ok_or_else(|| refused(LABEL, "needs a field"))?;
        let by = text_arg(by, LABEL)?;
        if argument(args, 2).is_some() || argument(args, 3).is_some() {
            return Err(OmError::unsupported(format!(
                "{LABEL} with a line or a subtotal is not implemented"
            )));
        }
        self.change_pivot_table(workbook, place, |editor| {
            let own = FieldRef::Source(field).on_axis();
            let data = editor.exact_data_field(&by);
            let by = match data {
                Some(data) => Some(data),
                None if editor.axis_field_named(&by) == own => None,
                None => {
                    let missing = || not_found(format!("the pivot table has no data field '{by}'"));
                    Some(editor.data_field_named(&by).ok_or_else(missing)?)
                }
            };
            editor.sort_field(field, order, by.filter(|_| order != PivotSort::Manual));
            Ok(())
        })
    }

    /// `PivotField.AutoShow`: the items with the highest or lowest values.
    fn auto_show(
        &mut self,
        workbook: WorkbookHandle,
        (place, field): (&TablePlace, usize),
        args: &[OmValue],
    ) -> OmResult<()> {
        const LABEL: &str = "PivotField.AutoShow";
        let [kind, range, count, by] = args else {
            return Err(OmError::invalid_argument(format!(
                "{LABEL} takes four arguments"
            )));
        };
        let kinds = [(true, XL_AUTOMATIC), (false, XL_MANUAL)];
        let is_automatic = one_of(&kinds, kind, LABEL)?;
        let is_highest = one_of(&[(true, XL_TOP), (false, XL_BOTTOM)], range, LABEL)?;
        let count = integer_arg(count, LABEL)?;
        if count < 1 {
            return Err(refused(LABEL, "needs a count of at least one"));
        }
        let by = text_arg(by, LABEL)?;
        self.change_pivot_table(workbook, place, |editor| {
            if !is_automatic {
                editor.clear_value_filters(field);
                return Ok(());
            }
            let data_field = editor.data_field_named(&by);
            let missing = || not_found(format!("the pivot table has no data field '{by}'"));
            editor.show_top(
                field,
                PivotTop {
                    kind: PivotTopKind::Items,
                    amount: f64::from(count),
                    is_highest,
                    data_field: data_field.ok_or_else(missing)?,
                },
            )
        })
    }

    // Items.

    fn set_pivot_item_member(
        &mut self,
        workbook: WorkbookHandle,
        (place, key, item): (&TablePlace, &FieldKey, &ItemKey),
        member: &str,
        value: &OmValue,
    ) -> OmResult<()> {
        let label = format!("PivotItem.{member}");
        if *item == ItemKey::Everything {
            return Err(refused(
                &label,
                "is not for the item that stands for all items",
            ));
        }
        let report = self.open_pivot_report(workbook, place)?;
        let field = field_of(&report, key)?;
        let item = place_of(&report, field, item)?;
        let new_place = |count: usize| position(value, &label, count);
        let FieldRef::Source(field) = field else {
            // The items of the field with the names of the data fields are those.
            return match member {
                "Name" | "Caption" | "Value" | "_Default" => {
                    let name = text_arg(value, &label)?;
                    self.rename_pivot_field(workbook, place, FieldRef::Data(item), name)
                }
                "Position" => {
                    let new = new_place(report.table.data_fields.len())?;
                    self.change_pivot_table(workbook, place, |editor| {
                        if new != item {
                            editor.move_data_field(item, new);
                        }
                        Ok(())
                    })
                }
                "Visible" => {
                    let is_shown = bool_arg(value, &label)?;
                    self.change_pivot_table(workbook, place, |editor| {
                        if !is_shown {
                            editor.remove_data_field(item);
                        }
                        Ok(())
                    })
                }
                _ => Err(not_writable(&label)),
            };
        };
        match member {
            "Visible" => {
                let is_shown = bool_arg(value, &label)?;
                self.change_pivot_table(workbook, place, |editor| {
                    editor.show_item(field, item, is_shown)
                })
            }
            "ShowDetail" | "DrilledDown" => {
                let is_expanded = bool_arg(value, &label)?;
                self.change_pivot_table(workbook, place, |editor| {
                    editor.table.fields[field].items[item].is_expanded = is_expanded;
                    Ok(())
                })
            }
            "Position" => self.change_pivot_table(workbook, place, |editor| {
                let new = new_place(editor.data_items(field).len())?;
                editor.move_item(field, item, new);
                Ok(())
            }),
            "Name" | "Caption" | "Value" | "_Default" => {
                let name = text_arg(value, &label)?;
                let own = self.with_pivot_texts(workbook, place.sheet_id, |texts| {
                    let mut plain = (*report.table).clone();
                    plain.fields[field].items[item].caption = None;
                    let mut others = items_in(&report, FieldRef::Source(field), ItemSet::All);
                    others.retain(|other| *other != item);
                    let is_taken = others.into_iter().any(|other| {
                        let text = item_text(&report.table, &report.cache, texts, field, other);
                        is_same(&text, &name)
                    });
                    if is_taken {
                        return Err(OmError::invalid_state(format!(
                            "the pivot field already has an item '{name}'"
                        )));
                    }
                    Ok(item_text(&plain, &report.cache, texts, field, item))
                })?;
                self.change_pivot_table(workbook, place, |editor| {
                    let caption = Some(name).filter(|name| *name != own);
                    editor.table.fields[field].items[item].caption = caption;
                    Ok(())
                })
            }
            _ => Err(not_writable(&label)),
        }
    }

    // Caches.

    fn set_pivot_cache_member(
        &mut self,
        workbook: WorkbookHandle,
        part_uri: &str,
        member: &str,
        value: &OmValue,
    ) -> OmResult<()> {
        let label = format!("PivotCache.{member}");
        self.editable_workbook(workbook)?;
        self.ensure_pivot_cache(workbook, part_uri)?;
        if member == "SourceData" {
            return self.set_pivot_cache_source(workbook, part_uri, value);
        }
        let old = self.runtime_workbook(workbook)?.pivot_cache(part_uri)?;
        let mut new = (*old).clone();
        match member {
            "RefreshOnFileOpen" => new.refresh_on_load = bool_arg(value, &label)?,
            "EnableRefresh" => new.enable_refresh = bool_arg(value, &label)?,
            "MissingItemsLimit" => new.missing_items_limit = missing_items_limit(value, &label)?,
            _ => return Err(not_writable(&label)),
        }
        if new == *old {
            return Ok(());
        }
        self.in_one_edit(workbook, |runtime| {
            let loaded = &mut runtime.editable_workbook(workbook)?.loaded;
            loaded.write_pivot_cache_options(&new)?;
            runtime.finish_edit(workbook, true)
        })
    }
}

/// The subtotals of a field after `Subtotals` or one place of it is set.
fn changed_subtotals(
    old: &[PivotSubtotal],
    value: &OmValue,
    args: &[OmValue],
    label: &str,
) -> OmResult<Vec<PivotSubtotal>> {
    at_most(label, args, 1)?;
    let count = FUNCTIONS.len() + 1;
    let subtotal = |place: usize| match place.checked_sub(1) {
        None => PivotSubtotal::Default,
        Some(place) => PivotSubtotal::Function(FUNCTIONS[place].0),
    };
    let flags = match (argument(args, 0), value) {
        (Some(index), _) => {
            let place = position(index, label, count)?;
            let is_set = bool_arg(value, label)?;
            let has = |other: usize| old.contains(&subtotal(other));
            // The subtotal with the functions of the values is instead of all others.
            let is_kept = |other: usize| has(other) && (!is_set || (place > 0 && other > 0));
            (0..count)
                .map(|other| {
                    if other == place {
                        is_set
                    } else {
                        is_kept(other)
                    }
                })
                .collect::<Vec<_>>()
        }
        (None, OmValue::Array(array)) if array.values.len() == count => array
            .values
            .iter()
            .map(|flag| bool_arg(flag, label))
            .collect::<OmResult<Vec<_>>>()?,
        _ => {
            return Err(OmError::type_mismatch(format!(
                "{label} takes an index or an array of {count} truth values"
            )));
        }
    };
    if flags[0] {
        return Ok(vec![PivotSubtotal::Default]);
    }
    let places = flags.into_iter().enumerate().filter(|(_, is_set)| *is_set);
    Ok(places.map(|(place, _)| subtotal(place)).collect())
}
