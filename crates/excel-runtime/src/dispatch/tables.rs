//! Tables: `Worksheet.ListObjects`, `ListObject`, its columns and rows, and `Range.ListObject`.
//!
//! A table object stands for the table with an id on a worksheet, and a column object for the
//! column with an id. A row object stands for a position: after an edit above it, it is the row
//! that is there now.

use super::super::calc::CellFormats;
use super::super::{ExcelRuntime, RuntimeObjectKind, RuntimeWorkbook, XL_CREATOR_CODE};
use super::arguments::{
    Place, argument, at_most, bool_arg, integer_arg, no_arguments, number, position, refused,
    text_arg,
};
use super::filters::FilterPlace;
use super::sorting::SortPart;
use excel_model::{
    ColumnTotals, ShiftCheck, SortPlace, Table, TableHeaders, TableKind, TableStyle,
    TotalsCalculation, WorkbookState,
};
use office_common::{
    CellValue, OmError, OmErrorCode, OmResult, OmValue, Rect, SheetId, StructuralShift,
    WorkbookHandle,
};

/// The style that Excel gives a new table.
const DEFAULT_TABLE_STYLE: &str = "TableStyleMedium2";

const CALCULATIONS: [TotalsCalculation; 10] = [
    TotalsCalculation::None,
    TotalsCalculation::Sum,
    TotalsCalculation::Average,
    TotalsCalculation::Count,
    TotalsCalculation::CountNumbers,
    TotalsCalculation::Min,
    TotalsCalculation::Max,
    TotalsCalculation::StandardDeviation,
    TotalsCalculation::Variance,
    TotalsCalculation::Custom,
];

/// What an object stands for among the tables of a worksheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum TablePart {
    Tables,
    Table(u32),
    Columns(u32),
    /// The ids of a table and of its column.
    Column(u32, u32),
    Rows(u32),
    /// A table and the position of a data row, counted from zero.
    Row(u32, u32),
}

impl TablePart {
    fn name(self) -> &'static str {
        match self {
            Self::Tables => "ListObjects",
            Self::Table(_) => "ListObject",
            Self::Columns(_) => "ListColumns",
            Self::Column(..) => "ListColumn",
            Self::Rows(_) => "ListRows",
            Self::Row(..) => "ListRow",
        }
    }
}

/// Whether a table style is one that Excel has.
/// The names of the styles that every workbook has, and how many each kind has.
pub(super) struct BuiltInStyles {
    prefix: &'static str,
    groups: [(&'static str, u32); 3],
}

pub(super) const TABLE_STYLES: BuiltInStyles = BuiltInStyles {
    prefix: "TableStyle",
    groups: [("Light", 21), ("Medium", 28), ("Dark", 11)],
};
pub(super) const PIVOT_STYLES: BuiltInStyles = BuiltInStyles {
    prefix: "PivotStyle",
    groups: [("Light", 28), ("Medium", 28), ("Dark", 28)],
};

fn is_built_in_style(name: &str, styles: &BuiltInStyles) -> bool {
    styles.groups.iter().any(|(group, count)| {
        name.strip_prefix(styles.prefix)
            .and_then(|name| name.strip_prefix(group))
            .filter(|number| !number.starts_with(['0', '+']))
            .and_then(|number| number.parse::<u32>().ok())
            .is_some_and(|number| (1..=*count).contains(&number))
    })
}

impl RuntimeWorkbook {
    /// Tells whether what a worksheet has besides cells, such as notes and links, can follow a
    /// structural edit. An edit asks before it changes anything.
    pub(crate) fn shift_check(
        &self,
        sheet_id: SheetId,
    ) -> OmResult<impl Fn(StructuralShift) -> OmResult<()> + use<>> {
        let mut parts = self.loaded.worksheet_support_parts.get(&sheet_id).cloned();
        if let Some(parts) = &mut parts {
            for &recorded in &self.worksheet(sheet_id)?.structural_shifts {
                parts.apply_structural_shift(recorded)?;
            }
        }
        Ok(move |shift| match parts.clone() {
            Some(mut parts) => parts.apply_structural_shift(shift).map(|_| ()),
            None => Ok(()),
        })
    }

    /// Refuses to take away a table, or a column of one, that a slicer filters.
    pub(super) fn ensure_no_slicer(&self, table: u32, column: Option<u32>) -> OmResult<()> {
        let text = |name: &str, value: u32| format!(" {name}=\"{value}\"");
        let is_filtered = self.loaded.package.parts().iter().any(|part| {
            let is_cache = part
                .content_type
                .as_deref()
                .is_some_and(|content_type| content_type.ends_with("slicerCache+xml"));
            is_cache
                && String::from_utf8_lossy(&part.bytes)
                    .split("tableSlicerCache")
                    .skip(1)
                    .any(|cache| {
                        let tag = cache.split('>').next().unwrap_or_default();
                        tag.contains(&text("tableId", table))
                            && column.is_none_or(|column| tag.contains(&text("column", column)))
                    })
        });
        if is_filtered {
            return Err(OmError::unsupported(
                "removing a table or a table column that a slicer filters is not supported",
            ));
        }
        Ok(())
    }

    pub(super) fn table_style(
        &self,
        value: &OmValue,
        built_in: &BuiltInStyles,
        label: &str,
    ) -> OmResult<Option<String>> {
        if matches!(value, OmValue::Text(name) if name.is_empty()) {
            return Ok(None);
        }
        let name = text_arg(value, label)?;
        let is_custom = self
            .loaded
            .support_parts
            .styles_summary
            .as_ref()
            .and_then(|styles| styles.table_styles.as_ref())
            .is_some_and(|styles| styles.style_names.contains(&name));
        if !is_custom && !is_built_in_style(&name, built_in) {
            return Err(refused(label, "is not a table style of the workbook"));
        }
        Ok(Some(name))
    }
}

impl ExcelRuntime {
    fn table_object(&mut self, place: Place, part: TablePart) -> OmValue {
        OmValue::Object(self.register_object(RuntimeObjectKind::Table {
            workbook: place.workbook,
            sheet_id: place.sheet_id,
            part,
        }))
    }

    pub(super) fn table_object_of(&mut self, place: Place, table: u32) -> OmValue {
        self.table_object(place, TablePart::Table(table))
    }

    fn table_range(&mut self, place: Place, range: Option<Rect>) -> OmValue {
        range.map_or(OmValue::Empty, |rect| {
            let handle = self.register_range_handle(place.workbook, place.sheet_id, rect);
            OmValue::Object(handle.0)
        })
    }

    fn table(&self, place: Place, table: u32) -> OmResult<&Table> {
        self.runtime_workbook(place.workbook)?
            .loaded
            .state
            .table(place.sheet_id, table)
    }

    /// The table and the index of one of its columns.
    fn table_column(&self, place: Place, table: u32, column: u32) -> OmResult<(&Table, usize)> {
        let table = self.table(place, table)?;
        let index = table
            .columns
            .iter()
            .position(|other| other.id == column)
            .ok_or_else(|| {
                OmError::new(
                    OmErrorCode::NotFound,
                    "the table column does not exist any more",
                )
            })?;
        Ok((table, index))
    }

    fn change_tables<T>(
        &mut self,
        place: Place,
        change: impl FnOnce(&mut WorkbookState, ShiftCheck<'_>) -> OmResult<T>,
    ) -> OmResult<T> {
        let runtime = self.editable_workbook(place.workbook)?;
        let check = runtime.shift_check(place.sheet_id)?;
        let result = change(&mut runtime.loaded.state, &check)?;
        self.finish_edit(place.workbook, true)?;
        Ok(result)
    }

    /// `Worksheet.ListObjects`, or the table that its arguments name.
    pub(crate) fn worksheet_tables(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        self.ensure_grid_worksheet(workbook, sheet_id, "Worksheet.ListObjects")?;
        let place = Place { workbook, sheet_id };
        if args.is_empty() {
            return Ok(self.table_object(place, TablePart::Tables));
        }
        self.table_item(place, args)
    }

    /// `Range.ListObject`: the table that the upper left cell is in.
    pub(crate) fn table_of_range(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        rect: Rect,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        no_arguments("Range.ListObject", args)?;
        let cell = Rect::single_cell(rect.row_first, rect.col_first);
        let table = self
            .runtime_workbook(workbook)?
            .worksheet(sheet_id)?
            .table_over(cell)
            .map(|table| table.id);
        let place = Place { workbook, sheet_id };
        Ok(table.map_or(OmValue::Empty, |table| {
            self.table_object(place, TablePart::Table(table))
        }))
    }

    fn table_item(&mut self, place: Place, args: &[OmValue]) -> OmResult<OmValue> {
        let [index] = args else {
            return Err(OmError::invalid_argument(
                "ListObjects.Item takes one Index argument",
            ));
        };
        let tables = &self
            .runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?
            .structural_owners
            .tables;
        let table = match index {
            OmValue::Text(name) => tables
                .iter()
                .find(|table| table.name.to_lowercase() == name.to_lowercase())
                .ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::NotFound,
                        format!("the worksheet has no table '{name}'"),
                    )
                })?,
            _ => &tables[position(index, "ListObjects.Item Index", tables.len())?],
        };
        let part = TablePart::Table(table.id);
        Ok(self.table_object(place, part))
    }

    fn table_column_item(
        &mut self,
        place: Place,
        table_id: u32,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let [index] = args else {
            return Err(OmError::invalid_argument(
                "ListColumns.Item takes one Index argument",
            ));
        };
        let table = self.table(place, table_id)?;
        let index = match index {
            OmValue::Text(name) => table.column_index(name).ok_or_else(|| {
                OmError::new(
                    OmErrorCode::NotFound,
                    format!("the table has no column '{name}'"),
                )
            })?,
            _ => position(index, "ListColumns.Item Index", table.columns.len())?,
        };
        let part = TablePart::Column(table_id, table.columns[index].id);
        Ok(self.table_object(place, part))
    }

    fn table_row_item(&mut self, place: Place, table: u32, args: &[OmValue]) -> OmResult<OmValue> {
        let [index] = args else {
            return Err(OmError::invalid_argument(
                "ListRows.Item takes one Index argument",
            ));
        };
        let count = self.table(place, table)?.row_count() as usize;
        let index = position(index, "ListRows.Item Index", count)?;
        Ok(self.table_object(place, TablePart::Row(table, index as u32)))
    }

    pub(crate) fn dispatch_get_table(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        part: TablePart,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let place = Place { workbook, sheet_id };
        let label = format!("{}.{member}", part.name());
        if matches!(member, "Item" | "_Default") {
            match part {
                TablePart::Tables => return self.table_item(place, args),
                TablePart::Columns(table) => return self.table_column_item(place, table, args),
                TablePart::Rows(table) => return self.table_row_item(place, table, args),
                _ => {}
            }
        }
        if let TablePart::Table(table) = part
            && !args.is_empty()
        {
            // A property that gives a collection can take the index of one of its members.
            match member {
                "ListColumns" => return self.table_column_item(place, table, args),
                "ListRows" => return self.table_row_item(place, table, args),
                _ => {}
            }
        }
        no_arguments(&label, args)?;
        match member {
            "Application" => return Ok(OmValue::Object(self.root_application())),
            "Creator" => return Ok(number(XL_CREATOR_CODE)),
            _ => {}
        }
        let unknown = || OmError::unsupported(format!("{label} is not implemented"));
        match part {
            TablePart::Tables => match member {
                "Count" => {
                    let runtime = self.runtime_workbook(workbook)?;
                    let tables = &runtime.worksheet(sheet_id)?.structural_owners.tables;
                    Ok(number(tables.len() as u32))
                }
                "Parent" => Ok(OmValue::Object(
                    self.register_worksheet_handle(workbook, sheet_id).0,
                )),
                _ => Err(unknown()),
            },
            TablePart::Table(table) => self.get_table_member(place, table, member, unknown),
            TablePart::Columns(table) => match member {
                "Count" => Ok(number(self.table(place, table)?.columns.len() as u32)),
                "Parent" => Ok(self.table_object(place, TablePart::Table(table))),
                _ => Err(unknown()),
            },
            TablePart::Column(table_id, column) => {
                let (table, index) = self.table_column(place, table_id, column)?;
                let col = table.range.col_first + index as u32;
                let in_column = |rect: Rect| Rect {
                    col_first: col,
                    col_last: col,
                    ..rect
                };
                match member {
                    "Name" | "_Default" => Ok(OmValue::Text(table.columns[index].name.clone())),
                    "Index" => Ok(number(index as u32 + 1)),
                    "TotalsCalculation" => {
                        let calculation = table.columns[index].totals.calculation;
                        let value = CALCULATIONS.iter().position(|other| *other == calculation);
                        Ok(number(value.unwrap_or(0) as u32))
                    }
                    "Range" => {
                        let range = in_column(table.range);
                        Ok(self.table_range(place, Some(range)))
                    }
                    "DataBodyRange" => {
                        let range = table.data_range().filter(|_| !table.insert_row);
                        Ok(self.table_range(place, range.map(in_column)))
                    }
                    "Total" => {
                        let range = table.totals_range().map(in_column);
                        Ok(self.table_range(place, range))
                    }
                    "Parent" => Ok(self.table_object(place, TablePart::Table(table_id))),
                    _ => Err(unknown()),
                }
            }
            TablePart::Rows(table) => match member {
                "Count" => Ok(number(self.table(place, table)?.row_count())),
                "Parent" => Ok(self.table_object(place, TablePart::Table(table))),
                _ => Err(unknown()),
            },
            TablePart::Row(table_id, index) => {
                let table = self.table(place, table_id)?;
                let row = table
                    .data_rows()
                    .filter(|_| index < table.row_count())
                    .map(|(first, _)| first + index)
                    .ok_or_else(|| {
                        OmError::new(
                            OmErrorCode::NotFound,
                            "the table row does not exist any more",
                        )
                    })?;
                let range = Rect {
                    row_first: row,
                    row_last: row,
                    ..table.range
                };
                match member {
                    "Index" => Ok(number(index + 1)),
                    "Range" => Ok(self.table_range(place, Some(range))),
                    "Parent" => Ok(self.table_object(place, TablePart::Table(table_id))),
                    _ => Err(unknown()),
                }
            }
        }
    }

    fn get_table_member(
        &mut self,
        place: Place,
        id: u32,
        member: &str,
        unknown: impl Fn() -> OmError,
    ) -> OmResult<OmValue> {
        let table = self.table(place, id)?;
        let style = |choice: fn(&TableStyle) -> bool| {
            Ok(OmValue::Bool(table.style.as_ref().is_some_and(choice)))
        };
        match member {
            "Name" | "DisplayName" | "_Default" => Ok(OmValue::Text(table.name.clone())),
            "Comment" => Ok(OmValue::Text(table.comment.clone().unwrap_or_default())),
            "SourceType" => Ok(number(match table.kind {
                TableKind::Range => 1,
                TableKind::Xml => 2,
                TableKind::Query => 3,
            })),
            "ShowHeaders" => Ok(OmValue::Bool(table.header_row)),
            "ShowTotals" => Ok(OmValue::Bool(table.totals_row)),
            "ShowAutoFilter" => Ok(OmValue::Bool(table.auto_filter.is_some())),
            "ShowAutoFilterDropDown" => {
                Ok(OmValue::Bool(table.auto_filter.as_ref().is_some_and(
                    |filter| filter.columns.values().all(|column| column.shows_button),
                )))
            }
            "TableStyle" => {
                let name = table.style.as_ref().and_then(|style| style.name.clone());
                Ok(OmValue::Text(name.unwrap_or_default()))
            }
            "ShowTableStyleFirstColumn" => style(|style| style.first_column),
            "ShowTableStyleLastColumn" => style(|style| style.last_column),
            "ShowTableStyleRowStripes" => style(|style| style.row_stripes),
            "ShowTableStyleColumnStripes" => style(|style| style.column_stripes),
            "Range" => {
                let range = table.range;
                Ok(self.table_range(place, Some(range)))
            }
            "HeaderRowRange" => {
                let range = table.header_range();
                Ok(self.table_range(place, range))
            }
            "DataBodyRange" => {
                let range = table.data_range().filter(|_| !table.insert_row);
                Ok(self.table_range(place, range))
            }
            "InsertRowRange" => {
                let range = table.data_range().filter(|_| table.insert_row);
                Ok(self.table_range(place, range))
            }
            "TotalsRowRange" => {
                let range = table.totals_range();
                Ok(self.table_range(place, range))
            }
            "AutoFilter" => self.filter_or_nothing(place, FilterPlace::Table(id)),
            "Sort" => Ok(self.sort_object(place, SortPart::Sort(SortPlace::Table(id)))),
            "ListColumns" => Ok(self.table_object(place, TablePart::Columns(id))),
            "ListRows" => Ok(self.table_object(place, TablePart::Rows(id))),
            "Parent" => {
                let handle = self.register_worksheet_handle(place.workbook, place.sheet_id);
                Ok(OmValue::Object(handle.0))
            }
            _ => Err(unknown()),
        }
    }

    pub(crate) fn dispatch_set_table(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        part: TablePart,
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        let place = Place { workbook, sheet_id };
        let label = format!("{}.{member}", part.name());
        no_arguments(&label, args)?;
        match (part, member) {
            (TablePart::Table(table), "Name" | "DisplayName") => {
                let name = text_arg(value, &label)?;
                self.change_tables(place, |state, _| state.rename_table(sheet_id, table, &name))
            }
            (TablePart::Table(table), "Comment") => {
                let OmValue::Text(comment) = value else {
                    return Err(OmError::type_mismatch(format!("{label} must be text")));
                };
                self.change_tables(place, |state, _| {
                    state.table_mut(sheet_id, table)?.comment =
                        (!comment.is_empty()).then(|| comment.clone());
                    Ok(())
                })
            }
            (TablePart::Table(table), "ShowHeaders") => {
                let shown = bool_arg(value, &label)?;
                self.change_tables(place, |state, check| {
                    state.set_table_header_row(sheet_id, table, shown, check)
                })
            }
            (TablePart::Table(table), "ShowTotals") => {
                let shown = bool_arg(value, &label)?;
                self.change_tables(place, |state, check| {
                    state.set_table_totals_row(sheet_id, table, shown, check)
                })
            }
            (TablePart::Table(table), "ShowAutoFilter") => {
                let shows = bool_arg(value, &label)?;
                self.show_table_filter(place, table, Some(shows), None)
            }
            (TablePart::Table(table), "ShowAutoFilterDropDown") => {
                let buttons = bool_arg(value, &label)?;
                self.show_table_filter(place, table, None, Some(buttons))
            }
            (TablePart::Table(table), "TableStyle") => {
                let name =
                    self.runtime_workbook(workbook)?
                        .table_style(value, &TABLE_STYLES, &label)?;
                self.change_tables(place, |state, _| {
                    let style = &mut state.table_mut(sheet_id, table)?.style;
                    style.get_or_insert_with(TableStyle::default).name = name;
                    Ok(())
                })
            }
            (
                TablePart::Table(table),
                "ShowTableStyleFirstColumn"
                | "ShowTableStyleLastColumn"
                | "ShowTableStyleRowStripes"
                | "ShowTableStyleColumnStripes",
            ) => {
                let shown = bool_arg(value, &label)?;
                self.change_tables(place, |state, _| {
                    let style = &mut state.table_mut(sheet_id, table)?.style;
                    let style = style.get_or_insert_with(TableStyle::default);
                    *match member {
                        "ShowTableStyleFirstColumn" => &mut style.first_column,
                        "ShowTableStyleLastColumn" => &mut style.last_column,
                        "ShowTableStyleRowStripes" => &mut style.row_stripes,
                        _ => &mut style.column_stripes,
                    } = shown;
                    Ok(())
                })
            }
            (TablePart::Column(table, column), "Name") => {
                let name = text_arg(value, &label)?;
                let (_, index) = self.table_column(place, table, column)?;
                self.change_tables(place, |state, _| {
                    state.rename_table_column(sheet_id, table, index, &name)
                })
            }
            (TablePart::Column(table, column), "TotalsCalculation") => {
                let calculation = usize::try_from(integer_arg(value, &label)?)
                    .ok()
                    .and_then(|index| CALCULATIONS.get(index).copied())
                    .ok_or_else(|| refused(&label, "is not an XlTotalsCalculation value"))?;
                let (owner, index) = self.table_column(place, table, column)?;
                let old = &owner.columns[index].totals;
                if calculation == old.calculation {
                    return Ok(());
                }
                if calculation == TotalsCalculation::Custom {
                    return Err(OmError::unsupported(
                        "a custom total is set by writing its formula into the totals row",
                    ));
                }
                let totals = ColumnTotals {
                    calculation,
                    label: old
                        .label
                        .clone()
                        .filter(|_| calculation == TotalsCalculation::None),
                    formula: None,
                };
                self.change_tables(place, |state, _| {
                    state.set_table_column_totals(sheet_id, table, index, totals)
                })
            }
            _ => Err(OmError::unsupported(format!("{label} is not writable"))),
        }
    }

    pub(crate) fn dispatch_invoke_table(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        part: TablePart,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let place = Place { workbook, sheet_id };
        let label = format!("{}.{member}", part.name());
        match (part, member) {
            (TablePart::Tables, "Add") => return self.add_table(place, args),
            (TablePart::Table(table), "Resize") => {
                let [range] = args else {
                    return Err(OmError::invalid_argument(format!(
                        "{label} takes one Range argument"
                    )));
                };
                let range = self.table_source(place, range, &label)?;
                let headers = self.header_texts(place, range)?;
                self.change_tables(place, |state, _| {
                    state.resize_table(sheet_id, table, range, &headers)
                })?;
            }
            (TablePart::Table(table), "Unlist") => {
                no_arguments(&label, args)?;
                self.runtime_workbook(workbook)?
                    .ensure_no_slicer(table, None)?;
                self.change_tables(place, |state, _| state.unlist_table(sheet_id, table))?;
            }
            (TablePart::Table(table), "Delete") => {
                no_arguments(&label, args)?;
                self.runtime_workbook(workbook)?
                    .ensure_no_slicer(table, None)?;
                self.change_tables(place, |state, _| state.delete_table(sheet_id, table))?;
            }
            (TablePart::Columns(id), "Add") => {
                at_most(&label, args, 1)?;
                let count = self.table(place, id)?.columns.len();
                let index = match argument(args, 0) {
                    Some(value) => position(value, &format!("{label} Position"), count + 1)?,
                    None => count,
                };
                self.change_tables(place, |state, check| {
                    state.insert_table_columns(sheet_id, id, index as u32, 1, check)
                })?;
                let column = self.table(place, id)?.columns[index].id;
                return Ok(self.table_object(place, TablePart::Column(id, column)));
            }
            (TablePart::Column(table, column), "Delete") => {
                no_arguments(&label, args)?;
                self.runtime_workbook(workbook)?
                    .ensure_no_slicer(table, Some(column))?;
                let (_, index) = self.table_column(place, table, column)?;
                self.change_tables(place, |state, check| {
                    state.delete_table_column(sheet_id, table, index as u32, check)
                })?;
            }
            (TablePart::Rows(id), "Add") => {
                at_most(&label, args, 2)?;
                let count = self.table(place, id)?.row_count();
                let index = match argument(args, 0) {
                    Some(value) => {
                        position(value, &format!("{label} Position"), count as usize + 1)? as u32
                    }
                    None => count,
                };
                let always_shift = argument(args, 1)
                    .map(|value| bool_arg(value, &format!("{label} AlwaysInsert")))
                    .transpose()?
                    .unwrap_or(false);
                self.change_tables(place, |state, check| {
                    state.insert_table_rows(sheet_id, id, index, 1, always_shift, check)
                })?;
                return Ok(self.table_object(place, TablePart::Row(id, index)));
            }
            (TablePart::Row(table, index), "Delete") => {
                no_arguments(&label, args)?;
                self.change_tables(place, |state, check| {
                    state.delete_table_rows(sheet_id, table, index, 1, check)
                })?;
            }
            _ => return self.dispatch_get_table(workbook, sheet_id, part, member, args),
        }
        Ok(OmValue::Empty)
    }

    /// The cells of a `Range` argument, which must be one area of the worksheet.
    fn table_source(&self, place: Place, value: &OmValue, label: &str) -> OmResult<Rect> {
        let OmValue::Object(handle) = value else {
            return Err(OmError::type_mismatch(format!("{label} expects a Range")));
        };
        let RuntimeObjectKind::Range {
            workbook, range, ..
        } = self.runtime_object(*handle)?
        else {
            return Err(OmError::type_mismatch(format!("{label} expects a Range")));
        };
        let (sheet_id, rect) = Self::range_set_single_area(&range)?;
        if (workbook, sheet_id) != (place.workbook, place.sheet_id) {
            return Err(refused(label, "needs a range of the table's worksheet"));
        }
        Ok(rect)
    }

    /// What the first row of some cells shows.
    fn header_texts(&self, place: Place, range: Rect) -> OmResult<Vec<String>> {
        let runtime = self.runtime_workbook(place.workbook)?;
        let worksheet = runtime.worksheet(place.sheet_id)?;
        let formats = CellFormats::new(
            runtime.loaded.support_parts.styles_summary.as_ref(),
            self.calc_context(place.workbook)?,
        );
        Ok((range.col_first..=range.col_last)
            .map(|col| formats.text(worksheet, (range.row_first, col)))
            .collect())
    }

    /// Whether the first row of some cells looks like headers: it has text in every cell, and
    /// what is below it is of another kind or looks different.
    fn looks_like_headers(&self, place: Place, range: Rect) -> OmResult<bool> {
        let worksheet = self
            .runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?;
        let cell = |row: u32, col: u32| worksheet.cells.get(&(row, col));
        let is_text = |row: u32, col: u32| {
            cell(row, col).is_some_and(|cell| match &cell.value {
                CellValue::Text(_) | CellValue::RichText(_) => {
                    cell.value.as_text().is_some_and(|text| !text.is_empty())
                }
                _ => false,
            })
        };
        let columns = range.col_first..=range.col_last;
        Ok(range.height() > 1
            && columns.clone().all(|col| is_text(range.row_first, col))
            && columns.clone().any(|col| {
                let below = cell(range.row_first + 1, col);
                !is_text(range.row_first + 1, col)
                    || below.and_then(|cell| cell.style_id)
                        != cell(range.row_first, col).and_then(|cell| cell.style_id)
            }))
    }

    /// `ListObjects.Add(SourceType, Source, LinkSource, XlListObjectHasHeaders, Destination,
    /// TableStyleName)`.
    fn add_table(&mut self, place: Place, args: &[OmValue]) -> OmResult<OmValue> {
        const LABEL: &str = "ListObjects.Add";
        at_most(LABEL, args, 6)?;
        let source_type = argument(args, 0)
            .map(|value| integer_arg(value, "ListObjects.Add SourceType"))
            .transpose()?
            .unwrap_or(1);
        if source_type != 1 {
            return Err(OmError::unsupported(
                "ListObjects.Add makes tables of cells (xlSrcRange) only",
            ));
        }
        let mut range = match argument(args, 1) {
            Some(source) => self.table_source(place, source, "ListObjects.Add Source")?,
            None => {
                let selection = self.current_selection(place.workbook)?;
                if selection.sheet_id != place.sheet_id {
                    return Err(refused(
                        "ListObjects.Add Source",
                        "is needed for a worksheet that is not active",
                    ));
                }
                selection.rect
            }
        };
        // One cell stands for the block of data around it.
        if range.checked_cell_count()? == 1 {
            range = self.current_region_rect(place.workbook, place.sheet_id, range)?;
        }
        let has_headers = match argument(args, 3)
            .map(|value| integer_arg(value, "ListObjects.Add XlListObjectHasHeaders"))
            .transpose()?
            .unwrap_or(0)
        {
            0 => self.looks_like_headers(place, range)?,
            1 => true,
            2 => false,
            _ => {
                return Err(refused(
                    "ListObjects.Add XlListObjectHasHeaders",
                    "is not an XlYesNoGuess value",
                ));
            }
        };
        let headers = if has_headers {
            TableHeaders::InFirstRow(self.header_texts(place, range)?)
        } else {
            TableHeaders::Missing
        };
        let style = match argument(args, 5) {
            Some(style) => self.runtime_workbook(place.workbook)?.table_style(
                style,
                &TABLE_STYLES,
                "ListObjects.Add TableStyleName",
            )?,
            None => Some(DEFAULT_TABLE_STYLE.to_string()),
        };
        let style = TableStyle {
            name: style,
            row_stripes: true,
            ..TableStyle::default()
        };
        let id = self.change_tables(place, |state, check| {
            state.add_table(place.sheet_id, range, headers, None, Some(style), check)
        })?;
        Ok(self.table_object(place, TablePart::Table(id)))
    }
}

#[cfg(test)]
mod tests {
    use super::{TABLE_STYLES, is_built_in_style};

    #[test]
    fn built_in_styles_have_a_group_and_a_number() {
        for name in ["TableStyleLight1", "TableStyleMedium28", "TableStyleDark11"] {
            assert!(is_built_in_style(name, &TABLE_STYLES), "{name}");
        }
        for name in [
            "TableStyleLight0",
            "TableStyleLight22",
            "TableStyleMedium02",
            "TableStyleMedium",
            "tablestylemedium2",
            "Medium2",
        ] {
            assert!(!is_built_in_style(name, &TABLE_STYLES), "{name}");
        }
    }
}
