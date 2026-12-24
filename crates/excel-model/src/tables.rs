//! Tables: what a worksheet says about them, and how they change.
//!
//! A table keeps three things in step: its record here, its header and totals cells, and the
//! formulas that name it or its columns. Every change goes through this module so that none of
//! them is left behind.

use std::collections::{BTreeMap, BTreeSet};

use office_common::r1c1::{convert_formula_a1_to_r1c1, convert_formula_r1c1_to_a1};
use office_common::{
    CellValue, ExcelLimits, FormulaSource, NameScope, NameValidationMode, OmError, OmErrorCode,
    OmResult, Rect, SheetId, SheetKind, SheetMatch, StructuralAxis, StructuralShift,
    new_table_column_names, retarget_formula_references,
};

use super::names::validate_defined_name;
use super::shared_formulas::ReplacedCells;
use super::structured_references::{
    TableArea, TableChange, table_column_reference, table_text_key,
};
use super::{
    AutoFilter, CellData, CellShift, CellShiftDirection, FormulaGroup, FormulaGroupKind, SortPlace,
    SortState, WorkbookState, WorksheetData,
};

type CellKey = (u32, u32);

/// Asks whether everything that the model does not know can follow a shift of cells.
pub type ShiftCheck<'a> = &'a dyn Fn(StructuralShift) -> OmResult<()>;

/// The longest text that a header cell can have.
const MAX_COLUMN_NAME_LENGTH: usize = 255;

/// A table of a worksheet.
#[derive(Debug, Clone, PartialEq)]
pub struct Table {
    /// The relationship and the part that the file has for the table. A new table has none.
    pub relationship_id: String,
    pub part_uri: String,
    pub id: u32,
    /// The name that structured references use.
    pub name: String,
    pub comment: Option<String>,
    /// All cells of the table, header and totals rows included.
    pub range: Rect,
    pub columns: Vec<TableColumn>,
    pub header_row: bool,
    pub totals_row: bool,
    /// Whether the table has or once had a totals row. If not, showing one chooses its content.
    pub totals_row_shown: bool,
    /// Whether the table has no data, only an empty row to type into.
    pub insert_row: bool,
    pub auto_filter: Option<AutoFilter>,
    pub sort_state: Option<SortState>,
    pub style: Option<TableStyle>,
    pub kind: TableKind,
    /// Whether the table is different from what its part says.
    pub changed: bool,
}

/// A range some rows and columns away.
fn moved_rect(rect: Rect, (rows, columns): (i64, i64)) -> OmResult<Rect> {
    let place = |index: u32, by: i64| u32::try_from(i64::from(index) + by).ok();
    let rect = (|| {
        Some(Rect {
            row_first: place(rect.row_first, rows)?,
            row_last: place(rect.row_last, rows)?,
            col_first: place(rect.col_first, columns)?,
            col_last: place(rect.col_last, columns)?,
        })
    })()
    .ok_or_else(|| invalid("a table cannot be moved off the worksheet"))?;
    ExcelLimits::validate_cell(rect.row_last, rect.col_last)?;
    Ok(rect)
}

/// Where the data of a table comes from.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum TableKind {
    #[default]
    Range,
    /// A query that fills the table when it is refreshed.
    Query,
    /// An XML map.
    Xml,
}

/// The look of a table and the parts of it that stand out.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct TableStyle {
    pub name: Option<String>,
    pub first_column: bool,
    pub last_column: bool,
    pub row_stripes: bool,
    pub column_stripes: bool,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TableColumn {
    pub id: u32,
    /// The name, which is also the text of the header cell.
    pub name: String,
    /// The formula of a calculated column, as it is in the first data row.
    pub formula: Option<TableFormula>,
    pub totals: ColumnTotals,
}

/// A formula that a table states for one of its columns.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TableFormula {
    pub text: String,
    /// Whether the cells have it as an array formula.
    pub is_array: bool,
}

/// What the totals row shows for a column.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct ColumnTotals {
    pub calculation: TotalsCalculation,
    pub label: Option<String>,
    /// The formula of a custom calculation.
    pub formula: Option<TableFormula>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum TotalsCalculation {
    #[default]
    None,
    Sum,
    Average,
    Count,
    CountNumbers,
    Min,
    Max,
    StandardDeviation,
    Variance,
    Custom,
}

impl TotalsCalculation {
    /// The calculations that are a `SUBTOTAL` function, with its number.
    const SUBTOTALS: [(Self, u32); 8] = [
        (Self::Sum, 109),
        (Self::Average, 101),
        (Self::Count, 103),
        (Self::CountNumbers, 102),
        (Self::Min, 105),
        (Self::Max, 104),
        (Self::StandardDeviation, 107),
        (Self::Variance, 110),
    ];

    fn subtotal(self) -> Option<u32> {
        Self::SUBTOTALS
            .iter()
            .find(|(calculation, _)| *calculation == self)
            .map(|(_, number)| *number)
    }
}

impl TableColumn {
    pub fn new(id: u32, name: impl Into<String>) -> Self {
        Self {
            id,
            name: name.into(),
            formula: None,
            totals: ColumnTotals::default(),
        }
    }
}

/// How a new table gets its headers.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum TableHeaders {
    /// The first row of the range has them. These are the texts that its cells show.
    InFirstRow(Vec<String>),
    /// The range is all data. A row with new headers goes above it.
    Missing,
}

/// The table columns that a shift adds or removes.
enum ColumnEdit {
    /// This many columns before the one with this index.
    Insert(u32, u32),
    /// The columns from the first index to the second.
    Delete(u32, u32),
}

/// What takes the place of a table as the source of something outside the cells.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum TableSource {
    /// The table's new name.
    Table(String),
    /// The name of a worksheet and the cells there that were the table.
    Cells(String, Rect),
    /// The table's name in another workbook, and its file as a relationship has it.
    Elsewhere { name: String, target: String },
}

/// A change of a table, or of a name that went to another workbook, that what names it follows.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TableSourceChange {
    /// The table's name until then.
    pub table: String,
    pub source: TableSource,
    /// The number of `WorkbookState::reference_changes` that came before.
    pub changes_before: usize,
}

/// What a shift does to the tables of a workbook, prepared before anything moves.
#[derive(Default)]
pub(crate) struct TableShift {
    /// The changed tables, by worksheet and place among its tables. One that is gone is `None`.
    tables: Vec<(SheetId, usize, Option<Table>)>,
    header_cells: Vec<(CellKey, String)>,
    /// The new data rows of tables of the edited worksheet, by the table's id.
    new_rows: Vec<(u32, u32, u32)>,
    /// The formulas that have to change, by the table that they name.
    references: Vec<(Table, RemovedColumns)>,
    /// Whether the rows stay where they are.
    moves_columns: bool,
}

/// The keys of the columns that a table loses, or `None` when it loses all of itself.
type RemovedColumns = Option<Vec<String>>;

fn invalid(message: impl Into<String>) -> OmError {
    OmError::invalid_argument(message)
}

fn is_empty_cell(cell: &CellData) -> bool {
    cell.formula.is_none() && matches!(cell.value, CellValue::Blank)
}

/// Whether a cell has a text as its own, in one font or several.
fn is_header(cell: &CellData, name: &str) -> bool {
    let is_text = matches!(cell.value, CellValue::Text(_) | CellValue::RichText(_));
    cell.formula.is_none() && is_text && cell.value.as_text() == Some(name)
}

/// The text of a value as a header has it.
fn header_text(value: &CellValue) -> String {
    match value {
        CellValue::Blank => String::new(),
        CellValue::Text(text) => text.clone(),
        CellValue::Bool(value) => if *value { "TRUE" } else { "FALSE" }.to_string(),
        CellValue::Number(number) => number.to_string(),
        CellValue::Error(error) => error.as_lexical_str().to_string(),
        CellValue::IsoDateTime(_) | CellValue::RichText(_) => {
            value.as_text().unwrap_or_default().to_string()
        }
    }
}

/// Names for all columns of a table: the wanted ones as far as they are not taken yet.
fn unique_names(wanted: &[String]) -> Vec<String> {
    let mut taken = wanted
        .iter()
        .map(|name| table_text_key(name))
        .collect::<BTreeSet<_>>();
    let mut used = BTreeSet::new();
    let mut names = Vec::with_capacity(wanted.len());
    let mut number = 1u32;
    for name in wanted {
        let mut candidate = name.clone();
        if name.is_empty() {
            loop {
                candidate = format!("Column{number}");
                number += 1;
                if taken.insert(table_text_key(&candidate)) {
                    break;
                }
            }
        } else if used.contains(&table_text_key(name)) {
            candidate = (2..)
                .map(|suffix| format!("{name}{suffix}"))
                .find(|candidate| !taken.contains(&table_text_key(candidate)))
                .expect("the search for a free name is unbounded");
            taken.insert(table_text_key(&candidate));
        }
        used.insert(table_text_key(&candidate));
        names.push(candidate);
    }
    names
}

/// A formula that was written for one cell, at another.
fn formula_at(text: &str, (from_row, from_col): CellKey, (row, col): CellKey) -> String {
    if (from_row, from_col) == (row, col) {
        return text.to_string();
    }
    let relative = convert_formula_a1_to_r1c1(text, from_row, from_col);
    convert_formula_r1c1_to_a1(&relative, row, col)
}

impl Table {
    pub fn new(id: u32, name: impl Into<String>, range: Rect, columns: Vec<TableColumn>) -> Self {
        Self {
            relationship_id: String::new(),
            part_uri: String::new(),
            id,
            name: name.into(),
            comment: None,
            range,
            columns,
            header_row: true,
            totals_row: false,
            totals_row_shown: false,
            insert_row: false,
            auto_filter: None,
            sort_state: None,
            style: None,
            kind: TableKind::Range,
            changed: true,
        }
    }

    pub fn area(&self) -> TableArea {
        TableArea {
            range: self.range,
            header_row: self.header_row,
            totals_row: self.totals_row,
        }
    }

    /// The first and last data row, which may be the empty row of a table without data.
    pub fn data_rows(&self) -> Option<(u32, u32)> {
        self.area().data_rows()
    }

    pub fn data_range(&self) -> Option<Rect> {
        self.data_rows().map(|(row_first, row_last)| Rect {
            row_first,
            row_last,
            ..self.range
        })
    }

    pub fn header_range(&self) -> Option<Rect> {
        self.header_row.then_some(Rect {
            row_last: self.range.row_first,
            ..self.range
        })
    }

    pub fn totals_range(&self) -> Option<Rect> {
        self.totals_row.then_some(Rect {
            row_first: self.range.row_last,
            ..self.range
        })
    }

    /// The number of rows with data.
    pub fn row_count(&self) -> u32 {
        self.data_rows()
            .filter(|_| !self.insert_row)
            .map_or(0, |(first, last)| last - first + 1)
    }

    pub fn column_index(&self, name: &str) -> Option<usize> {
        let key = table_text_key(name);
        self.columns
            .iter()
            .position(|column| table_text_key(&column.name) == key)
    }

    /// Whether the table's filter hides rows.
    pub fn is_filtered(&self) -> bool {
        self.auto_filter.as_ref().is_some_and(AutoFilter::is_active)
    }

    /// The cells that the table's filter is for.
    pub fn filter_range(&self) -> Rect {
        Rect {
            row_last: self.range.row_last - u32::from(self.totals_row),
            ..self.range
        }
    }

    /// The worksheet column of a table column.
    fn sheet_column(&self, index: usize) -> u32 {
        self.range.col_first + index as u32
    }

    /// The first data row, where the formulas of calculated columns are written for.
    fn first_data_row(&self) -> u32 {
        self.range.row_first + u32::from(self.header_row)
    }

    fn new_column_id(&self) -> u32 {
        self.columns
            .iter()
            .map(|column| column.id)
            .max()
            .unwrap_or(0)
            + 1
    }

    fn column_names(&self) -> Vec<String> {
        self.columns
            .iter()
            .map(|column| column.name.clone())
            .collect()
    }

    /// Puts new columns before the one at `index`.
    fn insert_columns(&mut self, index: usize, names: Vec<String>) {
        let first_id = self.new_column_id();
        let count = names.len() as u32;
        let columns = names
            .into_iter()
            .zip(first_id..)
            .map(|(name, id)| TableColumn::new(id, name))
            .collect::<Vec<_>>();
        self.columns.splice(index..index, columns);
        if let Some(filter) = &mut self.auto_filter {
            let index = index as u32;
            filter.move_columns(|column| {
                Some(if column < index {
                    column
                } else {
                    column + count
                })
            });
        }
    }

    fn remove_columns(&mut self, first: usize, last: usize) {
        self.columns.drain(first..=last);
        if let Some(filter) = &mut self.auto_filter {
            let (first, last) = (first as u32, last as u32);
            filter.move_columns(|column| match column {
                column if column < first => Some(column),
                column if column <= last => None,
                column => Some(column - (last - first + 1)),
            });
        }
    }

    /// The table columns that a shift adds or removes, when it is about cells inside the table.
    /// A table that `grows` also takes in what goes after its last column.
    fn column_edit(&self, shift: StructuralShift, grows: bool) -> Option<ColumnEdit> {
        let range = self.range;
        if shift.axis != StructuralAxis::Columns
            || !shift.band_contains(range.row_first, range.row_last)
        {
            return None;
        }
        if shift.insert {
            let is_inside = range.col_first < shift.first + u32::from(grows)
                && shift.first <= range.col_last + u32::from(grows);
            return is_inside
                .then(|| ColumnEdit::Insert(shift.first - range.col_first, shift.count));
        }
        let first = shift.first.max(range.col_first);
        let last = (shift.first + shift.count - 1).min(range.col_last);
        (first <= last).then(|| ColumnEdit::Delete(first - range.col_first, last - range.col_first))
    }

    /// Whether the table can follow a shift. Its cells move together or not at all, its header
    /// row stays, and one data row is left.
    fn follows(&self, shift: StructuralShift, grows: bool) -> bool {
        let range = self.range;
        if shift.cuts(range) {
            return false;
        }
        if !shift.reaches(range) {
            return true;
        }
        let Some(moved) = shift.shift_rect(range) else {
            // All of the table is deleted, or it would leave the grid.
            return !shift.insert && self.kind != TableKind::Query;
        };
        if !self.is_sound() {
            return (moved.width(), moved.height()) == (range.width(), range.height());
        }
        match self.column_edit(shift, grows) {
            Some(ColumnEdit::Insert(..)) => return self.kind == TableKind::Range,
            Some(ColumnEdit::Delete(..)) => return self.kind != TableKind::Query,
            None => {}
        }
        if shift.insert {
            return shift.axis == StructuralAxis::Rows || moved.width() == range.width();
        }
        if shift.axis == StructuralAxis::Columns {
            return true;
        }
        let Some((first, last)) = self.data_rows() else {
            return false;
        };
        let deleted = shift.first..=shift.first + shift.count - 1;
        let loses_header = self.header_row && deleted.contains(&range.row_first);
        let loses_data = deleted.contains(&first) && deleted.contains(&last);
        !loses_header && !loses_data
    }

    /// Whether the table has one column for each of its cells across, and rows for data. A file
    /// may say otherwise. Such a table can move, but nothing in it can change.
    pub fn is_sound(&self) -> bool {
        self.columns.len() == self.range.width() as usize && self.data_rows().is_some()
    }

    /// How many rows and columns it is from the first cell of the table to that of a range.
    pub(super) fn way_to(&self, range: Rect) -> (i64, i64) {
        (
            i64::from(range.row_first) - i64::from(self.range.row_first),
            i64::from(range.col_first) - i64::from(self.range.col_first),
        )
    }

    /// The cells of the table when they are some rows and columns away.
    pub(super) fn moved_range(&self, by: (i64, i64)) -> OmResult<Rect> {
        moved_rect(self.range, by)
    }

    /// Puts the table, its filter, and its order some rows and columns away.
    pub(super) fn move_by(&mut self, by: (i64, i64)) -> OmResult<()> {
        self.range = moved_rect(self.range, by)?;
        if let Some(filter) = &mut self.auto_filter {
            filter.range = moved_rect(filter.range, by)?;
        }
        if let Some(sort) = &mut self.sort_state {
            sort.range = moved_rect(sort.range, by)?;
            for condition in &mut sort.conditions {
                condition.range = moved_rect(condition.range, by)?;
            }
        }
        self.changed = true;
        Ok(())
    }

    /// The name of a table's copy: that of the table and the number of the copy, or the next one
    /// that `is_free` lets pass.
    pub(super) fn free_name_like(
        name: &str,
        number: u32,
        is_free: impl Fn(&str) -> bool,
    ) -> OmResult<String> {
        // Something like `TAB12` is a cell.
        let mode = NameValidationMode::StrictExcel;
        let is_name = validate_defined_name(&format!("{name}{number}"), mode).is_ok();
        let separator = if is_name { "" } else { "_" };
        (number..number.saturating_add(10_000))
            .map(|number| format!("{name}{separator}{number}"))
            .find(|name| is_free(name))
            .ok_or_else(|| {
                OmError::unsupported(format!("there is no free name for a copy of table {name}"))
            })
    }

    pub(crate) fn formulas_mut(
        &mut self,
    ) -> impl Iterator<Item = (usize, bool, &mut TableFormula)> {
        self.columns
            .iter_mut()
            .enumerate()
            .flat_map(|(index, column)| {
                let formula = column
                    .formula
                    .as_mut()
                    .map(|formula| (index, false, formula));
                let totals = column
                    .totals
                    .formula
                    .as_mut()
                    .map(|formula| (index, true, formula));
                formula.into_iter().chain(totals)
            })
    }
}

impl WorksheetData {
    fn table_position(&self, table_id: u32) -> Option<usize> {
        self.structural_owners
            .tables
            .iter()
            .position(|table| table.id == table_id)
    }

    /// The table that has a cell of this rectangle.
    pub fn table_over(&self, rect: Rect) -> Option<&Table> {
        self.structural_owners
            .tables
            .iter()
            .find(|table| table.range.overlaps(&rect))
    }

    /// Whether a rectangle has neither content nor anything that keeps cells together.
    fn is_free(&self, rect: Rect) -> bool {
        self.cells
            .range((rect.row_first, 0)..=(rect.row_last, u32::MAX))
            .all(|(&(row, col), cell)| !rect.contains(row, col) || is_empty_cell(cell))
            && self.block_over(rect, None).is_none()
    }

    /// What keeps cells of a rectangle together: a table other than `except`, a merge, an array,
    /// or a pivot table.
    fn block_over(&self, rect: Rect, except: Option<u32>) -> Option<&'static str> {
        let owners = &self.structural_owners;
        if owners
            .tables
            .iter()
            .any(|table| Some(table.id) != except && table.range.overlaps(&rect))
        {
            return Some("another table");
        }
        if owners
            .merged_ranges
            .iter()
            .any(|merge| merge.overlaps(&rect))
        {
            return Some("merged cells");
        }
        if owners
            .pivot_table_ranges
            .iter()
            .any(|pivot| pivot.overlaps(&rect))
        {
            return Some("a pivot table");
        }
        let has_array = self
            .spill_ranges
            .values()
            .any(|range| range.overlaps(&rect))
            || self
                .dynamic_array_formulas
                .iter()
                .any(|&(row, col)| rect.contains(row, col))
            || self.formula_groups.values().any(|group| {
                group.kind != FormulaGroupKind::Shared
                    && group.range.overlaps(&rect)
                    && (group.range.width() > 1 || group.range.height() > 1)
            });
        has_array.then_some("an array formula")
    }

    /// Gives a cell of a table its content. Its style stays, or is the one that its row or column
    /// gives it.
    fn put_table_cell(&mut self, key: CellKey, value: CellValue, formula: Option<FormulaSource>) {
        let keys = BTreeSet::from([key]);
        self.drop_fixed_arrays(ReplacedCells::Keys(&keys));
        self.leave_shared_formulas(ReplacedCells::Keys(&keys));
        self.prepare_cell_for_edit(key);
        let style_id = match self.cells.get(&key) {
            Some(cell) => cell.style_id,
            None => self.inherited_style(key),
        };
        if style_id.is_none() && formula.is_none() && matches!(value, CellValue::Blank) {
            self.cells.remove(&key);
        } else {
            self.cells.insert(
                key,
                CellData {
                    value,
                    formula,
                    style_id,
                },
            );
        }
        self.dirty_cells.insert(key);
        self.dirty = true;
    }

    fn put_table_formula(&mut self, key: CellKey, text: String, is_array: bool) {
        let formula = FormulaSource {
            text,
            is_r1c1: false,
        };
        self.put_table_cell(key, CellValue::Blank, Some(formula));
        if is_array {
            self.formula_groups.insert(
                key,
                FormulaGroup {
                    kind: FormulaGroupKind::LegacyArray,
                    range: Rect::single_cell(key.0, key.1),
                    shared_index: None,
                    members: BTreeSet::new(),
                    inputs: BTreeSet::new(),
                },
            );
        }
    }

    /// Writes the formulas of calculated columns into data rows of a table. Cells that have
    /// something keep it if `only_empty` is set.
    fn fill_calculated_columns(
        &mut self,
        position: usize,
        first: u32,
        last: u32,
        only_empty: bool,
    ) {
        let table = &self.structural_owners.tables[position];
        let base_row = table.first_data_row();
        let formulas = table
            .columns
            .iter()
            .enumerate()
            .filter_map(|(index, column)| {
                Some((table.sheet_column(index), column.formula.clone()?))
            })
            .collect::<Vec<_>>();
        for (col, formula) in formulas {
            let relative = convert_formula_a1_to_r1c1(&formula.text, base_row, col);
            for row in first..=last {
                let has_content = self
                    .cells
                    .get(&(row, col))
                    .is_some_and(|cell| !is_empty_cell(cell));
                if only_empty && has_content {
                    continue;
                }
                let text = convert_formula_r1c1_to_a1(&relative, row, col);
                self.put_table_formula((row, col), text, formula.is_array);
            }
        }
    }

    /// Gives cells the styles of another row or column of a table. Cells that have a style keep
    /// it if `only_missing` is set.
    fn copy_table_styles(
        &mut self,
        pairs: impl Iterator<Item = (CellKey, CellKey)>,
        only_missing: bool,
    ) {
        for (from, to) in pairs {
            let style = match self.cells.get(&from) {
                Some(cell) => cell.style_id,
                None => self.inherited_style(from),
            };
            let old = self.cells.get(&to).and_then(|cell| cell.style_id);
            if style == old || (only_missing && old.is_some()) {
                continue;
            }
            if !self.cells.contains_key(&to) && style == self.inherited_style(to) {
                continue;
            }
            self.cells
                .entry(to)
                .or_insert(CellData {
                    value: CellValue::Blank,
                    formula: None,
                    style_id: None,
                })
                .style_id = style;
            self.dirty_cells.insert(to);
            self.dirty = true;
        }
    }

    /// Writes what a table states for the totals of a column into its totals cell.
    fn write_totals_cell(&mut self, position: usize, index: usize) {
        let table = &self.structural_owners.tables[position];
        if !table.totals_row {
            return;
        }
        let key = (table.range.row_last, table.sheet_column(index));
        let column = &table.columns[index];
        let totals = &column.totals;
        if let Some(number) = totals.calculation.subtotal() {
            let reference = table_column_reference(&table.name, &column.name);
            self.put_table_formula(key, format!("SUBTOTAL({number},{reference})"), false);
        } else if let Some(formula) = totals.formula.clone() {
            self.put_table_formula(key, formula.text, formula.is_array);
        } else {
            let value = totals
                .label
                .clone()
                .map_or(CellValue::Blank, CellValue::Text);
            self.put_table_cell(key, value, None);
        }
    }

    /// What the content of a totals cell means for its column.
    fn totals_of_cell(&self, table: &Table, index: usize) -> ColumnTotals {
        let cell = self
            .cells
            .get(&(table.range.row_last, table.sheet_column(index)));
        let formula = cell.and_then(|cell| cell.formula.as_ref());
        let Some(formula) = formula else {
            let label = cell
                .map(|cell| header_text(&cell.value))
                .unwrap_or_default();
            return ColumnTotals {
                label: (!label.is_empty()).then_some(label),
                ..ColumnTotals::default()
            };
        };
        let plain = |text: &str| table_text_key(text).replace([' ', '\n'], "");
        let text = plain(&formula.text);
        let name = &table.columns[index].name;
        let calculation = TotalsCalculation::SUBTOTALS
            .iter()
            .find(|(_, number)| {
                [table.name.as_str(), ""].iter().any(|table_name| {
                    let reference = table_column_reference(table_name, name);
                    text == plain(&format!("SUBTOTAL({number},{reference})"))
                })
            })
            .map(|(calculation, _)| *calculation);
        match calculation {
            Some(calculation) => ColumnTotals {
                calculation,
                ..ColumnTotals::default()
            },
            None => ColumnTotals {
                calculation: TotalsCalculation::Custom,
                label: None,
                formula: Some(TableFormula {
                    text: if formula.is_r1c1 {
                        convert_formula_r1c1_to_a1(
                            &formula.text,
                            table.range.row_last,
                            table.sheet_column(index),
                        )
                    } else {
                        formula.text.clone()
                    },
                    is_array: false,
                }),
            },
        }
    }

    /// The formula that every data cell of a table column has, if there is one, or `Some(None)`
    /// when none of them has a formula.
    fn common_formula(&self, table: &Table, index: usize) -> Option<Option<TableFormula>> {
        let (first, last) = table.data_rows()?;
        let col = table.sheet_column(index);
        let relative = |row: u32| {
            let formula = self.cells.get(&(row, col))?.formula.as_ref()?;
            Some(if formula.is_r1c1 {
                formula.text.clone()
            } else {
                convert_formula_a1_to_r1c1(&formula.text, row, col)
            })
        };
        let formula = relative(first);
        if (first + 1..=last).any(|row| relative(row) != formula) {
            return None;
        }
        Some(formula.map(|formula| {
            TableFormula {
                text: convert_formula_r1c1_to_a1(&formula, first, col),
                is_array: self
                    .formula_groups
                    .get(&(first, col))
                    .is_some_and(|group| group.kind == FormulaGroupKind::LegacyArray),
            }
        }))
    }

    /// Refuses tables that do not match the relationships of the worksheet's source.
    pub(crate) fn validate_tables(&self, sheet_id: SheetId) -> OmResult<()> {
        let owners = &self.structural_owners;
        let declared = owners
            .table_relationship_ids
            .iter()
            .map(String::as_str)
            .collect::<BTreeSet<_>>();
        if declared.len() != owners.table_relationship_ids.len() {
            return Err(OmError::invalid_state(format!(
                "worksheet {} has duplicate structural table relationship IDs",
                sheet_id.0,
            )));
        }
        if !self.has_all_tables() {
            return Err(OmError::invalid_state(format!(
                "worksheet {} structural table owner bindings do not match table relationships",
                sheet_id.0,
            )));
        }
        for table in &owners.tables {
            if table.relationship_id.is_empty() != table.part_uri.is_empty() {
                return Err(OmError::invalid_state(format!(
                    "worksheet {} has an incomplete structural table owner binding",
                    sheet_id.0,
                )));
            }
            ExcelLimits::validate_rect(table.range).map_err(|_| {
                OmError::invalid_state(format!(
                    "worksheet {} table '{}' has an out-of-grid range",
                    sheet_id.0, table.name,
                ))
            })?;
        }
        Ok(())
    }

    /// Whether every table that the worksheet's source names was read.
    fn has_all_tables(&self) -> bool {
        let owners = &self.structural_owners;
        let mut read = owners
            .tables
            .iter()
            .map(|table| &table.relationship_id)
            .filter(|id| !id.is_empty())
            .collect::<Vec<_>>();
        let mut declared = owners.table_relationship_ids.iter().collect::<Vec<_>>();
        read.sort_unstable();
        declared.sort_unstable();
        read == declared
    }

    pub(crate) fn ensure_tables_are_read(&self, sheet_id: SheetId, member: &str) -> OmResult<()> {
        if self.has_all_tables() {
            return Ok(());
        }
        Err(OmError::unsupported(format!(
            "Range.{member} is not supported while worksheet {} has tables that were not read",
            sheet_id.0,
        )))
    }

    /// Whether a cell is the header of a table's column, which is always text.
    pub fn is_table_header(&self, row: u32, col: u32) -> bool {
        (self.structural_owners.tables.iter())
            .filter_map(Table::header_range)
            .any(|header| header.contains(row, col))
    }

    /// Refuses a formula in a header cell, whose text is the name of its column.
    pub(crate) fn ensure_headers_get_no_formula(
        &self,
        mut formulas: impl Iterator<Item = CellKey>,
    ) -> OmResult<()> {
        let headers = self
            .structural_owners
            .tables
            .iter()
            .filter_map(Table::header_range)
            .collect::<Vec<_>>();
        if headers.is_empty() {
            return Ok(());
        }
        match formulas.find(|&(row, col)| headers.iter().any(|header| header.contains(row, col))) {
            Some((row, col)) => Err(OmError::unsupported(format!(
                "a formula in the table header cell R{row}C{col} is not supported"
            ))),
            None => Ok(()),
        }
    }
}

impl WorkbookState {
    pub fn table(&self, sheet_id: SheetId, table_id: u32) -> OmResult<&Table> {
        self.worksheet_data_for_sheet(sheet_id)?
            .structural_owners
            .tables
            .iter()
            .find(|table| table.id == table_id)
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "the table is no longer there"))
    }

    /// A table for a change that needs its columns and rows to fit its range.
    fn sound_table(&self, sheet_id: SheetId, table_id: u32) -> OmResult<&Table> {
        let table = self.table(sheet_id, table_id)?;
        if table.is_sound() {
            return Ok(table);
        }
        Err(OmError::unsupported(format!(
            "changing the table '{}', whose columns or rows do not fit its range, is not supported",
            table.name,
        )))
    }

    fn table_position(&self, sheet_id: SheetId, table_id: u32) -> OmResult<usize> {
        self.worksheet_data_for_sheet(sheet_id)?
            .table_position(table_id)
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "the table is no longer there"))
    }

    /// A table for a change that its cells and formulas need not follow.
    pub fn table_mut(&mut self, sheet_id: SheetId, table_id: u32) -> OmResult<&mut Table> {
        let position = self.table_position(sheet_id, table_id)?;
        let data = self.worksheet_data_for_sheet_mut(sheet_id)?;
        data.dirty = true;
        let table = &mut data.structural_owners.tables[position];
        table.changed = true;
        Ok(table)
    }

    pub fn tables(&self) -> impl Iterator<Item = (SheetId, &Table)> {
        self.worksheet_data.iter().flat_map(|(&sheet_id, data)| {
            data.structural_owners
                .tables
                .iter()
                .map(move |table| (sheet_id, table))
        })
    }

    /// Refuses a table name that is not one or that something else has.
    pub(super) fn ensure_table_name_is_free(
        &self,
        name: &str,
        except: Option<u32>,
    ) -> OmResult<()> {
        validate_defined_name(name, NameValidationMode::StrictExcel)
            .map_err(|_| invalid(format!("'{name}' cannot be the name of a table")))?;
        let key = table_text_key(name);
        let is_taken = self
            .tables()
            .any(|(_, table)| Some(table.id) != except && table_text_key(&table.name) == key)
            || self
                .defined_names
                .lookup_in_scope(NameScope::Workbook, name)
                .is_some();
        if is_taken {
            return Err(invalid(format!("the name '{name}' is already in use")));
        }
        Ok(())
    }

    fn ensure_table_fits(
        &self,
        sheet_id: SheetId,
        range: Rect,
        except: Option<u32>,
    ) -> OmResult<()> {
        ExcelLimits::validate_rect(range)?;
        match self
            .worksheet_data_for_sheet(sheet_id)?
            .block_over(range, except)
        {
            Some(block) => Err(invalid(format!("a table cannot overlap {block}"))),
            None => Ok(()),
        }
    }

    /// Rewrites every formula that names a table for what becomes of it. `table` has the names
    /// from before the change and the place from after it.
    pub(crate) fn change_table_references(
        &mut self,
        sheet_id: SheetId,
        table: &Table,
        change: &TableChange<'_>,
    ) -> OmResult<()> {
        for (&owner_id, data) in &mut self.worksheet_data {
            let is_own_sheet = owner_id == sheet_id;
            let rewrite = |key: CellKey, formula: &FormulaSource| {
                let cell = is_own_sheet.then_some(key);
                let text = change.rewrite(&formula.text, table, cell);
                if text == formula.text {
                    return None;
                }
                if !formula.is_r1c1 || !matches!(change, TableChange::Unlisted(_)) {
                    return Some(text.into_owned());
                }
                // The new references are A1 ones.
                let a1 = convert_formula_r1c1_to_a1(&formula.text, key.0, key.1);
                let a1 = change.rewrite(&a1, table, cell);
                Some(convert_formula_a1_to_r1c1(&a1, key.0, key.1))
            };
            data.rewrite_formulas(false, rewrite);
        }
        for (&owner_id, data) in &mut self.worksheet_data {
            for other in &mut data.structural_owners.tables {
                let is_own_sheet = owner_id == sheet_id;
                let (first, last) = (other.first_data_row(), other.range.row_last);
                let first_column = other.range.col_first;
                let mut changed = false;
                for (index, is_total, formula) in other.formulas_mut() {
                    let cell = (
                        if is_total { last } else { first },
                        first_column + index as u32,
                    );
                    let text = change.rewrite(&formula.text, table, is_own_sheet.then_some(cell));
                    if text != formula.text {
                        formula.text = text.into_owned();
                        changed = true;
                    }
                }
                other.changed |= changed;
                data.dirty |= changed;
            }
        }
        let names = self
            .defined_names
            .iter()
            .filter_map(|name| {
                let text = change.rewrite(&name.refers_to.text, table, None);
                (text != name.refers_to.text).then(|| {
                    let refers_to = FormulaSource {
                        text: text.into_owned(),
                        ..name.refers_to.clone()
                    };
                    (name.id, refers_to)
                })
            })
            .collect::<Vec<_>>();
        for (id, refers_to) in names {
            self.defined_names.set_refers_to_by_id(id, refers_to)?;
        }
        Ok(())
    }

    /// Makes a table of some cells and returns its id.
    pub fn add_table(
        &mut self,
        sheet_id: SheetId,
        range: Rect,
        headers: TableHeaders,
        name: Option<&str>,
        style: Option<TableStyle>,
        check: ShiftCheck<'_>,
    ) -> OmResult<u32> {
        if self.worksheets[self.worksheet_index(sheet_id)?].kind != SheetKind::Worksheet {
            return Err(invalid("only a worksheet can have a table"));
        }
        self.ensure_table_fits(sheet_id, range, None)?;
        let id = self
            .tables()
            .map(|(_, table)| table.id)
            .max()
            .unwrap_or(0)
            .checked_add(1)
            .ok_or_else(|| OmError::invalid_state("the workbook has no free table id"))?;
        let name = match name {
            Some(name) => {
                self.ensure_table_name_is_free(name, None)?;
                name.to_string()
            }
            None => (id..)
                .map(|number| format!("Table{number}"))
                .find(|name| self.ensure_table_name_is_free(name, None).is_ok())
                .ok_or_else(|| OmError::invalid_state("the workbook has no free table name"))?,
        };
        let mut range = range;
        let mut insert_row = false;
        let wanted = match headers {
            TableHeaders::InFirstRow(texts) => {
                if texts.len() != range.width() as usize {
                    return Err(invalid("a table needs one header for each column"));
                }
                if range.height() == 1 {
                    self.make_room(sheet_id, range, range.row_first + 1, check)?;
                    range.row_last += 1;
                    insert_row = true;
                }
                texts
            }
            TableHeaders::Missing => {
                self.make_room(sheet_id, range, range.row_first, check)?;
                range.row_last += 1;
                vec![String::new(); range.width() as usize]
            }
        };
        let names = unique_names(
            &wanted
                .into_iter()
                .map(|name| name.chars().take(MAX_COLUMN_NAME_LENGTH).collect())
                .collect::<Vec<_>>(),
        );
        let columns = names
            .iter()
            .zip(1..)
            .map(|(name, id)| TableColumn::new(id, name))
            .collect();
        let mut table = Table::new(id, name, range, columns);
        table.insert_row = insert_row;
        table.auto_filter = Some(AutoFilter::new(table.filter_range()));
        table.style = style;
        let data = self.worksheet_data_for_sheet_mut(sheet_id)?;
        for (index, name) in names.into_iter().enumerate() {
            let key = (range.row_first, table.sheet_column(index));
            let is_there = data
                .cells
                .get(&key)
                .is_some_and(|cell| is_header(cell, &name));
            if !is_there {
                data.put_table_cell(key, CellValue::Text(name), None);
            }
        }
        data.structural_owners.tables.push(table);
        data.layout_changes.tables = true;
        data.dirty = true;
        Ok(id)
    }

    fn shift_table_cells(
        &mut self,
        sheet_id: SheetId,
        cells: CellShift,
        check: ShiftCheck<'_>,
    ) -> OmResult<()> {
        check(cells.structural())?;
        self.shift_cells(sheet_id, cells).map(|_| ())
    }

    /// Inserts a row of cells into or right after a range. The row below the range takes in the
    /// cells that move if it is free, and all cells below move otherwise.
    fn make_room(
        &mut self,
        sheet_id: SheetId,
        range: Rect,
        row: u32,
        check: ShiftCheck<'_>,
    ) -> OmResult<()> {
        let until = self.free_rows_after(sheet_id, range, 1)?;
        self.shift_table_cells(
            sheet_id,
            CellShift {
                until,
                ..CellShift::new(
                    Rect {
                        row_first: row,
                        row_last: row,
                        ..range
                    },
                    CellShiftDirection::Down,
                )
            },
            check,
        )
    }

    /// The last of the rows that a range can take in without moving cells, if they are free.
    fn free_rows_after(&self, sheet_id: SheetId, range: Rect, count: u32) -> OmResult<Option<u32>> {
        let last = range.row_last.saturating_add(count);
        if last > ExcelLimits::MAX_ROW_INDEX {
            return Err(invalid("the worksheet has no more rows for the table"));
        }
        let below = Rect {
            row_first: range.row_last + 1,
            row_last: last,
            ..range
        };
        let is_free = self.worksheet_data_for_sheet(sheet_id)?.is_free(below);
        Ok(is_free.then_some(last))
    }

    fn free_columns_after(
        &self,
        sheet_id: SheetId,
        range: Rect,
        count: u32,
    ) -> OmResult<Option<u32>> {
        let last = range.col_last.saturating_add(count);
        if last > ExcelLimits::MAX_COLUMN_INDEX {
            return Err(invalid("the worksheet has no more columns for the table"));
        }
        let beside = Rect {
            col_first: range.col_last + 1,
            col_last: last,
            ..range
        };
        let is_free = self.worksheet_data_for_sheet(sheet_id)?.is_free(beside);
        Ok(is_free.then_some(last))
    }

    /// Adds data rows to a table before the one at `index`, counted from zero, or at its end. The
    /// cells below the table stay where they are if there is room, unless `always_shift` is set.
    pub fn insert_table_rows(
        &mut self,
        sheet_id: SheetId,
        table_id: u32,
        index: u32,
        count: u32,
        always_shift: bool,
        check: ShiftCheck<'_>,
    ) -> OmResult<()> {
        let table = self.sound_table(sheet_id, table_id)?.clone();
        if index > table.row_count() {
            return Err(invalid("the table has no row at this position"));
        }
        let (first, last) = table
            .data_rows()
            .ok_or_else(|| OmError::invalid_state("the table has no data rows"))?;
        // The empty row that a table without data has becomes its first one.
        let added = count - u32::from(table.insert_row && count > 0);
        let row = if table.insert_row {
            last + 1
        } else {
            first + index
        };
        if added > 0 {
            let free = self.free_rows_after(sheet_id, table.range, added)?;
            self.shift_table_cells(
                sheet_id,
                CellShift {
                    until: free.filter(|_| !always_shift),
                    grows_from: (row == last + 1).then_some(first),
                    grown_table: Some(table_id),
                    ..CellShift::new(
                        Rect {
                            row_first: row,
                            row_last: row + added - 1,
                            ..table.range
                        },
                        CellShiftDirection::Down,
                    )
                },
                check,
            )?;
        }
        if table.insert_row && count > 0 {
            let position = self.table_position(sheet_id, table_id)?;
            self.table_mut(sheet_id, table_id)?.insert_row = false;
            self.worksheet_data_for_sheet_mut(sheet_id)?
                .fill_calculated_columns(position, first, last, false);
        }
        if row == first && added > 0 {
            // The row above is no data row. The new rows look like the one that was first.
            let columns = table.range.col_first..=table.range.col_last;
            let pairs = (row..row + added).flat_map(|to| {
                columns
                    .clone()
                    .map(move |col| ((row + added, col), (to, col)))
            });
            self.worksheet_data_for_sheet_mut(sheet_id)?
                .copy_table_styles(pairs, false);
        }
        Ok(())
    }

    /// Removes data rows of a table and moves up what is below them. A table that loses all of
    /// them keeps one empty row.
    pub fn delete_table_rows(
        &mut self,
        sheet_id: SheetId,
        table_id: u32,
        index: u32,
        count: u32,
        check: ShiftCheck<'_>,
    ) -> OmResult<()> {
        let table = self.sound_table(sheet_id, table_id)?.clone();
        let row_count = table.row_count();
        if count == 0 || index.checked_add(count).is_none_or(|end| end > row_count) {
            return Err(invalid("the table has no row at this position"));
        }
        let first = table.first_data_row();
        let is_emptied = count == row_count;
        let deleted = count - u32::from(is_emptied);
        if deleted > 0 {
            let row = first + index;
            self.shift_table_cells(
                sheet_id,
                CellShift::new(
                    Rect {
                        row_first: row,
                        row_last: row + deleted - 1,
                        ..table.range
                    },
                    CellShiftDirection::Up,
                ),
                check,
            )?;
        }
        if is_emptied {
            let data = self.worksheet_data_for_sheet_mut(sheet_id)?;
            for col in table.range.col_first..=table.range.col_last {
                data.put_table_cell((first, col), CellValue::Blank, None);
            }
            self.table_mut(sheet_id, table_id)?.insert_row = true;
        }
        Ok(())
    }

    /// Adds columns to a table before the one at `index`, or at its end.
    pub fn insert_table_columns(
        &mut self,
        sheet_id: SheetId,
        table_id: u32,
        index: u32,
        count: u32,
        check: ShiftCheck<'_>,
    ) -> OmResult<()> {
        let table = self.sound_table(sheet_id, table_id)?;
        let range = table.range;
        if index > range.width() || count == 0 {
            return Err(invalid("the table has no column at this position"));
        }
        if table.kind != TableKind::Range {
            return Err(OmError::unsupported(
                "adding a column to a table that is filled from outside is not supported",
            ));
        }
        let col = range.col_first + index;
        let until = self.free_columns_after(sheet_id, range, count)?;
        self.shift_table_cells(
            sheet_id,
            CellShift {
                until,
                grown_table: Some(table_id),
                ..CellShift::new(
                    Rect {
                        col_first: col,
                        col_last: col + count - 1,
                        ..range
                    },
                    CellShiftDirection::Right,
                )
            },
            check,
        )
    }

    /// Removes a column of a table and moves what is right of it to the left.
    pub fn delete_table_column(
        &mut self,
        sheet_id: SheetId,
        table_id: u32,
        index: u32,
        check: ShiftCheck<'_>,
    ) -> OmResult<()> {
        let range = self.sound_table(sheet_id, table_id)?.range;
        if index >= range.width() {
            return Err(invalid("the table has no column at this position"));
        }
        if range.width() == 1 {
            return self.delete_table(sheet_id, table_id);
        }
        let col = range.col_first + index;
        self.shift_table_cells(
            sheet_id,
            CellShift::new(
                Rect {
                    col_first: col,
                    col_last: col,
                    ..range
                },
                CellShiftDirection::Left,
            ),
            check,
        )
    }

    /// Gives a table another range, which starts in the same row. No cell moves: the table takes
    /// in the cells that are there and leaves the others. `headers` are the texts that the cells
    /// of the new header row show.
    pub fn resize_table(
        &mut self,
        sheet_id: SheetId,
        table_id: u32,
        range: Rect,
        headers: &[String],
    ) -> OmResult<()> {
        let old = self.sound_table(sheet_id, table_id)?.clone();
        if range == old.range {
            return Ok(());
        }
        if range.row_first != old.range.row_first || !range.overlaps(&old.range) {
            return Err(invalid(
                "the new range of a table must start in its first row and overlap it",
            ));
        }
        if range.height() < 1 + u32::from(old.header_row) + u32::from(old.totals_row) {
            return Err(invalid("a table needs a row for data"));
        }
        if old.totals_row && range.row_last != old.range.row_last {
            return Err(OmError::unsupported(
                "changing the rows of a table with a totals row is not supported",
            ));
        }
        if headers.len() != range.width() as usize {
            return Err(invalid("a table needs one header for each column"));
        }
        let changes_columns =
            (range.col_first, range.col_last) != (old.range.col_first, old.range.col_last);
        if changes_columns && old.kind != TableKind::Range {
            return Err(OmError::unsupported(
                "changing the columns of a table that is filled from outside is not supported",
            ));
        }
        self.ensure_table_fits(sheet_id, range, Some(table_id))?;
        // Columns keep their place on the worksheet. New ones take their names from the cells.
        let old_index = |col: u32| {
            (old.range.col_first..=old.range.col_last)
                .contains(&col)
                .then(|| (col - old.range.col_first) as usize)
        };
        let wanted = (range.col_first..=range.col_last)
            .zip(headers)
            .map(|(col, text)| match old_index(col) {
                Some(index) => old.columns[index].name.clone(),
                None if old.header_row => text.chars().take(MAX_COLUMN_NAME_LENGTH).collect(),
                None => String::new(),
            })
            .collect::<Vec<_>>();
        // The names of the columns that stay win over those of new ones.
        let mut order = (0..wanted.len()).collect::<Vec<_>>();
        order.sort_by_key(|&place| old_index(range.col_first + place as u32).is_none());
        let ordered = order
            .iter()
            .map(|&place| wanted[place].clone())
            .collect::<Vec<_>>();
        let mut names = vec![String::new(); wanted.len()];
        for (place, name) in order.into_iter().zip(unique_names(&ordered)) {
            names[place] = name;
        }
        let mut table = old.clone();
        let mut next_id = old.new_column_id();
        table.columns = names
            .into_iter()
            .zip(range.col_first..)
            .map(|(name, col)| match old_index(col) {
                Some(index) => old.columns[index].clone(),
                None => {
                    next_id += 1;
                    TableColumn::new(next_id - 1, name)
                }
            })
            .collect();
        table.range = range;
        table.changed = true;
        let filter_range = table.filter_range();
        if let Some(filter) = &mut table.auto_filter {
            filter.range = filter_range;
            filter.move_columns(|column| {
                let col = old.range.col_first + column;
                (range.col_first..=range.col_last)
                    .contains(&col)
                    .then(|| col - range.col_first)
            });
        }
        table.sort_state = table.sort_state.filter(|sort| {
            sort.range.row_last <= range.row_last
                && range.col_first <= sort.range.col_first
                && sort.range.col_last <= range.col_last
        });
        let removed = old
            .columns
            .iter()
            .zip(old.range.col_first..)
            .filter(|(_, col)| !(range.col_first..=range.col_last).contains(col))
            .map(|(column, _)| table_text_key(&column.name))
            .collect::<Vec<_>>();
        let position = self.table_position(sheet_id, table_id)?;
        let old_rows = old.data_rows();
        let new_rows = table.data_rows();
        let columns = table.columns.clone();
        let data = self.worksheet_data_for_sheet_mut(sheet_id)?;
        data.structural_owners.tables[position] = table;
        data.dirty = true;
        for (index, column) in columns.into_iter().enumerate() {
            let col = range.col_first + index as u32;
            if old.header_row && old_index(col).is_none() {
                data.put_table_cell((range.row_first, col), CellValue::Text(column.name), None);
            }
        }
        if let (Some((_, old_last)), Some((_, last))) = (old_rows, new_rows)
            && last > old_last
        {
            data.fill_calculated_columns(position, old_last + 1, last, true);
            let pairs = (old_last + 1..=last).flat_map(|row| {
                (range.col_first..=range.col_last).map(move |col| ((old_last, col), (row, col)))
            });
            data.copy_table_styles(pairs, true);
            data.structural_owners.tables[position].insert_row = false;
        }
        if !removed.is_empty() {
            let changes = removed.into_iter().map(|key| (key, None)).collect();
            self.change_table_references(
                sheet_id,
                &Table { range, ..old },
                &TableChange::Columns(changes),
            )?;
        }
        Ok(())
    }

    /// Gives a table another name, which all formulas follow.
    pub fn rename_table(&mut self, sheet_id: SheetId, table_id: u32, name: &str) -> OmResult<()> {
        let old = self.table(sheet_id, table_id)?.clone();
        if old.name == name {
            return Ok(());
        }
        self.ensure_table_name_is_free(name, Some(table_id))?;
        self.table_mut(sheet_id, table_id)?.name = name.to_string();
        self.table_source_changes.push(TableSourceChange {
            table: old.name.clone(),
            source: TableSource::Table(name.to_string()),
            changes_before: self.reference_changes.len(),
        });
        self.change_table_references(sheet_id, &old, &TableChange::Renamed(name))
    }

    /// Gives a column of a table another name, which its header cell and all formulas follow.
    pub fn rename_table_column(
        &mut self,
        sheet_id: SheetId,
        table_id: u32,
        index: usize,
        name: &str,
    ) -> OmResult<()> {
        let table = self.sound_table(sheet_id, table_id)?;
        let Some(column) = table.columns.get(index) else {
            return Err(invalid("the table has no column at this position"));
        };
        if name.is_empty() || name.chars().count() > MAX_COLUMN_NAME_LENGTH {
            return Err(invalid(
                "a table column needs a name of 1 to 255 characters",
            ));
        }
        if column.name == name {
            return Ok(());
        }
        if table.column_index(name).is_some_and(|other| other != index) {
            return Err(invalid(format!("the table already has a column '{name}'")));
        }
        self.set_column_names(
            sheet_id,
            table_id,
            BTreeMap::from([(index, name.to_string())]),
        )
    }

    fn set_column_names(
        &mut self,
        sheet_id: SheetId,
        table_id: u32,
        names: BTreeMap<usize, String>,
    ) -> OmResult<()> {
        let old = self.sound_table(sheet_id, table_id)?.clone();
        let table = self.table_mut(sheet_id, table_id)?;
        for (&index, name) in &names {
            table.columns[index].name.clone_from(name);
        }
        if old.header_row {
            let data = self.worksheet_data_for_sheet_mut(sheet_id)?;
            for (&index, name) in &names {
                let key = (old.range.row_first, old.sheet_column(index));
                let is_there = data
                    .cells
                    .get(&key)
                    .is_some_and(|cell| is_header(cell, name));
                if !is_there {
                    data.put_table_cell(key, CellValue::Text(name.clone()), None);
                }
            }
        }
        let changes = names
            .iter()
            .map(|(&index, name)| {
                (
                    table_text_key(&old.columns[index].name),
                    Some(name.as_str()),
                )
            })
            .collect();
        self.change_table_references(sheet_id, &old, &TableChange::Columns(changes))
    }

    /// Shows or hides the header row. Its cells take the row above the data, which moves down
    /// if that row is in use.
    pub fn set_table_header_row(
        &mut self,
        sheet_id: SheetId,
        table_id: u32,
        shown: bool,
        check: ShiftCheck<'_>,
    ) -> OmResult<()> {
        let table = self.sound_table(sheet_id, table_id)?.clone();
        if table.header_row == shown {
            return Ok(());
        }
        let mut range = table.range;
        if shown {
            let above = Rect {
                row_first: range.row_first.saturating_sub(1).max(1),
                row_last: range.row_first.saturating_sub(1).max(1),
                ..range
            };
            let is_free =
                range.row_first > 1 && self.worksheet_data_for_sheet(sheet_id)?.is_free(above);
            if is_free {
                range.row_first -= 1;
            } else {
                self.make_room(sheet_id, range, range.row_first, check)?;
                range.row_last += 1;
            }
        } else {
            let data = self.worksheet_data_for_sheet_mut(sheet_id)?;
            for col in range.col_first..=range.col_last {
                data.put_table_cell((range.row_first, col), CellValue::Blank, None);
            }
            range.row_first += 1;
        }
        let table = self.table_mut(sheet_id, table_id)?;
        table.range = range;
        table.header_row = shown;
        // The buttons of a filter are in the header cells.
        table.auto_filter = shown.then(|| AutoFilter::new(table.filter_range()));
        let names = table.column_names();
        if shown {
            let data = self.worksheet_data_for_sheet_mut(sheet_id)?;
            for (name, col) in names.into_iter().zip(range.col_first..) {
                data.put_table_cell((range.row_first, col), CellValue::Text(name), None);
            }
        }
        Ok(())
    }

    /// Shows or hides the totals row, which is below the data. Cells there move down when they are
    /// in use. A table that never had one gets a label and the total of its last column.
    pub fn set_table_totals_row(
        &mut self,
        sheet_id: SheetId,
        table_id: u32,
        shown: bool,
        check: ShiftCheck<'_>,
    ) -> OmResult<()> {
        let table = self.sound_table(sheet_id, table_id)?.clone();
        if table.totals_row == shown {
            return Ok(());
        }
        let range = table.range;
        let position = self.table_position(sheet_id, table_id)?;
        if !shown {
            let data = self.worksheet_data_for_sheet_mut(sheet_id)?;
            for col in range.col_first..=range.col_last {
                let key = (range.row_last, col);
                data.put_table_cell(key, CellValue::Blank, None);
                if data.cells.remove(&key).is_some() {
                    data.dirty_cells.insert(key);
                }
            }
            let table = self.table_mut(sheet_id, table_id)?;
            table.range.row_last -= 1;
            table.totals_row = false;
            return Ok(());
        }
        self.make_room(sheet_id, range, range.row_last + 1, check)?;
        let has_settings = table
            .columns
            .iter()
            .any(|column| column.totals != ColumnTotals::default());
        let last = table.columns.len() - 1;
        let sums_last = {
            let data = self.worksheet_data_for_sheet(sheet_id)?;
            let col = table.sheet_column(last);
            table.data_rows().is_some_and(|(first, last)| {
                (first..=last).any(|row| {
                    data.cells
                        .get(&(row, col))
                        .is_some_and(|cell| matches!(cell.value, CellValue::Number(_)))
                })
            })
        };
        let table = self.table_mut(sheet_id, table_id)?;
        table.range.row_last += 1;
        table.totals_row = true;
        table.totals_row_shown = true;
        if !has_settings {
            if last > 0 {
                table.columns[0].totals.label = Some("Total".to_string());
            }
            table.columns[last].totals.calculation = if sums_last {
                TotalsCalculation::Sum
            } else {
                TotalsCalculation::Count
            };
        }
        let data = self.worksheet_data_for_sheet_mut(sheet_id)?;
        for index in 0..=last {
            data.write_totals_cell(position, index);
        }
        let pairs = (range.col_first..=range.col_last)
            .map(|col| ((range.row_last, col), (range.row_last + 1, col)));
        data.copy_table_styles(pairs, true);
        Ok(())
    }

    /// Chooses what the totals row shows for a column.
    pub fn set_table_column_totals(
        &mut self,
        sheet_id: SheetId,
        table_id: u32,
        index: usize,
        totals: ColumnTotals,
    ) -> OmResult<()> {
        let position = self.table_position(sheet_id, table_id)?;
        let table = self.table_mut(sheet_id, table_id)?;
        let Some(column) = table.columns.get_mut(index) else {
            return Err(invalid("the table has no column at this position"));
        };
        column.totals = totals;
        self.worksheet_data_for_sheet_mut(sheet_id)?
            .write_totals_cell(position, index);
        Ok(())
    }

    /// Makes plain cells of a table. Formulas that name it get the references of its cells.
    pub fn unlist_table(&mut self, sheet_id: SheetId, table_id: u32) -> OmResult<()> {
        let table = self.take_table(sheet_id, table_id)?;
        let sheet_name = self.worksheets[self.worksheet_index(sheet_id)?]
            .name
            .clone();
        self.table_source_changes.push(TableSourceChange {
            table: table.name.clone(),
            source: TableSource::Cells(sheet_name.clone(), table.filter_range()),
            changes_before: self.reference_changes.len(),
        });
        self.change_table_references(sheet_id, &table, &TableChange::Unlisted(&sheet_name))
    }

    /// Removes a table with the content and the formats of its cells.
    pub fn delete_table(&mut self, sheet_id: SheetId, table_id: u32) -> OmResult<()> {
        let table = self.take_table(sheet_id, table_id)?;
        let data = self.worksheet_data_for_sheet_mut(sheet_id)?;
        for row in table.range.row_first..=table.range.row_last {
            for col in table.range.col_first..=table.range.col_last {
                data.put_table_cell((row, col), CellValue::Blank, None);
                data.cells.remove(&(row, col));
            }
        }
        self.change_table_references(sheet_id, &table, &TableChange::Deleted)
    }

    /// Takes the tables that are wholly in some cells off a worksheet, to go where the cells are
    /// moved. What names them stays as it is.
    pub fn lift_tables(&mut self, sheet_id: SheetId, cells: Rect) -> OmResult<Vec<Table>> {
        let data = self.worksheet_data_for_sheet_mut(sheet_id)?;
        let mut lifted = Vec::new();
        for position in (0..data.structural_owners.tables.len()).rev() {
            let range = data.structural_owners.tables[position].range;
            if cells.contains(range.row_first, range.col_first)
                && cells.contains(range.row_last, range.col_last)
            {
                lifted.push(data.structural_owners.tables[position].clone());
                let table = data.structural_owners.tables.remove(position);
                data.structural_owners
                    .sort_drafts
                    .remove(&SortPlace::Table(table.id));
            }
        }
        lifted.reverse();
        Ok(lifted)
    }

    /// Puts lifted tables down again, some rows and columns away and maybe on another worksheet.
    pub fn put_down_tables(
        &mut self,
        (from, to): (SheetId, SheetId),
        tables: Vec<Table>,
        (rows, columns): (i64, i64),
    ) -> OmResult<()> {
        for mut table in tables {
            if from != to {
                if table.kind != TableKind::Range {
                    return Err(OmError::unsupported(
                        "moving a table that is filled from outside to another worksheet is not supported",
                    ));
                }
                let owners = &mut self.worksheet_data_for_sheet_mut(from)?.structural_owners;
                owners
                    .table_relationship_ids
                    .retain(|id| *id != table.relationship_id);
                table.part_uri = String::new();
                table.relationship_id = String::new();
                for id in [from, to] {
                    self.worksheet_data_for_sheet_mut(id)?.layout_changes.tables = true;
                }
            }
            table.move_by((rows, columns))?;
            self.ensure_table_fits(to, table.range, None)?;
            for id in [from, to] {
                self.worksheet_data_for_sheet_mut(id)?.dirty = true;
            }
            let data = self.worksheet_data_for_sheet_mut(to)?;
            data.structural_owners.tables.push(table);
        }
        Ok(())
    }

    fn take_table(&mut self, sheet_id: SheetId, table_id: u32) -> OmResult<Table> {
        let position = self.table_position(sheet_id, table_id)?;
        if self.table(sheet_id, table_id)?.kind == TableKind::Query {
            return Err(OmError::unsupported(
                "removing a table that a query fills is not supported",
            ));
        }
        let data = self.worksheet_data_for_sheet_mut(sheet_id)?;
        let table = data.remove_table(position);
        data.show_unfiltered_rows(&table, None)?;
        Ok(table)
    }

    /// Brings tables in step with cells that got other content: the text of a header cell is the
    /// name of its column, and a totals cell says what its column shows.
    pub(crate) fn follow_table_cells(
        &mut self,
        sheet_id: SheetId,
        replaced: ReplacedCells<'_>,
    ) -> OmResult<()> {
        let data = self.worksheet_data_for_sheet(sheet_id)?;
        let tables = data
            .structural_owners
            .tables
            .iter()
            .enumerate()
            .filter(|(_, table)| table.is_sound() && replaced.overlap(table.range))
            .map(|(position, table)| (position, table.clone()))
            .collect::<Vec<_>>();
        for (position, table) in tables {
            let mut names = BTreeMap::new();
            let mut changed = table.clone();
            let data = self.worksheet_data_for_sheet(sheet_id)?;
            let touched = |rect: Option<Rect>, index: usize| {
                rect.is_some_and(|rect| {
                    let col = table.sheet_column(index);
                    replaced.overlap(Rect {
                        col_first: col,
                        col_last: col,
                        ..rect
                    })
                })
            };
            let mut wanted = table.column_names();
            for (index, wanted) in wanted.iter_mut().enumerate() {
                let col = table.sheet_column(index);
                if touched(table.header_range(), index) {
                    let text = data
                        .cells
                        .get(&(table.range.row_first, col))
                        .map(|cell| header_text(&cell.value))
                        .unwrap_or_default();
                    let text = text
                        .chars()
                        .take(MAX_COLUMN_NAME_LENGTH)
                        .collect::<String>();
                    names.insert(index, String::new());
                    *wanted = text;
                }
                if touched(table.totals_range(), index) {
                    changed.columns[index].totals = data.totals_of_cell(&table, index);
                }
                if let Some(rows) = table.data_range()
                    && touched(Some(rows), index)
                {
                    let column = Rect {
                        col_first: col,
                        col_last: col,
                        ..rows
                    };
                    if replaced.cover(column)
                        && let Some(formula) = data.common_formula(&table, index)
                    {
                        changed.columns[index].formula = formula;
                    }
                    changed.insert_row &= data.is_free_of_content(rows);
                }
            }
            if changed != table {
                changed.changed = true;
                let data = self.worksheet_data_for_sheet_mut(sheet_id)?;
                data.structural_owners.tables[position] = changed;
                data.dirty = true;
            }
            if names.is_empty() {
                continue;
            }
            // Columns whose header stays keep their name, whatever the others want.
            let mut order = (0..wanted.len()).collect::<Vec<_>>();
            order.sort_by_key(|index| names.contains_key(index));
            let ordered = order
                .iter()
                .map(|&index| wanted[index].clone())
                .collect::<Vec<_>>();
            for (index, name) in order.into_iter().zip(unique_names(&ordered)) {
                if let Some(new_name) = names.get_mut(&index) {
                    *new_name = name;
                }
            }
            self.set_column_names(sheet_id, table.id, names)?;
        }
        Ok(())
    }

    /// Prepares what a shift of cells does to tables, or refuses it.
    pub(crate) fn prepare_table_shift(
        &self,
        sheet_id: SheetId,
        cells: CellShift,
        member: &str,
        classify: impl Fn(SheetId, Option<&str>) -> SheetMatch,
    ) -> OmResult<TableShift> {
        let shift = cells.structural();
        let mut prepared = TableShift {
            moves_columns: shift.axis == StructuralAxis::Columns,
            ..TableShift::default()
        };
        for (&owner_id, data) in &self.worksheet_data {
            for (position, old) in data.structural_owners.tables.iter().enumerate() {
                let refused = |what: &str| {
                    OmError::unsupported(format!(
                        "Range.{member} structural table {what} retarget is not implemented for worksheet {} table '{}' range R{}C{}:R{}C{}",
                        owner_id.0,
                        old.name,
                        old.range.row_first,
                        old.range.col_first,
                        old.range.row_last,
                        old.range.col_last,
                    ))
                };
                let is_own_sheet = owner_id == sheet_id;
                let mut table = old.clone();
                if is_own_sheet {
                    let grows = cells.grown_table == Some(old.id);
                    if !old.follows(shift, grows) {
                        return Err(refused("range"));
                    }
                    if shift.shift_rect(old.range).is_none() {
                        prepared.tables.push((owner_id, position, None));
                        // No cell that is left is in the table.
                        let gone = Table {
                            range: Rect {
                                row_first: 1,
                                row_last: 0,
                                col_first: 1,
                                col_last: 0,
                            },
                            ..old.clone()
                        };
                        prepared.references.push((gone, None));
                        continue;
                    }
                    prepared.move_table(&mut table, shift, grows);
                }
                let moved = |key: CellKey| {
                    if is_own_sheet {
                        shift.shift_cell(key)
                    } else {
                        Some(key)
                    }
                };
                let old_columns = old
                    .columns
                    .iter()
                    .zip(old.range.col_first..)
                    .map(|(column, col)| (column.id, col))
                    .collect::<BTreeMap<_, _>>();
                let ids = table
                    .columns
                    .iter()
                    .map(|column| column.id)
                    .collect::<Vec<_>>();
                let (new_first, new_last) = (table.first_data_row(), table.range.row_last);
                let new_col = table.range.col_first;
                for (index, is_total, formula) in table.formulas_mut() {
                    let Some(&col) = old_columns.get(&ids[index]) else {
                        continue;
                    };
                    // The formula of a calculated column is the one of the first data row. When
                    // that row goes, the next one that stays takes its place.
                    let (written, place) = if is_total {
                        ((old.range.row_last, col), new_last)
                    } else {
                        ((old.first_data_row(), col), new_first)
                    };
                    let kept = (written.0..=old.range.row_last)
                        .map(|row| (row, col))
                        .find(|&key| moved(key).is_some())
                        .unwrap_or(written);
                    let text = formula_at(&formula.text, written, kept);
                    let text = retarget_formula_references(&text, shift, false, |qualifier| {
                        classify(owner_id, qualifier)
                    })
                    .map_err(|_| refused("formula"))?;
                    formula.text = formula_at(
                        &text,
                        moved(kept).unwrap_or(kept),
                        (place, new_col + index as u32),
                    );
                }
                if table != *old {
                    table.changed = true;
                    prepared.tables.push((owner_id, position, Some(table)));
                }
            }
        }
        Ok(prepared)
    }

    /// Applies a prepared change of tables after the cells moved.
    pub(crate) fn finish_table_shift(
        &mut self,
        sheet_id: SheetId,
        prepared: TableShift,
    ) -> OmResult<()> {
        // From the last to the first, so that the places of the others stay right.
        for (owner_id, position, table) in prepared.tables.into_iter().rev() {
            let data = self.worksheet_data_for_sheet_mut(owner_id)?;
            data.dirty = true;
            match table {
                Some(table) => {
                    let old = std::mem::replace(
                        &mut data.structural_owners.tables[position],
                        table.clone(),
                    );
                    data.show_unfiltered_rows(&old, Some(&table))?;
                }
                None => {
                    let old = data.remove_table(position);
                    if prepared.moves_columns {
                        data.show_unfiltered_rows(&old, None)?;
                    }
                }
            }
        }
        let data = self.worksheet_data_for_sheet_mut(sheet_id)?;
        for (key, name) in prepared.header_cells {
            data.put_table_cell(key, CellValue::Text(name), None);
        }
        for (table_id, first, last) in prepared.new_rows {
            if let Some(position) = data.table_position(table_id) {
                data.fill_calculated_columns(position, first, last, false);
                data.structural_owners.tables[position].insert_row = false;
            }
        }
        for (old, removed) in prepared.references {
            match removed {
                None => self.change_table_references(sheet_id, &old, &TableChange::Deleted)?,
                Some(keys) => {
                    let changes = keys.into_iter().map(|key| (key, None)).collect();
                    self.change_table_references(sheet_id, &old, &TableChange::Columns(changes))?;
                }
            }
        }
        Ok(())
    }
}

impl TableShift {
    /// Moves the record of a table that follows a shift of its worksheet's cells.
    fn move_table(&mut self, table: &mut Table, shift: StructuralShift, grows: bool) {
        let old = table.clone();
        let mut range = shift.shift_rect(old.range).unwrap_or(old.range);
        match table.column_edit(shift, grows) {
            Some(ColumnEdit::Insert(index, count)) => {
                if grows && shift.first > old.range.col_last {
                    range.col_last += count;
                } else if grows && shift.first == old.range.col_first {
                    range.col_first -= count;
                }
                let names = new_table_column_names(&table.column_names(), count);
                if table.header_row {
                    self.header_cells.extend(
                        names
                            .iter()
                            .zip(shift.first..)
                            .map(|(name, col)| ((range.row_first, col), name.clone())),
                    );
                }
                table.insert_columns(index as usize, names);
            }
            Some(ColumnEdit::Delete(first, last)) => {
                let (first, last) = (first as usize, last as usize);
                let removed = table.columns[first..=last]
                    .iter()
                    .map(|column| table_text_key(&column.name))
                    .collect();
                table.remove_columns(first, last);
                let before = Table {
                    range,
                    ..old.clone()
                };
                self.references.push((before, Some(removed)));
            }
            None => {}
        }
        if shift.axis == StructuralAxis::Rows && shift.insert {
            let first_row = old.range.row_first + u32::from(old.header_row);
            if grows && shift.first == old.range.row_last + 1 {
                range.row_last += shift.count;
            } else if grows && shift.first == old.range.row_first {
                // Rows above the first one of a table without a header row.
                range.row_first -= shift.count;
            }
            let is_inside = shift.first >= first_row
                && shift.first <= old.range.row_last + u32::from(grows)
                && shift.band_contains(old.range.col_first, old.range.col_last)
                && range.height() > old.range.height();
            if is_inside {
                self.new_rows
                    .push((old.id, shift.first, shift.first + shift.count - 1));
            }
        }
        if !shift.insert && old.totals_row {
            table.totals_row = shift
                .shift_cell((old.range.row_last, old.range.col_first))
                .is_some()
                || shift.axis == StructuralAxis::Columns;
        }
        table.range = range;
        let filter_range = table.filter_range();
        if let Some(filter) = &mut table.auto_filter {
            // A filter that is not for all of the table keeps its own place.
            filter.range = if filter.range == old.filter_range() {
                filter_range
            } else {
                shift.shift_rect(filter.range).unwrap_or(filter_range)
            };
        }
        table.sort_state = table.sort_state.take().and_then(|sort| sort.shifted(shift));
    }
}

impl WorksheetData {
    fn remove_table(&mut self, position: usize) -> Table {
        let table = self.structural_owners.tables.remove(position);
        self.structural_owners
            .table_relationship_ids
            .retain(|id| *id != table.relationship_id);
        self.structural_owners
            .sort_drafts
            .remove(&SortPlace::Table(table.id));
        self.layout_changes.tables = true;
        self.dirty = true;
        table
    }

    /// Brings back the rows that a table's filter hid when the table, or the columns that it was
    /// filtered by, went.
    pub(super) fn show_unfiltered_rows(
        &mut self,
        old: &Table,
        new: Option<&Table>,
    ) -> OmResult<()> {
        if old.is_filtered() && !new.is_some_and(Table::is_filtered) {
            let range = new.unwrap_or(old).filter_range();
            self.show_filtered_rows(range)?;
        }
        Ok(())
    }

    fn is_free_of_content(&self, rect: Rect) -> bool {
        self.cells
            .range((rect.row_first, 0)..=(rect.row_last, u32::MAX))
            .all(|(&(row, col), cell)| !rect.contains(row, col) || is_empty_cell(cell))
    }
}

impl ReplacedCells<'_> {
    fn overlap(self, rect: Rect) -> bool {
        match self {
            Self::Areas(areas) => areas.iter().any(|area| area.overlaps(&rect)),
            Self::Keys(keys) => keys
                .range((rect.row_first, 0)..=(rect.row_last, u32::MAX))
                .any(|&(row, col)| rect.contains(row, col)),
        }
    }

    /// Whether every cell of the rectangle is among them.
    fn cover(self, rect: Rect) -> bool {
        match self {
            Self::Areas(areas) => areas.iter().any(|area| {
                area.row_first <= rect.row_first
                    && rect.row_last <= area.row_last
                    && area.col_first <= rect.col_first
                    && rect.col_last <= area.col_last
            }),
            Self::Keys(keys) => (rect.row_first..=rect.row_last)
                .all(|row| (rect.col_first..=rect.col_last).all(|col| keys.contains(&(row, col)))),
        }
    }
}
