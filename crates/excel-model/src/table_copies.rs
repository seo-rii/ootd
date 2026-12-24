//! Tables that go along with their cells: to other cells of the workbook as a copy, or to another
//! workbook.

use super::structured_references::TableChange;
use super::tables::{Table, TableKind};
use super::{CopyPath, WorkbookState, WorksheetData};
use office_common::{FormulaSource, OmError, OmResult, Rect, SheetId, shift_formula_a1_references};
use std::borrow::Cow;

/// A table on its way with all its cells.
#[derive(Debug, Clone)]
pub struct TravellingTable {
    /// As it is going to be. Until it arrives, it has a name that no other one has, and so have
    /// the references to it: what it is going to be called can be the name of another table where
    /// it comes from.
    table: Table,
    old_name: String,
    new_name: String,
}

fn rename_table(text: &mut String, name: &str, new_name: &str) {
    if let Cow::Owned(new) = TableChange::renamed(text, name, new_name) {
        *text = new;
    }
}

impl TravellingTable {
    /// Makes formulas of cells that go along refer to this table. Those of a copy do so only in
    /// the table itself.
    pub fn take_along<'a>(
        &self,
        formulas: impl IntoIterator<Item = (&'a (u32, u32), &'a mut FormulaSource)>,
        is_copy: bool,
    ) {
        for ((row, col), formula) in formulas {
            if !is_copy || self.table.range.contains(*row, *col) {
                rename_table(&mut formula.text, &self.old_name, &self.table.name);
            }
        }
    }

    /// The formulas that the table states for its columns.
    pub(super) fn formulas_mut(&mut self) -> impl Iterator<Item = &mut String> {
        let formulas = self.table.formulas_mut();
        formulas.map(|(_, _, formula)| &mut formula.text)
    }

    /// Gives tables their names, and the formulas that went along with them.
    pub fn arrive<'a>(
        tables: &mut [Self],
        formulas: impl IntoIterator<Item = &'a mut FormulaSource>,
    ) {
        let names = tables
            .iter()
            .map(|table| (table.table.name.clone(), table.new_name.clone()))
            .collect::<Vec<_>>();
        let own = tables.iter_mut().flat_map(Self::formulas_mut);
        let formulas = formulas.into_iter().map(|formula| &mut formula.text);
        for text in own.chain(formulas) {
            for (name, new_name) in &names {
                rename_table(text, name, new_name);
            }
        }
        for table in tables {
            table.table.name.clone_from(&table.new_name);
        }
    }

    /// The names that the table had where it comes from and has where it is now.
    pub(super) fn names(&self) -> (&str, &str) {
        (&self.old_name, &self.new_name)
    }
}

impl WorksheetData {
    fn has_room_for_table(&self, range: Rect) -> bool {
        let owners = &self.structural_owners;
        let is_over = |taken: &Rect| taken.overlaps(&range);
        !owners.tables.iter().any(|table| is_over(&table.range))
            && !owners.pivot_table_ranges.iter().any(is_over)
    }
}

impl WorkbookState {
    /// The tables of the worksheet `from` that a copy takes along to the worksheet `to` of
    /// `target`, because all their cells are copied once and in their order. One that is filled
    /// from outside, or that would be over another table, comes as plain cells.
    pub fn copied_tables(
        &self,
        from: SheetId,
        path: &CopyPath,
        target: &Self,
        to: SheetId,
    ) -> OmResult<Vec<TravellingTable>> {
        let there = target.worksheet_data_for_sheet(to)?;
        let mut copied = Vec::new();
        for table in self.tables_on(from) {
            let copies = path.target_copies(table.range);
            let [range] = copies[..] else { continue };
            let is_copied = table.kind == TableKind::Range
                && table.is_sound()
                && !path.is_transposed()
                && (range.height(), range.width()) == (table.range.height(), table.range.width());
            let is_over = |other: &TravellingTable| other.table.range.overlaps(&range);
            if !is_copied || !there.has_room_for_table(range) || copied.iter().any(is_over) {
                continue;
            }
            let mut travelling = target.new_place_of_table(table, range, &copied)?;
            let (rows, columns) = table.way_to(range);
            for text in travelling.formulas_mut() {
                *text = shift_formula_a1_references(text, rows, columns);
            }
            copied.push(travelling);
        }
        Ok(copied)
    }

    /// Takes the tables that are wholly in `source` off a worksheet, to go to the cells `range` of
    /// the worksheet `to` of `target`. What names them here stays as it is.
    pub fn send_off_tables(
        &mut self,
        (from, source): (SheetId, Rect),
        target: &Self,
        (to, range): (SheetId, Rect),
    ) -> OmResult<Vec<TravellingTable>> {
        let mut sent = Vec::new();
        for table in self.lift_tables(from, source)? {
            if table.kind != TableKind::Range {
                return Err(OmError::unsupported(
                    "moving a table that is filled from outside to another workbook is not supported",
                ));
            }
            let moved = table.moved_range((
                i64::from(range.row_first) - i64::from(source.row_first),
                i64::from(range.col_first) - i64::from(source.col_first),
            ))?;
            let there = target.worksheet_data_for_sheet(to)?;
            if !there.has_room_for_table(moved) {
                return Err(OmError::invalid_argument(
                    "a table cannot overlap another table or a pivot table",
                ));
            }
            let data = self.worksheet_data_for_sheet_mut(from)?;
            let (first, last) = (table.range.row_first, table.range.row_last);
            let shown = data.rows_that_filters_show(first, last);
            let mut travelling = target.new_place_of_table(&table, moved, &sent)?;
            if shown != [(first, last)] {
                // The rows that the filter hides are not hidden there.
                data.show_unfiltered_rows(&table, None)?;
                if let Some(filter) = &mut travelling.table.auto_filter {
                    filter.columns.clear();
                }
            }
            let owners = &mut data.structural_owners;
            owners
                .table_relationship_ids
                .retain(|id| *id != table.relationship_id);
            data.layout_changes.tables = true;
            data.dirty = true;
            sent.push(travelling);
        }
        Ok(sent)
    }

    /// Puts tables that arrived on a worksheet.
    pub fn put_tables(&mut self, sheet: SheetId, tables: Vec<TravellingTable>) -> OmResult<()> {
        if tables.is_empty() {
            return Ok(());
        }
        let data = self.worksheet_data_for_sheet_mut(sheet)?;
        let tables = tables.into_iter().map(|table| table.table);
        data.structural_owners.tables.extend(tables);
        data.layout_changes.tables = true;
        data.dirty = true;
        Ok(())
    }

    /// The table on the cells `range` of this workbook, beside `others` that go there too.
    fn new_place_of_table(
        &self,
        table: &Table,
        range: Rect,
        others: &[TravellingTable],
    ) -> OmResult<TravellingTable> {
        let tables = self.tables().map(|(_, table)| table.id);
        let ids = tables.chain(others.iter().map(|other| other.table.id));
        let id = ids
            .max()
            .unwrap_or(0)
            .checked_add(1)
            .ok_or_else(|| OmError::unsupported("there is no number for a new table"))?;
        let is_free = |name: &str| {
            let mut others = others.iter();
            self.ensure_table_name_is_free(name, None).is_ok()
                && !others.any(|other| other.new_name.eq_ignore_ascii_case(name))
        };
        let new_name = if is_free(&table.name) {
            table.name.clone()
        } else {
            Table::free_name_like(&table.name, id, is_free)?
        };
        let mut new = table.clone();
        new.id = id;
        new.name = format!("_table_on_its_way_{id}");
        new.part_uri = String::new();
        new.relationship_id = String::new();
        new.move_by(table.way_to(range))?;
        let mut travelling = TravellingTable {
            table: new,
            old_name: table.name.clone(),
            new_name,
        };
        let name = travelling.table.name.clone();
        for text in travelling.formulas_mut() {
            rename_table(text, &table.name, &name);
        }
        Ok(travelling)
    }
}
