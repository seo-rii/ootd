//! Worksheets that are copied: what the copies are called, and what refers to them.
//!
//! A copy starts as a workbook in which the worksheets have already become their copies. What
//! that workbook says about them, in the model as well as in its parts, holds for the copies.

use super::names::validate_defined_name;
use super::reference_changes::{ReferenceChange, owned, rewritten_source};
use super::structured_references::TableChange;
use super::tables::Table;
use super::{WorkbookState, WorksheetModel};
use office_common::{
    DefinedName, DefinedNameId, NameScope, NameValidationMode, OmError, OmErrorCode, OmResult,
    SheetId, copy_sheets_in_formula,
};
use std::collections::BTreeSet;

/// The longest name that a worksheet can have.
const MAX_SHEET_NAME_LENGTH: usize = 31;

/// Copies of worksheets that go into a workbook together.
#[derive(Debug, Clone, PartialEq)]
pub struct SheetCopies {
    pub sheets: Vec<SheetCopy>,
    /// Whether the copies are for the workbook that the worksheets come from.
    pub within_workbook: bool,
}

/// The copy of one worksheet.
#[derive(Debug, Clone, PartialEq)]
pub struct SheetCopy {
    pub source: SheetId,
    pub name: String,
    /// The defined names that the copy gets for itself.
    pub names: Vec<DefinedName>,
}

fn name_key(name: &str) -> String {
    name.to_lowercase()
}

/// The name without the number that an earlier copy got.
fn base_name(name: &str) -> &str {
    let base = name.strip_suffix(')').and_then(|rest| {
        let (base, number) = rest.rsplit_once(" (")?;
        let is_number = !number.is_empty() && number.bytes().all(|byte| byte.is_ascii_digit());
        (is_number && !base.is_empty()).then_some(base)
    });
    base.unwrap_or(name)
}

/// The name itself, or the first one with a number that is free.
fn free_sheet_name(name: &str, taken: &BTreeSet<String>) -> String {
    if !taken.contains(&name_key(name)) {
        return name.to_string();
    }
    let base = base_name(name);
    let numbered = |number: u32| {
        let suffix = format!(" ({number})");
        let length = MAX_SHEET_NAME_LENGTH - suffix.len();
        base.chars().take(length).collect::<String>() + &suffix
    };
    (2..)
        .map(numbered)
        .find(|candidate| !taken.contains(&name_key(candidate)))
        .expect("the search for a sheet name is unbounded")
}

fn sheet_names(state: &WorkbookState) -> BTreeSet<String> {
    let names = state.worksheets.iter();
    names.map(|worksheet| name_key(&worksheet.name)).collect()
}

/// Whether a name of the workbook means something on one of its worksheets.
fn refers_to(name: &DefinedName, sheet: &str, tables: &[Table]) -> bool {
    let elsewhere = [(sheet.to_string(), "*".to_string())];
    let changed = |text: &str| {
        let renamed = TableChange::Renamed("*");
        owned(copy_sheets_in_formula(text, &elsewhere)).or_else(|| {
            tables
                .iter()
                .find_map(|table| owned(renamed.rewrite(text, table, None)))
        })
    };
    rewritten_source(&name.refers_to, (1, 1), (1, 1), changed).is_some()
}

impl WorkbookState {
    /// Turns worksheets into the copies of themselves that go into `target`. Everything on them
    /// that refers to one of them refers to its copy then, and their tables have the names and
    /// numbers that are free in `target`. The other worksheets are of no use any more.
    pub fn turn_into_copies(
        &mut self,
        sheets: &[SheetId],
        target: &Self,
        within_workbook: bool,
    ) -> OmResult<SheetCopies> {
        let mut taken = sheet_names(target);
        let mut copies = Vec::<(String, String)>::new();
        for &sheet in sheets {
            let source = self.worksheets[self.worksheet_index(sheet)?].name.clone();
            let name = free_sheet_name(&source, &taken);
            taken.insert(name_key(&name));
            copies.push((source, name));
        }
        let mut names = Vec::<Vec<DefinedNameId>>::new();
        for (&sheet, (source, _)) in sheets.iter().zip(&copies) {
            names.push(self.names_for_copy(sheet, source)?);
        }
        self.give_tables_to_copies(sheets, target)?;
        self.follow_copied_worksheets(sheets, &copies)?;
        self.name_copies(sheets, &copies)?;
        let sheets = sheets.iter().zip(copies).zip(names);
        let sheets = sheets
            .map(|((&source, (_, name)), names)| SheetCopy {
                source,
                name,
                names: names
                    .into_iter()
                    .filter_map(|id| self.defined_names.get(id).cloned())
                    .collect(),
            })
            .collect();
        Ok(SheetCopies {
            sheets,
            within_workbook,
        })
    }

    /// The names of a worksheet, and those of the workbook that refer to it. A copy has them all
    /// for itself.
    fn names_for_copy(&self, sheet: SheetId, source: &str) -> OmResult<Vec<DefinedNameId>> {
        let tables = match self.worksheet_data.get(&sheet) {
            Some(data) => data.structural_owners.tables.as_slice(),
            None => &[],
        };
        let own = self
            .defined_names
            .iter()
            .filter(|name| name.scope == NameScope::Worksheet(sheet));
        let shared = self.defined_names.iter().filter(|name| {
            let metadata = &name.metadata;
            name.scope == NameScope::Workbook
                && !(metadata.function || metadata.vb_procedure || metadata.xlm)
                && refers_to(name, source, tables)
                && self
                    .defined_names
                    .lookup_in_scope(NameScope::Worksheet(sheet), &name.display_name)
                    .is_none()
        });
        Ok(own.chain(shared).map(|name| name.id).collect())
    }

    /// Gives the tables of copied worksheets the numbers and names of new ones.
    fn give_tables_to_copies(&mut self, sheets: &[SheetId], target: &Self) -> OmResult<()> {
        let last = self.tables().chain(target.tables());
        let mut next_id = last.map(|(_, table)| table.id).max().unwrap_or(0);
        for &sheet in sheets {
            let Some(data) = self.worksheet_data.get(&sheet) else {
                continue;
            };
            let tables = data.structural_owners.tables.iter();
            let tables = tables
                .map(|table| (table.id, table.name.clone()))
                .collect::<Vec<_>>();
            for (id, name) in tables {
                next_id = next_id
                    .checked_add(1)
                    .ok_or_else(|| OmError::unsupported("there is no number for a new table"))?;
                if target.ensure_table_name_is_free(&name, None).is_err() {
                    let new_name = self.free_table_name(&name, next_id, target)?;
                    self.rename_table(sheet, id, &new_name)?;
                }
                self.table_mut(sheet, id)?.id = next_id;
            }
        }
        Ok(())
    }

    /// The name of a table's copy: that of the table and the number of the copy.
    fn free_table_name(&self, name: &str, number: u32, target: &Self) -> OmResult<String> {
        // Something like `TAB12` is a cell.
        let mode = NameValidationMode::StrictExcel;
        let is_name = validate_defined_name(&format!("{name}{number}"), mode).is_ok();
        let separator = if is_name { "" } else { "_" };
        (number..number.saturating_add(10_000))
            .map(|number| format!("{name}{separator}{number}"))
            .find(|name| {
                self.ensure_table_name_is_free(name, None).is_ok()
                    && target.ensure_table_name_is_free(name, None).is_ok()
            })
            .ok_or_else(|| {
                OmError::unsupported(format!("there is no free name for a copy of table {name}"))
            })
    }

    /// Makes what is on copied worksheets, and what names and charts say, refer to the copies.
    fn follow_copied_worksheets(
        &mut self,
        sheets: &[SheetId],
        copies: &[(String, String)],
    ) -> OmResult<()> {
        let own = |formula: &str| owned(copy_sheets_in_formula(formula, copies));
        for sheet in sheets {
            let Some(data) = self.worksheet_data.get_mut(sheet) else {
                continue;
            };
            data.rewrite_formulas(true, |key, formula| {
                rewritten_source(formula, key, key, own)
            });
            data.rewrite_rule_formulas(|_, formula| own(formula));
            data.rewrite_table_formulas(|_, _, formula| own(formula));
        }
        self.rewrite_names(|_, _, formula| own(formula))?;
        self.rewrite_chart_sources(own, |_| Ok(false))?;
        self.reference_changes.push(ReferenceChange::Copied {
            copies: copies.to_vec(),
        });
        Ok(())
    }

    /// Gives worksheets the names of their copies. Another one with such a name makes way.
    fn name_copies(&mut self, sheets: &[SheetId], copies: &[(String, String)]) -> OmResult<()> {
        let mut taken = sheet_names(self);
        taken.extend(copies.iter().map(|(_, name)| name_key(name)));
        let new_names = copies
            .iter()
            .map(|(_, name)| name_key(name))
            .collect::<BTreeSet<_>>();
        let is_in_the_way = |worksheet: &WorksheetModel| {
            !sheets.contains(&worksheet.id) && new_names.contains(&name_key(&worksheet.name))
        };
        for worksheet in &mut self.worksheets {
            if is_in_the_way(worksheet) {
                worksheet.name = free_sheet_name(&worksheet.name, &taken);
                taken.insert(name_key(&worksheet.name));
            }
        }
        for (&sheet, (_, name)) in sheets.iter().zip(copies) {
            let index = self.worksheet_index(sheet)?;
            let mut renamed = self.worksheets[index].clone();
            renamed.name.clone_from(name);
            self.validate_worksheet_metadata(&renamed)?;
            self.worksheets[index] = renamed;
        }
        if sheet_names(self).len() != self.worksheets.len() {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "the copies of worksheets have no names of their own",
            ));
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn copies_count_on_from_the_name_without_a_number() {
        let taken = |names: &[&str]| names.iter().map(|name| name_key(name)).collect();
        for (name, others, expected) in [
            ("Data", &["Other"][..], "Data"),
            ("Data", &["data"], "Data (2)"),
            ("Data", &["Data", "Data (2)"], "Data (3)"),
            ("Data (2)", &["Data", "Data (2)"], "Data (3)"),
            ("Data (2)", &["Data (2)"], "Data (3)"),
            ("Data (x)", &["Data (x)"], "Data (x) (2)"),
            ("(2)", &["(2)"], "(2) (2)"),
            (
                "An annual report for everybody!",
                &["An annual report for everybody!"],
                "An annual report for everyb (2)",
            ),
        ] {
            assert_eq!(free_sheet_name(name, &taken(others)), expected, "{name}");
        }
    }
}
