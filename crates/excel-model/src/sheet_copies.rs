//! Worksheets that are copied: what the copies are called, and what refers to them.
//!
//! A copy starts as a workbook in which the worksheets have already become their copies. What
//! that workbook says about them, in the model as well as in its parts, holds for the copies.

use super::linked_books::{BookLink, Reads};
use super::names::validate_defined_name;
use super::reference_changes::{ReferenceChange, owned, rewritten_source};
use super::structured_references::{TableChange, table_text_key};
use super::tables::{Table, TableSource, TableSourceChange};
use super::{ExternalBookCache, WorkbookState, WorksheetModel};
use office_common::{
    DefinedName, DefinedNameId, Departure, NameScope, NameValidationMode, OmError, OmErrorCode,
    OmResult, ReferenceTarget, SheetId, SheetPlace, SheetScope, copy_sheets_in_formula,
    renumber_books,
};
use std::collections::BTreeSet;

/// The longest name that a worksheet can have.
const MAX_SHEET_NAME_LENGTH: usize = 31;

/// Copies of worksheets that go into a workbook together.
#[derive(Debug, Clone, PartialEq)]
pub struct SheetCopies {
    pub sheets: Vec<SheetCopy>,
    /// The names of their workbook that the copies need in another one.
    pub names: Vec<DefinedName>,
    /// The workbook that the worksheets come from, as formulas of another one see it. There is
    /// none when the copies stay in it.
    pub link: Option<ExternalBookCache>,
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

/// Whether a name is one of the workbook, and not that of a macro.
pub(super) fn is_plain_workbook_name(name: &DefinedName) -> bool {
    let metadata = &name.metadata;
    name.scope == NameScope::Workbook
        && !(metadata.function || metadata.vb_procedure || metadata.xlm)
}

/// Whether a formula refers to another workbook.
pub(super) fn names_other_book(formula: &str) -> bool {
    let mut is_found = false;
    renumber_books(formula, |_| {
        is_found = true;
        None
    });
    is_found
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
    ///
    /// When `target` is another workbook, `link` is how it refers to this one. What the copies
    /// say about other worksheets has the number after those of `external_books` then, and the
    /// link that is returned is the one that they mean.
    pub fn turn_into_copies(
        &mut self,
        sheets: &[SheetId],
        target: &Self,
        link: Option<BookLink<'_>>,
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
            names.push(self.names_for_copy(sheet, source, link.is_none()));
        }
        let mut shared_names = Vec::new();
        let link = match link {
            None => {
                self.follow_copied_worksheets(sheets, &copies)?;
                None
            }
            Some(link) => {
                let is_copied = |sheet| sheets.contains(&sheet);
                let mut reads = Reads::of(self, is_copied, link.other_formulas);
                shared_names = self.names_for_other_workbook(&copies, sheets, &mut reads);
                let departure = self.departure(&copies)?;
                let book = self.linked_book(link.target, &departure, &reads);
                self.leave_worksheets(sheets, &reads, departure, link.target)?;
                self.note_sources_left(sheets, &shared_names, link.target);
                Some(book)
            }
        };
        self.give_tables_to_copies(sheets, target)?;
        self.name_copies(sheets, &copies)?;
        let names_of = |ids: Vec<DefinedNameId>| {
            let names = ids.into_iter();
            let names = names.filter_map(|id| self.defined_names.get(id).cloned());
            names.collect::<Vec<_>>()
        };
        let sheets = sheets.iter().zip(copies).zip(names);
        let sheets = sheets
            .map(|((&source, (_, name)), names)| SheetCopy {
                source,
                name,
                names: names_of(names),
            })
            .collect();
        Ok(SheetCopies {
            sheets,
            names: names_of(shared_names),
            link,
        })
    }

    pub(super) fn tables_on(&self, sheet: SheetId) -> &[Table] {
        match self.worksheet_data.get(&sheet) {
            Some(data) => &data.structural_owners.tables,
            None => &[],
        }
    }

    /// The names of a worksheet, and those of the workbook that refer to it. A copy in the same
    /// workbook has them all for itself.
    fn names_for_copy(
        &self,
        sheet: SheetId,
        source: &str,
        within_workbook: bool,
    ) -> Vec<DefinedNameId> {
        let tables = self.tables_on(sheet);
        let own = self
            .defined_names
            .iter()
            .filter(|name| name.scope == NameScope::Worksheet(sheet));
        let shared = self.defined_names.iter().filter(|name| {
            within_workbook
                && is_plain_workbook_name(name)
                && refers_to(name, source, tables)
                && self
                    .defined_names
                    .lookup_in_scope(NameScope::Worksheet(sheet), &name.display_name)
                    .is_none()
        });
        own.chain(shared).map(|name| name.id).collect()
    }

    /// The names of the workbook that refer to copied worksheets or their tables, or that
    /// something on them or another one of these names uses. What they and the names of the
    /// worksheets read is in `reads` afterwards.
    fn names_for_other_workbook(
        &self,
        copies: &[(String, String)],
        sheets: &[SheetId],
        reads: &mut Reads,
    ) -> Vec<DefinedNameId> {
        let is_own = |name: &&DefinedName| match name.scope {
            NameScope::Worksheet(sheet) => sheets.contains(&sheet),
            NameScope::Workbook => false,
        };
        for name in self.defined_names.iter().filter(is_own) {
            reads.add_name(name);
        }
        let refers_to_copy = |name: &DefinedName| {
            let mut copies = copies.iter().zip(sheets);
            copies.any(|((source, _), &sheet)| refers_to(name, source, self.tables_on(sheet)))
        };
        let names = self.defined_names.iter();
        let names = names.filter(|name| is_plain_workbook_name(name));
        let mut rest = names
            .map(|name| (name, refers_to_copy(name)))
            .collect::<Vec<_>>();
        let mut found = Vec::new();
        loop {
            let (needed, others) = rest.into_iter().partition::<Vec<_>, _>(|(name, refers)| {
                *refers || reads.words.contains(&table_text_key(&name.display_name))
            });
            if needed.is_empty() {
                return found;
            }
            for (name, _) in needed {
                reads.add_name(name);
                found.push(name.id);
            }
            rest = others;
        }
    }

    /// Where the worksheets are when some of them go into another workbook and the other ones
    /// stay in this one.
    fn departure(&self, copies: &[(String, String)]) -> OmResult<Departure> {
        let sheets = self.worksheets.iter().map(|worksheet| {
            let copy = copies.iter().find(|(source, _)| *source == worksheet.name);
            SheetPlace {
                name: worksheet.name.clone(),
                new_name: copy.map_or(&worksheet.name, |(_, name)| name).clone(),
                is_elsewhere: copy.is_none(),
            }
        });
        let book = u32::try_from(self.external_books.len() + 1)
            .map_err(|_| OmError::unsupported("there is no number for another workbook"))?;
        Ok(Departure {
            sheets: sheets.collect(),
            book,
            other_has_all: true,
        })
    }

    /// Makes worksheets refer to the others as to those of another workbook.
    fn leave_worksheets(
        &mut self,
        sheets: &[SheetId],
        reads: &Reads,
        departure: Departure,
        target: &str,
    ) -> OmResult<()> {
        let used_tables = self
            .tables()
            .filter(|(sheet, table)| {
                !sheets.contains(sheet) && reads.words.contains(&table_text_key(&table.name))
            })
            .map(|(sheet, table)| (sheet, table.clone()))
            .collect::<Vec<_>>();
        for (sheet, table) in used_tables {
            let name = format!("[{}]!{}", departure.book, table.name);
            self.change_table_references(sheet, &table, &TableChange::Renamed(&name))?;
        }
        self.follow_departure(Some(sheets), departure, target)
    }

    /// Tells what has a table or a name for its source, but is no formula, that the source is in
    /// another workbook.
    pub(super) fn note_source_elsewhere(&mut self, name: &str, new_name: &str, target: &str) {
        self.table_source_changes.push(TableSourceChange {
            table: name.to_string(),
            source: TableSource::Elsewhere {
                name: new_name.to_string(),
                target: target.to_string(),
            },
            changes_before: self.reference_changes.len(),
        });
    }

    /// Notes the tables and names that copied worksheets do not take along.
    fn note_sources_left(&mut self, sheets: &[SheetId], names: &[DefinedNameId], target: &str) {
        let tables = self.tables();
        let tables = tables.filter(|(sheet, _)| !sheets.contains(sheet));
        let tables = tables.map(|(_, table)| table.name.clone());
        let left = self.defined_names.iter().filter(|name| {
            is_plain_workbook_name(name)
                && (!names.contains(&name.id) || names_other_book(&name.refers_to.text))
        });
        let left = left.map(|name| name.display_name.clone());
        for name in tables.chain(left).collect::<Vec<_>>() {
            self.note_source_elsewhere(&name, &name, target);
        }
    }

    /// Makes worksheets, or all of them, follow those that are in another workbook.
    pub(super) fn follow_departure(
        &mut self,
        sheets: Option<&[SheetId]>,
        departure: Departure,
        target: &str,
    ) -> OmResult<()> {
        let rewrite = |formula: &str| owned(departure.rewrite(formula));
        for (sheet, data) in &mut self.worksheet_data {
            if sheets.is_some_and(|sheets| !sheets.contains(sheet)) {
                continue;
            }
            data.rewrite_formulas(true, |key, formula| {
                rewritten_source(formula, key, key, rewrite)
            });
            data.rewrite_rule_formulas(|_, formula| rewrite(formula));
            data.rewrite_sparklines(|_, formula| rewrite(formula));
            data.rewrite_table_formulas(|_, _, formula| rewrite(formula));
        }
        self.rewrite_names(|_, _, formula| rewrite(formula))?;
        let elsewhere = self.worksheets.iter().zip(&departure.sheets);
        let elsewhere = elsewhere
            .filter(|(_, place)| place.is_elsewhere)
            .map(|(worksheet, _)| SheetScope::Single(worksheet.id))
            .collect::<Vec<_>>();
        self.rewrite_chart_sources(rewrite, |target| {
            // The cells are no longer ones of this workbook.
            let is_gone = matches!(target, Some(ReferenceTarget::Range(range))
                if range.areas().iter().any(|area| elsewhere.contains(&area.scope)));
            if is_gone {
                *target = None;
            }
            Ok(is_gone)
        })?;
        self.reference_changes.push(ReferenceChange::Departed {
            departure,
            target: target.to_string(),
        });
        Ok(())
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
            data.rewrite_sparklines(|_, formula| own(formula));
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
