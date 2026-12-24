//! Cells that go to another workbook without their worksheet: what their formulas say there about
//! the workbook that they come from, and what that one says about cells that are cut.

use super::linked_books::{BookLink, Reads, a1_text, rule_reader};
use super::reference_changes::{CutCells, owned, rewritten_source};
use super::rules::CellRule;
use super::structured_references::{TableChange, table_text_key};
use super::{ExternalBookCache, TravellingTable, WorkbookState};
use office_common::{
    DefinedName, Departure, FormulaReader, FormulaSource, NameScope, OmResult, SheetId, SheetPlace,
    qualify_names_in_formula, rename_sheet_in_formula, renumber_books,
};
use std::collections::BTreeSet;

type Key = (u32, u32);

/// Formulas of cells, rules, and tables on their way to another workbook.
#[derive(Debug, Default)]
pub struct TravellingFormulas<'a> {
    cells: Vec<(Key, &'a mut FormulaSource)>,
    /// Those of rules, and of the columns of tables.
    texts: Vec<(FormulaReader, &'a mut String)>,
}

/// What formulas need of the workbook that they come from.
#[derive(Debug, Clone, PartialEq)]
pub struct LeftBehind {
    /// The names of the workbook that they use.
    pub names: Vec<DefinedName>,
    /// The workbook with all that they read, as another one sees it.
    pub link: ExternalBookCache,
}

impl<'a> TravellingFormulas<'a> {
    /// The formulas of cells, by where the cells are going to be.
    pub fn of_cells(cells: impl IntoIterator<Item = (Key, &'a mut FormulaSource)>) -> Self {
        Self {
            cells: cells.into_iter().collect(),
            texts: Vec::new(),
        }
    }

    pub fn add_rules<R: CellRule + 'a>(&mut self, rules: &'a mut [R]) {
        for rule in rules {
            let reader = rule_reader(rule.ranges());
            let formulas = rule.formulas_mut().into_iter();
            self.texts.extend(formulas.map(|formula| (reader, formula)));
        }
    }

    pub fn add_tables(&mut self, tables: &'a mut [TravellingTable]) {
        let formulas = tables.iter_mut().flat_map(TravellingTable::formulas_mut);
        let formulas = formulas.map(|formula| (FormulaReader::Cell, formula));
        self.texts.extend(formulas);
    }

    fn reads(&self) -> Reads {
        let mut reads = Reads::default();
        for (key, formula) in &self.cells {
            reads.add(&a1_text(formula, *key), FormulaReader::Cell);
        }
        for (reader, formula) in &self.texts {
            reads.add(formula, *reader);
        }
        reads
    }

    pub fn rewrite(&mut self, rewrite: impl Fn(&str) -> Option<String>) {
        for (key, formula) in &mut self.cells {
            if let Some(text) = rewritten_source(formula, *key, *key, &rewrite) {
                formula.text = text;
            }
        }
        for (_, formula) in &mut self.texts {
            if let Some(text) = rewrite(formula) {
                **formula = text;
            }
        }
    }

    /// The numbers of the workbooks that the formulas refer to.
    pub fn other_books(&self) -> BTreeSet<u32> {
        let mut books = BTreeSet::new();
        let cells = self.cells.iter().map(|(_, formula)| &formula.text);
        let texts = self.texts.iter().map(|(_, formula)| &**formula);
        for formula in cells.chain(texts) {
            renumber_books(formula, |number| {
                books.insert(number);
                None
            });
        }
        books
    }
}

impl WorkbookState {
    /// Makes formulas that leave the worksheet `sheet` refer to this workbook as to another one,
    /// which has the number after those of `external_books` for them. `target` is its file, as a
    /// relationship has it.
    pub fn send_off(
        &self,
        sheet: SheetId,
        formulas: &mut TravellingFormulas<'_>,
        target: &str,
    ) -> OmResult<LeftBehind> {
        let sheet_name = &self.worksheets[self.worksheet_index(sheet)?].name;
        let own_names = &self.defined_names;
        let is_own_name = |name: &str| {
            let scope = NameScope::Worksheet(sheet);
            own_names
                .lookup_formula_name_in_scope(scope, name)
                .is_some()
        };
        let is_own = |name: &DefinedName| name.scope == NameScope::Worksheet(sheet);
        if own_names.iter().any(is_own) {
            formulas.rewrite(|formula| {
                owned(qualify_names_in_formula(formula, sheet_name, &is_own_name))
            });
        }
        let mut reads = formulas.reads();
        let names = self.names_for_other_workbook(&[], &[], &mut reads);
        let departure = self.departure(&[])?;
        let link = self.linked_book(target, &departure, &reads);
        let is_used = |name: &str| reads.words.contains(&table_text_key(name));
        let tables = self.tables().map(|(_, table)| table);
        let tables = tables.filter(|table| is_used(&table.name));
        let tables = tables
            .map(|table| (table, format!("[{}]!{}", departure.book, table.name)))
            .collect::<Vec<_>>();
        let rewrite = |formula: &str| {
            let mut text = None::<String>;
            for (table, name) in &tables {
                let change = TableChange::Renamed(name);
                let new = change.rewrite(text.as_deref().unwrap_or(formula), table, None);
                text = owned(new).or(text);
            }
            owned(departure.rewrite(text.as_deref().unwrap_or(formula))).or(text)
        };
        formulas.rewrite(rewrite);
        let names = names.into_iter().filter_map(|id| {
            let mut name = own_names.get(id)?.clone();
            if let Some(text) = rewritten_source(&name.refers_to, (1, 1), (1, 1), rewrite) {
                name.refers_to.text = text;
            }
            Some(name)
        });
        Ok(LeftBehind {
            names: names.collect(),
            link,
        })
    }

    /// Makes everything that refers to cells which are cut refer to them in `other`, where they
    /// are on the worksheet `sheet` now. [`follow_cut_cells`](Self::follow_cut_cells) must have
    /// come before. `tables` are those that went with the cells, and `book` is the number that
    /// `other` has here. Returns what this workbook then has to know of the other one, or nothing
    /// when nothing refers to it.
    pub fn follow_cut_out(
        &mut self,
        other: &Self,
        (sheet, tables): (SheetId, &[TravellingTable]),
        book: u32,
        link: BookLink<'_>,
    ) -> OmResult<Option<ExternalBookCache>> {
        let there = other.worksheets[other.worksheet_index(sheet)?].name.clone();
        let own = self.worksheets.iter().map(|worksheet| SheetPlace {
            name: worksheet.name.clone(),
            new_name: worksheet.name.clone(),
            is_elsewhere: false,
        });
        let cut = SheetPlace {
            name: CutCells::OTHER_WORKBOOK.to_string(),
            new_name: there,
            is_elsewhere: true,
        };
        let departure = Departure {
            sheets: own.chain([cut]).collect(),
            book,
            other_has_all: false,
        };
        let mut reads = Reads::of(self, |_| true, link.other_formulas);
        for name in self.defined_names.iter() {
            reads.add_name(name);
        }
        let is_named = |table: &TravellingTable| {
            let (name, _) = table.names();
            reads.words.contains(&table_text_key(name))
        };
        let is_linked = tables.iter().any(is_named) || reads.reads_elsewhere(&departure);
        let known = is_linked.then(|| other.linked_book(link.target, &departure, &reads));
        for (name, new_name) in tables.iter().map(TravellingTable::names) {
            let new_name = format!("[{book}]!{new_name}");
            let rename = |formula: &str| owned(TableChange::renamed(formula, name, &new_name));
            for data in self.worksheet_data.values_mut() {
                data.rewrite_formulas(false, |_, formula| rename(&formula.text));
                data.rewrite_table_formulas(|_, _, formula| rename(formula));
            }
            self.rewrite_names(|_, _, formula| rename(formula))?;
        }
        self.follow_departure(None, departure, link.target)?;
        for (name, new_name) in tables.iter().map(TravellingTable::names) {
            self.note_source_elsewhere(name, new_name, link.target);
        }
        Ok(known)
    }
}

impl LeftBehind {
    /// Makes formulas and the names that they use refer to cells that were cut together with them
    /// on the worksheet where they are now.
    pub fn follow_cut(&mut self, formulas: &mut TravellingFormulas<'_>, sheet: &str) {
        let rewrite = |formula: &str| {
            owned(rename_sheet_in_formula(
                formula,
                CutCells::OTHER_WORKBOOK,
                sheet,
            ))
        };
        formulas.rewrite(rewrite);
        for name in &mut self.link.defined_names {
            // A link says nothing about cells of a third workbook.
            let is_cut = |text: &String| rewrite(text).is_some();
            name.refers_to.take_if(|text| is_cut(text));
        }
        for name in &mut self.names {
            if let Some(text) = rewritten_source(&name.refers_to, (1, 1), (1, 1), rewrite) {
                name.refers_to.text = text;
            }
        }
    }
}
