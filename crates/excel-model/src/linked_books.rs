//! What a workbook knows of another one that its formulas refer to: the values and names that
//! they read there.
//!
//! Formulas get to refer to another workbook when worksheets go there. The other workbook need
//! not be open later, and so its values come along.

use super::rules::{CellRule, rule_anchor};
use super::sheet_copies::{is_plain_workbook_name, names_other_book};
use super::structured_references::{TableChange, table_text_key};
use super::{
    CellData, CellMap, DrawingObjectModel, ExternalBookCache, ExternalDefinedName,
    FormulaGroupKind, WorkbookState, WorksheetData, convert_formula_r1c1_to_a1,
};
use office_common::{
    CellValue, DefinedName, Departure, FormulaReader, FormulaSource, NameScope, OmResult,
    ReadElsewhere, Rect, SheetId, SheetPlace, words_of_formula,
};
use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};

type Key = (u32, u32);

/// How formulas of one workbook refer to another one.
#[derive(Debug, Clone, Copy)]
pub struct BookLink<'a> {
    /// The file of the other workbook, as a relationship has it.
    pub target: &'a str,
    /// Formulas of the worksheets that only parts have which the model does not know.
    pub other_formulas: &'a [String],
}

/// The formulas of some worksheets, as far as they say something about other places.
#[derive(Debug, Clone, Default)]
pub(super) struct Reads {
    /// What can be a name of the workbook or a table.
    pub(super) words: BTreeSet<String>,
    /// The formulas in A1 form that name a worksheet.
    formulas: Vec<(String, FormulaReader)>,
}

pub(super) fn a1_text(formula: &FormulaSource, (row, column): Key) -> Cow<'_, str> {
    if formula.is_r1c1 {
        Cow::Owned(convert_formula_r1c1_to_a1(&formula.text, row, column))
    } else {
        Cow::Borrowed(&formula.text)
    }
}

/// Who reads the formulas of a rule on these ranges.
pub(super) fn rule_reader(ranges: &[Rect]) -> FormulaReader {
    let (row, column) = rule_anchor(ranges);
    let rows = ranges.iter().map(|range| range.row_last).max();
    let columns = ranges.iter().map(|range| range.col_last).max();
    FormulaReader::Cells {
        rows: rows.unwrap_or(row).saturating_sub(row),
        columns: columns.unwrap_or(column).saturating_sub(column),
    }
}

impl Reads {
    pub(super) fn add(&mut self, formula: &str, reader: FormulaReader) {
        for word in words_of_formula(formula) {
            let key = table_text_key(word);
            self.words.insert(key);
        }
        if formula.contains('!') {
            self.formulas.push((formula.to_string(), reader));
        }
    }

    pub(super) fn add_name(&mut self, name: &DefinedName) {
        self.add(&a1_text(&name.refers_to, (1, 1)), FormulaReader::Anyone);
    }

    /// Whether one of the formulas reads something that is in the other workbook.
    pub(super) fn reads_elsewhere(&self, places: &Departure) -> bool {
        let mut formulas = self.formulas.iter();
        formulas.any(|(formula, reader)| !places.read_elsewhere(formula, *reader).is_empty())
    }

    fn add_rules<R: CellRule>(&mut self, rules: &[R]) {
        for rule in rules {
            let reader = rule_reader(rule.ranges());
            for formula in rule.formulas() {
                self.add(formula, reader);
            }
        }
    }

    fn add_worksheet(&mut self, data: &WorksheetData) {
        for (key, cell) in &data.cells {
            let Some(formula) = &cell.formula else {
                continue;
            };
            let group = data.formula_groups.get(key);
            let reader = match group.filter(|group| group.kind == FormulaGroupKind::Shared) {
                Some(group) => FormulaReader::Cells {
                    rows: group.range.row_last.saturating_sub(key.0),
                    columns: group.range.col_last.saturating_sub(key.1),
                },
                None => FormulaReader::Cell,
            };
            self.add(&a1_text(formula, *key), reader);
        }
        self.add_rules(&data.structural_owners.validations);
        self.add_rules(&data.structural_owners.conditional_formats);
        for group in data.sparkline_groups() {
            let shown = group.sparklines.iter().map(|sparkline| &sparkline.data);
            for formula in shown.chain([&group.dates]).flatten() {
                self.add(formula, FormulaReader::Cell);
            }
        }
        for table in &data.structural_owners.tables {
            for (_, _, formula) in table.clone().formulas_mut() {
                self.add(&formula.text, FormulaReader::Cell);
            }
        }
    }

    /// The formulas of worksheets and of the charts on them.
    pub(super) fn of(
        state: &WorkbookState,
        is_reader: impl Fn(SheetId) -> bool,
        others: &[String],
    ) -> Self {
        let mut reads = Self::default();
        for (_, data) in state
            .worksheet_data
            .iter()
            .filter(|(id, _)| is_reader(**id))
        {
            reads.add_worksheet(data);
        }
        for formula in others {
            reads.add(formula, FormulaReader::Cell);
        }
        let objects = state.drawings.values();
        let objects = objects.filter(|drawing| is_reader(drawing.host_sheet_id));
        let charts = objects.flat_map(|drawing| &drawing.objects);
        let charts = charts.filter_map(|object| match object {
            DrawingObjectModel::ChartFrame(chart) => Some(chart.chart_id),
            DrawingObjectModel::UnsupportedRaw { .. } => None,
        });
        let chart_sheets = state.chart_sheets.values();
        let chart_sheets = chart_sheets.filter(|sheet| is_reader(sheet.sheet_id));
        let charts = charts.chain(chart_sheets.map(|sheet| sheet.chart_id));
        for chart in charts.filter_map(|chart| state.charts.get(&chart)) {
            for series in &chart.series {
                let sources = [
                    &series.name,
                    &series.x_values,
                    &series.values,
                    &series.bubble_size,
                ];
                for source in sources.into_iter().flatten() {
                    reads.add(&a1_text(&source.raw, (1, 1)), FormulaReader::Anyone);
                }
            }
        }
        reads
    }
}

/// Ranges of a worksheet by their columns, so that those below each other are one.
type ReadRanges = BTreeMap<(u32, u32), BTreeSet<(u32, u32)>>;

/// The cells of these ranges that have a value.
fn values_of(data: &WorksheetData, ranges: &ReadRanges) -> CellMap {
    let mut values = CellMap::new();
    for (&(col_first, col_last), rows) in ranges {
        let mut below = 1;
        for &(row_first, row_last) in rows {
            let row_first = row_first.max(below);
            if row_first > row_last {
                continue;
            }
            below = row_last.saturating_add(1);
            let cells = data
                .cells
                .range((row_first, col_first)..=(row_last, col_last));
            let cells = cells.filter(|((_, column), _)| (col_first..=col_last).contains(column));
            for (key, cell) in cells {
                let value = match &cell.value {
                    CellValue::Blank => continue,
                    CellValue::RichText(text) => CellValue::Text(text.as_str().to_string()),
                    value => value.clone(),
                };
                values.entry(*key).or_insert(CellData {
                    value,
                    formula: None,
                    style_id: None,
                });
            }
        }
    }
    values
}

impl WorkbookState {
    /// This workbook as another one sees it whose formulas read `reads`. `places` says where the
    /// formulas find its worksheets, under which names.
    pub(super) fn linked_book(
        &self,
        target: &str,
        places: &Departure,
        reads: &Reads,
    ) -> ExternalBookCache {
        let sheet_here = |name: &str| {
            let mut worksheets = self.worksheets.iter();
            worksheets.position(|worksheet| worksheet.name.eq_ignore_ascii_case(name))
        };
        let here = places.sheets.iter().map(|place| {
            sheet_here(if places.other_has_all {
                &place.name
            } else {
                &place.new_name
            })
        });
        let here = here.collect::<Vec<_>>();
        // What a name means is written for this workbook.
        let own_places = Departure {
            sheets: self
                .worksheets
                .iter()
                .map(|worksheet| SheetPlace {
                    name: worksheet.name.clone(),
                    new_name: worksheet.name.clone(),
                    is_elsewhere: true,
                })
                .collect(),
            book: places.book,
            other_has_all: true,
        };
        let mut found = Vec::new();
        for (formula, reader) in &reads.formulas {
            let read = places.read_elsewhere(formula, *reader).into_iter();
            found.extend(read.filter_map(|(sheet, item)| Some((here[sheet]?, item))));
        }
        let mut ranges = BTreeMap::<usize, ReadRanges>::new();
        let mut names = BTreeMap::<(usize, String), ExternalDefinedName>::new();
        while let Some((sheet, item)) = found.pop() {
            match item {
                ReadElsewhere::Cells(Rect {
                    row_first,
                    row_last,
                    col_first,
                    col_last,
                }) => {
                    let ranges = ranges.entry(sheet).or_default();
                    let columns = ranges.entry((col_first, col_last)).or_default();
                    columns.insert((row_first, row_last));
                }
                // The formula names the workbook all the same, but there is no value to keep.
                ReadElsewhere::LostPlace => {}
                ReadElsewhere::Name(name) => {
                    let key = (sheet, table_text_key(&name));
                    let scope = NameScope::Worksheet(self.worksheets[sheet].id);
                    let name = self
                        .defined_names
                        .lookup_formula_name_in_scope(scope, &name);
                    let Some(name) = name.filter(|_| !names.contains_key(&key)) else {
                        continue;
                    };
                    let refers_to = a1_text(&name.refers_to, (1, 1));
                    let refers_to = refers_to.trim_start_matches('=');
                    names.insert(
                        key,
                        ExternalDefinedName {
                            name: name.display_name.clone(),
                            refers_to: Some(format!("={refers_to}")),
                            sheet: Some(sheet),
                        },
                    );
                    found.extend(own_places.read_elsewhere(refers_to, FormulaReader::Anyone));
                }
            }
        }
        let sheets = self.worksheets.iter().enumerate();
        let sheets = sheets.map(|(index, worksheet)| WorksheetData {
            cells: match (self.worksheet_data.get(&worksheet.id), ranges.get(&index)) {
                (Some(data), Some(ranges)) => values_of(data, ranges),
                _ => CellMap::new(),
            },
            ..WorksheetData::default()
        });
        let sheets = sheets.collect();
        let sheet_names = self.worksheets.iter();
        ExternalBookCache {
            target: Some(target.to_string()),
            sheet_names: sheet_names.map(|sheet| sheet.name.clone()).collect(),
            sheets,
            failed_sheets: BTreeSet::new(),
            defined_names: names.into_values().collect(),
        }
    }

    /// Makes everything that refers to worksheets which are in the workbook `other` as well now
    /// refer to them there. `moved` has their identifiers here and there, and `book` is the
    /// number that `other` has here. Returns what this workbook then has to know of the other
    /// one, or nothing when nothing refers to it.
    pub fn follow_moved_worksheets(
        &mut self,
        moved: &[(SheetId, SheetId)],
        other: &Self,
        book: u32,
        link: BookLink<'_>,
    ) -> OmResult<Option<ExternalBookCache>> {
        let new_place = |sheet: SheetId| {
            let (_, new) = moved.iter().find(|(old, _)| *old == sheet)?;
            let mut worksheets = other.worksheets.iter();
            worksheets.find(|worksheet| worksheet.id == *new)
        };
        let sheets = self.worksheets.iter().map(|worksheet| {
            let new = new_place(worksheet.id);
            SheetPlace {
                name: worksheet.name.clone(),
                new_name: new.unwrap_or(worksheet).name.clone(),
                is_elsewhere: new.is_some(),
            }
        });
        let departure = Departure {
            sheets: sheets.collect(),
            book,
            other_has_all: false,
        };
        let is_moved = |sheet| moved.iter().any(|(old, _)| *old == sheet);
        let mut reads = Reads::of(self, |sheet| !is_moved(sheet), link.other_formulas);
        for name in self.defined_names.iter() {
            if !matches!(name.scope, NameScope::Worksheet(sheet) if is_moved(sheet)) {
                reads.add_name(name);
            }
        }
        let mut tables = Vec::new();
        let mut sources = Vec::new();
        for &(old, new) in moved {
            let new_names = other.tables_on(new).iter().map(|table| &table.name);
            for (table, new_name) in self.tables_on(old).iter().zip(new_names) {
                sources.push((table.name.clone(), new_name.clone()));
                if reads.words.contains(&table_text_key(&table.name)) {
                    let new_name = format!("[{book}]!{new_name}");
                    tables.push((old, table.clone(), new_name));
                }
            }
        }
        let is_linked = !tables.is_empty() || reads.reads_elsewhere(&departure);
        let cache = is_linked.then(|| other.linked_book(link.target, &departure, &reads));
        for (sheet, table, new_name) in tables {
            self.change_table_references(sheet, &table, &TableChange::Renamed(&new_name))?;
        }
        let is_here = |name: &DefinedName| {
            is_plain_workbook_name(name) && !names_other_book(&name.refers_to.text)
        };
        let names = self.defined_names.iter().filter(|name| is_here(name));
        let names = names.map(|name| name.id).collect::<BTreeSet<_>>();
        self.follow_departure(None, departure, link.target)?;
        let has_moved = |name: &&DefinedName| {
            let others = &other.defined_names;
            let there = others.lookup_in_scope(NameScope::Workbook, &name.display_name);
            names.contains(&name.id) && !is_here(name) && there.is_some_and(is_here)
        };
        let names = self.defined_names.iter().filter(has_moved);
        sources.extend(names.map(|name| (name.display_name.clone(), name.display_name.clone())));
        for (name, new_name) in sources {
            self.note_source_elsewhere(&name, &new_name, link.target);
        }
        Ok(cache)
    }
}
