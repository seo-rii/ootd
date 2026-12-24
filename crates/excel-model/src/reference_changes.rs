//! Keeping references right when a worksheet gets another name and when cells are cut and pasted.

use super::structured_references::TableChange;
use super::tables::Table;
use super::{
    CellRule, ChartSourceExpr, FormulaGroup, WorkbookState, WorksheetData, WorksheetModel,
    rule_anchor,
};
use office_common::r1c1::{convert_formula_a1_to_r1c1, convert_formula_r1c1_to_a1};
use office_common::{
    BuiltinName, CellMove, Departure, FormulaMove, FormulaReader, FormulaSource, MoveSide,
    MovedRange, NameScope, OmError, OmResult, RangeSet, Rect, ReferenceTarget, SheetId, SheetScope,
    StructuralShift, remove_sheet_from_formula, rename_sheet_in_formula,
};
use std::borrow::Cow;
use std::cell::Cell;
use std::collections::BTreeSet;

type Key = (u32, u32);

/// Something that the references of a workbook follow. Sheets have the names of that time.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ReferenceChange {
    /// Rows, columns, or cells came into a worksheet or went out of it.
    Shifted {
        sheet_id: SheetId,
        sheet_name: String,
        shift: StructuralShift,
    },
    Renamed {
        old: String,
        new: String,
    },
    Cut(CutCells),
    /// A worksheet went out of the workbook, whose worksheets had this order before.
    Removed {
        name: String,
        sheets: Vec<String>,
    },
    /// Worksheets became the copies of themselves that go into another place. Each has its own
    /// name first and then that of its copy.
    Copied {
        copies: Vec<(String, String)>,
    },
    /// Some worksheets are in another workbook than what refers to them. `target` is the file of
    /// that one as a relationship has it.
    Departed {
        departure: Departure,
        target: String,
    },
}

/// Cells that are cut and pasted in their workbook.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CutCells {
    pub source_sheet: SheetId,
    pub source_name: String,
    pub target_sheet: SheetId,
    pub target_name: String,
    pub cells: CellMove,
}

fn contains(rect: &Rect, (row, col): Key) -> bool {
    (rect.row_first..=rect.row_last).contains(&row)
        && (rect.col_first..=rect.col_last).contains(&col)
}

impl CutCells {
    /// What stands for the worksheet of another workbook.
    pub(super) const OTHER_WORKBOOK: &str = "[*]";

    fn side(&self, sheet: SheetId) -> Option<MoveSide> {
        if sheet == self.source_sheet {
            Some(MoveSide::Source)
        } else if sheet == self.target_sheet {
            Some(MoveSide::Target)
        } else {
            None
        }
    }

    /// Whether a cell is one of those that are cut.
    fn takes(&self, sheet: SheetId, key: Key) -> bool {
        sheet == self.source_sheet && contains(&self.cells.source, key)
    }

    fn landing(&self, (row, col): Key) -> Key {
        let (rows, columns) = self.cells.distance();
        (
            (i64::from(row) + rows) as u32,
            (i64::from(col) + columns) as u32,
        )
    }

    /// Rewrites a formula. One without a sheet of its own is that of a defined name or a chart.
    pub fn rewrite<'f>(
        &self,
        formula: &'f str,
        sheet: Option<SheetId>,
        goes_along: bool,
        reader: FormulaReader,
        is_local_name: &dyn Fn(&str) -> bool,
    ) -> Cow<'f, str> {
        FormulaMove {
            cells: self.cells,
            source_name: &self.source_name,
            target_name: &self.target_name,
            home: sheet.and_then(|sheet| self.side(sheet)),
            goes_along,
            reader,
            is_local_name,
        }
        .rewrite(formula)
    }

    /// Whether the ranges of a chart source changed. One whose cells are gone has none.
    fn move_target(&self, target: &mut Option<ReferenceTarget>) -> OmResult<bool> {
        let Some(ReferenceTarget::Range(range)) = target else {
            return Ok(false);
        };
        let mut areas = range.areas().to_vec();
        let mut changed = false;
        for area in &mut areas {
            let SheetScope::Single(sheet) = area.scope else {
                continue;
            };
            let Some(side) = self.side(sheet) else {
                continue;
            };
            match self.cells.range(side, area.rect) {
                MovedRange::Unchanged => continue,
                MovedRange::Resized(rect) => area.rect = rect,
                MovedRange::Moved(rect) => {
                    area.rect = rect;
                    area.scope = SheetScope::Single(self.target_sheet);
                }
                MovedRange::Gone => {
                    *target = None;
                    return Ok(true);
                }
            }
            changed = true;
        }
        if changed {
            *range = RangeSet::new(range.workbook_id(), areas)?;
        }
        Ok(changed)
    }
}

/// Rewrites a formula in A1 form. One that is stored in R1C1 form is relative to `to` afterwards.
pub(super) fn rewritten_source(
    formula: &FormulaSource,
    from: Key,
    to: Key,
    rewrite: impl Fn(&str) -> Option<String>,
) -> Option<String> {
    if !formula.is_r1c1 {
        return rewrite(&formula.text);
    }
    let a1 = convert_formula_r1c1_to_a1(&formula.text, from.0, from.1);
    let rewritten = rewrite(&a1);
    if rewritten.is_none() && from == to {
        return None;
    }
    let text = convert_formula_a1_to_r1c1(rewritten.as_deref().unwrap_or(&a1), to.0, to.1);
    (text != formula.text).then_some(text)
}

pub(super) fn owned(text: Cow<'_, str>) -> Option<String> {
    match text {
        Cow::Owned(text) => Some(text),
        Cow::Borrowed(_) => None,
    }
}

impl WorksheetData {
    /// Rewrites the formulas of the rules. `rewrite` also gets the cells that a rule applies to.
    pub(super) fn rewrite_rule_formulas(
        &mut self,
        rewrite: impl Fn(&[Rect], &str) -> Option<String>,
    ) {
        fn rewritten<R: CellRule>(
            rules: &mut [R],
            rewrite: impl Fn(&[Rect], &str) -> Option<String>,
        ) -> bool {
            let mut changed = false;
            for rule in rules {
                let ranges = rule.ranges().to_vec();
                for formula in rule.formulas_mut() {
                    if let Some(text) = rewrite(&ranges, formula) {
                        *formula = text;
                        changed = true;
                    }
                }
            }
            changed
        }
        let owners = &mut self.structural_owners;
        let validations = rewritten(&mut owners.validations, &rewrite);
        let formats = rewritten(&mut owners.conditional_formats, &rewrite);
        self.layout_changes.validations |= validations;
        self.layout_changes.conditional_formats |= formats;
        self.dirty |= validations || formats;
    }

    /// Rewrites the formulas that tables keep for their columns. `rewrite` also gets the table
    /// and whether the formula is that of the totals row.
    pub(super) fn rewrite_table_formulas(
        &mut self,
        rewrite: impl Fn(&Table, bool, &str) -> Option<String>,
    ) {
        for table in &mut self.structural_owners.tables {
            let old = table.clone();
            for (_, is_total, formula) in table.formulas_mut() {
                if let Some(text) = rewrite(&old, is_total, &formula.text) {
                    formula.text = text;
                }
            }
            if *table != old {
                table.changed = true;
                self.dirty = true;
            }
        }
    }
}

impl WorkbookState {
    /// Makes all references to a worksheet follow its new name.
    pub(crate) fn follow_worksheet_name(&mut self, old: String, new: String) -> OmResult<()> {
        let rename = |formula: &str| owned(rename_sheet_in_formula(formula, &old, &new));
        for data in self.worksheet_data.values_mut() {
            data.rewrite_formulas(true, |_, formula| rename(&formula.text));
            data.rewrite_rule_formulas(|_, formula| rename(formula));
            data.rewrite_sparklines(|_, formula| rename(formula));
            data.rewrite_table_formulas(|_, _, formula| rename(formula));
        }
        self.rewrite_names(|_, _, formula| rename(formula))?;
        self.rewrite_chart_sources(|formula| rename(formula), |_| Ok(false))?;
        self.reference_changes
            .push(ReferenceChange::Renamed { old, new });
        Ok(())
    }

    /// Makes errors of the references to a worksheet that is gone, and of those to its tables.
    /// The names of that worksheet go with it.
    pub(crate) fn follow_removed_worksheet(
        &mut self,
        removed: &WorksheetModel,
        data: &WorksheetData,
        sheets: Vec<String>,
    ) -> OmResult<()> {
        let own_names = self
            .defined_names
            .iter()
            .filter(|name| name.scope == NameScope::Worksheet(removed.id))
            .map(|name| name.id)
            .collect::<Vec<_>>();
        for id in own_names {
            self.defined_names.remove_by_id(id)?;
        }
        for table in &data.structural_owners.tables {
            self.change_table_references(removed.id, table, &TableChange::Deleted)?;
        }
        let remove =
            |formula: &str| owned(remove_sheet_from_formula(formula, &removed.name, &sheets));
        for data in self.worksheet_data.values_mut() {
            data.rewrite_formulas(true, |key, formula| {
                rewritten_source(formula, key, key, remove)
            });
            data.rewrite_rule_formulas(|_, formula| remove(formula));
            data.rewrite_sparklines(|_, formula| remove(formula));
            data.rewrite_table_formulas(|_, _, formula| remove(formula));
        }
        self.rewrite_names(|_, _, formula| remove(formula))?;
        self.rewrite_chart_sources(remove, |target| {
            let Some(ReferenceTarget::Range(range)) = target else {
                return Ok(false);
            };
            let is_gone = range
                .areas()
                .iter()
                .any(|area| area.scope == SheetScope::Single(removed.id));
            if is_gone {
                *target = None;
            }
            Ok(is_gone)
        })?;
        self.reference_changes.push(ReferenceChange::Removed {
            name: removed.name.clone(),
            sheets,
        });
        Ok(())
    }

    /// Makes all formulas read the cells that they read before some are cut, wherever they will
    /// be. The ones in those cells read as they will at their new place. Rules are left to
    /// [`follow_cut_in_rules`](Self::follow_cut_in_rules). Returns whether anything changed that
    /// is not in the cells themselves.
    pub fn follow_cut_cells(&mut self, cut: &CutCells) -> OmResult<bool> {
        self.follow_cut_in_data_tables(cut)?;
        let changed = Cell::new(false);
        let noted = |text: Option<String>, goes_along: bool| {
            changed.set(changed.get() || (text.is_some() && !goes_along));
            text
        };
        let names = self.defined_names.clone();
        let is_local = |name: &str| {
            names
                .lookup_formula_name_in_scope(NameScope::Worksheet(cut.source_sheet), name)
                .is_some()
        };
        for (&sheet, data) in &mut self.worksheet_data {
            data.rewrite_formulas(false, |key, formula| {
                let goes_along = cut.takes(sheet, key);
                let to = if goes_along { cut.landing(key) } else { key };
                let text = rewritten_source(formula, key, to, |text| {
                    let reader = FormulaReader::Cell;
                    owned(cut.rewrite(text, Some(sheet), goes_along, reader, &is_local))
                });
                noted(text, goes_along)
            });
            data.rewrite_table_formulas(|table, is_total, formula| {
                let rows = match table.data_rows() {
                    Some((first, last)) if !is_total => last - first,
                    _ => 0,
                };
                let range = table.range;
                let goes_along = cut.takes(sheet, (range.row_first, range.col_first))
                    && cut.takes(sheet, (range.row_last, range.col_last));
                let reader = FormulaReader::Cells { rows, columns: 0 };
                let text = cut.rewrite(formula, Some(sheet), goes_along, reader, &is_local);
                noted(owned(text), goes_along)
            });
            data.rewrite_sparklines(|cell, formula| {
                let goes_along = cell.is_some_and(|cell| cut.takes(sheet, cell));
                let reader = FormulaReader::Cell;
                let text = cut.rewrite(formula, Some(sheet), goes_along, reader, &is_local);
                noted(owned(text), goes_along)
            });
        }
        self.rewrite_names(|scope, builtin, formula| {
            // The filter of a worksheet stays where it is, and the areas that are printed cannot
            // be on another one.
            let stays = match builtin {
                Some(BuiltinName::FilterDatabase) => true,
                Some(_) => scope != NameScope::Workbook && !cut.cells.is_one_sheet,
                None => false,
            };
            if stays {
                return None;
            }
            let text = cut.rewrite(formula, None, false, FormulaReader::Anyone, &is_local);
            noted(owned(text), false)
        })?;
        self.rewrite_chart_sources(
            |formula| {
                let text = cut.rewrite(formula, None, false, FormulaReader::Anyone, &is_local);
                noted(owned(text), false)
            },
            |target| cut.move_target(target),
        )?;
        self.reference_changes
            .push(ReferenceChange::Cut(cut.clone()));
        Ok(changed.get())
    }

    /// Makes the data tables follow, whose input cells are on their own worksheet.
    fn follow_cut_in_data_tables(&mut self, cut: &CutCells) -> OmResult<()> {
        let is_input = |group: &FormulaGroup| {
            let mut inputs = group.inputs.iter();
            inputs.any(|&cell| contains(&cut.cells.source, cell))
        };
        if cut.source_sheet != cut.target_sheet
            && let Some(data) = self.worksheet_data.get(&cut.source_sheet)
            && data.formula_groups.values().any(is_input)
        {
            return Err(OmError::unsupported(
                "cutting an input cell of a data table to another worksheet is not supported",
            ));
        }
        for sheet in BTreeSet::from([cut.source_sheet, cut.target_sheet]) {
            let Some(data) = self.worksheet_data.get_mut(&sheet) else {
                continue;
            };
            for group in data.formula_groups.values_mut() {
                let inputs = std::mem::take(&mut group.inputs);
                let moved = |cell| {
                    if cut.takes(sheet, cell) {
                        Some(cut.landing(cell))
                    } else {
                        let is_covered =
                            sheet == cut.target_sheet && contains(&cut.cells.target, cell);
                        (!is_covered).then_some(cell)
                    }
                };
                group.inputs = inputs.into_iter().filter_map(moved).collect();
            }
        }
        Ok(())
    }

    /// Makes the rules of the cells that stay follow the ones that are cut. To be called when the
    /// rules of the cells that are cut are off their worksheet. Returns whether a rule changed.
    pub fn follow_cut_in_rules(&mut self, cut: &CutCells) -> bool {
        let changed = Cell::new(false);
        for (&sheet, data) in &mut self.worksheet_data {
            data.rewrite_rule_formulas(|ranges, formula| {
                let anchor = rule_anchor(ranges);
                let last = |edge: fn(&Rect) -> u32| ranges.iter().map(edge).max().unwrap_or(1);
                let reader = FormulaReader::Cells {
                    rows: last(|range| range.row_last).saturating_sub(anchor.0),
                    columns: last(|range| range.col_last).saturating_sub(anchor.1),
                };
                let text = owned(cut.rewrite(formula, Some(sheet), false, reader, &|_| false));
                changed.set(changed.get() || text.is_some());
                text
            });
        }
        changed.get()
    }

    /// Rewrites the formulas of rules that go along with their cells and are already written for
    /// the new place. Their relative references are as far away as before.
    pub fn follow_cut_with_rules<R: CellRule>(&self, cut: &CutCells, rules: &mut [R]) {
        let is_local = |name: &str| {
            self.defined_names
                .lookup_formula_name_in_scope(NameScope::Worksheet(cut.source_sheet), name)
                .is_some()
        };
        for formula in rules.iter_mut().flat_map(CellRule::formulas_mut) {
            let sheet = Some(cut.source_sheet);
            let text = owned(cut.rewrite(formula, sheet, true, FormulaReader::Anyone, &is_local));
            if let Some(text) = text {
                *formula = text;
            }
        }
    }

    pub(super) fn rewrite_names(
        &mut self,
        rewrite: impl Fn(NameScope, Option<&BuiltinName>, &str) -> Option<String>,
    ) -> OmResult<()> {
        let names = self
            .defined_names
            .iter()
            .filter_map(|name| {
                // The text of an R1C1 name is relative to A1.
                let text = rewritten_source(&name.refers_to, (1, 1), (1, 1), |text| {
                    rewrite(name.scope, name.metadata.builtin.as_ref(), text)
                })?;
                Some((
                    name.id,
                    FormulaSource {
                        text,
                        is_r1c1: name.refers_to.is_r1c1,
                    },
                ))
            })
            .collect::<Vec<_>>();
        for (id, refers_to) in names {
            self.defined_names.set_refers_to_by_id(id, refers_to)?;
        }
        Ok(())
    }

    /// Rewrites what the series of charts show. `retarget` moves the cells that a source was
    /// found to mean.
    pub(super) fn rewrite_chart_sources(
        &mut self,
        rewrite: impl Fn(&str) -> Option<String>,
        retarget: impl Fn(&mut Option<ReferenceTarget>) -> OmResult<bool>,
    ) -> OmResult<()> {
        let follow = |source: &mut ChartSourceExpr| -> OmResult<bool> {
            let mut changed = false;
            let full = source.full_reference.as_mut();
            for (raw, resolved) in std::iter::once((&mut source.raw, &mut source.resolved))
                .chain(full.map(|full| (&mut full.raw, &mut full.resolved)))
            {
                if let Some(text) = rewritten_source(raw, (1, 1), (1, 1), &rewrite) {
                    raw.text = text;
                    changed = true;
                }
                changed |= retarget(resolved)?;
            }
            source.dirty |= changed;
            Ok(changed)
        };
        let mut charts = self.charts.clone();
        for chart in charts.values_mut() {
            let mut changed = false;
            for series in &mut chart.series {
                for source in [
                    &mut series.name,
                    &mut series.x_values,
                    &mut series.values,
                    &mut series.bubble_size,
                ]
                .into_iter()
                .flatten()
                {
                    changed |= follow(source)?;
                }
            }
            // The save rewrites the references of a chart part, which keeps the rest of its text.
            if changed && chart.raw_part_uri.is_none() {
                chart.content_dirty = true;
                chart.dirty = true;
            }
        }
        self.charts = charts;
        Ok(())
    }

    /// Cells that are cut from one worksheet and pasted on the same or another one. A place
    /// without a worksheet is in another workbook, and what is there has a name that no reference
    /// can have.
    pub fn cut_cells_between(
        &self,
        (source_sheet, source): (Option<SheetId>, Rect),
        (target_sheet, target): (Option<SheetId>, Rect),
    ) -> OmResult<CutCells> {
        let place = |sheet: Option<SheetId>| {
            let Some(id) = sheet else {
                return Ok((SheetId(u64::MAX), CutCells::OTHER_WORKBOOK.to_string()));
            };
            self.worksheets
                .iter()
                .find(|worksheet| worksheet.id == id)
                .map(|worksheet| (id, worksheet.name.clone()))
                .ok_or_else(|| OmError::invalid_state("the worksheet of the cut cells is missing"))
        };
        let (source_sheet, source_name) = place(source_sheet)?;
        let (target_sheet, target_name) = place(target_sheet)?;
        Ok(CutCells {
            source_sheet,
            source_name,
            target_sheet,
            target_name,
            cells: CellMove {
                source,
                target,
                is_one_sheet: source_sheet == target_sheet,
            },
        })
    }
}
