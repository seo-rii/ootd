//! What a copy or a cut brings along besides values: formats, merges, and the sizes of whole rows
//! and columns.
//!
//! A cell keeps its look wherever it goes, whether its style is its own or that of its row or
//! column, and whichever stylesheet the other workbook has.

use super::super::super::{EXCEL_MAX_COLUMN_INDEX, EXCEL_MAX_ROW_INDEX, ExcelRuntime};
use super::super::conditional_formats::put_among_extensions;
use super::values;
use excel_model::{
    ArrayFormula, ArrayKind, CellData, CellRule, ColumnLayout, ConditionalFormat, CopiedArrays,
    CopyPath, CutCells, DEFAULT_STYLE, DataValidation, Hyperlink, Note, RowLayout, SparklineGroup,
    TravellingFormulas, TravellingTable, WorkbookState, WorksheetData, ranges_of_cells,
};
use excel_xlsx::{CellFill, CellFormat, LoadedXlsxWorkbook, NumberFormat, StyleRequest};
use office_common::r1c1::{convert_formula_a1_to_r1c1, convert_formula_r1c1_to_a1};
use office_common::{
    CellValue, FormulaSource, OmError, OmResult, Rect, SheetId, StyleId, WorkbookHandle,
    transpose_formula_references,
};
use std::collections::{BTreeMap, BTreeSet};

/// The most cells that one copy handles one by one.
const MAX_COPIED_CELLS: u64 = 1 << 21;

/// What of the content of the copied cells goes to the destination.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CopiedContent {
    Formulas,
    Values,
    Nothing,
}

/// What of the format of the copied cells goes to the destination.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CopiedFormats {
    All,
    ExceptBorders,
    Number,
    Nothing,
}

/// Which rules, links, notes, and sparklines of the copied cells go to the destination, in place of
/// its own.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct CopiedRules {
    validations: bool,
    conditional_formats: bool,
    hyperlinks: bool,
    notes: bool,
    sparklines: bool,
}

impl CopiedRules {
    pub(crate) const NONE: Self = Self {
        validations: false,
        conditional_formats: false,
        hyperlinks: false,
        notes: false,
        sparklines: false,
    };
    pub(crate) const ALL: Self = Self {
        validations: true,
        conditional_formats: true,
        hyperlinks: true,
        notes: true,
        sparklines: true,
    };
    pub(crate) const VALIDATIONS: Self = Self {
        validations: true,
        ..Self::NONE
    };
    pub(crate) const FORMATS: Self = Self {
        conditional_formats: true,
        ..Self::NONE
    };
    pub(crate) const NOTES: Self = Self {
        notes: true,
        ..Self::NONE
    };
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct CellPlace {
    pub(crate) workbook: WorkbookHandle,
    pub(crate) sheet_id: SheetId,
    pub(crate) rect: Rect,
}

#[derive(Debug, Clone)]
pub(crate) struct CopyRequest {
    /// The range that holds all cells that are copied. Those that are cut fill it.
    pub(crate) source: CellPlace,
    pub(crate) target: CellPlace,
    pub(crate) path: CopyPath,
    pub(crate) skips_blanks: bool,
    pub(crate) content: CopiedContent,
    pub(crate) formats: CopiedFormats,
    pub(crate) rules: CopiedRules,
    /// Whether the source is left empty.
    pub(crate) cuts: bool,
    /// Whether references follow the cells, as they do when all that is cut is pasted as it is.
    pub(crate) follows: bool,
}

impl CopyRequest {
    /// Whether the cells come with all that they have.
    fn takes_all(&self) -> bool {
        self.content == CopiedContent::Formulas
            && self.rules == CopiedRules::ALL
            && !self.skips_blanks
    }

    fn pastes_no_cells(&self) -> bool {
        self.formats == CopiedFormats::Nothing && self.rules != CopiedRules::NONE
    }
}

type Key = (u32, u32);

/// A style of the destination, and the style of the source that comes over it.
type StylePair = (StyleId, StyleId);

/// What a cell holds after a copy.
pub(crate) type Content = (CellValue, Option<FormulaSource>);

/// One cell of the destination.
#[derive(Debug)]
pub(crate) struct CopiedCell {
    pub(crate) key: Key,
    source_key: Key,
    pub(crate) source: Option<CellData>,
    existing: Option<CellData>,
    styles: StylePair,
}

fn content(cell: Option<&CellData>) -> Content {
    cell.map_or((CellValue::Blank, None), |cell| {
        (cell.value.clone(), cell.formula.clone())
    })
}

impl CopiedCell {
    /// What the source cell holds.
    pub(crate) fn content(&self) -> Content {
        content(self.source.as_ref())
    }

    /// What the source cell holds, with the relative references of its formula moved along, and
    /// turned over with the cells if they are.
    pub(crate) fn moved_content(&self, is_transposed: bool) -> Content {
        let (value, formula) = self.content();
        let moved = if is_transposed {
            transposed_formula
        } else {
            moved_formula
        };
        let formula = formula.map(|formula| moved(formula, self.source_key, self.key));
        (value, formula)
    }

    /// What the destination cell holds so far.
    pub(crate) fn existing_content(&self) -> Content {
        content(self.existing.as_ref())
    }
}

/// A row or a column of the destination with the styles that it and its source state.
#[derive(Debug)]
struct CopiedLine<T> {
    number: u32,
    old: Option<StyleId>,
    new: Option<StyleId>,
    layout: T,
}

/// A copy that has been checked. It has changed nothing yet.
#[derive(Debug)]
pub(crate) struct CellCopy {
    pub(crate) cells: Vec<CopiedCell>,
    /// The array formulas among what is copied, where formulas are.
    pub(crate) arrays: CopiedArrays,
    request: CopyRequest,
    rows: Vec<CopiedLine<RowLayout>>,
    columns: Vec<CopiedLine<Option<ColumnLayout>>>,
    merges: Option<Vec<Rect>>,
    validations: Option<Vec<DataValidation>>,
    conditional_formats: Option<Vec<ConditionalFormat>>,
    hyperlinks: Option<Vec<Hyperlink>>,
    notes: Option<Vec<Note>>,
    sparklines: Option<Vec<SparklineGroup>>,
    /// The tables that come along whole.
    tables: Vec<TravellingTable>,
}

impl CellCopy {
    /// The formulas that go to the destination.
    fn formulas<'a>(
        &'a mut self,
        contents: &'a mut BTreeMap<Key, Content>,
    ) -> TravellingFormulas<'a> {
        let cells = formulas_of(contents).map(|(key, formula)| (*key, formula));
        let mut formulas = TravellingFormulas::of_cells(cells);
        formulas.add_rules(self.validations.as_deref_mut().unwrap_or_default());
        formulas.add_rules(self.conditional_formats.as_deref_mut().unwrap_or_default());
        formulas.add_tables(&mut self.tables);
        formulas
    }
}

/// A copy in the styles of the destination.
struct PlacedCopy {
    replacements: BTreeMap<Key, Option<CellData>>,
    arrays: Vec<ArrayFormula>,
    /// Whether the cells keep their content and get other styles only.
    only_restyles: bool,
    rows: Vec<(u32, Option<StyleId>, Option<RowLayout>)>,
    columns: Vec<(u32, Option<StyleId>, Option<ColumnLayout>)>,
    merges: Option<Vec<Rect>>,
    /// The areas that get the rules, links, notes, and sparklines of the source.
    areas: Vec<Rect>,
    validations: Option<Vec<DataValidation>>,
    conditional_formats: Option<Vec<ConditionalFormat>>,
    hyperlinks: Option<Vec<Hyperlink>>,
    notes: Option<Vec<Note>>,
    sparklines: Option<Vec<SparklineGroup>>,
    tables: Vec<TravellingTable>,
}

/// The formulas of cells that get one.
fn formulas_in(
    cells: &mut BTreeMap<Key, Option<CellData>>,
) -> impl Iterator<Item = (&Key, &mut FormulaSource)> {
    let cells = cells.iter_mut();
    cells.filter_map(|(key, cell)| Some((key, cell.as_mut()?.formula.as_mut()?)))
}

/// The formulas of cells that have one.
fn formulas_of(
    contents: &mut BTreeMap<Key, Content>,
) -> impl Iterator<Item = (&Key, &mut FormulaSource)> {
    let cells = contents.iter_mut();
    cells.filter_map(|(key, (_, formula))| Some((key, formula.as_mut()?)))
}

impl PlacedCopy {
    fn formulas(&mut self) -> TravellingFormulas<'_> {
        let cells = formulas_in(&mut self.replacements);
        let cells = cells.map(|(key, formula)| (*key, formula));
        let mut formulas = TravellingFormulas::of_cells(cells);
        formulas.add_rules(self.validations.as_deref_mut().unwrap_or_default());
        formulas.add_rules(self.conditional_formats.as_deref_mut().unwrap_or_default());
        formulas.add_tables(&mut self.tables);
        formulas
    }

    /// Takes the formulas of cells that are cut as they read now, for their new place.
    fn take_formulas(&mut self, source: &WorksheetData, cut: &CutCells) {
        let (from, to) = (cut.cells.source, cut.cells.target);
        let goes_along = |(row, col): Key| {
            let mut tables = source.structural_owners.tables.iter();
            tables.any(|table| {
                table.range.contains(row, col)
                    && from.contains(table.range.row_first, table.range.col_first)
                    && from.contains(table.range.row_last, table.range.col_last)
            })
        };
        for (key, cell) in &mut self.replacements {
            let source_key = (
                key.0 - to.row_first + from.row_first,
                key.1 - to.col_first + from.col_first,
            );
            if let Some(cell) = cell
                && cell.formula.is_some()
            {
                cell.formula = source
                    .cells
                    .get(&source_key)
                    .and_then(|source| source.formula.clone());
                if !goes_along(source_key) {
                    let to = cut.cells.is_one_sheet.then_some(*key);
                    name_own_table(source, cell.formula.as_mut(), source_key, to);
                }
            }
        }
    }

    fn follow_with_rules(&mut self, state: &WorkbookState, cut: &CutCells) {
        state.follow_cut_with_rules(cut, self.validations.as_deref_mut().unwrap_or_default());
        let formats = self.conditional_formats.as_deref_mut();
        state.follow_cut_with_rules(cut, formats.unwrap_or_default());
    }

    /// Puts rules of `target` that look at another worksheet where they have to be.
    fn extend_rules(&mut self, target: &LoadedXlsxWorkbook) -> OmResult<()> {
        let rules = self.conditional_formats.iter_mut().flatten();
        for rule in rules {
            put_among_extensions(target, rule)?;
        }
        Ok(())
    }

    fn write(self, state: &mut WorkbookState, target: CellPlace, cuts: bool) -> OmResult<bool> {
        let (cells, arrays) = (self.replacements, self.arrays);
        let mut changed = if self.only_restyles {
            state.restyle_cells_with_change(target.sheet_id, cells)?
        } else if cuts {
            state.cut_cells_with_change(target.sheet_id, cells, arrays)?
        } else {
            state.copy_cells_with_change(target.sheet_id, cells, arrays)?
        };
        let worksheet = state.worksheet_data_for_sheet_mut(target.sheet_id)?;
        for (row, style, layout) in self.rows {
            changed |= worksheet.set_row_style(row, style);
            if let Some(layout) = layout {
                changed |= worksheet.set_row_layout(row, layout);
            }
        }
        for (column, style, layout) in self.columns {
            changed |= worksheet.set_column(column, style, layout);
        }
        if let Some(merges) = &self.merges {
            changed |= worksheet.replace_merges(target.rect, merges);
        }
        if let Some(validations) = self.validations {
            changed |= worksheet.put_validations(&self.areas, validations);
        }
        if let Some(rules) = self.conditional_formats {
            changed |= worksheet.put_conditional_formats(&self.areas, rules);
        }
        if let Some(links) = self.hyperlinks {
            changed |= worksheet.put_hyperlinks(&self.areas, links);
        }
        if let Some(notes) = self.notes {
            changed |= worksheet.put_notes(&self.areas, notes);
        }
        if let Some(sparklines) = self.sparklines {
            changed |= worksheet.put_sparklines(&self.areas, sparklines);
        }
        changed |= !self.tables.is_empty();
        state.put_tables(target.sheet_id, self.tables)?;
        Ok(changed)
    }
}

/// Gives a formula that leaves the table of its cell the name of the table where it needs it. `to`
/// is where it goes on its worksheet.
fn name_own_table(
    worksheet: &WorksheetData,
    formula: Option<&mut FormulaSource>,
    from: Key,
    to: Option<Key>,
) {
    if let Some(formula) = formula
        && let Some(text) = worksheet.formula_out_of_table(&formula.text, from, to)
    {
        formula.text = text;
    }
}

fn moved_formula(formula: FormulaSource, from: Key, to: Key) -> FormulaSource {
    formula.copied(from, to)
}

fn transposed_formula(mut formula: FormulaSource, from: Key, to: Key) -> FormulaSource {
    if formula.is_r1c1 {
        let a1 = convert_formula_r1c1_to_a1(&formula.text, from.0, from.1);
        let turned = transpose_formula_references(&a1, from, to);
        formula.text = convert_formula_a1_to_r1c1(&turned, to.0, to.1);
    } else {
        formula.text = transpose_formula_references(&formula.text, from, to);
    }
    formula
}

/// What `FillDown`, `FillRight`, `FillUp`, or `FillLeft` copies of a range, and to where. The rows
/// that a filter hides stay as they are.
fn fill_parts(worksheet: &WorksheetData, rect: Rect, member: &str) -> Vec<(Rect, Rect)> {
    let mut rows = worksheet.rows_that_filters_show(rect.row_first, rect.row_last);
    if rows.is_empty() {
        rows.push((rect.row_first, rect.row_last));
    }
    let (top, bottom) = (rows[0].0, rows[rows.len() - 1].1);
    let parts = rows.into_iter().map(|(row_first, row_last)| {
        let part = Rect {
            row_first,
            row_last,
            ..rect
        };
        let (mut source, mut target) = (part, part);
        match member {
            "FillDown" => {
                (source.row_first, source.row_last) = (top, top);
                target.row_first = row_first.max(top + 1);
            }
            "FillRight" => {
                source.col_last = rect.col_first;
                target.col_first += 1;
            }
            "FillUp" => {
                (source.row_first, source.row_last) = (bottom, bottom);
                target.row_last = row_last.min(bottom - 1);
            }
            _ => {
                source.col_first = rect.col_last;
                target.col_last -= 1;
            }
        }
        (source, target)
    });
    parts
        .filter(|(_, target)| {
            target.row_first <= target.row_last && target.col_first <= target.col_last
        })
        .collect()
}

/// What `FillDown`, `FillRight`, `FillUp`, or `FillLeft` makes of cells.
pub(crate) struct FilledCells {
    /// The cells that are copied.
    pub(crate) sources: BTreeSet<Key>,
    /// What the others become.
    pub(crate) cells: BTreeMap<Key, Option<CellData>>,
    /// The array formulas among them.
    pub(crate) arrays: Vec<ArrayFormula>,
}

pub(crate) fn filled_cells(
    worksheet: &WorksheetData,
    rects: &[Rect],
    member: &str,
) -> OmResult<FilledCells> {
    let mut source_keys = BTreeSet::new();
    let mut filled = BTreeMap::<Key, Option<CellData>>::new();
    let mut formulas = BTreeMap::<Key, ArrayFormula>::new();
    let parts = rects
        .iter()
        .flat_map(|rect| fill_parts(worksheet, *rect, member));
    for (from, to) in parts {
        let arrays = worksheet.copied_arrays(&CopyPath::between(from, to, false))?;
        formulas.retain(|(row, col), _| !to.contains(*row, *col));
        formulas.extend(arrays.formulas.iter().map(|array| (array.anchor, *array)));
        for key in (to.row_first..=to.row_last)
            .flat_map(|row| (to.col_first..=to.col_last).map(move |col| (row, col)))
        {
            let source_key = match member {
                "FillDown" | "FillUp" => (from.row_first, key.1),
                _ => (key.0, from.col_first),
            };
            source_keys.insert(source_key);
            // Another area may have filled the source.
            let source = filled
                .get(&source_key)
                .map_or_else(|| worksheet.cells.get(&source_key), Option::as_ref);
            let cell = match source {
                Some(source) if arrays.awaiting.contains(&key) => Some(CellData {
                    value: CellValue::Blank,
                    formula: None,
                    style_id: source.style_id,
                }),
                Some(source) => {
                    let mut formula = source.formula.clone();
                    name_own_table(worksheet, formula.as_mut(), source_key, Some(key));
                    Some(CellData {
                        formula: formula.map(|formula| moved_formula(formula, source_key, key)),
                        ..source.clone()
                    })
                }
                None => {
                    let shown = |key: Key| worksheet.inherited_style(key).unwrap_or(DEFAULT_STYLE);
                    let style = shown(source_key);
                    (style != shown(key)).then_some(CellData {
                        value: CellValue::Blank,
                        formula: None,
                        style_id: Some(style),
                    })
                }
            };
            filled.insert(key, cell);
        }
    }
    Ok(FilledCells {
        sources: source_keys,
        cells: filled,
        arrays: formulas.into_values().collect(),
    })
}

/// Gives the cells that `FillDown`, `FillRight`, `FillUp`, or `FillLeft` fills the rules and
/// sparklines of those that it copies.
pub(crate) fn fill_rules(worksheet: &mut WorksheetData, rects: &[Rect], member: &str) -> bool {
    let mut changed = false;
    for rect in rects {
        for (source, target) in fill_parts(worksheet, *rect, member) {
            changed |= worksheet.fill_validations(source, target);
            changed |= worksheet.fill_conditional_formats(source, target);
            changed |= worksheet.fill_sparklines(source, target);
        }
    }
    changed
}

/// Sparklines for the worksheet that they come from, or as new ones for another worksheet.
fn placed_sparklines(groups: Vec<SparklineGroup>, is_one_sheet: bool) -> Vec<SparklineGroup> {
    if is_one_sheet {
        return groups;
    }
    groups.into_iter().map(SparklineGroup::detached).collect()
}

fn has_whole_rows(rect: Rect) -> bool {
    rect.col_first == 1 && rect.col_last == EXCEL_MAX_COLUMN_INDEX
}

fn has_whole_columns(rect: Rect) -> bool {
    rect.row_first == 1 && rect.row_last == EXCEL_MAX_ROW_INDEX
}

/// The cells of a range that a worksheet stores something about.
fn known_cells(worksheet: &WorksheetData, rect: Rect) -> impl Iterator<Item = Key> {
    worksheet
        .stored_cells(rect)
        .into_iter()
        .map(|(key, _)| key)
        .chain(worksheet.spill_owners.keys().copied())
        .chain(worksheet.spill_ranges.keys().copied())
        .filter(move |(row, col)| {
            (rect.row_first..=rect.row_last).contains(row)
                && (rect.col_first..=rect.col_last).contains(col)
        })
}

/// Whether whole rows, or whole columns, of a copy state their style themselves.
#[derive(Clone, Copy)]
struct Lines {
    rows: bool,
    columns: bool,
}

/// The rows of the destination whose cells must be looked at one by one, because their styles do
/// not follow from the rows and columns that are copied as such.
fn uneven_rows(
    request: &CopyRequest,
    lines: Lines,
    (source, target): (&WorksheetData, &WorksheetData),
) -> Vec<u32> {
    let (from, to) = (request.source.rect, request.target.rect);
    let source_rows = &source.structural_owners.row_styles;
    let target_rows = &target.structural_owners.row_styles;
    let source_columns = &source.structural_owners.column_styles;
    let target_columns = &target.structural_owners.column_styles;
    let is_one_workbook = request.source.workbook == request.target.workbook;
    let columns_agree = lines.columns
        || (source_columns.is_empty() && target_columns.is_empty())
        || (is_one_workbook && source_columns == target_columns);
    let source_row = |row: u32| request.path.source_key((row, to.col_first)).0;
    let is_even = |row: &u32| {
        let has_source = source_rows.contains_key(&source_row(*row));
        let has_target = target_rows.contains_key(row);
        match (has_source, has_target) {
            (false, false) => columns_agree,
            _ if !lines.rows => false,
            _ if request.formats == CopiedFormats::All => has_source || columns_agree,
            _ => has_source && has_target,
        }
    };
    if !columns_agree {
        return (to.row_first..=to.row_last)
            .filter(|row| !is_even(row))
            .collect();
    }
    let styled = source_rows
        .range(from.row_first..=from.row_last)
        .flat_map(|(row, _)| target_rows_of(&request.path, from, *row))
        .chain(
            target_rows
                .range(to.row_first..=to.row_last)
                .map(|(row, _)| *row),
        )
        .collect::<BTreeSet<_>>();
    styled.into_iter().filter(|row| !is_even(row)).collect()
}

/// The rows of the destination that get a row of the source, which is not turned over.
fn target_rows_of(path: &CopyPath, source: Rect, row: u32) -> impl Iterator<Item = u32> {
    let row = Rect {
        row_first: row,
        row_last: row,
        ..source
    };
    let spans = path.target_ranges(row).into_iter();
    spans.flat_map(|span| span.row_first..=span.row_last)
}

fn too_large() -> OmError {
    OmError::unsupported(format!(
        "copying more than {MAX_COPIED_CELLS} cells one by one is not supported"
    ))
}

/// The destination keys that a copy has to look at.
fn copied_keys(
    request: &CopyRequest,
    lines: Lines,
    (source, target): (&WorksheetData, &WorksheetData),
) -> OmResult<BTreeSet<Key>> {
    let (from, to) = (request.source.rect, request.target.rect);
    let path = &request.path;
    let mut keys = BTreeSet::new();
    let has_lines = !path.is_transposed() && (has_whole_rows(from) || has_whole_columns(from));
    if !has_lines {
        if to.checked_cell_count()? > MAX_COPIED_CELLS {
            return Err(too_large());
        }
        keys.extend(
            (to.row_first..=to.row_last)
                .flat_map(|row| (to.col_first..=to.col_last).map(move |col| (row, col))),
        );
        return Ok(keys);
    }
    let known = known_cells(source, from).filter(|key| path.has(*key));
    let known = known.collect::<BTreeSet<_>>();
    let repeats = to.checked_cell_count()? / {
        let (height, width) = path.block();
        u64::from(height) * u64::from(width)
    };
    if known.len() as u64 * repeats > MAX_COPIED_CELLS {
        return Err(too_large());
    }
    keys.extend(known.into_iter().flat_map(|key| path.target_keys(key)));
    if request.skips_blanks {
        // Every other cell of the source is blank.
        return Ok(keys);
    }
    keys.extend(known_cells(target, to));
    if request.formats != CopiedFormats::Nothing {
        let rows = uneven_rows(request, lines, (source, target));
        if rows.len() as u64 * u64::from(to.width()) > MAX_COPIED_CELLS {
            return Err(too_large());
        }
        keys.extend(
            rows.into_iter()
                .flat_map(|row| (to.col_first..=to.col_last).map(move |col| (row, col))),
        );
    }
    Ok(keys)
}

impl ExcelRuntime {
    /// Checks a copy and gathers its cells.
    pub(crate) fn plan_copy(&self, request: CopyRequest) -> OmResult<CellCopy> {
        let (from, to, formats) = (request.source, request.target, request.formats);
        let path = &request.path;
        let has_formats = formats != CopiedFormats::Nothing;
        let states_lines = has_formats && !path.is_transposed() && !request.skips_blanks;
        let lines = Lines {
            rows: states_lines && has_whole_rows(from.rect),
            // Columns that lose the rows a filter hides are no longer whole.
            columns: states_lines
                && has_whole_columns(from.rect)
                && path.block().0 == from.rect.height(),
        };
        let source_state = &self.runtime_workbook(from.workbook)?.loaded.state;
        let source = source_state.worksheet_data_for_sheet(from.sheet_id)?;
        let runtime = self.runtime_workbook(to.workbook)?;
        let target = runtime.worksheet(to.sheet_id)?;
        let keys = copied_keys(&request, lines, (source, target))?;

        let source_keys = keys
            .iter()
            .map(|key| path.source_key(*key))
            .chain([path.source_key((to.rect.row_first, to.rect.col_first))])
            .collect();
        if request.cuts {
            source_state.validate_cut_source_cells(from.sheet_id, &source_keys, from.rect)?;
            source.ensure_restyle_fits(from.rect)?;
            let pivots = &source.structural_owners.pivot_table_ranges;
            if pivots.iter().any(|pivot| pivot.overlaps(&from.rect)) {
                return Err(OmError::unsupported(
                    "cutting cells of a pivot table is not supported",
                ));
            }
            let is_one_sheet = (from.workbook, from.sheet_id) == (to.workbook, to.sheet_id);
            if !(request.follows && is_one_sheet) && source.has_unread_threads_in(from.rect) {
                return Err(OmError::unsupported(
                    "cutting threaded comments that the file has no text of is only supported within a worksheet",
                ));
            }
            if from.workbook != to.workbook && source.has_sparklines_in(from.rect) {
                return Err(OmError::unsupported(
                    "cutting sparklines and pasting them in another workbook is not supported",
                ));
            }
        } else if request.content == CopiedContent::Formulas {
            source_state.validate_copy_source_cells(from.sheet_id, &source_keys)?;
        }
        let arrays = if request.content == CopiedContent::Formulas {
            source.copied_arrays(path)?
        } else {
            CopiedArrays::default()
        };
        if !has_formats {
            for array in &arrays.formulas {
                if let ArrayKind::Fixed(range) = array.kind {
                    target.ensure_array_is_unmerged(range)?;
                }
            }
        }
        if runtime.read_only {
            return Err(OmError::invalid_state("cannot modify a read-only workbook"));
        }

        let merges = has_formats.then(|| {
            // The part of a merge that is copied, unless that is a single cell or cut through.
            let inside = |merge: &Rect| {
                let corners = [
                    (merge.row_first, merge.col_first),
                    (merge.row_last, merge.col_last),
                ];
                corners.into_iter().all(|corner| {
                    (from.rect.row_first..=from.rect.row_last).contains(&corner.0)
                        && (from.rect.col_first..=from.rect.col_last).contains(&corner.1)
                })
            };
            let merges = source.merges_in(from.rect).into_iter().filter(inside);
            merges
                .flat_map(|merge| path.target_copies(merge))
                .filter(|merge| merge.height() > 1 || merge.width() > 1)
                .collect::<Vec<_>>()
        });
        if let Some(merges) = &merges {
            let is_one_sheet = (from.workbook, from.sheet_id) == (to.workbook, to.sheet_id);
            let leaving = (request.cuts && is_one_sheet).then_some(from.rect);
            target.ensure_merges_replaceable(to.rect, merges, leaving)?;
        }

        let validations = request
            .rules
            .validations
            .then(|| source.copied_validations(path));
        let conditional_formats = request
            .rules
            .conditional_formats
            .then(|| source.copied_conditional_formats(path));
        let hyperlinks = request
            .rules
            .hyperlinks
            .then(|| source.copied_hyperlinks(path));
        let mut notes = request.rules.notes.then(|| source.copied_notes(path));
        if notes.iter().flatten().any(|note| note.thread.is_some())
            && !(request.cuts && from.workbook == to.workbook)
        {
            let mut new_id = self.comment_ids(to.workbook)?;
            for note in notes.iter_mut().flatten() {
                note.renew_thread(&mut new_id);
            }
        }
        // The formula of a sparkline names its worksheet. In another workbook it would have to
        // name this one as well, so a copy goes without.
        let sparklines = request.rules.sparklines.then(|| {
            let copied = if from.workbook == to.workbook {
                source.copied_sparklines(path)
            } else {
                Vec::new()
            };
            let is_one_sheet = from.sheet_id == to.sheet_id;
            placed_sparklines(copied, is_one_sheet)
        });

        let is_one_sheet = (from.workbook, from.sheet_id) == (to.workbook, to.sheet_id);
        let cells = keys
            .into_iter()
            .map(|key| {
                let source_key = path.source_key(key);
                let mut cell = source.cells.get(&source_key).cloned();
                if request.content == CopiedContent::Formulas {
                    let formula = cell.as_mut().and_then(|cell| cell.formula.as_mut());
                    let to = is_one_sheet.then_some(key);
                    name_own_table(source, formula, source_key, to);
                }
                CopiedCell {
                    key,
                    source_key,
                    source: cell,
                    existing: target.cells.get(&key).cloned(),
                    styles: (
                        target.effective_style(key),
                        source.effective_style(source_key),
                    ),
                }
            })
            .collect();
        let mut rows = Vec::new();
        if lines.rows {
            let (old, new) = (&target.structural_owners, &source.structural_owners);
            let source_rows = from.rect.row_first..=from.rect.row_last;
            let target_rows = to.rect.row_first..=to.rect.row_last;
            let styled = new.row_styles.range(source_rows.clone());
            let sized = new.row_layouts.range(source_rows);
            let stated = styled
                .map(|(row, _)| *row)
                .chain(sized.map(|(row, _)| *row));
            let stated = stated.collect::<BTreeSet<_>>();
            let numbers = stated
                .into_iter()
                .flat_map(|row| target_rows_of(path, from.rect, row))
                .chain(
                    old.row_styles
                        .range(target_rows.clone())
                        .map(|(row, _)| *row),
                )
                .chain(old.row_layouts.range(target_rows).map(|(row, _)| *row))
                .collect::<BTreeSet<_>>();
            rows.extend(numbers.into_iter().map(|row| {
                let source_row = path.source_key((row, to.rect.col_first)).0;
                let layout = new.row_layouts.get(&source_row).copied();
                CopiedLine {
                    number: row,
                    old: old.row_styles.get(&row).copied(),
                    new: new.row_styles.get(&source_row).copied(),
                    layout: layout.unwrap_or_default(),
                }
            }));
        }
        let mut columns = Vec::new();
        if lines.columns {
            for column in to.rect.col_first..=to.rect.col_last {
                let source_column = path.source_key((to.rect.row_first, column)).1;
                let (new, new_layout) = source.column(source_column);
                let (old, old_layout) = target.column(column);
                if (new, new_layout, old, old_layout) != (None, None, None, None) {
                    columns.push(CopiedLine {
                        number: column,
                        old,
                        new,
                        layout: if formats == CopiedFormats::Number {
                            old_layout
                        } else {
                            new_layout
                        },
                    });
                }
            }
        }
        Ok(CellCopy {
            cells,
            arrays,
            request,
            rows,
            columns,
            merges,
            validations,
            conditional_formats,
            hyperlinks,
            notes,
            sparklines,
            tables: Vec::new(),
        })
    }

    /// Writes a planned copy with the new content of its cells. A cut leaves nothing at the
    /// source. Either all of it is written, or nothing.
    pub(crate) fn place_copy(
        &mut self,
        mut copy: CellCopy,
        mut contents: BTreeMap<Key, Content>,
    ) -> OmResult<()> {
        let (source, target) = (copy.request.source, copy.request.target);
        let is_one_workbook = source.workbook == target.workbook;
        if copy.request.follows {
            if is_one_workbook {
                return self.write_copy(copy, contents);
            }
            return self.in_one_edit(target.workbook, |runtime| {
                runtime.in_one_edit(source.workbook, |runtime| {
                    runtime.write_copy(copy, contents)
                })
            });
        }
        let state = &self.runtime_workbook(source.workbook)?.loaded.state;
        if copy.request.takes_all() && !copy.request.cuts {
            let (from, path) = (source.sheet_id, &copy.request.path);
            let other = &self.runtime_workbook(target.workbook)?.loaded.state;
            copy.tables = state.copied_tables(from, path, other, target.sheet_id)?;
        }
        for table in &copy.tables {
            table.take_along(formulas_of(&mut contents), true);
        }
        let left_behind = if is_one_workbook {
            None
        } else {
            let mut formulas = copy.formulas(&mut contents);
            self.send_off_formulas(state, source, target, &mut formulas)?
        };
        let arrive = |copy: &mut CellCopy, contents: &mut BTreeMap<Key, Content>| {
            let formulas = formulas_of(contents).map(|(_, formula)| formula);
            TravellingTable::arrive(&mut copy.tables, formulas);
        };
        let Some(left_behind) = left_behind else {
            arrive(&mut copy, &mut contents);
            return self.write_copy(copy, contents);
        };
        self.in_one_edit(target.workbook, |runtime| {
            let mut formulas = copy.formulas(&mut contents);
            runtime.take_in_formulas(source, target, &mut formulas, &left_behind)?;
            arrive(&mut copy, &mut contents);
            runtime.write_copy(copy, contents)
        })
    }

    fn write_copy(&mut self, copy: CellCopy, contents: BTreeMap<Key, Content>) -> OmResult<()> {
        let CopyRequest {
            source,
            target,
            cuts,
            follows,
            ..
        } = copy.request;
        let operation = if cuts { "cut" } else { "copy into" };
        let state = &self.editable_workbook(target.workbook)?.loaded.state;
        if copy.request.content != CopiedContent::Nothing {
            let is_one_sheet =
                (source.workbook, source.sheet_id) == (target.workbook, target.sheet_id);
            let moved = (cuts && is_one_sheet).then_some(source.rect);
            let keys = contents.keys();
            state.validate_transfer_target_cells(target.sheet_id, keys, moved, operation)?;
        }
        let mut placed = self.styled_copy(copy, contents)?;
        if !cuts {
            let runtime = self.editable_workbook(target.workbook)?;
            placed.extend_rules(&runtime.loaded)?;
            if placed.write(&mut runtime.loaded.state, target, cuts)? {
                runtime.mark_semantic_dirty();
            }
            return Ok(());
        }
        let is_one_workbook = source.workbook == target.workbook;
        let is_one_sheet = is_one_workbook && source.sheet_id == target.sheet_id;
        let mut source_state = self
            .editable_workbook(source.workbook)?
            .loaded
            .state
            .clone();
        let mut source_changed = false;
        let mut moved_tables = Vec::new();
        let cut = if !follows {
            None
        } else if is_one_workbook {
            let cut = source_state.cut_cells_between(
                (Some(source.sheet_id), source.rect),
                (Some(target.sheet_id), target.rect),
            )?;
            source_changed |= source_state.follow_cut_cells(&cut)?;
            placed.take_formulas(
                source_state.worksheet_data_for_sheet(source.sheet_id)?,
                &cut,
            );
            Some(cut)
        } else {
            Some(self.follow_cut_to_other_workbook(
                (source, &mut source_state),
                target,
                &mut placed,
            )?)
        };
        // A table whose cells are all cut goes with them. For another workbook it has left.
        let tables = source_state.lift_tables(source.sheet_id, source.rect)?;
        // So do array formulas, whose results are filled in anew beside them.
        let worksheet = source_state.worksheet_data_for_sheet_mut(source.sheet_id)?;
        source_changed |= worksheet.lift_arrays(source.rect);
        // The destination may cover a part of the source, and is written once.
        let emptied = known_cells(worksheet, source.rect)
            .filter(|key| !(is_one_sheet && placed.replacements.contains_key(key)))
            .map(|key| (key, None))
            .collect();
        source_changed |=
            source_state.cut_cells_with_change(source.sheet_id, emptied, Vec::new())?;
        let worksheet = source_state.worksheet_data_for_sheet_mut(source.sheet_id)?;
        source_changed |= worksheet.clear_formats(source.rect)?;
        source_changed |= worksheet.clear_validations(&[source.rect]);
        source_changed |= worksheet.clear_conditional_formats(&[source.rect]);
        if follows && placed.sparklines.is_some() {
            let cut = worksheet.sparklines_of_cut(source.rect, target.rect);
            placed.sparklines = Some(placed_sparklines(cut, is_one_sheet));
        }
        source_changed |= worksheet.clear_sparklines(&[source.rect]);
        if follows && is_one_sheet {
            // Links and notes stay what they are, only elsewhere.
            source_changed |= worksheet.cut_hyperlinks(source.rect, target.rect);
            source_changed |= worksheet.cut_notes(source.rect, target.rect);
            placed.hyperlinks = None;
            placed.notes = None;
        } else {
            source_changed |= worksheet.clear_hyperlinks(&[source.rect]);
            source_changed |= worksheet.clear_notes(&[source.rect]);
        }
        if let Some(cut) = &cut {
            if is_one_workbook {
                // The rules of the cells that are pasted over say nothing any more.
                let worksheet = source_state.worksheet_data_for_sheet_mut(target.sheet_id)?;
                source_changed |= worksheet.clear_validations(&[target.rect]);
                source_changed |= worksheet.clear_conditional_formats(&[target.rect]);
                placed.follow_with_rules(&source_state, cut);
            }
            source_changed |= source_state.follow_cut_in_rules(cut);
        }
        placed.extend_rules(&self.runtime_workbook(target.workbook)?.loaded)?;
        if is_one_workbook {
            source_changed |= placed.write(&mut source_state, target, cuts)?;
            source_state.put_down_tables(
                (source.sheet_id, target.sheet_id),
                tables,
                (
                    i64::from(target.rect.row_first) - i64::from(source.rect.row_first),
                    i64::from(target.rect.col_first) - i64::from(source.rect.col_first),
                ),
            )?;
        } else {
            moved_tables.clone_from(&placed.tables);
            let runtime = self.editable_workbook(target.workbook)?;
            if placed.write(&mut runtime.loaded.state, target, cuts)? {
                runtime.mark_semantic_dirty();
            }
        }
        let runtime = self.editable_workbook(source.workbook)?;
        let before = std::mem::replace(&mut runtime.loaded.state, source_state);
        if source_changed {
            runtime.mark_semantic_dirty();
        }
        self.extend_changed_rules(source.workbook, &before)?;
        if follows && !is_one_workbook {
            self.leave_cut_cells(source, target, &moved_tables)?;
        }
        Ok(())
    }

    /// Makes both workbooks ready for cells that are cut from one to the other: the formulas of
    /// the cells become right there, which links the workbooks if they refer to cells that stay.
    /// `source_state` is what the workbook that they leave becomes.
    fn follow_cut_to_other_workbook(
        &mut self,
        (source, source_state): (CellPlace, &mut WorkbookState),
        target: CellPlace,
        placed: &mut PlacedCopy,
    ) -> OmResult<CutCells> {
        // The formulas of the other workbook lose the cells that are pasted over.
        let state = &mut self.editable_workbook(target.workbook)?.loaded.state;
        let covering =
            state.cut_cells_between((None, source.rect), (Some(target.sheet_id), target.rect))?;
        state.follow_cut_cells(&covering)?;
        let worksheet = state.worksheet_data_for_sheet_mut(target.sheet_id)?;
        worksheet.clear_validations(&[target.rect]);
        worksheet.clear_conditional_formats(&[target.rect]);
        state.follow_cut_in_rules(&covering);
        let mut sheets = state.worksheets().iter();
        let sheet = sheets.find(|sheet| sheet.id == target.sheet_id);
        let sheet = sheet.map(|sheet| sheet.name.clone()).unwrap_or_default();

        let cut = source_state
            .cut_cells_between((Some(source.sheet_id), source.rect), (None, target.rect))?;
        source_state.follow_cut_cells(&cut)?;
        placed.take_formulas(
            source_state.worksheet_data_for_sheet(source.sheet_id)?,
            &cut,
        );
        placed.follow_with_rules(source_state, &cut);
        let runtime = self.runtime_workbook(source.workbook)?;
        for table in &runtime.worksheet(source.sheet_id)?.structural_owners.tables {
            let (range, cells) = (table.range, source.rect);
            if cells.contains(range.row_first, range.col_first)
                && cells.contains(range.row_last, range.col_last)
            {
                runtime.ensure_no_slicer(table.id, None)?;
            }
        }
        placed.tables = source_state.send_off_tables(
            (source.sheet_id, source.rect),
            &self.runtime_workbook(target.workbook)?.loaded.state,
            (target.sheet_id, target.rect),
        )?;
        for table in &placed.tables {
            table.take_along(formulas_in(&mut placed.replacements), false);
        }
        let mut formulas = placed.formulas();
        let left = self.send_off_formulas(source_state, source, target, &mut formulas)?;
        if let Some(mut left) = left {
            left.follow_cut(&mut formulas, &sheet);
            self.take_in_formulas(source, target, &mut formulas, &left)?;
        }
        let formulas = formulas_in(&mut placed.replacements).map(|(_, formula)| formula);
        TravellingTable::arrive(&mut placed.tables, formulas);
        Ok(cut)
    }

    /// Adds the styles that a copy needs to the destination's stylesheet and gives its cells,
    /// rows, and columns their numbers there.
    fn styled_copy(
        &mut self,
        copy: CellCopy,
        mut contents: BTreeMap<Key, Content>,
    ) -> OmResult<PlacedCopy> {
        let (from, to, formats) = (
            copy.request.source,
            copy.request.target,
            copy.request.formats,
        );
        let is_all = formats == CopiedFormats::All;
        // Blank cells that are skipped keep their rules. Where rules or notes alone are pasted, the
        // cells without them count as blank.
        let areas = if !copy.request.skips_blanks {
            vec![to.rect]
        } else if copy.request.pastes_no_cells() {
            let validations = copy.validations.iter().flatten();
            let notes = copy.notes.iter().flatten();
            validations
                .flat_map(|rule| rule.ranges().to_vec())
                .chain(notes.map(|note| Rect::single_cell(note.cell.0, note.cell.1)))
                .collect()
        } else {
            ranges_of_cells(contents.keys().copied())
        };
        let or_default = |style: Option<StyleId>| style.unwrap_or(DEFAULT_STYLE);
        // A row that states no style shows those of the columns. Where only one of the two rows
        // states one, the cells have their own.
        let row_pair = |line: &CopiedLine<_>| match (line.old, line.new) {
            (old, Some(new)) if is_all => Some((or_default(old), new)),
            (Some(old), Some(new)) => Some((old, new)),
            _ => None,
        };
        let pairs = copy
            .cells
            .iter()
            .map(|cell| cell.styles)
            .chain(copy.rows.iter().filter_map(row_pair))
            .chain(
                copy.columns
                    .iter()
                    .map(|line| (or_default(line.old), or_default(line.new))),
            )
            .collect();
        let new_styles = self.combined_styles(from.workbook, to.workbook, formats, pairs)?;
        let mut conditional_formats = copy.conditional_formats;
        if let Some(rules) = &mut conditional_formats
            && from.workbook != to.workbook
            && !rules.is_empty()
        {
            self.with_two_workbooks(from.workbook, to.workbook, |source, target| {
                target
                    .loaded
                    .import_conditional_formats(&source.loaded, rules)
            })?;
        }
        let rows = copy
            .rows
            .iter()
            .map(|line| {
                let style = match row_pair(line) {
                    Some(pair) => Some(new_styles[&pair]),
                    None => line.old.filter(|_| !is_all),
                };
                let has_layout = formats != CopiedFormats::Number;
                (line.number, style, has_layout.then_some(line.layout))
            })
            .collect::<Vec<_>>();
        let columns = copy
            .columns
            .iter()
            .map(|line| {
                let style = new_styles[&(or_default(line.old), or_default(line.new))];
                let style = (style != DEFAULT_STYLE).then_some(style);
                (line.number, style, line.layout)
            })
            .collect::<Vec<_>>();

        let new_rows = rows
            .iter()
            .map(|(row, style, _)| (*row, *style))
            .collect::<BTreeMap<_, _>>();
        let new_columns = columns
            .iter()
            .map(|(column, style, _)| (*column, *style))
            .collect::<BTreeMap<_, _>>();
        let worksheet = self.runtime_workbook(to.workbook)?.worksheet(to.sheet_id)?;
        let row_styles = &worksheet.structural_owners.row_styles;
        let mut old_columns = BTreeMap::new();
        // The style that a cell shows when it is not stored.
        let mut inherited = |(row, column): Key| {
            let row_style = match new_rows.get(&row) {
                Some(style) => *style,
                None => row_styles.get(&row).copied(),
            };
            or_default(row_style.or_else(|| {
                match new_columns.get(&column) {
                    Some(style) => *style,
                    None => *old_columns
                        .entry(column)
                        .or_insert_with(|| worksheet.column(column).0),
                }
            }))
        };
        let replacements = copy
            .cells
            .iter()
            .filter_map(|cell| {
                let (value, formula) = contents.remove(&cell.key)?;
                let (style, inherited) = (new_styles[&cell.styles], inherited(cell.key));
                let is_blank = formula.is_none() && matches!(value, CellValue::Blank);
                let is_plain = style == DEFAULT_STYLE && inherited == DEFAULT_STYLE;
                let stored = !(is_blank && style == inherited);
                Some((
                    cell.key,
                    stored.then_some(CellData {
                        value,
                        formula,
                        style_id: (!is_plain).then_some(style),
                    }),
                ))
            })
            .collect();
        Ok(PlacedCopy {
            replacements,
            arrays: copy.arrays.formulas,
            only_restyles: copy.request.content == CopiedContent::Nothing,
            rows,
            columns,
            merges: copy.merges,
            areas,
            validations: copy.validations,
            conditional_formats,
            hyperlinks: copy.hyperlinks,
            notes: copy.notes,
            sparklines: copy.sparklines,
            tables: copy.tables,
        })
    }

    /// The style of the destination for each style of it that a copied style meets.
    fn combined_styles(
        &mut self,
        source: WorkbookHandle,
        target: WorkbookHandle,
        formats: CopiedFormats,
        pairs: BTreeSet<StylePair>,
    ) -> OmResult<BTreeMap<StylePair, StyleId>> {
        if formats == CopiedFormats::Nothing {
            return Ok(pairs.into_iter().map(|pair| (pair, pair.0)).collect());
        }
        let copied = pairs.iter().map(|pair| pair.1).collect::<BTreeSet<_>>();
        if formats == CopiedFormats::All {
            if source == target {
                return Ok(pairs.into_iter().map(|pair| (pair, pair.1)).collect());
            }
            let imported = self.with_two_workbooks(source, target, |source, target| {
                target.loaded.import_styles(&source.loaded, &copied)
            })?;
            return Ok(pairs
                .into_iter()
                .map(|pair| (pair, imported[&pair.1]))
                .collect());
        }
        // Each copied style changes the styles that it meets.
        let mut meets = BTreeMap::<StyleId, BTreeSet<StyleId>>::new();
        for (old, new) in pairs {
            meets.entry(new).or_default().insert(old);
        }
        let changes = meets
            .keys()
            .map(|style| {
                let format = self.runtime_workbook(source)?.loaded.cell_format(*style);
                let number_format = self.number_format_in(target, &format.number_format)?;
                let change: values::Change = match formats {
                    CopiedFormats::ExceptBorders => Box::new(move |old: &mut CellFormat| {
                        let mut new = CellFormat {
                            number_format: number_format.clone(),
                            ..format.clone()
                        };
                        std::mem::swap(&mut new.borders, &mut old.borders);
                        if matches!(new.fill, CellFill::Gradient { .. }) {
                            std::mem::swap(&mut new.fill, &mut old.fill);
                        }
                        *old = new;
                    }),
                    _ => Box::new(move |old| old.number_format = number_format.clone()),
                };
                Ok(change)
            })
            .collect::<OmResult<Vec<_>>>()?;
        let requests = meets
            .values()
            .zip(&changes)
            .map(|(styles, change)| StyleRequest {
                styles: styles.clone(),
                change: &**change,
            })
            .collect::<Vec<_>>();
        let derived = self
            .editable_workbook(target)?
            .loaded
            .derive_styles(&requests)?;
        Ok(meets
            .keys()
            .zip(derived)
            .flat_map(|(new, derived)| {
                derived
                    .into_iter()
                    .map(move |(old, style)| ((old, *new), style))
            })
            .collect())
    }

    /// A number format of one workbook as another one names it.
    fn number_format_in(
        &self,
        workbook: WorkbookHandle,
        format: &NumberFormat,
    ) -> OmResult<NumberFormat> {
        let styles = &self.runtime_workbook(workbook)?.loaded.support_parts;
        let is_taken = |number: &u64| {
            styles
                .styles_summary
                .as_ref()
                .is_some_and(|styles| styles.custom_num_fmts.contains_key(number))
        };
        Ok(match format {
            NumberFormat::BuiltIn(number) if is_taken(number) => NumberFormat::BuiltIn(0),
            format => format.clone(),
        })
    }
}
