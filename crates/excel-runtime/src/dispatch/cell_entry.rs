//! `Range.Value`, `Range.Formula`, and their relatives: what cells hold after a program writes to
//! them, which is what Excel makes of text that is typed there.

use super::super::calc::{CalcContext, CellFormats, EnteredValue, entered_value};
use super::super::{ExcelRuntime, RuntimeLocale, find_cell_value_text};
use excel_model::{EnteredCell, FormulaGroupKind, WorksheetData, ranges_of_cells};
use excel_xlsx::{CellFormat, LoadedXlsxWorkbook, NumberFormat, StyleRequest};
use office_common::{
    CellError, CellValue, FormulaSource, OmArray, OmError, OmResult, OmValue, RangeRef, Rect,
    SheetId, SheetScope, StyleId, WorkbookHandle,
};
use std::collections::{BTreeMap, BTreeSet, HashMap};

/// The most cells that one assignment writes.
const MAX_ENTERED_CELLS: u64 = 1 << 22;

/// How a member of `Range` writes formulas.
#[derive(Debug, Clone, Copy)]
struct Notation {
    is_r1c1: bool,
    is_dynamic_array: bool,
    is_local: bool,
}

impl Notation {
    fn of(member: &str) -> Self {
        Self {
            is_r1c1: member.contains("R1C1"),
            is_dynamic_array: member.starts_with("Formula2"),
            is_local: member.ends_with("Local"),
        }
    }
}

/// What the format of a cell does to text that is written there.
#[derive(Debug, Clone, Copy)]
struct Destination {
    has_number_format: bool,
    keeps_text: bool,
    quote_prefix: bool,
}

/// What an entry changes about the format of its cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Default)]
struct FormatChange {
    number_format: Option<&'static str>,
    quote_prefix: Option<bool>,
}

/// The value of an array for a cell of a larger or smaller range. A single row or column repeats,
/// and cells past any other array are `#N/A`.
fn value_at(values: &OmArray, row: usize, col: usize) -> OmValue {
    let row = if values.rows == 1 { 0 } else { row };
    let col = if values.cols == 1 { 0 } else { col };
    if row >= values.rows || col >= values.cols {
        return OmValue::Error(CellError::NA);
    }
    values.values[row * values.cols + col].clone()
}

/// The cells that an assignment writes, and what it changes about their formats.
struct Entries<'a> {
    worksheet: &'a WorksheetData,
    workbook: &'a LoadedXlsxWorkbook,
    context: CalcContext,
    formats: CellFormats<'a>,
    locale: RuntimeLocale,
    destinations: HashMap<StyleId, Destination>,
    /// The last text that was read, because a value is often written to many cells.
    last: Option<(String, EnteredValue)>,
    cells: Vec<EnteredCell>,
    changes: FormatChanges,
}

type FormatChanges = BTreeMap<FormatChange, BTreeSet<(u32, u32)>>;

impl<'a> Entries<'a> {
    fn new(
        runtime: &'a ExcelRuntime,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        locale: RuntimeLocale,
    ) -> OmResult<Self> {
        let context = runtime.calc_context(workbook)?;
        let runtime_workbook = runtime.runtime_workbook(workbook)?;
        Ok(Self {
            worksheet: runtime_workbook.worksheet(sheet_id)?,
            workbook: &runtime_workbook.loaded,
            context,
            formats: CellFormats::new(
                (runtime_workbook.loaded.support_parts.styles_summary).as_ref(),
                runtime.calc_context(workbook)?,
            ),
            locale,
            destinations: HashMap::new(),
            last: None,
            cells: Vec::new(),
            changes: FormatChanges::new(),
        })
    }

    fn destination(&mut self, key: (u32, u32)) -> Destination {
        let style = self.worksheet.effective_style(key);
        let (formats, workbook) = (&self.formats, self.workbook);
        *self.destinations.entry(style).or_insert_with(|| {
            let format = formats.style_number_format(style);
            Destination {
                has_number_format: !format.eq_ignore_ascii_case("General"),
                keeps_text: format == "@",
                quote_prefix: workbook.cell_format(style).quote_prefix,
            }
        })
    }

    /// Enters a value. Text with an equals sign is the formula that `formula` makes of the rest.
    fn enter(
        &mut self,
        key: (u32, u32),
        entry: OmValue,
        formula: impl FnOnce(&str) -> (FormulaSource, bool),
    ) -> OmResult<()> {
        let destination = self.destination(key);
        let mut cell = EnteredCell::value(key.0, key.1, CellValue::Blank);
        let mut change = FormatChange::default();
        let mut has_prefix = false;
        match entry {
            OmValue::Text(text) if text.is_empty() => {}
            OmValue::Text(text) if text.starts_with('\'') => {
                has_prefix = true;
                cell.value = CellValue::Text(text[1..].to_string());
            }
            OmValue::Text(text) if destination.keeps_text => cell.value = CellValue::Text(text),
            OmValue::Text(text) if text.len() > 1 && text.starts_with('=') => {
                let (formula, is_dynamic_array) = formula(&text[1..]);
                cell.formula = Some(formula);
                cell.is_dynamic_array = is_dynamic_array;
            }
            OmValue::Text(text) if self.worksheet.is_table_header(key.0, key.1) => {
                cell.value = CellValue::Text(text);
            }
            OmValue::Text(text) => {
                let known = self.last.take().filter(|(known, _)| *known == text);
                let (text, entered) = known.unwrap_or_else(|| {
                    let entered = entered_value(&text, &self.context, self.locale);
                    (text, entered)
                });
                cell.value = entered.value.clone();
                if !destination.has_number_format {
                    change.number_format = entered.number_format;
                }
                self.last = Some((text, entered));
            }
            other => cell.value = CellValue::try_from(other)?,
        }
        if has_prefix != destination.quote_prefix {
            change.quote_prefix = Some(has_prefix);
        }
        if change != FormatChange::default() {
            self.changes.entry(change).or_default().insert(key);
        }
        self.cells.push(cell);
        Ok(())
    }
}

impl ExcelRuntime {
    /// Writes a value, or an array of values, into every area of a range.
    pub(crate) fn enter_values(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeRef,
        member: &str,
        value: &OmValue,
    ) -> OmResult<()> {
        let notation = Notation::of(member);
        let (SheetScope::Single(sheet_id), Some(first)) =
            (range.scope.clone(), range.areas.first())
        else {
            return Err(OmError::unsupported(
                "values are written to cells of one worksheet",
            ));
        };
        let mut count = 0_u64;
        for area in &range.areas {
            count = count.saturating_add(area.checked_cell_count()?);
        }
        self.editable_workbook(workbook)?;
        // Macros are written with the conventions of the United States.
        let locale = if notation.is_local {
            self.environment.locale
        } else {
            RuntimeLocale::default()
        };
        let mut entries = Entries::new(self, workbook, sheet_id, locale)?;
        let is_empty = matches!(value, OmValue::Empty)
            || matches!(value, OmValue::Text(text) if text.is_empty());
        if count <= MAX_ENTERED_CELLS {
            entries.cells.reserve(count as usize);
        } else if !is_empty {
            return Err(OmError::unsupported(format!(
                "Range.{member} would write {count} cells, more than the {MAX_ENTERED_CELLS} that one assignment may write"
            )));
        }
        for area in &range.areas {
            // A large range gets empty where it has cells.
            let stored = (count > MAX_ENTERED_CELLS).then(|| {
                let stored = entries.worksheet.stored_cells(*area).into_iter();
                stored.map(|(key, _)| key).collect::<Vec<_>>()
            });
            let every = (area.row_first..=area.row_last)
                .flat_map(|row| (area.col_first..=area.col_last).map(move |col| (row, col)))
                .take(if stored.is_some() { 0 } else { usize::MAX });
            for (row, col) in stored.into_iter().flatten().chain(every) {
                let entry = match value {
                    OmValue::Array(values) => value_at(
                        values,
                        (row - area.row_first) as usize,
                        (col - area.col_first) as usize,
                    ),
                    value => value.clone(),
                };
                entries.enter((row, col), entry, |text| {
                    let formula = FormulaSource {
                        text: text.to_string(),
                        is_r1c1: notation.is_r1c1,
                    };
                    // One formula for several cells is relative to the first of them.
                    let formula = if matches!(value, OmValue::Array(_)) {
                        formula
                    } else {
                        formula.copied((first.row_first, first.col_first), (row, col))
                    };
                    (formula, notation.is_dynamic_array)
                })?;
            }
        }
        let Entries { cells, changes, .. } = entries;
        self.write_entries(workbook, sheet_id, cells, &changes)?;
        for area in &range.areas {
            self.refit_written_rows(workbook, sheet_id, *area)?;
        }
        Ok(())
    }

    /// Changes the text of cells, as it stands in the formula bar, and enters the new text there.
    /// Returns whether a cell changed.
    pub(crate) fn replace_texts(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        areas: &[Rect],
        with_empty_cells: bool,
        replaced: impl Fn(&str) -> Option<String>,
    ) -> OmResult<bool> {
        self.editable_workbook(workbook)?;
        let mut entries = Entries::new(self, workbook, sheet_id, self.environment.locale)?;
        let worksheet = entries.worksheet;
        let single_arrays = worksheet.formula_groups.iter().filter(|(_, group)| {
            group.kind == FormulaGroupKind::LegacyArray
                && group.range.height() == 1
                && group.range.width() == 1
        });
        let single_arrays = single_arrays
            .map(|(anchor, _)| *anchor)
            .collect::<BTreeSet<_>>();
        let mut keys = BTreeSet::new();
        for area in areas {
            if with_empty_cells {
                if area.checked_cell_count()? > MAX_ENTERED_CELLS {
                    return Err(OmError::unsupported(format!(
                        "Range.Replace fills at most {MAX_ENTERED_CELLS} empty cells"
                    )));
                }
                for row in area.row_first..=area.row_last {
                    keys.extend((area.col_first..=area.col_last).map(|col| (row, col)));
                }
            } else {
                let stored = worksheet.stored_cells(*area).into_iter();
                keys.extend(stored.map(|(key, _)| key));
            }
        }
        for key in keys {
            let cell = worksheet.cells.get(&key);
            let formula = cell.and_then(|cell| cell.formula.as_ref());
            let old = match (cell, formula) {
                (_, Some(formula)) => format!("={}", formula.text),
                (Some(cell), None) => find_cell_value_text(&cell.value),
                (None, None) => String::new(),
            };
            let Some(mut new) = replaced(&old).filter(|new| *new != old) else {
                continue;
            };
            if entries.destination(key).quote_prefix && !new.is_empty() {
                new.insert(0, '\'');
            }
            let source = |text: &str| {
                let formula_source = FormulaSource {
                    text: text.to_string(),
                    is_r1c1: formula.is_some_and(|formula| formula.is_r1c1),
                };
                let is_dynamic_array = worksheet.dynamic_array_formulas.contains(&key);
                (formula_source, is_dynamic_array)
            };
            entries.enter(key, OmValue::Text(new), source)?;
        }
        let Entries { cells, changes, .. } = entries;
        // `{=…}` stays what it is when its text changes.
        let kept = cells
            .iter()
            .filter(|cell| cell.formula.is_some())
            .map(|cell| (cell.row, cell.col))
            .filter(|key| single_arrays.contains(key))
            .collect::<Vec<_>>();
        let changed = self.write_entries(workbook, sheet_id, cells, &changes)?;
        let state = &mut self.editable_workbook(workbook)?.loaded.state;
        state
            .worksheet_data_for_sheet_mut(sheet_id)?
            .make_single_cell_arrays(&kept);
        Ok(changed)
    }

    /// Writes the cells, and then changes the formats of some of them.
    fn write_entries(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        cells: Vec<EnteredCell>,
        changes: &FormatChanges,
    ) -> OmResult<bool> {
        type Change = Box<dyn Fn(&mut CellFormat)>;
        let formats = CellFormats::new(
            self.runtime_workbook(workbook)?
                .loaded
                .support_parts
                .styles_summary
                .as_ref(),
            self.calc_context(workbook)?,
        );
        let changes = changes
            .iter()
            .map(|(change, cells)| {
                let number_format: Option<NumberFormat> = change
                    .number_format
                    .and_then(|code| formats.number_format_of(code));
                let quote_prefix = change.quote_prefix;
                let apply: Change = Box::new(move |format| {
                    if let Some(number_format) = &number_format {
                        format.number_format = number_format.clone();
                    }
                    format.quote_prefix = quote_prefix.unwrap_or(format.quote_prefix);
                });
                (apply, ranges_of_cells(cells.iter().copied()))
            })
            .collect::<Vec<(Change, Vec<Rect>)>>();
        let runtime = self.editable_workbook(workbook)?;
        let worksheet = runtime.worksheet(sheet_id)?;
        let mut requests = Vec::with_capacity(changes.len());
        for (change, areas) in &changes {
            let mut styles = BTreeSet::new();
            for area in areas {
                worksheet.ensure_restyle_fits(*area)?;
                styles.extend(worksheet.styles_in(*area));
            }
            requests.push(StyleRequest {
                styles,
                change: &**change,
            });
        }
        let styles = runtime.loaded.derive_styles(&requests)?;
        let mut changed = runtime.loaded.state.enter_cells(sheet_id, cells)?;
        let worksheet = runtime
            .loaded
            .state
            .worksheet_data_for_sheet_mut(sheet_id)?;
        for ((_, areas), styles) in changes.iter().zip(&styles) {
            for area in areas {
                changed |= worksheet.restyle(*area, styles)?;
            }
        }
        if changed {
            runtime.mark_semantic_dirty();
        }
        Ok(changed)
    }
}
