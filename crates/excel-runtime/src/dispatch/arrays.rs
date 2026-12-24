//! `Range.FormulaArray`, `HasArray`, and `CurrentArray` for `Ctrl+Shift+Enter` arrays, and
//! `HasSpill`, `SpillParent`, and `SpillingToRange` for the results of dynamic array formulas.

use super::super::{ExcelRuntime, RangeProjection};
use super::arguments::no_arguments;
use excel_model::{ArrayFormula, ArrayKind, FormulaGroupKind, WorksheetData};
use office_common::r1c1::{convert_formula_a1_to_r1c1, convert_formula_r1c1_to_a1};
use office_common::{
    FormulaSource, OmError, OmResult, OmValue, RangeSet, Rect, SheetId, WorkbookHandle,
};
use regex::Regex;
use std::sync::LazyLock;

/// The members of `Range` that are about arrays.
pub(crate) const RANGE_ARRAY_MEMBERS: [&str; 6] = [
    "FormulaArray",
    "HasArray",
    "CurrentArray",
    "HasSpill",
    "SpillParent",
    "SpillingToRange",
];

/// The most characters that `Range.FormulaArray` takes, counted in the R1C1 style.
const MAX_FORMULA_CHARACTERS: usize = 255;

/// Whether all cells of a range have something, or none of them, or neither.
fn shared(range: Rect, has: impl Fn((u32, u32)) -> bool) -> Option<bool> {
    let first = has((range.row_first, range.col_first));
    let mut cells = (range.row_first..=range.row_last)
        .flat_map(|row| (range.col_first..=range.col_last).map(move |col| (row, col)));
    cells.all(|cell| has(cell) == first).then_some(first)
}

fn one_area(range: &RangeSet, member: &str) -> OmResult<(SheetId, Rect)> {
    if range.areas().len() != 1 {
        return Err(OmError::unsupported(format!(
            "Range.{member} is only supported for one area"
        )));
    }
    ExcelRuntime::range_set_first_area(range)
}

/// The part of a formula that has references: everything but text and quoted sheet names.
fn without_quotes(formula: &str) -> String {
    let mut quote = None;
    let outside = formula.chars().filter(|character| match quote {
        Some(open) => {
            if *character == open {
                quote = None;
            }
            false
        }
        None => {
            if matches!(character, '"' | '\'') {
                quote = Some(*character);
            }
            quote.is_none()
        }
    });
    outside.collect()
}

/// Whether a formula has references in the R1C1 style that would mean nothing in the A1 style.
fn is_r1c1(formula: &str) -> bool {
    static REFERENCE: LazyLock<Regex> = LazyLock::new(|| {
        let line = r"(\d+|\[-?\d+\])";
        let pattern = format!(r"(?i)(^|[^\w.\\])(R{line}C{line}?|RC\[-?\d+\])($|[^\w.(])");
        Regex::new(&pattern).expect("the pattern of R1C1 references is valid")
    });
    REFERENCE.is_match(&without_quotes(formula))
}

/// The text of a formula in the A1 style.
fn a1_text(formula: &FormulaSource, (row, col): (u32, u32)) -> String {
    if formula.is_r1c1 {
        convert_formula_r1c1_to_a1(&formula.text, row, col)
    } else {
        formula.text.clone()
    }
}

/// The `Ctrl+Shift+Enter` arrays that have cells in a range, each with the cell of its formula.
pub(super) fn fixed_arrays(worksheet: &WorksheetData, range: Rect) -> Vec<((u32, u32), Rect)> {
    let arrays = worksheet.formula_groups.iter().filter(|(_, group)| {
        group.kind == FormulaGroupKind::LegacyArray && group.range.overlaps(&range)
    });
    arrays
        .map(|(anchor, group)| (*anchor, group.range))
        .collect()
}

/// The formula of a cell, and the cell that its relative references are seen from. All cells of a
/// `Ctrl+Shift+Enter` array have the formula of the first one.
pub(super) fn formula_of<'a>(
    worksheet: &'a WorksheetData,
    arrays: &[((u32, u32), Rect)],
    key: (u32, u32),
) -> Option<(&'a FormulaSource, (u32, u32))> {
    let own = |key| worksheet.cells.get(&key)?.formula.as_ref();
    if let Some(formula) = own(key) {
        return Some((formula, key));
    }
    let array = arrays
        .iter()
        .find(|(_, range)| range.contains(key.0, key.1));
    array.and_then(|(anchor, _)| Some((own(*anchor)?, *anchor)))
}

/// The range that the results of the dynamic array formula of a cell, or beside it, fill.
fn spill_of(worksheet: &WorksheetData, key: (u32, u32)) -> Option<((u32, u32), Rect)> {
    match worksheet.array_formula_of(key)? {
        ArrayFormula {
            anchor,
            kind: ArrayKind::Dynamic(Some(range)),
        } if range.height() > 1 || range.width() > 1 => Some((anchor, range)),
        _ => None,
    }
}

impl ExcelRuntime {
    pub(crate) fn dispatch_get_range_array(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        no_arguments(&format!("Range.{member}"), args)?;
        let (sheet_id, rect) = one_area(range, member)?;
        let first = (rect.row_first, rect.col_first);
        let worksheet = self.runtime_workbook(workbook)?.worksheet(sheet_id)?;
        let arrays = fixed_arrays(worksheet, rect);
        // Whether `HasArray` counts dynamic arrays is not documented.
        let has_dynamic = (worksheet.dynamic_array_formulas.iter())
            .any(|(row, col)| rect.contains(*row, *col))
            || (worksheet.spill_ranges.values()).any(|spill| spill.overlaps(&rect));
        if has_dynamic && matches!(member, "FormulaArray" | "HasArray" | "CurrentArray") {
            return Err(OmError::unsupported(format!(
                "Range.{member} is not supported for dynamic array formulas; Range.HasSpill, Range.SpillParent, and Range.SpillingToRange are"
            )));
        }
        let fixed = |(row, col)| {
            let mut arrays = arrays.iter();
            arrays.find(|(_, range)| range.contains(row, col)).copied()
        };
        let answer = |shared: Option<bool>| shared.map_or(OmValue::Null, OmValue::Bool);
        let cells = match member {
            "HasArray" => return Ok(answer(shared(rect, |key| fixed(key).is_some()))),
            "HasSpill" => {
                let spills = (worksheet.spill_ranges.values())
                    .filter(|spill| spill.overlaps(&rect))
                    .filter(|spill| spill.height() > 1 || spill.width() > 1)
                    .collect::<Vec<_>>();
                let is_spilled = |(row, col)| spills.iter().any(|spill| spill.contains(row, col));
                return Ok(answer(shared(rect, is_spilled)));
            }
            "FormulaArray" => {
                let array =
                    fixed(first).filter(|(_, range)| range.contains(rect.row_last, rect.col_last));
                let formula = array.and_then(|(anchor, _)| formula_of(worksheet, &arrays, anchor));
                return Ok(formula.map_or(OmValue::Null, |(formula, anchor)| {
                    OmValue::Text(format!("={}", a1_text(formula, anchor)))
                }));
            }
            "CurrentArray" => {
                let (_, range) = fixed(first).ok_or_else(|| {
                    OmError::invalid_state("Range.CurrentArray expects a cell of an array")
                })?;
                range
            }
            _ => {
                if rect.height() > 1 || rect.width() > 1 {
                    return Err(OmError::unsupported(format!(
                        "Range.{member} is only supported for one cell"
                    )));
                }
                let (anchor, spill) = spill_of(worksheet, first).ok_or_else(|| {
                    OmError::invalid_state(format!(
                        "Range.{member} expects a cell that a formula spills to"
                    ))
                })?;
                if member == "SpillParent" {
                    Rect::single_cell(anchor.0, anchor.1)
                } else if anchor == first {
                    spill
                } else {
                    return Err(OmError::invalid_state(
                        "Range.SpillingToRange expects the cell that has the formula",
                    ));
                }
            }
        };
        let handle =
            self.register_projected_range_handle(workbook, sheet_id, cells, RangeProjection::Cells);
        Ok(OmValue::Object(handle.0))
    }

    /// Enters an array formula for a range. The other members can only be read.
    pub(crate) fn dispatch_set_range_array(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        no_arguments(&format!("Range.{member}"), args)?;
        if member != "FormulaArray" {
            return Err(OmError::unsupported(format!(
                "Range.{member} is not writable"
            )));
        }
        let (sheet_id, rect) = one_area(range, member)?;
        let text = match value {
            OmValue::Text(text) => text.strip_prefix('=').filter(|text| !text.is_empty()),
            _ => None,
        };
        let text = text.ok_or_else(|| {
            OmError::unsupported("Range.FormulaArray is only supported for a formula")
        })?;
        let anchor = (rect.row_first, rect.col_first);
        let (a1, r1c1) = if is_r1c1(text) {
            let a1 = convert_formula_r1c1_to_a1(text, anchor.0, anchor.1);
            (a1, text.to_string())
        } else {
            let r1c1 = convert_formula_a1_to_r1c1(text, anchor.0, anchor.1);
            (text.to_string(), r1c1)
        };
        if r1c1.chars().count() + 1 > MAX_FORMULA_CHARACTERS {
            return Err(OmError::invalid_argument(format!(
                "Range.FormulaArray takes at most {MAX_FORMULA_CHARACTERS} characters"
            )));
        }
        let runtime = self.editable_workbook(workbook)?;
        let formula = FormulaSource {
            text: a1,
            is_r1c1: false,
        };
        runtime.loaded.state.enter_array(sheet_id, rect, formula)?;
        runtime.mark_semantic_dirty();
        self.refit_written_rows(workbook, sheet_id, rect)
    }
}
