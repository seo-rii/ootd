//! `Copy`, `Cut`, and `PasteSpecial` of ranges: which cells go where, and what of them.

use super::super::{
    EXCEL_MAX_COLUMN_INDEX, EXCEL_MAX_ROW_INDEX, ExcelRuntime, RuntimeClipboard, RuntimeObjectKind,
    XL_COPY, XL_CUT, XL_PASTE_ALL, XL_PASTE_ALL_EXCEPT_BORDERS,
    XL_PASTE_ALL_MERGING_CONDITIONAL_FORMATS, XL_PASTE_ALL_USING_SOURCE_THEME,
    XL_PASTE_COLUMN_WIDTHS, XL_PASTE_COMMENTS, XL_PASTE_FORMATS, XL_PASTE_FORMULAS,
    XL_PASTE_FORMULAS_AND_NUMBER_FORMATS, XL_PASTE_SPECIAL_OPERATION_ADD,
    XL_PASTE_SPECIAL_OPERATION_DIVIDE, XL_PASTE_SPECIAL_OPERATION_MULTIPLY,
    XL_PASTE_SPECIAL_OPERATION_NONE, XL_PASTE_SPECIAL_OPERATION_SUBTRACT, XL_PASTE_VALIDATION,
    XL_PASTE_VALUES, XL_PASTE_VALUES_AND_NUMBER_FORMATS, coerce_optional_bool_arg,
};
use super::arguments::argument;
use super::{CellPlace, CopiedCell, CopiedContent, CopiedFormats, CopiedRules, CopyRequest};
use excel_model::{CopyPath, WorksheetData};
use office_common::{
    CellValue, OmError, OmResult, OmValue, RangeSet, Rect, SheetId, WorkbookHandle,
};
use std::collections::{BTreeMap, BTreeSet};

/// What `PasteSpecial` takes over, and how.
#[derive(Debug, Clone, Copy)]
struct Paste {
    kind: i32,
    operation: i32,
    skips_blanks: bool,
    transpose: bool,
}

impl Paste {
    const ALL: Self = Self {
        kind: XL_PASTE_ALL,
        operation: XL_PASTE_SPECIAL_OPERATION_NONE,
        skips_blanks: false,
        transpose: false,
    };

    fn from_arguments(args: &[OmValue]) -> OmResult<Self> {
        if args.len() > 4 {
            return Err(OmError::invalid_argument(
                "Range.PasteSpecial accepts at most Paste, Operation, SkipBlanks, and Transpose arguments",
            ));
        }
        let kind = match argument(args, 0) {
            Some(value) => enumeration(value, "Paste", "XlPasteType")?,
            None => XL_PASTE_ALL,
        };
        if !matches!(
            kind,
            XL_PASTE_ALL
                | XL_PASTE_ALL_EXCEPT_BORDERS
                | XL_PASTE_ALL_MERGING_CONDITIONAL_FORMATS
                | XL_PASTE_ALL_USING_SOURCE_THEME
                | XL_PASTE_VALUES
                | XL_PASTE_FORMULAS
                | XL_PASTE_FORMATS
                | XL_PASTE_VALIDATION
                | XL_PASTE_COMMENTS
                | XL_PASTE_COLUMN_WIDTHS
                | XL_PASTE_VALUES_AND_NUMBER_FORMATS
                | XL_PASTE_FORMULAS_AND_NUMBER_FORMATS
        ) {
            return Err(OmError::unsupported(format!(
                "Range.PasteSpecial Paste {kind} is not implemented"
            )));
        }
        let operation = match argument(args, 1) {
            Some(value) => enumeration(value, "Operation", "XlPasteSpecialOperation")?,
            None => XL_PASTE_SPECIAL_OPERATION_NONE,
        };
        if !matches!(
            operation,
            XL_PASTE_SPECIAL_OPERATION_NONE
                | XL_PASTE_SPECIAL_OPERATION_ADD
                | XL_PASTE_SPECIAL_OPERATION_SUBTRACT
                | XL_PASTE_SPECIAL_OPERATION_MULTIPLY
                | XL_PASTE_SPECIAL_OPERATION_DIVIDE
        ) {
            return Err(OmError::unsupported(format!(
                "Range.PasteSpecial Operation {operation} is not implemented"
            )));
        }
        let flag = |index: usize, name: &str| match args.get(index) {
            Some(value) => {
                coerce_optional_bool_arg(value, false, &format!("Range.PasteSpecial {name}"))
            }
            None => Ok(false),
        };
        let paste = Self {
            kind,
            operation,
            skips_blanks: flag(2, "SkipBlanks")?,
            transpose: flag(3, "Transpose")?,
        };
        let calculates = operation != XL_PASTE_SPECIAL_OPERATION_NONE;
        let has_values = matches!(kind, XL_PASTE_VALUES | XL_PASTE_VALUES_AND_NUMBER_FORMATS);
        if calculates && !paste.is_all_like() && !has_values {
            return Err(OmError::unsupported(
                "Range.PasteSpecial Operation currently supports all-like, xlPasteValues, and xlPasteValuesAndNumberFormats paste types",
            ));
        }
        if kind == XL_PASTE_COLUMN_WIDTHS && paste.transpose {
            return Err(OmError::unsupported(
                "Range.PasteSpecial Paste xlPasteColumnWidths does not support Transpose",
            ));
        }
        Ok(paste)
    }

    fn is_all_like(self) -> bool {
        matches!(
            self.kind,
            XL_PASTE_ALL
                | XL_PASTE_ALL_EXCEPT_BORDERS
                | XL_PASTE_ALL_MERGING_CONDITIONAL_FORMATS
                | XL_PASTE_ALL_USING_SOURCE_THEME
        )
    }

    fn calculates(self) -> bool {
        self.operation != XL_PASTE_SPECIAL_OPERATION_NONE
    }

    /// Whether the cells themselves stay what they are.
    fn leaves_cells(self) -> bool {
        matches!(
            self.kind,
            XL_PASTE_VALIDATION | XL_PASTE_COMMENTS | XL_PASTE_COLUMN_WIDTHS
        )
    }

    fn content(self) -> CopiedContent {
        match self.kind {
            XL_PASTE_FORMATS => CopiedContent::Nothing,
            _ if self.leaves_cells() => CopiedContent::Nothing,
            XL_PASTE_FORMULAS | XL_PASTE_FORMULAS_AND_NUMBER_FORMATS => CopiedContent::Formulas,
            _ if self.is_all_like() && !self.calculates() => CopiedContent::Formulas,
            _ => CopiedContent::Values,
        }
    }

    fn formats(self) -> CopiedFormats {
        match self.kind {
            XL_PASTE_VALUES | XL_PASTE_FORMULAS | XL_PASTE_VALIDATION | XL_PASTE_COMMENTS => {
                CopiedFormats::Nothing
            }
            XL_PASTE_VALUES_AND_NUMBER_FORMATS | XL_PASTE_FORMULAS_AND_NUMBER_FORMATS => {
                CopiedFormats::Number
            }
            XL_PASTE_ALL_EXCEPT_BORDERS => CopiedFormats::ExceptBorders,
            _ => CopiedFormats::All,
        }
    }

    fn rules(self) -> CopiedRules {
        match self.kind {
            XL_PASTE_VALIDATION => CopiedRules::VALIDATIONS,
            XL_PASTE_FORMATS => CopiedRules::FORMATS,
            XL_PASTE_COMMENTS => CopiedRules::NOTES,
            _ if self.is_all_like() => CopiedRules::ALL,
            _ => CopiedRules::NONE,
        }
    }

    /// Whether the source has nothing for a cell of the destination.
    fn is_blank(self, cell: &CopiedCell) -> bool {
        cell.source.as_ref().is_none_or(|source| {
            let has_style = source.style_id.is_some();
            let has_content = source.value != CellValue::Blank || source.formula.is_some();
            match self.kind {
                XL_PASTE_FORMATS => !has_style,
                _ if self.is_all_like() => !has_style && !has_content,
                _ => !has_content,
            }
        })
    }
}

/// The cells that are copied or cut.
struct Source {
    workbook: WorkbookHandle,
    sheet_id: SheetId,
    rects: Vec<Rect>,
    cuts: bool,
}

/// Rows or columns that follow each other, by their first and last.
type Span = (u32, u32);

fn enumeration(value: &OmValue, name: &str, kind: &str) -> OmResult<i32> {
    match value {
        OmValue::Number(number)
            if number.fract() == 0.0
                && (f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(number) =>
        {
            Ok(*number as i32)
        }
        OmValue::Number(_) => Err(OmError::invalid_argument(format!(
            "Range.PasteSpecial {name} expects an integral {kind} value"
        ))),
        _ => Err(OmError::type_mismatch(format!(
            "Range.PasteSpecial {name} expects a numeric {kind} value when provided"
        ))),
    }
}

/// The rows and columns of several ranges, if the ranges make one rectangle once the rows and
/// columns between them are left out.
fn lines(rects: &[Rect]) -> Option<(Vec<Span>, Vec<Span>)> {
    let rows = rects.iter().map(|rect| (rect.row_first, rect.row_last));
    let columns = rects.iter().map(|rect| (rect.col_first, rect.col_last));
    let rows = rows.collect::<BTreeSet<_>>();
    let columns = columns.collect::<BTreeSet<_>>();
    let cells = rects.iter().map(|rect| (rect.row_first, rect.col_first));
    let cells = cells.collect::<BTreeSet<_>>();
    if rects.len() != rows.len() * columns.len() || cells.len() != rects.len() {
        return None;
    }
    let [rows, columns] = [rows, columns].map(|spans| spans.into_iter().collect::<Vec<_>>());
    let is_apart = |spans: &[Span]| spans.windows(2).all(|pair| pair[0].1 < pair[1].0);
    (is_apart(&rows) && is_apart(&columns)).then_some((rows, columns))
}

/// The rows without those that a filter hides, which a copy leaves out. Rows that are all hidden
/// are copied as they are.
fn shown_rows(worksheet: &WorksheetData, rows: Vec<Span>) -> Vec<Span> {
    let shown = rows
        .iter()
        .flat_map(|(first, last)| worksheet.rows_that_filters_show(*first, *last))
        .collect::<Vec<_>>();
    if shown.is_empty() { rows } else { shown }
}

/// The smallest range that holds others.
fn hull(rects: &[Rect]) -> Rect {
    let mut hull = rects[0];
    for rect in rects {
        hull.row_first = hull.row_first.min(rect.row_first);
        hull.row_last = hull.row_last.max(rect.row_last);
        hull.col_first = hull.col_first.min(rect.col_first);
        hull.col_last = hull.col_last.max(rect.col_last);
    }
    hull
}

/// The cells that a block fills when it is pasted into a range: once from the first cell on, or
/// as many times as fit when the range is a multiple of the block.
fn filled_rect(
    label: &str,
    (height, width): (u32, u32),
    range: Rect,
    repeats: bool,
) -> OmResult<Rect> {
    let size = |given: u32, block: u32| match given {
        1 => Some(block),
        given if given == block || (repeats && given % block == 0) => Some(given),
        _ => None,
    };
    let is_one_cell = range.height() == 1 && range.width() == 1;
    let is_as_large = (range.height(), range.width()) == (height, width);
    let sizes = size(range.height(), height).zip(size(range.width(), width));
    let (height, width) = match sizes {
        Some(sizes) if repeats || is_one_cell || is_as_large => sizes,
        None if repeats => (height, width),
        _ => {
            return Err(OmError::invalid_argument(format!(
                "{label} must be a single cell or match the source range size"
            )));
        }
    };
    let overflows =
        |lines: &str| OmError::invalid_argument(format!("{label} overflows worksheet {lines}"));
    let last = |first: u32, size: u32, limit: u32| {
        let last = first.checked_add(size - 1);
        last.filter(|last| *last <= limit)
    };
    Ok(Rect {
        row_first: range.row_first,
        row_last: last(range.row_first, height, EXCEL_MAX_ROW_INDEX)
            .ok_or_else(|| overflows("rows"))?,
        col_first: range.col_first,
        col_last: last(range.col_first, width, EXCEL_MAX_COLUMN_INDEX)
            .ok_or_else(|| overflows("columns"))?,
    })
}

fn paste_operation_result(
    operation: i32,
    destination: &CellValue,
    source: &CellValue,
) -> OmResult<CellValue> {
    let number = |value: &CellValue, place: &str| match value {
        CellValue::Number(number) => Ok(*number),
        _ => Err(OmError::type_mismatch(format!(
            "Range.PasteSpecial Operation requires numeric {place} values"
        ))),
    };
    let destination = number(destination, "destination")?;
    let source = number(source, "source")?;
    let result = match operation {
        XL_PASTE_SPECIAL_OPERATION_ADD => destination + source,
        XL_PASTE_SPECIAL_OPERATION_SUBTRACT => destination - source,
        XL_PASTE_SPECIAL_OPERATION_MULTIPLY => destination * source,
        _ if source == 0.0 => {
            return Err(OmError::invalid_argument(
                "Range.PasteSpecial Operation cannot divide by zero",
            ));
        }
        _ => destination / source,
    };
    CellValue::try_number(result).map_err(|_| {
        OmError::invalid_argument("Range.PasteSpecial Operation result must be finite")
    })
}

impl ExcelRuntime {
    /// `Copy` and `Cut` of a range: to a destination, or for a later paste.
    pub(crate) fn copy_or_cut_range(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let cuts = member == "Cut";
        if args.len() > 1 {
            return Err(OmError::invalid_argument(format!(
                "Range.{member} accepts at most one Destination argument"
            )));
        }
        let destination = match argument(args, 0) {
            Some(OmValue::Object(destination)) => *destination,
            Some(_) => {
                return Err(OmError::type_mismatch(format!(
                    "Range.{member} Destination expects a Range object"
                )));
            }
            None => {
                let mode = if cuts { XL_CUT } else { XL_COPY };
                self.cut_copy_mode = Some(mode);
                self.clipboard = Some(RuntimeClipboard {
                    mode,
                    workbook,
                    range: range.clone(),
                });
                return Ok(OmValue::Empty);
            }
        };
        let RuntimeObjectKind::Range {
            workbook: target_workbook,
            range: target_range,
            ..
        } = self.runtime_object(destination)?
        else {
            return Err(OmError::type_mismatch(format!(
                "Range.{member} Destination expects a Range object"
            )));
        };
        let (sheet_id, rects) = Self::range_set_single_sheet_rects(range)?;
        let source = Source {
            workbook,
            sheet_id,
            rects,
            cuts,
        };
        let (target_sheet, targets) = Self::range_set_single_sheet_rects(&target_range)?;
        let label = format!("Range.{member} Destination");
        self.transfer(
            &label,
            source,
            Paste::ALL,
            target_workbook,
            target_sheet,
            &targets,
        )?;
        self.cut_copy_mode = None;
        self.clipboard = None;
        self.find_state = None;
        Ok(OmValue::Empty)
    }

    /// `Range.PasteSpecial`. What was copied can be pasted again, and what was cut cannot.
    pub(crate) fn paste_special_range(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let paste = Paste::from_arguments(args)?;
        let clipboard = self.clipboard.clone().ok_or_else(|| {
            OmError::invalid_state("Range.PasteSpecial requires an active copy or cut range")
        })?;
        if !matches!(clipboard.mode, XL_COPY | XL_CUT) {
            return Err(OmError::invalid_state(
                "Range.PasteSpecial clipboard mode is invalid",
            ));
        }
        let cuts = clipboard.mode == XL_CUT;
        if cuts && paste.leaves_cells() {
            return Err(OmError::unsupported(
                "Range.PasteSpecial Paste xlPasteValidation, xlPasteComments, and xlPasteColumnWidths need copied cells",
            ));
        }
        let (sheet_id, rects) = Self::range_set_single_sheet_rects(&clipboard.range)?;
        let source = Source {
            workbook: clipboard.workbook,
            sheet_id,
            rects,
            cuts,
        };
        let (target_sheet, targets) = Self::range_set_single_sheet_rects(range)?;
        let label = "Range.PasteSpecial destination";
        self.transfer(label, source, paste, workbook, target_sheet, &targets)?;
        if cuts {
            self.cut_copy_mode = None;
            self.clipboard = None;
        }
        self.find_state = None;
        Ok(OmValue::Empty)
    }

    /// Copies or cuts cells to one or several places. Either all of them get the cells, or none.
    fn transfer(
        &mut self,
        label: &str,
        source: Source,
        paste: Paste,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        targets: &[Rect],
    ) -> OmResult<()> {
        if self.runtime_workbook(workbook)?.read_only
            || (source.cuts && self.runtime_workbook(source.workbook)?.read_only)
        {
            return Err(OmError::invalid_state("cannot modify a read-only workbook"));
        }
        if source.cuts && source.rects.len() > 1 {
            return Err(OmError::invalid_argument(
                "Range.Cut cannot be used on several areas",
            ));
        }
        if targets.len() > 1 && (source.cuts || source.rects.len() > 1) {
            return Err(OmError::invalid_argument(format!(
                "{label} can only have several areas when one area is copied"
            )));
        }
        let (rows, columns) = lines(&source.rects).ok_or_else(|| {
            OmError::invalid_argument(
                "areas that do not have the same rows or columns cannot be copied together",
            )
        })?;
        let rows = if source.cuts {
            rows
        } else {
            let source_sheet = self
                .runtime_workbook(source.workbook)?
                .worksheet(source.sheet_id)?;
            shown_rows(source_sheet, rows)
        };
        let from = CellPlace {
            workbook: source.workbook,
            sheet_id: source.sheet_id,
            rect: hull(&source.rects),
        };
        let count = |spans: &[Span]| spans.iter().map(|(first, last)| last - first + 1).sum();
        let (height, width): (u32, u32) = (count(&rows), count(&columns));

        if paste.kind == XL_PASTE_COLUMN_WIDTHS {
            let row = [(from.rect.row_first, from.rect.row_first)];
            let mut paths = Vec::new();
            for target in targets {
                let target = Rect {
                    row_last: target.row_first,
                    ..*target
                };
                let target = filled_rect(label, (1, width), target, true)?;
                paths.push(CopyPath::new(&row, &columns, target, false));
            }
            return self.paste_column_widths(from, (workbook, sheet_id), &paths);
        }

        let block = if paste.transpose {
            (width, height)
        } else {
            (height, width)
        };
        let mut copies = Vec::new();
        for target in targets {
            let target = filled_rect(label, block, *target, !source.cuts)?;
            let copy = self.plan_copy(CopyRequest {
                source: from,
                target: CellPlace {
                    workbook,
                    sheet_id,
                    rect: target,
                },
                path: CopyPath::new(&rows, &columns, target, paste.transpose),
                skips_blanks: paste.skips_blanks,
                content: paste.content(),
                formats: paste.formats(),
                rules: paste.rules(),
                cuts: source.cuts,
                follows: source.cuts
                    && paste.is_all_like()
                    && !paste.calculates()
                    && !paste.skips_blanks
                    && !paste.transpose,
            })?;
            let mut contents = BTreeMap::new();
            for cell in copy.cells.iter().filter(|_| !paste.leaves_cells()) {
                if copy.arrays.awaiting.contains(&cell.key) {
                    contents.insert(cell.key, (CellValue::Blank, None));
                    continue;
                }
                let is_result = copy.arrays.results.contains(&cell.key);
                if paste.skips_blanks && !is_result && paste.is_blank(cell) {
                    continue;
                }
                let (value, formula) = if source.cuts {
                    cell.content()
                } else {
                    cell.moved_content(paste.transpose)
                };
                let (old_value, old_formula) = cell.existing_content();
                let content = match paste.content() {
                    CopiedContent::Nothing => (old_value, old_formula),
                    CopiedContent::Formulas => (value, formula),
                    CopiedContent::Values if paste.calculates() => {
                        let result = paste_operation_result(paste.operation, &old_value, &value)?;
                        (result, None)
                    }
                    CopiedContent::Values => (value, None),
                };
                contents.insert(cell.key, content);
            }
            copies.push((copy, contents));
        }
        if copies.len() == 1 {
            let (copy, contents) = copies.remove(0);
            return self.place_copy(copy, contents);
        }
        self.in_one_edit(workbook, |runtime| {
            for (copy, contents) in copies {
                runtime.place_copy(copy, contents)?;
            }
            Ok(())
        })
    }
}
