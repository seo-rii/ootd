//! Row heights, column widths, and hidden rows and columns.

use super::super::super::{
    EXCEL_MAX_COLUMN_INDEX, EXCEL_MAX_ROW_INDEX, ExcelRuntime, RangeProjection,
};
use super::super::arguments::{bool_arg, number_arg, refused};
use super::{Areas, CellPlace, RuntimeWorkbook, shared};
use excel_model::{ColumnLayout, CopyPath, DEFAULT_STYLE};
use excel_xlsx::DEFAULT_ROW_HEIGHT;
use office_common::{OmResult, OmValue, Rect, SheetId, WorkbookHandle};

const MAX_ROW_HEIGHT: f64 = 409.5;
/// A row is a whole number of pixels high at 96 pixels an inch.
const PIXEL_HEIGHT: f64 = 0.75;
const MAX_COLUMN_WIDTH: f64 = 255.0;
/// The pixels beside the text of a column.
const COLUMN_PADDING: f64 = 5.0;
/// The characters that a column holds where nothing says how wide it is.
const DEFAULT_COLUMN_CHARACTERS: f64 = 8.0;

/// The width of a digit of the workbook's default font in pixels, which column widths count in.
/// This reads no font file, so it knows the fonts that Excel starts workbooks with, and takes
/// others to be as wide as Calibri.
fn digit_width(font: Option<&str>, size: f64) -> f64 {
    let em = match font.unwrap_or_default() {
        "Arial" | "Helvetica" | "Liberation Sans" => 0.556,
        "Tahoma"
        | "Segoe UI"
        | "Malgun Gothic"
        | "맑은 고딕"
        | "Yu Gothic"
        | "游ゴシック"
        | "MS PGothic"
        | "ＭＳ Ｐゴシック"
        | "SimSun"
        | "宋体" => 0.546,
        "Verdana" => 0.636,
        "Times New Roman" => 0.5,
        _ => 0.507,
    };
    (em * size * 96.0 / 72.0).round().max(1.0)
}

/// The pixels of a column whose width in the file is `width`.
fn column_pixels(width: f64, digit: f64) -> f64 {
    ((256.0 * width + (128.0 / digit).trunc()) / 256.0 * digit).trunc()
}

/// The pixels of a column that says only how many characters it holds.
fn default_pixels(characters: f64, digit: f64) -> f64 {
    ((characters * digit + COLUMN_PADDING) / 8.0).ceil() * 8.0
}

/// `Range.ColumnWidth` of a column of some pixels.
fn characters(pixels: f64, digit: f64) -> f64 {
    let characters = if pixels < digit + COLUMN_PADDING {
        pixels / (digit + COLUMN_PADDING)
    } else {
        (pixels - COLUMN_PADDING) / digit
    };
    (characters * 100.0).round() / 100.0
}

/// The width in the file of a column of some characters.
fn file_width(characters: f64, digit: f64) -> f64 {
    let pixels = if characters < 1.0 {
        characters * (digit + COLUMN_PADDING)
    } else {
        characters * digit + COLUMN_PADDING
    };
    (pixels.round() / digit * 256.0).trunc() / 256.0
}

/// Whether `Hidden` of a range is about its rows. It must have them, or its columns, whole.
fn hides_rows(rect: Rect, projection: RangeProjection) -> OmResult<bool> {
    let has_whole_rows = rect.col_first == 1 && rect.col_last == EXCEL_MAX_COLUMN_INDEX;
    let has_whole_columns = rect.row_first == 1 && rect.row_last == EXCEL_MAX_ROW_INDEX;
    match projection {
        RangeProjection::Rows | RangeProjection::EntireRow if has_whole_rows => Ok(true),
        RangeProjection::Columns | RangeProjection::EntireColumn if has_whole_columns => Ok(false),
        RangeProjection::Cells if has_whole_rows != has_whole_columns => Ok(has_whole_rows),
        _ => Err(refused(
            "Range.Hidden",
            "is of entire rows or of entire columns",
        )),
    }
}

impl RuntimeWorkbook {
    fn digit_width(&self) -> f64 {
        let font = self.loaded.cell_format(DEFAULT_STYLE).font;
        digit_width(font.name.as_deref(), font.size.unwrap_or(11.0))
    }

    pub(super) fn row_height(&self, areas: &Areas) -> OmResult<OmValue> {
        let mut heights = Vec::new();
        for (sheet_id, rect) in areas {
            let layouts = self
                .worksheet(*sheet_id)?
                .row_layouts_in(rect.row_first, rect.row_last);
            heights.extend(layouts.iter().map(|layout| {
                Ok(OmValue::Number(if layout.hidden {
                    0.0
                } else {
                    layout.height.unwrap_or(DEFAULT_ROW_HEIGHT)
                }))
            }));
        }
        shared(heights)
    }

    pub(super) fn column_width(&self, areas: &Areas) -> OmResult<OmValue> {
        let digit = self.digit_width();
        let mut widths = Vec::new();
        for (sheet_id, rect) in areas {
            let worksheet = self.worksheet(*sheet_id)?;
            let format = worksheet.structural_owners.sheet_format;
            let default = format
                .base_column_characters
                .unwrap_or(DEFAULT_COLUMN_CHARACTERS);
            let layouts = worksheet.column_layouts_in(rect.col_first, rect.col_last);
            widths.extend(layouts.iter().map(|layout| {
                let pixels = match layout.width {
                    _ if layout.hidden => 0.0,
                    Some(width) => column_pixels(width, digit),
                    None => default_pixels(default, digit),
                };
                Ok(OmValue::Number(characters(pixels, digit)))
            }));
        }
        shared(widths)
    }

    pub(super) fn hidden(&self, areas: &Areas, projection: RangeProjection) -> OmResult<OmValue> {
        let mut values = Vec::new();
        for (sheet_id, rect) in areas {
            let worksheet = self.worksheet(*sheet_id)?;
            if hides_rows(*rect, projection)? {
                let layouts = worksheet.row_layouts_in(rect.row_first, rect.row_last);
                values.extend(layouts.iter().map(|row| Ok(OmValue::Bool(row.hidden))));
            } else {
                let layouts = worksheet.column_layouts_in(rect.col_first, rect.col_last);
                values.extend(
                    layouts
                        .iter()
                        .map(|column| Ok(OmValue::Bool(column.hidden))),
                );
            }
        }
        shared(values)
    }
}

impl ExcelRuntime {
    pub(super) fn set_row_height(
        &mut self,
        workbook: WorkbookHandle,
        areas: &Areas,
        value: &OmValue,
    ) -> OmResult<()> {
        let height = number_arg(value, "Range.RowHeight")?;
        if !(0.0..=MAX_ROW_HEIGHT).contains(&height) {
            return Err(refused("Range.RowHeight", "must be from 0 to 409.5"));
        }
        let height = (height / PIXEL_HEIGHT).round() * PIXEL_HEIGHT;
        let runtime = self.editable_workbook(workbook)?;
        let mut changed = false;
        for (sheet_id, rect) in areas {
            changed |= runtime
                .loaded
                .state
                .worksheet_data_for_sheet_mut(*sheet_id)?
                .change_row_layouts(rect.row_first, rect.row_last, |layout| {
                    layout.hidden = height == 0.0;
                    if height > 0.0 {
                        layout.height = Some(height);
                        layout.custom_height = true;
                    }
                })?;
        }
        self.finish_edit(workbook, changed)
    }

    pub(super) fn set_column_width(
        &mut self,
        workbook: WorkbookHandle,
        areas: &Areas,
        value: &OmValue,
    ) -> OmResult<()> {
        let characters = number_arg(value, "Range.ColumnWidth")?;
        if !(0.0..=MAX_COLUMN_WIDTH).contains(&characters) {
            return Err(refused("Range.ColumnWidth", "must be from 0 to 255"));
        }
        let runtime = self.editable_workbook(workbook)?;
        let width = file_width(characters, runtime.digit_width());
        let mut changed = false;
        for (sheet_id, rect) in areas {
            changed |= runtime
                .loaded
                .state
                .worksheet_data_for_sheet_mut(*sheet_id)?
                .change_column_layouts(rect.col_first, rect.col_last, |layout| {
                    layout.hidden = width == 0.0;
                    if width > 0.0 {
                        layout.width = Some(width);
                        layout.custom_width = true;
                    }
                });
        }
        self.finish_edit(workbook, changed)
    }

    /// `PasteSpecial` of widths: the columns of the destinations become as wide as those that are
    /// copied, or as hidden.
    pub(crate) fn paste_column_widths(
        &mut self,
        source: CellPlace,
        (workbook, sheet_id): (WorkbookHandle, SheetId),
        paths: &[CopyPath],
    ) -> OmResult<()> {
        let from = self.runtime_workbook(source.workbook)?;
        let to = self.runtime_workbook(workbook)?;
        let (digit, new_digit) = (from.digit_width(), to.digit_width());
        let worksheet = from.worksheet(source.sheet_id)?;
        let format = worksheet.structural_owners.sheet_format;
        let new_format = to.worksheet(sheet_id)?.structural_owners.sheet_format;
        let is_alike = digit == new_digit
            && (format.column_width, format.base_column_characters)
                == (new_format.column_width, new_format.base_column_characters);
        let default = format
            .base_column_characters
            .unwrap_or(DEFAULT_COLUMN_CHARACTERS);
        let new_layout = |column: u32| {
            let stated = worksheet.column(column).1.unwrap_or_default();
            if is_alike || (digit == new_digit && stated.width.is_some()) {
                return stated;
            }
            let pixels = match stated.width.or(format.column_width) {
                Some(width) => column_pixels(width, digit),
                None => default_pixels(default, digit),
            };
            ColumnLayout {
                width: Some(file_width(characters(pixels, digit), new_digit)),
                custom_width: true,
                hidden: stated.hidden,
            }
        };
        let mut layouts = Vec::new();
        for path in paths {
            let target = path.target();
            for column in target.col_first..=target.col_last {
                let source_column = path.source_key((target.row_first, column)).1;
                layouts.push((column, new_layout(source_column)));
            }
        }
        let runtime = self.editable_workbook(workbook)?;
        let worksheet = runtime
            .loaded
            .state
            .worksheet_data_for_sheet_mut(sheet_id)?;
        let mut changed = false;
        for (column, layout) in layouts {
            changed |= worksheet.change_column_layouts(column, column, |old| *old = layout);
        }
        if changed {
            runtime.mark_semantic_dirty();
        }
        Ok(())
    }

    pub(super) fn set_hidden(
        &mut self,
        workbook: WorkbookHandle,
        areas: &Areas,
        projection: RangeProjection,
        value: &OmValue,
    ) -> OmResult<()> {
        let is_hidden = bool_arg(value, "Range.Hidden")?;
        let runtime = self.editable_workbook(workbook)?;
        let is_rows = areas
            .iter()
            .map(|(_, rect)| hides_rows(*rect, projection))
            .collect::<OmResult<Vec<_>>>()?;
        let mut changed = false;
        for ((sheet_id, rect), is_rows) in areas.iter().zip(is_rows) {
            let worksheet = runtime
                .loaded
                .state
                .worksheet_data_for_sheet_mut(*sheet_id)?;
            changed |= if is_rows {
                worksheet.change_row_layouts(rect.row_first, rect.row_last, |layout| {
                    layout.hidden = is_hidden;
                })?
            } else {
                worksheet.change_column_layouts(rect.col_first, rect.col_last, |layout| {
                    layout.hidden = is_hidden;
                })
            };
        }
        self.finish_edit(workbook, changed)
    }

    /// Lets rows that were as high as their text needed be fitted to it again.
    pub(super) fn refit_rows(&mut self, workbook: WorkbookHandle, areas: &Areas) -> OmResult<()> {
        let runtime = self.editable_workbook(workbook)?;
        for (sheet_id, rect) in areas {
            runtime
                .loaded
                .state
                .worksheet_data_for_sheet_mut(*sheet_id)?
                .refit_rows(rect.row_first, rect.row_last);
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn widths_are_those_that_excel_writes() {
        // Calibri 11, and Malgun Gothic 11.
        for (font, size, digit, chosen, written, default) in [
            ("Calibri", 11.0, 7.0, 20.0, 20.7109375, 8.43),
            ("Calibri", 11.0, 7.0, 8.43, 9.140625, 8.43),
            ("Arial", 10.0, 7.0, 10.0, 10.7109375, 8.43),
            ("맑은 고딕", 11.0, 8.0, 20.0, 20.625, 8.38),
        ] {
            assert_eq!(digit_width(Some(font), size), digit, "{font}");
            let width = file_width(chosen, digit);
            assert_eq!(width, written, "{font}");
            assert_eq!(characters(column_pixels(width, digit), digit), chosen);
            let pixels = default_pixels(DEFAULT_COLUMN_CHARACTERS, digit);
            assert_eq!(characters(pixels, digit), default);
        }
        assert_eq!(file_width(0.5, 7.0), 0.85546875);
        assert_eq!(characters(column_pixels(0.85546875, 7.0), 7.0), 0.5);
    }
}
