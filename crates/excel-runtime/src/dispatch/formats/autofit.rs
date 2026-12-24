//! `Range.AutoFit`, and the heights of rows that state none.
//!
//! A row without a height is as high as its cells need, and whoever opens the file fits it. So a
//! fitted row states nothing, and only `RowHeight` measures it here. A fitted column has a width.

use super::super::super::calc::CellFormats;
use super::super::super::{ExcelRuntime, RangeProjection};
use super::super::arguments::refused;
use super::fonts::TextFont;
use super::sizes::{
    COLUMN_PADDING, DEFAULT_COLUMN_CHARACTERS, MAX_COLUMN_WIDTH, MAX_ROW_HEIGHT, PIXEL_HEIGHT,
    column_pixels, default_pixels, fitted_width, is_about_rows,
};
use super::{Areas, RuntimeWorkbook};
use excel_model::{AutoFilter, CellData, DEFAULT_STYLE, WorksheetData};
use excel_xlsx::LoadedXlsxWorkbook;
use office_common::{ExcelLimits, OmResult, OmValue, Rect, StyleId, WorkbookHandle};
use std::collections::{BTreeMap, BTreeSet, HashMap};

/// The pixels that a fitted column has beside short text.
const FITTED_PADDING: f64 = 7.0;
/// Where text is wider than the first number of pixels, a column gets one more for each of the
/// second. Excel measures the text once more in another way, and the two drift apart.
const DRIFT: (f64, f64) = (60.0, 30.0);
/// The room of the button that a filter has in its header.
const BUTTON_WIDTH: f64 = 16.0;
/// One step of an indent is as wide as so many spaces of the default font.
const INDENT_SPACES: f64 = 3.0;
const STACKED: u32 = 255;

/// What the format of a cell says about the room that its text needs.
#[derive(Debug, Clone)]
struct TextStyle {
    font: TextFont,
    line_height: f64,
    wraps: bool,
    /// As in [`excel_xlsx::CellAlignment::rotation`].
    rotation: u32,
    indent: f64,
}

/// Measures the cells of a worksheet.
struct Fitter<'a> {
    loaded: &'a LoadedXlsxWorkbook,
    worksheet: &'a WorksheetData,
    formats: CellFormats<'a>,
    default_font: TextFont,
    /// A row with nothing but a line in the default font, in pixels.
    default_height: f64,
    styles: HashMap<StyleId, TextStyle>,
}

impl<'a> Fitter<'a> {
    fn new(
        loaded: &'a LoadedXlsxWorkbook,
        worksheet: &'a WorksheetData,
        formats: CellFormats<'a>,
    ) -> Self {
        let default_font = TextFont::new(&loaded.cell_format(DEFAULT_STYLE).font);
        let line_height = default_font.line_height();
        // Excel wrote what it measured, unless someone chose another height.
        let format = worksheet.structural_owners.sheet_format;
        let stated = format
            .row_height
            .map(|height| height / PIXEL_HEIGHT)
            .filter(|height| {
                !format.custom_height && (height - line_height).abs() < line_height / 4.0
            });
        Self {
            loaded,
            worksheet,
            formats,
            default_font,
            default_height: stated.unwrap_or(line_height),
            styles: HashMap::new(),
        }
    }

    fn style(&mut self, style: StyleId) -> &TextStyle {
        self.styles.entry(style).or_insert_with(|| {
            let format = self.loaded.cell_format(style);
            let font = TextFont::new(&format.font);
            let horizontal = format.alignment.horizontal.as_deref();
            TextStyle {
                line_height: if font == self.default_font {
                    self.default_height
                } else {
                    font.line_height()
                },
                font,
                wraps: format.alignment.wrap
                    || matches!(horizontal, Some("justify" | "distributed")),
                rotation: format.alignment.rotation,
                indent: f64::from(format.alignment.indent)
                    * INDENT_SPACES
                    * self.default_font.character_width(' '),
            }
        })
    }

    /// The pixels that a column leaves for text.
    fn room(&self, column: u32) -> f64 {
        let digit = self.default_font.digit_width();
        let format = self.worksheet.structural_owners.sheet_format;
        let pixels = match self.worksheet.column_layout(column).width {
            Some(width) => column_pixels(width, digit),
            None => default_pixels(
                format
                    .base_column_characters
                    .unwrap_or(DEFAULT_COLUMN_CHARACTERS),
                digit,
            ),
        };
        (pixels - COLUMN_PADDING).max(1.0)
    }

    fn merge_at(&self, (row, col): (u32, u32)) -> Option<&Rect> {
        self.worksheet
            .structural_owners
            .merged_ranges
            .iter()
            .find(|merge| merge.contains(row, col))
    }

    /// The header cells with a button.
    fn buttons(&self) -> BTreeSet<(u32, u32)> {
        let owners = &self.worksheet.structural_owners;
        let tables = owners.tables.iter().filter(|table| table.header_row);
        owners
            .auto_filter
            .iter()
            .chain(tables.filter_map(|table| table.auto_filter.as_ref()))
            .flat_map(|filter: &AutoFilter| {
                let range = filter.range;
                (range.col_first..=range.col_last)
                    .filter(move |col| {
                        let column = filter.columns.get(&(col - range.col_first));
                        column.is_none_or(|column| column.shows_button)
                    })
                    .map(move |col| (range.row_first, col))
            })
            .collect()
    }

    /// The width in pixels that each column needs for its cells in a range. A column without any
    /// text is not among them.
    fn columns(&mut self, rect: Rect) -> BTreeMap<u32, f64> {
        let buttons = self.buttons();
        let mut widths = BTreeMap::<u32, f64>::new();
        for (key, cell) in self.worksheet.stored_cells(rect) {
            let text = self.formats.text(self.worksheet, key);
            if text.is_empty() {
                continue;
            }
            let room = self.room(key.1);
            let style = self.style(cell.style_id.unwrap_or(DEFAULT_STYLE));
            let wraps = style.rotation == 0 && style.wraps && is_text(cell);
            let width = match style.rotation {
                0 if wraps => {
                    let room = (room - style.indent).max(1.0);
                    style.font.wrapped(&text, room).1
                }
                0 => style.font.text_width(&text),
                STACKED => text
                    .chars()
                    .map(|character| style.font.character_width(character))
                    .fold(0.0, f64::max),
                rotation => {
                    let (sine, cosine) = turned(rotation);
                    style.font.text_width(&text) * cosine + style.line_height * sine
                }
            };
            let drift = ((width - DRIFT.0) / DRIFT.1).round().max(0.0);
            let mut width = width.round() + FITTED_PADDING + drift + style.indent;
            if buttons.contains(&key) {
                width += BUTTON_WIDTH;
            }
            if wraps {
                // Text that has its lines already does not ask for more room.
                width = width.min(room + COLUMN_PADDING);
            }
            if widths.get(&key.1).is_none_or(|widest| *widest < width)
                && self
                    .merge_at(key)
                    .is_none_or(|merge| merge.col_first == merge.col_last)
            {
                widths.insert(key.1, width);
            }
        }
        widths
    }

    /// The height in pixels that rows need for their cells in a range. A row without any cell or
    /// format is not among them. A row with a format of its own can be lower than the others, which
    /// cells in a small font alone do not bring about.
    fn rows(&mut self, rect: Rect, is_wanted: impl Fn(u32) -> bool) -> BTreeMap<u32, f64> {
        let mut heights = BTreeMap::<u32, f64>::new();
        let row_styles = &self.worksheet.structural_owners.row_styles;
        for (&row, &style) in row_styles.range(rect.row_first..=rect.row_last) {
            if is_wanted(row) {
                let height = self.style(style).line_height;
                heights.insert(row, height);
            }
        }
        let mut last = None;
        for (key, cell) in self.worksheet.stored_cells(rect) {
            let (row, col) = key;
            if last.is_none_or(|(last, _)| last != row) {
                last = Some((row, is_wanted(row)));
            }
            if last != Some((row, true)) {
                continue;
            }
            let least = self.default_height;
            let highest = *heights.entry(row).or_insert(least);
            let room = self.room(col);
            let style = self.style(cell.style_id.unwrap_or(DEFAULT_STYLE)).clone();
            let text = if style.rotation != 0 || style.wraps && is_text(cell) {
                self.formats.text(self.worksheet, key)
            } else {
                String::new()
            };
            let height = match style.rotation {
                0 if text.is_empty() => style.line_height,
                0 => {
                    let room = (room - style.indent).max(1.0);
                    f64::from(style.font.wrapped(&text, room).0) * style.line_height
                }
                STACKED => text.chars().count().max(1) as f64 * style.line_height,
                rotation => {
                    let (sine, cosine) = turned(rotation);
                    style.font.text_width(&text) * sine + style.line_height * cosine
                }
            };
            if height > highest {
                // Text that several cells share does not make their rows higher than one line.
                let height = match self.merge_at(key) {
                    None => height,
                    Some(merge) if merge.row_first < merge.row_last => continue,
                    Some(_) => style.line_height,
                };
                heights.insert(row, height.max(highest));
            }
        }
        for height in heights.values_mut() {
            *height = height.min(MAX_ROW_HEIGHT / PIXEL_HEIGHT);
        }
        heights
    }
}

fn is_text(cell: &CellData) -> bool {
    cell.value.as_text().is_some()
}

/// The sine and the cosine of the angle that text is turned by.
fn turned(rotation: u32) -> (f64, f64) {
    let degrees = if rotation > 90 {
        rotation - 90
    } else {
        rotation
    };
    f64::from(degrees).to_radians().sin_cos()
}

impl RuntimeWorkbook {
    /// The heights in points of the rows of a span, each once.
    pub(super) fn row_heights(
        &self,
        worksheet: &WorksheetData,
        formats: CellFormats<'_>,
        first: u32,
        last: u32,
    ) -> Vec<f64> {
        let owners = &worksheet.structural_owners;
        let format = owners.sheet_format;
        let mut fitter = Fitter::new(&self.loaded, worksheet, formats);
        let default = format
            .row_height
            .unwrap_or(fitter.default_height * PIXEL_HEIGHT);
        let fitted = if format.custom_height {
            BTreeMap::new()
        } else {
            fitter.rows(whole_rows(first, last), |row| {
                let stated = owners.row_layouts.get(&row);
                stated.is_none_or(|layout| layout.height.is_none() && !layout.hidden)
            })
        };
        let height_of = |row: u32| {
            fitted.get(&row).map_or(default, |height| {
                (height.round() * PIXEL_HEIGHT).max(default)
            })
        };
        let mut heights = Vec::new();
        let mut plain = u64::from(last - first + 1);
        for (row, layout) in owners.row_layouts.range(first..=last) {
            plain -= 1;
            heights.push(if layout.hidden {
                0.0
            } else {
                layout.height.unwrap_or_else(|| height_of(*row))
            });
        }
        if format.rows_hidden {
            heights.extend((plain > 0).then_some(0.0));
        } else {
            let unstated = fitted
                .keys()
                .filter(|row| !owners.row_layouts.contains_key(row));
            for row in unstated {
                plain -= 1;
                heights.push(height_of(*row));
            }
            heights.extend((plain > 0).then_some(default));
        }
        heights
    }
}

fn whole_rows(first: u32, last: u32) -> Rect {
    Rect {
        row_first: first,
        row_last: last,
        col_first: 1,
        col_last: ExcelLimits::MAX_COLUMN_INDEX,
    }
}

impl ExcelRuntime {
    /// Gives rows or columns the size that their cells in the range need.
    pub(in crate::dispatch) fn auto_fit(
        &mut self,
        workbook: WorkbookHandle,
        areas: &Areas,
        projection: RangeProjection,
    ) -> OmResult<OmValue> {
        let are_rows = areas
            .iter()
            .map(|(_, rect)| {
                is_about_rows(*rect, projection).ok_or_else(|| {
                    refused(
                        "Range.AutoFit",
                        "is of rows or of columns, as Range.Rows and Range.Columns are",
                    )
                })
            })
            .collect::<OmResult<Vec<_>>>()?;
        let mut changed = false;
        for ((sheet_id, rect), are_rows) in areas.iter().zip(are_rows) {
            // Every area is measured with what the ones before it changed.
            let context = self.calc_context(workbook)?;
            let runtime = self.runtime_workbook(workbook)?;
            let worksheet = runtime.worksheet(*sheet_id)?;
            let styles = runtime.loaded.support_parts.styles_summary.as_ref();
            let formats = CellFormats::new(styles, context);
            let mut fitter = Fitter::new(&runtime.loaded, worksheet, formats);
            if are_rows {
                let heights = fitter.fitted_rows(*rect);
                let filtered = worksheet.rows_that_filters_hide(rect.row_first, rect.row_last);
                let worksheet = self.worksheet_to_change(workbook, *sheet_id)?;
                for (row, height) in heights {
                    changed |= worksheet.change_row_layouts(row, row, |layout| {
                        layout.height = height;
                        layout.custom_height = false;
                        layout.hidden &= filtered.contains(&row);
                    })?;
                }
            } else {
                let digit = fitter.default_font.digit_width();
                let widths = fitter.columns(*rect);
                let most = MAX_COLUMN_WIDTH * digit + COLUMN_PADDING;
                let worksheet = self.worksheet_to_change(workbook, *sheet_id)?;
                for (column, pixels) in widths {
                    let width = fitted_width(pixels.min(most), digit);
                    changed |= worksheet.change_column_layouts(column, column, |layout| {
                        layout.width = Some(width);
                        layout.custom_width = true;
                        layout.best_fit = true;
                        layout.hidden = false;
                    });
                }
            }
        }
        self.finish_edit(workbook, changed)?;
        Ok(OmValue::Bool(true))
    }

    /// Lets rows that were as high as their text needed be fitted to it again.
    pub(super) fn refit_rows(&mut self, workbook: WorkbookHandle, areas: &Areas) -> OmResult<()> {
        for (sheet_id, rect) in areas {
            self.worksheet_to_change(workbook, *sheet_id)?
                .refit_rows(rect.row_first, rect.row_last);
            // A row that is lower than the others has to say so.
            let context = self.calc_context(workbook)?;
            let runtime = self.runtime_workbook(workbook)?;
            let worksheet = runtime.worksheet(*sheet_id)?;
            let owners = &worksheet.structural_owners;
            if owners.sheet_format.custom_height {
                continue;
            }
            let styles = runtime.loaded.support_parts.styles_summary.as_ref();
            let formats = CellFormats::new(styles, context);
            let mut fitter = Fitter::new(&runtime.loaded, worksheet, formats);
            let default = fitter.default_height.round();
            let rows = whole_rows(rect.row_first, rect.row_last);
            let heights = fitter.rows(rows, |row| {
                let stated = owners.row_layouts.get(&row);
                owners.row_styles.contains_key(&row)
                    && stated.is_none_or(|layout| layout.height.is_none() && !layout.hidden)
            });
            let worksheet = self.worksheet_to_change(workbook, *sheet_id)?;
            for (row, height) in heights {
                if height.round() < default {
                    worksheet.change_row_layouts(row, row, |layout| {
                        layout.height = Some(height.round() * PIXEL_HEIGHT);
                    })?;
                }
            }
        }
        Ok(())
    }

    /// Fits the rows of a range again that have a height for the text that a cell had before.
    pub(crate) fn refit_written_rows(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: office_common::SheetId,
        rect: Rect,
    ) -> OmResult<()> {
        let runtime = self.runtime_workbook(workbook)?;
        let worksheet = runtime.worksheet(sheet_id)?;
        let fitted = worksheet
            .structural_owners
            .row_layouts
            .range(rect.row_first..=rect.row_last)
            .filter(|(_, layout)| layout.height.is_some() && !layout.custom_height)
            .map(|(row, _)| *row)
            .collect::<Vec<_>>();
        let mut wraps = HashMap::new();
        let rows = fitted
            .into_iter()
            .filter(|row| {
                let cells = Rect {
                    row_first: *row,
                    row_last: *row,
                    ..rect
                };
                worksheet.stored_cells(cells).iter().any(|(_, cell)| {
                    let style = cell.style_id.unwrap_or(DEFAULT_STYLE);
                    *wraps.entry(style).or_insert_with(|| {
                        let alignment = runtime.loaded.cell_format(style).alignment;
                        alignment.wrap || alignment.rotation != 0
                    })
                })
            })
            .map(|row| {
                (
                    sheet_id,
                    Rect {
                        row_first: row,
                        row_last: row,
                        ..rect
                    },
                )
            })
            .collect::<Areas>();
        if rows.is_empty() {
            return Ok(());
        }
        self.refit_rows(workbook, &rows)
    }

    fn worksheet_to_change(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: office_common::SheetId,
    ) -> OmResult<&mut WorksheetData> {
        self.editable_workbook(workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet_mut(sheet_id)
    }
}

impl Fitter<'_> {
    /// What the rows of a range state once they are fitted to its cells, in points: nothing where
    /// that is what all cells of the row need.
    fn fitted_rows(&mut self, rect: Rect) -> BTreeMap<u32, Option<f64>> {
        let owners = &self.worksheet.structural_owners;
        let is_stated = owners.sheet_format.custom_height;
        let whole = whole_rows(rect.row_first, rect.row_last);
        let needed = self.rows(whole, |_| true);
        let mut heights = owners
            .row_layouts
            .range(rect.row_first..=rect.row_last)
            .map(|(row, _)| (*row, None))
            .collect::<BTreeMap<_, _>>();
        let fitted = if rect == whole {
            needed.clone()
        } else {
            self.rows(rect, |_| true)
        };
        let default = self.default_height;
        for (row, height) in needed {
            let fitted = fitted.get(&row).copied().unwrap_or(default);
            let is_stated = is_stated || fitted != height || fitted.round() < default.round();
            let height = is_stated.then(|| fitted.round() * PIXEL_HEIGHT);
            heights.insert(row, height);
        }
        heights
    }
}
