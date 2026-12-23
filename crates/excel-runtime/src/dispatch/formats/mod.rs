//! Formats of cells, rows, and columns: `Range.Font`, `Interior`, `Borders`, alignment,
//! protection, sizes, and merges.
//!
//! A member that reads takes the value that every cell of the range has, or null when they
//! differ. A member that writes changes that one thing in the format of every cell and keeps
//! the rest.

mod borders;
mod copies;
mod sizes;
mod values;

use super::super::calc::CellFormats;
use super::super::{
    ExcelRuntime, RangeProjection, RuntimeObjectKind, RuntimeWorkbook, XL_CREATOR_CODE,
    coerce_optional_bool_arg,
};
pub(crate) use borders::BorderPlace;
pub(crate) use copies::{CellPlace, CopiedFormats, CopyRequest, filled_cells};
use excel_model::WorksheetData;
use excel_xlsx::{CellFill, CellFormat, StyleRequest, WorkbookColors};
use office_common::{
    OmError, OmErrorCode, OmResult, OmValue, RangeSet, Rect, SheetId, SheetScope, WorkbookHandle,
};
use std::collections::BTreeSet;

/// The most rows that one `Merge` with `Across` merges.
const MAX_ROW_MERGES: u32 = 1 << 14;

/// The part of a range's format that an object stands for.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CellFormatPart {
    Font,
    Interior,
    Borders,
    Border(BorderPlace),
}

impl CellFormatPart {
    fn name(self) -> &'static str {
        match self {
            Self::Font => "Font",
            Self::Interior => "Interior",
            Self::Borders => "Borders",
            Self::Border(_) => "Border",
        }
    }
}

type Areas = Vec<(SheetId, Rect)>;

fn areas(range: &RangeSet) -> OmResult<Areas> {
    range
        .areas()
        .iter()
        .map(|area| match area.scope {
            SheetScope::Single(sheet_id) => Ok((sheet_id, area.rect)),
            SheetScope::Multi3D { .. } => Err(OmError::unsupported(
                "3D range handles are not supported by this operation yet",
            )),
        })
        .collect()
}

/// The one value of all, or null.
fn shared(values: impl IntoIterator<Item = OmResult<OmValue>>) -> OmResult<OmValue> {
    let mut shared = None;
    for value in values {
        let value = value?;
        if *shared.get_or_insert_with(|| value.clone()) != value {
            return Ok(OmValue::Null);
        }
    }
    Ok(shared.unwrap_or(OmValue::Null))
}

fn no_arguments(label: &str, args: &[OmValue]) -> OmResult<()> {
    if args.is_empty() {
        return Ok(());
    }
    Err(OmError::invalid_argument(format!(
        "{label} does not accept arguments"
    )))
}

fn is_format_member(member: &str) -> bool {
    matches!(
        member,
        "HorizontalAlignment"
            | "VerticalAlignment"
            | "WrapText"
            | "ShrinkToFit"
            | "IndentLevel"
            | "Orientation"
            | "ReadingOrder"
            | "Locked"
            | "FormulaHidden"
    )
}

/// Whether a row that is as high as its text needs may need another height after a change.
fn changes_text_size(member: &str) -> bool {
    matches!(member, "Name" | "Size" | "WrapText" | "Orientation")
}

impl RuntimeWorkbook {
    pub(crate) fn worksheet(&self, sheet_id: SheetId) -> OmResult<&WorksheetData> {
        self.loaded.state.worksheet_data_for_sheet(sheet_id)
    }

    /// The different formats of the cells of some areas.
    fn formats_in(&self, areas: &Areas) -> OmResult<Vec<CellFormat>> {
        let mut styles = BTreeSet::new();
        for (sheet_id, rect) in areas {
            styles.extend(self.worksheet(*sheet_id)?.styles_in(*rect));
        }
        Ok(styles
            .into_iter()
            .map(|style| self.loaded.cell_format(style))
            .collect())
    }
}

impl ExcelRuntime {
    /// A member of `Range` that is about its format, or `None` for another member.
    pub(crate) fn dispatch_get_range_format(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        projection: RangeProjection,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<Option<OmValue>> {
        let part = match member {
            "Font" => Some(CellFormatPart::Font),
            "Interior" => Some(CellFormatPart::Interior),
            "Borders" => Some(CellFormatPart::Borders),
            _ => None,
        };
        if let Some(part) = part {
            areas(range)?;
            if part == CellFormatPart::Borders && !args.is_empty() {
                return self.border_item(workbook, range, args).map(Some);
            }
            no_arguments(&format!("Range.{member}"), args)?;
            return Ok(Some(self.cell_format_object(workbook, range, part)));
        }
        let is_known = is_format_member(member)
            || matches!(
                member,
                "NumberFormat"
                    | "NumberFormatLocal"
                    | "RowHeight"
                    | "ColumnWidth"
                    | "Hidden"
                    | "MergeCells"
                    | "MergeArea"
            );
        if !is_known {
            return Ok(None);
        }
        no_arguments(&format!("Range.{member}"), args)?;
        let areas = areas(range)?;
        let runtime = self.runtime_workbook(workbook)?;
        let value = match member {
            "NumberFormat" | "NumberFormatLocal" => {
                let formats = CellFormats::new(
                    runtime.loaded.support_parts.styles_summary.as_ref(),
                    self.calc_context(workbook)?,
                );
                let mut styles = BTreeSet::new();
                for (sheet_id, rect) in &areas {
                    styles.extend(runtime.worksheet(*sheet_id)?.styles_in(*rect));
                }
                shared(styles.into_iter().map(|style| {
                    Ok(OmValue::Text(
                        formats.style_number_format(style).to_string(),
                    ))
                }))?
            }
            "RowHeight" => runtime.row_height(&areas)?,
            "ColumnWidth" => runtime.column_width(&areas)?,
            "Hidden" => runtime.hidden(&areas, projection)?,
            "MergeCells" => {
                let mut values = Vec::new();
                for (sheet_id, rect) in &areas {
                    let merges = runtime.worksheet(*sheet_id)?.merges_in(*rect);
                    let merged = merges
                        .iter()
                        .map(|merge| {
                            let rows = merge.row_last.min(rect.row_last)
                                - merge.row_first.max(rect.row_first)
                                + 1;
                            let columns = merge.col_last.min(rect.col_last)
                                - merge.col_first.max(rect.col_first)
                                + 1;
                            u64::from(rows) * u64::from(columns)
                        })
                        .sum::<u64>();
                    values.push(Ok(match merged {
                        0 => OmValue::Bool(false),
                        merged if merged == rect.checked_cell_count()? => OmValue::Bool(true),
                        _ => OmValue::Null,
                    }));
                }
                shared(values)?
            }
            "MergeArea" => {
                let [(sheet_id, rect)] = areas[..] else {
                    return Err(values::refused("Range.MergeArea", "is of a single cell"));
                };
                if rect.checked_cell_count()? != 1 {
                    return Err(values::refused("Range.MergeArea", "is of a single cell"));
                }
                let merges = runtime.worksheet(sheet_id)?.merges_in(rect);
                let area = merges.first().copied().unwrap_or(rect);
                OmValue::Object(self.register_range_handle(workbook, sheet_id, area).0)
            }
            _ => shared(runtime.formats_in(&areas)?.iter().map(|format| {
                values::cell_value(format, member)
                    .ok_or_else(|| OmError::unsupported(format!("Range.{member}")))
            }))?,
        };
        Ok(Some(value))
    }

    /// Sets a member of `Range` that is about its format. False for another member.
    pub(crate) fn dispatch_set_range_format(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        projection: RangeProjection,
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<bool> {
        let is_known = is_format_member(member)
            || matches!(
                member,
                "NumberFormat"
                    | "NumberFormatLocal"
                    | "RowHeight"
                    | "ColumnWidth"
                    | "Hidden"
                    | "MergeCells"
            );
        if !is_known {
            return Ok(false);
        }
        no_arguments(&format!("Range.{member}"), args)?;
        let areas = areas(range)?;
        match member {
            "NumberFormat" | "NumberFormatLocal" => {
                let OmValue::Text(code) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "Range.{member} must be text"
                    )));
                };
                let formats = CellFormats::new(
                    self.runtime_workbook(workbook)?
                        .loaded
                        .support_parts
                        .styles_summary
                        .as_ref(),
                    self.calc_context(workbook)?,
                );
                let number_format = formats.number_format_of(code).ok_or_else(|| {
                    values::refused(&format!("Range.{member}"), "is not a number format")
                })?;
                self.change_formats(workbook, &areas, &|format| {
                    format.number_format = number_format.clone();
                })?;
            }
            "RowHeight" => self.set_row_height(workbook, &areas, value)?,
            "ColumnWidth" => self.set_column_width(workbook, &areas, value)?,
            "Hidden" => self.set_hidden(workbook, &areas, projection, value)?,
            "MergeCells" => {
                if values::bool_arg(value, "Range.MergeCells")? {
                    self.merge_cells(workbook, &areas, false)?;
                } else {
                    self.unmerge_cells(workbook, &areas)?;
                }
            }
            _ => {
                let change = values::cell_change(member, value)?
                    .ok_or_else(|| OmError::unsupported(format!("Range.{member}")))?;
                self.change_formats(workbook, &areas, &*change)?;
                if changes_text_size(member) {
                    self.refit_rows(workbook, &areas)?;
                }
            }
        }
        Ok(true)
    }

    /// A method of `Range` that is about its format, or `None` for another one.
    pub(crate) fn dispatch_invoke_range_format(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        projection: RangeProjection,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<Option<OmValue>> {
        match member {
            "Merge" => {
                let is_across = match args {
                    [] => false,
                    [across] => coerce_optional_bool_arg(across, false, "Range.Merge Across")?,
                    _ => {
                        return Err(OmError::invalid_argument(
                            "Range.Merge accepts at most one Across argument",
                        ));
                    }
                };
                self.merge_cells(workbook, &areas(range)?, is_across)?;
            }
            "UnMerge" => {
                no_arguments("Range.UnMerge", args)?;
                self.unmerge_cells(workbook, &areas(range)?)?;
            }
            // A property that takes an index can be called like a method.
            "Borders" => {
                return self.dispatch_get_range_format(workbook, range, projection, member, args);
            }
            _ => return Ok(None),
        }
        Ok(Some(OmValue::Empty))
    }

    pub(crate) fn dispatch_get_cell_format(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        part: CellFormatPart,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let label = format!("{}.{member}", part.name());
        if part == CellFormatPart::Borders && matches!(member, "Item" | "_Default") {
            return self.border_item(workbook, range, args);
        }
        no_arguments(&label, args)?;
        match member {
            "Application" => return Ok(OmValue::Object(self.root_application())),
            "Creator" => return Ok(OmValue::Number(f64::from(XL_CREATOR_CODE))),
            "Parent" => {
                let range = self.register_range_set_handle(workbook, range.clone());
                return Ok(OmValue::Object(range.0));
            }
            "Count" if part == CellFormatPart::Borders => return Ok(OmValue::Number(6.0)),
            _ => {}
        }
        let areas = areas(range)?;
        let runtime = self.runtime_workbook(workbook)?;
        let colors = WorkbookColors::new(&runtime.loaded.support_parts);
        let unknown = || OmError::unsupported(format!("{label} is not implemented"));
        let place = match part {
            CellFormatPart::Font => {
                return shared(runtime.formats_in(&areas)?.iter().map(|format| {
                    values::font_value(&format.font, &colors, member).ok_or_else(unknown)
                }));
            }
            CellFormatPart::Interior => {
                return shared(runtime.formats_in(&areas)?.iter().map(|format| {
                    values::interior_value(&format.fill, &colors, member)?.ok_or_else(unknown)
                }));
            }
            CellFormatPart::Borders => None,
            CellFormatPart::Border(place) => Some(place),
        };
        shared(
            runtime.lines_in(&areas, place)?.iter().map(|line| {
                values::border_value(line.as_ref(), &colors, member).ok_or_else(unknown)
            }),
        )
    }

    pub(crate) fn dispatch_set_cell_format(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        part: CellFormatPart,
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        let label = format!("{}.{member}", part.name());
        no_arguments(&label, args)?;
        let areas = areas(range)?;
        let colors = WorkbookColors::new(&self.runtime_workbook(workbook)?.loaded.support_parts);
        let unknown = || OmError::unsupported(format!("{label} is not writable"));
        let place = match part {
            CellFormatPart::Font => {
                let change = values::font_change(member, value, &colors)?.ok_or_else(unknown)?;
                self.change_formats(workbook, &areas, &*change)?;
                if changes_text_size(member) {
                    self.refit_rows(workbook, &areas)?;
                }
                return Ok(());
            }
            CellFormatPart::Interior => {
                let change =
                    values::interior_change(member, value, &colors)?.ok_or_else(unknown)?;
                return self.change_formats(workbook, &areas, &*change);
            }
            CellFormatPart::Borders => None,
            CellFormatPart::Border(place) => Some(place),
        };
        let change = values::border_change(member, value, &colors)?.ok_or_else(unknown)?;
        let keeps_line = matches!(
            member,
            "Weight" | "Color" | "ColorIndex" | "ThemeColor" | "TintAndShade"
        );
        self.change_borders(workbook, &areas, place, &*change, keeps_line)
    }

    pub(crate) fn dispatch_invoke_cell_format(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        part: CellFormatPart,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        if part == CellFormatPart::Borders && matches!(member, "Item" | "_Default") {
            return self.border_item(workbook, range, args);
        }
        Err(OmError::unsupported(format!(
            "{}.{member} is not implemented as a method",
            part.name()
        )))
    }

    fn cell_format_object(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        part: CellFormatPart,
    ) -> OmValue {
        OmValue::Object(self.register_object(RuntimeObjectKind::CellFormat {
            workbook,
            range: range.clone(),
            part,
        }))
    }

    fn border_item(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let [index] = args else {
            return Err(OmError::invalid_argument(
                "Borders.Item takes one Index argument",
            ));
        };
        let place = BorderPlace::from_index(values::integer_arg(index, "Borders.Item Index")?)
            .ok_or_else(|| values::refused("Borders.Item Index", "does not have that value"))?;
        Ok(self.cell_format_object(workbook, range, CellFormatPart::Border(place)))
    }

    fn editable_workbook(&mut self, workbook: WorkbookHandle) -> OmResult<&mut RuntimeWorkbook> {
        let runtime = self.runtime_workbook_mut(workbook)?;
        if runtime.read_only {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "cannot modify a read-only workbook",
            ));
        }
        Ok(runtime)
    }

    /// Ends an edit of a workbook as other edits do.
    fn finish_format_change(&mut self, workbook: WorkbookHandle, changed: bool) -> OmResult<()> {
        if changed {
            self.runtime_workbook_mut(workbook)?.mark_semantic_dirty();
        }
        self.find_state = None;
        self.cut_copy_mode = None;
        self.clipboard = None;
        Ok(())
    }

    /// Changes the format of every cell of some areas.
    fn change_formats(
        &mut self,
        workbook: WorkbookHandle,
        areas: &Areas,
        change: &dyn Fn(&mut CellFormat),
    ) -> OmResult<()> {
        let runtime = self.editable_workbook(workbook)?;
        let mut styles = BTreeSet::new();
        for (sheet_id, rect) in areas {
            let worksheet = runtime.worksheet(*sheet_id)?;
            worksheet.ensure_restyle_fits(*rect)?;
            styles.extend(worksheet.styles_in(*rect));
        }
        let new_styles = runtime
            .loaded
            .derive_styles(&[StyleRequest { styles, change }])?;
        let mut changed = false;
        for (sheet_id, rect) in areas {
            changed |= runtime
                .loaded
                .state
                .worksheet_data_for_sheet_mut(*sheet_id)?
                .restyle(*rect, &new_styles[0])?;
        }
        self.finish_format_change(workbook, changed)
    }

    fn merge_cells(
        &mut self,
        workbook: WorkbookHandle,
        areas: &Areas,
        is_across: bool,
    ) -> OmResult<()> {
        let mut merges = Vec::new();
        for (sheet_id, rect) in areas {
            if is_across && rect.height() > MAX_ROW_MERGES {
                return Err(OmError::unsupported(format!(
                    "Range.Merge merges at most {MAX_ROW_MERGES} rows one by one"
                )));
            }
            if is_across {
                merges.extend((rect.row_first..=rect.row_last).map(|row| {
                    let row = Rect {
                        row_first: row,
                        row_last: row,
                        ..*rect
                    };
                    (*sheet_id, row)
                }));
            } else {
                merges.push((*sheet_id, *rect));
            }
        }
        let runtime = self.editable_workbook(workbook)?;
        for (sheet_id, rect) in &merges {
            let worksheet = runtime.worksheet(*sheet_id)?;
            worksheet.ensure_mergeable(*rect)?;
            worksheet.ensure_restyle_fits(*rect)?;
        }
        // The merged cell looks like its first one. The others keep their own borders, which are
        // those of its edges.
        let mut changes = Vec::<(SheetId, Rect, BTreeSet<_>, values::Change)>::new();
        for (sheet_id, rect) in &merges {
            let worksheet = runtime.worksheet(*sheet_id)?;
            let styles = worksheet.styles_in(*rect);
            if styles.len() > 1 {
                let first = worksheet.effective_style((rect.row_first, rect.col_first));
                let first = runtime.loaded.cell_format(first);
                changes.push((
                    *sheet_id,
                    *rect,
                    styles,
                    Box::new(move |format| {
                        let mut new = first.clone();
                        std::mem::swap(&mut new.borders, &mut format.borders);
                        // A gradient belongs to the format that has it.
                        if matches!(new.fill, CellFill::Gradient { .. }) {
                            std::mem::swap(&mut new.fill, &mut format.fill);
                        }
                        *format = new;
                    }),
                ));
            }
        }
        let requests = changes
            .iter()
            .map(|(_, _, styles, change)| StyleRequest {
                styles: styles.clone(),
                change: &**change,
            })
            .collect::<Vec<_>>();
        let new_styles = if requests.is_empty() {
            Vec::new()
        } else {
            runtime.loaded.derive_styles(&requests)?
        };
        let mut changed = false;
        for ((sheet_id, rect, _, _), new_styles) in changes.iter().zip(&new_styles) {
            changed |= runtime
                .loaded
                .state
                .worksheet_data_for_sheet_mut(*sheet_id)?
                .restyle(*rect, new_styles)?;
        }
        for (sheet_id, rect) in merges {
            changed |= runtime
                .loaded
                .state
                .worksheet_data_for_sheet_mut(sheet_id)?
                .merge(rect)?;
        }
        self.finish_format_change(workbook, changed)
    }

    fn unmerge_cells(&mut self, workbook: WorkbookHandle, areas: &Areas) -> OmResult<()> {
        let runtime = self.editable_workbook(workbook)?;
        let mut changed = false;
        for (sheet_id, rect) in areas {
            changed |= runtime
                .loaded
                .state
                .worksheet_data_for_sheet_mut(*sheet_id)?
                .unmerge(*rect);
        }
        self.finish_format_change(workbook, changed)
    }
}
