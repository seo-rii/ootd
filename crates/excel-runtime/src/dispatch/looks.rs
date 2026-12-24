//! What filters and sort orders look for in the looks of cells: the color of the fill or of the
//! font, or an icon.
//!
//! Conditional formats count, as Excel has it. What the style of a table gives a cell does not
//! count here, and a fill with a pattern or a gradient has no single color.

use super::super::calc::{FormulaEvaluator, RuleLook, RuleMeasures};
use super::super::{ExcelRuntime, RuntimeObjectKind, XL_CREATOR_CODE};
use super::arguments::{Place, integer_arg, no_arguments, number, refused};
use super::filters::{FilterPart, FilterPlace};
use super::formats::values;
use super::sorting::SortPart;
use excel_model::{FilterCriteria, IconChoice, SortBy, SortPlace, StyleColor, icon_count};
use excel_xlsx::{CellFill, CellFormat, SoughtColor, WorkbookColors, text_colors};
use office_common::{CellValue, OmError, OmResult, OmValue, Rect, SheetId, WorkbookHandle};
use std::collections::{BTreeMap, BTreeSet};

const XL_ICON_NONE: i32 = -1;
const XL_NONE: i32 = -4142;

/// What cells are asked for.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Look {
    Fill(SoughtColor),
    /// `0xRRGGBB`. An automatic color is black, as `Font.Color` has it.
    Font(u32),
    Icon(IconChoice),
}

/// What an object is about that filters and sort orders have in place of a value.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum LookPart {
    Icon(IconChoice),
    FilterColor(SheetId, FilterPlace, u32),
    SortColor(SheetId, SortPlace, usize),
}

impl LookPart {
    pub(crate) fn sheet_id(self) -> Option<SheetId> {
        match self {
            Self::Icon(_) => None,
            Self::FilterColor(sheet_id, ..) | Self::SortColor(sheet_id, ..) => Some(sheet_id),
        }
    }
}

fn unknown_color() -> OmError {
    OmError::unsupported("the format that a filter or sort order looks for has no single color")
}

/// The color of a fill, or `None` for one that has several. An automatic color is white, as
/// `Interior.Color` has it.
fn fill_color(fill: &CellFill, colors: &WorkbookColors) -> Option<SoughtColor> {
    match fill {
        CellFill::None => Some(SoughtColor::None),
        CellFill::Pattern {
            pattern,
            foreground,
            ..
        } if pattern == "solid" => {
            let color = foreground.as_ref().and_then(|color| colors.rgb(color));
            Some(SoughtColor::Rgb(color.unwrap_or(values::WHITE)))
        }
        _ => None,
    }
}

pub(super) fn solid_fill(rgb: u32) -> CellFill {
    CellFill::Pattern {
        pattern: "solid".to_string(),
        foreground: Some(StyleColor::rgb(rgb)),
        background: None,
    }
}

impl ExcelRuntime {
    /// The cells of a range that have a look.
    fn cells_with_look(
        &self,
        place: Place,
        rect: Rect,
        look: Look,
    ) -> OmResult<BTreeSet<(u32, u32)>> {
        let runtime = self.runtime_workbook(place.workbook)?;
        let loaded = &runtime.loaded;
        let worksheet = runtime.worksheet(place.sheet_id)?;
        let colors = WorkbookColors::new(&loaded.support_parts);
        let rules = worksheet.conditional_formats_of(&[rect]);
        let context = self.calc_context(place.workbook)?;
        let mut evaluator = FormulaEvaluator::of_rules(&loaded.state, &context);
        let mut measures = RuleMeasures::default();
        let mut own_formats = BTreeMap::new();
        let mut rule_formats = BTreeMap::new();
        let unknown = |_| {
            OmError::unsupported(
                "a conditional format of the cells that a filter or sort order looks at cannot be evaluated",
            )
        };
        let mut found = BTreeSet::new();
        for key in (rect.row_first..=rect.row_last)
            .flat_map(|row| (rect.col_first..=rect.col_last).map(move |col| (row, col)))
        {
            if let Look::Icon(wanted) = look {
                let icon = evaluator
                    .icon_of(place.sheet_id, key, &rules, &mut measures, &colors)
                    .map_err(unknown)?;
                if icon.and_then(IconChoice::number) == wanted.number() {
                    found.insert(key);
                }
                continue;
            }
            let looks = evaluator
                .looks_of(place.sheet_id, key, &rules, &mut measures, &colors)
                .map_err(unknown)?;
            let style = worksheet.effective_style(key);
            let own: &CellFormat = own_formats
                .entry(style)
                .or_insert_with(|| loaded.cell_format(style));
            let (mut fill, mut font) = (&own.fill, own.font.color);
            let mut has_rule_font = false;
            let mut shown = None;
            if !looks.is_empty() {
                let shown = shown.insert(own.clone());
                // The rule that comes first has the last word.
                for look in looks.into_iter().rev() {
                    match look {
                        RuleLook::Color(color) => shown.fill = solid_fill(color),
                        RuleLook::Format(rule) => {
                            let stated = rule_formats
                                .entry(rule.key)
                                .or_insert_with(|| loaded.rule_format(&rule.format));
                            has_rule_font |= stated.font.color.is_some();
                            stated.apply(shown);
                        }
                    }
                }
                (fill, font) = (&shown.fill, shown.font.color);
            }
            let font_is = |wanted: u32, color: Option<StyleColor>| {
                color.and_then(|color| colors.rgb(&color)).unwrap_or(0) == wanted
            };
            let is_found = match look {
                Look::Fill(wanted) => fill_color(fill, &colors) == Some(wanted),
                Look::Font(wanted) => match worksheet.cells.get(&key).map(|cell| &cell.value) {
                    // A color that any part of the text has counts.
                    Some(CellValue::RichText(text)) if !has_rule_font => text_colors(text)
                        .into_iter()
                        .any(|color| font_is(wanted, color.or(font))),
                    _ => font_is(wanted, font),
                },
                Look::Icon(_) => false,
            };
            if is_found {
                found.insert(key);
            }
        }
        self.commit_calc_context(&context);
        Ok(found)
    }

    fn look_of_format(
        &self,
        workbook: WorkbookHandle,
        format: Option<u32>,
        is_font: bool,
    ) -> OmResult<Look> {
        let loaded = &self.runtime_workbook(workbook)?.loaded;
        let color = format.and_then(|format| loaded.sought_color(format));
        match color.ok_or_else(unknown_color)? {
            SoughtColor::Rgb(rgb) if is_font => Ok(Look::Font(rgb)),
            SoughtColor::None if is_font => Err(unknown_color()),
            color => Ok(Look::Fill(color)),
        }
    }

    /// What the criteria of a filter look for, or `None` where they are about values.
    pub(super) fn look_of_criteria(
        &self,
        workbook: WorkbookHandle,
        criteria: &FilterCriteria,
    ) -> OmResult<Option<Look>> {
        Ok(match criteria {
            FilterCriteria::Color { format, is_font } => {
                Some(self.look_of_format(workbook, *format, *is_font)?)
            }
            FilterCriteria::Icon(icon) => Some(Look::Icon(*icon)),
            _ => None,
        })
    }

    /// What a sort key puts first or last, or `None` where it is about values.
    pub(super) fn look_of_order(
        &self,
        workbook: WorkbookHandle,
        by: &SortBy,
    ) -> OmResult<Option<Look>> {
        let look = |format: &Option<u32>, is_font| {
            if format.is_none() {
                return Err(OmError::invalid_state(
                    "a sort order by color needs a color, which SortField.SortOnValue gives",
                ));
            }
            self.look_of_format(workbook, *format, is_font).map(Some)
        };
        match by {
            SortBy::Value => Ok(None),
            SortBy::CellColor(format) => look(format, false),
            SortBy::FontColor(format) => look(format, true),
            SortBy::Icon(icon) => Ok(Some(Look::Icon(*icon))),
        }
    }

    /// The rows, or the columns, of some cells whose cell in one column, or row, has a look.
    pub(super) fn lines_with_look(
        &self,
        place: Place,
        cells: Rect,
        by_column: bool,
        look: Look,
    ) -> OmResult<BTreeSet<u32>> {
        let found = self.cells_with_look(place, cells, look)?;
        Ok(found
            .into_iter()
            .map(|(row, col)| if by_column { col } else { row })
            .collect())
    }

    /// The criteria that look for something, for which the stylesheet may gain a format.
    pub(super) fn criteria_of_look(
        &mut self,
        workbook: WorkbookHandle,
        look: Look,
    ) -> OmResult<FilterCriteria> {
        let (color, is_font) = match look {
            Look::Fill(color) => (color, false),
            Look::Font(rgb) => (SoughtColor::Rgb(rgb), true),
            Look::Icon(icon) => return Ok(FilterCriteria::Icon(icon)),
        };
        let loaded = &mut self.editable_workbook(workbook)?.loaded;
        Ok(FilterCriteria::Color {
            format: Some(loaded.sought_color_format(color)?),
            is_font,
        })
    }

    /// The icon that an `Icon` object stands for.
    pub(super) fn icon_arg(&self, value: &OmValue, label: &str) -> OmResult<IconChoice> {
        let wrong = || {
            OmError::type_mismatch(format!(
                "{label} takes an icon, such as Workbook.IconSets(1).Item(1)"
            ))
        };
        let OmValue::Object(handle) = value else {
            return Err(wrong());
        };
        let RuntimeObjectKind::Look {
            part: LookPart::Icon(icon),
            ..
        } = self.runtime_object(*handle)?
        else {
            return Err(wrong());
        };
        Ok(icon)
    }

    pub(super) fn look_object(&mut self, workbook: WorkbookHandle, part: LookPart) -> OmValue {
        OmValue::Object(self.register_object(RuntimeObjectKind::Look { workbook, part }))
    }

    /// `IconSet.Item(Index)`.
    pub(super) fn icon_item(
        &mut self,
        workbook: WorkbookHandle,
        set: Option<u8>,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let ([index], Some(set)) = (args, set) else {
            return Err(OmError::invalid_argument(
                "IconSet.Item takes one Index argument, and the custom set has no items",
            ));
        };
        let place = super::arguments::position(index, "IconSet.Item Index", icon_count(set))?;
        let icon = IconChoice {
            set: Some(set),
            place: place as u8,
        };
        Ok(self.look_object(workbook, LookPart::Icon(icon)))
    }

    /// A member of an `Icon`, or of the object with the color that a filter or a sort key looks
    /// for, which is like the `Interior` or the `Font` of a cell.
    pub(crate) fn dispatch_get_look(
        &mut self,
        workbook: WorkbookHandle,
        part: LookPart,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        no_arguments(member, args)?;
        match member {
            "Application" => return Ok(OmValue::Object(self.root_application())),
            "Creator" => return Ok(number(XL_CREATOR_CODE)),
            _ => {}
        }
        let place = |sheet_id| Place { workbook, sheet_id };
        let look = match part {
            LookPart::Icon(icon) => {
                return match member {
                    "Index" => Ok(number(icon.number().unwrap_or(XL_ICON_NONE))),
                    "Parent" => {
                        let set = RuntimeObjectKind::IconSets {
                            workbook,
                            set: Some(icon.set),
                        };
                        Ok(OmValue::Object(self.register_object(set)))
                    }
                    _ => Err(OmError::unsupported(format!(
                        "Icon.{member} is not implemented"
                    ))),
                };
            }
            LookPart::FilterColor(sheet_id, owner, column) => {
                if member == "Parent" {
                    let part = FilterPart::Column(owner, column);
                    return Ok(self.filter_object(place(sheet_id), part));
                }
                let criteria = self.criteria_of_column(place(sheet_id), owner, column)?;
                self.look_of_criteria(workbook, &criteria)?
            }
            LookPart::SortColor(sheet_id, sorted, index) => {
                if member == "Parent" {
                    return Ok(self.sort_object(place(sheet_id), SortPart::Field(sorted, index)));
                }
                let by = self.sort_key(place(sheet_id), sorted, index)?.condition.by;
                self.look_of_order(workbook, &by)?
            }
        };
        let colors = WorkbookColors::new(&self.runtime_workbook(workbook)?.loaded.support_parts);
        let value =
            match look {
                Some(Look::Fill(color)) => {
                    let fill = match color {
                        SoughtColor::None => CellFill::None,
                        SoughtColor::Rgb(rgb) => solid_fill(rgb),
                    };
                    values::interior_value(&fill, &colors, member)?
                }
                Some(Look::Font(rgb)) if values::is_color_member(member) => Some(
                    values::color_value(Some(&StyleColor::rgb(rgb)), &colors, 0, member),
                ),
                _ => None,
            };
        value.ok_or_else(|| {
            OmError::unsupported(format!(
                "{member} of the color of a filter or sort order is not implemented"
            ))
        })
    }

    /// Sets the color that a sort key looks for: `SortField.SortOnValue.Color`.
    pub(crate) fn dispatch_set_look(
        &mut self,
        workbook: WorkbookHandle,
        part: LookPart,
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        no_arguments(member, args)?;
        let LookPart::SortColor(sheet_id, sorted, index) = part else {
            return Err(OmError::unsupported(format!(
                "{member} of an icon or of the color of a filter is not writable"
            )));
        };
        let place = Place { workbook, sheet_id };
        let is_font = match self.sort_key(place, sorted, index)?.condition.by {
            SortBy::CellColor(_) => false,
            SortBy::FontColor(_) => true,
            _ => {
                return Err(OmError::invalid_state(
                    "the sort field is not about a color any more",
                ));
            }
        };
        let label = format!("SortField.SortOnValue.{member}");
        let color = match member {
            "Color" | "ColorIndex" => {
                let is_none = member == "ColorIndex" && integer_arg(value, &label)? == XL_NONE;
                if is_none && !is_font {
                    SoughtColor::None
                } else {
                    let rgb = self.sought_rgb(workbook, member, value, &label)?;
                    SoughtColor::Rgb(rgb)
                }
            }
            "Pattern" if !is_font && integer_arg(value, &label)? == XL_NONE => SoughtColor::None,
            _ => {
                return Err(OmError::unsupported(format!(
                    "setting {label} to this value is not supported"
                )));
            }
        };
        self.in_one_edit(workbook, |runtime| {
            let loaded = &mut runtime.editable_workbook(workbook)?.loaded;
            let format = Some(loaded.sought_color_format(color)?);
            runtime.change_sort_field(place, sorted, index, |key| {
                key.condition.by = if is_font {
                    SortBy::FontColor(format)
                } else {
                    SortBy::CellColor(format)
                };
            })
        })
    }

    /// The color that a value of `Color` or `ColorIndex` means.
    pub(super) fn sought_rgb(
        &self,
        workbook: WorkbookHandle,
        kind: &str,
        value: &OmValue,
        label: &str,
    ) -> OmResult<u32> {
        let colors = WorkbookColors::new(&self.runtime_workbook(workbook)?.loaded.support_parts);
        let change = values::color_change(kind, value, &colors, label)?;
        values::changed_color(None, change, None)
            .and_then(|color| colors.rgb(&color))
            .ok_or_else(|| refused(label, "must be a color"))
    }
}
