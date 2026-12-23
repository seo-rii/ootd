//! `Range.DisplayFormat`: what the cells look like with their conditional formats.
//!
//! Color scales fill their cells. Data bars and icons are drawn over a cell and are not part of
//! its format. What a table or pivot table style gives a cell is not known here, so members that
//! such a style may decide are refused.

use super::super::super::calc::{CellFormats, FormulaEvaluator, RuleLook, RuleMeasures};
use super::super::super::{ExcelRuntime, RangeProjection, RuntimeObjectKind, XL_CREATOR_CODE};
use super::super::arguments::no_arguments;
use super::borders::BorderPlace;
use super::{Areas, CellFormatPart, areas, shared, values};
use excel_model::{ConditionalFormat, intersection, without};
use excel_xlsx::{BorderLine, CellFill, CellFormat, StyleColor, WorkbookColors};
use office_common::{OmError, OmResult, OmValue, RangeSet, Rect, StyleId, WorkbookHandle};
use std::collections::{BTreeMap, BTreeSet};

/// The most cells whose rules are evaluated one by one.
const MAX_DISPLAYED_CELLS: u64 = 1 << 16;

/// A look that cells have: a style of their own, and what their rules put over it.
struct Displayed {
    style: StyleId,
    format: CellFormat,
    /// The number format that a rule states.
    number_format: Option<String>,
    /// Whether a rule states a line.
    has_rule_line: bool,
}

impl ExcelRuntime {
    /// The different looks of the cells of some areas.
    fn displayed_formats(
        &self,
        workbook: WorkbookHandle,
        areas: &Areas,
    ) -> OmResult<Vec<Displayed>> {
        let runtime = self.runtime_workbook(workbook)?;
        let loaded = &runtime.loaded;
        let colors = WorkbookColors::new(&loaded.support_parts);
        let context = self.calc_context(workbook)?;
        let mut evaluator = FormulaEvaluator::of_rules(&loaded.state, &context);
        let mut plain = BTreeSet::new();
        let mut displayed = Vec::<Displayed>::new();
        let mut looks_of_rules = BTreeMap::new();
        let mut count = 0_u64;
        for (sheet_id, rect) in areas {
            let worksheet = runtime.worksheet(*sheet_id)?;
            let rules = worksheet.conditional_formats_of(&[*rect]);
            let ranges = rules
                .iter()
                .flat_map(|rule| &rule.ranges)
                .copied()
                .collect::<Vec<Rect>>();
            let others = without(&[*rect], &ranges);
            for rect in &others {
                plain.extend(worksheet.styles_in(*rect));
            }
            let mut measures = RuleMeasures::default();
            for rect in without(&[*rect], &others) {
                count += rect.checked_cell_count()?;
                if count > MAX_DISPLAYED_CELLS {
                    return Err(OmError::unsupported(format!(
                        "DisplayFormat of more than {MAX_DISPLAYED_CELLS} cells with conditional formats is not supported"
                    )));
                }
                for (row, col) in (rect.row_first..=rect.row_last)
                    .flat_map(|row| (rect.col_first..=rect.col_last).map(move |col| (row, col)))
                {
                    let looks = evaluator
                        .looks_of(*sheet_id, (row, col), &rules, &mut measures, &colors)
                        .map_err(|_| {
                            OmError::unsupported(
                                "DisplayFormat cannot evaluate a conditional format of the cells",
                            )
                        })?;
                    let style = worksheet.effective_style((row, col));
                    if looks.is_empty() {
                        plain.insert(style);
                        continue;
                    }
                    let mut look = Displayed {
                        style,
                        format: loaded.cell_format(style),
                        number_format: None,
                        has_rule_line: false,
                    };
                    // The rule that comes first has the last word.
                    for rule in looks.into_iter().rev() {
                        match rule {
                            RuleLook::Color(color) => {
                                look.format.fill = CellFill::Pattern {
                                    pattern: "solid".to_string(),
                                    foreground: Some(StyleColor::rgb(color)),
                                    background: None,
                                };
                            }
                            RuleLook::Format(rule) => {
                                let rule: &ConditionalFormat = rule;
                                let stated = looks_of_rules
                                    .entry((*sheet_id, rule.key))
                                    .or_insert_with(|| loaded.rule_format(&rule.format));
                                stated.apply(&mut look.format);
                                if stated.number_format.is_some() {
                                    look.number_format.clone_from(&stated.number_format);
                                }
                                let lines = &stated.borders;
                                look.has_rule_line |=
                                    [&lines.left, &lines.right, &lines.top, &lines.bottom]
                                        .iter()
                                        .any(|line| line.is_some());
                            }
                        }
                    }
                    let is_known = displayed.iter().any(|known| {
                        (&known.format, &known.number_format, known.has_rule_line)
                            == (&look.format, &look.number_format, look.has_rule_line)
                            && (known.style == look.style || look.number_format.is_some())
                    });
                    if !is_known {
                        displayed.push(look);
                    }
                }
            }
        }
        self.commit_calc_context(&context);
        displayed.extend(plain.into_iter().map(|style| Displayed {
            style,
            format: loaded.cell_format(style),
            number_format: None,
            has_rule_line: false,
        }));
        Ok(displayed)
    }

    /// Whether some of the cells may have a part of their look from the style of a table.
    fn has_table_look(&self, workbook: WorkbookHandle, areas: &Areas) -> OmResult<bool> {
        let runtime = self.runtime_workbook(workbook)?;
        for (sheet_id, rect) in areas {
            let owners = &runtime.worksheet(*sheet_id)?.structural_owners;
            let has_style = owners.tables.iter().any(|table| {
                let style = table.style.as_ref().and_then(|style| style.name.as_ref());
                style.is_some() && intersection(table.range, *rect).is_some()
            });
            if has_style
                || owners
                    .pivot_table_ranges
                    .iter()
                    .any(|pivot| pivot.overlaps(rect))
            {
                return Ok(true);
            }
        }
        Ok(false)
    }

    /// `Range.DisplayFormat`.
    pub(super) fn display_format(&mut self, workbook: WorkbookHandle, range: &RangeSet) -> OmValue {
        OmValue::Object(self.register_object(RuntimeObjectKind::DisplayFormat {
            workbook,
            range: range.clone(),
        }))
    }

    pub(crate) fn dispatch_get_display_format(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        if member == "Borders" && !args.is_empty() {
            return self.border_item(workbook, range, args, true);
        }
        no_arguments(&format!("DisplayFormat.{member}"), args)?;
        let part = match member {
            "Application" => return Ok(OmValue::Object(self.root_application())),
            "Creator" => return Ok(OmValue::Number(f64::from(XL_CREATOR_CODE))),
            "Parent" => {
                let range = self.register_range_set_handle(workbook, range.clone());
                return Ok(OmValue::Object(range.0));
            }
            "Font" => CellFormatPart::Font,
            "Interior" => CellFormatPart::Interior,
            "Borders" => CellFormatPart::Borders,
            "NumberFormat" | "NumberFormatLocal" => {
                let displayed = self.displayed_formats(workbook, &areas(range)?)?;
                let runtime = self.runtime_workbook(workbook)?;
                let formats = CellFormats::new(
                    runtime.loaded.support_parts.styles_summary.as_ref(),
                    self.calc_context(workbook)?,
                );
                return shared(displayed.into_iter().map(|look| {
                    let of_style = || formats.style_number_format(look.style).to_string();
                    Ok(OmValue::Text(look.number_format.unwrap_or_else(of_style)))
                }));
            }
            // Rules leave the rest as it is.
            _ if super::is_format_member(member) || member == "MergeCells" => {
                let value = self.dispatch_get_range_format(
                    workbook,
                    range,
                    RangeProjection::Cells,
                    member,
                    args,
                )?;
                return value.ok_or_else(|| {
                    OmError::unsupported(format!("DisplayFormat.{member} is not implemented"))
                });
            }
            _ => {
                return Err(OmError::unsupported(format!(
                    "DisplayFormat.{member} is not implemented"
                )));
            }
        };
        Ok(self.cell_format_object(workbook, range, part, true))
    }

    /// A member of the font, the fill, or the borders that the cells show.
    pub(super) fn displayed_member(
        &self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        part: CellFormatPart,
        member: &str,
    ) -> OmResult<OmValue> {
        let areas = areas(range)?;
        let displayed = self.displayed_formats(workbook, &areas)?;
        let runtime = self.runtime_workbook(workbook)?;
        let colors = WorkbookColors::new(&runtime.loaded.support_parts);
        let label = part.name();
        let unknown = || OmError::unsupported(format!("{label}.{member} is not implemented"));
        let hides_fill = part == CellFormatPart::Interior
            && displayed
                .iter()
                .all(|look| look.format.fill != CellFill::None);
        if !hides_fill && self.has_table_look(workbook, &areas)? {
            return Err(OmError::unsupported(format!(
                "DisplayFormat.{label} of cells that a table or pivot table style may format is not implemented"
            )));
        }
        let place = match part {
            CellFormatPart::Font => {
                return shared(displayed.iter().map(|look| {
                    values::font_value(&look.format.font, &colors, member).ok_or_else(unknown)
                }));
            }
            CellFormatPart::Interior => {
                return shared(displayed.iter().map(|look| {
                    values::interior_value(&look.format.fill, &colors, member)?.ok_or_else(unknown)
                }));
            }
            CellFormatPart::Borders => None,
            CellFormatPart::Border(place) => Some(place),
        };
        let lines = if displayed.iter().any(|look| look.has_rule_line) {
            self.displayed_lines(&areas, &displayed, place)?
        } else {
            runtime.lines_in(&areas, place)?
        };
        shared(
            lines.iter().map(|line| {
                values::border_value(line.as_ref(), &colors, member).ok_or_else(unknown)
            }),
        )
    }

    /// The lines of a cell whose rules draw some of them.
    fn displayed_lines(
        &self,
        areas: &Areas,
        displayed: &[Displayed],
        place: Option<BorderPlace>,
    ) -> OmResult<Vec<Option<BorderLine>>> {
        let ([(_, rect)], [look]) = (&areas[..], displayed) else {
            return Err(several_lines());
        };
        if rect.checked_cell_count()? != 1 {
            return Err(several_lines());
        }
        let lines = &look.format.borders;
        let all = [&lines.left, &lines.right, &lines.top, &lines.bottom];
        let line = match place {
            None => return Ok(all.into_iter().cloned().collect()),
            Some(BorderPlace::Left | BorderPlace::EdgeLeft) => all[0],
            Some(BorderPlace::Right | BorderPlace::EdgeRight) => all[1],
            Some(BorderPlace::Top | BorderPlace::EdgeTop) => all[2],
            Some(BorderPlace::Bottom | BorderPlace::EdgeBottom) => all[3],
            Some(_) => return Err(several_lines()),
        };
        Ok(vec![line.clone()])
    }
}

fn several_lines() -> OmError {
    OmError::unsupported(
        "DisplayFormat.Borders where a conditional format draws lines is implemented for the sides of a single cell",
    )
}
