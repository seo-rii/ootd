//! `Sheets`, `Worksheets`, and `Charts` of a workbook, and groups of sheets such as
//! `Sheets(Array("Plan", "Data"))`.

use super::super::{
    ExcelRuntime, RuntimeObjectKind, XL_CREATOR_CODE, XL_SHEET_TYPE_CHART, coerce_positive_index,
    coerce_sheet_visibility, sheet_visibility_to_excel_value, unsupported_execution_backend,
    validate_print_out_args, validate_print_preview_args,
};
use super::arguments::{argument, at_most, bool_arg, integer_arg, no_arguments, number, refused};
use super::presentation::undecoded_chart_sheet;
use office_common::{
    OmArray, OmError, OmErrorCode, OmResult, OmValue, SheetId, SheetKind, SheetVisibility,
    WorkbookHandle, WorksheetModel,
};

/// The kinds of sheets that a collection lists.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum SheetsKind {
    Worksheets,
    Sheets,
    Charts,
}

impl SheetsKind {
    fn name(self) -> &'static str {
        match self {
            Self::Worksheets => "Worksheets",
            Self::Sheets => "Sheets",
            Self::Charts => "Charts",
        }
    }

    fn includes(self, kind: SheetKind) -> bool {
        match self {
            Self::Worksheets => kind == SheetKind::Worksheet,
            Self::Sheets => true,
            Self::Charts => kind == SheetKind::ChartSheet,
        }
    }
}

/// The sheets of a collection.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct RuntimeSheets {
    kind: SheetsKind,
    /// The sheets that were picked, in the order in which they were, or nothing for all of them.
    group: Option<Vec<SheetId>>,
}

/// How `FillAcrossSheets` copies cells.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Fill {
    All,
    Contents,
    Formats,
}

impl ExcelRuntime {
    /// `Sheets`, `Worksheets`, or `Charts` of a workbook, or what an index picks from it.
    pub(super) fn sheets_member(
        &mut self,
        workbook: WorkbookHandle,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let kind = match member {
            "Worksheets" => SheetsKind::Worksheets,
            "Charts" => SheetsKind::Charts,
            _ => SheetsKind::Sheets,
        };
        let sheets = RuntimeSheets { kind, group: None };
        let handle = self.register_object(RuntimeObjectKind::SheetsCollection { workbook, sheets });
        if args.is_empty() {
            Ok(OmValue::Object(handle))
        } else {
            self.dispatch_invoke(handle, "Item", args)
        }
    }

    /// The sheets that are selected together in a workbook.
    pub(super) fn selected_sheets(&mut self, workbook: WorkbookHandle) -> OmResult<OmValue> {
        let selected = self
            .runtime_workbook(workbook)?
            .loaded
            .state
            .selected_sheets();
        self.sheet_group(workbook, SheetsKind::Sheets, selected)
    }

    fn sheet_group(
        &mut self,
        workbook: WorkbookHandle,
        kind: SheetsKind,
        group: Vec<SheetId>,
    ) -> OmResult<OmValue> {
        let sheets = RuntimeSheets {
            kind,
            group: Some(group),
        };
        let group = RuntimeObjectKind::SheetsCollection { workbook, sheets };
        Ok(OmValue::Object(self.register_object(group)))
    }

    /// The sheets of a collection in its order.
    fn listed_sheets(
        &self,
        workbook: WorkbookHandle,
        sheets: &RuntimeSheets,
    ) -> OmResult<Vec<WorksheetModel>> {
        let all = self.runtime_workbook(workbook)?.loaded.state.worksheets();
        let Some(group) = &sheets.group else {
            let listed = all.iter().filter(|sheet| sheets.kind.includes(sheet.kind));
            return Ok(listed.cloned().collect());
        };
        let found = group.iter().map(|id| {
            let sheet = all.iter().find(|sheet| sheet.id == *id).cloned();
            sheet.ok_or_else(|| {
                let name = sheets.kind.name();
                OmError::new(
                    OmErrorCode::NotFound,
                    format!("a sheet of this {name} is not there any more"),
                )
            })
        });
        found.collect()
    }

    /// The sheets of a collection that is not empty, in the order of the workbook.
    fn sheets_in_order(
        &self,
        workbook: WorkbookHandle,
        sheets: &RuntimeSheets,
    ) -> OmResult<Vec<SheetId>> {
        let listed = self.listed_sheets(workbook, sheets)?;
        if listed.is_empty() {
            return Err(OmError::new(
                OmErrorCode::NotFound,
                format!("{} collection is empty", sheets.kind.name()),
            ));
        }
        let all = self.runtime_workbook(workbook)?.loaded.state.worksheets();
        let ids = all.iter().map(|sheet| sheet.id);
        let is_listed = |id: &SheetId| listed.iter().any(|sheet| sheet.id == *id);
        Ok(ids.filter(is_listed).collect())
    }

    pub(crate) fn dispatch_get_sheets(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &RuntimeSheets,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let name = sheets.kind.name();
        let label = format!("{name}.{member}");
        self.focus_member_supported(name, member, false)?;
        if member == "Item" {
            return self.pick_sheets(workbook, sheets, args);
        }
        let value = match member {
            "Count" => {
                let count = self.listed_sheets(workbook, sheets)?.len();
                number(u32::try_from(count).unwrap_or(u32::MAX))
            }
            "Parent" => OmValue::Object(workbook.0),
            "Application" => OmValue::Object(self.root_application()),
            "Creator" => number(XL_CREATOR_CODE),
            "Visible" => {
                let listed = self.listed_sheets(workbook, sheets)?;
                let mut values = listed
                    .iter()
                    .map(|sheet| sheet_visibility_to_excel_value(sheet.visibility));
                match values.next() {
                    None => OmValue::Empty,
                    Some(first) if values.all(|value| value == first) => number(first),
                    Some(_) => OmValue::Null,
                }
            }
            _ => {
                return Err(OmError::unsupported(format!("{label} is not implemented")));
            }
        };
        no_arguments(&label, args)?;
        Ok(value)
    }

    /// The sheet with a place or a name in the collection, or the group of several.
    fn pick_sheets(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &RuntimeSheets,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let name = sheets.kind.name();
        let [index] = args else {
            return Err(OmError::invalid_argument(format!(
                "{name}.Item expects a sheet index, a name, or an array of them"
            )));
        };
        let listed = self.listed_sheets(workbook, sheets)?;
        if let OmValue::Array(OmArray { values, .. }) = index {
            let mut group = Vec::new();
            for value in values {
                let sheet = picked_sheet(&listed, name, value)?;
                if !group.contains(&sheet.id) {
                    group.push(sheet.id);
                }
            }
            if group.is_empty() {
                return Err(refused(&format!("{name}.Item"), "got an empty array"));
            }
            return self.sheet_group(workbook, sheets.kind, group);
        }
        let sheet = picked_sheet(&listed, name, index)?.id;
        Ok(OmValue::Object(match sheets.kind {
            SheetsKind::Worksheets => self.register_worksheet_handle(workbook, sheet).0,
            SheetsKind::Sheets => self.register_sheet_object_handle(workbook, sheet)?,
            SheetsKind::Charts => {
                let state = &self.runtime_workbook(workbook)?.loaded.state;
                let binding = state.chart_sheets.get(&sheet);
                let chart_id = binding.ok_or_else(undecoded_chart_sheet)?.chart_id;
                self.register_chart_handle(workbook, chart_id)
            }
        }))
    }

    pub(crate) fn dispatch_set_sheets(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &RuntimeSheets,
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        let label = format!("{}.{member}", sheets.kind.name());
        no_arguments(&label, args)?;
        if member != "Visible" {
            return Err(OmError::unsupported(format!("{label} is not writable")));
        }
        let visibility = coerce_sheet_visibility(value.clone())?;
        let listed = self.listed_sheets(workbook, sheets)?;
        let runtime = self.runtime_workbook(workbook)?;
        if runtime.read_only {
            return Err(OmError::invalid_state("cannot modify a read-only workbook"));
        }
        let is_visible = |sheet: &&WorksheetModel| sheet.visibility == SheetVisibility::Visible;
        let is_listed = |sheet: &WorksheetModel| listed.iter().any(|other| other.id == sheet.id);
        let mut others = runtime.loaded.state.worksheets().iter();
        if visibility != SheetVisibility::Visible
            && listed.iter().any(|sheet| is_visible(&sheet))
            && !others.any(|sheet| is_visible(&sheet) && !is_listed(sheet))
        {
            return Err(OmError::invalid_state(
                "cannot hide the last visible worksheet in a workbook",
            ));
        }
        for sheet in listed {
            let sheet = self.register_worksheet_handle(workbook, sheet.id).0;
            self.dispatch_set(sheet, "Visible", value.clone(), &[])?;
        }
        Ok(())
    }

    pub(crate) fn dispatch_invoke_sheets(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &RuntimeSheets,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let name = sheets.kind.name();
        let label = format!("{name}.{member}");
        self.focus_member_supported(name, member, false)?;
        match member {
            "Add" => self.add_to_sheets(workbook, sheets.kind, args),
            "Delete" => {
                no_arguments(&label, args)?;
                if self.listed_sheets(workbook, sheets)?.is_empty() {
                    return Ok(OmValue::Bool(true));
                }
                let listed = self.sheets_in_order(workbook, sheets)?;
                self.ensure_sheet_block_can_be_deleted_from_workbook(workbook, &listed)?;
                if self.display_alerts {
                    return Ok(OmValue::Bool(false));
                }
                self.in_one_edit(workbook, |runtime| {
                    for sheet in listed {
                        runtime.delete_worksheet(workbook, sheet, false)?;
                    }
                    Ok(OmValue::Bool(true))
                })
            }
            "Copy" => {
                at_most(&label, args, 2)?;
                let listed = self.sheets_in_order(workbook, sheets)?;
                let place =
                    self.worksheet_placement_target(workbook, args.first(), args.get(1), &label)?;
                if let Some((target, index)) = place {
                    self.copy_sheets(workbook, &listed, target, index)?;
                } else {
                    self.copy_sheets_to_new_workbook(workbook, &listed)?;
                }
                Ok(OmValue::Empty)
            }
            "Move" => {
                at_most(&label, args, 2)?;
                let listed = self.sheets_in_order(workbook, sheets)?;
                let place =
                    self.worksheet_placement_target(workbook, args.first(), args.get(1), &label)?;
                self.move_sheets(workbook, &listed, place)?;
                if place.is_some_and(|(target, _)| target == workbook) {
                    self.show_sheet(workbook, listed[0])?;
                }
                Ok(OmValue::Empty)
            }
            "Select" => {
                at_most(&label, args, 1)?;
                let replaces = argument(args, 0)
                    .map(|value| bool_arg(value, &format!("{label} Replace")))
                    .transpose()?
                    .unwrap_or(true);
                self.sheets_in_order(workbook, sheets)?;
                let listed = self.listed_sheets(workbook, sheets)?;
                let listed = listed.iter().map(|sheet| sheet.id).collect::<Vec<_>>();
                self.select_sheets(workbook, &listed, replaces, &label)?;
                Ok(OmValue::Empty)
            }
            "FillAcrossSheets" => self.fill_across_sheets(workbook, sheets, &label, args),
            "PrintPreview" | "PrintOut" => {
                match member {
                    "PrintPreview" => validate_print_preview_args(args, name)?,
                    _ => validate_print_out_args(args, name)?,
                }
                self.listed_sheets(workbook, sheets)?;
                Err(unsupported_execution_backend(name, member, "print"))
            }
            "Item" => self.pick_sheets(workbook, sheets, args),
            _ => Err(OmError::unsupported(format!(
                "{label} is not implemented as a method"
            ))),
        }
    }

    fn add_to_sheets(
        &mut self,
        workbook: WorkbookHandle,
        kind: SheetsKind,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let mut args = args.to_vec();
        if kind == SheetsKind::Charts {
            at_most("Charts.Add", &args, 3)?;
            args.resize(3, OmValue::Missing);
            args.push(number(XL_SHEET_TYPE_CHART));
        }
        let added = self.add_worksheet(workbook, &args)?;
        let RuntimeObjectKind::Worksheet { sheet_id, .. } = self.runtime_object(added.0)? else {
            return Err(OmError::invalid_state(format!(
                "{}.Add did not create a sheet",
                kind.name()
            )));
        };
        Ok(OmValue::Object(
            self.register_sheet_object_handle(workbook, sheet_id)?,
        ))
    }

    /// Copies cells of one of the worksheets to the same place on the others.
    fn fill_across_sheets(
        &mut self,
        workbook: WorkbookHandle,
        sheets: &RuntimeSheets,
        label: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        at_most(label, args, 2)?;
        let Some(OmValue::Object(source)) = argument(args, 0) else {
            return Err(OmError::type_mismatch(format!("{label} expects a Range")));
        };
        let RuntimeObjectKind::Range {
            workbook: source_workbook,
            range,
            ..
        } = self.runtime_object(*source)?
        else {
            return Err(OmError::type_mismatch(format!("{label} expects a Range")));
        };
        let fill = argument(args, 1)
            .map(|value| integer_arg(value, &format!("{label} Type")))
            .transpose()?;
        let fill = match fill {
            None | Some(-4104) => Fill::All,
            Some(2) => Fill::Contents,
            Some(-4122) => Fill::Formats,
            Some(_) => return Err(refused(&format!("{label} Type"), "is no XlFillWith")),
        };
        let (from, areas) = Self::range_set_single_sheet_rects(&range)?;
        let listed = self.listed_sheets(workbook, sheets)?;
        let is_source = |sheet: &WorksheetModel| sheet.id == from;
        if source_workbook != workbook || !listed.iter().any(is_source) {
            return Err(refused(label, "expects a range on one of the worksheets"));
        }
        if listed
            .iter()
            .any(|sheet| sheet.kind != SheetKind::Worksheet)
        {
            return Err(OmError::unsupported(format!("{label} expects worksheets")));
        }
        self.in_one_edit(workbook, |runtime| {
            let place = OmValue::Object;
            for sheet in listed.iter().filter(|sheet| !is_source(sheet)) {
                for &area in &areas {
                    let source = runtime.register_range_handle(workbook, from, area).0;
                    let target = runtime.register_range_handle(workbook, sheet.id, area).0;
                    if fill == Fill::All {
                        runtime.dispatch_invoke(source, "Copy", &[place(target)])?;
                        continue;
                    }
                    const FORMULAS: i32 = -4123;
                    const FORMATS: i32 = -4122;
                    let kind = match fill {
                        Fill::Contents => FORMULAS,
                        _ => FORMATS,
                    };
                    runtime.dispatch_invoke(source, "Copy", &[])?;
                    runtime.dispatch_invoke(target, "PasteSpecial", &[number(kind)])?;
                }
            }
            runtime.finish_edit(workbook, false)?;
            Ok(OmValue::Empty)
        })
    }

    /// Makes several changes of a workbook as if they were one: all of them, or none.
    pub(super) fn in_one_edit<T>(
        &mut self,
        workbook: WorkbookHandle,
        edit: impl FnOnce(&mut Self) -> OmResult<T>,
    ) -> OmResult<T> {
        let snapshot = self.begin_runtime_workbook_mutation(workbook)?;
        let result = edit(self);
        if result.is_err() {
            self.rollback_runtime_workbook_mutation(snapshot);
        }
        result
    }
}

/// The sheet that an index or a name means among those of a collection.
fn picked_sheet<'s>(
    listed: &'s [WorksheetModel],
    collection: &str,
    value: &OmValue,
) -> OmResult<&'s WorksheetModel> {
    let found = match value {
        OmValue::Number(index) => {
            let index = coerce_positive_index(*index, &format!("{collection}.Item index"))?;
            listed.get(index as usize - 1)
        }
        OmValue::Text(name) => {
            let name = name.to_lowercase();
            listed
                .iter()
                .find(|sheet| sheet.name.to_lowercase() == name)
        }
        _ => {
            return Err(OmError::type_mismatch(format!(
                "{collection}.Item expects a numeric index or sheet name"
            )));
        }
    };
    found.ok_or_else(|| {
        OmError::new(
            OmErrorCode::NotFound,
            format!("{collection} item not found"),
        )
    })
}
