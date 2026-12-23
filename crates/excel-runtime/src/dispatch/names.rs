use super::super::calc::FormulaEvaluator;
use super::super::{
    ExcelRuntime, RuntimeNamesScope, XL_CREATOR_CODE, coerce_optional_bool_arg, coerce_u32_arg,
    convert_formula_a1_to_r1c1, convert_formula_r1c1_to_a1, om_value_is_omitted,
    runtime_name_scope, shift_formula_a1_references_wrapping,
};
use excel_model::{DrawingObjectModel, WorkbookState, resolve_chart_source_reference_with_names};
use office_common::{
    DefinedNameId, DefinedNameMetadata, FormulaSource, NameScope, NameValidationMode, OmError,
    OmErrorCode, OmResult, OmValue, WorkbookHandle, sheet_qualifier_text,
};
use std::collections::BTreeMap;

/// Resolves what the charts of a workbook show again after its names changed.
pub(crate) fn refresh_chart_sources(state: &mut WorkbookState) {
    let workbook_id = state.model().id;
    let display_name = state.model().display_name.clone();
    let worksheets = state.worksheets().to_vec();
    let mut sheets = state
        .chart_sheets
        .iter()
        .map(|(sheet_id, binding)| (binding.chart_id, *sheet_id))
        .collect::<BTreeMap<_, _>>();
    for drawing in state.drawings.values() {
        for object in &drawing.objects {
            if let DrawingObjectModel::ChartFrame(chart) = object {
                sheets.insert(chart.chart_id, drawing.host_sheet_id);
            }
        }
    }
    for chart in state.charts.values_mut() {
        let current_sheet = sheets.get(&chart.id).copied();
        let sources = chart.series.iter_mut().flat_map(|series| {
            [
                &mut series.name,
                &mut series.x_values,
                &mut series.values,
                &mut series.bubble_size,
            ]
        });
        for source in sources.flatten() {
            source.resolved = resolve_chart_source_reference_with_names(
                source.raw.text.as_str(),
                workbook_id,
                Some(&display_name),
                &worksheets,
                &state.defined_names,
                current_sheet,
            );
        }
    }
}

/// The names that Excel keeps with the prefix `_xlnm.` and shows without it.
const PRINT_NAMES: [&str; 2] = ["Print_Area", "Print_Titles"];

impl ExcelRuntime {
    /// The worksheet that a print area or titles are for: that of the names, or the one that the
    /// references are on.
    fn printed_scope(
        &self,
        workbook: WorkbookHandle,
        scope: RuntimeNamesScope,
        formula: &str,
    ) -> OmResult<NameScope> {
        if let RuntimeNamesScope::Worksheet(sheet_id) = scope {
            return Ok(NameScope::Worksheet(sheet_id));
        }
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        let sheet_id = self.active_sheet_id(workbook)?;
        let context = self.calc_context(workbook)?;
        let areas =
            FormulaEvaluator::new(state, &context).evaluate_reference_text(sheet_id, formula);
        self.commit_calc_context(&context);
        let mut sheets = areas
            .unwrap_or_default()
            .into_iter()
            .map(|(sheet, _)| sheet);
        match sheets.next() {
            Some(first) if sheets.all(|sheet| sheet == first) => Ok(NameScope::Worksheet(first)),
            _ => Err(OmError::unsupported(
                "Names.Add makes print areas and titles for references to one worksheet",
            )),
        }
    }

    /// Splits a name as programs write it: `Total`, or `Sheet1!Total` for the name of a worksheet,
    /// or `Book1.xlsx!Total` for one of the workbook.
    pub(crate) fn split_name(
        &self,
        workbook: WorkbookHandle,
        text: &str,
    ) -> OmResult<(Option<NameScope>, String)> {
        let Some((qualifier, name)) = text.rsplit_once('!') else {
            return Ok((None, text.to_string()));
        };
        let quoted = qualifier.strip_prefix('\'');
        let quoted = quoted.and_then(|name| name.strip_suffix('\''));
        let owner = quoted.map_or_else(|| qualifier.to_string(), |name| name.replace("''", "'"));
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        let is_owner = |name: &str| name.to_lowercase() == owner.to_lowercase();
        let sheet = state
            .worksheets()
            .iter()
            .find(|sheet| is_owner(&sheet.name));
        let scope = match sheet {
            Some(sheet) => NameScope::Worksheet(sheet.id),
            None if is_owner(&state.model().display_name) => NameScope::Workbook,
            None => {
                return Err(OmError::invalid_argument(format!(
                    "'{owner}' in a name is neither a sheet nor the workbook"
                )));
            }
        };
        Ok((Some(scope), name.to_string()))
    }

    /// The name that a program means. Without a sheet, a name of the active sheet comes before one
    /// of the workbook.
    fn name_as_written(
        &self,
        workbook: WorkbookHandle,
        names: RuntimeNamesScope,
        text: &str,
    ) -> OmResult<Option<DefinedNameId>> {
        let (scope, name) = self.split_name(workbook, text)?;
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        let found = match (names, scope) {
            (RuntimeNamesScope::Workbook, None) => {
                let active = self.active_sheet_id(workbook).ok();
                state.defined_names.lookup_formula_name(active, &name)
            }
            (_, scope) => {
                let own = runtime_name_scope(names);
                let scope = scope.unwrap_or(own);
                let is_listed = own == NameScope::Workbook || own == scope;
                let found = state
                    .defined_names
                    .lookup_formula_name_in_scope(scope, &name);
                found.filter(|_| is_listed)
            }
        };
        Ok(found.map(|name| name.id))
    }

    /// Gives a built-in name, such as a print area, a formula, or takes it out where that is empty.
    pub(super) fn set_built_in_name(
        &mut self,
        workbook: WorkbookHandle,
        scope: NameScope,
        name: &str,
        formula: String,
    ) -> OmResult<()> {
        let runtime = self.editable_workbook(workbook)?;
        let names = &mut runtime.loaded.state.defined_names;
        let old = names.lookup_in_scope(scope, name).map(|name| name.id);
        let refers_to = FormulaSource {
            text: formula,
            is_r1c1: false,
        };
        let changed = match old {
            None if refers_to.text.is_empty() => false,
            None => {
                let mode = NameValidationMode::PreserveLoadedInvalid;
                names.add(scope, name, refers_to, mode)?;
                true
            }
            Some(old) if refers_to.text.is_empty() => {
                names.remove_by_id(old)?;
                true
            }
            Some(old) => names.set_refers_to_by_id(old, refers_to)?,
        };
        if changed {
            refresh_chart_sources(&mut runtime.loaded.state);
            runtime.mark_semantic_dirty();
        }
        Ok(())
    }

    pub(crate) fn dispatch_get_names(
        &mut self,
        workbook: WorkbookHandle,
        scope: RuntimeNamesScope,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        self.focus_member_supported("Names", member, false)?;

        match member {
            "Count" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Names.Count does not accept arguments",
                    ));
                }
                Ok(OmValue::Number(
                    self.names_in_scope(workbook, scope)?.len() as f64
                ))
            }
            "Item" => self.dispatch_invoke_names(workbook, scope, member, args),
            "Application" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Names.Application does not accept arguments",
                    ));
                }
                Ok(OmValue::Object(self.root_application()))
            }
            "Creator" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Names.Creator does not accept arguments",
                    ));
                }
                Ok(OmValue::Number(f64::from(XL_CREATOR_CODE)))
            }
            "Parent" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Names.Parent does not accept arguments",
                    ));
                }
                match scope {
                    RuntimeNamesScope::Workbook => Ok(OmValue::Object(workbook.0)),
                    RuntimeNamesScope::Worksheet(sheet_id) => Ok(OmValue::Object(
                        self.register_worksheet_handle(workbook, sheet_id).0,
                    )),
                }
            }
            _ => Err(OmError::unsupported(format!(
                "Names.{member} is not implemented"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_names(
        &mut self,
        workbook: WorkbookHandle,
        scope: RuntimeNamesScope,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        self.focus_member_supported("Names", member, false)?;

        match member {
            "Item" => {
                let given = |place: usize| args.get(place).filter(|arg| !om_value_is_omitted(arg));
                let (index, refers_to) = match (given(0), given(1), given(2)) {
                    (Some(index), None, None) | (None, Some(index), None) => (Some(index), None),
                    (None, None, Some(refers_to)) if args.len() == 3 => (None, Some(refers_to)),
                    _ => {
                        return Err(OmError::invalid_argument(
                            "Names.Item expects one of Index, IndexLocal, and RefersTo",
                        ));
                    }
                };
                let not_found = |what: &str| {
                    OmError::new(OmErrorCode::NotFound, format!("{what} was not found"))
                };
                let name_id = match (index, refers_to) {
                    (Some(OmValue::Text(name)), _) => self
                        .name_as_written(workbook, scope, name)?
                        .ok_or_else(|| not_found(&format!("defined name '{name}'")))?,
                    (Some(index @ OmValue::Number(_)), _) => {
                        let index = coerce_u32_arg(index, "Names.Item index")? as usize;
                        let names = self.names_in_scope(workbook, scope)?;
                        let name = index.checked_sub(1).and_then(|index| names.get(index));
                        *name.ok_or_else(|| {
                            OmError::invalid_argument("Names.Item index is out of bounds")
                        })?
                    }
                    (None, Some(OmValue::Text(refers_to))) => {
                        let mut found = None;
                        for name_id in self.names_in_scope(workbook, scope)? {
                            let text =
                                self.dispatch_get_name(workbook, name_id, "RefersTo", &[])?;
                            let OmValue::Text(text) = text else {
                                continue;
                            };
                            let wanted = refers_to.trim_start_matches('=');
                            if text.trim_start_matches('=').eq_ignore_ascii_case(wanted) {
                                found = Some(name_id);
                                break;
                            }
                        }
                        found.ok_or_else(|| not_found(&format!("a name for '{refers_to}'")))?
                    }
                    _ => {
                        return Err(OmError::type_mismatch(
                            "Names.Item expects a name string or numeric index",
                        ));
                    }
                };
                Ok(OmValue::Object(
                    self.register_name_handle(workbook, name_id),
                ))
            }
            "Add" => {
                if args.len() < 2 || args.len() > 11 {
                    return Err(OmError::invalid_argument(
                        "Names.Add expects Name, RefersTo, and optional Visible, MacroType, ShortcutKey, Category, NameLocal, RefersToLocal, CategoryLocal, RefersToR1C1, and RefersToR1C1Local arguments",
                    ));
                }
                let name_local = match args.get(6) {
                    None | Some(OmValue::Missing | OmValue::Empty | OmValue::Null) => None,
                    Some(OmValue::Text(name)) => Some(name.clone()),
                    Some(_) => {
                        return Err(OmError::type_mismatch(
                            "Names.Add NameLocal expects a string when provided",
                        ));
                    }
                };
                let name = match (&args[0], name_local) {
                    (OmValue::Text(name), None) => name.clone(),
                    (OmValue::Missing | OmValue::Empty | OmValue::Null, Some(name)) => name,
                    (OmValue::Text(_), Some(_)) => {
                        return Err(OmError::invalid_argument(
                            "Names.Add accepts only one of Name and NameLocal",
                        ));
                    }
                    _ => {
                        return Err(OmError::type_mismatch(
                            "Names.Add Name expects a string unless NameLocal is provided",
                        ));
                    }
                };
                let refers_to_local = match args.get(7) {
                    None | Some(OmValue::Missing | OmValue::Empty | OmValue::Null) => None,
                    Some(OmValue::Text(refers_to)) => {
                        Some(refers_to.trim_start_matches('=').to_string())
                    }
                    Some(_) => {
                        return Err(OmError::type_mismatch(
                            "Names.Add RefersToLocal expects a string when provided",
                        ));
                    }
                };
                let refers_to_a1 = match (&args[1], refers_to_local) {
                    (OmValue::Text(refers_to), None) => {
                        Some(refers_to.trim_start_matches('=').to_string())
                    }
                    (OmValue::Missing | OmValue::Empty | OmValue::Null, Some(refers_to)) => {
                        Some(refers_to)
                    }
                    (OmValue::Text(_), Some(_)) => {
                        return Err(OmError::invalid_argument(
                            "Names.Add accepts only one of RefersTo and RefersToLocal",
                        ));
                    }
                    (OmValue::Missing | OmValue::Empty | OmValue::Null, None) => None,
                    _ => {
                        return Err(OmError::type_mismatch(
                            "Names.Add RefersTo expects a string unless RefersToLocal or RefersToR1C1 is provided",
                        ));
                    }
                };
                let refers_to_r1c1_local = match args.get(10) {
                    None | Some(OmValue::Missing | OmValue::Empty | OmValue::Null) => None,
                    Some(OmValue::Text(refers_to)) => {
                        Some(refers_to.trim_start_matches('=').to_string())
                    }
                    Some(_) => {
                        return Err(OmError::type_mismatch(
                            "Names.Add RefersToR1C1Local expects a string when provided",
                        ));
                    }
                };
                let refers_to_r1c1_direct = match args.get(9) {
                    None | Some(OmValue::Missing | OmValue::Empty | OmValue::Null) => None,
                    Some(OmValue::Text(refers_to)) => {
                        Some(refers_to.trim_start_matches('=').to_string())
                    }
                    Some(_) => {
                        return Err(OmError::type_mismatch(
                            "Names.Add RefersToR1C1 expects a string when provided",
                        ));
                    }
                };
                let refers_to_r1c1 = match (refers_to_r1c1_direct, refers_to_r1c1_local) {
                    (Some(_), Some(_)) => {
                        return Err(OmError::invalid_argument(
                            "Names.Add accepts only one of RefersToR1C1 and RefersToR1C1Local",
                        ));
                    }
                    (Some(refers_to), None) | (None, Some(refers_to)) => Some(refers_to),
                    (None, None) => None,
                };
                let (refers_to, is_r1c1) = match (refers_to_a1, refers_to_r1c1) {
                    (Some(refers_to), None) => (refers_to, false),
                    (None, Some(refers_to)) => (refers_to, true),
                    (Some(_), Some(_)) => {
                        return Err(OmError::invalid_argument(
                            "Names.Add accepts only one A1 or R1C1 reference argument",
                        ));
                    }
                    (None, None) => {
                        return Err(OmError::type_mismatch(
                            "Names.Add expects RefersTo, RefersToLocal, RefersToR1C1, or RefersToR1C1Local",
                        ));
                    }
                };
                let visible = args
                    .get(2)
                    .map(|value| coerce_optional_bool_arg(value, true, "Names.Add Visible"))
                    .transpose()?
                    .unwrap_or(true);
                let macro_type = match args.get(3) {
                    None | Some(OmValue::Missing | OmValue::Empty | OmValue::Null) => 3,
                    Some(value) => coerce_u32_arg(value, "Names.Add MacroType")?,
                };
                if !matches!(macro_type, 1 | 2 | 3) {
                    return Err(OmError::invalid_argument(
                        "Names.Add MacroType supports 1, 2, 3, or omitted",
                    ));
                }
                let shortcut_key = match args.get(4) {
                    None | Some(OmValue::Missing | OmValue::Empty | OmValue::Null) => None,
                    Some(OmValue::Text(shortcut_key)) => {
                        let mut chars = shortcut_key.chars();
                        match (chars.next(), chars.next()) {
                            (Some(ch), None) if ch.is_ascii_alphabetic() => {
                                Some(shortcut_key.clone())
                            }
                            _ => {
                                return Err(OmError::invalid_argument(
                                    "Names.Add ShortcutKey expects a single letter",
                                ));
                            }
                        }
                    }
                    Some(_) => {
                        return Err(OmError::type_mismatch(
                            "Names.Add ShortcutKey expects a string when provided",
                        ));
                    }
                };
                if shortcut_key.is_some() && macro_type != 2 {
                    return Err(OmError::invalid_argument(
                        "Names.Add ShortcutKey applies only when MacroType is 2",
                    ));
                }
                let category_arg = match (
                    args.get(5).filter(|value| !om_value_is_omitted(value)),
                    args.get(8).filter(|value| !om_value_is_omitted(value)),
                ) {
                    (None, None) => None,
                    (Some(_), Some(_)) => {
                        return Err(OmError::invalid_argument(
                            "Names.Add accepts only one of Category and CategoryLocal",
                        ));
                    }
                    (Some(value), None) => Some((value, "Names.Add Category")),
                    (None, Some(value)) => Some((value, "Names.Add CategoryLocal")),
                };
                let function_group_id = if let Some((value, label)) = category_arg {
                    if !matches!(macro_type, 1 | 2) {
                        return Err(OmError::invalid_argument(
                            "Names.Add Category applies only when MacroType is 1 or 2",
                        ));
                    }
                    match value {
                        OmValue::Number(_) => Some(coerce_u32_arg(value, label)?),
                        OmValue::Text(category) => {
                            let normalized = category.trim().to_ascii_lowercase();
                            let category_id = match normalized.as_str() {
                                "financial" => 1,
                                "date and time" | "date & time" => 2,
                                "math and trig" | "math & trig" => 3,
                                "statistical" => 4,
                                "lookup and reference" | "lookup & reference" => 5,
                                "database" => 6,
                                "text" => 7,
                                "logical" => 8,
                                "information" => 9,
                                "commands" | "command" => 10,
                                "customizing" | "customization" => 11,
                                "macro control" => 12,
                                "dde / external" | "dde/external" | "dde external" => 13,
                                "user defined" | "user-defined" => 14,
                                "engineering" => 15,
                                "cube" => 16,
                                "" => {
                                    return Err(OmError::invalid_argument(format!(
                                        "{label} expects a category name or number"
                                    )));
                                }
                                _ => {
                                    return Err(OmError::unsupported(format!(
                                        "{label} custom categories are not implemented"
                                    )));
                                }
                            };
                            Some(category_id)
                        }
                        _ => {
                            return Err(OmError::type_mismatch(format!(
                                "{label} expects a category name or number"
                            )));
                        }
                    }
                } else {
                    None
                };
                let (name_scope, name) = self.split_name(workbook, &name)?;
                let scope = match (scope, name_scope) {
                    (scope, None) => scope,
                    (RuntimeNamesScope::Workbook, Some(NameScope::Workbook)) => scope,
                    (RuntimeNamesScope::Workbook, Some(NameScope::Worksheet(sheet_id))) => {
                        RuntimeNamesScope::Worksheet(sheet_id)
                    }
                    (RuntimeNamesScope::Worksheet(own), Some(NameScope::Worksheet(sheet_id)))
                        if own == sheet_id =>
                    {
                        scope
                    }
                    _ => {
                        return Err(OmError::invalid_argument(
                            "Names.Add of a worksheet expects a name of that worksheet",
                        ));
                    }
                };
                let stored_refers_to = if is_r1c1 {
                    refers_to
                } else {
                    self.name_text_from_active_cell(workbook, refers_to.as_str())
                };
                if let Some(built_in) = PRINT_NAMES
                    .iter()
                    .find(|built_in| built_in.eq_ignore_ascii_case(&name))
                {
                    if is_r1c1 || macro_type != 3 {
                        return Err(OmError::unsupported(format!(
                            "Names.Add {built_in} expects references in A1 notation"
                        )));
                    }
                    let built_in = format!("_xlnm.{built_in}");
                    let scope = self.printed_scope(workbook, scope, &stored_refers_to)?;
                    self.set_built_in_name(workbook, scope, &built_in, stored_refers_to)?;
                    let state = &self.runtime_workbook(workbook)?.loaded.state;
                    let Some(name_id) = state.lookup_name_in_scope(scope, &built_in) else {
                        return Err(OmError::invalid_argument(format!(
                            "Names.Add {built_in} expects a reference"
                        )));
                    };
                    let name_id = name_id.id;
                    return Ok(OmValue::Object(
                        self.register_name_handle(workbook, name_id),
                    ));
                }
                let name_id = {
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    let mut metadata = DefinedNameMetadata::default();
                    metadata.hidden = !visible;
                    metadata.function = macro_type == 1;
                    metadata.vb_procedure = macro_type == 2;
                    metadata.function_group_id = function_group_id;
                    metadata.shortcut_key = shortcut_key;
                    let name_id = runtime.loaded.state.defined_names.add_with_metadata(
                        runtime_name_scope(scope),
                        name,
                        FormulaSource {
                            text: stored_refers_to,
                            is_r1c1,
                        },
                        metadata,
                        NameValidationMode::StrictExcel,
                    )?;
                    refresh_chart_sources(&mut runtime.loaded.state);
                    runtime.prompt_dirty = true;
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                    name_id
                };
                Ok(OmValue::Object(
                    self.register_name_handle(workbook, name_id),
                ))
            }
            _ => Err(OmError::unsupported(format!(
                "Names.{member} is not implemented as a method"
            ))),
        }
    }

    /// The cell Excel reads relative name references against: the workbook's active cell, or A1
    /// when nothing in the workbook is selected.
    pub(super) fn name_reference_anchor(&self, workbook: WorkbookHandle) -> (u32, u32) {
        self.current_selection(workbook)
            .map_or((1, 1), |selection| selection.cell)
    }

    /// A1 name text typed with the active cell selected, stored relative to A1 as name formulas
    /// are kept: `=A1` typed at B2 means "up one, left one" and is stored as `XFD1048576`.
    pub(crate) fn name_text_from_active_cell(
        &self,
        workbook: WorkbookHandle,
        text: &str,
    ) -> String {
        let (row, col) = self.name_reference_anchor(workbook);
        shift_formula_a1_references_wrapping(text, 1 - i64::from(row), 1 - i64::from(col))
    }

    /// Stored A1 name text as it reads from the active cell.
    fn name_text_at_active_cell(&self, workbook: WorkbookHandle, text: &str) -> String {
        let (row, col) = self.name_reference_anchor(workbook);
        shift_formula_a1_references_wrapping(text, i64::from(row) - 1, i64::from(col) - 1)
    }

    pub(crate) fn dispatch_get_name(
        &mut self,
        workbook: WorkbookHandle,
        name_id: DefinedNameId,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        self.focus_member_supported("Name", member, false)?;

        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "Name.{member} does not accept arguments"
            )));
        }

        match member {
            "Name" => {
                let name = self.defined_name(workbook, name_id)?;
                let (scope, name) = (name.scope, &name.display_name);
                let shown = name.strip_prefix("_xlnm.").unwrap_or(name);
                let qualifier = match scope {
                    NameScope::Workbook => String::new(),
                    NameScope::Worksheet(sheet_id) => {
                        let sheets = self.runtime_workbook(workbook)?.loaded.state.worksheets();
                        let sheet = sheets.iter().find(|sheet| sheet.id == sheet_id);
                        sheet.map_or_else(String::new, |sheet| sheet_qualifier_text(&sheet.name))
                    }
                };
                Ok(OmValue::Text(format!("{qualifier}{shown}")))
            }
            "Visible" => Ok(OmValue::Bool(
                !self.defined_name(workbook, name_id)?.metadata.hidden,
            )),
            "RefersTo" | "RefersToLocal" | "RefersToR1C1" | "RefersToR1C1Local" => {
                let refers_to = self.defined_name(workbook, name_id)?.refers_to.clone();
                let reference = refers_to.text.trim_start_matches('=');
                let (row, col) = self.name_reference_anchor(workbook);
                let reference = if matches!(member, "RefersToR1C1" | "RefersToR1C1Local") {
                    if refers_to.is_r1c1 {
                        reference.to_string()
                    } else {
                        convert_formula_a1_to_r1c1(
                            self.name_text_at_active_cell(workbook, reference).as_str(),
                            row,
                            col,
                        )
                    }
                } else if refers_to.is_r1c1 {
                    convert_formula_r1c1_to_a1(reference, row, col)
                } else {
                    self.name_text_at_active_cell(workbook, reference)
                };
                Ok(OmValue::Text(format!("={reference}")))
            }
            "RefersToRange" => {
                let refers_to = self.defined_name(workbook, name_id)?.refers_to.clone();
                let reference = refers_to.text.trim_start_matches('=');
                let reference = if refers_to.is_r1c1 {
                    let (row, col) = self.name_reference_anchor(workbook);
                    convert_formula_r1c1_to_a1(reference, row, col)
                } else {
                    self.name_text_at_active_cell(workbook, reference)
                };
                let (target_workbook, range) =
                    self.resolve_application_range_text(reference.as_str())?;
                if target_workbook != workbook {
                    return Err(OmError::unsupported(
                        "Name.RefersToRange cross-workbook references are not supported",
                    ));
                }
                self.ensure_range_set_targets_grid_worksheets(
                    target_workbook,
                    &range,
                    "Name.RefersToRange",
                )?;
                Ok(OmValue::Object(
                    self.register_range_set_handle(workbook, range).0,
                ))
            }
            "Creator" => Ok(OmValue::Number(f64::from(XL_CREATOR_CODE))),
            "Application" => Ok(OmValue::Object(self.root_application())),
            "Parent" => {
                let scope = self.defined_name(workbook, name_id)?.scope;
                match scope {
                    NameScope::Workbook => Ok(OmValue::Object(workbook.0)),
                    NameScope::Worksheet(sheet_id) => Ok(OmValue::Object(
                        self.register_worksheet_handle(workbook, sheet_id).0,
                    )),
                }
            }
            _ => Err(OmError::unsupported(format!(
                "Name.{member} is not implemented"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_name(
        &mut self,
        workbook: WorkbookHandle,
        name_id: DefinedNameId,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        self.focus_member_supported("Name", member, false)?;

        match member {
            "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Name.Delete does not accept arguments",
                    ));
                }
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                runtime.loaded.state.defined_names.remove_by_id(name_id)?;
                refresh_chart_sources(&mut runtime.loaded.state);
                runtime.prompt_dirty = true;
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "Name.{member} is not implemented as a method"
            ))),
        }
    }
}
