use super::super::{
    BTreeMap, ChartSourceExpr, DefinedNameId, DefinedNameTable, DrawingObjectModel, ExcelRuntime,
    FormulaSource, NameScope, NameValidationMode, OmArray, OmError, OmErrorCode, OmResult, OmValue,
    RangeProjection, RangeRef, RangeSet, Rect, ReferenceTarget, RuntimeSheetCollectionKind,
    SetRangeValuesSpec, SheetId, SheetScope, SheetVisibility, WorkbookHandle,
    XL_CALCULATION_AUTOMATIC, XL_CALCULATION_MANUAL, XL_CALCULATION_SEMIAUTOMATIC,
    coerce_cut_copy_mode, coerce_sheet_visibility, convert_formula_r1c1_to_a1,
    format_rect_address_with_flags, format_rect_r1c1_address_with_flags,
    formula_sheet_address_qualifier, resolve_chart_source_reference_with_names,
    workbook_calculation_mode_from_xl,
};

impl ExcelRuntime {
    pub(crate) fn dispatch_set_application(
        &mut self,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        self.focus_member_supported("Application", member, true)?;
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "Application.{member} does not accept index arguments"
            )));
        }
        match member {
            "DisplayAlerts" => {
                let OmValue::Bool(display_alerts) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.DisplayAlerts expects a boolean value",
                    ));
                };
                self.display_alerts = display_alerts;
                Ok(())
            }
            "Calculation" => {
                let OmValue::Number(calculation) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.Calculation expects an XlCalculation numeric value",
                    ));
                };
                if !calculation.is_finite()
                    || calculation.fract() != 0.0
                    || calculation < i32::MIN as f64
                    || calculation > i32::MAX as f64
                {
                    return Err(OmError::invalid_argument(
                        "Application.Calculation expects an integral XlCalculation value",
                    ));
                }
                let calculation = calculation as i32;
                if !matches!(
                    calculation,
                    XL_CALCULATION_AUTOMATIC | XL_CALCULATION_MANUAL | XL_CALCULATION_SEMIAUTOMATIC
                ) {
                    return Err(OmError::invalid_argument(
                        "Application.Calculation supports xlCalculationAutomatic, xlCalculationManual, and xlCalculationSemiautomatic",
                    ));
                }
                self.calculation = calculation;
                self.calculation_mode_overridden = true;
                let mode = workbook_calculation_mode_from_xl(calculation);
                for runtime in self.workbooks.values_mut() {
                    runtime.loaded.calculation_properties.set_mode(mode);
                }
                Ok(())
            }
            "ScreenUpdating" => {
                let OmValue::Bool(screen_updating) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.ScreenUpdating expects a boolean value",
                    ));
                };
                self.screen_updating = screen_updating;
                Ok(())
            }
            "EnableEvents" => {
                let OmValue::Bool(enable_events) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.EnableEvents expects a boolean value",
                    ));
                };
                self.enable_events = enable_events;
                Ok(())
            }
            "UserName" => {
                let OmValue::Text(user_name) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.UserName expects a text value",
                    ));
                };
                self.user_name = user_name;
                Ok(())
            }
            "DefaultFilePath" => {
                let OmValue::Text(default_file_path) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.DefaultFilePath expects a text value",
                    ));
                };
                self.default_file_path = default_file_path;
                Ok(())
            }
            "Caption" => {
                let OmValue::Text(caption) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.Caption expects a text value",
                    ));
                };
                self.caption = caption;
                Ok(())
            }
            "StatusBar" => match value {
                OmValue::Text(text) => {
                    self.status_bar = Some(text);
                    Ok(())
                }
                OmValue::Bool(false) => {
                    self.status_bar = None;
                    Ok(())
                }
                OmValue::Bool(true) => Err(OmError::invalid_argument(
                    "Application.StatusBar expects text or false",
                )),
                _ => Err(OmError::type_mismatch(
                    "Application.StatusBar expects text or false",
                )),
            },
            "DisplayStatusBar" => {
                let OmValue::Bool(display_status_bar) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.DisplayStatusBar expects a boolean value",
                    ));
                };
                self.display_status_bar = display_status_bar;
                Ok(())
            }
            "DisplayFormulaBar" => {
                let OmValue::Bool(display_formula_bar) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.DisplayFormulaBar expects a boolean value",
                    ));
                };
                self.display_formula_bar = display_formula_bar;
                Ok(())
            }
            "DisplayScrollBars" => {
                let OmValue::Bool(display_scroll_bars) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.DisplayScrollBars expects a boolean value",
                    ));
                };
                self.display_scroll_bars = display_scroll_bars;
                Ok(())
            }
            "DisplayFullScreen" => {
                let OmValue::Bool(display_full_screen) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.DisplayFullScreen expects a boolean value",
                    ));
                };
                self.display_full_screen = display_full_screen;
                Ok(())
            }
            "UseSystemSeparators" => {
                let OmValue::Bool(use_system_separators) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.UseSystemSeparators expects a boolean value",
                    ));
                };
                self.use_system_separators = use_system_separators;
                Ok(())
            }
            "DecimalSeparator" => {
                let OmValue::Text(decimal_separator) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.DecimalSeparator expects a text value",
                    ));
                };
                self.decimal_separator = decimal_separator;
                Ok(())
            }
            "ThousandsSeparator" => {
                let OmValue::Text(thousands_separator) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.ThousandsSeparator expects a text value",
                    ));
                };
                self.thousands_separator = thousands_separator;
                Ok(())
            }
            "ShowWindowsInTaskbar" => {
                let OmValue::Bool(show_windows_in_taskbar) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.ShowWindowsInTaskbar expects a boolean value",
                    ));
                };
                self.show_windows_in_taskbar = show_windows_in_taskbar;
                Ok(())
            }
            "Interactive" => {
                let OmValue::Bool(interactive) = value else {
                    return Err(OmError::type_mismatch(
                        "Application.Interactive expects a boolean value",
                    ));
                };
                self.interactive = interactive;
                Ok(())
            }
            "CutCopyMode" => {
                self.cut_copy_mode = coerce_cut_copy_mode(value)?;
                self.clipboard = None;
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "Application.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_workbook(
        &mut self,
        workbook: WorkbookHandle,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        self.focus_member_supported("Workbook", member, true)?;
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "Workbook.{member} does not accept index arguments"
            )));
        }
        match member {
            "Date1904" => {
                let OmValue::Bool(date1904) = value else {
                    return Err(OmError::type_mismatch(
                        "Workbook.Date1904 expects a boolean value",
                    ));
                };
                let mut changed = false;
                {
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    if runtime.loaded.state.set_date1904(date1904) {
                        runtime.mark_semantic_dirty();
                        changed = true;
                    }
                }
                if changed {
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "IsAddin" => {
                let OmValue::Bool(is_addin) = value else {
                    return Err(OmError::type_mismatch(
                        "Workbook.IsAddin expects a boolean value",
                    ));
                };
                let mut changed = false;
                {
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    if runtime.loaded.state.set_is_addin(is_addin) {
                        runtime.mark_semantic_dirty();
                        changed = true;
                    }
                }
                if changed {
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "Saved" => {
                let OmValue::Bool(saved) = value else {
                    return Err(OmError::type_mismatch(
                        "Workbook.Saved expects a boolean value",
                    ));
                };
                self.runtime_workbook_mut(workbook)?
                    .set_saved_for_prompt(saved);
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "Workbook.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_worksheet(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        self.focus_member_supported("Worksheet", member, true)?;
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "Worksheet.{member} does not accept index arguments"
            )));
        }
        match member {
            "Name" => {
                let OmValue::Text(new_name) = value else {
                    return Err(OmError::type_mismatch(
                        "Worksheet.Name expects a string value",
                    ));
                };
                let mut changed = false;
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                if new_name.trim().is_empty() {
                    return Err(OmError::invalid_argument("Worksheet.Name cannot be empty"));
                }
                if new_name.chars().count() > 31 {
                    return Err(OmError::invalid_argument(
                        "Worksheet.Name cannot exceed 31 characters",
                    ));
                }
                if new_name.chars().any(|ch| {
                    matches!(ch, ':' | '\\' | '/' | '?' | '*' | '[' | ']') || ch.is_control()
                }) {
                    return Err(OmError::invalid_argument(
                        "Worksheet.Name contains invalid characters",
                    ));
                }
                if runtime.loaded.state.worksheets().iter().any(|worksheet| {
                    worksheet.id != sheet_id
                        && worksheet.name.eq_ignore_ascii_case(new_name.as_str())
                }) {
                    return Err(OmError::invalid_argument(format!(
                        "worksheet name {new_name:?} is already in use"
                    )));
                }
                let worksheet_index = runtime
                    .loaded
                    .state
                    .worksheets()
                    .iter()
                    .position(|worksheet| worksheet.id == sheet_id)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"))?;
                if runtime.loaded.state.worksheets()[worksheet_index].name != new_name {
                    Self::ensure_pivot_sheet_lifecycle_supported(runtime, "Worksheet.Name")?;
                    let old_worksheets = runtime.loaded.state.worksheets().to_vec();
                    let mut current_worksheets = old_worksheets.clone();
                    current_worksheets[worksheet_index].name = new_name.clone();
                    let workbook_id = runtime.loaded.state.model().id;
                    let workbook_display_name = runtime.loaded.state.model().display_name.clone();
                    let sheet_names = current_worksheets
                        .iter()
                        .map(|worksheet| (worksheet.id, worksheet.name.clone()))
                        .collect::<BTreeMap<_, _>>();
                    let empty_defined_names = DefinedNameTable::default();
                    let mut next_defined_names = runtime.loaded.state.defined_names.clone();
                    let mut defined_name_updates = Vec::new();
                    for defined_name in next_defined_names.iter() {
                        let current_sheet = match defined_name.scope {
                            NameScope::Workbook => None,
                            NameScope::Worksheet(sheet_id) => Some(sheet_id),
                        };
                        let refers_to_text = if defined_name.refers_to.is_r1c1 {
                            convert_formula_r1c1_to_a1(defined_name.refers_to.text.as_str(), 1, 1)
                        } else {
                            defined_name.refers_to.text.clone()
                        };
                        let Some(ReferenceTarget::Range(range)) =
                            resolve_chart_source_reference_with_names(
                                refers_to_text.as_str(),
                                workbook_id,
                                Some(workbook_display_name.as_str()),
                                &old_worksheets,
                                &empty_defined_names,
                                current_sheet,
                            )
                        else {
                            continue;
                        };
                        if range.workbook_id() != workbook_id {
                            continue;
                        }
                        let mut references_renamed_sheet = false;
                        let mut parts = Vec::with_capacity(range.areas().len());
                        for area in range.areas() {
                            let SheetScope::Single(area_sheet_id) = area.scope else {
                                parts.clear();
                                break;
                            };
                            if area_sheet_id == sheet_id {
                                references_renamed_sheet = true;
                            }
                            let sheet_name = sheet_names.get(&area_sheet_id).ok_or_else(|| {
                                OmError::new(
                                    OmErrorCode::InvalidState,
                                    "defined name references an unknown sheet",
                                )
                            })?;
                            let area_address = if defined_name.refers_to.is_r1c1 {
                                format_rect_r1c1_address_with_flags(area.rect, true, true, 1, 1)
                            } else {
                                format_rect_address_with_flags(area.rect, true, true)
                            };
                            parts.push(format!(
                                "{}{}",
                                formula_sheet_address_qualifier(sheet_name),
                                area_address
                            ));
                        }
                        if !references_renamed_sheet || parts.is_empty() {
                            continue;
                        }
                        let rewritten = parts.join(",");
                        if defined_name.refers_to.text != rewritten {
                            defined_name_updates.push((
                                defined_name.id,
                                FormulaSource {
                                    text: rewritten,
                                    is_r1c1: defined_name.refers_to.is_r1c1,
                                },
                            ));
                        }
                    }
                    for (name_id, refers_to) in defined_name_updates {
                        next_defined_names.set_refers_to_by_id(name_id, refers_to)?;
                    }
                    let defined_names_for_chart_sources = next_defined_names.clone();
                    let mut chart_source_current_sheets = BTreeMap::new();
                    for (chart_sheet_id, binding) in &runtime.loaded.state.chart_sheets {
                        chart_source_current_sheets.insert(binding.chart_id, *chart_sheet_id);
                    }
                    for drawing in runtime.loaded.state.drawings.values() {
                        for object in &drawing.objects {
                            let DrawingObjectModel::ChartFrame(chart_object) = object else {
                                continue;
                            };
                            chart_source_current_sheets
                                .insert(chart_object.chart_id, drawing.host_sheet_id);
                        }
                    }
                    let chart_source_defined_name_raw = |source: &ChartSourceExpr,
                                                         current_sheet: Option<SheetId>|
                     -> Option<String> {
                        let reference = source
                            .raw
                            .text
                            .trim()
                            .strip_prefix('=')
                            .unwrap_or(source.raw.text.trim())
                            .trim();
                        if reference.is_empty() {
                            return None;
                        }
                        if let Some(qualified) = reference.strip_prefix('[') {
                            let Some(close_index) = qualified.find(']') else {
                                return None;
                            };
                            let source_workbook_name = &qualified[..close_index];
                            let unqualified_name = qualified[close_index + 1..].trim();
                            let is_current_workbook =
                                workbook_display_name.eq_ignore_ascii_case(source_workbook_name);
                            let name_exists = defined_names_for_chart_sources
                                .lookup_in_scope(NameScope::Workbook, unqualified_name)
                                .is_some();
                            return (is_current_workbook && name_exists)
                                .then(|| reference.to_string());
                        }
                        let whole_quoted_reference =
                            reference.strip_prefix('\'').and_then(|quoted| {
                                let mut chars = quoted.char_indices().peekable();
                                while let Some((index, ch)) = chars.next() {
                                    if ch != '\'' {
                                        continue;
                                    }
                                    let escaped_quote =
                                        chars.peek().is_some_and(|(_, next)| *next == '\'');
                                    if escaped_quote {
                                        chars.next();
                                    } else if quoted[index + ch.len_utf8()..].trim().is_empty() {
                                        return Some(&quoted[..index]);
                                    } else {
                                        return None;
                                    }
                                }
                                None
                            });
                        if let Some(quoted_reference) = whole_quoted_reference {
                            let open_index = quoted_reference.rfind('[')?;
                            let close_index = quoted_reference[open_index + 1..]
                                .find(']')
                                .map(|index| open_index + 1 + index)?;
                            let source_workbook_name =
                                &quoted_reference[open_index + 1..close_index];
                            let unqualified_name = quoted_reference[close_index + 1..].trim();
                            let is_current_workbook = !source_workbook_name.is_empty()
                                && workbook_display_name.eq_ignore_ascii_case(source_workbook_name);
                            let name_exists = !unqualified_name.is_empty()
                                && !unqualified_name.contains(['[', ']', '!', ',', ':'])
                                && defined_names_for_chart_sources
                                    .lookup_in_scope(NameScope::Workbook, unqualified_name)
                                    .is_some();
                            return (is_current_workbook && name_exists)
                                .then(|| reference.to_string());
                        }

                        let mut in_quote = false;
                        let mut separator = None;
                        let mut chars = reference.char_indices().peekable();
                        while let Some((index, ch)) = chars.next() {
                            match ch {
                                '\'' => {
                                    let escaped_quote =
                                        chars.peek().is_some_and(|(_, next)| *next == '\'');
                                    if in_quote && escaped_quote {
                                        chars.next();
                                    } else {
                                        in_quote = !in_quote;
                                    }
                                }
                                '!' if !in_quote => separator = Some(index),
                                _ => {}
                            }
                        }
                        if in_quote {
                            return None;
                        }
                        if let Some(separator) = separator {
                            let sheet = reference[..separator].trim();
                            let name = reference[separator + 1..].trim();
                            if sheet.is_empty()
                                || name.is_empty()
                                || name.contains(',')
                                || name.contains(':')
                            {
                                return None;
                            }
                            let sheet_was_quoted = sheet.starts_with('\'');
                            let mut sheet_name = if sheet_was_quoted {
                                let mut output = String::new();
                                let mut chars = sheet.char_indices().peekable();
                                let (_, first) = chars.next()?;
                                if first != '\'' {
                                    return None;
                                }
                                let mut parsed = None;
                                while let Some((index, ch)) = chars.next() {
                                    if ch == '\'' {
                                        let escaped_quote =
                                            chars.peek().is_some_and(|(_, next)| *next == '\'');
                                        if escaped_quote {
                                            chars.next();
                                            output.push('\'');
                                        } else if sheet[index + ch.len_utf8()..].trim().is_empty() {
                                            parsed = Some(output);
                                            break;
                                        } else {
                                            return None;
                                        }
                                    } else {
                                        output.push(ch);
                                    }
                                }
                                parsed?
                            } else {
                                if sheet.contains('\'') {
                                    return None;
                                }
                                sheet.to_string()
                            };
                            if let Some(qualified) = sheet_name.strip_prefix('[') {
                                let close_index = qualified.find(']')?;
                                let source_workbook_name = &qualified[..close_index];
                                if source_workbook_name.is_empty()
                                    || !workbook_display_name
                                        .eq_ignore_ascii_case(source_workbook_name)
                                {
                                    return None;
                                }
                                sheet_name = qualified[close_index + 1..].to_string();
                            } else if sheet_was_quoted
                                && let Some(open_index) = sheet_name.rfind('[')
                            {
                                let close_index = sheet_name[open_index + 1..]
                                    .find(']')
                                    .map(|index| open_index + 1 + index)?;
                                let source_workbook_name = &sheet_name[open_index + 1..close_index];
                                if source_workbook_name.is_empty()
                                    || !workbook_display_name
                                        .eq_ignore_ascii_case(source_workbook_name)
                                {
                                    return None;
                                }
                                sheet_name = sheet_name[close_index + 1..].to_string();
                            }
                            if sheet_name.is_empty()
                                || sheet_name.contains('[')
                                || sheet_name.contains(']')
                                || sheet_name.contains(':')
                            {
                                return None;
                            }
                            let qualified_sheet_id = old_worksheets
                                .iter()
                                .chain(current_worksheets.iter())
                                .find(|worksheet| worksheet.name.eq_ignore_ascii_case(&sheet_name))
                                .map(|worksheet| worksheet.id)?;
                            defined_names_for_chart_sources
                                .lookup_in_scope(NameScope::Worksheet(qualified_sheet_id), name)?;
                            if qualified_sheet_id == sheet_id {
                                let renamed_sheet = sheet_names.get(&sheet_id)?;
                                return Some(format!(
                                    "{}{}",
                                    formula_sheet_address_qualifier(renamed_sheet),
                                    name
                                ));
                            }
                            return Some(reference.to_string());
                        }

                        if reference.contains(',') || reference.contains(':') {
                            return None;
                        }
                        defined_names_for_chart_sources
                            .lookup(current_sheet, reference)
                            .is_some()
                            .then(|| reference.to_string())
                    };
                    let update_chart_source = |source: &mut Option<ChartSourceExpr>,
                                               current_sheet: Option<SheetId>|
                     -> OmResult<bool> {
                        let Some(source) = source.as_mut() else {
                            return Ok(false);
                        };
                        let rewrite_range_raw = |raw: &mut FormulaSource,
                                                 resolved: Option<&ReferenceTarget>|
                         -> OmResult<bool> {
                            let Some(ReferenceTarget::Range(range)) = resolved else {
                                return Ok(false);
                            };
                            if range.workbook_id() != workbook_id {
                                return Ok(false);
                            }
                            let mut references_renamed_sheet = false;
                            let mut parts = Vec::with_capacity(range.areas().len());
                            for area in range.areas() {
                                let SheetScope::Single(area_sheet_id) = area.scope else {
                                    return Ok(false);
                                };
                                if area_sheet_id == sheet_id {
                                    references_renamed_sheet = true;
                                }
                                let sheet_name =
                                    sheet_names.get(&area_sheet_id).ok_or_else(|| {
                                        OmError::new(
                                            OmErrorCode::InvalidState,
                                            "chart source references an unknown sheet",
                                        )
                                    })?;
                                parts.push(format!(
                                    "{}{}",
                                    formula_sheet_address_qualifier(sheet_name),
                                    format_rect_address_with_flags(area.rect, true, true,)
                                ));
                            }
                            if !references_renamed_sheet {
                                return Ok(false);
                            }
                            let rewritten = parts.join(",");
                            if raw.text == rewritten {
                                return Ok(false);
                            }
                            raw.text = rewritten;
                            Ok(true)
                        };
                        let mut changed = false;
                        if let Some(raw_text) = chart_source_defined_name_raw(source, current_sheet)
                        {
                            if source.raw.text != raw_text {
                                source.raw.text = raw_text;
                                changed = true;
                            }
                        } else {
                            changed |=
                                rewrite_range_raw(&mut source.raw, source.resolved.as_ref())?;
                        }
                        if let Some(full_reference) = source.full_reference.as_mut() {
                            changed |= rewrite_range_raw(
                                &mut full_reference.raw,
                                full_reference.resolved.as_ref(),
                            )?;
                        }
                        if changed {
                            source.dirty = true;
                        }
                        Ok(changed)
                    };
                    let mut next_charts = runtime.loaded.state.charts.clone();
                    for chart in next_charts.values_mut() {
                        let mut chart_changed = false;
                        let chart_current_sheet =
                            chart_source_current_sheets.get(&chart.id).copied();
                        for series in &mut chart.series {
                            chart_changed |=
                                update_chart_source(&mut series.name, chart_current_sheet)?;
                            chart_changed |=
                                update_chart_source(&mut series.x_values, chart_current_sheet)?;
                            chart_changed |=
                                update_chart_source(&mut series.values, chart_current_sheet)?;
                            chart_changed |=
                                update_chart_source(&mut series.bubble_size, chart_current_sheet)?;
                        }
                        if chart_changed {
                            chart.content_dirty = true;
                            chart.dirty = true;
                        }
                    }
                    runtime
                        .loaded
                        .state
                        .rename_worksheet(sheet_id, new_name.clone())?;
                    runtime.loaded.state.defined_names = next_defined_names;
                    runtime.loaded.state.charts = next_charts;
                    runtime.mark_semantic_dirty();
                    changed = true;
                }
                if changed {
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "Visible" => {
                let new_visibility = coerce_sheet_visibility(value)?;
                let active_sheet_is_target = self.active_workbook == Some(workbook)
                    && self.active_sheet_id(workbook).ok() == Some(sheet_id);
                let mut replacement_selection = None;
                let mut changed = false;
                {
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    let current_visibility = runtime
                        .loaded
                        .state
                        .worksheets()
                        .iter()
                        .find(|worksheet| worksheet.id == sheet_id)
                        .map(|worksheet| worksheet.visibility)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"))?;
                    if current_visibility == SheetVisibility::Visible
                        && new_visibility != SheetVisibility::Visible
                    {
                        let visible_count = runtime
                            .loaded
                            .state
                            .worksheets()
                            .iter()
                            .filter(|worksheet| worksheet.visibility == SheetVisibility::Visible)
                            .count();
                        if visible_count <= 1 {
                            return Err(OmError::new(
                                OmErrorCode::InvalidState,
                                "cannot hide the last visible worksheet in a workbook",
                            ));
                        }
                        if active_sheet_is_target {
                            replacement_selection = runtime
                                .loaded
                                .state
                                .worksheets()
                                .iter()
                                .find(|worksheet| {
                                    worksheet.id != sheet_id
                                        && worksheet.visibility == SheetVisibility::Visible
                                })
                                .map(|worksheet| worksheet.id);
                        }
                    }
                    if runtime
                        .loaded
                        .state
                        .set_worksheet_visibility(sheet_id, new_visibility)?
                    {
                        runtime.mark_semantic_dirty();
                        changed = true;
                    }
                }
                if let Some(replacement_sheet_id) = replacement_selection {
                    self.set_selection(workbook, replacement_sheet_id, Rect::single_cell(1, 1));
                }
                if changed {
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "Worksheet.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_range_set(
        &mut self,
        workbook: WorkbookHandle,
        range: RangeSet,
        projection: RangeProjection,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if range.areas().len() == 1 {
            let (sheet_id, rect) = Self::range_set_single_area(&range)?;
            self.dispatch_set_range(workbook, sheet_id, rect, projection, member, value, args)
        } else {
            self.focus_member_supported("Range", member, true)?;
            if !args.is_empty() {
                return Err(OmError::invalid_argument(format!(
                    "Range.{member} does not accept index arguments"
                )));
            }

            match member {
                "Value" | "Value2" | "Formula" | "FormulaR1C1" | "Formula2" | "Formula2R1C1"
                | "FormulaLocal" | "FormulaR1C1Local" | "Formula2Local" | "Formula2R1C1Local" => {
                    let values = match value {
                        OmValue::Array(array) => array,
                        scalar => OmArray::new(1, 1, vec![scalar])?,
                    };
                    if matches!(member, "Formula2" | "Formula2Local") {
                        self.set_range_dynamic_array_formulas(SetRangeValuesSpec {
                            workbook,
                            range: RangeRef::try_from(&range)?,
                            values,
                        })?;
                    } else if matches!(member, "Formula" | "FormulaLocal") {
                        self.set_range_formulas(SetRangeValuesSpec {
                            workbook,
                            range: RangeRef::try_from(&range)?,
                            values,
                        })?;
                    } else if matches!(
                        member,
                        "FormulaR1C1" | "Formula2R1C1" | "FormulaR1C1Local" | "Formula2R1C1Local"
                    ) {
                        let spec = SetRangeValuesSpec {
                            workbook,
                            range: RangeRef::try_from(&range)?,
                            values,
                        };
                        if matches!(member, "Formula2R1C1" | "Formula2R1C1Local") {
                            self.set_range_dynamic_array_r1c1_formulas(spec)?;
                        } else {
                            self.set_range_r1c1_formulas(spec)?;
                        }
                    } else {
                        self.set_range_values(SetRangeValuesSpec {
                            workbook,
                            range: RangeRef::try_from(&range)?,
                            values,
                        })?;
                    }
                    Ok(())
                }
                _ => Err(OmError::unsupported(format!(
                    "Range.{member} is not writable"
                ))),
            }
        }
    }

    pub(crate) fn dispatch_set_name(
        &mut self,
        workbook: WorkbookHandle,
        name_id: DefinedNameId,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "Name.{member} does not accept index arguments"
            )));
        }
        match member {
            "Name" => {
                let OmValue::Text(name) = value else {
                    return Err(OmError::type_mismatch("Name.Name expects a string value"));
                };
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let old_defined_name = runtime
                    .loaded
                    .state
                    .defined_names
                    .get(name_id)
                    .ok_or_else(|| {
                        OmError::new(
                            OmErrorCode::NotFound,
                            format!("defined name id {} was not found", name_id.0),
                        )
                    })?
                    .clone();
                let old_defined_names = runtime.loaded.state.defined_names.clone();
                let worksheets = runtime.loaded.state.worksheets().to_vec();
                let workbook_display_name = runtime.loaded.state.model().display_name.clone();
                let mut chart_source_current_sheets = BTreeMap::new();
                for (chart_sheet_id, binding) in &runtime.loaded.state.chart_sheets {
                    chart_source_current_sheets.insert(binding.chart_id, *chart_sheet_id);
                }
                for drawing in runtime.loaded.state.drawings.values() {
                    for object in &drawing.objects {
                        let DrawingObjectModel::ChartFrame(chart_object) = object else {
                            continue;
                        };
                        chart_source_current_sheets
                            .insert(chart_object.chart_id, drawing.host_sheet_id);
                    }
                }
                let new_name = name.clone();
                if runtime.loaded.state.defined_names.rename_by_id(
                    name_id,
                    name,
                    NameValidationMode::StrictExcel,
                )? {
                    let rewrite_chart_source = |source: &mut Option<ChartSourceExpr>,
                                                current_sheet: Option<SheetId>|
                     -> bool {
                        let Some(source) = source.as_mut() else {
                            return false;
                        };
                        let reference = source
                            .raw
                            .text
                            .trim()
                            .strip_prefix('=')
                            .unwrap_or(source.raw.text.trim())
                            .trim();
                        if reference.is_empty() || reference.contains(',') {
                            return false;
                        }
                        let whole_quoted_reference =
                            reference.strip_prefix('\'').and_then(|quoted| {
                                let mut chars = quoted.char_indices().peekable();
                                while let Some((index, ch)) = chars.next() {
                                    if ch != '\'' {
                                        continue;
                                    }
                                    let escaped_quote =
                                        chars.peek().is_some_and(|(_, next)| *next == '\'');
                                    if escaped_quote {
                                        chars.next();
                                    } else if quoted[index + ch.len_utf8()..].trim().is_empty() {
                                        return Some(&quoted[..index]);
                                    } else {
                                        return None;
                                    }
                                }
                                None
                            });

                        let mut in_quote = false;
                        let mut separator = None;
                        let mut chars = reference.char_indices().peekable();
                        while let Some((index, ch)) = chars.next() {
                            match ch {
                                '\'' => {
                                    let escaped_quote =
                                        chars.peek().is_some_and(|(_, next)| *next == '\'');
                                    if in_quote && escaped_quote {
                                        chars.next();
                                    } else {
                                        in_quote = !in_quote;
                                    }
                                }
                                '!' if !in_quote => separator = Some(index),
                                _ => {}
                            }
                        }
                        if in_quote {
                            return false;
                        }

                        let rewritten = if let Some(qualified) = reference.strip_prefix('[') {
                            let Some(close_index) = qualified.find(']') else {
                                return false;
                            };
                            let source_workbook_name = &qualified[..close_index];
                            let unqualified_name = qualified[close_index + 1..].trim();
                            if old_defined_name.scope != NameScope::Workbook
                                || !workbook_display_name.eq_ignore_ascii_case(source_workbook_name)
                                || !unqualified_name
                                    .eq_ignore_ascii_case(&old_defined_name.display_name)
                                || !old_defined_names
                                    .lookup_in_scope(NameScope::Workbook, unqualified_name)
                                    .is_some_and(|defined_name| defined_name.id == name_id)
                            {
                                return false;
                            }
                            format!("[{}]{}", source_workbook_name, new_name)
                        } else if let Some(quoted_reference) = whole_quoted_reference {
                            let Some(open_index) = quoted_reference.rfind('[') else {
                                return false;
                            };
                            let Some(close_index) = quoted_reference[open_index + 1..]
                                .find(']')
                                .map(|index| open_index + 1 + index)
                            else {
                                return false;
                            };
                            let source_workbook_name =
                                &quoted_reference[open_index + 1..close_index];
                            let unqualified_name = quoted_reference[close_index + 1..].trim();
                            if old_defined_name.scope != NameScope::Workbook
                                || source_workbook_name.is_empty()
                                || unqualified_name.is_empty()
                                || unqualified_name.contains(['[', ']', '!', ',', ':'])
                                || !workbook_display_name.eq_ignore_ascii_case(source_workbook_name)
                                || !unqualified_name
                                    .eq_ignore_ascii_case(&old_defined_name.display_name)
                                || !old_defined_names
                                    .lookup_in_scope(NameScope::Workbook, unqualified_name)
                                    .is_some_and(|defined_name| defined_name.id == name_id)
                            {
                                return false;
                            }
                            format!("'{}{}'", &quoted_reference[..=close_index], new_name)
                        } else if let Some(separator) = separator {
                            let sheet = reference[..separator].trim();
                            let source_name = reference[separator + 1..].trim();
                            if source_name.is_empty()
                                || !source_name.eq_ignore_ascii_case(&old_defined_name.display_name)
                            {
                                return false;
                            }
                            let sheet_was_quoted = sheet.starts_with('\'');
                            let mut sheet_name = if sheet_was_quoted {
                                let mut output = String::new();
                                let mut chars = sheet.char_indices().peekable();
                                let Some((_, first)) = chars.next() else {
                                    return false;
                                };
                                if first != '\'' {
                                    return false;
                                }
                                let mut parsed = None;
                                while let Some((index, ch)) = chars.next() {
                                    if ch == '\'' {
                                        let escaped_quote =
                                            chars.peek().is_some_and(|(_, next)| *next == '\'');
                                        if escaped_quote {
                                            chars.next();
                                            output.push('\'');
                                        } else if sheet[index + ch.len_utf8()..].trim().is_empty() {
                                            parsed = Some(output);
                                            break;
                                        } else {
                                            return false;
                                        }
                                    } else {
                                        output.push(ch);
                                    }
                                }
                                let Some(parsed) = parsed else {
                                    return false;
                                };
                                parsed
                            } else {
                                if sheet.contains('\'') {
                                    return false;
                                }
                                sheet.to_string()
                            };
                            if let Some(qualified) = sheet_name.strip_prefix('[') {
                                let Some(close_index) = qualified.find(']') else {
                                    return false;
                                };
                                let source_workbook_name = &qualified[..close_index];
                                if source_workbook_name.is_empty()
                                    || !workbook_display_name
                                        .eq_ignore_ascii_case(source_workbook_name)
                                {
                                    return false;
                                }
                                sheet_name = qualified[close_index + 1..].to_string();
                            } else if sheet_was_quoted
                                && let Some(open_index) = sheet_name.rfind('[')
                            {
                                let Some(close_index) = sheet_name[open_index + 1..]
                                    .find(']')
                                    .map(|index| open_index + 1 + index)
                                else {
                                    return false;
                                };
                                let source_workbook_name = &sheet_name[open_index + 1..close_index];
                                if source_workbook_name.is_empty()
                                    || !workbook_display_name
                                        .eq_ignore_ascii_case(source_workbook_name)
                                {
                                    return false;
                                }
                                sheet_name = sheet_name[close_index + 1..].to_string();
                            }
                            let Some(qualified_sheet_id) = worksheets
                                .iter()
                                .find(|worksheet| worksheet.name.eq_ignore_ascii_case(&sheet_name))
                                .map(|worksheet| worksheet.id)
                            else {
                                return false;
                            };
                            if old_defined_name.scope != NameScope::Worksheet(qualified_sheet_id)
                                || !old_defined_names
                                    .lookup_in_scope(
                                        NameScope::Worksheet(qualified_sheet_id),
                                        source_name,
                                    )
                                    .is_some_and(|defined_name| defined_name.id == name_id)
                            {
                                return false;
                            }
                            format!("{}{}", &reference[..=separator], new_name)
                        } else {
                            if !reference.eq_ignore_ascii_case(&old_defined_name.display_name)
                                || !old_defined_names
                                    .lookup(current_sheet, reference)
                                    .is_some_and(|defined_name| defined_name.id == name_id)
                            {
                                return false;
                            }
                            new_name.clone()
                        };

                        if source.raw.text == rewritten {
                            return false;
                        }
                        source.raw.text = rewritten;
                        source.dirty = true;
                        true
                    };
                    for chart in runtime.loaded.state.charts.values_mut() {
                        let chart_current_sheet =
                            chart_source_current_sheets.get(&chart.id).copied();
                        let mut chart_changed = false;
                        for series in &mut chart.series {
                            chart_changed |=
                                rewrite_chart_source(&mut series.name, chart_current_sheet);
                            chart_changed |=
                                rewrite_chart_source(&mut series.x_values, chart_current_sheet);
                            chart_changed |=
                                rewrite_chart_source(&mut series.values, chart_current_sheet);
                            chart_changed |=
                                rewrite_chart_source(&mut series.bubble_size, chart_current_sheet);
                        }
                        if chart_changed {
                            chart.content_dirty = true;
                            chart.dirty = true;
                        }
                    }
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "Visible" => {
                let OmValue::Bool(visible) = value else {
                    return Err(OmError::type_mismatch(
                        "Name.Visible expects a boolean value",
                    ));
                };
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                if runtime
                    .loaded
                    .state
                    .defined_names
                    .set_hidden_by_id(name_id, !visible)?
                {
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "RefersTo" | "RefersToLocal" | "RefersToR1C1" | "RefersToR1C1Local" => {
                let OmValue::Text(refers_to) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "Name.{member} expects a string value"
                    )));
                };
                let is_r1c1 = matches!(member, "RefersToR1C1" | "RefersToR1C1Local");
                let refers_to = refers_to.trim_start_matches('=');
                let refers_to = if is_r1c1 {
                    refers_to.to_string()
                } else {
                    self.name_text_from_active_cell(workbook, refers_to)
                };
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                if runtime.loaded.state.defined_names.set_refers_to_by_id(
                    name_id,
                    FormulaSource {
                        text: refers_to,
                        is_r1c1,
                    },
                )? {
                    let workbook_id = runtime.loaded.state.model().id;
                    let workbook_display_name = runtime.loaded.state.model().display_name.clone();
                    let worksheets = runtime.loaded.state.worksheets().to_vec();
                    let defined_names = runtime.loaded.state.defined_names.clone();
                    let mut chart_source_current_sheets = BTreeMap::new();
                    for (chart_sheet_id, binding) in &runtime.loaded.state.chart_sheets {
                        chart_source_current_sheets.insert(binding.chart_id, *chart_sheet_id);
                    }
                    for drawing in runtime.loaded.state.drawings.values() {
                        for object in &drawing.objects {
                            let DrawingObjectModel::ChartFrame(chart_object) = object else {
                                continue;
                            };
                            chart_source_current_sheets
                                .insert(chart_object.chart_id, drawing.host_sheet_id);
                        }
                    }
                    let refresh_chart_source =
                        |source: &mut Option<ChartSourceExpr>, current_sheet: Option<SheetId>| {
                            let Some(source) = source.as_mut() else {
                                return;
                            };
                            source.resolved = resolve_chart_source_reference_with_names(
                                source.raw.text.as_str(),
                                workbook_id,
                                Some(&workbook_display_name),
                                &worksheets,
                                &defined_names,
                                current_sheet,
                            );
                        };
                    for chart in runtime.loaded.state.charts.values_mut() {
                        let chart_current_sheet =
                            chart_source_current_sheets.get(&chart.id).copied();
                        for series in &mut chart.series {
                            refresh_chart_source(&mut series.name, chart_current_sheet);
                            refresh_chart_source(&mut series.x_values, chart_current_sheet);
                            refresh_chart_source(&mut series.values, chart_current_sheet);
                            refresh_chart_source(&mut series.bubble_size, chart_current_sheet);
                        }
                    }
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "Name.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_worksheets_collection(
        &mut self,
        workbook: WorkbookHandle,
        kind: RuntimeSheetCollectionKind,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "{}.{member} does not accept index arguments",
                kind.member_name()
            )));
        }
        match member {
            "Visible" => {
                let new_visibility = coerce_sheet_visibility(value.clone())?;
                let sheet_ids = {
                    let runtime = self.runtime_workbook(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    if new_visibility != SheetVisibility::Visible {
                        let mut visible_target_count = 0usize;
                        let mut visible_outside_count = 0usize;
                        for worksheet in runtime.loaded.state.worksheets() {
                            if worksheet.visibility != SheetVisibility::Visible {
                                continue;
                            }
                            if kind.includes(worksheet.kind) {
                                visible_target_count += 1;
                            } else {
                                visible_outside_count += 1;
                            }
                        }
                        if visible_target_count > 0 && visible_outside_count == 0 {
                            return Err(OmError::new(
                                OmErrorCode::InvalidState,
                                "cannot hide the last visible worksheet in a workbook",
                            ));
                        }
                    }
                    runtime
                        .loaded
                        .state
                        .worksheets()
                        .iter()
                        .filter(|worksheet| kind.includes(worksheet.kind))
                        .map(|worksheet| worksheet.id)
                        .collect::<Vec<_>>()
                };
                for sheet_id in sheet_ids {
                    let sheet = self.register_worksheet_handle(workbook, sheet_id).0;
                    self.dispatch_set(sheet, "Visible", value.clone(), &[])?;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "member {member} is not writable for this object handle"
            ))),
        }
    }
}
