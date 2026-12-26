use super::super::{
    BTreeMap, ChartAxisGroup, ChartDataLabelPosition, ChartDataLabelsModel, ChartId,
    ChartLegendPosition, ChartObjectsParent, ChartProtectionModel, ChartText, DrawingObjectModel,
    ExcelRuntime, GetRangeValuesSpec, LegendModel, MSO_ELEMENT_CHART_FLOOR_NONE,
    MSO_ELEMENT_CHART_FLOOR_SHOW, MSO_ELEMENT_CHART_TITLE_ABOVE_CHART,
    MSO_ELEMENT_CHART_TITLE_CENTERED_OVERLAY, MSO_ELEMENT_CHART_TITLE_NONE,
    MSO_ELEMENT_CHART_WALL_NONE, MSO_ELEMENT_CHART_WALL_SHOW, MSO_ELEMENT_DATA_LABEL_BEST_FIT,
    MSO_ELEMENT_DATA_LABEL_BOTTOM, MSO_ELEMENT_DATA_LABEL_CALLOUT, MSO_ELEMENT_DATA_LABEL_CENTER,
    MSO_ELEMENT_DATA_LABEL_INSIDE_BASE, MSO_ELEMENT_DATA_LABEL_INSIDE_END,
    MSO_ELEMENT_DATA_LABEL_LEFT, MSO_ELEMENT_DATA_LABEL_NONE, MSO_ELEMENT_DATA_LABEL_OUTSIDE_END,
    MSO_ELEMENT_DATA_LABEL_RIGHT, MSO_ELEMENT_DATA_LABEL_SHOW, MSO_ELEMENT_DATA_LABEL_TOP,
    MSO_ELEMENT_DATA_TABLE_NONE, MSO_ELEMENT_DATA_TABLE_SHOW,
    MSO_ELEMENT_DATA_TABLE_WITH_LEGEND_KEYS, MSO_ELEMENT_ERROR_BAR_NONE,
    MSO_ELEMENT_ERROR_BAR_PERCENTAGE, MSO_ELEMENT_ERROR_BAR_STANDARD_DEVIATION,
    MSO_ELEMENT_ERROR_BAR_STANDARD_ERROR, MSO_ELEMENT_LEGEND_BOTTOM, MSO_ELEMENT_LEGEND_LEFT,
    MSO_ELEMENT_LEGEND_LEFT_OVERLAY, MSO_ELEMENT_LEGEND_NONE, MSO_ELEMENT_LEGEND_RIGHT,
    MSO_ELEMENT_LEGEND_RIGHT_OVERLAY, MSO_ELEMENT_LEGEND_TOP, MSO_ELEMENT_LINE_DROP_HI_LO_LINE,
    MSO_ELEMENT_LINE_DROP_LINE, MSO_ELEMENT_LINE_HI_LO_LINE, MSO_ELEMENT_LINE_NONE,
    MSO_ELEMENT_LINE_SERIES_LINE, MSO_ELEMENT_PLOT_AREA_NONE, MSO_ELEMENT_PLOT_AREA_SHOW,
    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_BILLIONS, MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_LOG_SCALE,
    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_MILLIONS, MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_NONE,
    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_REVERSE, MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_SHOW,
    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_THOUSANDS,
    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_ADJACENT_TO_AXIS,
    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_BELOW_AXIS,
    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_HORIZONTAL,
    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_NONE, MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_ROTATED,
    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_VERTICAL,
    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_WITHOUT_LABELS, MSO_ELEMENT_PRIMARY_CATEGORY_GRIDLINES_MAJOR,
    MSO_ELEMENT_PRIMARY_CATEGORY_GRIDLINES_MINOR,
    MSO_ELEMENT_PRIMARY_CATEGORY_GRIDLINES_MINOR_MAJOR,
    MSO_ELEMENT_PRIMARY_CATEGORY_GRIDLINES_NONE, MSO_ELEMENT_PRIMARY_VALUE_AXIS_BILLIONS,
    MSO_ELEMENT_PRIMARY_VALUE_AXIS_LOG_SCALE, MSO_ELEMENT_PRIMARY_VALUE_AXIS_MILLIONS,
    MSO_ELEMENT_PRIMARY_VALUE_AXIS_NONE, MSO_ELEMENT_PRIMARY_VALUE_AXIS_SHOW,
    MSO_ELEMENT_PRIMARY_VALUE_AXIS_THOUSANDS,
    MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_ADJACENT_TO_AXIS,
    MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_BELOW_AXIS,
    MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_HORIZONTAL, MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_NONE,
    MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_ROTATED, MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_VERTICAL,
    MSO_ELEMENT_PRIMARY_VALUE_GRIDLINES_MAJOR, MSO_ELEMENT_PRIMARY_VALUE_GRIDLINES_MINOR,
    MSO_ELEMENT_PRIMARY_VALUE_GRIDLINES_MINOR_MAJOR, MSO_ELEMENT_PRIMARY_VALUE_GRIDLINES_NONE,
    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_BILLIONS, MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_LOG_SCALE,
    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_MILLIONS, MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_NONE,
    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_REVERSE, MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_SHOW,
    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_THOUSANDS,
    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_ADJACENT_TO_AXIS,
    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_BELOW_AXIS,
    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_HORIZONTAL,
    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_NONE,
    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_ROTATED,
    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_VERTICAL,
    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_WITHOUT_LABELS,
    MSO_ELEMENT_SECONDARY_CATEGORY_GRIDLINES_MAJOR, MSO_ELEMENT_SECONDARY_CATEGORY_GRIDLINES_MINOR,
    MSO_ELEMENT_SECONDARY_CATEGORY_GRIDLINES_MINOR_MAJOR,
    MSO_ELEMENT_SECONDARY_CATEGORY_GRIDLINES_NONE, MSO_ELEMENT_SECONDARY_VALUE_AXIS_BILLIONS,
    MSO_ELEMENT_SECONDARY_VALUE_AXIS_LOG_SCALE, MSO_ELEMENT_SECONDARY_VALUE_AXIS_MILLIONS,
    MSO_ELEMENT_SECONDARY_VALUE_AXIS_NONE, MSO_ELEMENT_SECONDARY_VALUE_AXIS_SHOW,
    MSO_ELEMENT_SECONDARY_VALUE_AXIS_THOUSANDS,
    MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_ADJACENT_TO_AXIS,
    MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_BELOW_AXIS,
    MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_HORIZONTAL, MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_NONE,
    MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_ROTATED,
    MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_VERTICAL, MSO_ELEMENT_SECONDARY_VALUE_GRIDLINES_MAJOR,
    MSO_ELEMENT_SECONDARY_VALUE_GRIDLINES_MINOR, MSO_ELEMENT_SECONDARY_VALUE_GRIDLINES_MINOR_MAJOR,
    MSO_ELEMENT_SECONDARY_VALUE_GRIDLINES_NONE, MSO_ELEMENT_SERIES_AXIS_GRIDLINES_MAJOR,
    MSO_ELEMENT_SERIES_AXIS_GRIDLINES_MINOR, MSO_ELEMENT_SERIES_AXIS_GRIDLINES_MINOR_MAJOR,
    MSO_ELEMENT_SERIES_AXIS_GRIDLINES_NONE, MSO_ELEMENT_SERIES_AXIS_NONE,
    MSO_ELEMENT_SERIES_AXIS_REVERSE, MSO_ELEMENT_SERIES_AXIS_SHOW,
    MSO_ELEMENT_SERIES_AXIS_TITLE_HORIZONTAL, MSO_ELEMENT_SERIES_AXIS_TITLE_NONE,
    MSO_ELEMENT_SERIES_AXIS_TITLE_ROTATED, MSO_ELEMENT_SERIES_AXIS_TITLE_VERTICAL,
    MSO_ELEMENT_SERIES_AXIS_WITHOUT_LABELING, MSO_ELEMENT_TRENDLINE_ADD_EXPONENTIAL,
    MSO_ELEMENT_TRENDLINE_ADD_LINEAR, MSO_ELEMENT_TRENDLINE_ADD_LINEAR_FORECAST,
    MSO_ELEMENT_TRENDLINE_ADD_TWO_PERIOD_MOVING_AVERAGE, MSO_ELEMENT_TRENDLINE_NONE,
    MSO_ELEMENT_UP_DOWN_BARS_NONE, MSO_ELEMENT_UP_DOWN_BARS_SHOW, ObjectHandle, OmArray, OmError,
    OmErrorCode, OmResult, OmValue, RangeRef, Rect, RuntimeObjectKind, SeriesModel, SheetScope,
    WorkbookHandle, XL_CATEGORY, XL_COPY, XL_CUT, XL_LOCATION_AS_NEW_SHEET, XL_LOCATION_AS_OBJECT,
    XL_LOCATION_AUTOMATIC, XL_MILLIONS, XL_PASTE_ALL, XL_PASTE_ALL_EXCEPT_BORDERS,
    XL_PASTE_ALL_MERGING_CONDITIONAL_FORMATS, XL_PASTE_ALL_USING_SOURCE_THEME,
    XL_PASTE_COLUMN_WIDTHS, XL_PASTE_COMMENTS, XL_PASTE_FORMATS, XL_PASTE_FORMULAS,
    XL_PASTE_FORMULAS_AND_NUMBER_FORMATS, XL_PASTE_VALIDATION, XL_PASTE_VALUES,
    XL_PASTE_VALUES_AND_NUMBER_FORMATS, XL_PRIMARY, XL_SCALE_LOGARITHMIC, XL_SECONDARY,
    XL_SERIES_AXIS, XL_SHEET_TYPE_CHART, XL_THOUSAND_MILLIONS, XL_THOUSANDS,
    XL_TICK_LABEL_POSITION_NONE, XL_VALUE, chart_data_labels_default_visible_model,
    chart_data_labels_disabled_model, chart_group_overlay_is_stable,
    chart_plot_by_from_optional_arg, chart_type_from_excel_value, chart_type_is_volume_stock,
    coerce_evaluate_expression_arg, coerce_optional_bool_arg, coerce_u32_arg,
    is_chart_group_shortcut_member, normalize_volume_stock_chart, om_value_is_omitted,
    parse_chart_data_labels_args, reconcile_loaded_volume_stock_group_membership,
    unsupported_execution_backend, validate_check_spelling_args, validate_copy_picture_args,
    validate_export_as_fixed_format_args, validate_optional_text_arg, validate_print_out_args,
    validate_print_preview_args, volume_stock_series_count,
};

impl ExcelRuntime {
    pub(crate) fn dispatch_invoke_chart(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
        handle: ObjectHandle,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Activate" | "Select" => {
                if member == "Activate" && !args.is_empty() {
                    return Err(OmError::invalid_argument(format!(
                        "Chart.{member} does not accept arguments"
                    )));
                }
                if member == "Select" {
                    if args.len() > 1 {
                        return Err(OmError::invalid_argument(
                            "Chart.Select accepts at most a Replace argument",
                        ));
                    }
                    if let Some(value) = args.first()
                        && !om_value_is_omitted(value)
                    {
                        coerce_optional_bool_arg(value, true, "Chart.Select Replace")?;
                    }
                }
                if let Some(sheet_id) = self.chart_sheet_id_for_chart(workbook, chart_id)? {
                    let operation = format!("Chart.{member}");
                    self.ensure_worksheet_visible(workbook, sheet_id, operation.as_str())?;
                    self.set_selection(workbook, sheet_id, Rect::single_cell(1, 1));
                    return Ok(OmValue::Empty);
                };
                let Some(sheet_id) = self
                    .runtime_workbook(workbook)?
                    .loaded
                    .state
                    .drawings
                    .values()
                    .find_map(|drawing| {
                        drawing
                            .objects
                            .iter()
                            .any(|object| match object {
                                DrawingObjectModel::ChartFrame(chart_object) => {
                                    chart_object.chart_id == chart_id
                                }
                                DrawingObjectModel::UnsupportedRaw { .. } => false,
                            })
                            .then_some(drawing.host_sheet_id)
                    })
                else {
                    return Err(OmError::new(OmErrorCode::NotFound, "chart not found"));
                };
                let operation = format!("Chart.{member}");
                self.ensure_worksheet_visible(workbook, sheet_id, operation.as_str())?;
                self.set_selection(workbook, sheet_id, Rect::single_cell(1, 1));
                self.active_chart = Some((workbook, chart_id, chart_object_parent));
                Ok(OmValue::Empty)
            }
            "Copy" => {
                let Some(sheet_id) = self.chart_sheet_id_for_chart(workbook, chart_id)? else {
                    self.chart_model(workbook, chart_id)?;
                    if !args.is_empty() {
                        return Err(OmError::invalid_argument(
                            "embedded Chart.Copy does not accept arguments",
                        ));
                    }
                    self.set_headless_copy_mode();
                    return Ok(OmValue::Empty);
                };
                Self::ensure_pivot_sheet_lifecycle_supported(
                    self.runtime_workbook(workbook)?,
                    "Chart.Copy",
                )?;
                if let Some((target, _)) = self.worksheet_placement_target(
                    workbook,
                    args.first(),
                    args.get(1),
                    "Chart.Copy",
                )? {
                    Self::ensure_pivot_sheet_lifecycle_supported(
                        self.runtime_workbook(target)?,
                        "Chart.Copy",
                    )?;
                }
                let sheet_handle = self.register_worksheet_handle(workbook, sheet_id);
                self.dispatch_invoke(sheet_handle.0, "Copy", args)
            }
            "Move" => {
                if args.len() > 2 {
                    return Err(OmError::invalid_argument(
                        "Chart.Move accepts at most Before and After arguments",
                    ));
                }
                if let Some(sheet_id) = self.chart_sheet_id_for_chart(workbook, chart_id)? {
                    self.move_worksheet(workbook, sheet_id, args)?;
                    return Ok(OmValue::Empty);
                };

                let Some((source_sheet_id, chart_object_id, chart_object_name)) =
                    self.embedded_chart_object_for_chart(workbook, chart_id)?
                else {
                    return Err(OmError::new(OmErrorCode::NotFound, "chart not found"));
                };
                let source_chart = self.chart_model(workbook, chart_id)?.clone();
                let source_chart_support_part_sources = self.chart_support_part_sources_for_chart(
                    workbook,
                    source_sheet_id,
                    &source_chart,
                )?;
                let source_pending_chart_relationship_graph = self
                    .pending_chart_relationship_graph_for_chart(
                        workbook,
                        source_sheet_id,
                        &source_chart,
                    )?;
                if self.runtime_workbook(workbook)?.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }

                let placement_target = self.worksheet_placement_target(
                    workbook,
                    args.first(),
                    args.get(1),
                    "Chart.Move",
                )?;
                Self::ensure_pivot_sheet_lifecycle_supported(
                    self.runtime_workbook(workbook)?,
                    "Chart.Move",
                )?;
                if let Some((target, _)) = placement_target {
                    Self::ensure_pivot_sheet_lifecycle_supported(
                        self.runtime_workbook(target)?,
                        "Chart.Move",
                    )?;
                }
                let (target_workbook, insertion_index, default_sheet_to_delete) =
                    if let Some((target_workbook, insertion_index)) = placement_target {
                        (target_workbook, insertion_index, None)
                    } else {
                        let target_workbook = self.create_workbook()?;
                        let runtime = self.runtime_workbook(target_workbook)?;
                        let default_sheet_id = runtime
                            .loaded
                            .state
                            .worksheets()
                            .first()
                            .map(|worksheet| worksheet.id)
                            .ok_or_else(|| {
                                OmError::new(
                                    OmErrorCode::InvalidState,
                                    "workbook has no worksheets",
                                )
                            })?;
                        (
                            target_workbook,
                            runtime.loaded.state.worksheets().len(),
                            Some(default_sheet_id),
                        )
                    };

                let placement_args = {
                    let worksheets = &self
                        .runtime_workbook(target_workbook)?
                        .loaded
                        .state
                        .worksheets();
                    if insertion_index >= worksheets.len() {
                        let last_sheet_id = worksheets
                            .last()
                            .map(|worksheet| worksheet.id)
                            .ok_or_else(|| {
                                OmError::new(
                                    OmErrorCode::InvalidState,
                                    "workbook has no worksheets",
                                )
                            })?;
                        vec![
                            OmValue::Missing,
                            OmValue::Object(
                                self.register_worksheet_handle(target_workbook, last_sheet_id)
                                    .0,
                            ),
                            OmValue::Missing,
                            OmValue::Number(f64::from(XL_SHEET_TYPE_CHART)),
                        ]
                    } else {
                        let before_sheet_id = worksheets[insertion_index].id;
                        vec![
                            OmValue::Object(
                                self.register_worksheet_handle(target_workbook, before_sheet_id)
                                    .0,
                            ),
                            OmValue::Missing,
                            OmValue::Missing,
                            OmValue::Number(f64::from(XL_SHEET_TYPE_CHART)),
                        ]
                    }
                };
                let added_sheet = self.add_worksheet(target_workbook, &placement_args)?;
                let added_sheet_id = match self.runtime_object(added_sheet.0)? {
                    RuntimeObjectKind::Worksheet { sheet_id, .. } => sheet_id,
                    _ => unreachable!("worksheet handle should resolve to a worksheet object"),
                };
                let target_chart_id = {
                    let runtime = self.runtime_workbook(target_workbook)?;
                    runtime
                        .loaded
                        .state
                        .chart_sheets
                        .get(&added_sheet_id)
                        .map(|binding| binding.chart_id)
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "moved chart sheet is missing a chart binding",
                            )
                        })?
                };
                {
                    let runtime = self.runtime_workbook_mut(target_workbook)?;
                    let target_chart_raw_part_uri = runtime
                        .loaded
                        .state
                        .charts
                        .get(&target_chart_id)
                        .and_then(|chart| chart.raw_part_uri.clone());
                    let mut moved_chart = source_chart;
                    moved_chart.id = target_chart_id;
                    moved_chart.workbook_id = runtime.loaded.state.model().id;
                    moved_chart.raw_part_uri = target_chart_raw_part_uri;
                    moved_chart.content_dirty = true;
                    moved_chart.dirty = true;
                    runtime
                        .loaded
                        .state
                        .charts
                        .insert(target_chart_id, moved_chart);
                    if !source_chart_support_part_sources.is_empty() {
                        runtime
                            .chart_support_part_sources
                            .insert(target_chart_id, source_chart_support_part_sources);
                    }
                    if let Some(graph) = source_pending_chart_relationship_graph {
                        runtime
                            .loaded
                            .pending_chart_relationship_graphs
                            .insert(target_chart_id, graph);
                    }
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                let moved_sheet_name = {
                    let worksheets = &self
                        .runtime_workbook(target_workbook)?
                        .loaded
                        .state
                        .worksheets();
                    let mut base = chart_object_name
                        .chars()
                        .map(|ch| {
                            if matches!(ch, ':' | '\\' | '/' | '?' | '*' | '[' | ']')
                                || ch.is_control()
                            {
                                ' '
                            } else {
                                ch
                            }
                        })
                        .collect::<String>()
                        .trim()
                        .chars()
                        .take(31)
                        .collect::<String>();
                    if base.is_empty() {
                        base = "Chart".to_string();
                    }
                    if !worksheets.iter().any(|worksheet| {
                        worksheet.id != added_sheet_id
                            && worksheet.name.eq_ignore_ascii_case(base.as_str())
                    }) {
                        base
                    } else {
                        let mut suffix = 2usize;
                        loop {
                            let suffix_text = format!(" ({suffix})");
                            let base_len = 31usize.saturating_sub(suffix_text.chars().count());
                            let candidate_base = base.chars().take(base_len).collect::<String>();
                            let candidate = format!("{}{}", candidate_base.trim_end(), suffix_text);
                            if !worksheets.iter().any(|worksheet| {
                                worksheet.id != added_sheet_id
                                    && worksheet.name.eq_ignore_ascii_case(candidate.as_str())
                            }) {
                                break candidate;
                            }
                            suffix += 1;
                        }
                    }
                };
                self.dispatch_set(added_sheet.0, "Name", OmValue::Text(moved_sheet_name), &[])?;
                if let Some(default_sheet_id) = default_sheet_to_delete {
                    self.delete_worksheet(target_workbook, default_sheet_id, false)?;
                }
                self.delete_chart_object(workbook, chart_object_id)?;
                self.set_selection(target_workbook, added_sheet_id, Rect::single_cell(1, 1));
                self.active_chart = Some((target_workbook, target_chart_id, None));
                Ok(OmValue::Empty)
            }
            "Protect" => {
                if args.len() > 5 {
                    return Err(OmError::invalid_argument(
                        "Chart.Protect accepts at most Password, DrawingObjects, Contents, Scenarios, and UserInterfaceOnly arguments",
                    ));
                }
                validate_optional_text_arg(args, 0, "Chart.Protect Password")?;
                self.chart_model(workbook, chart_id)?;
                let drawing_objects = args
                    .get(1)
                    .map(|value| {
                        coerce_optional_bool_arg(value, true, "Chart.Protect DrawingObjects")
                    })
                    .transpose()?
                    .unwrap_or(true);
                let contents = args
                    .get(2)
                    .map(|value| coerce_optional_bool_arg(value, true, "Chart.Protect Contents"))
                    .transpose()?
                    .unwrap_or(true);
                if let Some(value) = args.get(3) {
                    coerce_optional_bool_arg(value, true, "Chart.Protect Scenarios")?;
                }
                let user_interface_only = args
                    .get(4)
                    .map(|value| {
                        coerce_optional_bool_arg(value, false, "Chart.Protect UserInterfaceOnly")
                    })
                    .transpose()?
                    .unwrap_or(false);
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let chart = runtime
                    .loaded
                    .state
                    .charts
                    .get_mut(&chart_id)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                let current = chart.protection.unwrap_or_default();
                let next = ChartProtectionModel {
                    drawing_objects,
                    contents,
                    user_interface_only,
                    ..current
                };
                if chart.protection != Some(next) {
                    chart.protection = Some(next);
                    chart.protection_dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(OmValue::Empty)
            }
            "Unprotect" => {
                if args.len() > 1 {
                    return Err(OmError::invalid_argument(
                        "Chart.Unprotect accepts at most a Password argument",
                    ));
                }
                validate_optional_text_arg(args, 0, "Chart.Unprotect Password")?;
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let chart = runtime
                    .loaded
                    .state
                    .charts
                    .get_mut(&chart_id)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                if chart.protection.is_some() {
                    chart.protection = None;
                    chart.protection_dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(OmValue::Empty)
            }
            "Refresh" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Chart.Refresh does not accept arguments",
                    ));
                }
                self.chart_model(workbook, chart_id)?;
                Err(unsupported_execution_backend("Chart", "Refresh", "refresh"))
            }
            "CheckSpelling" => {
                validate_check_spelling_args(args, "Chart")?;
                self.chart_model(workbook, chart_id)?;
                Err(unsupported_execution_backend(
                    "Chart",
                    "CheckSpelling",
                    "spelling",
                ))
            }
            "Deselect" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Chart.Deselect does not accept arguments",
                    ));
                }
                self.chart_model(workbook, chart_id)?;
                if self
                    .active_chart
                    .is_some_and(|(active_workbook, active_chart_id, _)| {
                        active_workbook == workbook && active_chart_id == chart_id
                    })
                {
                    self.active_chart = None;
                }
                Ok(OmValue::Empty)
            }
            "ClearToMatchColorStyle" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(format!(
                        "Chart.{member} does not accept arguments"
                    )));
                }
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let chart = runtime
                    .loaded
                    .state
                    .charts
                    .get_mut(&chart_id)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                chart.content_dirty = true;
                chart.dirty = true;
                runtime.mark_semantic_dirty();
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            "ClearToMatchStyle" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Chart.ClearToMatchStyle does not accept arguments",
                    ));
                }
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let chart = runtime
                    .loaded
                    .state
                    .charts
                    .get_mut(&chart_id)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                let mut changed = false;
                if chart.rounded_corners.take().is_some() {
                    changed = true;
                }
                let clear_data_label_formatting = |data_labels: &mut ChartDataLabelsModel| {
                    let changed = data_labels.number_format.is_some()
                        || data_labels.number_format_linked.is_some()
                        || data_labels.position.is_some()
                        || data_labels.separator.is_some();
                    if changed {
                        data_labels.number_format = None;
                        data_labels.number_format_linked = None;
                        data_labels.position = None;
                        data_labels.separator = None;
                        data_labels.dirty = true;
                    }
                    changed
                };
                if let Some(data_labels) = chart.data_labels.as_mut()
                    && clear_data_label_formatting(data_labels)
                {
                    changed = true;
                }
                if let Some(data_table) = chart.data_table.as_mut() {
                    let cleared_data_table = data_table.has_border_horizontal.is_some()
                        || data_table.has_border_vertical.is_some()
                        || data_table.has_border_outline.is_some();
                    if cleared_data_table {
                        data_table.has_border_horizontal = None;
                        data_table.has_border_vertical = None;
                        data_table.has_border_outline = None;
                        data_table.dirty = true;
                        chart.data_table_dirty = true;
                        changed = true;
                    }
                }
                for axis in &mut chart.axes {
                    if axis.tick_label_number_format.is_some()
                        || axis.tick_label_number_format_linked.is_some()
                    {
                        axis.tick_label_number_format = None;
                        axis.tick_label_number_format_linked = None;
                        changed = true;
                    }
                }
                for series in &mut chart.series {
                    let cleared_series = series.bar_shape.is_some()
                        || series.smooth.is_some()
                        || series.marker_style.is_some()
                        || series.marker_size.is_some()
                        || series.invert_if_negative.is_some()
                        || !series.points.is_empty();
                    if cleared_series {
                        series.bar_shape = None;
                        series.smooth = None;
                        series.marker_style = None;
                        series.marker_size = None;
                        series.invert_if_negative = None;
                        series.points.clear();
                        changed = true;
                    }
                    if let Some(data_labels) = series.data_labels.as_mut()
                        && clear_data_label_formatting(data_labels)
                    {
                        changed = true;
                    }
                    for data_labels in series.point_data_labels.values_mut() {
                        if clear_data_label_formatting(data_labels) {
                            changed = true;
                        }
                    }
                }
                if changed {
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(OmValue::Empty)
            }
            "ApplyLayout" => {
                if args.is_empty() || args.len() > 2 {
                    return Err(OmError::invalid_argument(
                        "Chart.ApplyLayout expects Layout and optional ChartType arguments",
                    ));
                }
                self.chart_model(workbook, chart_id)?;
                let layout = coerce_u32_arg(&args[0], "Chart.ApplyLayout Layout")?;
                if !(1..=10).contains(&layout) {
                    return Err(OmError::invalid_argument(
                        "Chart.ApplyLayout Layout expects a value from 1 to 10",
                    ));
                }
                if args.get(1).is_none_or(om_value_is_omitted) {
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    let chart = runtime
                        .loaded
                        .state
                        .charts
                        .get_mut(&chart_id)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                if let Some(chart_type) = args.get(1)
                    && !om_value_is_omitted(chart_type)
                {
                    let chart = self.register_chart_handle(workbook, chart_id);
                    self.dispatch_set(chart, "ChartType", chart_type.clone(), &[])?;
                }
                Ok(OmValue::Empty)
            }
            "ApplyCustomType" => {
                if args.is_empty() || args.len() > 2 {
                    return Err(OmError::invalid_argument(
                        "Chart.ApplyCustomType expects ChartType and optional TypeName arguments",
                    ));
                }
                self.chart_model(workbook, chart_id)?;
                if let Some(type_name) = args.get(1)
                    && !om_value_is_omitted(type_name)
                {
                    match type_name {
                        OmValue::Text(name) if !name.is_empty() => {}
                        OmValue::Text(_) => {
                            return Err(OmError::invalid_argument(
                                "Chart.ApplyCustomType TypeName must not be empty",
                            ));
                        }
                        _ => {
                            return Err(OmError::type_mismatch(
                                "Chart.ApplyCustomType TypeName expects a text value when provided",
                            ));
                        }
                    }
                }
                let chart = self.register_chart_handle(workbook, chart_id);
                self.dispatch_set(chart, "ChartType", args[0].clone(), &[])?;
                Ok(OmValue::Empty)
            }
            "ChartWizard" => {
                if args.len() > 11 {
                    return Err(OmError::invalid_argument(
                        "Chart.ChartWizard accepts at most Source, Gallery, Format, PlotBy, CategoryLabels, SeriesLabels, HasLegend, Title, CategoryTitle, ValueTitle, and ExtraTitle arguments",
                    ));
                }
                self.chart_model(workbook, chart_id)?;
                {
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    runtime
                        .loaded
                        .state
                        .charts
                        .get(&chart_id)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                }
                let chart = self.register_chart_handle(workbook, chart_id);

                if let Some(value) = args.get(1)
                    && !om_value_is_omitted(value)
                {
                    self.dispatch_set(chart, "ChartType", value.clone(), &[])?;
                }
                if let Some(value) = args.get(2)
                    && !om_value_is_omitted(value)
                {
                    let format = coerce_u32_arg(value, "Chart.ChartWizard Format")?;
                    if !(1..=10).contains(&format) {
                        return Err(OmError::invalid_argument(
                            "Chart.ChartWizard Format expects a value from 1 to 10",
                        ));
                    }
                }
                let plot_by =
                    chart_plot_by_from_optional_arg(args.get(3), "Chart.ChartWizard PlotBy")?;
                let label_flag = |index: usize, label: &str| -> OmResult<bool> {
                    let Some(value) = args.get(index) else {
                        return Ok(false);
                    };
                    if om_value_is_omitted(value) {
                        return Ok(false);
                    }
                    let OmValue::Number(number) = value else {
                        return Err(OmError::type_mismatch(format!(
                            "{label} expects a numeric value when provided"
                        )));
                    };
                    if !number.is_finite()
                        || number.fract() != 0.0
                        || *number < 0.0
                        || *number > 1.0
                    {
                        return Err(OmError::invalid_argument(format!(
                            "{label} supports 0 or 1 label rows/columns"
                        )));
                    }
                    Ok(*number == 1.0)
                };
                let category_labels = label_flag(4, "Chart.ChartWizard CategoryLabels")?;
                let series_labels = label_flag(5, "Chart.ChartWizard SeriesLabels")?;

                if let Some(value) = args.first()
                    && !om_value_is_omitted(value)
                {
                    match value {
                        OmValue::Object(_) => {
                            let source_range = self.chart_source_range_from_arg(
                                workbook,
                                value,
                                "Chart.ChartWizard",
                            )?;
                            let new_series = self.chart_series_models_for_range_source(
                                workbook,
                                &source_range,
                                plot_by,
                                0,
                                0,
                                series_labels,
                                category_labels,
                            )?;
                            {
                                let runtime = self.runtime_workbook_mut(workbook)?;
                                if runtime.read_only {
                                    return Err(OmError::new(
                                        OmErrorCode::InvalidState,
                                        "cannot modify a read-only workbook",
                                    ));
                                }
                                let chart_model =
                                    runtime.loaded.state.charts.get_mut(&chart_id).ok_or_else(
                                        || OmError::new(OmErrorCode::NotFound, "chart not found"),
                                    )?;
                                chart_model.series = new_series;
                                chart_model.content_dirty = true;
                                chart_model.dirty = true;
                                runtime.mark_semantic_dirty();
                            }
                            self.stale_series_handles_for_chart(workbook, chart_id);
                            self.find_state = None;
                            self.cut_copy_mode = None;
                            self.clipboard = None;
                        }
                        _ => {
                            return Err(OmError::type_mismatch(
                                "Chart.ChartWizard Source expects a Range object when provided",
                            ));
                        }
                    }
                }

                if let Some(value) = args.get(6)
                    && !om_value_is_omitted(value)
                {
                    let has_legend =
                        coerce_optional_bool_arg(value, false, "Chart.ChartWizard HasLegend")?;
                    self.dispatch_set(chart, "HasLegend", OmValue::Bool(has_legend), &[])?;
                }
                if let Some(value) = args.get(7)
                    && !om_value_is_omitted(value)
                {
                    let OmValue::Text(title) = value else {
                        return Err(OmError::type_mismatch(
                            "Chart.ChartWizard Title expects a text value when provided",
                        ));
                    };
                    self.dispatch_set(chart, "HasTitle", OmValue::Bool(true), &[])?;
                    let OmValue::Object(chart_title) =
                        self.dispatch_get(chart, "ChartTitle", &[])?
                    else {
                        unreachable!("Chart.ChartTitle returned a non-object value")
                    };
                    self.dispatch_set(chart_title, "Text", OmValue::Text(title.clone()), &[])?;
                }
                if let Some(value) = args.get(8)
                    && !om_value_is_omitted(value)
                {
                    let OmValue::Text(title) = value else {
                        return Err(OmError::type_mismatch(
                            "Chart.ChartWizard CategoryTitle expects a text value when provided",
                        ));
                    };
                    let OmValue::Object(axis) = self.dispatch_get(
                        chart,
                        "Axes",
                        &[OmValue::Number(f64::from(XL_CATEGORY))],
                    )?
                    else {
                        unreachable!("Chart.Axes returned a non-object value")
                    };
                    self.dispatch_set(axis, "HasTitle", OmValue::Bool(true), &[])?;
                    let OmValue::Object(axis_title) = self.dispatch_get(axis, "AxisTitle", &[])?
                    else {
                        unreachable!("Axis.AxisTitle returned a non-object value")
                    };
                    self.dispatch_set(axis_title, "Text", OmValue::Text(title.clone()), &[])?;
                }
                if let Some(value) = args.get(9)
                    && !om_value_is_omitted(value)
                {
                    let OmValue::Text(title) = value else {
                        return Err(OmError::type_mismatch(
                            "Chart.ChartWizard ValueTitle expects a text value when provided",
                        ));
                    };
                    let OmValue::Object(axis) =
                        self.dispatch_get(chart, "Axes", &[OmValue::Number(f64::from(XL_VALUE))])?
                    else {
                        unreachable!("Chart.Axes returned a non-object value")
                    };
                    self.dispatch_set(axis, "HasTitle", OmValue::Bool(true), &[])?;
                    let OmValue::Object(axis_title) = self.dispatch_get(axis, "AxisTitle", &[])?
                    else {
                        unreachable!("Axis.AxisTitle returned a non-object value")
                    };
                    self.dispatch_set(axis_title, "Text", OmValue::Text(title.clone()), &[])?;
                }
                if let Some(value) = args.get(10)
                    && !om_value_is_omitted(value)
                {
                    let OmValue::Text(title) = value else {
                        return Err(OmError::type_mismatch(
                            "Chart.ChartWizard ExtraTitle expects a text value when provided",
                        ));
                    };
                    match self.dispatch_get(
                        chart,
                        "Axes",
                        &[OmValue::Number(f64::from(XL_SERIES_AXIS))],
                    ) {
                        Ok(OmValue::Object(axis)) => {
                            self.dispatch_set(axis, "HasTitle", OmValue::Bool(true), &[])?;
                            let OmValue::Object(axis_title) =
                                self.dispatch_get(axis, "AxisTitle", &[])?
                            else {
                                unreachable!("Axis.AxisTitle returned a non-object value")
                            };
                            self.dispatch_set(
                                axis_title,
                                "Text",
                                OmValue::Text(title.clone()),
                                &[],
                            )?;
                        }
                        Err(error) if error.code == OmErrorCode::NotFound => {}
                        Err(error) => return Err(error),
                        Ok(_) => unreachable!("Chart.Axes returned a non-object value"),
                    }
                }
                Ok(OmValue::Empty)
            }
            "ApplyDataLabels" => {
                let data_labels = parse_chart_data_labels_args(args, "Chart")?;
                self.apply_chart_data_labels(workbook, chart_id, data_labels)?;
                Ok(OmValue::Empty)
            }
            "ApplyChartTemplate" => {
                let [file_name] = args else {
                    return Err(OmError::invalid_argument(
                        "Chart.ApplyChartTemplate expects a single FileName argument",
                    ));
                };
                self.chart_model(workbook, chart_id)?;
                let OmValue::Text(file_name) = file_name else {
                    return Err(OmError::type_mismatch(
                        "Chart.ApplyChartTemplate FileName expects a text value",
                    ));
                };
                if file_name.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Chart.ApplyChartTemplate FileName must not be empty",
                    ));
                }
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let chart = runtime
                    .loaded
                    .state
                    .charts
                    .get_mut(&chart_id)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                chart.content_dirty = true;
                chart.dirty = true;
                runtime.mark_semantic_dirty();
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            "SaveChartTemplate" => {
                let [file_name] = args else {
                    return Err(OmError::invalid_argument(
                        "Chart.SaveChartTemplate expects a single FileName argument",
                    ));
                };
                self.chart_model(workbook, chart_id)?;
                let OmValue::Text(file_name) = file_name else {
                    return Err(OmError::type_mismatch(
                        "Chart.SaveChartTemplate FileName expects a text value",
                    ));
                };
                if file_name.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Chart.SaveChartTemplate FileName must not be empty",
                    ));
                }
                Ok(OmValue::Empty)
            }
            "SetDefaultChart" => {
                let [name] = args else {
                    return Err(OmError::invalid_argument(
                        "Chart.SetDefaultChart expects a single Name argument",
                    ));
                };
                self.chart_model(workbook, chart_id)?;
                match name {
                    OmValue::Text(name) => {
                        if name.is_empty() {
                            return Err(OmError::invalid_argument(
                                "Chart.SetDefaultChart Name must not be empty",
                            ));
                        }
                        return Err(OmError::unsupported(
                            "Chart.SetDefaultChart custom chart templates are not supported",
                        ));
                    }
                    OmValue::Number(number) => {
                        if !number.is_finite()
                            || number.fract() != 0.0
                            || *number < i32::MIN as f64
                            || *number > i32::MAX as f64
                        {
                            return Err(OmError::invalid_argument(
                                "Chart.SetDefaultChart Name numeric value must be an integer Excel constant",
                            ));
                        }
                        self.default_chart_type = chart_type_from_excel_value(*number as i32)?;
                    }
                    OmValue::Missing | OmValue::Empty | OmValue::Null => {
                        return Err(OmError::invalid_argument(
                            "Chart.SetDefaultChart Name is required",
                        ));
                    }
                    _ => {
                        return Err(OmError::type_mismatch(
                            "Chart.SetDefaultChart Name expects a text value or numeric Excel constant",
                        ));
                    }
                }
                Ok(OmValue::Empty)
            }
            "SetBackgroundPicture" => {
                let [file_name] = args else {
                    return Err(OmError::invalid_argument(
                        "Chart.SetBackgroundPicture expects a single FileName argument",
                    ));
                };
                self.chart_model(workbook, chart_id)?;
                let OmValue::Text(file_name) = file_name else {
                    return Err(OmError::type_mismatch(
                        "Chart.SetBackgroundPicture FileName expects a text value",
                    ));
                };
                if file_name.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Chart.SetBackgroundPicture FileName must not be empty",
                    ));
                }
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let chart = runtime
                    .loaded
                    .state
                    .charts
                    .get_mut(&chart_id)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                chart.content_dirty = true;
                chart.dirty = true;
                runtime.mark_semantic_dirty();
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            "Paste" => {
                if args.len() > 1 {
                    return Err(OmError::invalid_argument(
                        "Chart.Paste accepts at most a Type argument",
                    ));
                }
                self.chart_model(workbook, chart_id)?;
                let paste_type = match args.first() {
                    None => XL_PASTE_ALL,
                    Some(value) if om_value_is_omitted(value) => XL_PASTE_ALL,
                    Some(OmValue::Number(number)) => {
                        if !number.is_finite()
                            || number.fract() != 0.0
                            || *number < i32::MIN as f64
                            || *number > i32::MAX as f64
                        {
                            return Err(OmError::invalid_argument(
                                "Chart.Paste Type expects an integer XlPasteType value",
                            ));
                        }
                        let paste_type = *number as i32;
                        match paste_type {
                            XL_PASTE_ALL | XL_PASTE_FORMULAS | XL_PASTE_VALUES => paste_type,
                            XL_PASTE_ALL_EXCEPT_BORDERS
                            | XL_PASTE_ALL_MERGING_CONDITIONAL_FORMATS
                            | XL_PASTE_ALL_USING_SOURCE_THEME
                            | XL_PASTE_FORMULAS_AND_NUMBER_FORMATS
                            | XL_PASTE_VALUES_AND_NUMBER_FORMATS
                            | XL_PASTE_FORMATS
                            | XL_PASTE_COLUMN_WIDTHS
                            | XL_PASTE_COMMENTS
                            | XL_PASTE_VALIDATION => {
                                let paste_name = match paste_type {
                                    XL_PASTE_ALL_EXCEPT_BORDERS => "xlPasteAllExceptBorders",
                                    XL_PASTE_ALL_MERGING_CONDITIONAL_FORMATS => {
                                        "xlPasteAllMergingConditionalFormats"
                                    }
                                    XL_PASTE_ALL_USING_SOURCE_THEME => "xlPasteAllUsingSourceTheme",
                                    XL_PASTE_FORMULAS_AND_NUMBER_FORMATS => {
                                        "xlPasteFormulasAndNumberFormats"
                                    }
                                    XL_PASTE_VALUES_AND_NUMBER_FORMATS => {
                                        "xlPasteValuesAndNumberFormats"
                                    }
                                    XL_PASTE_FORMATS => "xlPasteFormats",
                                    XL_PASTE_COLUMN_WIDTHS => "xlPasteColumnWidths",
                                    XL_PASTE_COMMENTS => "xlPasteComments",
                                    XL_PASTE_VALIDATION => "xlPasteValidation",
                                    _ => unreachable!(
                                        "unmodeled chart paste format match is exhaustive"
                                    ),
                                };
                                return Err(OmError::unsupported(format!(
                                    "Chart.Paste Type {paste_name} is not implemented",
                                )));
                            }
                            _ => {
                                return Err(OmError::invalid_argument(
                                    "Chart.Paste Type supports xlPasteAll, xlPasteFormulas, and xlPasteValues",
                                ));
                            }
                        }
                    }
                    Some(_) => {
                        return Err(OmError::type_mismatch(
                            "Chart.Paste Type expects a numeric XlPasteType value when provided",
                        ));
                    }
                };
                let clipboard = self.clipboard.clone().ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::InvalidState,
                        "Chart.Paste requires an active copy or cut range",
                    )
                })?;
                if !matches!(clipboard.mode, XL_COPY | XL_CUT) {
                    return Err(OmError::invalid_state(
                        "Chart.Paste clipboard mode is invalid",
                    ));
                }
                if clipboard.mode == XL_CUT {
                    return Err(OmError::unsupported(
                        "Chart.Paste does not support a Cut range clipboard",
                    ));
                }
                if self.runtime_workbook(workbook)?.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                if matches!(
                    paste_type,
                    XL_PASTE_VALUES | XL_PASTE_VALUES_AND_NUMBER_FORMATS
                ) {
                    let areas = clipboard.range.areas();
                    let pasted_values = if areas.len() == 1 {
                        let area = areas[0];
                        let SheetScope::Single(sheet_id) = area.scope else {
                            return Err(OmError::unsupported(
                                "Chart.Paste xlPasteValues does not support 3D ranges",
                            ));
                        };
                        self.get_range_values(GetRangeValuesSpec {
                            workbook: clipboard.workbook,
                            range: RangeRef::single_rect(
                                clipboard.range.workbook_id(),
                                sheet_id,
                                area.rect,
                            ),
                        })?
                    } else {
                        let mut values = Vec::new();
                        for area in areas {
                            let SheetScope::Single(sheet_id) = area.scope else {
                                return Err(OmError::unsupported(
                                    "Chart.Paste xlPasteValues does not support 3D ranges",
                                ));
                            };
                            let area_values = self.get_range_values(GetRangeValuesSpec {
                                workbook: clipboard.workbook,
                                range: RangeRef::single_rect(
                                    clipboard.range.workbook_id(),
                                    sheet_id,
                                    area.rect,
                                ),
                            })?;
                            values.extend(area_values.values);
                        }
                        OmArray::new(1, values.len(), values)?
                    };
                    let snapshot = self.begin_runtime_workbook_mutation(workbook)?;
                    let paste_result: OmResult<()> = (|| {
                        {
                            let runtime = self.runtime_workbook_mut(workbook)?;
                            if runtime.read_only {
                                return Err(OmError::new(
                                    OmErrorCode::InvalidState,
                                    "cannot modify a read-only workbook",
                                ));
                            }
                            let chart = runtime.loaded.state.charts.get_mut(&chart_id).ok_or_else(
                                || OmError::new(OmErrorCode::NotFound, "chart not found"),
                            )?;
                            chart.series.clear();
                            for group in &mut chart.groups {
                                group.series_raw_indices.clear();
                            }
                            chart.series_topology_dirty = !chart.groups.is_empty();
                            chart.series.push(SeriesModel {
                                name: None,
                                x_values: None,
                                values: None,
                                bubble_size: None,
                                bar_shape: None,
                                smooth: None,
                                marker_style: None,
                                marker_size: None,
                                invert_if_negative: None,
                                points: BTreeMap::new(),
                                data_labels: None,
                                point_data_labels: BTreeMap::new(),
                                raw_index: Some(0),
                                order: Some(0),
                                axis_group: ChartAxisGroup::Primary,
                                is_filtered: false,
                                filter_dirty: false,
                            });
                            if let Some(group) = chart
                                .groups
                                .iter_mut()
                                .find(|group| group.axis_group == ChartAxisGroup::Primary)
                            {
                                group.series_raw_indices.push(0);
                            }
                            normalize_volume_stock_chart(chart);
                            chart.content_dirty = true;
                            chart.dirty = true;
                            runtime.mark_semantic_dirty();
                        }
                        self.cut_copy_mode = None;
                        self.clipboard = None;
                        self.find_state = None;
                        self.stale_series_handles_for_chart(workbook, chart_id);
                        let next_object_handle = self.next_object_handle;
                        let OmValue::Object(series_collection) =
                            self.dispatch_get(handle, "SeriesCollection", &[])?
                        else {
                            return Err(OmError::type_mismatch(
                                "Chart.SeriesCollection did not return an object",
                            ));
                        };
                        let OmValue::Object(series) = self.dispatch_invoke(
                            series_collection,
                            "Item",
                            &[OmValue::Number(1.0)],
                        )?
                        else {
                            return Err(OmError::type_mismatch(
                                "SeriesCollection.Item did not return a Series object",
                            ));
                        };
                        self.dispatch_set(series, "Values", OmValue::Array(pasted_values), &[])?;
                        self.objects
                            .retain(|object_id, _| *object_id < next_object_handle);
                        self.stale_objects
                            .retain(|object_id| *object_id < next_object_handle);
                        self.next_object_handle = next_object_handle;
                        Ok(())
                    })();
                    if paste_result.is_err() {
                        self.rollback_runtime_workbook_mutation(snapshot);
                    }
                    paste_result?;
                } else {
                    let next_object_handle = self.next_object_handle;
                    let source =
                        self.register_range_set_handle(clipboard.workbook, clipboard.range);
                    let paste_result =
                        self.dispatch_invoke(handle, "SetSourceData", &[OmValue::Object(source.0)]);
                    self.objects
                        .retain(|object_id, _| *object_id < next_object_handle);
                    self.stale_objects
                        .retain(|object_id| *object_id < next_object_handle);
                    self.next_object_handle = next_object_handle;
                    paste_result?;
                }
                self.cut_copy_mode = None;
                self.clipboard = None;
                self.find_state = None;
                Ok(OmValue::Empty)
            }
            "Evaluate" => {
                let expression = coerce_evaluate_expression_arg(args, "Chart.Evaluate")?;
                self.chart_model(workbook, chart_id)?;
                let context_sheet_id = if let Some(sheet_id) =
                    self.chart_sheet_id_for_chart(workbook, chart_id)?
                {
                    sheet_id
                } else {
                    let state = &self.runtime_workbook(workbook)?.loaded.state;
                    let host_sheet_id = state
                        .drawings
                        .values()
                        .find_map(|drawing| {
                            drawing
                                .objects
                                .iter()
                                .any(|object| match object {
                                    DrawingObjectModel::ChartFrame(chart_object) => {
                                        chart_object.chart_id == chart_id
                                    }
                                    DrawingObjectModel::UnsupportedRaw { .. } => false,
                                })
                                .then_some(drawing.host_sheet_id)
                        })
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                    self.ensure_grid_worksheet(workbook, host_sheet_id, "Chart.Evaluate")?;
                    host_sheet_id
                };
                self.evaluate_formula_expression(
                    workbook,
                    context_sheet_id,
                    expression,
                    "Chart.Evaluate",
                )
            }
            "CopyPicture" => {
                validate_copy_picture_args(args, 3, "Chart.CopyPicture")?;
                self.chart_model(workbook, chart_id)?;
                self.set_headless_copy_mode();
                Ok(OmValue::Empty)
            }
            "SetElement" => {
                let [element] = args else {
                    return Err(OmError::invalid_argument(
                        "Chart.SetElement expects a single Element argument",
                    ));
                };
                let OmValue::Number(number) = element else {
                    return Err(OmError::type_mismatch(
                        "Chart.SetElement Element expects a numeric value",
                    ));
                };
                if !number.is_finite()
                    || number.fract() != 0.0
                    || *number < i32::MIN as f64
                    || *number > i32::MAX as f64
                {
                    return Err(OmError::invalid_argument(
                        "Chart.SetElement Element expects an integer value",
                    ));
                }
                let element = *number as i32;
                let data_label_position = match element {
                    MSO_ELEMENT_DATA_LABEL_CENTER => Some(ChartDataLabelPosition::Center),
                    MSO_ELEMENT_DATA_LABEL_INSIDE_END => Some(ChartDataLabelPosition::InsideEnd),
                    MSO_ELEMENT_DATA_LABEL_INSIDE_BASE => Some(ChartDataLabelPosition::InsideBase),
                    MSO_ELEMENT_DATA_LABEL_OUTSIDE_END => Some(ChartDataLabelPosition::OutsideEnd),
                    MSO_ELEMENT_DATA_LABEL_LEFT => Some(ChartDataLabelPosition::Left),
                    MSO_ELEMENT_DATA_LABEL_RIGHT => Some(ChartDataLabelPosition::Right),
                    MSO_ELEMENT_DATA_LABEL_TOP => Some(ChartDataLabelPosition::Above),
                    MSO_ELEMENT_DATA_LABEL_BOTTOM => Some(ChartDataLabelPosition::Below),
                    MSO_ELEMENT_DATA_LABEL_BEST_FIT => Some(ChartDataLabelPosition::BestFit),
                    _ => None,
                };
                if element == MSO_ELEMENT_DATA_LABEL_NONE
                    || element == MSO_ELEMENT_DATA_LABEL_SHOW
                    || element == MSO_ELEMENT_DATA_LABEL_CALLOUT
                    || data_label_position.is_some()
                {
                    let data_labels = if element == MSO_ELEMENT_DATA_LABEL_NONE {
                        chart_data_labels_disabled_model()
                    } else {
                        let mut data_labels = chart_data_labels_default_visible_model();
                        data_labels.position = data_label_position;
                        data_labels
                    };
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    let chart = runtime
                        .loaded
                        .state
                        .charts
                        .get_mut(&chart_id)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                    chart.data_labels = Some(data_labels);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                    return Ok(OmValue::Empty);
                }
                let data_table_legend_keys = match element {
                    MSO_ELEMENT_DATA_TABLE_NONE => Some(None),
                    MSO_ELEMENT_DATA_TABLE_SHOW => Some(Some(false)),
                    MSO_ELEMENT_DATA_TABLE_WITH_LEGEND_KEYS => Some(Some(true)),
                    _ => None,
                };
                if let Some(show_legend_key) = data_table_legend_keys {
                    let chart = self.register_chart_handle(workbook, chart_id);
                    self.dispatch_set(
                        chart,
                        "HasDataTable",
                        OmValue::Bool(show_legend_key.is_some()),
                        &[],
                    )?;
                    if let Some(show_legend_key) = show_legend_key {
                        let OmValue::Object(data_table) =
                            self.dispatch_get(chart, "DataTable", &[])?
                        else {
                            unreachable!("Chart.DataTable returned a non-object value")
                        };
                        self.dispatch_set(
                            data_table,
                            "ShowLegendKey",
                            OmValue::Bool(show_legend_key),
                            &[],
                        )?;
                    }
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                    return Ok(OmValue::Empty);
                }
                let chart_group_line_flags = match element {
                    MSO_ELEMENT_LINE_NONE => Some((false, false, false, None)),
                    MSO_ELEMENT_LINE_DROP_LINE => Some((false, true, false, None)),
                    MSO_ELEMENT_LINE_HI_LO_LINE => Some((false, false, true, None)),
                    MSO_ELEMENT_LINE_SERIES_LINE => Some((true, false, false, None)),
                    MSO_ELEMENT_LINE_DROP_HI_LO_LINE => Some((false, true, true, None)),
                    MSO_ELEMENT_UP_DOWN_BARS_NONE => Some((false, false, false, Some(false))),
                    MSO_ELEMENT_UP_DOWN_BARS_SHOW => Some((false, false, false, Some(true))),
                    _ => None,
                };
                if let Some((series_lines, drop_lines, hi_lo_lines, up_down_bars)) =
                    chart_group_line_flags
                {
                    let chart = self.register_chart_handle(workbook, chart_id);
                    let OmValue::Object(chart_groups) =
                        self.dispatch_get(chart, "ChartGroups", &[])?
                    else {
                        unreachable!("Chart.ChartGroups returned a non-object value")
                    };
                    let OmValue::Object(chart_group) =
                        self.dispatch_invoke(chart_groups, "Item", &[OmValue::Number(1.0)])?
                    else {
                        unreachable!("ChartGroups.Item returned a non-object value")
                    };
                    if up_down_bars.is_none() {
                        self.dispatch_set(
                            chart_group,
                            "HasSeriesLines",
                            OmValue::Bool(series_lines),
                            &[],
                        )?;
                        self.dispatch_set(
                            chart_group,
                            "HasDropLines",
                            OmValue::Bool(drop_lines),
                            &[],
                        )?;
                        self.dispatch_set(
                            chart_group,
                            "HasHiLoLines",
                            OmValue::Bool(hi_lo_lines),
                            &[],
                        )?;
                    }
                    if let Some(up_down_bars) = up_down_bars {
                        self.dispatch_set(
                            chart_group,
                            "HasUpDownBars",
                            OmValue::Bool(up_down_bars),
                            &[],
                        )?;
                    }
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                    return Ok(OmValue::Empty);
                }
                let axis_visibility = match element {
                    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_NONE => {
                        Some((XL_CATEGORY, ChartAxisGroup::Primary, false))
                    }
                    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_SHOW => {
                        Some((XL_CATEGORY, ChartAxisGroup::Primary, true))
                    }
                    MSO_ELEMENT_PRIMARY_VALUE_AXIS_NONE => {
                        Some((XL_VALUE, ChartAxisGroup::Primary, false))
                    }
                    MSO_ELEMENT_PRIMARY_VALUE_AXIS_SHOW => {
                        Some((XL_VALUE, ChartAxisGroup::Primary, true))
                    }
                    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_NONE => {
                        Some((XL_CATEGORY, ChartAxisGroup::Secondary, false))
                    }
                    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_SHOW => {
                        Some((XL_CATEGORY, ChartAxisGroup::Secondary, true))
                    }
                    MSO_ELEMENT_SECONDARY_VALUE_AXIS_NONE => {
                        Some((XL_VALUE, ChartAxisGroup::Secondary, false))
                    }
                    MSO_ELEMENT_SECONDARY_VALUE_AXIS_SHOW => {
                        Some((XL_VALUE, ChartAxisGroup::Secondary, true))
                    }
                    MSO_ELEMENT_SERIES_AXIS_NONE => {
                        Some((XL_SERIES_AXIS, ChartAxisGroup::Primary, false))
                    }
                    MSO_ELEMENT_SERIES_AXIS_SHOW => {
                        Some((XL_SERIES_AXIS, ChartAxisGroup::Primary, true))
                    }
                    _ => None,
                };
                if let Some((axis_type, axis_group, has_axis)) = axis_visibility {
                    self.set_chart_axis_presence(
                        workbook, chart_id, axis_type, axis_group, has_axis,
                    )?;
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                    return Ok(OmValue::Empty);
                }
                let gridlines = match element {
                    MSO_ELEMENT_PRIMARY_VALUE_GRIDLINES_NONE => {
                        Some((XL_VALUE, ChartAxisGroup::Primary, false, false))
                    }
                    MSO_ELEMENT_PRIMARY_VALUE_GRIDLINES_MINOR => {
                        Some((XL_VALUE, ChartAxisGroup::Primary, false, true))
                    }
                    MSO_ELEMENT_PRIMARY_VALUE_GRIDLINES_MAJOR => {
                        Some((XL_VALUE, ChartAxisGroup::Primary, true, false))
                    }
                    MSO_ELEMENT_PRIMARY_VALUE_GRIDLINES_MINOR_MAJOR => {
                        Some((XL_VALUE, ChartAxisGroup::Primary, true, true))
                    }
                    MSO_ELEMENT_PRIMARY_CATEGORY_GRIDLINES_NONE => {
                        Some((XL_CATEGORY, ChartAxisGroup::Primary, false, false))
                    }
                    MSO_ELEMENT_PRIMARY_CATEGORY_GRIDLINES_MINOR => {
                        Some((XL_CATEGORY, ChartAxisGroup::Primary, false, true))
                    }
                    MSO_ELEMENT_PRIMARY_CATEGORY_GRIDLINES_MAJOR => {
                        Some((XL_CATEGORY, ChartAxisGroup::Primary, true, false))
                    }
                    MSO_ELEMENT_PRIMARY_CATEGORY_GRIDLINES_MINOR_MAJOR => {
                        Some((XL_CATEGORY, ChartAxisGroup::Primary, true, true))
                    }
                    MSO_ELEMENT_SECONDARY_VALUE_GRIDLINES_NONE => {
                        Some((XL_VALUE, ChartAxisGroup::Secondary, false, false))
                    }
                    MSO_ELEMENT_SECONDARY_VALUE_GRIDLINES_MINOR => {
                        Some((XL_VALUE, ChartAxisGroup::Secondary, false, true))
                    }
                    MSO_ELEMENT_SECONDARY_VALUE_GRIDLINES_MAJOR => {
                        Some((XL_VALUE, ChartAxisGroup::Secondary, true, false))
                    }
                    MSO_ELEMENT_SECONDARY_VALUE_GRIDLINES_MINOR_MAJOR => {
                        Some((XL_VALUE, ChartAxisGroup::Secondary, true, true))
                    }
                    MSO_ELEMENT_SECONDARY_CATEGORY_GRIDLINES_NONE => {
                        Some((XL_CATEGORY, ChartAxisGroup::Secondary, false, false))
                    }
                    MSO_ELEMENT_SECONDARY_CATEGORY_GRIDLINES_MINOR => {
                        Some((XL_CATEGORY, ChartAxisGroup::Secondary, false, true))
                    }
                    MSO_ELEMENT_SECONDARY_CATEGORY_GRIDLINES_MAJOR => {
                        Some((XL_CATEGORY, ChartAxisGroup::Secondary, true, false))
                    }
                    MSO_ELEMENT_SECONDARY_CATEGORY_GRIDLINES_MINOR_MAJOR => {
                        Some((XL_CATEGORY, ChartAxisGroup::Secondary, true, true))
                    }
                    MSO_ELEMENT_SERIES_AXIS_GRIDLINES_NONE => {
                        Some((XL_SERIES_AXIS, ChartAxisGroup::Primary, false, false))
                    }
                    MSO_ELEMENT_SERIES_AXIS_GRIDLINES_MINOR => {
                        Some((XL_SERIES_AXIS, ChartAxisGroup::Primary, false, true))
                    }
                    MSO_ELEMENT_SERIES_AXIS_GRIDLINES_MAJOR => {
                        Some((XL_SERIES_AXIS, ChartAxisGroup::Primary, true, false))
                    }
                    MSO_ELEMENT_SERIES_AXIS_GRIDLINES_MINOR_MAJOR => {
                        Some((XL_SERIES_AXIS, ChartAxisGroup::Primary, true, true))
                    }
                    _ => None,
                };
                if let Some((axis_type, axis_group, major, minor)) = gridlines {
                    self.set_chart_axis_presence(workbook, chart_id, axis_type, axis_group, true)?;
                    let chart = self.register_chart_handle(workbook, chart_id);
                    let OmValue::Object(axis) = self.dispatch_get(
                        chart,
                        "Axes",
                        &[
                            OmValue::Number(f64::from(axis_type)),
                            OmValue::Number(f64::from(match axis_group {
                                ChartAxisGroup::Primary => XL_PRIMARY,
                                ChartAxisGroup::Secondary => XL_SECONDARY,
                            })),
                        ],
                    )?
                    else {
                        unreachable!("Chart.Axes returned a non-object value")
                    };
                    self.dispatch_set(axis, "HasMajorGridlines", OmValue::Bool(major), &[])?;
                    self.dispatch_set(axis, "HasMinorGridlines", OmValue::Bool(minor), &[])?;
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                    return Ok(OmValue::Empty);
                }
                let axis_setting = match element {
                    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_WITHOUT_LABELS => Some((
                        XL_CATEGORY,
                        ChartAxisGroup::Primary,
                        "TickLabelPosition",
                        OmValue::Number(f64::from(XL_TICK_LABEL_POSITION_NONE)),
                    )),
                    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_REVERSE => Some((
                        XL_CATEGORY,
                        ChartAxisGroup::Primary,
                        "ReversePlotOrder",
                        OmValue::Bool(true),
                    )),
                    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_LOG_SCALE => Some((
                        XL_CATEGORY,
                        ChartAxisGroup::Primary,
                        "ScaleType",
                        OmValue::Number(f64::from(XL_SCALE_LOGARITHMIC)),
                    )),
                    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_THOUSANDS => Some((
                        XL_CATEGORY,
                        ChartAxisGroup::Primary,
                        "DisplayUnit",
                        OmValue::Number(f64::from(XL_THOUSANDS)),
                    )),
                    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_MILLIONS => Some((
                        XL_CATEGORY,
                        ChartAxisGroup::Primary,
                        "DisplayUnit",
                        OmValue::Number(f64::from(XL_MILLIONS)),
                    )),
                    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_BILLIONS => Some((
                        XL_CATEGORY,
                        ChartAxisGroup::Primary,
                        "DisplayUnit",
                        OmValue::Number(f64::from(XL_THOUSAND_MILLIONS)),
                    )),
                    MSO_ELEMENT_PRIMARY_VALUE_AXIS_LOG_SCALE => Some((
                        XL_VALUE,
                        ChartAxisGroup::Primary,
                        "ScaleType",
                        OmValue::Number(f64::from(XL_SCALE_LOGARITHMIC)),
                    )),
                    MSO_ELEMENT_PRIMARY_VALUE_AXIS_THOUSANDS => Some((
                        XL_VALUE,
                        ChartAxisGroup::Primary,
                        "DisplayUnit",
                        OmValue::Number(f64::from(XL_THOUSANDS)),
                    )),
                    MSO_ELEMENT_PRIMARY_VALUE_AXIS_MILLIONS => Some((
                        XL_VALUE,
                        ChartAxisGroup::Primary,
                        "DisplayUnit",
                        OmValue::Number(f64::from(XL_MILLIONS)),
                    )),
                    MSO_ELEMENT_PRIMARY_VALUE_AXIS_BILLIONS => Some((
                        XL_VALUE,
                        ChartAxisGroup::Primary,
                        "DisplayUnit",
                        OmValue::Number(f64::from(XL_THOUSAND_MILLIONS)),
                    )),
                    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_WITHOUT_LABELS => Some((
                        XL_CATEGORY,
                        ChartAxisGroup::Secondary,
                        "TickLabelPosition",
                        OmValue::Number(f64::from(XL_TICK_LABEL_POSITION_NONE)),
                    )),
                    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_REVERSE => Some((
                        XL_CATEGORY,
                        ChartAxisGroup::Secondary,
                        "ReversePlotOrder",
                        OmValue::Bool(true),
                    )),
                    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_LOG_SCALE => Some((
                        XL_CATEGORY,
                        ChartAxisGroup::Secondary,
                        "ScaleType",
                        OmValue::Number(f64::from(XL_SCALE_LOGARITHMIC)),
                    )),
                    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_THOUSANDS => Some((
                        XL_CATEGORY,
                        ChartAxisGroup::Secondary,
                        "DisplayUnit",
                        OmValue::Number(f64::from(XL_THOUSANDS)),
                    )),
                    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_MILLIONS => Some((
                        XL_CATEGORY,
                        ChartAxisGroup::Secondary,
                        "DisplayUnit",
                        OmValue::Number(f64::from(XL_MILLIONS)),
                    )),
                    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_BILLIONS => Some((
                        XL_CATEGORY,
                        ChartAxisGroup::Secondary,
                        "DisplayUnit",
                        OmValue::Number(f64::from(XL_THOUSAND_MILLIONS)),
                    )),
                    MSO_ELEMENT_SECONDARY_VALUE_AXIS_LOG_SCALE => Some((
                        XL_VALUE,
                        ChartAxisGroup::Secondary,
                        "ScaleType",
                        OmValue::Number(f64::from(XL_SCALE_LOGARITHMIC)),
                    )),
                    MSO_ELEMENT_SECONDARY_VALUE_AXIS_THOUSANDS => Some((
                        XL_VALUE,
                        ChartAxisGroup::Secondary,
                        "DisplayUnit",
                        OmValue::Number(f64::from(XL_THOUSANDS)),
                    )),
                    MSO_ELEMENT_SECONDARY_VALUE_AXIS_MILLIONS => Some((
                        XL_VALUE,
                        ChartAxisGroup::Secondary,
                        "DisplayUnit",
                        OmValue::Number(f64::from(XL_MILLIONS)),
                    )),
                    MSO_ELEMENT_SECONDARY_VALUE_AXIS_BILLIONS => Some((
                        XL_VALUE,
                        ChartAxisGroup::Secondary,
                        "DisplayUnit",
                        OmValue::Number(f64::from(XL_THOUSAND_MILLIONS)),
                    )),
                    MSO_ELEMENT_SERIES_AXIS_WITHOUT_LABELING => Some((
                        XL_SERIES_AXIS,
                        ChartAxisGroup::Primary,
                        "TickLabelPosition",
                        OmValue::Number(f64::from(XL_TICK_LABEL_POSITION_NONE)),
                    )),
                    MSO_ELEMENT_SERIES_AXIS_REVERSE => Some((
                        XL_SERIES_AXIS,
                        ChartAxisGroup::Primary,
                        "ReversePlotOrder",
                        OmValue::Bool(true),
                    )),
                    _ => None,
                };
                if let Some((axis_type, axis_group, member, value)) = axis_setting {
                    self.set_chart_axis_presence(workbook, chart_id, axis_type, axis_group, true)?;
                    let chart = self.register_chart_handle(workbook, chart_id);
                    let OmValue::Object(axis) = self.dispatch_get(
                        chart,
                        "Axes",
                        &[
                            OmValue::Number(f64::from(axis_type)),
                            OmValue::Number(f64::from(match axis_group {
                                ChartAxisGroup::Primary => XL_PRIMARY,
                                ChartAxisGroup::Secondary => XL_SECONDARY,
                            })),
                        ],
                    )?
                    else {
                        unreachable!("Chart.Axes returned a non-object value")
                    };
                    self.dispatch_set(axis, member, value, &[])?;
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                    return Ok(OmValue::Empty);
                }
                let axis_title = match element {
                    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_NONE => {
                        Some((XL_CATEGORY, ChartAxisGroup::Primary, false))
                    }
                    MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_ADJACENT_TO_AXIS
                    | MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_BELOW_AXIS
                    | MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_ROTATED
                    | MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_VERTICAL
                    | MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_HORIZONTAL => {
                        Some((XL_CATEGORY, ChartAxisGroup::Primary, true))
                    }
                    MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_NONE => {
                        Some((XL_VALUE, ChartAxisGroup::Primary, false))
                    }
                    MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_ADJACENT_TO_AXIS
                    | MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_BELOW_AXIS
                    | MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_ROTATED
                    | MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_VERTICAL
                    | MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_HORIZONTAL => {
                        Some((XL_VALUE, ChartAxisGroup::Primary, true))
                    }
                    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_NONE => {
                        Some((XL_CATEGORY, ChartAxisGroup::Secondary, false))
                    }
                    MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_ADJACENT_TO_AXIS
                    | MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_BELOW_AXIS
                    | MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_ROTATED
                    | MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_VERTICAL
                    | MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_HORIZONTAL => {
                        Some((XL_CATEGORY, ChartAxisGroup::Secondary, true))
                    }
                    MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_NONE => {
                        Some((XL_VALUE, ChartAxisGroup::Secondary, false))
                    }
                    MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_ADJACENT_TO_AXIS
                    | MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_BELOW_AXIS
                    | MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_ROTATED
                    | MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_VERTICAL
                    | MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_HORIZONTAL => {
                        Some((XL_VALUE, ChartAxisGroup::Secondary, true))
                    }
                    MSO_ELEMENT_SERIES_AXIS_TITLE_NONE => {
                        Some((XL_SERIES_AXIS, ChartAxisGroup::Primary, false))
                    }
                    MSO_ELEMENT_SERIES_AXIS_TITLE_ROTATED
                    | MSO_ELEMENT_SERIES_AXIS_TITLE_VERTICAL
                    | MSO_ELEMENT_SERIES_AXIS_TITLE_HORIZONTAL => {
                        Some((XL_SERIES_AXIS, ChartAxisGroup::Primary, true))
                    }
                    _ => None,
                };
                if let Some((axis_type, axis_group, has_title)) = axis_title {
                    if has_title {
                        self.set_chart_axis_presence(
                            workbook, chart_id, axis_type, axis_group, true,
                        )?;
                    }
                    let chart = self.register_chart_handle(workbook, chart_id);
                    let OmValue::Object(axis) = self.dispatch_get(
                        chart,
                        "Axes",
                        &[
                            OmValue::Number(f64::from(axis_type)),
                            OmValue::Number(f64::from(match axis_group {
                                ChartAxisGroup::Primary => XL_PRIMARY,
                                ChartAxisGroup::Secondary => XL_SECONDARY,
                            })),
                        ],
                    )?
                    else {
                        unreachable!("Chart.Axes returned a non-object value")
                    };
                    self.dispatch_set(axis, "HasTitle", OmValue::Bool(has_title), &[])?;
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                    return Ok(OmValue::Empty);
                }
                let valid_unimplemented_element = matches!(
                    element,
                    MSO_ELEMENT_ERROR_BAR_NONE
                        | MSO_ELEMENT_ERROR_BAR_STANDARD_ERROR
                        | MSO_ELEMENT_ERROR_BAR_PERCENTAGE
                        | MSO_ELEMENT_ERROR_BAR_STANDARD_DEVIATION
                        | MSO_ELEMENT_TRENDLINE_NONE
                        | MSO_ELEMENT_TRENDLINE_ADD_LINEAR
                        | MSO_ELEMENT_TRENDLINE_ADD_EXPONENTIAL
                        | MSO_ELEMENT_TRENDLINE_ADD_LINEAR_FORECAST
                        | MSO_ELEMENT_TRENDLINE_ADD_TWO_PERIOD_MOVING_AVERAGE
                        | MSO_ELEMENT_PLOT_AREA_NONE
                        | MSO_ELEMENT_PLOT_AREA_SHOW
                        | MSO_ELEMENT_CHART_WALL_NONE
                        | MSO_ELEMENT_CHART_WALL_SHOW
                        | MSO_ELEMENT_CHART_FLOOR_NONE
                        | MSO_ELEMENT_CHART_FLOOR_SHOW
                );
                if valid_unimplemented_element {
                    {
                        let runtime = self.runtime_workbook_mut(workbook)?;
                        if runtime.read_only {
                            return Err(OmError::new(
                                OmErrorCode::InvalidState,
                                "cannot modify a read-only workbook",
                            ));
                        }
                        runtime.loaded.state.charts.get(&chart_id).ok_or_else(|| {
                            OmError::new(OmErrorCode::NotFound, "chart not found")
                        })?;
                    }
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                    return Ok(OmValue::Empty);
                }
                let changed_title_or_legend = matches!(
                    element,
                    MSO_ELEMENT_CHART_TITLE_NONE
                        | MSO_ELEMENT_CHART_TITLE_CENTERED_OVERLAY
                        | MSO_ELEMENT_CHART_TITLE_ABOVE_CHART
                        | MSO_ELEMENT_LEGEND_NONE
                        | MSO_ELEMENT_LEGEND_RIGHT
                        | MSO_ELEMENT_LEGEND_TOP
                        | MSO_ELEMENT_LEGEND_LEFT
                        | MSO_ELEMENT_LEGEND_BOTTOM
                        | MSO_ELEMENT_LEGEND_RIGHT_OVERLAY
                        | MSO_ELEMENT_LEGEND_LEFT_OVERLAY
                );
                if !changed_title_or_legend {
                    return Err(OmError::invalid_argument(format!(
                        "Chart.SetElement Element {element} is not a valid MsoChartElementType"
                    )));
                }

                let mut stale_titles = false;
                let mut stale_legends = false;
                let mut changed = false;
                {
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    let chart = runtime
                        .loaded
                        .state
                        .charts
                        .get_mut(&chart_id)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                    match element {
                        MSO_ELEMENT_CHART_TITLE_NONE => {
                            if chart.title.take().is_some() {
                                stale_titles = true;
                                chart.content_dirty = true;
                                chart.dirty = true;
                                runtime.mark_semantic_dirty();
                                changed = true;
                            }
                        }
                        MSO_ELEMENT_CHART_TITLE_CENTERED_OVERLAY
                        | MSO_ELEMENT_CHART_TITLE_ABOVE_CHART => {
                            if chart.title.is_none() {
                                chart.title = Some(ChartText {
                                    text: String::new(),
                                });
                                chart.content_dirty = true;
                                chart.dirty = true;
                                runtime.mark_semantic_dirty();
                                changed = true;
                            }
                        }
                        MSO_ELEMENT_LEGEND_NONE => {
                            if chart.legend.take().is_some() {
                                stale_legends = true;
                                chart.content_dirty = true;
                                chart.dirty = true;
                                runtime.mark_semantic_dirty();
                                changed = true;
                            }
                        }
                        MSO_ELEMENT_LEGEND_RIGHT | MSO_ELEMENT_LEGEND_RIGHT_OVERLAY => {
                            let include_in_layout = element != MSO_ELEMENT_LEGEND_RIGHT_OVERLAY;
                            match chart.legend.as_mut() {
                                Some(legend) => {
                                    if !legend.visible
                                        || legend.position != Some(ChartLegendPosition::Right)
                                        || legend.include_in_layout != Some(include_in_layout)
                                    {
                                        legend.visible = true;
                                        legend.position = Some(ChartLegendPosition::Right);
                                        legend.include_in_layout = Some(include_in_layout);
                                        chart.content_dirty = true;
                                        chart.dirty = true;
                                        runtime.mark_semantic_dirty();
                                        changed = true;
                                    }
                                }
                                None => {
                                    chart.legend = Some(LegendModel {
                                        visible: true,
                                        position: Some(ChartLegendPosition::Right),
                                        include_in_layout: Some(include_in_layout),
                                    });
                                    chart.content_dirty = true;
                                    chart.dirty = true;
                                    runtime.mark_semantic_dirty();
                                    changed = true;
                                }
                            }
                        }
                        MSO_ELEMENT_LEGEND_TOP => match chart.legend.as_mut() {
                            Some(legend) => {
                                if !legend.visible
                                    || legend.position != Some(ChartLegendPosition::Top)
                                    || legend.include_in_layout != Some(true)
                                {
                                    legend.visible = true;
                                    legend.position = Some(ChartLegendPosition::Top);
                                    legend.include_in_layout = Some(true);
                                    chart.content_dirty = true;
                                    chart.dirty = true;
                                    runtime.mark_semantic_dirty();
                                    changed = true;
                                }
                            }
                            None => {
                                chart.legend = Some(LegendModel {
                                    visible: true,
                                    position: Some(ChartLegendPosition::Top),
                                    include_in_layout: Some(true),
                                });
                                chart.content_dirty = true;
                                chart.dirty = true;
                                runtime.mark_semantic_dirty();
                                changed = true;
                            }
                        },
                        MSO_ELEMENT_LEGEND_LEFT | MSO_ELEMENT_LEGEND_LEFT_OVERLAY => {
                            let include_in_layout = element != MSO_ELEMENT_LEGEND_LEFT_OVERLAY;
                            match chart.legend.as_mut() {
                                Some(legend) => {
                                    if !legend.visible
                                        || legend.position != Some(ChartLegendPosition::Left)
                                        || legend.include_in_layout != Some(include_in_layout)
                                    {
                                        legend.visible = true;
                                        legend.position = Some(ChartLegendPosition::Left);
                                        legend.include_in_layout = Some(include_in_layout);
                                        chart.content_dirty = true;
                                        chart.dirty = true;
                                        runtime.mark_semantic_dirty();
                                        changed = true;
                                    }
                                }
                                None => {
                                    chart.legend = Some(LegendModel {
                                        visible: true,
                                        position: Some(ChartLegendPosition::Left),
                                        include_in_layout: Some(include_in_layout),
                                    });
                                    chart.content_dirty = true;
                                    chart.dirty = true;
                                    runtime.mark_semantic_dirty();
                                    changed = true;
                                }
                            }
                        }
                        MSO_ELEMENT_LEGEND_BOTTOM => match chart.legend.as_mut() {
                            Some(legend) => {
                                if !legend.visible
                                    || legend.position != Some(ChartLegendPosition::Bottom)
                                    || legend.include_in_layout != Some(true)
                                {
                                    legend.visible = true;
                                    legend.position = Some(ChartLegendPosition::Bottom);
                                    legend.include_in_layout = Some(true);
                                    chart.content_dirty = true;
                                    chart.dirty = true;
                                    runtime.mark_semantic_dirty();
                                    changed = true;
                                }
                            }
                            None => {
                                chart.legend = Some(LegendModel {
                                    visible: true,
                                    position: Some(ChartLegendPosition::Bottom),
                                    include_in_layout: Some(true),
                                });
                                chart.content_dirty = true;
                                chart.dirty = true;
                                runtime.mark_semantic_dirty();
                                changed = true;
                            }
                        },
                        _ => unreachable!("chart SetElement element was matched above"),
                    }
                }
                if stale_titles {
                    self.stale_chart_title_handles_for_chart(workbook, chart_id);
                }
                if stale_legends {
                    self.stale_legend_handles_for_chart(workbook, chart_id);
                }
                if changed {
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(OmValue::Empty)
            }
            "Export" => {
                if args.is_empty() || args.len() > 3 {
                    return Err(OmError::invalid_argument(
                        "Chart.Export expects FileName and optional FilterName and Interactive arguments",
                    ));
                }
                self.chart_model(workbook, chart_id)?;
                let OmValue::Text(file_name) = &args[0] else {
                    return Err(OmError::type_mismatch(
                        "Chart.Export FileName expects a text value",
                    ));
                };
                if file_name.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Chart.Export FileName must not be empty",
                    ));
                }
                if let Some(value) = args.get(1)
                    && !om_value_is_omitted(value)
                    && !matches!(value, OmValue::Text(_))
                {
                    return Err(OmError::type_mismatch(
                        "Chart.Export FilterName expects a text value when provided",
                    ));
                }
                if let Some(value) = args.get(2) {
                    coerce_optional_bool_arg(value, false, "Chart.Export Interactive")?;
                }
                Ok(OmValue::Bool(false))
            }
            "ExportAsFixedFormat" => {
                validate_export_as_fixed_format_args(args, "Chart")?;
                self.chart_model(workbook, chart_id)?;
                Err(unsupported_execution_backend(
                    "Chart",
                    "ExportAsFixedFormat",
                    "fixed-format export",
                ))
            }
            "PrintPreview" => {
                validate_print_preview_args(args, "Chart")?;
                self.chart_model(workbook, chart_id)?;
                Err(unsupported_execution_backend(
                    "Chart",
                    "PrintPreview",
                    "print",
                ))
            }
            "PrintOut" => {
                validate_print_out_args(args, "Chart")?;
                self.chart_model(workbook, chart_id)?;
                Err(unsupported_execution_backend("Chart", "PrintOut", "print"))
            }
            "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Chart.Delete does not accept arguments",
                    ));
                }
                if self.runtime_workbook(workbook)?.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let Some(sheet_id) = self.chart_sheet_id_for_chart(workbook, chart_id)? else {
                    let chart_object_id = self
                        .runtime_workbook(workbook)?
                        .loaded
                        .state
                        .drawings
                        .values()
                        .flat_map(|drawing| drawing.objects.iter())
                        .find_map(|object| match object {
                            DrawingObjectModel::ChartFrame(chart_object)
                                if chart_object.chart_id == chart_id =>
                            {
                                Some(chart_object.id)
                            }
                            DrawingObjectModel::ChartFrame(_)
                            | DrawingObjectModel::UnsupportedRaw { .. } => None,
                        })
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                    return Ok(OmValue::Bool(
                        self.delete_chart_object(workbook, chart_object_id)?,
                    ));
                };
                Self::ensure_pivot_sheet_lifecycle_supported(
                    self.runtime_workbook(workbook)?,
                    "Chart.Delete",
                )?;
                Ok(OmValue::Bool(
                    self.delete_worksheet(workbook, sheet_id, true)?,
                ))
            }
            "SetSourceData" => {
                if args.is_empty() || args.len() > 2 {
                    return Err(OmError::invalid_argument(
                        "Chart.SetSourceData expects Source and optional PlotBy arguments",
                    ));
                }
                let plot_by =
                    chart_plot_by_from_optional_arg(args.get(1), "Chart.SetSourceData PlotBy")?;
                let source_range =
                    self.chart_source_range_from_arg(workbook, &args[0], "Chart.SetSourceData")?;
                let mut new_series = self.chart_series_models_for_range_source(
                    workbook,
                    &source_range,
                    plot_by,
                    0,
                    0,
                    false,
                    false,
                )?;
                let replacement_chart = {
                    let chart = self.chart_model(workbook, chart_id)?;
                    if chart_type_is_volume_stock(&chart.chart_type) && !chart.groups.is_empty() {
                        let expected_series_count = volume_stock_series_count(&chart.chart_type)
                            .expect("volume-stock chart types have a fixed series count");
                        if new_series.len() != expected_series_count {
                            return Err(OmError::invalid_argument(format!(
                                "loaded volume-stock SetSourceData requires exactly {expected_series_count} series"
                            )));
                        }
                        if !chart_group_overlay_is_stable(chart) {
                            return Err(OmError::new(
                                OmErrorCode::InvalidState,
                                "loaded volume-stock series-to-group partition is inconsistent",
                            ));
                        }
                        let mut existing_indices =
                            chart.series.iter().enumerate().collect::<Vec<_>>();
                        existing_indices.sort_by_key(|(series_index, series)| {
                            (series.order.unwrap_or(*series_index as u32), *series_index)
                        });
                        let existing_raw_indices = existing_indices
                            .into_iter()
                            .map(|(_, series)| {
                                series.raw_index.ok_or_else(|| {
                                    OmError::new(
                                        OmErrorCode::InvalidState,
                                        "loaded volume-stock series has no stable c:idx identity",
                                    )
                                })
                            })
                            .collect::<OmResult<Vec<_>>>()?;
                        let mut new_indices = new_series.iter().enumerate().collect::<Vec<_>>();
                        new_indices.sort_by_key(|(series_index, series)| {
                            (series.order.unwrap_or(*series_index as u32), *series_index)
                        });
                        let new_indices = new_indices
                            .into_iter()
                            .map(|(series_index, _)| series_index)
                            .collect::<Vec<_>>();
                        for (series_index, raw_index) in
                            new_indices.into_iter().zip(existing_raw_indices)
                        {
                            new_series[series_index].raw_index = Some(raw_index);
                        }
                        let mut candidate = chart.clone();
                        candidate.series = new_series.clone();
                        normalize_volume_stock_chart(&mut candidate);
                        reconcile_loaded_volume_stock_group_membership(&mut candidate)?;
                        Some(candidate)
                    } else {
                        None
                    }
                };
                {
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    let chart = runtime
                        .loaded
                        .state
                        .charts
                        .get_mut(&chart_id)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                    if let Some(replacement_chart) = replacement_chart {
                        *chart = replacement_chart;
                    } else {
                        chart.series = new_series;
                        normalize_volume_stock_chart(chart);
                    }
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                }
                self.stale_series_handles_for_chart(workbook, chart_id);
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            "Location" => {
                if args.is_empty() || args.len() > 2 {
                    return Err(OmError::invalid_argument(
                        "Chart.Location expects Where and optional Name arguments",
                    ));
                }
                self.chart_model(workbook, chart_id)?;
                let OmValue::Number(where_value) = args[0] else {
                    return Err(OmError::type_mismatch(
                        "Chart.Location Where expects an XlChartLocation numeric value",
                    ));
                };
                if !where_value.is_finite()
                    || where_value.fract() != 0.0
                    || where_value < i32::MIN as f64
                    || where_value > i32::MAX as f64
                {
                    return Err(OmError::invalid_argument(
                        "Chart.Location Where expects an integral XlChartLocation value",
                    ));
                }
                let target_name = match args.get(1) {
                    None => None,
                    Some(value) if om_value_is_omitted(value) => None,
                    Some(OmValue::Text(name)) => Some(name.clone()),
                    Some(_) => {
                        return Err(OmError::type_mismatch(
                            "Chart.Location Name expects a sheet name string when provided",
                        ));
                    }
                };

                if matches!(
                    where_value as i32,
                    XL_LOCATION_AS_NEW_SHEET | XL_LOCATION_AS_OBJECT
                ) {
                    Self::ensure_pivot_sheet_lifecycle_supported(
                        self.runtime_workbook(workbook)?,
                        "Chart.Location",
                    )?;
                }
                match where_value as i32 {
                    XL_LOCATION_AS_NEW_SHEET => {
                        if self.runtime_workbook(workbook)?.read_only {
                            return Err(OmError::new(
                                OmErrorCode::InvalidState,
                                "cannot modify a read-only workbook",
                            ));
                        }
                        let target_chart = if self
                            .chart_sheet_id_for_chart(workbook, chart_id)?
                            .is_some()
                        {
                            self.register_chart_handle_with_chart_object_parent_origin(
                                workbook,
                                chart_id,
                                chart_object_parent,
                            )
                        } else {
                            let Some((source_sheet_id, _, _)) =
                                self.embedded_chart_object_for_chart(workbook, chart_id)?
                            else {
                                return Err(OmError::new(OmErrorCode::NotFound, "chart not found"));
                            };
                            let chart = self.register_chart_handle_with_chart_object_parent_origin(
                                workbook,
                                chart_id,
                                chart_object_parent,
                            );
                            let source_sheet =
                                self.register_worksheet_handle(workbook, source_sheet_id);
                            self.dispatch_invoke(
                                chart,
                                "Move",
                                &[OmValue::Missing, OmValue::Object(source_sheet.0)],
                            )?;
                            let Some((target_workbook, target_chart_id, _)) = self.active_chart
                            else {
                                return Err(OmError::new(
                                    OmErrorCode::InvalidState,
                                    "Chart.Location did not activate the relocated chart",
                                ));
                            };
                            if target_workbook != workbook {
                                return Err(OmError::new(
                                    OmErrorCode::InvalidState,
                                    "Chart.Location relocated the chart to an unexpected workbook",
                                ));
                            }
                            self.register_chart_handle(target_workbook, target_chart_id)
                        };
                        if let Some(name) = target_name {
                            self.dispatch_set(target_chart, "Name", OmValue::Text(name), &[])?;
                        }
                        Ok(OmValue::Object(target_chart))
                    }
                    XL_LOCATION_AS_OBJECT => {
                        if self.runtime_workbook(workbook)?.read_only {
                            return Err(OmError::new(
                                OmErrorCode::InvalidState,
                                "cannot modify a read-only workbook",
                            ));
                        }
                        let Some(target_sheet_name) = target_name else {
                            return Err(OmError::invalid_argument(
                                "Chart.Location Name is required for xlLocationAsObject",
                            ));
                        };
                        let source_chart_sheet_id =
                            self.chart_sheet_id_for_chart(workbook, chart_id)?;
                        let source_embedded_chart_object =
                            self.embedded_chart_object_for_chart(workbook, chart_id)?;
                        let source_chart_name = if let Some((_, _, name)) =
                            source_embedded_chart_object.as_ref()
                        {
                            name.clone()
                        } else {
                            let chart = self.register_chart_handle_with_chart_object_parent_origin(
                                workbook,
                                chart_id,
                                chart_object_parent,
                            );
                            match self.dispatch_get(chart, "Name", &[])? {
                                OmValue::Text(name) => name,
                                _ => unreachable!("Chart.Name returned a non-text value"),
                            }
                        };
                        let geometry = if let Some((_, source_chart_object_id, _)) =
                            source_embedded_chart_object.as_ref()
                        {
                            let chart_object =
                                self.chart_object_model(workbook, *source_chart_object_id)?;
                            [
                                Self::chart_object_geometry_value(chart_object, "Left")?,
                                Self::chart_object_geometry_value(chart_object, "Top")?,
                                Self::chart_object_geometry_value(chart_object, "Width")?,
                                Self::chart_object_geometry_value(chart_object, "Height")?,
                            ]
                        } else {
                            [0.0, 0.0, 480.0, 288.0]
                        };
                        let source_chart = self.chart_model(workbook, chart_id)?.clone();
                        let source_support_sheet_id = source_embedded_chart_object
                            .as_ref()
                            .map(|(sheet_id, _, _)| *sheet_id)
                            .or(source_chart_sheet_id);
                        let source_chart_support_part_sources =
                            if let Some(source_support_sheet_id) = source_support_sheet_id {
                                self.chart_support_part_sources_for_chart(
                                    workbook,
                                    source_support_sheet_id,
                                    &source_chart,
                                )?
                            } else {
                                Vec::new()
                            };
                        let source_pending_chart_relationship_graph =
                            if let Some(source_support_sheet_id) = source_support_sheet_id {
                                self.pending_chart_relationship_graph_for_chart(
                                    workbook,
                                    source_support_sheet_id,
                                    &source_chart,
                                )?
                            } else {
                                None
                            };
                        let target_sheet_id = self
                                .runtime_workbook(workbook)?
                                .loaded
                                .state
                                .worksheets()
                                .iter()
                                .find(|worksheet| {
                                    worksheet.name.eq_ignore_ascii_case(&target_sheet_name)
                                })
                                .map(|worksheet| worksheet.id)
                                .ok_or_else(|| {
                                    OmError::new(
                                        OmErrorCode::NotFound,
                                        format!(
                                            "Chart.Location target worksheet {target_sheet_name:?} was not found"
                                        ),
                                    )
                                })?;
                        self.ensure_grid_worksheet(
                            workbook,
                            target_sheet_id,
                            "Chart.Location xlLocationAsObject",
                        )?;
                        self.ensure_worksheet_visible(
                            workbook,
                            target_sheet_id,
                            "Chart.Location xlLocationAsObject",
                        )?;
                        let target_worksheet =
                            self.register_worksheet_handle(workbook, target_sheet_id);
                        let target_chart_objects =
                            match self.dispatch_get(target_worksheet.0, "ChartObjects", &[])? {
                                OmValue::Object(handle) => handle,
                                _ => unreachable!(
                                    "Worksheet.ChartObjects returned a non-object value"
                                ),
                            };
                        let target_chart_object = match self.dispatch_invoke(
                            target_chart_objects,
                            "Add",
                            &[
                                OmValue::Number(geometry[0]),
                                OmValue::Number(geometry[1]),
                                OmValue::Number(geometry[2]),
                                OmValue::Number(geometry[3]),
                            ],
                        )? {
                            OmValue::Object(handle) => handle,
                            _ => unreachable!("ChartObjects.Add returned a non-object value"),
                        };
                        let target_chart_object_id = match self
                            .runtime_object(target_chart_object)?
                        {
                            RuntimeObjectKind::ChartObject {
                                chart_object_id, ..
                            } => chart_object_id,
                            _ => unreachable!("ChartObjects.Add returned a non-ChartObject handle"),
                        };
                        let temporary_chart_id = self
                            .chart_object_model(workbook, target_chart_object_id)?
                            .chart_id;
                        {
                            let runtime = self.runtime_workbook_mut(workbook)?;
                            let mut replaced = false;
                            for drawing in runtime.loaded.state.drawings.values_mut() {
                                for object in &mut drawing.objects {
                                    let DrawingObjectModel::ChartFrame(chart_object) = object
                                    else {
                                        continue;
                                    };
                                    if chart_object.id != target_chart_object_id {
                                        continue;
                                    }
                                    chart_object.dirty = true;
                                    drawing.dirty = true;
                                    replaced = true;
                                    break;
                                }
                                if replaced {
                                    break;
                                }
                            }
                            if !replaced {
                                return Err(OmError::new(
                                    OmErrorCode::NotFound,
                                    "target chart object not found",
                                ));
                            }
                            let mut moved_chart = source_chart;
                            moved_chart.id = temporary_chart_id;
                            moved_chart.workbook_id = runtime.loaded.state.model().id;
                            moved_chart.raw_part_uri = None;
                            moved_chart.content_dirty = true;
                            moved_chart.dirty = true;
                            runtime
                                .loaded
                                .state
                                .charts
                                .insert(temporary_chart_id, moved_chart);
                            if !source_chart_support_part_sources.is_empty() {
                                runtime
                                    .chart_support_part_sources
                                    .insert(temporary_chart_id, source_chart_support_part_sources);
                            }
                            if let Some(graph) = source_pending_chart_relationship_graph {
                                runtime
                                    .loaded
                                    .pending_chart_relationship_graphs
                                    .insert(temporary_chart_id, graph);
                            }
                            runtime.mark_semantic_dirty();
                            self.find_state = None;
                            self.cut_copy_mode = None;
                            self.clipboard = None;
                        }
                        if let Some((_, source_chart_object_id, _)) = source_embedded_chart_object
                            && source_chart_object_id != target_chart_object_id
                        {
                            self.delete_chart_object(workbook, source_chart_object_id)?;
                        }
                        if let Some(source_sheet_id) = source_chart_sheet_id {
                            self.delete_worksheet(workbook, source_sheet_id, false)?;
                        }
                        self.stale_chart_handles_for_chart(workbook, chart_id);
                        self.stale_series_handles_for_chart(workbook, chart_id);
                        self.set_selection(workbook, target_sheet_id, Rect::single_cell(1, 1));
                        let target_chart = self
                            .register_chart_handle_with_chart_object_parent_origin(
                                workbook,
                                temporary_chart_id,
                                Some(ChartObjectsParent::Worksheet(target_sheet_id)),
                            );
                        self.dispatch_set(
                            target_chart,
                            "Name",
                            OmValue::Text(source_chart_name),
                            &[],
                        )?;
                        {
                            let runtime = self.runtime_workbook_mut(workbook)?;
                            if let Some(worksheet_support_parts) = runtime
                                .loaded
                                .worksheet_support_parts
                                .get_mut(&target_sheet_id)
                            {
                                worksheet_support_parts.relationships_summary = None;
                                worksheet_support_parts.relationships_part_source_bytes = None;
                            }
                        }
                        self.active_chart = Some((
                            workbook,
                            temporary_chart_id,
                            Some(ChartObjectsParent::Worksheet(target_sheet_id)),
                        ));
                        Ok(OmValue::Object(target_chart))
                    }
                    XL_LOCATION_AUTOMATIC => {
                        let target_chart = self
                            .register_chart_handle_with_chart_object_parent_origin(
                                workbook,
                                chart_id,
                                chart_object_parent,
                            );
                        self.active_chart = Some((workbook, chart_id, chart_object_parent));
                        Ok(OmValue::Object(target_chart))
                    }
                    other => Err(OmError::invalid_argument(format!(
                        "Chart.Location Where {other} is not a valid XlChartLocation value"
                    ))),
                }
            }
            "Axes" | "ChartGroups" => {
                self.dispatch_get_chart(workbook, chart_id, chart_object_parent, member, args)
            }
            member if is_chart_group_shortcut_member(member) => self
                .dispatch_get_chart_group_shortcut(
                    workbook,
                    chart_id,
                    chart_object_parent,
                    member,
                    args,
                ),
            "SeriesCollection" | "FullSeriesCollection" => {
                self.dispatch_get_chart(workbook, chart_id, chart_object_parent, member, args)
            }
            _ => Err(OmError::unsupported(format!(
                "Chart.{member} is not implemented as a method"
            ))),
        }
    }
}
