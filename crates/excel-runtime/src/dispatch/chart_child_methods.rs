use super::super::{
    ChartAxisKind, ChartDataLabelsModel, ChartFormatChildKind, ChartFormatParent, ChartId,
    ChartMarkerStyle, ChartObjectId, ChartObjectsParent, ChartTickLabelPosition, ExcelRuntime,
    OmError, OmErrorCode, OmResult, OmValue, Rect, ShapeRangeSource, WorkbookHandle,
    chart_data_labels_count_for_chart_series, chart_data_labels_default_visible_model,
    chart_data_labels_disabled_model, chart_group_overlay_is_stable,
    chart_object_z_order_operation, chart_point_effective_data_labels,
    chart_series_effective_data_labels, chart_type_is_volume_stock,
    chart_type_supports_series_marker, coerce_i32_arg, coerce_optional_bool_arg,
    detach_series_from_chart_group, normalize_volume_stock_chart, om_value_is_omitted,
    parse_chart_data_labels_args, preflight_chart_model_xml, prune_empty_chart_group,
    validate_copy_picture_args,
};

impl ExcelRuntime {
    pub(crate) fn dispatch_invoke_chart_object(
        &mut self,
        workbook: WorkbookHandle,
        chart_object_id: ChartObjectId,
        parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        if matches!(
            member,
            "Activate"
                | "Select"
                | "BringToFront"
                | "Copy"
                | "Cut"
                | "Duplicate"
                | "CopyPicture"
                | "Delete"
                | "SendToBack"
                | "ZOrder"
                | "IncrementLeft"
                | "IncrementTop"
                | "IncrementRotation"
                | "ScaleWidth"
                | "ScaleHeight"
        ) {
            self.focus_member_supported("ChartObject", member, false)?;
        }

        match member {
            "Copy" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "ChartObject.Copy does not accept arguments",
                    ));
                }
                let chart_object = self.chart_object_model(workbook, chart_object_id)?;
                self.chart_model(workbook, chart_object.chart_id)?;
                self.set_headless_copy_mode();
                Ok(OmValue::Empty)
            }
            "Cut" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "ChartObject.Cut does not accept arguments",
                    ));
                }
                let chart_object = self.chart_object_model(workbook, chart_object_id)?;
                self.chart_model(workbook, chart_object.chart_id)?;
                if self.runtime_workbook(workbook)?.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                self.set_headless_cut_mode();
                Ok(OmValue::Empty)
            }
            "Duplicate" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "ChartObject.Duplicate does not accept arguments",
                    ));
                }
                let duplicate_id = self.duplicate_chart_object(workbook, chart_object_id)?;
                Ok(OmValue::Object(
                    self.register_chart_object_handle_with_parent_origin(
                        workbook,
                        duplicate_id,
                        parent,
                    ),
                ))
            }
            "BringToFront" | "SendToBack" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(format!(
                        "ChartObject.{member} does not accept arguments"
                    )));
                }
                self.move_chart_objects_z_order(workbook, &[chart_object_id], member)?;
                Ok(OmValue::Empty)
            }
            "CopyPicture" => {
                validate_copy_picture_args(args, 2, "ChartObject.CopyPicture")?;
                let chart_object = self.chart_object_model(workbook, chart_object_id)?;
                self.chart_model(workbook, chart_object.chart_id)?;
                self.set_headless_copy_mode();
                Ok(OmValue::Empty)
            }
            "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "ChartObject.Delete does not accept arguments",
                    ));
                }
                Ok(OmValue::Bool(
                    self.delete_chart_object(workbook, chart_object_id)?,
                ))
            }
            "ZOrder" => {
                let [command] = args else {
                    return Err(OmError::invalid_argument(
                        "ChartObject.ZOrder expects a single MsoZOrderCmd argument",
                    ));
                };
                let operation = chart_object_z_order_operation(command, "ChartObject")?;
                self.move_chart_objects_z_order(workbook, &[chart_object_id], operation)?;
                Ok(OmValue::Empty)
            }
            "IncrementLeft" | "IncrementTop" | "IncrementRotation" | "ScaleWidth"
            | "ScaleHeight" => {
                let host_sheet_id = self
                    .chart_object_model(workbook, chart_object_id)?
                    .host_sheet_id;
                let parent = parent.unwrap_or(ChartObjectsParent::Worksheet(host_sheet_id));
                let shape_range = self.register_shape_range_handle(
                    workbook,
                    ShapeRangeSource::ChartObject {
                        chart_object_id,
                        parent,
                    },
                );
                self.dispatch_invoke(shape_range, member, args)
            }
            "Activate" | "Select" => {
                if member == "Activate" && !args.is_empty() {
                    return Err(OmError::invalid_argument(format!(
                        "ChartObject.{member} does not accept arguments"
                    )));
                }
                if member == "Select" {
                    if args.len() > 1 {
                        return Err(OmError::invalid_argument(
                            "ChartObject.Select accepts at most a Replace argument",
                        ));
                    }
                    if let Some(value) = args.first()
                        && !om_value_is_omitted(value)
                    {
                        coerce_optional_bool_arg(value, true, "ChartObject.Select Replace")?;
                    }
                }
                let chart_object = self.chart_object_model(workbook, chart_object_id)?.clone();
                self.chart_model(workbook, chart_object.chart_id)?;
                let operation = format!("ChartObject.{member}");
                self.ensure_worksheet_visible(
                    workbook,
                    chart_object.host_sheet_id,
                    operation.as_str(),
                )?;
                self.set_selection(
                    workbook,
                    chart_object.host_sheet_id,
                    Rect::single_cell(1, 1),
                );
                self.active_chart = Some((workbook, chart_object.chart_id, parent));
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "ChartObject.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_series(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "ApplyDataLabels" => {
                let data_labels = parse_chart_data_labels_args(args, "Series")?;
                self.series_model(workbook, chart_id, series_index)?;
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
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let mut changed = false;
                if series.data_labels.as_ref() != Some(&data_labels) {
                    series.data_labels = Some(data_labels);
                    changed = true;
                }
                if !series.point_data_labels.is_empty() {
                    series.point_data_labels.clear();
                    changed = true;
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
            "DataLabels" => self.dispatch_get_series(
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
                member,
                args,
            ),
            "Points" => self.dispatch_get_series(
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
                member,
                args,
            ),
            "ClearFormats" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Series.ClearFormats does not accept arguments",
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
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let changed = series.bar_shape.is_some()
                    || series.smooth.is_some()
                    || series.marker_style.is_some()
                    || series.marker_size.is_some()
                    || series.invert_if_negative.is_some()
                    || !series.points.is_empty();
                series.bar_shape = None;
                series.smooth = None;
                series.marker_style = None;
                series.marker_size = None;
                series.invert_if_negative = None;
                series.points.clear();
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
            "Copy" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Series.Copy does not accept arguments",
                    ));
                }
                self.series_model(workbook, chart_id, series_index)?;
                self.set_headless_copy_mode();
                Ok(OmValue::Empty)
            }
            "Paste" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Series.Paste does not accept arguments",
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
                if !chart_type_supports_series_marker(&chart.chart_type) {
                    return Err(OmError::unsupported(
                        "Series.Paste is only supported for line, scatter, and radar chart types",
                    ));
                }
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                if series.marker_style != Some(ChartMarkerStyle::Picture) {
                    series.marker_style = Some(ChartMarkerStyle::Picture);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(OmValue::Empty)
            }
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Series.Select does not accept arguments",
                    ));
                }
                self.series_model(workbook, chart_id, series_index)?;
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Series.Delete does not accept arguments",
                    ));
                }
                let (group_topology_changed, axis_topology_changed) = {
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
                    if series_index >= chart.series.len() {
                        return Err(OmError::new(OmErrorCode::NotFound, "series not found"));
                    }
                    let mut group_topology_changed = false;
                    let mut axis_topology_changed = false;
                    if !chart.groups.is_empty() {
                        if chart_type_is_volume_stock(&chart.chart_type) {
                            return Err(OmError::unsupported(
                                "loaded volume-stock series deletion requires an atomic cardinality-preserving edit",
                            ));
                        }
                        if !chart_group_overlay_is_stable(chart) {
                            return Err(OmError::new(
                                OmErrorCode::InvalidState,
                                "loaded chart series-to-group partition is inconsistent",
                            ));
                        }
                        let raw_index = chart.series[series_index].raw_index.ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "loaded chart series has no stable c:idx identity",
                            )
                        })?;
                        let source_group_index = detach_series_from_chart_group(chart, raw_index)?;
                        (group_topology_changed, axis_topology_changed) =
                            prune_empty_chart_group(chart, source_group_index);
                    }
                    chart.series.remove(series_index);
                    for (index, series) in chart.series.iter_mut().enumerate() {
                        series.order = u32::try_from(index).ok();
                    }
                    normalize_volume_stock_chart(chart);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    (group_topology_changed, axis_topology_changed)
                };
                if group_topology_changed {
                    self.stale_chart_group_handles_for_chart(workbook, chart_id);
                }
                if axis_topology_changed {
                    self.stale_axis_handles_for_chart(workbook, chart_id);
                }
                self.stale_series_handles_for_chart(workbook, chart_id);
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "Series.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_point(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "ApplyDataLabels" => {
                let data_labels = parse_chart_data_labels_args(args, "Point")?;
                self.validate_point_index(workbook, chart_id, series_index, point_index)?;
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
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let point_index = u32::try_from(point_index).map_err(|_| {
                    OmError::invalid_argument("Point.ApplyDataLabels index is out of bounds")
                })?;
                if series.point_data_labels.get(&point_index) != Some(&data_labels) {
                    series.point_data_labels.insert(point_index, data_labels);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(OmValue::Empty)
            }
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Point.Select does not accept arguments",
                    ));
                }
                self.validate_point_index(workbook, chart_id, series_index, point_index)?;
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            "Copy" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Point.Copy does not accept arguments",
                    ));
                }
                self.validate_point_index(workbook, chart_id, series_index, point_index)?;
                self.set_headless_copy_mode();
                Ok(OmValue::Empty)
            }
            "ClearFormats" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Point.ClearFormats does not accept arguments",
                    ));
                }
                self.validate_point_index(workbook, chart_id, series_index, point_index)?;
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
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let point_index = u32::try_from(point_index).map_err(|_| {
                    OmError::invalid_argument("Point.ClearFormats index is out of bounds")
                })?;
                if let Some(point) = series.points.get_mut(&point_index)
                    && point.explosion.is_some()
                    && point.explosion != Some(0)
                {
                    point.explosion = Some(0);
                    point.dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "Point.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_chart_area(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Copy" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "ChartArea.Copy does not accept arguments",
                    ));
                }
                self.chart_model(workbook, chart_id)?;
                self.set_headless_copy_mode();
                Ok(OmValue::Empty)
            }
            "ClearFormats" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "ChartArea.ClearFormats does not accept arguments",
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
                if chart.rounded_corners.is_some() {
                    chart.rounded_corners = None;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(OmValue::Empty)
            }
            "Clear" | "ClearContents" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(format!(
                        "ChartArea.{member} does not accept arguments"
                    )));
                }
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
                    chart.series.clear();
                    for group in &mut chart.groups {
                        group.series_raw_indices.clear();
                    }
                    chart.series_topology_dirty = !chart.groups.is_empty();
                    normalize_volume_stock_chart(chart);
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
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "ChartArea.Select does not accept arguments",
                    ));
                }
                self.chart_model(workbook, chart_id)?;
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            _ => Err(OmError::unsupported(format!(
                "ChartArea.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_plot_area(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Copy" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "PlotArea.Copy does not accept arguments",
                    ));
                }
                self.chart_model(workbook, chart_id)?;
                self.set_headless_copy_mode();
                Ok(OmValue::Empty)
            }
            "Clear" | "ClearContents" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(format!(
                        "PlotArea.{member} does not accept arguments"
                    )));
                }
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
                    chart.series.clear();
                    for group in &mut chart.groups {
                        group.series_raw_indices.clear();
                    }
                    chart.series_topology_dirty = !chart.groups.is_empty();
                    normalize_volume_stock_chart(chart);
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
            "ClearFormats" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "PlotArea.ClearFormats does not accept arguments",
                    ));
                }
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
                Ok(OmValue::Empty)
            }
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "PlotArea.Select does not accept arguments",
                    ));
                }
                self.chart_model(workbook, chart_id)?;
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            _ => Err(OmError::unsupported(format!(
                "PlotArea.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_axis(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Axis.Select does not accept arguments",
                    ));
                }
                self.axis_model(workbook, chart_id, axis_index)?;
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Axis.Delete does not accept arguments",
                    ));
                }
                let candidate = {
                    let runtime = self.runtime_workbook(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    let mut candidate = runtime
                        .loaded
                        .state
                        .charts
                        .get(&chart_id)
                        .cloned()
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                    let axis = candidate
                        .axes
                        .get_mut(axis_index)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                    if axis.deleted == Some(true) {
                        return Ok(OmValue::Empty);
                    }
                    axis.deleted = Some(true);
                    candidate.content_dirty = true;
                    candidate.dirty = true;
                    preflight_chart_model_xml(runtime, &candidate)?;
                    candidate
                };
                {
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    let chart = runtime
                        .loaded
                        .state
                        .charts
                        .get_mut(&chart_id)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
                    *chart = candidate;
                    runtime.mark_semantic_dirty();
                }
                self.stale_axis_handles_for_chart(workbook, chart_id);
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "Axis.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_chart_title(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "ChartTitle.Select does not accept arguments",
                    ));
                }
                if self.chart_model(workbook, chart_id)?.title.is_none() {
                    return Err(OmError::new(OmErrorCode::NotFound, "chart title not found"));
                }
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "ChartTitle.Delete does not accept arguments",
                    ));
                }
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
                    if chart.title.take().is_none() {
                        return Err(OmError::new(OmErrorCode::NotFound, "chart title not found"));
                    }
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                }
                self.stale_chart_title_handles_for_chart(workbook, chart_id);
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "ChartTitle.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_legend(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "LegendEntries" => {
                let handle = self.register_legend_entries_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                if args.is_empty() {
                    Ok(OmValue::Object(handle))
                } else {
                    self.dispatch_invoke(handle, "Item", args)
                }
            }
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Legend.Select does not accept arguments",
                    ));
                }
                if !self
                    .chart_model(workbook, chart_id)?
                    .legend
                    .as_ref()
                    .is_some_and(|legend| legend.visible)
                {
                    return Err(OmError::new(
                        OmErrorCode::NotFound,
                        "chart legend not found",
                    ));
                }
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            "Clear" | "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(format!(
                        "Legend.{member} does not accept arguments"
                    )));
                }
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
                    if !chart.legend.as_ref().is_some_and(|legend| legend.visible) {
                        return Err(OmError::new(
                            OmErrorCode::NotFound,
                            "chart legend not found",
                        ));
                    }
                    chart.legend = None;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                }
                self.stale_legend_handles_for_chart(workbook, chart_id);
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "Legend.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_legend_entry(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        entry_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "LegendEntry.Select does not accept arguments",
                    ));
                }
                self.validate_legend_entry_index(workbook, chart_id, entry_index)?;
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            _ => Err(OmError::unsupported(format!(
                "LegendEntry.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_data_table(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "DataTable.Select does not accept arguments",
                    ));
                }
                if self.chart_model(workbook, chart_id)?.data_table.is_none() {
                    return Err(OmError::new(
                        OmErrorCode::NotFound,
                        "chart data table not found",
                    ));
                }
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "DataTable.Delete does not accept arguments",
                    ));
                }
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
                    if chart.data_table.take().is_none() {
                        return Err(OmError::new(
                            OmErrorCode::NotFound,
                            "chart data table not found",
                        ));
                    }
                    chart.data_table_dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                }
                self.stale_data_table_handles_for_chart(workbook, chart_id);
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "DataTable.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_chart_format_child(
        &mut self,
        workbook: WorkbookHandle,
        parent: ChartFormatParent,
        kind: ChartFormatChildKind,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "IncrementBrightness" | "IncrementContrast"
                if matches!(kind, ChartFormatChildKind::PictureFormat) =>
            {
                if args.len() != 1 {
                    return Err(OmError::invalid_argument(format!(
                        "PictureFormat.{member} requires one increment argument"
                    )));
                }
                let OmValue::Number(_increment) = args[0] else {
                    return Err(OmError::invalid_argument(format!(
                        "PictureFormat.{member} increment must be numeric"
                    )));
                };
                self.chart_format_parent_object_kind(workbook, parent)?;
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "member {member} is not implemented as a method for this format handle"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_data_labels_member(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Item" => self.dispatch_invoke_data_labels(
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
                member,
                args,
            ),
            "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "DataLabels.Delete does not accept arguments",
                    ));
                }
                self.series_model(workbook, chart_id, series_index)?;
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
                if chart_data_labels_count_for_chart_series(chart, series_index) == 0 {
                    return Err(OmError::new(
                        OmErrorCode::NotFound,
                        "chart data labels not found",
                    ));
                }
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let replacement = chart_data_labels_disabled_model();
                let mut changed = false;
                if series.data_labels.as_ref() != Some(&replacement) {
                    series.data_labels = Some(replacement);
                    changed = true;
                }
                if !series.point_data_labels.is_empty() {
                    series.point_data_labels.clear();
                    changed = true;
                }
                if changed {
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                self.stale_data_labels_handles_for_series(workbook, chart_id, series_index);
                Ok(OmValue::Empty)
            }
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "DataLabels.Select does not accept arguments",
                    ));
                }
                let chart_model = self.chart_model(workbook, chart_id)?;
                if chart_model.series.get(series_index).is_none() {
                    return Err(OmError::new(OmErrorCode::NotFound, "series not found"));
                }
                if chart_data_labels_count_for_chart_series(chart_model, series_index) == 0 {
                    return Err(OmError::new(
                        OmErrorCode::NotFound,
                        "chart data labels not found",
                    ));
                }
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            "ClearFormats" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "DataLabels.ClearFormats does not accept arguments",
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
                if chart_data_labels_count_for_chart_series(chart, series_index) == 0 {
                    return Err(OmError::new(
                        OmErrorCode::NotFound,
                        "chart data labels not found",
                    ));
                }
                let inherited = chart_series_effective_data_labels(chart, series_index).cloned();
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let mut changed = false;
                let clear_formatting = |data_labels: &mut ChartDataLabelsModel| {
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
                if let Some(data_labels) = series.data_labels.as_mut() {
                    if clear_formatting(data_labels) {
                        changed = true;
                    }
                } else if let Some(mut data_labels) = inherited
                    && clear_formatting(&mut data_labels)
                {
                    series.data_labels = Some(data_labels);
                    changed = true;
                }
                for data_labels in series.point_data_labels.values_mut() {
                    if clear_formatting(data_labels) {
                        changed = true;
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
            "Propagate" => {
                let [index] = args else {
                    return Err(OmError::invalid_argument(
                        "DataLabels.Propagate expects a single Index argument",
                    ));
                };
                let index = coerce_i32_arg(index, "DataLabels.Propagate Index")?;
                if index < 0 {
                    return Err(OmError::invalid_argument(
                        "DataLabels.Propagate Index must be zero or a positive data label index",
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
                if chart.series.get(series_index).is_none() {
                    return Err(OmError::new(OmErrorCode::NotFound, "series not found"));
                }
                let label_count = chart_data_labels_count_for_chart_series(chart, series_index);
                if label_count == 0 {
                    return Err(OmError::new(
                        OmErrorCode::NotFound,
                        "chart data labels not found",
                    ));
                }
                if index as usize > label_count {
                    return Err(OmError::invalid_argument(
                        "DataLabels.Propagate Index is out of bounds",
                    ));
                }
                let chart_labels = chart.data_labels.clone();
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                if index == 0 {
                    if !series.point_data_labels.is_empty() {
                        series.point_data_labels.clear();
                        chart.content_dirty = true;
                        chart.dirty = true;
                        runtime.mark_semantic_dirty();
                        self.find_state = None;
                        self.cut_copy_mode = None;
                        self.clipboard = None;
                    }
                } else {
                    let point_index = u32::try_from(index - 1).map_err(|_| {
                        OmError::invalid_argument("DataLabels.Propagate Index is out of bounds")
                    })?;
                    let source = series
                        .point_data_labels
                        .get(&point_index)
                        .cloned()
                        .or_else(|| series.data_labels.clone())
                        .or(chart_labels)
                        .unwrap_or_else(chart_data_labels_default_visible_model);
                    let mut changed = false;
                    for point_index in 0..label_count {
                        let point_index = u32::try_from(point_index).map_err(|_| {
                            OmError::invalid_argument(
                                "DataLabels.Propagate point index is out of bounds",
                            )
                        })?;
                        if series.point_data_labels.get(&point_index) != Some(&source) {
                            series.point_data_labels.insert(point_index, source.clone());
                            changed = true;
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
                }
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "DataLabels.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_leader_lines(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "LeaderLines.Select does not accept arguments",
                    ));
                }
                if !self.leader_lines_visible(workbook, chart_id, series_index)? {
                    return Err(OmError::new(
                        OmErrorCode::NotFound,
                        "leader lines not found",
                    ));
                }
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "LeaderLines.Delete does not accept arguments",
                    ));
                }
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
                    let inherited_data_labels = chart.data_labels.clone();
                    let inherited_has_leader_lines = inherited_data_labels
                        .as_ref()
                        .and_then(|labels| labels.has_leader_lines)
                        .unwrap_or(false);
                    let series = chart
                        .series
                        .get_mut(series_index)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                    if let Some(data_labels) = series.data_labels.as_mut() {
                        if data_labels.has_leader_lines != Some(true) {
                            return Err(OmError::new(
                                OmErrorCode::NotFound,
                                "leader lines not found",
                            ));
                        }
                        data_labels.has_leader_lines = Some(false);
                        data_labels.dirty = true;
                    } else if inherited_has_leader_lines {
                        let mut data_labels = inherited_data_labels
                            .unwrap_or_else(chart_data_labels_default_visible_model);
                        data_labels.has_leader_lines = Some(false);
                        data_labels.dirty = true;
                        series.data_labels = Some(data_labels);
                    } else {
                        return Err(OmError::new(
                            OmErrorCode::NotFound,
                            "leader lines not found",
                        ));
                    }
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                }
                self.stale_leader_lines_handles_for_series(workbook, chart_id, series_index);
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "LeaderLines.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_data_label(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "DataLabel.Delete does not accept arguments",
                    ));
                }
                self.validate_data_label_index(workbook, chart_id, series_index, point_index)?;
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
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let point_index = u32::try_from(point_index)
                    .map_err(|_| OmError::invalid_argument("DataLabel index is out of bounds"))?;
                let replacement = chart_data_labels_disabled_model();
                if series.point_data_labels.get(&point_index) != Some(&replacement) {
                    series.point_data_labels.insert(point_index, replacement);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                self.stale_data_label_handles_for_point(
                    workbook,
                    chart_id,
                    series_index,
                    point_index as usize,
                );
                Ok(OmValue::Empty)
            }
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "DataLabel.Select does not accept arguments",
                    ));
                }
                self.validate_data_label_index(workbook, chart_id, series_index, point_index)?;
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            "ClearFormats" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "DataLabel.ClearFormats does not accept arguments",
                    ));
                }
                self.validate_data_label_index(workbook, chart_id, series_index, point_index)?;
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
                let inherited =
                    chart_point_effective_data_labels(chart, series_index, point_index).cloned();
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let point_index = u32::try_from(point_index)
                    .map_err(|_| OmError::invalid_argument("DataLabel index is out of bounds"))?;
                let changed =
                    if let Some(data_labels) = series.point_data_labels.get_mut(&point_index) {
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
                    } else if let Some(mut data_labels) = inherited {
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
                            series.point_data_labels.insert(point_index, data_labels);
                        }
                        changed
                    } else {
                        false
                    };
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
            _ => Err(OmError::unsupported(format!(
                "DataLabel.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_gridlines(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        major: bool,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Gridlines.Select does not accept arguments",
                    ));
                }
                let axis = self.axis_model(workbook, chart_id, axis_index)?;
                let has_gridlines = if major {
                    axis.has_major_gridlines
                } else {
                    axis.has_minor_gridlines
                };
                if has_gridlines != Some(true) {
                    return Err(OmError::new(OmErrorCode::NotFound, "gridlines not found"));
                }
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Gridlines.Delete does not accept arguments",
                    ));
                }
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
                    let axis = chart
                        .axes
                        .get_mut(axis_index)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                    let target = if major {
                        &mut axis.has_major_gridlines
                    } else {
                        &mut axis.has_minor_gridlines
                    };
                    if *target != Some(true) {
                        return Err(OmError::new(OmErrorCode::NotFound, "gridlines not found"));
                    }
                    *target = Some(false);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                }
                self.stale_gridline_handles_for_axis(workbook, chart_id, axis_index, major);
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "Gridlines.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_axis_title(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "AxisTitle.Select does not accept arguments",
                    ));
                }
                if self
                    .axis_model(workbook, chart_id, axis_index)?
                    .title
                    .is_none()
                {
                    return Err(OmError::new(OmErrorCode::NotFound, "axis title not found"));
                }
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "AxisTitle.Delete does not accept arguments",
                    ));
                }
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
                    let axis = chart
                        .axes
                        .get_mut(axis_index)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                    if axis.title.take().is_none() {
                        return Err(OmError::new(OmErrorCode::NotFound, "axis title not found"));
                    }
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                }
                self.stale_axis_title_handles_for_axis(workbook, chart_id, axis_index);
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "AxisTitle.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_display_unit_label(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "DisplayUnitLabel.Select does not accept arguments",
                    ));
                }
                let axis = self.axis_model(workbook, chart_id, axis_index)?;
                if axis.kind != ChartAxisKind::Value
                    || axis.display_unit.is_none()
                    || axis.has_display_unit_label != Some(true)
                {
                    return Err(OmError::new(
                        OmErrorCode::NotFound,
                        "display unit label not found",
                    ));
                }
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "DisplayUnitLabel.Delete does not accept arguments",
                    ));
                }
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
                    let axis = chart
                        .axes
                        .get_mut(axis_index)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                    if axis.kind != ChartAxisKind::Value
                        || axis.display_unit.is_none()
                        || axis.has_display_unit_label != Some(true)
                    {
                        return Err(OmError::new(
                            OmErrorCode::NotFound,
                            "display unit label not found",
                        ));
                    }
                    axis.has_display_unit_label = Some(false);
                    axis.display_unit_label = None;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                }
                self.stale_display_unit_label_handles_for_axis(workbook, chart_id, axis_index);
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "DisplayUnitLabel.{member} is not implemented as a method"
            ))),
        }
    }

    pub(crate) fn dispatch_invoke_tick_labels(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        match member {
            "Select" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "TickLabels.Select does not accept arguments",
                    ));
                }
                self.axis_model(workbook, chart_id, axis_index)?;
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_invoke(chart, "Select", &[])
            }
            "Delete" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "TickLabels.Delete does not accept arguments",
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
                let axis = chart
                    .axes
                    .get_mut(axis_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                if axis.tick_label_position != Some(ChartTickLabelPosition::None) {
                    axis.tick_label_position = Some(ChartTickLabelPosition::None);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(OmValue::Empty)
            }
            _ => Err(OmError::unsupported(format!(
                "TickLabels.{member} is not implemented as a method"
            ))),
        }
    }
}
