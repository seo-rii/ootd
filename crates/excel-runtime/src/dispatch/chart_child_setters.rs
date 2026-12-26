use super::super::{
    ChartAxisCrosses, ChartAxisDisplayUnit, ChartAxisKind, ChartAxisScaleType, ChartAxisTimeUnit,
    ChartId, ChartLayoutMode, ChartLayoutTarget, ChartLegendPosition, ChartManualLayout, ChartText,
    ExcelRuntime, OmError, OmErrorCode, OmResult, OmValue, WorkbookHandle, XL_AUTOMATIC_SCALE,
    XL_CATEGORY_SCALE, XL_DISPLAY_UNIT_CUSTOM, XL_DISPLAY_UNIT_NONE, XL_LEGEND_POSITION_BOTTOM,
    XL_LEGEND_POSITION_CORNER, XL_LEGEND_POSITION_CUSTOM, XL_LEGEND_POSITION_LEFT,
    XL_LEGEND_POSITION_RIGHT, XL_LEGEND_POSITION_TOP, XL_TIME_SCALE,
    chart_axis_crosses_from_excel_value, chart_axis_scale_type_from_excel_value,
    chart_axis_time_unit_from_excel_value, chart_built_in_display_unit_from_excel_value,
    chart_data_label_position_from_excel_value, chart_data_labels_default_visible_model,
    chart_data_labels_disabled_model, chart_data_labels_refresh_type_after_flag_change,
    chart_point_effective_data_labels, chart_tick_label_position_from_excel_value,
    chart_tick_mark_from_excel_value, chart_type_supports_explosion, coerce_i32_arg,
    coerce_u32_arg, set_chart_data_labels_type,
};

impl ExcelRuntime {
    pub(crate) fn dispatch_set_chart_area(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "ChartArea.{member} does not accept index arguments"
            )));
        }
        match member {
            "RoundedCorners" => {
                let OmValue::Bool(rounded_corners) = value else {
                    return Err(OmError::type_mismatch(
                        "ChartArea.RoundedCorners expects a boolean value",
                    ));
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
                if chart.rounded_corners != Some(rounded_corners) {
                    chart.rounded_corners = Some(rounded_corners);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "ChartArea.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_plot_area(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "PlotArea.{member} does not accept index arguments"
            )));
        }
        match member {
            "Left" | "Top" | "Width" | "Height" | "InsideLeft" | "InsideTop" | "InsideWidth"
            | "InsideHeight" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "PlotArea.{member} expects a numeric value"
                    )));
                };
                if !number.is_finite() {
                    return Err(OmError::invalid_argument(format!(
                        "PlotArea.{member} expects a finite value"
                    )));
                }
                let (_, chart_object_id, _) = self
                    .embedded_chart_object_for_chart(workbook, chart_id)?
                    .ok_or_else(|| {
                        OmError::unsupported(
                            "PlotArea geometry is only writable for embedded charts",
                        )
                    })?;
                let chart_object = self.chart_object_model(workbook, chart_object_id)?;
                let dimension_member =
                    if matches!(member, "Left" | "Width" | "InsideLeft" | "InsideWidth") {
                        "Width"
                    } else {
                        "Height"
                    };
                let dimension = Self::chart_object_geometry_value(chart_object, dimension_member)?;
                if dimension <= 0.0 {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "PlotArea geometry requires a positive chart dimension",
                    ));
                }
                if number < 0.0 || number > dimension {
                    return Err(OmError::invalid_argument(format!(
                        "PlotArea.{member} must be between 0 and {dimension} points"
                    )));
                }
                let fraction = number / dimension;
                let target = if member.starts_with("Inside") {
                    ChartLayoutTarget::Inner
                } else {
                    ChartLayoutTarget::Outer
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
                let previous = chart.plot_area_layout;
                let layout = chart
                    .plot_area_layout
                    .get_or_insert_with(ChartManualLayout::default);
                layout.target = target;
                match member {
                    "Left" | "InsideLeft" => {
                        layout.x_mode = ChartLayoutMode::Edge;
                        layout.x = Some(fraction);
                    }
                    "Top" | "InsideTop" => {
                        layout.y_mode = ChartLayoutMode::Edge;
                        layout.y = Some(fraction);
                    }
                    "Width" | "InsideWidth" => {
                        layout.width_mode = ChartLayoutMode::Factor;
                        layout.width = Some(fraction);
                    }
                    "Height" | "InsideHeight" => {
                        layout.height_mode = ChartLayoutMode::Factor;
                        layout.height = Some(fraction);
                    }
                    _ => unreachable!("PlotArea geometry member was matched"),
                }
                if chart.plot_area_layout != previous {
                    chart.plot_area_layout_dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "PlotArea.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_point(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "Point.{member} does not accept index arguments"
            )));
        }
        match member {
            "Explosion" => {
                let numeric_value = coerce_i32_arg(&value, "Point.Explosion")?;
                if !(0..=400).contains(&numeric_value) {
                    return Err(OmError::invalid_argument(
                        "Point.Explosion must be between 0 and 400",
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
                if !chart_type_supports_explosion(&chart.chart_type) {
                    return Err(OmError::unsupported(
                        "Point.Explosion is only supported for pie, 3D pie, and doughnut charts",
                    ));
                }
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let point_index = u32::try_from(point_index).map_err(|_| {
                    OmError::invalid_argument("Point.Explosion index is out of bounds")
                })?;
                let numeric_value = numeric_value as u16;
                let point = series.points.entry(point_index).or_default();
                if point.explosion != Some(numeric_value) {
                    point.explosion = Some(numeric_value);
                    point.dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "HasDataLabel" => {
                let OmValue::Bool(has_data_label) = value else {
                    return Err(OmError::type_mismatch(
                        "Point.HasDataLabel expects a boolean value",
                    ));
                };
                self.validate_point_index(workbook, chart_id, series_index, point_index)?;
                let replacement = if has_data_label {
                    chart_data_labels_default_visible_model()
                } else {
                    chart_data_labels_disabled_model()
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
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let point_index = u32::try_from(point_index).map_err(|_| {
                    OmError::invalid_argument("Point.HasDataLabel index is out of bounds")
                })?;
                if series.point_data_labels.get(&point_index) != Some(&replacement) {
                    series.point_data_labels.insert(point_index, replacement);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "Point.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_data_label(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "DataLabel.{member} does not accept index arguments"
            )));
        }
        self.validate_data_label_index(workbook, chart_id, series_index, point_index)?;
        match member {
            "Type" => {
                let label_type = coerce_i32_arg(&value, "DataLabel.Type")?;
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
                let inherited = chart_point_effective_data_labels(chart, series_index, point_index)
                    .cloned()
                    .unwrap_or_else(chart_data_labels_disabled_model);
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let point_index = u32::try_from(point_index)
                    .map_err(|_| OmError::invalid_argument("DataLabel index is out of bounds"))?;
                let data_labels = series
                    .point_data_labels
                    .entry(point_index)
                    .or_insert(inherited);
                if set_chart_data_labels_type(data_labels, label_type)? {
                    data_labels.dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "ShowLegendKey" | "HasLeaderLines" | "ShowSeriesName" | "ShowCategoryName"
            | "ShowValue" | "ShowPercentage" | "ShowBubbleSize" => {
                let OmValue::Bool(enabled) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "DataLabel.{member} expects a boolean value"
                    )));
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
                let inherited = chart_point_effective_data_labels(chart, series_index, point_index)
                    .cloned()
                    .unwrap_or_else(chart_data_labels_disabled_model);
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let point_index = u32::try_from(point_index)
                    .map_err(|_| OmError::invalid_argument("DataLabel index is out of bounds"))?;
                let data_labels = series
                    .point_data_labels
                    .entry(point_index)
                    .or_insert(inherited);
                let target = match member {
                    "ShowLegendKey" => &mut data_labels.show_legend_key,
                    "HasLeaderLines" => &mut data_labels.has_leader_lines,
                    "ShowSeriesName" => &mut data_labels.show_series_name,
                    "ShowCategoryName" => &mut data_labels.show_category_name,
                    "ShowValue" => &mut data_labels.show_value,
                    "ShowPercentage" => &mut data_labels.show_percentage,
                    "ShowBubbleSize" => &mut data_labels.show_bubble_size,
                    _ => unreachable!("matched data label boolean property"),
                };
                if *target != Some(enabled) {
                    *target = Some(enabled);
                    chart_data_labels_refresh_type_after_flag_change(data_labels, member);
                    data_labels.dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "NumberFormat" | "NumberFormatLocal" => {
                let OmValue::Text(format_code) = value else {
                    return Err(OmError::type_mismatch(
                        "DataLabel.NumberFormat expects a text value",
                    ));
                };
                if format_code.is_empty() {
                    return Err(OmError::invalid_argument(
                        "DataLabel.NumberFormat must not be empty",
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
                let inherited = chart_point_effective_data_labels(chart, series_index, point_index)
                    .cloned()
                    .unwrap_or_else(chart_data_labels_disabled_model);
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let point_index = u32::try_from(point_index)
                    .map_err(|_| OmError::invalid_argument("DataLabel index is out of bounds"))?;
                let data_labels = series
                    .point_data_labels
                    .entry(point_index)
                    .or_insert(inherited);
                if data_labels.number_format.as_deref() != Some(format_code.as_str())
                    || data_labels.number_format_linked != Some(false)
                {
                    data_labels.number_format = Some(format_code);
                    data_labels.number_format_linked = Some(false);
                    data_labels.dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "NumberFormatLinked" => {
                let OmValue::Bool(linked) = value else {
                    return Err(OmError::type_mismatch(
                        "DataLabel.NumberFormatLinked expects a boolean value",
                    ));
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
                let inherited = chart_point_effective_data_labels(chart, series_index, point_index)
                    .cloned()
                    .unwrap_or_else(chart_data_labels_disabled_model);
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let point_index = u32::try_from(point_index)
                    .map_err(|_| OmError::invalid_argument("DataLabel index is out of bounds"))?;
                let data_labels = series
                    .point_data_labels
                    .entry(point_index)
                    .or_insert(inherited);
                let next_format = if linked {
                    data_labels.number_format.clone()
                } else {
                    Some(
                        data_labels
                            .number_format
                            .clone()
                            .unwrap_or_else(|| "General".to_string()),
                    )
                };
                if data_labels.number_format_linked != Some(linked)
                    || data_labels.number_format != next_format
                {
                    data_labels.number_format_linked = Some(linked);
                    data_labels.number_format = next_format;
                    data_labels.dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "Position" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "DataLabel.Position expects an XlDataLabelPosition numeric value",
                    ));
                };
                if !number.is_finite()
                    || number.fract() != 0.0
                    || number < i32::MIN as f64
                    || number > i32::MAX as f64
                {
                    return Err(OmError::invalid_argument(
                        "DataLabel.Position expects an integral XlDataLabelPosition value",
                    ));
                }
                let position = chart_data_label_position_from_excel_value(number as i32)?;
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
                let inherited = chart_point_effective_data_labels(chart, series_index, point_index)
                    .cloned()
                    .unwrap_or_else(chart_data_labels_disabled_model);
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let point_index = u32::try_from(point_index)
                    .map_err(|_| OmError::invalid_argument("DataLabel index is out of bounds"))?;
                let data_labels = series
                    .point_data_labels
                    .entry(point_index)
                    .or_insert(inherited);
                if data_labels.position != Some(position) {
                    data_labels.position = Some(position);
                    data_labels.dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "Separator" => {
                let OmValue::Text(separator) = value else {
                    return Err(OmError::type_mismatch(
                        "DataLabel.Separator expects a text value",
                    ));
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
                let inherited = chart_point_effective_data_labels(chart, series_index, point_index)
                    .cloned()
                    .unwrap_or_else(chart_data_labels_disabled_model);
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let point_index = u32::try_from(point_index)
                    .map_err(|_| OmError::invalid_argument("DataLabel index is out of bounds"))?;
                let data_labels = series
                    .point_data_labels
                    .entry(point_index)
                    .or_insert(inherited);
                if data_labels.separator.as_deref() != Some(separator.as_str()) {
                    data_labels.separator = Some(separator);
                    data_labels.dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "DataLabel.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_chart_title(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "ChartTitle.{member} does not accept index arguments"
            )));
        }
        match member {
            "Text" | "Caption" => {
                let OmValue::Text(text) = value else {
                    return Err(OmError::type_mismatch(
                        "ChartTitle.Text expects a text value",
                    ));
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
                let title = chart
                    .title
                    .as_mut()
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart title not found"))?;
                if title.text != text {
                    title.text = text;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "ChartTitle.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_legend(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "Legend.{member} does not accept index arguments"
            )));
        }
        match member {
            "Position" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "Legend.Position expects an XlLegendPosition numeric value",
                    ));
                };
                if !number.is_finite()
                    || number.fract() != 0.0
                    || number < i32::MIN as f64
                    || number > i32::MAX as f64
                {
                    return Err(OmError::invalid_argument(
                        "Legend.Position expects an integral XlLegendPosition value",
                    ));
                }
                let position = match number as i32 {
                    XL_LEGEND_POSITION_BOTTOM => ChartLegendPosition::Bottom,
                    XL_LEGEND_POSITION_CORNER => ChartLegendPosition::Corner,
                    XL_LEGEND_POSITION_CUSTOM => ChartLegendPosition::Custom,
                    XL_LEGEND_POSITION_LEFT => ChartLegendPosition::Left,
                    XL_LEGEND_POSITION_RIGHT => ChartLegendPosition::Right,
                    XL_LEGEND_POSITION_TOP => ChartLegendPosition::Top,
                    _ => {
                        return Err(OmError::invalid_argument(
                            "Legend.Position supports bottom, corner, custom, left, right, and top",
                        ));
                    }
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
                let legend = chart
                    .legend
                    .as_mut()
                    .filter(|legend| legend.visible)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart legend not found"))?;
                if legend.position != Some(position) {
                    legend.position = Some(position);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "IncludeInLayout" => {
                let OmValue::Bool(include_in_layout) = value else {
                    return Err(OmError::type_mismatch(
                        "Legend.IncludeInLayout expects a boolean value",
                    ));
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
                let legend = chart
                    .legend
                    .as_mut()
                    .filter(|legend| legend.visible)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart legend not found"))?;
                if legend.include_in_layout != Some(include_in_layout) {
                    legend.include_in_layout = Some(include_in_layout);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "Legend.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_data_table(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "DataTable.{member} does not accept index arguments"
            )));
        }
        let OmValue::Bool(flag) = value else {
            return Err(OmError::type_mismatch(format!(
                "DataTable.{member} expects a boolean value"
            )));
        };
        if !matches!(
            member,
            "HasBorderHorizontal" | "HasBorderVertical" | "HasBorderOutline" | "ShowLegendKey"
        ) {
            return Err(OmError::unsupported(format!(
                "DataTable.{member} is not writable"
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
        let data_table = chart
            .data_table
            .as_mut()
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart data table not found"))?;
        let target = match member {
            "HasBorderHorizontal" => &mut data_table.has_border_horizontal,
            "HasBorderVertical" => &mut data_table.has_border_vertical,
            "HasBorderOutline" => &mut data_table.has_border_outline,
            "ShowLegendKey" => &mut data_table.show_legend_key,
            _ => unreachable!("checked DataTable writable member"),
        };
        if *target != Some(flag) {
            *target = Some(flag);
            data_table.dirty = true;
            chart.data_table_dirty = true;
            chart.content_dirty = true;
            chart.dirty = true;
            runtime.mark_semantic_dirty();
            self.find_state = None;
            self.cut_copy_mode = None;
            self.clipboard = None;
        }
        Ok(())
    }

    pub(crate) fn dispatch_set_data_labels(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "DataLabels.{member} does not accept index arguments"
            )));
        }
        self.series_model(workbook, chart_id, series_index)?;
        match member {
            "Type" => {
                let label_type = coerce_i32_arg(&value, "DataLabels.Type")?;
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
                let inherited = chart
                    .data_labels
                    .clone()
                    .unwrap_or_else(chart_data_labels_disabled_model);
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let data_labels = series.data_labels.get_or_insert(inherited);
                if set_chart_data_labels_type(data_labels, label_type)? {
                    data_labels.dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "ShowLegendKey" | "HasLeaderLines" | "ShowSeriesName" | "ShowCategoryName"
            | "ShowValue" | "ShowPercentage" | "ShowBubbleSize" => {
                let OmValue::Bool(enabled) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "DataLabels.{member} expects a boolean value"
                    )));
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
                let inherited = chart
                    .data_labels
                    .clone()
                    .unwrap_or_else(chart_data_labels_disabled_model);
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let data_labels = series.data_labels.get_or_insert(inherited);
                let target = match member {
                    "ShowLegendKey" => &mut data_labels.show_legend_key,
                    "HasLeaderLines" => &mut data_labels.has_leader_lines,
                    "ShowSeriesName" => &mut data_labels.show_series_name,
                    "ShowCategoryName" => &mut data_labels.show_category_name,
                    "ShowValue" => &mut data_labels.show_value,
                    "ShowPercentage" => &mut data_labels.show_percentage,
                    "ShowBubbleSize" => &mut data_labels.show_bubble_size,
                    _ => unreachable!("matched data label boolean property"),
                };
                if *target != Some(enabled) {
                    *target = Some(enabled);
                    chart_data_labels_refresh_type_after_flag_change(data_labels, member);
                    data_labels.dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "NumberFormat" | "NumberFormatLocal" => {
                let OmValue::Text(format_code) = value else {
                    return Err(OmError::type_mismatch(
                        "DataLabels.NumberFormat expects a text value",
                    ));
                };
                if format_code.is_empty() {
                    return Err(OmError::invalid_argument(
                        "DataLabels.NumberFormat must not be empty",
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
                let inherited = chart
                    .data_labels
                    .clone()
                    .unwrap_or_else(chart_data_labels_disabled_model);
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let data_labels = series.data_labels.get_or_insert(inherited);
                if data_labels.number_format.as_deref() != Some(format_code.as_str())
                    || data_labels.number_format_linked != Some(false)
                {
                    data_labels.number_format = Some(format_code);
                    data_labels.number_format_linked = Some(false);
                    data_labels.dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "NumberFormatLinked" => {
                let OmValue::Bool(linked) = value else {
                    return Err(OmError::type_mismatch(
                        "DataLabels.NumberFormatLinked expects a boolean value",
                    ));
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
                let inherited = chart
                    .data_labels
                    .clone()
                    .unwrap_or_else(chart_data_labels_disabled_model);
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let data_labels = series.data_labels.get_or_insert(inherited);
                let next_format = if linked {
                    data_labels.number_format.clone()
                } else {
                    Some(
                        data_labels
                            .number_format
                            .clone()
                            .unwrap_or_else(|| "General".to_string()),
                    )
                };
                if data_labels.number_format_linked != Some(linked)
                    || data_labels.number_format != next_format
                {
                    data_labels.number_format_linked = Some(linked);
                    data_labels.number_format = next_format;
                    data_labels.dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "Position" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "DataLabels.Position expects an XlDataLabelPosition numeric value",
                    ));
                };
                if !number.is_finite()
                    || number.fract() != 0.0
                    || number < i32::MIN as f64
                    || number > i32::MAX as f64
                {
                    return Err(OmError::invalid_argument(
                        "DataLabels.Position expects an integral XlDataLabelPosition value",
                    ));
                }
                let position = chart_data_label_position_from_excel_value(number as i32)?;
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
                let inherited = chart
                    .data_labels
                    .clone()
                    .unwrap_or_else(chart_data_labels_disabled_model);
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let data_labels = series.data_labels.get_or_insert(inherited);
                if data_labels.position != Some(position) {
                    data_labels.position = Some(position);
                    data_labels.dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "Separator" => {
                let OmValue::Text(separator) = value else {
                    return Err(OmError::type_mismatch(
                        "DataLabels.Separator expects a text value",
                    ));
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
                let inherited = chart
                    .data_labels
                    .clone()
                    .unwrap_or_else(chart_data_labels_disabled_model);
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                let data_labels = series.data_labels.get_or_insert(inherited);
                if data_labels.separator.as_deref() != Some(separator.as_str()) {
                    data_labels.separator = Some(separator);
                    data_labels.dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "DataLabels.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_axis(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "Axis.{member} does not accept index arguments"
            )));
        }
        match member {
            "HasTitle" => {
                let OmValue::Bool(has_title) = value else {
                    return Err(OmError::type_mismatch(
                        "Axis.HasTitle expects a boolean value",
                    ));
                };
                let removed_axis_title = {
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
                    let mut removed_axis_title = false;
                    let changed = if has_title {
                        if axis.title.is_none() {
                            axis.title = Some(ChartText {
                                text: String::new(),
                            });
                            true
                        } else {
                            false
                        }
                    } else if axis.title.is_some() {
                        axis.title = None;
                        removed_axis_title = true;
                        true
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
                    removed_axis_title
                };
                if removed_axis_title {
                    self.stale_axis_title_handles_for_axis(workbook, chart_id, axis_index);
                }
                Ok(())
            }
            "HasMajorGridlines" | "HasMinorGridlines" => {
                let OmValue::Bool(has_gridlines) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "Axis.{member} expects a boolean value"
                    )));
                };
                let major = member == "HasMajorGridlines";
                let removed_gridlines = {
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
                    let target = match member {
                        "HasMajorGridlines" => &mut axis.has_major_gridlines,
                        "HasMinorGridlines" => &mut axis.has_minor_gridlines,
                        _ => unreachable!("matched axis gridline property"),
                    };
                    let changed = *target != Some(has_gridlines);
                    if changed {
                        *target = Some(has_gridlines);
                        chart.content_dirty = true;
                        chart.dirty = true;
                        runtime.mark_semantic_dirty();
                        self.find_state = None;
                        self.cut_copy_mode = None;
                        self.clipboard = None;
                    }
                    changed && !has_gridlines
                };
                if removed_gridlines {
                    self.stale_gridline_handles_for_axis(workbook, chart_id, axis_index, major);
                }
                Ok(())
            }
            "AxisBetweenCategories" => {
                let OmValue::Bool(axis_between_categories) = value else {
                    return Err(OmError::type_mismatch(
                        "Axis.AxisBetweenCategories expects a boolean value",
                    ));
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
                let axis = chart
                    .axes
                    .get(axis_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                if !matches!(axis.kind, ChartAxisKind::Category | ChartAxisKind::Date) {
                    return Err(OmError::unsupported(
                        "Axis.AxisBetweenCategories applies only to category axes",
                    ));
                }
                let value_axis_index = chart
                    .axes
                    .iter()
                    .position(|axis| axis.kind == ChartAxisKind::Value)
                    .ok_or_else(|| {
                        OmError::unsupported("Axis.AxisBetweenCategories requires a value axis")
                    })?;
                let value_axis = chart
                    .axes
                    .get_mut(value_axis_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "value axis not found"))?;
                let changed = value_axis.axis_between_categories != Some(axis_between_categories);
                if changed {
                    value_axis.axis_between_categories = Some(axis_between_categories);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "CategoryType" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "Axis.CategoryType expects a numeric enum value",
                    ));
                };
                if !number.is_finite() || number.fract() != 0.0 {
                    return Err(OmError::invalid_argument(
                        "Axis.CategoryType expects an integral enum value",
                    ));
                }
                let next_kind = match number as i32 {
                    XL_AUTOMATIC_SCALE => None,
                    XL_CATEGORY_SCALE => Some(ChartAxisKind::Category),
                    XL_TIME_SCALE => Some(ChartAxisKind::Date),
                    _ => {
                        return Err(OmError::unsupported(
                            "Axis.CategoryType supports xlAutomaticScale, xlCategoryScale, and xlTimeScale",
                        ));
                    }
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
                let axis = chart
                    .axes
                    .get_mut(axis_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                if !matches!(axis.kind, ChartAxisKind::Category | ChartAxisKind::Date) {
                    return Err(OmError::unsupported(
                        "Axis.CategoryType applies only to category axes",
                    ));
                }
                let mut changed = false;
                if let Some(next_kind) = next_kind {
                    if axis.kind != next_kind {
                        axis.kind = next_kind;
                        changed = true;
                    }
                    if axis.category_type_auto != Some(false) {
                        axis.category_type_auto = Some(false);
                        changed = true;
                    }
                    if next_kind == ChartAxisKind::Category
                        && (axis.base_unit.is_some()
                            || axis.major_unit_scale.is_some()
                            || axis.minor_unit_scale.is_some())
                    {
                        axis.base_unit = None;
                        axis.major_unit_scale = None;
                        axis.minor_unit_scale = None;
                        changed = true;
                    }
                } else if axis.category_type_auto != Some(true) {
                    axis.category_type_auto = Some(true);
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
                Ok(())
            }
            "DisplayUnit" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "Axis.DisplayUnit expects a numeric enum value",
                    ));
                };
                if !number.is_finite() || number.fract() != 0.0 {
                    return Err(OmError::invalid_argument(
                        "Axis.DisplayUnit expects an integral enum value",
                    ));
                }
                let next_display_unit = match number as i32 {
                    XL_DISPLAY_UNIT_NONE => None,
                    XL_DISPLAY_UNIT_CUSTOM => Some(ChartAxisDisplayUnit::Custom(1.0)),
                    value => Some(ChartAxisDisplayUnit::BuiltIn(
                        chart_built_in_display_unit_from_excel_value(value)?,
                    )),
                };
                let removed_display_unit_label = {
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
                    if axis.kind == ChartAxisKind::Series {
                        return Err(OmError::unsupported(
                            "Axis.DisplayUnit applies only to value or category axes",
                        ));
                    }
                    let next_display_unit =
                        next_display_unit.map(|unit| match (unit, axis.display_unit) {
                            (
                                ChartAxisDisplayUnit::Custom(_),
                                Some(ChartAxisDisplayUnit::Custom(existing)),
                            ) => ChartAxisDisplayUnit::Custom(existing),
                            (unit, _) => unit,
                        });
                    let next_label = if next_display_unit.is_some() {
                        Some(axis.has_display_unit_label.unwrap_or(true))
                    } else {
                        Some(false)
                    };
                    let removed_display_unit_label = next_label != Some(true)
                        && (axis.has_display_unit_label == Some(true)
                            || axis.display_unit_label.is_some());
                    let next_display_unit_label = if next_label == Some(true) {
                        axis.display_unit_label.clone()
                    } else {
                        None
                    };
                    let changed = axis.display_unit != next_display_unit
                        || axis.has_display_unit_label != next_label
                        || axis.display_unit_label != next_display_unit_label;
                    if changed {
                        axis.display_unit = next_display_unit;
                        axis.has_display_unit_label = next_label;
                        axis.display_unit_label = next_display_unit_label;
                        chart.content_dirty = true;
                        chart.dirty = true;
                        runtime.mark_semantic_dirty();
                        self.find_state = None;
                        self.cut_copy_mode = None;
                        self.clipboard = None;
                    }
                    removed_display_unit_label
                };
                if removed_display_unit_label {
                    self.stale_display_unit_label_handles_for_axis(workbook, chart_id, axis_index);
                }
                Ok(())
            }
            "DisplayUnitCustom" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "Axis.DisplayUnitCustom expects a numeric value",
                    ));
                };
                if !number.is_finite() || !(0.0..=1.0e308).contains(&number) {
                    return Err(OmError::invalid_argument(
                        "Axis.DisplayUnitCustom expects a finite value from 0 through 10E307",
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
                if axis.kind != ChartAxisKind::Value {
                    return Err(OmError::unsupported(
                        "Axis.DisplayUnitCustom applies only to value axes",
                    ));
                }
                let next_display_unit = Some(ChartAxisDisplayUnit::Custom(number));
                let next_label = Some(axis.has_display_unit_label.unwrap_or(true));
                let changed = axis.display_unit != next_display_unit
                    || axis.has_display_unit_label != next_label;
                if changed {
                    axis.display_unit = next_display_unit;
                    axis.has_display_unit_label = next_label;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "HasDisplayUnitLabel" => {
                let OmValue::Bool(has_label) = value else {
                    return Err(OmError::type_mismatch(
                        "Axis.HasDisplayUnitLabel expects a boolean value",
                    ));
                };
                let removed_display_unit_label = {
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
                    if axis.kind != ChartAxisKind::Value {
                        return Err(OmError::unsupported(
                            "Axis.HasDisplayUnitLabel applies only to value axes",
                        ));
                    }
                    if has_label && axis.display_unit.is_none() {
                        return Err(OmError::unsupported(
                            "Axis.HasDisplayUnitLabel=True requires Axis.DisplayUnit",
                        ));
                    }
                    let removed_display_unit_label = !has_label
                        && (axis.has_display_unit_label == Some(true)
                            || axis.display_unit_label.is_some());
                    let next_display_unit_label = if has_label {
                        axis.display_unit_label.clone()
                    } else {
                        None
                    };
                    let changed = axis.has_display_unit_label != Some(has_label)
                        || axis.display_unit_label != next_display_unit_label;
                    if changed {
                        axis.has_display_unit_label = Some(has_label);
                        axis.display_unit_label = next_display_unit_label;
                        chart.content_dirty = true;
                        chart.dirty = true;
                        runtime.mark_semantic_dirty();
                        self.find_state = None;
                        self.cut_copy_mode = None;
                        self.clipboard = None;
                    }
                    removed_display_unit_label
                };
                if removed_display_unit_label {
                    self.stale_display_unit_label_handles_for_axis(workbook, chart_id, axis_index);
                }
                Ok(())
            }
            "BaseUnit" | "MajorUnitScale" | "MinorUnitScale" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "Axis.{member} expects a numeric enum value"
                    )));
                };
                if !number.is_finite() || number.fract() != 0.0 {
                    return Err(OmError::invalid_argument(format!(
                        "Axis.{member} expects an integral enum value"
                    )));
                }
                let time_unit = chart_axis_time_unit_from_excel_value(number as i32)?;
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
                if axis.kind != ChartAxisKind::Date {
                    return Err(OmError::unsupported(format!(
                        "Axis.{member} applies only to date category axes"
                    )));
                }
                let target = match member {
                    "BaseUnit" => &mut axis.base_unit,
                    "MajorUnitScale" => &mut axis.major_unit_scale,
                    "MinorUnitScale" => &mut axis.minor_unit_scale,
                    _ => unreachable!("matched axis time unit property"),
                };
                let changed = *target != Some(time_unit);
                if changed {
                    *target = Some(time_unit);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "BaseUnitIsAuto" => {
                let OmValue::Bool(is_auto) = value else {
                    return Err(OmError::type_mismatch(
                        "Axis.BaseUnitIsAuto expects a boolean value",
                    ));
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
                let axis = chart
                    .axes
                    .get_mut(axis_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                if axis.kind != ChartAxisKind::Date {
                    return Err(OmError::unsupported(
                        "Axis.BaseUnitIsAuto applies only to date category axes",
                    ));
                }
                let next = if is_auto {
                    None
                } else {
                    Some(axis.base_unit.unwrap_or(ChartAxisTimeUnit::Days))
                };
                let changed = axis.base_unit != next;
                if changed {
                    axis.base_unit = next;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "ReversePlotOrder" => {
                let OmValue::Bool(reverse_plot_order) = value else {
                    return Err(OmError::type_mismatch(
                        "Axis.ReversePlotOrder expects a boolean value",
                    ));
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
                let axis = chart
                    .axes
                    .get_mut(axis_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                let changed = axis.reverse_plot_order != Some(reverse_plot_order);
                if changed {
                    axis.reverse_plot_order = Some(reverse_plot_order);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "ScaleType" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "Axis.ScaleType expects a numeric enum value",
                    ));
                };
                if !number.is_finite() || number.fract() != 0.0 {
                    return Err(OmError::invalid_argument(
                        "Axis.ScaleType expects an integral enum value",
                    ));
                }
                let scale_type = chart_axis_scale_type_from_excel_value(number as i32)?;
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
                let next_log_base = match scale_type {
                    ChartAxisScaleType::Linear => None,
                    ChartAxisScaleType::Logarithmic => axis.log_base.or(Some(10.0)),
                };
                let changed = axis.scale_type != Some(scale_type) || axis.log_base != next_log_base;
                if changed {
                    axis.scale_type = Some(scale_type);
                    axis.log_base = next_log_base;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "LogBase" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "Axis.LogBase expects a numeric value",
                    ));
                };
                if !number.is_finite() {
                    return Err(OmError::invalid_argument(
                        "Axis.LogBase expects a finite numeric value",
                    ));
                }
                if !(2.0..=1000.0).contains(&number) {
                    return Err(OmError::invalid_argument(
                        "Axis.LogBase expects a value between 2 and 1000",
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
                let changed = axis.scale_type != Some(ChartAxisScaleType::Logarithmic)
                    || axis.log_base != Some(number);
                if changed {
                    axis.scale_type = Some(ChartAxisScaleType::Logarithmic);
                    axis.log_base = Some(number);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "Crosses" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "Axis.Crosses expects a numeric enum value",
                    ));
                };
                if !number.is_finite() || number.fract() != 0.0 {
                    return Err(OmError::invalid_argument(
                        "Axis.Crosses expects an integral enum value",
                    ));
                }
                let crosses = chart_axis_crosses_from_excel_value(number as i32)?;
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
                if crosses == ChartAxisCrosses::Custom && axis.crosses_at.is_none() {
                    return Err(OmError::unsupported(
                        "Axis.Crosses=xlAxisCrossesCustom requires Axis.CrossesAt",
                    ));
                }
                let next_crosses_at = if crosses == ChartAxisCrosses::Custom {
                    axis.crosses_at
                } else {
                    None
                };
                let changed = axis.crosses != Some(crosses) || axis.crosses_at != next_crosses_at;
                if changed {
                    axis.crosses = Some(crosses);
                    axis.crosses_at = next_crosses_at;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "CrossesAt" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "Axis.CrossesAt expects a numeric value",
                    ));
                };
                if !number.is_finite() {
                    return Err(OmError::invalid_argument(
                        "Axis.CrossesAt expects a finite numeric value",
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
                let changed = axis.crosses != Some(ChartAxisCrosses::Custom)
                    || axis.crosses_at != Some(number);
                if changed {
                    axis.crosses = Some(ChartAxisCrosses::Custom);
                    axis.crosses_at = Some(number);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "MinimumScale" | "MaximumScale" | "MajorUnit" | "MinorUnit" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "Axis.{member} expects a numeric value"
                    )));
                };
                if !number.is_finite() {
                    return Err(OmError::invalid_argument(format!(
                        "Axis.{member} expects a finite numeric value"
                    )));
                }
                if matches!(member, "MajorUnit" | "MinorUnit") && number <= 0.0 {
                    return Err(OmError::invalid_argument(format!(
                        "Axis.{member} expects a positive numeric value"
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
                let axis = chart
                    .axes
                    .get_mut(axis_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                let changed = {
                    let target = match member {
                        "MinimumScale" => &mut axis.minimum_scale,
                        "MaximumScale" => &mut axis.maximum_scale,
                        "MajorUnit" => &mut axis.major_unit,
                        "MinorUnit" => &mut axis.minor_unit,
                        _ => unreachable!("matched axis numeric scale property"),
                    };
                    if *target == Some(number) {
                        false
                    } else {
                        *target = Some(number);
                        true
                    }
                };
                if changed {
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "MajorTickMark" | "MinorTickMark" | "TickLabelPosition" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "Axis.{member} expects a numeric enum value"
                    )));
                };
                if !number.is_finite() || number.fract() != 0.0 {
                    return Err(OmError::invalid_argument(format!(
                        "Axis.{member} expects an integral enum value"
                    )));
                }
                let value = number as i32;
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
                let changed = match member {
                    "MajorTickMark" => {
                        let tick_mark = chart_tick_mark_from_excel_value(value)?;
                        if axis.major_tick_mark == Some(tick_mark) {
                            false
                        } else {
                            axis.major_tick_mark = Some(tick_mark);
                            true
                        }
                    }
                    "MinorTickMark" => {
                        let tick_mark = chart_tick_mark_from_excel_value(value)?;
                        if axis.minor_tick_mark == Some(tick_mark) {
                            false
                        } else {
                            axis.minor_tick_mark = Some(tick_mark);
                            true
                        }
                    }
                    "TickLabelPosition" => {
                        let position = chart_tick_label_position_from_excel_value(value)?;
                        if axis.tick_label_position == Some(position) {
                            false
                        } else {
                            axis.tick_label_position = Some(position);
                            true
                        }
                    }
                    _ => unreachable!("matched axis tick property"),
                };
                if changed {
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "TickLabelSpacing" | "TickMarkSpacing" => {
                let spacing = coerce_u32_arg(&value, format!("Axis.{member}").as_str())?;
                if spacing > 31_999 {
                    return Err(OmError::invalid_argument(format!(
                        "Axis.{member} expects a value from 1 through 31999"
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
                let axis = chart
                    .axes
                    .get_mut(axis_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                if !matches!(axis.kind, ChartAxisKind::Category | ChartAxisKind::Series) {
                    return Err(OmError::unsupported(format!(
                        "Axis.{member} applies only to category and series axes"
                    )));
                }
                let target = match member {
                    "TickLabelSpacing" => &mut axis.tick_label_spacing,
                    "TickMarkSpacing" => &mut axis.tick_mark_spacing,
                    _ => unreachable!("matched axis tick spacing property"),
                };
                let changed = *target != Some(spacing);
                if changed {
                    *target = Some(spacing);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "TickLabelSpacingIsAuto" => {
                let OmValue::Bool(is_auto) = value else {
                    return Err(OmError::type_mismatch(
                        "Axis.TickLabelSpacingIsAuto expects a boolean value",
                    ));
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
                let axis = chart
                    .axes
                    .get_mut(axis_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                if !matches!(axis.kind, ChartAxisKind::Category | ChartAxisKind::Series) {
                    return Err(OmError::unsupported(
                        "Axis.TickLabelSpacingIsAuto applies only to category and series axes",
                    ));
                }
                let next = if is_auto {
                    None
                } else {
                    Some(axis.tick_label_spacing.unwrap_or(1))
                };
                let changed = axis.tick_label_spacing != next;
                if changed {
                    axis.tick_label_spacing = next;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "MinimumScaleIsAuto" | "MaximumScaleIsAuto" | "MajorUnitIsAuto" | "MinorUnitIsAuto" => {
                let OmValue::Bool(is_auto) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "Axis.{member} expects a boolean value"
                    )));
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
                let axis = chart
                    .axes
                    .get_mut(axis_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                let changed = {
                    let target = match member {
                        "MinimumScaleIsAuto" => &mut axis.minimum_scale,
                        "MaximumScaleIsAuto" => &mut axis.maximum_scale,
                        "MajorUnitIsAuto" => &mut axis.major_unit,
                        "MinorUnitIsAuto" => &mut axis.minor_unit,
                        _ => unreachable!("matched axis auto scale property"),
                    };
                    if is_auto {
                        if target.is_some() {
                            *target = None;
                            true
                        } else {
                            false
                        }
                    } else if target.is_some() {
                        false
                    } else {
                        return Err(OmError::unsupported(format!(
                            "Axis.{member}=False requires an explicit axis value first"
                        )));
                    }
                };
                if changed {
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "Axis.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_tick_labels(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "TickLabels.{member} does not accept index arguments"
            )));
        }
        match member {
            "NumberFormat" | "NumberFormatLocal" => {
                let OmValue::Text(format_code) = value else {
                    return Err(OmError::type_mismatch(
                        "TickLabels.NumberFormat expects a text value",
                    ));
                };
                if format_code.is_empty() {
                    return Err(OmError::invalid_argument(
                        "TickLabels.NumberFormat must not be empty",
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
                let changed = axis.tick_label_number_format.as_deref()
                    != Some(format_code.as_str())
                    || axis.tick_label_number_format_linked != Some(false);
                if changed {
                    axis.tick_label_number_format = Some(format_code);
                    axis.tick_label_number_format_linked = Some(false);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "NumberFormatLinked" => {
                let OmValue::Bool(linked) = value else {
                    return Err(OmError::type_mismatch(
                        "TickLabels.NumberFormatLinked expects a boolean value",
                    ));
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
                let axis = chart
                    .axes
                    .get_mut(axis_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                let next_format = if linked {
                    axis.tick_label_number_format.clone()
                } else {
                    Some(
                        axis.tick_label_number_format
                            .clone()
                            .unwrap_or_else(|| "General".to_string()),
                    )
                };
                let changed = axis.tick_label_number_format_linked != Some(linked)
                    || axis.tick_label_number_format != next_format;
                if changed {
                    axis.tick_label_number_format_linked = Some(linked);
                    axis.tick_label_number_format = next_format;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "TickLabels.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_axis_title(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "AxisTitle.{member} does not accept index arguments"
            )));
        }
        match member {
            "Text" | "Caption" => {
                let OmValue::Text(text) = value else {
                    return Err(OmError::type_mismatch(
                        "AxisTitle.Text expects a text value",
                    ));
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
                let axis = chart
                    .axes
                    .get_mut(axis_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))?;
                let title = axis
                    .title
                    .as_mut()
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis title not found"))?;
                if title.text != text {
                    title.text = text;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "AxisTitle.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_display_unit_label(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "DisplayUnitLabel.{member} does not accept index arguments"
            )));
        }
        match member {
            "Text" | "Caption" => {
                let OmValue::Text(text) = value else {
                    return Err(OmError::type_mismatch(
                        "DisplayUnitLabel.Text expects a text value",
                    ));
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
                let next_label = Some(ChartText { text });
                if axis.display_unit_label != next_label {
                    axis.display_unit_label = next_label;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "DisplayUnitLabel.{member} is not writable"
            ))),
        }
    }
}
