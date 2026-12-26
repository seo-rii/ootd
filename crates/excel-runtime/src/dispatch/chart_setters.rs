use super::super::{
    BTreeSet, CellValue, ChartAxisGroup, ChartAxisKind, ChartDataTableModel, ChartGroupLineKind,
    ChartId, ChartLegendPosition, ChartObjectId, ChartObjectsParent, ChartSizeRepresents,
    ChartSourceExpr, ChartSplitType, ChartText, ChartTickLabelPosition, ChartType,
    ChartView3DModel, DrawingAnchor, DrawingObjectModel, ExcelRuntime, FormulaSource, LegendModel,
    MSO_FALSE, MSO_TRUE, ObjectPlacement, OmError, OmErrorCode, OmResult, OmValue, ReferenceTarget,
    RuntimeObjectKind, ShapeRangeSource, SheetId, SheetScope, WorkbookHandle, XL_CATEGORY,
    XL_FREE_FLOATING, XL_MOVE, XL_MOVE_AND_SIZE, XL_PRIMARY, XL_SERIES_AXIS, XL_SIZE_IS_AREA,
    XL_SIZE_IS_WIDTH, XL_SPLIT_BY_CUSTOM_SPLIT, XL_SPLIT_BY_PERCENT_VALUE, XL_SPLIT_BY_POSITION,
    XL_SPLIT_BY_VALUE, XL_VALUE, chart_axis_group_from_excel_value,
    chart_bar_shape_from_chart_type, chart_bar_shape_from_excel_value,
    chart_data_labels_default_visible_model, chart_data_labels_disabled_model,
    chart_data_labels_refresh_type_after_flag_change, chart_display_blanks_as_from_excel_value,
    chart_filtered_series_wrapper_name, chart_group_axis_group, chart_group_chart_type,
    chart_group_overlay_is_stable, chart_marker_style_from_excel_value,
    chart_source_expr_for_range_areas, chart_type_clears_standard_line_flags,
    chart_type_for_series, chart_type_from_excel_value, chart_type_has_axes,
    chart_type_is_volume_stock, chart_type_supports_3d_view, chart_type_supports_bar_shape,
    chart_type_supports_doughnut_hole_size, chart_type_supports_explosion,
    chart_type_supports_first_slice_angle, chart_type_supports_gap_depth,
    chart_type_supports_high_low_lines, chart_type_supports_of_pie_settings,
    chart_type_supports_radar_axis_labels, chart_type_supports_series_marker,
    chart_type_supports_series_smooth, chart_type_supports_up_down_bars,
    chart_type_uses_3d_bar_view, chart_type_uses_bubble_size, chart_type_with_bar_shape,
    coerce_chart_view_3d_integer, coerce_i32_arg, coerce_u32_arg, default_chart_axes,
    ensure_chart_supports_3d_view, ensure_chart_supports_bar_shape,
    ensure_chart_supports_gap_depth, ensure_chart_supports_right_angle_axes,
    ensure_loaded_chart_group_target_axes, format_find_number, formula_cell_error_text,
    move_series_to_chart_group, normalize_volume_stock_chart, prune_empty_chart_group,
    prune_unreferenced_chart_axes, resolve_chart_source_reference_with_names,
    rotation_units_from_degrees, series_plot_order, set_graphic_frame_lock_aspect_ratio_xml,
    set_graphic_frame_rotation_xml, update_series_plot_order,
};

impl ExcelRuntime {
    pub(crate) fn dispatch_set_chart_object(
        &mut self,
        workbook: WorkbookHandle,
        chart_object_id: ChartObjectId,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "ChartObject.{member} does not accept index arguments"
            )));
        }

        match member {
            "Placement" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "ChartObject.Placement expects an XlPlacement numeric value",
                    ));
                };
                if !number.is_finite()
                    || number.fract() != 0.0
                    || number < i32::MIN as f64
                    || number > i32::MAX as f64
                {
                    return Err(OmError::invalid_argument(
                        "ChartObject.Placement expects an integral XlPlacement value",
                    ));
                }
                let new_placement = match number as i32 {
                    XL_MOVE_AND_SIZE => ObjectPlacement::MoveAndSize,
                    XL_MOVE => ObjectPlacement::MoveOnly,
                    XL_FREE_FLOATING => ObjectPlacement::FreeFloating,
                    _ => {
                        return Err(OmError::invalid_argument(
                            "ChartObject.Placement supports xlMoveAndSize, xlMove, and xlFreeFloating",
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
                let mut found = false;
                let mut workbook_dirty = false;
                for drawing in runtime.loaded.state.drawings.values_mut() {
                    for object in &mut drawing.objects {
                        let DrawingObjectModel::ChartFrame(chart_object) = object else {
                            continue;
                        };
                        if chart_object.id != chart_object_id {
                            continue;
                        }
                        found = true;
                        if chart_object.placement != new_placement {
                            chart_object.placement = new_placement;
                            chart_object.dirty = true;
                            drawing.dirty = true;
                            workbook_dirty = true;
                        }
                        break;
                    }
                    if found {
                        break;
                    }
                }
                if workbook_dirty {
                    runtime.mark_semantic_dirty();
                }
                if workbook_dirty {
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                if found {
                    Ok(())
                } else {
                    Err(OmError::new(
                        OmErrorCode::NotFound,
                        "chart object not found",
                    ))
                }
            }
            "Left" | "Top" | "Width" | "Height" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "ChartObject.{member} expects a numeric points value"
                    )));
                };
                if !number.is_finite()
                    || number < i64::MIN as f64 / 12_700.0
                    || number > i64::MAX as f64 / 12_700.0
                    || matches!(member, "Width" | "Height") && number < 0.0
                {
                    return Err(OmError::invalid_argument(format!(
                        "ChartObject.{member} expects a finite points value{}",
                        if matches!(member, "Width" | "Height") {
                            " greater than or equal to zero"
                        } else {
                            ""
                        }
                    )));
                }
                let new_emu = office_common::Points(number).to_emu();

                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let mut found = false;
                let mut workbook_dirty = false;
                for drawing in runtime.loaded.state.drawings.values_mut() {
                    for object in &mut drawing.objects {
                        let DrawingObjectModel::ChartFrame(chart_object) = object else {
                            continue;
                        };
                        if chart_object.id != chart_object_id {
                            continue;
                        }
                        found = true;
                        let Some(anchor) = chart_object.anchor.as_mut() else {
                            return Err(OmError::unsupported(
                                "ChartObject geometry is unavailable for unsupported drawing anchors",
                            ));
                        };
                        let changed = match (anchor, member) {
                            (DrawingAnchor::Absolute(anchor), "Left") => {
                                let changed = anchor.position.x != new_emu;
                                anchor.position.x = new_emu;
                                changed
                            }
                            (DrawingAnchor::Absolute(anchor), "Top") => {
                                let changed = anchor.position.y != new_emu;
                                anchor.position.y = new_emu;
                                changed
                            }
                            (DrawingAnchor::Absolute(anchor), "Width") => {
                                let changed = anchor.extents.cx != new_emu;
                                anchor.extents.cx = new_emu;
                                changed
                            }
                            (DrawingAnchor::Absolute(anchor), "Height") => {
                                let changed = anchor.extents.cy != new_emu;
                                anchor.extents.cy = new_emu;
                                changed
                            }
                            (DrawingAnchor::OneCell(anchor), "Left") => {
                                let changed = anchor.from.col_offset != new_emu;
                                anchor.from.col_offset = new_emu;
                                changed
                            }
                            (DrawingAnchor::OneCell(anchor), "Top") => {
                                let changed = anchor.from.row_offset != new_emu;
                                anchor.from.row_offset = new_emu;
                                changed
                            }
                            (DrawingAnchor::OneCell(anchor), "Width") => {
                                let changed = anchor.extents.cx != new_emu;
                                anchor.extents.cx = new_emu;
                                changed
                            }
                            (DrawingAnchor::OneCell(anchor), "Height") => {
                                let changed = anchor.extents.cy != new_emu;
                                anchor.extents.cy = new_emu;
                                changed
                            }
                            (DrawingAnchor::TwoCell(anchor), "Left") => {
                                let width =
                                    (anchor.to.col_offset.0 - anchor.from.col_offset.0).max(0);
                                let to_col_offset = office_common::Emu(
                                            new_emu.0.checked_add(width).ok_or_else(|| {
                                                OmError::invalid_argument(
                                                    "ChartObject.Left plus current width exceeds EMU bounds",
                                                )
                                            })?,
                                        );
                                let changed = anchor.from.col_offset != new_emu
                                    || anchor.to.col_offset != to_col_offset;
                                anchor.from.col_offset = new_emu;
                                anchor.to.col_offset = to_col_offset;
                                changed
                            }
                            (DrawingAnchor::TwoCell(anchor), "Top") => {
                                let height =
                                    (anchor.to.row_offset.0 - anchor.from.row_offset.0).max(0);
                                let to_row_offset = office_common::Emu(
                                            new_emu.0.checked_add(height).ok_or_else(|| {
                                                OmError::invalid_argument(
                                                    "ChartObject.Top plus current height exceeds EMU bounds",
                                                )
                                            })?,
                                        );
                                let changed = anchor.from.row_offset != new_emu
                                    || anchor.to.row_offset != to_row_offset;
                                anchor.from.row_offset = new_emu;
                                anchor.to.row_offset = to_row_offset;
                                changed
                            }
                            (DrawingAnchor::TwoCell(anchor), "Width") => {
                                let to_col_offset = office_common::Emu(
                                    anchor.from.col_offset.0.checked_add(new_emu.0).ok_or_else(
                                        || {
                                            OmError::invalid_argument(
                                                "ChartObject.Width exceeds EMU bounds",
                                            )
                                        },
                                    )?,
                                );
                                let changed = anchor.to.col_offset != to_col_offset;
                                anchor.to.col_offset = to_col_offset;
                                changed
                            }
                            (DrawingAnchor::TwoCell(anchor), "Height") => {
                                let to_row_offset = office_common::Emu(
                                    anchor.from.row_offset.0.checked_add(new_emu.0).ok_or_else(
                                        || {
                                            OmError::invalid_argument(
                                                "ChartObject.Height exceeds EMU bounds",
                                            )
                                        },
                                    )?,
                                );
                                let changed = anchor.to.row_offset != to_row_offset;
                                anchor.to.row_offset = to_row_offset;
                                changed
                            }
                            (DrawingAnchor::UnsupportedRaw, _) => {
                                return Err(OmError::unsupported(
                                    "ChartObject geometry is unavailable for unsupported drawing anchors",
                                ));
                            }
                            (_, _) => {
                                return Err(OmError::unsupported(format!(
                                    "ChartObject.{member} geometry is not supported"
                                )));
                            }
                        };
                        if changed {
                            chart_object.dirty = true;
                            drawing.dirty = true;
                            workbook_dirty = true;
                        }
                        break;
                    }
                    if found {
                        break;
                    }
                }
                if workbook_dirty {
                    runtime.mark_semantic_dirty();
                }
                if workbook_dirty {
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                if found {
                    Ok(())
                } else {
                    Err(OmError::new(
                        OmErrorCode::NotFound,
                        "chart object not found",
                    ))
                }
            }
            "Visible" => {
                let OmValue::Bool(visible) = value else {
                    return Err(OmError::type_mismatch(
                        "ChartObject.Visible expects a boolean value",
                    ));
                };
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let mut found = false;
                let mut workbook_dirty = false;
                for drawing in runtime.loaded.state.drawings.values_mut() {
                    for object in &mut drawing.objects {
                        let DrawingObjectModel::ChartFrame(chart_object) = object else {
                            continue;
                        };
                        if chart_object.id != chart_object_id {
                            continue;
                        }
                        found = true;
                        let changed = if visible {
                            chart_object.non_visual_attrs.remove("hidden").is_some()
                        } else if chart_object
                            .non_visual_attrs
                            .get("hidden")
                            .is_some_and(|value| value == "1")
                        {
                            false
                        } else {
                            chart_object
                                .non_visual_attrs
                                .insert("hidden".to_string(), "1".to_string());
                            true
                        };
                        if changed {
                            chart_object.dirty = true;
                            drawing.dirty = true;
                            workbook_dirty = true;
                        }
                        break;
                    }
                    if found {
                        break;
                    }
                }
                if workbook_dirty {
                    runtime.mark_semantic_dirty();
                }
                if workbook_dirty {
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                if found {
                    Ok(())
                } else {
                    Err(OmError::new(
                        OmErrorCode::NotFound,
                        "chart object not found",
                    ))
                }
            }
            "OnAction" => {
                let OmValue::Text(on_action) = value else {
                    return Err(OmError::type_mismatch(
                        "ChartObject.OnAction expects a string value",
                    ));
                };
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let mut found = false;
                let mut workbook_dirty = false;
                for drawing in runtime.loaded.state.drawings.values_mut() {
                    for object in &mut drawing.objects {
                        let DrawingObjectModel::ChartFrame(chart_object) = object else {
                            continue;
                        };
                        if chart_object.id != chart_object_id {
                            continue;
                        }
                        found = true;
                        if chart_object.graphic_frame_attrs.get("macro") != Some(&on_action) {
                            chart_object
                                .graphic_frame_attrs
                                .insert("macro".to_string(), on_action.clone());
                            chart_object.dirty = true;
                            drawing.dirty = true;
                            workbook_dirty = true;
                        }
                        break;
                    }
                    if found {
                        break;
                    }
                }
                if workbook_dirty {
                    runtime.mark_semantic_dirty();
                }
                if workbook_dirty {
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                if found {
                    Ok(())
                } else {
                    Err(OmError::new(
                        OmErrorCode::NotFound,
                        "chart object not found",
                    ))
                }
            }
            "RoundedCorners" => {
                let OmValue::Bool(rounded_corners) = value else {
                    return Err(OmError::type_mismatch(
                        "ChartObject.RoundedCorners expects a boolean value",
                    ));
                };
                let chart_id = self.chart_object_model(workbook, chart_object_id)?.chart_id;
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
                let changed = chart.rounded_corners != Some(rounded_corners);
                if changed {
                    chart.rounded_corners = Some(rounded_corners);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                }
                if changed {
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "PrintObject" | "Locked" | "ProtectChartObject" => {
                let OmValue::Bool(enabled) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "ChartObject.{member} expects a boolean value"
                    )));
                };
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let attr_name = match member {
                    "PrintObject" => "fPrintsWithSheet",
                    "Locked" | "ProtectChartObject" => "fLocksWithSheet",
                    _ => unreachable!("ChartObject clientData boolean was matched"),
                };
                let new_value = if enabled { "1" } else { "0" };
                let mut found = false;
                let mut workbook_dirty = false;
                for drawing in runtime.loaded.state.drawings.values_mut() {
                    for object in &mut drawing.objects {
                        let DrawingObjectModel::ChartFrame(chart_object) = object else {
                            continue;
                        };
                        if chart_object.id != chart_object_id {
                            continue;
                        }
                        found = true;
                        if chart_object
                            .client_data_attrs
                            .get(attr_name)
                            .map_or(true, |value| value != new_value)
                        {
                            chart_object
                                .client_data_attrs
                                .insert(attr_name.to_string(), new_value.to_string());
                            chart_object.dirty = true;
                            drawing.dirty = true;
                            workbook_dirty = true;
                        }
                        break;
                    }
                    if found {
                        break;
                    }
                }
                if workbook_dirty {
                    runtime.mark_semantic_dirty();
                }
                if workbook_dirty {
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                if found {
                    Ok(())
                } else {
                    Err(OmError::new(
                        OmErrorCode::NotFound,
                        "chart object not found",
                    ))
                }
            }
            _ => Err(OmError::unsupported(format!(
                "ChartObject.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_shape_range(
        &mut self,
        workbook: WorkbookHandle,
        source: ShapeRangeSource,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if matches!(member, "AlternativeText" | "Title" | "OnAction") {
            if !args.is_empty() {
                return Err(OmError::invalid_argument(format!(
                    "ShapeRange.{member} does not accept index arguments"
                )));
            }
            let OmValue::Text(text) = value else {
                return Err(OmError::type_mismatch(format!(
                    "ShapeRange.{member} expects a text value"
                )));
            };
            let chart_object_ids = self
                .shape_range_chart_object_entries(workbook, &source)?
                .into_iter()
                .map(|(chart_object_id, _)| chart_object_id)
                .collect::<Vec<_>>();
            if chart_object_ids.is_empty() {
                return Err(OmError::new(
                    OmErrorCode::NotFound,
                    "chart object not found",
                ));
            }
            let runtime = self.runtime_workbook_mut(workbook)?;
            if runtime.read_only {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    "cannot modify a read-only workbook",
                ));
            }
            let mut workbook_dirty = false;
            for drawing in runtime.loaded.state.drawings.values_mut() {
                for object in &mut drawing.objects {
                    let DrawingObjectModel::ChartFrame(chart_object) = object else {
                        continue;
                    };
                    if !chart_object_ids.contains(&chart_object.id) {
                        continue;
                    }
                    let changed = match member {
                        "AlternativeText" => {
                            if chart_object.non_visual_attrs.get("descr") == Some(&text) {
                                false
                            } else {
                                chart_object
                                    .non_visual_attrs
                                    .insert("descr".to_string(), text.clone());
                                true
                            }
                        }
                        "Title" => {
                            if chart_object.non_visual_attrs.get("title") == Some(&text) {
                                false
                            } else {
                                chart_object
                                    .non_visual_attrs
                                    .insert("title".to_string(), text.clone());
                                true
                            }
                        }
                        "OnAction" => {
                            if chart_object.graphic_frame_attrs.get("macro") == Some(&text) {
                                false
                            } else {
                                chart_object
                                    .graphic_frame_attrs
                                    .insert("macro".to_string(), text.clone());
                                true
                            }
                        }
                        _ => unreachable!("ShapeRange metadata member was matched"),
                    };
                    if changed {
                        chart_object.dirty = true;
                        drawing.dirty = true;
                        workbook_dirty = true;
                    }
                }
            }
            if workbook_dirty {
                runtime.mark_semantic_dirty();
            }
            if workbook_dirty {
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
            }
            return Ok(());
        }
        if member == "LockAspectRatio" {
            if !args.is_empty() {
                return Err(OmError::invalid_argument(
                    "ShapeRange.LockAspectRatio does not accept index arguments",
                ));
            }
            let enabled = match value {
                OmValue::Bool(enabled) => enabled,
                OmValue::Number(number)
                    if number.is_finite()
                        && number.fract() == 0.0
                        && (number as i32 == MSO_TRUE || number as i32 == MSO_FALSE) =>
                {
                    number as i32 == MSO_TRUE
                }
                OmValue::Number(_) => {
                    return Err(OmError::invalid_argument(
                        "ShapeRange.LockAspectRatio expects msoTrue or msoFalse",
                    ));
                }
                _ => {
                    return Err(OmError::type_mismatch(
                        "ShapeRange.LockAspectRatio expects a boolean or MsoTriState value",
                    ));
                }
            };
            let chart_object_ids = self
                .shape_range_chart_object_entries(workbook, &source)?
                .into_iter()
                .map(|(chart_object_id, _)| chart_object_id)
                .collect::<Vec<_>>();
            if chart_object_ids.is_empty() {
                return Err(OmError::new(
                    OmErrorCode::NotFound,
                    "chart object not found",
                ));
            }
            let runtime = self.runtime_workbook_mut(workbook)?;
            if runtime.read_only {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    "cannot modify a read-only workbook",
                ));
            }
            let mut workbook_dirty = false;
            for drawing in runtime.loaded.state.drawings.values_mut() {
                for object in &mut drawing.objects {
                    let DrawingObjectModel::ChartFrame(chart_object) = object else {
                        continue;
                    };
                    if !chart_object_ids.contains(&chart_object.id) {
                        continue;
                    }
                    let updated_frame_properties = set_graphic_frame_lock_aspect_ratio_xml(
                        chart_object.non_visual_frame_properties_xml.as_deref(),
                        enabled,
                    )?;
                    if chart_object.non_visual_frame_properties_xml != updated_frame_properties {
                        chart_object.non_visual_frame_properties_xml = updated_frame_properties;
                        chart_object.dirty = true;
                        drawing.dirty = true;
                        workbook_dirty = true;
                    }
                }
            }
            if workbook_dirty {
                runtime.mark_semantic_dirty();
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
            }
            return Ok(());
        }
        if member == "Rotation" {
            if !args.is_empty() {
                return Err(OmError::invalid_argument(
                    "ShapeRange.Rotation does not accept index arguments",
                ));
            }
            let rotation_units = match value {
                OmValue::Number(number) => {
                    rotation_units_from_degrees(number, "ShapeRange.Rotation")?
                }
                _ => {
                    return Err(OmError::type_mismatch(
                        "ShapeRange.Rotation expects a numeric degrees value",
                    ));
                }
            };
            let chart_object_ids = self
                .shape_range_chart_object_entries(workbook, &source)?
                .into_iter()
                .map(|(chart_object_id, _)| chart_object_id)
                .collect::<Vec<_>>();
            if chart_object_ids.is_empty() {
                return Err(OmError::new(
                    OmErrorCode::NotFound,
                    "chart object not found",
                ));
            }
            let runtime = self.runtime_workbook_mut(workbook)?;
            if runtime.read_only {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    "cannot modify a read-only workbook",
                ));
            }
            let mut workbook_dirty = false;
            for drawing in runtime.loaded.state.drawings.values_mut() {
                for object in &mut drawing.objects {
                    let DrawingObjectModel::ChartFrame(chart_object) = object else {
                        continue;
                    };
                    if !chart_object_ids.contains(&chart_object.id) {
                        continue;
                    }
                    let updated_transform = set_graphic_frame_rotation_xml(
                        chart_object.graphic_frame_transform_xml.as_deref(),
                        rotation_units,
                    )?;
                    if chart_object.graphic_frame_transform_xml != updated_transform {
                        chart_object.graphic_frame_transform_xml = updated_transform;
                        chart_object.dirty = true;
                        drawing.dirty = true;
                        workbook_dirty = true;
                    }
                }
            }
            if workbook_dirty {
                runtime.mark_semantic_dirty();
            }
            if workbook_dirty {
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
            }
            return Ok(());
        }
        let delegated = self.shape_range_delegate_handle(workbook, &source, member)?;
        self.dispatch_set(delegated, member, value, args)
    }

    pub(crate) fn dispatch_set_series(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "Series.{member} does not accept index arguments"
            )));
        }
        let chart_source_workbook = self.workbook_model(workbook)?;
        let chart_source_workbook_id = chart_source_workbook.id;
        let chart_source_workbook_display_name = chart_source_workbook.display_name.clone();
        let (chart_source_worksheets, chart_source_defined_names, chart_source_current_sheet) = {
            let state = &self.runtime_workbook(workbook)?.loaded.state;
            let current_sheet = state
                .chart_sheets
                .iter()
                .find_map(|(sheet_id, binding)| (binding.chart_id == chart_id).then_some(*sheet_id))
                .or_else(|| {
                    state.drawings.values().find_map(|drawing| {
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
                });
            (
                state.worksheets().to_vec(),
                state.defined_names.clone(),
                current_sheet,
            )
        };
        match member {
            "IsFiltered" => {
                let OmValue::Bool(is_filtered) = value else {
                    return Err(OmError::type_mismatch(
                        "Series.IsFiltered expects a boolean value",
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
                let series_chart_type = chart
                    .series
                    .get(series_index)
                    .map(|series| chart_type_for_series(chart, series))
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                if chart_filtered_series_wrapper_name(&series_chart_type).is_none() {
                    return Err(OmError::unsupported(
                        "Series.IsFiltered is unavailable for this chart type",
                    ));
                }
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                if series.is_filtered != is_filtered {
                    series.is_filtered = is_filtered;
                    series.filter_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "ChartType" => {
                self.series_model(workbook, chart_id, series_index)?;
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_set(chart, "ChartType", value, &[])
            }
            "AxisGroup" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "Series.AxisGroup expects an XlAxisGroup numeric value",
                    ));
                };
                if !number.is_finite()
                    || number.fract() != 0.0
                    || number < u32::MIN as f64
                    || number > u32::MAX as f64
                {
                    return Err(OmError::invalid_argument(
                        "Series.AxisGroup expects an integral XlAxisGroup value",
                    ));
                }
                self.series_model(workbook, chart_id, series_index)?;
                let axis_group =
                    chart_axis_group_from_excel_value(number as u32, "Series.AxisGroup")?;
                let uses_loaded_group_topology = {
                    let chart = self.chart_model(workbook, chart_id)?;
                    let series = chart
                        .series
                        .get(series_index)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                    series
                        .raw_index
                        .and_then(|raw_index| {
                            chart
                                .groups
                                .iter()
                                .find(|group| group.series_raw_indices.contains(&raw_index))
                        })
                        .is_some_and(|group| !group.axis_ids.is_empty())
                };
                if uses_loaded_group_topology {
                    if self.runtime_workbook(workbook)?.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    let (candidate, axis_topology_changed, group_topology_changed) = {
                        let chart = self.chart_model(workbook, chart_id)?;
                        let series = chart.series.get(series_index).ok_or_else(|| {
                            OmError::new(OmErrorCode::NotFound, "series not found")
                        })?;
                        if series.axis_group == axis_group {
                            return Ok(());
                        }
                        let raw_index = series.raw_index.ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "loaded chart series has no stable c:idx identity",
                            )
                        })?;
                        let mut candidate = chart.clone();
                        let (axis_topology_changed, group_topology_changed) =
                            move_series_to_chart_group(&mut candidate, raw_index, axis_group)?;
                        candidate.series[series_index].axis_group = axis_group;
                        candidate.content_dirty = true;
                        candidate.dirty = true;
                        (candidate, axis_topology_changed, group_topology_changed)
                    };
                    {
                        let runtime = self.runtime_workbook_mut(workbook)?;
                        let chart =
                            runtime
                                .loaded
                                .state
                                .charts
                                .get_mut(&chart_id)
                                .ok_or_else(|| {
                                    OmError::new(OmErrorCode::NotFound, "chart not found")
                                })?;
                        *chart = candidate;
                        runtime.mark_semantic_dirty();
                    }
                    if axis_topology_changed {
                        self.stale_axis_handles_for_chart(workbook, chart_id);
                    }
                    if group_topology_changed {
                        self.stale_chart_group_handles_for_chart(workbook, chart_id);
                    }
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                    return Ok(());
                }
                if axis_group == ChartAxisGroup::Secondary {
                    self.set_chart_axis_presence(
                        workbook,
                        chart_id,
                        XL_VALUE,
                        ChartAxisGroup::Secondary,
                        true,
                    )?;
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
                if series.axis_group != axis_group {
                    series.axis_group = axis_group;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "HasDataLabels" => {
                let OmValue::Bool(has_data_labels) = value else {
                    return Err(OmError::type_mismatch(
                        "Series.HasDataLabels expects a boolean value",
                    ));
                };
                let replacement = if has_data_labels {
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
                let mut changed = false;
                if series.data_labels.as_ref() != Some(&replacement) {
                    series.data_labels = Some(replacement);
                    changed = true;
                }
                if !has_data_labels && !series.point_data_labels.is_empty() {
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
                Ok(())
            }
            "HasLeaderLines" => {
                let OmValue::Bool(has_leader_lines) = value else {
                    return Err(OmError::type_mismatch(
                        "Series.HasLeaderLines expects a boolean value",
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
                if data_labels.has_leader_lines != Some(has_leader_lines) {
                    data_labels.has_leader_lines = Some(has_leader_lines);
                    chart_data_labels_refresh_type_after_flag_change(data_labels, "HasLeaderLines");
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
            "BarShape" => {
                let bar_shape =
                    chart_bar_shape_from_excel_value(coerce_i32_arg(&value, "Series.BarShape")?)?;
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
                ensure_chart_supports_bar_shape(&chart.chart_type)?;
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                if series.bar_shape != Some(bar_shape) {
                    series.bar_shape = Some(bar_shape);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "Smooth" => {
                let OmValue::Bool(smooth) = value else {
                    return Err(OmError::type_mismatch(
                        "Series.Smooth expects a boolean value",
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
                if !chart_type_supports_series_smooth(&chart.chart_type) {
                    return Err(OmError::unsupported(
                        "Series.Smooth is only supported for line and scatter chart types",
                    ));
                }
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                if series.smooth != Some(smooth) {
                    series.smooth = Some(smooth);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "MarkerStyle" => {
                let marker_style = chart_marker_style_from_excel_value(coerce_i32_arg(
                    &value,
                    "Series.MarkerStyle",
                )?)?;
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
                        "Series.MarkerStyle is only supported for line, scatter, and radar chart types",
                    ));
                }
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                if series.marker_style != Some(marker_style) {
                    series.marker_style = Some(marker_style);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "MarkerSize" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "Series.MarkerSize expects a numeric marker size",
                    ));
                };
                if !number.is_finite() || number.fract() != 0.0 || !(2.0..=72.0).contains(&number) {
                    return Err(OmError::invalid_argument(
                        "Series.MarkerSize expects an integer between 2 and 72",
                    ));
                }
                let marker_size = number as u8;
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
                        "Series.MarkerSize is only supported for line, scatter, and radar chart types",
                    ));
                }
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                if series.marker_size != Some(marker_size) {
                    series.marker_size = Some(marker_size);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "InvertIfNegative" => {
                let OmValue::Bool(invert_if_negative) = value else {
                    return Err(OmError::type_mismatch(
                        "Series.InvertIfNegative expects a boolean value",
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
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                if series.invert_if_negative != Some(invert_if_negative) {
                    series.invert_if_negative = Some(invert_if_negative);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "Name" | "Values" | "XValues" | "BubbleSizes" => {
                let source = match value {
                    OmValue::Text(text) => {
                        if member == "Name" && !text.trim_start().starts_with('=') {
                            Some(ChartSourceExpr {
                                raw: FormulaSource {
                                    text: format!("\"{}\"", text.replace('"', "\"\"")),
                                    is_r1c1: false,
                                },
                                resolved: Some(ReferenceTarget::Value(CellValue::Text(text))),
                                full_reference: None,
                                cache: None,
                                dirty: true,
                            })
                        } else {
                            let raw_text = text.trim_start_matches('=').to_string();
                            let resolved = resolve_chart_source_reference_with_names(
                                &raw_text,
                                chart_source_workbook_id,
                                Some(&chart_source_workbook_display_name),
                                &chart_source_worksheets,
                                &chart_source_defined_names,
                                chart_source_current_sheet,
                            );
                            Some(ChartSourceExpr {
                                raw: FormulaSource {
                                    text: raw_text,
                                    is_r1c1: false,
                                },
                                resolved,
                                full_reference: None,
                                cache: None,
                                dirty: true,
                            })
                        }
                    }
                    OmValue::Array(array) => {
                        if member == "Name" {
                            return Err(OmError::type_mismatch(
                                "Series.Name expects a string source formula or Range object",
                            ));
                        }
                        let array_value_literal = |value: &OmValue| -> OmResult<String> {
                            match value {
                                OmValue::Missing | OmValue::Empty | OmValue::Null => {
                                    Ok("\"\"".to_string())
                                }
                                OmValue::Bool(true) => Ok("TRUE".to_string()),
                                OmValue::Bool(false) => Ok("FALSE".to_string()),
                                OmValue::Number(number) => {
                                    if !number.is_finite() {
                                        return Err(OmError::invalid_argument(format!(
                                            "Series.{member} array values must be finite numbers"
                                        )));
                                    }
                                    Ok(format_find_number(*number))
                                }
                                OmValue::Text(text) => {
                                    Ok(format!("\"{}\"", text.replace('"', "\"\"")))
                                }
                                OmValue::Error(error) => {
                                    Ok(formula_cell_error_text(error).to_string())
                                }
                                OmValue::Object(_) | OmValue::Array(_) => {
                                    Err(OmError::type_mismatch(format!(
                                        "Series.{member} array values cannot contain objects or nested arrays"
                                    )))
                                }
                            }
                        };
                        let mut row_literals = Vec::with_capacity(array.rows);
                        for row in 0..array.rows {
                            let mut col_literals = Vec::with_capacity(array.cols);
                            for col in 0..array.cols {
                                let value = array.get(row, col).ok_or_else(|| {
                                    OmError::invalid_argument(format!(
                                        "Series.{member} array dimensions do not match values"
                                    ))
                                })?;
                                col_literals.push(array_value_literal(value)?);
                            }
                            row_literals.push(col_literals.join(","));
                        }
                        let raw_text = format!("{{{}}}", row_literals.join(";"));
                        Some(ChartSourceExpr {
                            raw: FormulaSource {
                                text: raw_text,
                                is_r1c1: false,
                            },
                            resolved: Some(ReferenceTarget::Array(array)),
                            full_reference: None,
                            cache: None,
                            dirty: true,
                        })
                    }
                    OmValue::Object(handle) => match self.runtime_object(handle)? {
                        RuntimeObjectKind::Range {
                            workbook: range_workbook,
                            range,
                            ..
                        } => {
                            if range_workbook != workbook {
                                return Err(OmError::unsupported(format!(
                                    "Series.{member} cross-workbook ranges are not supported"
                                )));
                            }
                            let mut areas = Vec::with_capacity(range.len());
                            for area in range.areas() {
                                let SheetScope::Single(sheet_id) = area.scope else {
                                    return Err(OmError::unsupported(format!(
                                        "Series.{member} 3D ranges are not supported"
                                    )));
                                };
                                let worksheet_name =
                                    self.worksheet_model(workbook, sheet_id)?.name.clone();
                                areas.push((sheet_id, area.rect, worksheet_name));
                            }
                            Some(chart_source_expr_for_range_areas(
                                range.workbook_id(),
                                areas,
                            )?)
                        }
                        _ => {
                            return Err(OmError::type_mismatch(format!(
                                "Series.{member} expects a string source formula or Range object"
                            )));
                        }
                    },
                    OmValue::Empty | OmValue::Missing | OmValue::Null => None,
                    _ => {
                        return Err(OmError::type_mismatch(format!(
                            "Series.{member} expects a string source formula, Range object, or array"
                        )));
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
                if member == "BubbleSizes" && !chart_type_uses_bubble_size(&chart.chart_type) {
                    return Err(OmError::unsupported(
                        "Series.BubbleSizes is only supported for bubble charts",
                    ));
                }
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                match member {
                    "Name" => series.name = source,
                    "Values" => series.values = source,
                    "XValues" => series.x_values = source,
                    "BubbleSizes" => series.bubble_size = source,
                    _ => unreachable!("handled series member"),
                }
                chart.content_dirty = true;
                chart.dirty = true;
                runtime.mark_semantic_dirty();
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(())
            }
            "Formula" => {
                let OmValue::Text(formula_text) = value else {
                    return Err(OmError::type_mismatch(
                        "Series.Formula expects a SERIES formula string",
                    ));
                };
                let formula_body = formula_text.trim();
                let formula_body = formula_body
                    .strip_prefix('=')
                    .unwrap_or(formula_body)
                    .trim();
                if formula_body.len() < "SERIES()".len()
                    || !formula_body
                        .get(..6)
                        .is_some_and(|prefix| prefix.eq_ignore_ascii_case("SERIES"))
                    || !formula_body
                        .get(6..)
                        .is_some_and(|suffix| suffix.starts_with('('))
                    || !formula_body.ends_with(')')
                {
                    return Err(OmError::invalid_argument(
                        "Series.Formula expects a SERIES(...) formula",
                    ));
                }
                let inner = &formula_body[7..formula_body.len() - 1];
                let mut parts = Vec::new();
                let mut current = String::new();
                let mut depth = 0usize;
                let mut in_string = false;
                let mut in_reference_quote = false;
                let mut chars = inner.chars().peekable();
                while let Some(ch) = chars.next() {
                    if ch == '"' {
                        current.push(ch);
                        if in_string && chars.peek() == Some(&'"') {
                            current.push(chars.next().expect("peeked quote"));
                        } else {
                            in_string = !in_string;
                        }
                        continue;
                    }
                    if ch == '\'' && !in_string {
                        current.push(ch);
                        if in_reference_quote && chars.peek() == Some(&'\'') {
                            current.push(chars.next().expect("peeked quote"));
                        } else {
                            in_reference_quote = !in_reference_quote;
                        }
                        continue;
                    }
                    if !in_string && !in_reference_quote {
                        match ch {
                            '(' | '{' => depth += 1,
                            ')' | '}' => {
                                depth = depth.checked_sub(1).ok_or_else(|| {
                                    OmError::invalid_argument(
                                        "Series.Formula has unbalanced delimiters",
                                    )
                                })?;
                            }
                            ',' if depth == 0 => {
                                parts.push(current.trim().to_string());
                                current.clear();
                                continue;
                            }
                            _ => {}
                        }
                    }
                    current.push(ch);
                }
                if in_string || in_reference_quote || depth != 0 {
                    return Err(OmError::invalid_argument(
                        "Series.Formula has unbalanced delimiters",
                    ));
                }
                parts.push(current.trim().to_string());
                if !(4..=5).contains(&parts.len()) {
                    return Err(OmError::invalid_argument(
                        "Series.Formula expects name, x-values, values, and plot order",
                    ));
                }
                let plot_order = parts[3].trim().parse::<u32>().map_err(|_| {
                    OmError::invalid_argument(
                        "Series.Formula plot order must be a positive integer",
                    )
                })?;
                if plot_order == 0 {
                    return Err(OmError::invalid_argument(
                        "Series.Formula plot order must be a positive integer",
                    ));
                }
                let (name_source, x_values_source, values_source, bubble_size_source) = {
                    let source_arg = |text: &str| {
                        let text = text.trim();
                        if text.is_empty() {
                            None
                        } else {
                            let unwrapped = if let Some(inner) = text
                                .strip_prefix('(')
                                .and_then(|text| text.strip_suffix(')'))
                            {
                                inner.trim()
                            } else {
                                text
                            };
                            let raw_text = unwrapped.trim_start_matches('=').to_string();
                            let resolved = resolve_chart_source_reference_with_names(
                                &raw_text,
                                chart_source_workbook_id,
                                Some(&chart_source_workbook_display_name),
                                &chart_source_worksheets,
                                &chart_source_defined_names,
                                chart_source_current_sheet,
                            );
                            Some(ChartSourceExpr {
                                raw: FormulaSource {
                                    text: raw_text,
                                    is_r1c1: false,
                                },
                                resolved,
                                full_reference: None,
                                cache: None,
                                dirty: true,
                            })
                        }
                    };
                    (
                        source_arg(&parts[0]),
                        source_arg(&parts[1]),
                        source_arg(&parts[2]),
                        parts.get(4).and_then(|part| source_arg(part)),
                    )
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
                let plot_order_index = usize::try_from(plot_order).map_err(|_| {
                    OmError::invalid_argument("Series.Formula plot order index is out of bounds")
                })?;
                if plot_order_index > chart.series.len() {
                    return Err(OmError::invalid_argument(
                        "Series.Formula plot order index is out of bounds",
                    ));
                }
                if series_index >= chart.series.len() {
                    return Err(OmError::new(OmErrorCode::NotFound, "series not found"));
                }
                if bubble_size_source.is_some() && !chart_type_uses_bubble_size(&chart.chart_type) {
                    return Err(OmError::unsupported(
                        "Series.Formula bubble size is only supported for bubble charts",
                    ));
                }
                if chart_type_is_volume_stock(&chart.chart_type)
                    && chart.groups.len() > 1
                    && series_plot_order(&chart.series[series_index], series_index) != plot_order
                {
                    return Err(OmError::unsupported(
                        "changing loaded volume-stock plot roles is not supported losslessly",
                    ));
                }
                update_series_plot_order(&mut chart.series, series_index, plot_order);
                let series = chart
                    .series
                    .get_mut(series_index)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))?;
                series.name = name_source;
                series.x_values = x_values_source;
                series.values = values_source;
                series.bubble_size = bubble_size_source;
                normalize_volume_stock_chart(chart);
                chart.content_dirty = true;
                chart.dirty = true;
                runtime.mark_semantic_dirty();
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                Ok(())
            }
            "PlotOrder" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "Series.PlotOrder expects a numeric 1-based index",
                    ));
                };
                if !number.is_finite()
                    || number.fract() != 0.0
                    || number < 1.0
                    || number > u32::MAX as f64
                {
                    return Err(OmError::invalid_argument(
                        "Series.PlotOrder expects a positive integral index",
                    ));
                }
                let plot_order = number as u32;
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
                let plot_order_index = usize::try_from(plot_order).map_err(|_| {
                    OmError::invalid_argument("Series.PlotOrder index is out of bounds")
                })?;
                if plot_order_index > chart.series.len() {
                    return Err(OmError::invalid_argument(
                        "Series.PlotOrder index is out of bounds",
                    ));
                }
                if series_index >= chart.series.len() {
                    return Err(OmError::new(OmErrorCode::NotFound, "series not found"));
                }
                if chart_type_is_volume_stock(&chart.chart_type)
                    && chart.groups.len() > 1
                    && series_plot_order(&chart.series[series_index], series_index) != plot_order
                {
                    return Err(OmError::unsupported(
                        "changing loaded volume-stock plot roles is not supported losslessly",
                    ));
                }
                if update_series_plot_order(&mut chart.series, series_index, plot_order) {
                    normalize_volume_stock_chart(chart);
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
                "Series.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_chart_objects(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        chart_object_ids: Option<Vec<ChartObjectId>>,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "ChartObjects.{member} does not accept index arguments"
            )));
        }
        match member {
            "Placement" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "ChartObjects.Placement expects an XlPlacement numeric value",
                    ));
                };
                if !number.is_finite()
                    || number.fract() != 0.0
                    || number < i32::MIN as f64
                    || number > i32::MAX as f64
                {
                    return Err(OmError::invalid_argument(
                        "ChartObjects.Placement expects an integral XlPlacement value",
                    ));
                }
                let new_placement = match number as i32 {
                    XL_MOVE_AND_SIZE => ObjectPlacement::MoveAndSize,
                    XL_MOVE => ObjectPlacement::MoveOnly,
                    XL_FREE_FLOATING => ObjectPlacement::FreeFloating,
                    _ => {
                        return Err(OmError::invalid_argument(
                            "ChartObjects.Placement supports xlMoveAndSize, xlMove, and xlFreeFloating",
                        ));
                    }
                };
                let chart_object_ids = self
                    .chart_object_entries_for_selection(
                        workbook,
                        sheet_id,
                        chart_object_ids.as_deref(),
                    )?
                    .into_iter()
                    .map(|(chart_object_id, _)| chart_object_id)
                    .collect::<Vec<_>>();
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let mut workbook_dirty = false;
                for drawing in runtime.loaded.state.drawings.values_mut() {
                    if drawing.host_sheet_id != sheet_id {
                        continue;
                    }
                    for object in &mut drawing.objects {
                        let DrawingObjectModel::ChartFrame(chart_object) = object else {
                            continue;
                        };
                        if !chart_object_ids.contains(&chart_object.id) {
                            continue;
                        }
                        if chart_object.placement != new_placement {
                            chart_object.placement = new_placement;
                            chart_object.dirty = true;
                            drawing.dirty = true;
                            workbook_dirty = true;
                        }
                    }
                }
                if workbook_dirty {
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "Left" | "Top" | "Width" | "Height" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "ChartObjects.{member} expects a numeric points value"
                    )));
                };
                if !number.is_finite()
                    || number < i64::MIN as f64 / 12_700.0
                    || number > i64::MAX as f64 / 12_700.0
                    || matches!(member, "Width" | "Height") && number < 0.0
                {
                    return Err(OmError::invalid_argument(format!(
                        "ChartObjects.{member} expects a finite points value{}",
                        if matches!(member, "Width" | "Height") {
                            " greater than or equal to zero"
                        } else {
                            ""
                        }
                    )));
                }
                if self.runtime_workbook(workbook)?.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let chart_object_ids = self
                    .chart_object_entries_for_selection(
                        workbook,
                        sheet_id,
                        chart_object_ids.as_deref(),
                    )?
                    .into_iter()
                    .map(|(chart_object_id, _)| chart_object_id)
                    .collect::<Vec<_>>();
                if chart_object_ids.is_empty() {
                    return Ok(());
                }

                let mut geometries = Vec::with_capacity(chart_object_ids.len());
                let mut bounds: Option<(f64, f64, f64, f64)> = None;
                for chart_object_id in chart_object_ids {
                    let chart_object = self.chart_object_model(workbook, chart_object_id)?;
                    let left = Self::chart_object_geometry_value(chart_object, "Left")?;
                    let top = Self::chart_object_geometry_value(chart_object, "Top")?;
                    let width = Self::chart_object_geometry_value(chart_object, "Width")?;
                    let height = Self::chart_object_geometry_value(chart_object, "Height")?;
                    let right = left + width;
                    let bottom = top + height;
                    bounds = Some(match bounds {
                        Some((current_left, current_top, current_right, current_bottom)) => (
                            current_left.min(left),
                            current_top.min(top),
                            current_right.max(right),
                            current_bottom.max(bottom),
                        ),
                        None => (left, top, right, bottom),
                    });
                    geometries.push((chart_object_id, left, top, width, height));
                }
                let Some((bounds_left, bounds_top, bounds_right, bounds_bottom)) = bounds else {
                    return Ok(());
                };
                let mut updates = Vec::new();
                match member {
                    "Left" => {
                        let delta = number - bounds_left;
                        for (chart_object_id, left, _, _, _) in &geometries {
                            updates.push((*chart_object_id, vec![("Left", left + delta)]));
                        }
                    }
                    "Top" => {
                        let delta = number - bounds_top;
                        for (chart_object_id, _, top, _, _) in &geometries {
                            updates.push((*chart_object_id, vec![("Top", top + delta)]));
                        }
                    }
                    "Width" => {
                        let current_width = bounds_right - bounds_left;
                        if current_width == 0.0 {
                            for (chart_object_id, left, _, _, _) in &geometries {
                                updates.push((
                                    *chart_object_id,
                                    vec![("Left", *left), ("Width", number)],
                                ));
                            }
                        } else {
                            let scale = number / current_width;
                            for (chart_object_id, left, _, width, _) in &geometries {
                                updates.push((
                                    *chart_object_id,
                                    vec![
                                        ("Left", bounds_left + (left - bounds_left) * scale),
                                        ("Width", width * scale),
                                    ],
                                ));
                            }
                        }
                    }
                    "Height" => {
                        let current_height = bounds_bottom - bounds_top;
                        if current_height == 0.0 {
                            for (chart_object_id, _, top, _, _) in &geometries {
                                updates.push((
                                    *chart_object_id,
                                    vec![("Top", *top), ("Height", number)],
                                ));
                            }
                        } else {
                            let scale = number / current_height;
                            for (chart_object_id, _, top, _, height) in &geometries {
                                updates.push((
                                    *chart_object_id,
                                    vec![
                                        ("Top", bounds_top + (top - bounds_top) * scale),
                                        ("Height", height * scale),
                                    ],
                                ));
                            }
                        }
                    }
                    _ => unreachable!("ChartObjects geometry member was matched"),
                }
                for (chart_object_id, member_updates) in updates {
                    let chart_object = self.register_chart_object_handle(workbook, chart_object_id);
                    for (geometry_member, geometry_value) in member_updates {
                        self.dispatch_set(
                            chart_object,
                            geometry_member,
                            OmValue::Number(geometry_value),
                            &[],
                        )?;
                    }
                }
                Ok(())
            }
            "Visible" | "PrintObject" | "Locked" | "ProtectChartObject" => {
                let OmValue::Bool(enabled) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "ChartObjects.{member} expects a boolean value"
                    )));
                };
                let chart_object_ids = self
                    .chart_object_entries_for_selection(
                        workbook,
                        sheet_id,
                        chart_object_ids.as_deref(),
                    )?
                    .into_iter()
                    .map(|(chart_object_id, _)| chart_object_id)
                    .collect::<Vec<_>>();
                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let mut workbook_dirty = false;
                for drawing in runtime.loaded.state.drawings.values_mut() {
                    if drawing.host_sheet_id != sheet_id {
                        continue;
                    }
                    for object in &mut drawing.objects {
                        let DrawingObjectModel::ChartFrame(chart_object) = object else {
                            continue;
                        };
                        if !chart_object_ids.contains(&chart_object.id) {
                            continue;
                        }
                        let changed = match member {
                            "Visible" => {
                                if enabled {
                                    chart_object.non_visual_attrs.remove("hidden").is_some()
                                } else if chart_object
                                    .non_visual_attrs
                                    .get("hidden")
                                    .is_some_and(|value| value == "1")
                                {
                                    false
                                } else {
                                    chart_object
                                        .non_visual_attrs
                                        .insert("hidden".to_string(), "1".to_string());
                                    true
                                }
                            }
                            "PrintObject" => {
                                let new_value = if enabled { "1" } else { "0" };
                                if chart_object
                                    .client_data_attrs
                                    .get("fPrintsWithSheet")
                                    .map_or(true, |value| value != new_value)
                                {
                                    chart_object.client_data_attrs.insert(
                                        "fPrintsWithSheet".to_string(),
                                        new_value.to_string(),
                                    );
                                    true
                                } else {
                                    false
                                }
                            }
                            "Locked" | "ProtectChartObject" => {
                                let new_value = if enabled { "1" } else { "0" };
                                if chart_object
                                    .client_data_attrs
                                    .get("fLocksWithSheet")
                                    .map_or(true, |value| value != new_value)
                                {
                                    chart_object.client_data_attrs.insert(
                                        "fLocksWithSheet".to_string(),
                                        new_value.to_string(),
                                    );
                                    true
                                } else {
                                    false
                                }
                            }
                            _ => unreachable!("ChartObjects boolean member was matched"),
                        };
                        if changed {
                            chart_object.dirty = true;
                            drawing.dirty = true;
                            workbook_dirty = true;
                        }
                    }
                }
                if workbook_dirty {
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "RoundedCorners" => {
                let OmValue::Bool(rounded_corners) = value else {
                    return Err(OmError::type_mismatch(
                        "ChartObjects.RoundedCorners expects a boolean value",
                    ));
                };
                let mut chart_ids = Vec::new();
                for (chart_object_id, _) in self.chart_object_entries_for_selection(
                    workbook,
                    sheet_id,
                    chart_object_ids.as_deref(),
                )? {
                    chart_ids.push(self.chart_object_model(workbook, chart_object_id)?.chart_id);
                }
                chart_ids.sort_unstable();
                chart_ids.dedup();

                let runtime = self.runtime_workbook_mut(workbook)?;
                if runtime.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                let mut workbook_dirty = false;
                for chart_id in chart_ids {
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
                        workbook_dirty = true;
                    }
                }
                if workbook_dirty {
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "ChartObjects.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_chart_group(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        group_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "ChartGroup.{member} does not accept index arguments"
            )));
        }
        match member {
            "ChartType" => {
                self.chart_group_model(workbook, chart_id, group_index)?;
                if group_index != 0 {
                    return Err(OmError::new(OmErrorCode::NotFound, "chart group not found"));
                }
                let chart = self.register_chart_handle_with_chart_object_parent_origin(
                    workbook,
                    chart_id,
                    chart_object_parent,
                );
                self.dispatch_set(chart, "ChartType", value, &[])
            }
            "AxisGroup" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "ChartGroup.AxisGroup expects an XlAxisGroup numeric value",
                    ));
                };
                if !number.is_finite()
                    || number.fract() != 0.0
                    || number < i32::MIN as f64
                    || number > i32::MAX as f64
                {
                    return Err(OmError::invalid_argument(
                        "ChartGroup.AxisGroup expects an integral XlAxisGroup value",
                    ));
                }
                let (
                    current_axis_group,
                    group_chart_type,
                    has_loaded_group_topology,
                    uses_loaded_group_topology,
                ) = {
                    let chart = self.chart_group_model(workbook, chart_id, group_index)?;
                    (
                        chart_group_axis_group(chart, group_index)?,
                        chart_group_chart_type(chart, group_index)?,
                        chart
                            .groups
                            .iter()
                            .any(|group| group.loaded_index.is_some()),
                        chart_group_overlay_is_stable(chart)
                            && chart
                                .groups
                                .get(group_index)
                                .is_some_and(|group| !group.axis_ids.is_empty()),
                    )
                };
                let axis_group =
                    chart_axis_group_from_excel_value(number as u32, "ChartGroup.AxisGroup")?;
                if self.runtime_workbook(workbook)?.read_only {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "cannot modify a read-only workbook",
                    ));
                }
                if current_axis_group == axis_group {
                    return Ok(());
                }
                if !chart_type_has_axes(&group_chart_type) {
                    return Err(OmError::unsupported(
                        "ChartGroup.AxisGroup is unavailable for chart types without axes",
                    ));
                }
                if axis_group == ChartAxisGroup::Secondary
                    && chart_type_supports_3d_view(&group_chart_type)
                {
                    return Err(OmError::invalid_argument(
                        "3D chart groups can only use the primary axis group",
                    ));
                }
                if has_loaded_group_topology && !uses_loaded_group_topology {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        "loaded chart group topology is incomplete or inconsistent",
                    ));
                }
                if uses_loaded_group_topology {
                    let (candidate, axis_topology_changed, group_topology_changed) = {
                        let chart = self.chart_model(workbook, chart_id)?;
                        if chart_type_is_volume_stock(&chart.chart_type) {
                            return Err(OmError::unsupported(
                                "loaded volume-stock chart group moves require an atomic cardinality-preserving edit",
                            ));
                        }
                        let needs_primary_placeholder = axis_group == ChartAxisGroup::Secondary
                            && chart
                                .groups
                                .iter()
                                .position(|group| !group.axis_ids.is_empty())
                                == Some(group_index);
                        if !chart_group_overlay_is_stable(chart) {
                            return Err(OmError::new(
                                OmErrorCode::InvalidState,
                                "loaded chart series-to-group partition is inconsistent",
                            ));
                        }
                        let mut candidate = chart.clone();
                        let source_group = candidate.groups[group_index].clone();
                        let source_axis_ids = source_group.axis_ids.clone();
                        let series_raw_indices = source_group
                            .series_raw_indices
                            .iter()
                            .copied()
                            .collect::<BTreeSet<_>>();
                        let (target_axis_ids, added_axes) = ensure_loaded_chart_group_target_axes(
                            &mut candidate,
                            group_index,
                            axis_group,
                        )?;
                        let source_chart_type = source_group.chart_type.clone();
                        let target_axis_ids_for_merge = target_axis_ids.clone();
                        for series in &mut candidate.series {
                            if series
                                .raw_index
                                .is_some_and(|raw_index| series_raw_indices.contains(&raw_index))
                            {
                                series.axis_group = axis_group;
                            }
                        }
                        let group = &mut candidate.groups[group_index];
                        group.axis_group = axis_group;
                        group.axis_ids = target_axis_ids;
                        group.dirty = true;
                        let (removed_axes, group_topology_changed) = if needs_primary_placeholder {
                            let mut placeholder = source_group;
                            placeholder.loaded_index = None;
                            placeholder.series_raw_indices.clear();
                            placeholder.dirty = true;
                            candidate.groups.insert(group_index, placeholder);
                            (false, true)
                        } else {
                            let empty_target_group_index =
                                candidate.groups.iter().enumerate().find_map(
                                    |(candidate_index, group)| {
                                        (candidate_index != group_index
                                            && group.axis_group == axis_group
                                            && group.chart_type == source_chart_type
                                            && group.axis_ids == target_axis_ids_for_merge
                                            && group.series_raw_indices.is_empty())
                                        .then_some(candidate_index)
                                    },
                                );
                            let (removed_group, removed_target_axes) =
                                if let Some(empty_target_group_index) = empty_target_group_index {
                                    prune_empty_chart_group(
                                        &mut candidate,
                                        empty_target_group_index,
                                    )
                                } else {
                                    (false, false)
                                };
                            if removed_group {
                                candidate.series_topology_dirty = true;
                            }
                            let removed_source_axes = prune_unreferenced_chart_axes(
                                &mut candidate,
                                source_axis_ids.as_slice(),
                            );
                            (removed_target_axes || removed_source_axes, removed_group)
                        };
                        candidate.content_dirty = true;
                        candidate.dirty = true;
                        (
                            candidate,
                            added_axes || removed_axes,
                            group_topology_changed,
                        )
                    };
                    {
                        let runtime = self.runtime_workbook_mut(workbook)?;
                        let chart =
                            runtime
                                .loaded
                                .state
                                .charts
                                .get_mut(&chart_id)
                                .ok_or_else(|| {
                                    OmError::new(OmErrorCode::NotFound, "chart not found")
                                })?;
                        *chart = candidate;
                        runtime.mark_semantic_dirty();
                    }
                    if axis_topology_changed {
                        self.stale_axis_handles_for_chart(workbook, chart_id);
                    }
                    if group_topology_changed {
                        self.stale_chart_group_handles_for_chart(workbook, chart_id);
                    }
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                    return Ok(());
                }
                if axis_group == ChartAxisGroup::Secondary {
                    self.set_chart_axis_presence(
                        workbook,
                        chart_id,
                        XL_VALUE,
                        ChartAxisGroup::Secondary,
                        true,
                    )?;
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
                for series in &mut chart.series {
                    if series.axis_group == current_axis_group && series.axis_group != axis_group {
                        series.axis_group = axis_group;
                        changed = true;
                    }
                }
                if let Some(group) = chart.groups.get_mut(group_index)
                    && group.axis_group != axis_group
                {
                    group.axis_group = axis_group;
                    group.dirty = true;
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
            "HasRadarAxisLabels" => {
                let OmValue::Bool(enabled) = value else {
                    return Err(OmError::type_mismatch(
                        "ChartGroup.HasRadarAxisLabels expects a boolean value",
                    ));
                };
                let chart = self.chart_group_model(workbook, chart_id, group_index)?;
                if !chart_type_supports_radar_axis_labels(&chart.chart_type) {
                    return Err(OmError::unsupported(
                        "ChartGroup.HasRadarAxisLabels is only supported for radar chart groups",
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
                    .iter_mut()
                    .find(|axis| matches!(axis.kind, ChartAxisKind::Category | ChartAxisKind::Date))
                    .ok_or_else(|| {
                        OmError::new(OmErrorCode::NotFound, "radar axis labels not found")
                    })?;
                let tick_label_position = if enabled {
                    ChartTickLabelPosition::NextToAxis
                } else {
                    ChartTickLabelPosition::None
                };
                if axis.tick_label_position != Some(tick_label_position) {
                    axis.tick_label_position = Some(tick_label_position);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "VaryByCategories" => {
                let OmValue::Bool(vary_by_categories) = value else {
                    return Err(OmError::type_mismatch(
                        "ChartGroup.VaryByCategories expects a boolean value",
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
                chart_group_axis_group(chart, group_index)?;
                let mut changed = false;
                if chart.vary_by_categories != Some(vary_by_categories) {
                    chart.vary_by_categories = Some(vary_by_categories);
                    changed = true;
                }
                if let Some(group) = chart.groups.get_mut(group_index)
                    && group.vary_by_categories != Some(vary_by_categories)
                {
                    group.vary_by_categories = Some(vary_by_categories);
                    group.dirty = true;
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
            "HasSeriesLines" | "HasDropLines" | "HasHiLoLines" | "HasUpDownBars" => {
                let OmValue::Bool(enabled) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "ChartGroup.{member} expects a boolean value"
                    )));
                };
                let line_kind = match member {
                    "HasSeriesLines" => ChartGroupLineKind::SeriesLines,
                    "HasDropLines" => ChartGroupLineKind::DropLines,
                    "HasHiLoLines" => ChartGroupLineKind::HiLoLines,
                    "HasUpDownBars" => ChartGroupLineKind::UpBars,
                    _ => unreachable!(),
                };
                let mut removed_lines = false;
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
                    chart_group_axis_group(chart, group_index)?;
                    {
                        let target = match line_kind {
                            ChartGroupLineKind::SeriesLines => &mut chart.has_series_lines,
                            ChartGroupLineKind::DropLines => &mut chart.has_drop_lines,
                            ChartGroupLineKind::HiLoLines => &mut chart.has_hi_lo_lines,
                            ChartGroupLineKind::UpBars | ChartGroupLineKind::DownBars => {
                                &mut chart.has_up_down_bars
                            }
                        };
                        if *target != Some(enabled) {
                            *target = Some(enabled);
                            changed = true;
                        }
                    }
                    if let Some(group) = chart.groups.get_mut(group_index) {
                        let target = match line_kind {
                            ChartGroupLineKind::SeriesLines => &mut group.has_series_lines,
                            ChartGroupLineKind::DropLines => &mut group.has_drop_lines,
                            ChartGroupLineKind::HiLoLines => &mut group.has_hi_lo_lines,
                            ChartGroupLineKind::UpBars | ChartGroupLineKind::DownBars => {
                                &mut group.has_up_down_bars
                            }
                        };
                        if *target != Some(enabled) {
                            *target = Some(enabled);
                            group.dirty = true;
                            changed = true;
                        }
                    }
                    if changed {
                        chart.content_dirty = true;
                        chart.dirty = true;
                        runtime.mark_semantic_dirty();
                        removed_lines = !enabled;
                    }
                }
                if removed_lines {
                    self.stale_chart_group_line_handles_for_group(
                        workbook,
                        chart_id,
                        group_index,
                        line_kind,
                    );
                }
                if changed {
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "ShowNegativeBubbles" | "Has3DShading" => {
                let OmValue::Bool(enabled) = value else {
                    return Err(OmError::type_mismatch(format!(
                        "ChartGroup.{member} expects a boolean value"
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
                chart_group_axis_group(chart, group_index)?;
                let mut changed = false;
                {
                    let target = match member {
                        "ShowNegativeBubbles" => &mut chart.show_negative_bubbles,
                        "Has3DShading" => &mut chart.has_3d_shading,
                        _ => unreachable!(),
                    };
                    if *target != Some(enabled) {
                        *target = Some(enabled);
                        changed = true;
                    }
                }
                if let Some(group) = chart.groups.get_mut(group_index) {
                    let target = match member {
                        "ShowNegativeBubbles" => &mut group.show_negative_bubbles,
                        "Has3DShading" => &mut group.has_3d_shading,
                        _ => unreachable!(),
                    };
                    if *target != Some(enabled) {
                        *target = Some(enabled);
                        group.dirty = true;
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
                Ok(())
            }
            "GapWidth" | "Overlap" | "FirstSliceAngle" | "Explosion" | "BubbleScale"
            | "DoughnutHoleSize" | "SecondPlotSize" => {
                let numeric_value = coerce_i32_arg(&value, format!("ChartGroup.{member}"))?;
                let (minimum, maximum) = match member {
                    "GapWidth" => (0, 500),
                    "Overlap" => (-100, 100),
                    "FirstSliceAngle" => (0, 360),
                    "Explosion" => (0, 400),
                    "BubbleScale" => (0, 300),
                    "DoughnutHoleSize" => (10, 90),
                    "SecondPlotSize" => (5, 200),
                    _ => unreachable!(),
                };
                if numeric_value < minimum || numeric_value > maximum {
                    return Err(OmError::invalid_argument(format!(
                        "ChartGroup.{member} must be between {minimum} and {maximum}"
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
                chart_group_axis_group(chart, group_index)?;
                let group_chart_type = chart_group_chart_type(chart, group_index)?;
                if member == "Explosion" && !chart_type_supports_explosion(&group_chart_type) {
                    return Err(OmError::unsupported(
                        "ChartGroup.Explosion is only supported for pie, 3D pie, and doughnut chart groups",
                    ));
                }
                let changed = match member {
                    "GapWidth" => {
                        let numeric_value = numeric_value as u16;
                        if chart.gap_width == Some(numeric_value) {
                            false
                        } else {
                            chart.gap_width = Some(numeric_value);
                            true
                        }
                    }
                    "Overlap" => {
                        let numeric_value = numeric_value as i16;
                        if chart.overlap == Some(numeric_value) {
                            false
                        } else {
                            chart.overlap = Some(numeric_value);
                            true
                        }
                    }
                    "FirstSliceAngle" => {
                        let numeric_value = numeric_value as u16;
                        if chart.first_slice_angle == Some(numeric_value) {
                            false
                        } else {
                            chart.first_slice_angle = Some(numeric_value);
                            true
                        }
                    }
                    "Explosion" => {
                        let numeric_value = numeric_value as u16;
                        if chart.explosion == Some(numeric_value) {
                            false
                        } else {
                            chart.explosion = Some(numeric_value);
                            true
                        }
                    }
                    "BubbleScale" => {
                        let numeric_value = numeric_value as u16;
                        if chart.bubble_scale == Some(numeric_value) {
                            false
                        } else {
                            chart.bubble_scale = Some(numeric_value);
                            true
                        }
                    }
                    "DoughnutHoleSize" => {
                        let numeric_value = numeric_value as u16;
                        if chart.doughnut_hole_size == Some(numeric_value) {
                            false
                        } else {
                            chart.doughnut_hole_size = Some(numeric_value);
                            true
                        }
                    }
                    "SecondPlotSize" => {
                        let numeric_value = numeric_value as u16;
                        if chart.second_plot_size == Some(numeric_value) {
                            false
                        } else {
                            chart.second_plot_size = Some(numeric_value);
                            true
                        }
                    }
                    _ => unreachable!(),
                };
                let group_changed = chart.groups.get_mut(group_index).is_some_and(|group| {
                    let changed = match member {
                        "GapWidth" => {
                            let value = numeric_value as u16;
                            if group.gap_width == Some(value) {
                                false
                            } else {
                                group.gap_width = Some(value);
                                true
                            }
                        }
                        "Overlap" => {
                            let value = numeric_value as i16;
                            if group.overlap == Some(value) {
                                false
                            } else {
                                group.overlap = Some(value);
                                true
                            }
                        }
                        "FirstSliceAngle" => {
                            let value = numeric_value as u16;
                            if group.first_slice_angle == Some(value) {
                                false
                            } else {
                                group.first_slice_angle = Some(value);
                                true
                            }
                        }
                        "Explosion" => {
                            let value = numeric_value as u16;
                            if group.explosion == Some(value) {
                                false
                            } else {
                                group.explosion = Some(value);
                                true
                            }
                        }
                        "BubbleScale" => {
                            let value = numeric_value as u16;
                            if group.bubble_scale == Some(value) {
                                false
                            } else {
                                group.bubble_scale = Some(value);
                                true
                            }
                        }
                        "DoughnutHoleSize" => {
                            let value = numeric_value as u16;
                            if group.doughnut_hole_size == Some(value) {
                                false
                            } else {
                                group.doughnut_hole_size = Some(value);
                                true
                            }
                        }
                        "SecondPlotSize" => {
                            let value = numeric_value as u16;
                            if group.second_plot_size == Some(value) {
                                false
                            } else {
                                group.second_plot_size = Some(value);
                                true
                            }
                        }
                        _ => unreachable!(),
                    };
                    if changed {
                        group.dirty = true;
                    }
                    changed
                });
                let changed = changed || group_changed;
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
            "SizeRepresents" => {
                let numeric_value = coerce_i32_arg(&value, "ChartGroup.SizeRepresents")?;
                let size_represents = match numeric_value {
                    XL_SIZE_IS_AREA => ChartSizeRepresents::Area,
                    XL_SIZE_IS_WIDTH => ChartSizeRepresents::Width,
                    _ => {
                        return Err(OmError::invalid_argument(
                            "ChartGroup.SizeRepresents supports xlSizeIsArea and xlSizeIsWidth",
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
                chart_group_axis_group(chart, group_index)?;
                let mut changed = false;
                if chart.size_represents != Some(size_represents) {
                    chart.size_represents = Some(size_represents);
                    changed = true;
                }
                if let Some(group) = chart.groups.get_mut(group_index)
                    && group.size_represents != Some(size_represents)
                {
                    group.size_represents = Some(size_represents);
                    group.dirty = true;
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
            "SplitType" => {
                let numeric_value = coerce_i32_arg(&value, "ChartGroup.SplitType")?;
                let split_type = match numeric_value {
                    XL_SPLIT_BY_CUSTOM_SPLIT => ChartSplitType::Custom,
                    XL_SPLIT_BY_PERCENT_VALUE => ChartSplitType::PercentValue,
                    XL_SPLIT_BY_POSITION => ChartSplitType::Position,
                    XL_SPLIT_BY_VALUE => ChartSplitType::Value,
                    _ => {
                        return Err(OmError::invalid_argument(
                            "ChartGroup.SplitType supports XlChartSplitType constants",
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
                chart_group_axis_group(chart, group_index)?;
                let mut changed = false;
                if chart.split_type != Some(split_type) {
                    chart.split_type = Some(split_type);
                    changed = true;
                }
                if let Some(group) = chart.groups.get_mut(group_index)
                    && group.split_type != Some(split_type)
                {
                    group.split_type = Some(split_type);
                    group.dirty = true;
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
            "SplitValue" => {
                let OmValue::Number(split_value) = value else {
                    return Err(OmError::new(
                        OmErrorCode::TypeMismatch,
                        "ChartGroup.SplitValue expects a numeric value",
                    ));
                };
                if !split_value.is_finite() {
                    return Err(OmError::invalid_argument(
                        "ChartGroup.SplitValue expects a finite numeric value",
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
                chart_group_axis_group(chart, group_index)?;
                let mut changed = false;
                if chart.split_value != Some(split_value) {
                    chart.split_value = Some(split_value);
                    changed = true;
                }
                if let Some(group) = chart.groups.get_mut(group_index)
                    && group.split_value != Some(split_value)
                {
                    group.split_value = Some(split_value);
                    group.dirty = true;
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
            _ => Err(OmError::unsupported(format!(
                "ChartGroup.{member} is not writable"
            ))),
        }
    }

    pub(crate) fn dispatch_set_chart(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        if member != "HasAxis" && !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "Chart.{member} does not accept index arguments"
            )));
        }
        match member {
            "Name" => {
                let OmValue::Text(new_name) = value else {
                    return Err(OmError::type_mismatch("Chart.Name expects a string value"));
                };
                let (chart_sheet_id, chart_object_id) = {
                    let state = &self.runtime_workbook(workbook)?.loaded.state;
                    let chart_sheet_id =
                        state.chart_sheets.iter().find_map(|(sheet_id, binding)| {
                            (binding.chart_id == chart_id).then_some(*sheet_id)
                        });
                    let chart_object_id = state.drawings.values().find_map(|drawing| {
                        if !state
                            .worksheets()
                            .iter()
                            .any(|worksheet| worksheet.id == drawing.host_sheet_id)
                        {
                            return None;
                        }
                        drawing.objects.iter().find_map(|object| match object {
                            DrawingObjectModel::ChartFrame(chart_object)
                                if chart_object.chart_id == chart_id =>
                            {
                                Some(chart_object.id)
                            }
                            _ => None,
                        })
                    });
                    (chart_sheet_id, chart_object_id)
                };
                if let Some(sheet_id) = chart_sheet_id {
                    let sheet_handle = self.register_worksheet_handle(workbook, sheet_id).0;
                    return self.dispatch_set(sheet_handle, "Name", OmValue::Text(new_name), &[]);
                }
                if let Some(chart_object_id) = chart_object_id {
                    if new_name.trim().is_empty() {
                        return Err(OmError::invalid_argument("Chart.Name cannot be empty"));
                    }
                    let host_sheet_id = self
                        .chart_object_model(workbook, chart_object_id)?
                        .host_sheet_id;
                    let state = &self.runtime_workbook(workbook)?.loaded.state;
                    if state
                        .drawings
                        .values()
                        .filter(|drawing| drawing.host_sheet_id == host_sheet_id)
                        .flat_map(|drawing| drawing.objects.iter())
                        .any(|object| match object {
                            DrawingObjectModel::ChartFrame(candidate) => {
                                candidate.id != chart_object_id
                                    && candidate.name.eq_ignore_ascii_case(new_name.as_str())
                            }
                            DrawingObjectModel::UnsupportedRaw { .. } => false,
                        })
                    {
                        return Err(OmError::invalid_argument(format!(
                            "chart object name {new_name:?} is already in use"
                        )));
                    }

                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    let mut found = false;
                    let mut workbook_dirty = false;
                    for drawing in runtime.loaded.state.drawings.values_mut() {
                        for object in &mut drawing.objects {
                            let DrawingObjectModel::ChartFrame(chart_object) = object else {
                                continue;
                            };
                            if chart_object.id != chart_object_id {
                                continue;
                            }
                            found = true;
                            if chart_object.name != new_name {
                                chart_object.name.clone_from(&new_name);
                                chart_object.dirty = true;
                                drawing.dirty = true;
                                workbook_dirty = true;
                            }
                            break;
                        }
                        if found {
                            break;
                        }
                    }
                    if workbook_dirty {
                        runtime.mark_semantic_dirty();
                    }
                    if found && workbook_dirty {
                        self.find_state = None;
                        self.cut_copy_mode = None;
                        self.clipboard = None;
                    }
                    return if found {
                        Ok(())
                    } else {
                        Err(OmError::new(
                            OmErrorCode::NotFound,
                            "chart object not found",
                        ))
                    };
                }
                Err(OmError::new(OmErrorCode::NotFound, "chart not found"))
            }
            "Visible" => {
                if let Some(sheet_id) = self.chart_sheet_id_for_chart(workbook, chart_id)? {
                    let sheet_handle = self.register_worksheet_handle(workbook, sheet_id).0;
                    return self.dispatch_set(sheet_handle, "Visible", value, &[]);
                }
                if let Some((_, chart_object_id, _)) =
                    self.embedded_chart_object_for_chart(workbook, chart_id)?
                {
                    let chart_object_handle =
                        self.register_chart_object_handle(workbook, chart_object_id);
                    return self.dispatch_set(chart_object_handle, "Visible", value, &[]);
                }
                Err(OmError::new(OmErrorCode::NotFound, "chart not found"))
            }
            "ChartType" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "Chart.ChartType expects an XlChartType numeric value",
                    ));
                };
                if !number.is_finite()
                    || number.fract() != 0.0
                    || number < i32::MIN as f64
                    || number > i32::MAX as f64
                {
                    return Err(OmError::invalid_argument(
                        "Chart.ChartType expects an integral XlChartType value",
                    ));
                }
                let chart_type = chart_type_from_excel_value(number as i32)?;
                let mut stale_axis_handles = false;
                let mut stale_line_handles = Vec::new();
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
                    if chart.chart_type != chart_type {
                        let chart_bar_shape = chart_bar_shape_from_chart_type(&chart_type);
                        let chart_type_has_axes = chart_type_has_axes(&chart_type);
                        let chart_type_bubble_3d = match chart_type {
                            ChartType::Bubble => Some(false),
                            ChartType::Bubble3DEffect => Some(true),
                            _ => None,
                        };
                        let chart_type_stock_up_down_bars = match chart_type {
                            ChartType::StockHLC | ChartType::StockVHLC => Some(false),
                            ChartType::StockOHLC | ChartType::StockVOHLC => Some(true),
                            _ => None,
                        };
                        let chart_type_explosion = match chart_type {
                            ChartType::PieExploded
                            | ChartType::Pie3DExploded
                            | ChartType::DoughnutExploded => Some(25),
                            _ => None,
                        };
                        let was_volume_stock = chart_type_is_volume_stock(&chart.chart_type);
                        chart.chart_type = chart_type;
                        chart.groups.clear();
                        chart.series_topology_dirty = false;
                        chart.bar_shape = chart_bar_shape;
                        if !chart_type_uses_bubble_size(&chart.chart_type) {
                            for series in &mut chart.series {
                                series.bubble_size = None;
                            }
                            chart.bubble_scale = None;
                            chart.show_negative_bubbles = None;
                            chart.has_3d_shading = None;
                            chart.size_represents = None;
                        }
                        if !chart_type_supports_first_slice_angle(&chart.chart_type) {
                            chart.first_slice_angle = None;
                        }
                        if !chart_type_supports_doughnut_hole_size(&chart.chart_type) {
                            chart.doughnut_hole_size = None;
                        }
                        if !chart_type_supports_of_pie_settings(&chart.chart_type) {
                            chart.second_plot_size = None;
                            chart.split_type = None;
                            chart.split_value = None;
                        }
                        if !chart_type_supports_3d_view(&chart.chart_type) {
                            chart.view_3d = None;
                            chart.view_3d_dirty = true;
                        }
                        if !chart_type_supports_gap_depth(&chart.chart_type) {
                            chart.gap_depth = None;
                        }
                        if !chart_type_supports_high_low_lines(&chart.chart_type) {
                            chart.has_hi_lo_lines = Some(false);
                            stale_line_handles.push(ChartGroupLineKind::HiLoLines);
                        }
                        if !chart_type_supports_up_down_bars(&chart.chart_type) {
                            chart.has_up_down_bars = Some(false);
                            stale_line_handles.push(ChartGroupLineKind::UpBars);
                        }
                        if chart_type_clears_standard_line_flags(&chart.chart_type) {
                            chart.has_series_lines = Some(false);
                            chart.has_drop_lines = Some(false);
                            stale_line_handles.push(ChartGroupLineKind::SeriesLines);
                            stale_line_handles.push(ChartGroupLineKind::DropLines);
                        }
                        for series in &mut chart.series {
                            if !chart_type_supports_explosion(&chart.chart_type) {
                                series.points.clear();
                            }
                            if !chart_type_supports_bar_shape(&chart.chart_type) {
                                series.bar_shape = None;
                            }
                            if !chart_type_supports_series_smooth(&chart.chart_type) {
                                series.smooth = None;
                            }
                            if !chart_type_supports_series_marker(&chart.chart_type) {
                                series.marker_style = None;
                                series.marker_size = None;
                            }
                        }
                        if let Some(has_3d_shading) = chart_type_bubble_3d {
                            chart.has_3d_shading = Some(has_3d_shading);
                        }
                        if let Some(has_up_down_bars) = chart_type_stock_up_down_bars {
                            chart.has_hi_lo_lines = Some(true);
                            chart.has_up_down_bars = Some(has_up_down_bars);
                        }
                        chart.explosion = chart_type_explosion;
                        if chart_type_has_axes && chart.axes.is_empty() {
                            chart.axes = default_chart_axes();
                            stale_axis_handles = true;
                        } else if !chart_type_has_axes && !chart.axes.is_empty() {
                            chart.axes.clear();
                            stale_axis_handles = true;
                        }
                        if chart_type_is_volume_stock(&chart.chart_type) {
                            stale_axis_handles |= normalize_volume_stock_chart(chart);
                        } else if was_volume_stock {
                            for series in &mut chart.series {
                                series.axis_group = ChartAxisGroup::Primary;
                            }
                            let axis_count = chart.axes.len();
                            chart
                                .axes
                                .retain(|axis| axis.axis_group != ChartAxisGroup::Secondary);
                            stale_axis_handles |= chart.axes.len() != axis_count;
                        }
                        chart.content_dirty = true;
                        chart.dirty = true;
                        runtime.mark_semantic_dirty();
                        self.find_state = None;
                        self.cut_copy_mode = None;
                        self.clipboard = None;
                    }
                }
                if stale_axis_handles {
                    self.stale_axis_handles_for_chart(workbook, chart_id);
                }
                for kind in stale_line_handles {
                    self.stale_chart_group_line_handles_for_group(workbook, chart_id, 0, kind);
                }
                Ok(())
            }
            "ChartStyle" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "Chart.ChartStyle expects a numeric value",
                    ));
                };
                if !number.is_finite() || number.fract() != 0.0 || number < 1.0 || number > 48.0 {
                    return Err(OmError::invalid_argument(
                        "Chart.ChartStyle must be an integer between 1 and 48",
                    ));
                }
                let chart_style = number as u16;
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
                    if chart.style != Some(chart_style) {
                        chart.style = Some(chart_style);
                        chart.content_dirty = true;
                        chart.dirty = true;
                        runtime.mark_semantic_dirty();
                        self.find_state = None;
                        self.cut_copy_mode = None;
                        self.clipboard = None;
                    }
                }
                Ok(())
            }
            "HasAxis" => {
                if args.is_empty() || args.len() > 2 {
                    return Err(OmError::invalid_argument(
                        "Chart.HasAxis expects axis type and optional axis group",
                    ));
                }
                let OmValue::Bool(has_axis) = value else {
                    return Err(OmError::type_mismatch(
                        "Chart.HasAxis expects a boolean value",
                    ));
                };
                let axis_type = coerce_u32_arg(&args[0], "Chart.HasAxis axis type")? as i32;
                if !matches!(axis_type, XL_CATEGORY | XL_VALUE | XL_SERIES_AXIS) {
                    return Err(OmError::invalid_argument(
                        "Chart.HasAxis supports category, value, and series axes",
                    ));
                }
                let axis_group = args
                    .get(1)
                    .map(|value| coerce_u32_arg(value, "Chart.HasAxis axis group"))
                    .transpose()?
                    .unwrap_or(XL_PRIMARY);
                let axis_group =
                    chart_axis_group_from_excel_value(axis_group, "Chart.HasAxis axis group")?;
                self.set_chart_axis_presence(workbook, chart_id, axis_type, axis_group, has_axis)?;
                Ok(())
            }
            "Elevation" | "HeightPercent" | "Rotation" | "DepthPercent" | "Perspective" => {
                let value = coerce_chart_view_3d_integer(&value, member)?;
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
                ensure_chart_supports_3d_view(&chart.chart_type, member)?;
                let (minimum, maximum) = match member {
                    "Elevation" if chart_type_uses_3d_bar_view(&chart.chart_type) => (0, 44),
                    "Elevation" => (-90, 90),
                    "HeightPercent" => (5, 500),
                    "Rotation" if chart_type_uses_3d_bar_view(&chart.chart_type) => (0, 44),
                    "Rotation" => (0, 360),
                    "DepthPercent" => (20, 2000),
                    "Perspective" => (0, 100),
                    _ => unreachable!("checked chart 3D view numeric member"),
                };
                if !(minimum..=maximum).contains(&value) {
                    return Err(OmError::invalid_argument(format!(
                        "Chart.{member} must be between {minimum} and {maximum}"
                    )));
                }
                let view_3d = chart.view_3d.get_or_insert_with(ChartView3DModel::default);
                let changed = match member {
                    "Elevation" => {
                        let value = value as i16;
                        if view_3d.elevation != Some(value) {
                            view_3d.elevation = Some(value);
                            true
                        } else {
                            false
                        }
                    }
                    "HeightPercent" => {
                        let value = value as u16;
                        if view_3d.height_percent != Some(value) {
                            view_3d.height_percent = Some(value);
                            true
                        } else {
                            false
                        }
                    }
                    "Rotation" => {
                        let value = value as u16;
                        if view_3d.rotation != Some(value) {
                            view_3d.rotation = Some(value);
                            true
                        } else {
                            false
                        }
                    }
                    "DepthPercent" => {
                        let value = value as u16;
                        if view_3d.depth_percent != Some(value) {
                            view_3d.depth_percent = Some(value);
                            true
                        } else {
                            false
                        }
                    }
                    "Perspective" => {
                        let value = value as u16;
                        if view_3d.perspective != Some(value) {
                            view_3d.perspective = Some(value);
                            true
                        } else {
                            false
                        }
                    }
                    _ => unreachable!("checked chart 3D view numeric member"),
                };
                if changed {
                    chart.view_3d_dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "GapDepth" => {
                let value = coerce_chart_view_3d_integer(&value, member)?;
                if !(0..=500).contains(&value) {
                    return Err(OmError::invalid_argument(
                        "Chart.GapDepth must be between 0 and 500",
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
                ensure_chart_supports_gap_depth(&chart.chart_type)?;
                let value = value as u16;
                if chart.gap_depth != Some(value) {
                    chart.gap_depth = Some(value);
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "BarShape" => {
                let bar_shape =
                    chart_bar_shape_from_excel_value(coerce_i32_arg(&value, "Chart.BarShape")?)?;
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
                ensure_chart_supports_bar_shape(&chart.chart_type)?;
                let chart_type = chart_type_with_bar_shape(&chart.chart_type, bar_shape)?;
                if chart.bar_shape != Some(bar_shape) || chart.chart_type != chart_type {
                    chart.bar_shape = Some(bar_shape);
                    chart.chart_type = chart_type;
                    chart.groups.clear();
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "RightAngleAxes" => {
                let OmValue::Bool(right_angle_axes) = value else {
                    return Err(OmError::type_mismatch(
                        "Chart.RightAngleAxes expects a boolean value",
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
                ensure_chart_supports_right_angle_axes(&chart.chart_type)?;
                let view_3d = chart.view_3d.get_or_insert_with(ChartView3DModel::default);
                if view_3d.right_angle_axes != Some(right_angle_axes) {
                    view_3d.right_angle_axes = Some(right_angle_axes);
                    chart.view_3d_dirty = true;
                    chart.content_dirty = true;
                    chart.dirty = true;
                    runtime.mark_semantic_dirty();
                    self.find_state = None;
                    self.cut_copy_mode = None;
                    self.clipboard = None;
                }
                Ok(())
            }
            "DisplayBlanksAs" => {
                let OmValue::Number(number) = value else {
                    return Err(OmError::type_mismatch(
                        "Chart.DisplayBlanksAs expects an XlDisplayBlanksAs numeric value",
                    ));
                };
                if !number.is_finite()
                    || number.fract() != 0.0
                    || number < i32::MIN as f64
                    || number > i32::MAX as f64
                {
                    return Err(OmError::invalid_argument(
                        "Chart.DisplayBlanksAs expects an integral XlDisplayBlanksAs value",
                    ));
                }
                let display_blanks_as = chart_display_blanks_as_from_excel_value(number as i32)?;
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
                    if chart.display_blanks_as != Some(display_blanks_as) {
                        chart.display_blanks_as = Some(display_blanks_as);
                        chart.content_dirty = true;
                        chart.dirty = true;
                        runtime.mark_semantic_dirty();
                        self.find_state = None;
                        self.cut_copy_mode = None;
                        self.clipboard = None;
                    }
                }
                Ok(())
            }
            "PlotVisibleOnly" => {
                let OmValue::Bool(plot_visible_only) = value else {
                    return Err(OmError::type_mismatch(
                        "Chart.PlotVisibleOnly expects a boolean value",
                    ));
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
                    if chart.plot_visible_only != Some(plot_visible_only) {
                        chart.plot_visible_only = Some(plot_visible_only);
                        chart.content_dirty = true;
                        chart.dirty = true;
                        runtime.mark_semantic_dirty();
                        self.find_state = None;
                        self.cut_copy_mode = None;
                        self.clipboard = None;
                    }
                }
                Ok(())
            }
            "ShowDataLabelsOverMaximum" => {
                let OmValue::Bool(show_data_labels) = value else {
                    return Err(OmError::type_mismatch(
                        "Chart.ShowDataLabelsOverMaximum expects a boolean value",
                    ));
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
                    if chart.show_data_labels_over_maximum != Some(show_data_labels) {
                        chart.show_data_labels_over_maximum = Some(show_data_labels);
                        chart.content_dirty = true;
                        chart.dirty = true;
                        runtime.mark_semantic_dirty();
                        self.find_state = None;
                        self.cut_copy_mode = None;
                        self.clipboard = None;
                    }
                }
                Ok(())
            }
            "HasTitle" => {
                let OmValue::Bool(has_title) = value else {
                    return Err(OmError::type_mismatch(
                        "Chart.HasTitle expects a boolean value",
                    ));
                };
                let removed_title = {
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
                    let mut removed_title = false;
                    let changed = if has_title {
                        if chart.title.is_none() {
                            chart.title = Some(ChartText {
                                text: String::new(),
                            });
                            true
                        } else {
                            false
                        }
                    } else if chart.title.is_some() {
                        chart.title = None;
                        removed_title = true;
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
                    removed_title
                };
                if removed_title {
                    self.stale_chart_title_handles_for_chart(workbook, chart_id);
                }
                Ok(())
            }
            "HasDataTable" => {
                let OmValue::Bool(has_data_table) = value else {
                    return Err(OmError::type_mismatch(
                        "Chart.HasDataTable expects a boolean value",
                    ));
                };
                let removed_data_table = {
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
                    let removed_data_table = chart.data_table.is_some() && !has_data_table;
                    let changed = if has_data_table {
                        if chart.data_table.is_none() {
                            chart.data_table = Some(ChartDataTableModel::default());
                            true
                        } else {
                            false
                        }
                    } else if chart.data_table.is_some() {
                        chart.data_table = None;
                        true
                    } else {
                        false
                    };
                    if changed {
                        chart.data_table_dirty = true;
                        chart.content_dirty = true;
                        chart.dirty = true;
                        runtime.mark_semantic_dirty();
                        self.find_state = None;
                        self.cut_copy_mode = None;
                        self.clipboard = None;
                    }
                    removed_data_table
                };
                if removed_data_table {
                    self.stale_data_table_handles_for_chart(workbook, chart_id);
                }
                Ok(())
            }
            "HasLegend" => {
                let OmValue::Bool(has_legend) = value else {
                    return Err(OmError::type_mismatch(
                        "Chart.HasLegend expects a boolean value",
                    ));
                };
                let removed_legend = {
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
                    let mut removed_legend = false;
                    let changed = if has_legend {
                        match chart.legend.as_mut() {
                            Some(legend) if legend.visible => false,
                            Some(legend) => {
                                legend.visible = true;
                                if legend.position.is_none() {
                                    legend.position = Some(ChartLegendPosition::Right);
                                }
                                true
                            }
                            None => {
                                chart.legend = Some(LegendModel {
                                    visible: true,
                                    position: Some(ChartLegendPosition::Right),
                                    include_in_layout: None,
                                });
                                true
                            }
                        }
                    } else if chart.legend.is_some() {
                        chart.legend = None;
                        removed_legend = true;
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
                    removed_legend
                };
                if removed_legend {
                    self.stale_legend_handles_for_chart(workbook, chart_id);
                }
                Ok(())
            }
            _ => Err(OmError::unsupported(format!(
                "Chart.{member} is not writable"
            ))),
        }
    }
}
