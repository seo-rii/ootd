use super::super::{
    BorderParent, ChartFormatChildKind, ChartFormatParent, ExcelRuntime, MSO_ANCHOR_NONE,
    MSO_ANCHOR_TOP, MSO_ARROWHEAD_LENGTH_MEDIUM, MSO_ARROWHEAD_NONE, MSO_ARROWHEAD_WIDTH_MEDIUM,
    MSO_AUTO_SIZE_NONE, MSO_FALSE, MSO_LINE_SINGLE, MSO_LINE_SOLID, MSO_PICTURE_AUTOMATIC,
    MSO_SHAPE_MIXED, MSO_SOFT_EDGE_TYPE_NONE, MSO_TEXT_ORIENTATION_HORIZONTAL, MSO_TRUE, OmError,
    OmResult, OmValue, RuntimeObjectKind, WorkbookHandle, XL_COLOR_INDEX_AUTOMATIC, XL_CONTINUOUS,
    XL_CREATOR_CODE, XL_THIN,
};

impl ExcelRuntime {
    pub(crate) fn dispatch_get_chart_format(
        &mut self,
        workbook: WorkbookHandle,
        parent: ChartFormatParent,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "ChartFormat.{member} does not accept arguments"
            )));
        }
        let parent_object = self.chart_format_parent_object_kind(workbook, parent)?;
        match member {
            "Creator" => Ok(OmValue::Number(f64::from(XL_CREATOR_CODE))),
            "Application" => Ok(OmValue::Object(self.root_application())),
            "AutoShapeType" => Ok(OmValue::Number(f64::from(MSO_SHAPE_MIXED))),
            "Parent" => Ok(OmValue::Object(self.register_object(parent_object))),
            "Adjustments" => Ok(OmValue::Object(
                self.register_object(RuntimeObjectKind::Adjustments { workbook, parent }),
            )),
            _ => {
                if let Some(kind) = ChartFormatChildKind::from_chart_format_member(member) {
                    Ok(OmValue::Object(self.register_object(
                        RuntimeObjectKind::ChartFormatChild {
                            workbook,
                            parent,
                            kind,
                        },
                    )))
                } else {
                    Err(OmError::unsupported(format!(
                        "ChartFormat.{member} is not implemented"
                    )))
                }
            }
        }
    }

    pub(crate) fn dispatch_get_adjustments(
        &mut self,
        workbook: WorkbookHandle,
        parent: ChartFormatParent,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        if !args.is_empty() && member != "Item" {
            return Err(OmError::invalid_argument(format!(
                "Adjustments.{member} does not accept arguments"
            )));
        }
        self.chart_format_parent_object_kind(workbook, parent)?;
        match member {
            "Count" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Adjustments.Count does not accept arguments",
                    ));
                }
                Ok(OmValue::Number(0.0))
            }
            "Item" => self.dispatch_invoke_adjustments(workbook, parent, member, args),
            "Creator" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Adjustments.Creator does not accept arguments",
                    ));
                }
                Ok(OmValue::Number(f64::from(XL_CREATOR_CODE)))
            }
            "Application" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Adjustments.Application does not accept arguments",
                    ));
                }
                Ok(OmValue::Object(self.root_application()))
            }
            "Parent" => {
                if !args.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Adjustments.Parent does not accept arguments",
                    ));
                }
                Ok(OmValue::Object(self.register_object(
                    RuntimeObjectKind::ChartFormat { workbook, parent },
                )))
            }
            _ => Err(OmError::unsupported(format!(
                "Adjustments.{member} is not implemented"
            ))),
        }
    }

    pub(crate) fn dispatch_get_chart_format_child(
        &mut self,
        workbook: WorkbookHandle,
        parent: ChartFormatParent,
        kind: ChartFormatChildKind,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let surface = kind.surface_name();
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "{surface}.{member} does not accept arguments"
            )));
        }
        self.chart_format_parent_object_kind(workbook, parent)?;
        match member {
            "Creator" => Ok(OmValue::Number(f64::from(XL_CREATOR_CODE))),
            "Application" => Ok(OmValue::Object(self.root_application())),
            "Parent" => Ok(OmValue::Object(
                self.register_object(RuntimeObjectKind::ChartFormat { workbook, parent }),
            )),
            "Visible"
                if matches!(
                    kind,
                    ChartFormatChildKind::Fill | ChartFormatChildKind::Line
                ) =>
            {
                Ok(OmValue::Number(f64::from(MSO_TRUE)))
            }
            "Transparency"
                if matches!(
                    kind,
                    ChartFormatChildKind::Fill | ChartFormatChildKind::Line
                ) =>
            {
                Ok(OmValue::Number(0.0))
            }
            "BeginArrowheadLength" | "EndArrowheadLength"
                if matches!(kind, ChartFormatChildKind::Line) =>
            {
                Ok(OmValue::Number(f64::from(MSO_ARROWHEAD_LENGTH_MEDIUM)))
            }
            "BeginArrowheadStyle" | "EndArrowheadStyle"
                if matches!(kind, ChartFormatChildKind::Line) =>
            {
                Ok(OmValue::Number(f64::from(MSO_ARROWHEAD_NONE)))
            }
            "BeginArrowheadWidth" | "EndArrowheadWidth"
                if matches!(kind, ChartFormatChildKind::Line) =>
            {
                Ok(OmValue::Number(f64::from(MSO_ARROWHEAD_WIDTH_MEDIUM)))
            }
            "DashStyle" if matches!(kind, ChartFormatChildKind::Line) => {
                Ok(OmValue::Number(f64::from(MSO_LINE_SOLID)))
            }
            "InsetPen" if matches!(kind, ChartFormatChildKind::Line) => {
                Ok(OmValue::Number(f64::from(MSO_FALSE)))
            }
            "Style" if matches!(kind, ChartFormatChildKind::Line) => {
                Ok(OmValue::Number(f64::from(MSO_LINE_SINGLE)))
            }
            "Weight" if matches!(kind, ChartFormatChildKind::Line) => Ok(OmValue::Number(0.0)),
            "HasText" if matches!(kind, ChartFormatChildKind::TextFrame2) => {
                Ok(OmValue::Number(f64::from(MSO_FALSE)))
            }
            "AutoSize" if matches!(kind, ChartFormatChildKind::TextFrame2) => {
                Ok(OmValue::Number(f64::from(MSO_AUTO_SIZE_NONE)))
            }
            "HorizontalAnchor" if matches!(kind, ChartFormatChildKind::TextFrame2) => {
                Ok(OmValue::Number(f64::from(MSO_ANCHOR_NONE)))
            }
            "MarginBottom" | "MarginLeft" | "MarginRight" | "MarginTop"
                if matches!(kind, ChartFormatChildKind::TextFrame2) =>
            {
                Ok(OmValue::Number(0.0))
            }
            "NoTextRotation" | "WordWrap" if matches!(kind, ChartFormatChildKind::TextFrame2) => {
                Ok(OmValue::Number(f64::from(MSO_FALSE)))
            }
            "Orientation" if matches!(kind, ChartFormatChildKind::TextFrame2) => {
                Ok(OmValue::Number(f64::from(MSO_TEXT_ORIENTATION_HORIZONTAL)))
            }
            "VerticalAnchor" if matches!(kind, ChartFormatChildKind::TextFrame2) => {
                Ok(OmValue::Number(f64::from(MSO_ANCHOR_TOP)))
            }
            "Blur" | "OffsetX" | "OffsetY" | "Size"
                if matches!(kind, ChartFormatChildKind::Shadow) =>
            {
                Ok(OmValue::Number(0.0))
            }
            "Obscured" if matches!(kind, ChartFormatChildKind::Shadow) => {
                Ok(OmValue::Number(f64::from(MSO_FALSE)))
            }
            "Radius"
                if matches!(
                    kind,
                    ChartFormatChildKind::Glow | ChartFormatChildKind::SoftEdge
                ) =>
            {
                Ok(OmValue::Number(0.0))
            }
            "Transparency" if matches!(kind, ChartFormatChildKind::Glow) => {
                Ok(OmValue::Number(0.0))
            }
            "Visible" if matches!(kind, ChartFormatChildKind::Glow) => {
                Ok(OmValue::Number(f64::from(MSO_FALSE)))
            }
            "Type" if matches!(kind, ChartFormatChildKind::SoftEdge) => {
                Ok(OmValue::Number(f64::from(MSO_SOFT_EDGE_TYPE_NONE)))
            }
            "Visible" if matches!(kind, ChartFormatChildKind::Shadow) => {
                Ok(OmValue::Number(f64::from(MSO_FALSE)))
            }
            "Transparency" if matches!(kind, ChartFormatChildKind::Shadow) => {
                Ok(OmValue::Number(0.0))
            }
            "Visible" if matches!(kind, ChartFormatChildKind::ThreeD) => {
                Ok(OmValue::Number(f64::from(MSO_FALSE)))
            }
            "BevelBottomDepth" | "BevelBottomInset" | "BevelTopDepth" | "BevelTopInset"
            | "ContourWidth" | "Depth" | "FieldOfView" | "LightAngle" | "RotationX"
            | "RotationY" | "RotationZ" | "Z"
                if matches!(kind, ChartFormatChildKind::ThreeD) =>
            {
                Ok(OmValue::Number(0.0))
            }
            "Perspective" | "ProjectText" if matches!(kind, ChartFormatChildKind::ThreeD) => {
                Ok(OmValue::Number(f64::from(MSO_FALSE)))
            }
            "Brightness" | "Contrast" if matches!(kind, ChartFormatChildKind::PictureFormat) => {
                Ok(OmValue::Number(0.5))
            }
            "ColorType" if matches!(kind, ChartFormatChildKind::PictureFormat) => {
                Ok(OmValue::Number(f64::from(MSO_PICTURE_AUTOMATIC)))
            }
            "Crop" if matches!(kind, ChartFormatChildKind::PictureFormat) => Ok(OmValue::Object(
                self.register_object(RuntimeObjectKind::PictureCrop { workbook, parent }),
            )),
            "CropLeft" | "CropTop" | "CropRight" | "CropBottom"
                if matches!(kind, ChartFormatChildKind::PictureFormat) =>
            {
                Ok(OmValue::Number(0.0))
            }
            "TransparentBackground" if matches!(kind, ChartFormatChildKind::PictureFormat) => {
                Ok(OmValue::Number(f64::from(MSO_FALSE)))
            }
            "TransparencyColor" if matches!(kind, ChartFormatChildKind::PictureFormat) => {
                Ok(OmValue::Number(0.0))
            }
            _ => Err(OmError::unsupported(format!(
                "{surface}.{member} is not implemented"
            ))),
        }
    }

    pub(crate) fn dispatch_get_picture_crop(
        &mut self,
        workbook: WorkbookHandle,
        parent: ChartFormatParent,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "Crop.{member} does not accept arguments"
            )));
        }
        self.chart_format_parent_object_kind(workbook, parent)?;
        match member {
            "Creator" => Ok(OmValue::Number(f64::from(XL_CREATOR_CODE))),
            "Application" => Ok(OmValue::Object(self.root_application())),
            "Parent" => Ok(OmValue::Object(self.register_object(
                RuntimeObjectKind::ChartFormatChild {
                    workbook,
                    parent,
                    kind: ChartFormatChildKind::PictureFormat,
                },
            ))),
            "PictureHeight" | "PictureOffsetX" | "PictureOffsetY" | "PictureWidth"
            | "ShapeHeight" | "ShapeLeft" | "ShapeTop" | "ShapeWidth" => Ok(OmValue::Number(0.0)),
            _ => Err(OmError::unsupported(format!(
                "Crop.{member} is not implemented"
            ))),
        }
    }

    pub(crate) fn dispatch_get_border(
        &mut self,
        workbook: WorkbookHandle,
        parent: BorderParent,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        if !args.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "Border.{member} does not accept arguments"
            )));
        }
        let parent_object = self.border_parent_object_kind(workbook, parent)?;
        match member {
            "Application" => Ok(OmValue::Object(self.root_application())),
            "Color" => Ok(OmValue::Number(0.0)),
            "ColorIndex" => Ok(OmValue::Number(f64::from(XL_COLOR_INDEX_AUTOMATIC))),
            "Creator" => Ok(OmValue::Number(f64::from(XL_CREATOR_CODE))),
            "LineStyle" => Ok(OmValue::Number(f64::from(XL_CONTINUOUS))),
            "Parent" => Ok(OmValue::Object(self.register_object(parent_object))),
            "ThemeColor" => Ok(OmValue::Empty),
            "TintAndShade" => Ok(OmValue::Number(0.0)),
            "Weight" => Ok(OmValue::Number(f64::from(XL_THIN))),
            _ => Err(OmError::unsupported(format!(
                "Border.{member} is not implemented"
            ))),
        }
    }
}
