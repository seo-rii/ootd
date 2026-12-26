mod calc;
mod dispatch;
mod environment;
mod persistence;
mod recalculation;

pub use environment::{RuntimeClock, RuntimeDateOrder, RuntimeEnvironment, RuntimeLocale};
pub use recalculation::{
    CalculationCell, CalculationCellError, CalculationReport, IncrementalCalculationReport,
};

use calc::{
    FormulaArrayResult, FormulaEvaluator, convert_formula_a1_to_r1c1, convert_formula_r1c1_to_a1,
    expand_shared_formula_children, format_external_address_qualifier,
    format_formula_string_literal, format_rect_address_with_flags,
    format_rect_r1c1_address_with_flags, formula_cell_error_text, formula_sheet_address_qualifier,
    parse_rect_a1, render_range_text_value, shift_formula_a1_references,
    shift_formula_a1_references_wrapping, split_reference_union_text,
    worksheet_function_formula_name,
};
#[cfg(test)]
use calc::{
    formula_complex_from_text, formula_current_excel_serial, formula_date_serial_from_args,
};
use excel_model::{
    AxisModel, CellShiftDirection, ChartAxisCrosses, ChartAxisDisplayUnit, ChartAxisGroup,
    ChartAxisKind, ChartAxisScaleType, ChartAxisTimeUnit, ChartBarShape, ChartBuiltInDisplayUnit,
    ChartDataLabelPosition, ChartDataLabelsModel, ChartDataTableModel, ChartDisplayBlanksAs,
    ChartLayoutMode, ChartLayoutTarget, ChartLegendPosition, ChartManualLayout, ChartMarkerStyle,
    ChartModel, ChartObjectModel, ChartProtectionModel, ChartSheetBinding, ChartSizeRepresents,
    ChartSourceExpr, ChartSplitType, ChartText, ChartTickLabelPosition, ChartTickMark, ChartType,
    ChartView3DModel, DefinedNameTable, DrawingModel, DrawingObjectModel, LegendModel, SeriesModel,
    WorkbookState, WorksheetData, resolve_chart_source_reference_with_names,
};
use excel_xlsx::{
    ActiveContentSaveOutput, ChartSupportRelationshipBinding, LoadedXlsxWorkbook,
    PendingChartRelationshipGraph, PendingDrawingRelationshipGraph, PendingPackagePart,
    PendingPackageRelationship, PreparedXlsxSave, SheetDrawingSupportParts,
    WorkbookCalculationMode, WorkbookCalculationState, WorkbookIteration, WorksheetSupportParts,
    XlsxCodec, encode_chart_model_xml, materialize_state_only_chart_graphs,
};
use office_codegen::{OmFocusSurfaceRegistry, build_focus_surface_registry_from_json};
use office_common::{
    AbsoluteAnchor, ActiveContentPolicy, CellError, CellValue, ChartId, ChartObjectId,
    DefinedNameId, DrawingAnchor, DrawingId, DrawingObjectId, ExcelLimits, ExcelProfile,
    ExternalDataAccessReport, ExternalDataPolicy, FileFormat, FormulaSource, GetRangeValuesSpec,
    LoadOptions, NameScope, NameValidationMode, ObjectHandle, ObjectPlacement, OmArray, OmError,
    OmErrorCode, OmResult, OmValue, OpaquePart, OpenWorkbookSpec, PointEmu, RangeArea, RangeHandle,
    RangeRef, RangeSet, Rect, ReferenceTarget, SaveOptions, SaveWorkbookSpec, SetRangeValuesSpec,
    SheetId, SheetKind, SheetScope, SheetVisibility, SizeEmu, WorkbookHandle, WorkbookId,
    WorkbookModel, WorksheetHandle, WorksheetModel,
};
use office_idl::{AccessMode, SupportState};
use office_opc::{CompressionMethod, OpcPackage, OpcPart};
use quick_xml::escape::partial_escape;
use quick_xml::events::{BytesEnd, BytesStart, Event};
use quick_xml::{Reader, Writer};
use regex::RegexBuilder;
use std::cmp::Ordering;
use std::collections::{BTreeMap, BTreeSet};
use std::fs;
use std::io::{Cursor, Write};
use std::path::{Path, PathBuf};

const ROOT_APPLICATION_HANDLE_VALUE: u64 = 0;
const FIRST_DYNAMIC_OBJECT_HANDLE_VALUE: u64 = 1_000_000;
const APPLICATION_NAME: &str = "Microsoft Excel";
const APPLICATION_VERSION: &str = "16.0";
const XL_CREATOR_CODE: i32 = 1_480_803_660;
const EXCEL_MAX_ROW_INDEX: u32 = ExcelLimits::MAX_ROW_INDEX;
const EXCEL_MAX_COLUMN_INDEX: u32 = ExcelLimits::MAX_COLUMN_INDEX;
const XL_CALCULATION_AUTOMATIC: i32 = -4105;
const XL_CALCULATION_MANUAL: i32 = -4135;
const XL_CALCULATION_SEMIAUTOMATIC: i32 = 2;

fn workbook_calculation_mode_from_xl(value: i32) -> WorkbookCalculationMode {
    match value {
        XL_CALCULATION_MANUAL => WorkbookCalculationMode::Manual,
        XL_CALCULATION_SEMIAUTOMATIC => WorkbookCalculationMode::AutomaticExceptDataTables,
        _ => WorkbookCalculationMode::Automatic,
    }
}

fn xl_calculation_from_workbook_mode(mode: WorkbookCalculationMode) -> i32 {
    match mode {
        WorkbookCalculationMode::Automatic => XL_CALCULATION_AUTOMATIC,
        WorkbookCalculationMode::AutomaticExceptDataTables => XL_CALCULATION_SEMIAUTOMATIC,
        WorkbookCalculationMode::Manual => XL_CALCULATION_MANUAL,
    }
}

const XL_SHEET_VISIBLE: i32 = -1;
const XL_SHEET_HIDDEN: i32 = 0;
const XL_SHEET_VERY_HIDDEN: i32 = 2;
const XL_SHEET_TYPE_WORKSHEET: i32 = -4167;
const XL_SHEET_TYPE_CHART: i32 = -4109;
const XL_SHEET_TYPE_DIALOG_SHEET: i32 = -4116;
const XL_SHEET_TYPE_EXCEL4_MACRO_SHEET: i32 = 3;
const XL_SHEET_TYPE_EXCEL4_INTL_MACRO_SHEET: i32 = 4;
const XL_LOCATION_AS_NEW_SHEET: i32 = 1;
const XL_LOCATION_AS_OBJECT: i32 = 2;
const XL_LOCATION_AUTOMATIC: i32 = 3;
const XL_RADAR: i32 = -4151;
const XL_RADAR_MARKERS: i32 = 81;
const XL_RADAR_FILLED: i32 = 82;
const XL_DOUGHNUT: i32 = -4120;
const XL_3D_AREA: i32 = -4098;
const XL_3D_COLUMN: i32 = -4100;
const XL_3D_LINE: i32 = -4101;
const XL_3D_PIE: i32 = -4102;
const XL_AREA: i32 = 1;
const XL_LINE: i32 = 4;
const XL_LINE_STACKED: i32 = 63;
const XL_LINE_STACKED_100: i32 = 64;
const XL_LINE_MARKERS: i32 = 65;
const XL_LINE_MARKERS_STACKED: i32 = 66;
const XL_LINE_MARKERS_STACKED_100: i32 = 67;
const XL_PIE: i32 = 5;
const XL_PIE_OF_PIE: i32 = 68;
const XL_PIE_EXPLODED: i32 = 69;
const XL_3D_PIE_EXPLODED: i32 = 70;
const XL_BAR_OF_PIE: i32 = 71;
const XL_BUBBLE: i32 = 15;
const XL_BUBBLE_3D_EFFECT: i32 = 87;
const XL_STOCK_HLC: i32 = 88;
const XL_STOCK_OHLC: i32 = 89;
const XL_STOCK_VHLC: i32 = 90;
const XL_STOCK_VOHLC: i32 = 91;
const XL_AREA_STACKED: i32 = 76;
const XL_AREA_STACKED_100: i32 = 77;
const XL_COLUMN_CLUSTERED: i32 = 51;
const XL_COLUMN_STACKED: i32 = 52;
const XL_COLUMN_STACKED_100: i32 = 53;
const XL_3D_COLUMN_CLUSTERED: i32 = 54;
const XL_3D_COLUMN_STACKED: i32 = 55;
const XL_3D_COLUMN_STACKED_100: i32 = 56;
const XL_BAR_CLUSTERED: i32 = 57;
const XL_BAR_STACKED: i32 = 58;
const XL_BAR_STACKED_100: i32 = 59;
const XL_3D_BAR_CLUSTERED: i32 = 60;
const XL_3D_BAR_STACKED: i32 = 61;
const XL_3D_BAR_STACKED_100: i32 = 62;
const XL_3D_AREA_STACKED: i32 = 78;
const XL_3D_AREA_STACKED_100: i32 = 79;
const XL_DOUGHNUT_EXPLODED: i32 = 80;
const XL_SURFACE: i32 = 83;
const XL_SURFACE_WIREFRAME: i32 = 84;
const XL_SURFACE_TOP_VIEW: i32 = 85;
const XL_SURFACE_TOP_VIEW_WIREFRAME: i32 = 86;
const XL_CYLINDER_COL_CLUSTERED: i32 = 92;
const XL_CYLINDER_COL_STACKED: i32 = 93;
const XL_CYLINDER_COL_STACKED_100: i32 = 94;
const XL_CYLINDER_BAR_CLUSTERED: i32 = 95;
const XL_CYLINDER_BAR_STACKED: i32 = 96;
const XL_CYLINDER_BAR_STACKED_100: i32 = 97;
const XL_CYLINDER_COL: i32 = 98;
const XL_CONE_COL_CLUSTERED: i32 = 99;
const XL_CONE_COL_STACKED: i32 = 100;
const XL_CONE_COL_STACKED_100: i32 = 101;
const XL_CONE_BAR_CLUSTERED: i32 = 102;
const XL_CONE_BAR_STACKED: i32 = 103;
const XL_CONE_BAR_STACKED_100: i32 = 104;
const XL_CONE_COL: i32 = 105;
const XL_PYRAMID_COL_CLUSTERED: i32 = 106;
const XL_PYRAMID_COL_STACKED: i32 = 107;
const XL_PYRAMID_COL_STACKED_100: i32 = 108;
const XL_PYRAMID_BAR_CLUSTERED: i32 = 109;
const XL_PYRAMID_BAR_STACKED: i32 = 110;
const XL_PYRAMID_BAR_STACKED_100: i32 = 111;
const XL_PYRAMID_COL: i32 = 112;
const XL_XY_SCATTER: i32 = -4169;
const XL_XY_SCATTER_SMOOTH: i32 = 72;
const XL_XY_SCATTER_SMOOTH_NO_MARKERS: i32 = 73;
const XL_XY_SCATTER_LINES: i32 = 74;
const XL_XY_SCATTER_LINES_NO_MARKERS: i32 = 75;
const XL_CATEGORY: i32 = 1;
const XL_VALUE: i32 = 2;
const XL_SERIES_AXIS: i32 = 3;
const XL_PRIMARY: u32 = 1;
const XL_SECONDARY: u32 = 2;
const XL_PLOT_BY_ROWS: i32 = 1;
const XL_PLOT_BY_COLUMNS: i32 = 2;
const XL_BOX: i32 = 0;
const XL_PYRAMID_TO_POINT: i32 = 1;
const XL_PYRAMID_TO_MAX: i32 = 2;
const XL_CYLINDER: i32 = 3;
const XL_CONE_TO_POINT: i32 = 4;
const XL_CONE_TO_MAX: i32 = 5;
const XL_MARKER_STYLE_AUTOMATIC: i32 = -4105;
const XL_MARKER_STYLE_CIRCLE: i32 = 8;
const XL_MARKER_STYLE_DASH: i32 = -4115;
const XL_MARKER_STYLE_DIAMOND: i32 = 2;
const XL_MARKER_STYLE_DOT: i32 = -4118;
const XL_MARKER_STYLE_NONE: i32 = -4142;
const XL_MARKER_STYLE_PICTURE: i32 = -4147;
const XL_MARKER_STYLE_PLUS: i32 = 9;
const XL_MARKER_STYLE_SQUARE: i32 = 1;
const XL_MARKER_STYLE_STAR: i32 = 5;
const XL_MARKER_STYLE_TRIANGLE: i32 = 3;
const XL_MARKER_STYLE_X: i32 = -4168;
const XL_NOT_PLOTTED: i32 = 1;
const XL_ZERO: i32 = 2;
const XL_INTERPOLATED: i32 = 3;
const XL_SIZE_IS_AREA: i32 = 1;
const XL_SIZE_IS_WIDTH: i32 = 2;
const XL_SPLIT_BY_POSITION: i32 = 1;
const XL_SPLIT_BY_VALUE: i32 = 2;
const XL_SPLIT_BY_PERCENT_VALUE: i32 = 3;
const XL_SPLIT_BY_CUSTOM_SPLIT: i32 = 4;
const XL_LEGEND_POSITION_BOTTOM: i32 = -4107;
const XL_LEGEND_POSITION_CORNER: i32 = 2;
const XL_LEGEND_POSITION_CUSTOM: i32 = -4161;
const XL_LEGEND_POSITION_LEFT: i32 = -4131;
const XL_LEGEND_POSITION_RIGHT: i32 = -4152;
const XL_LEGEND_POSITION_TOP: i32 = -4160;
const XL_TICK_MARK_CROSS: i32 = 4;
const XL_TICK_MARK_INSIDE: i32 = 2;
const XL_TICK_MARK_NONE: i32 = -4142;
const XL_TICK_MARK_OUTSIDE: i32 = 3;
const XL_TICK_LABEL_POSITION_HIGH: i32 = -4127;
const XL_TICK_LABEL_POSITION_LOW: i32 = -4134;
const XL_TICK_LABEL_POSITION_NEXT_TO_AXIS: i32 = 4;
const XL_TICK_LABEL_POSITION_NONE: i32 = -4142;
const XL_TICK_LABEL_ORIENTATION_AUTOMATIC: i32 = -4105;
const XL_ORIENTATION_HORIZONTAL: i32 = -4128;
const XL_COLOR_INDEX_AUTOMATIC: i32 = -4105;
const XL_CONTINUOUS: i32 = 1;
const XL_THIN: i32 = 2;
const XL_READING_ORDER_CONTEXT: i32 = -5002;
const XL_LABEL_POSITION_ABOVE: i32 = 0;
const XL_LABEL_POSITION_BELOW: i32 = 1;
const XL_LABEL_POSITION_BEST_FIT: i32 = 5;
const XL_LABEL_POSITION_CENTER: i32 = -4108;
const XL_LABEL_POSITION_CUSTOM: i32 = 7;
const XL_LABEL_POSITION_INSIDE_BASE: i32 = 4;
const XL_LABEL_POSITION_INSIDE_END: i32 = 3;
const XL_LABEL_POSITION_LEFT: i32 = -4131;
const XL_LABEL_POSITION_MIXED: i32 = 6;
const XL_LABEL_POSITION_OUTSIDE_END: i32 = 2;
const XL_LABEL_POSITION_RIGHT: i32 = -4152;
const XL_DATA_LABELS_SHOW_NONE: i32 = -4142;
const XL_DATA_LABELS_SHOW_VALUE: i32 = 2;
const XL_DATA_LABELS_SHOW_PERCENT: i32 = 3;
const XL_DATA_LABELS_SHOW_LABEL: i32 = 4;
const XL_DATA_LABELS_SHOW_LABEL_AND_PERCENT: i32 = 5;
const XL_DATA_LABELS_SHOW_BUBBLE_SIZES: i32 = 6;
const XL_AXIS_CROSSES_AUTOMATIC: i32 = -4105;
const XL_AXIS_CROSSES_CUSTOM: i32 = -4114;
const XL_AXIS_CROSSES_MAXIMUM: i32 = 2;
const XL_AXIS_CROSSES_MINIMUM: i32 = 4;
const XL_SCALE_LINEAR: i32 = -4132;
const XL_SCALE_LOGARITHMIC: i32 = -4133;
const XL_AUTOMATIC_SCALE: i32 = -4105;
const XL_CATEGORY_SCALE: i32 = 2;
const XL_TIME_SCALE: i32 = 3;
const XL_DISPLAY_UNIT_CUSTOM: i32 = -4114;
const XL_DISPLAY_UNIT_NONE: i32 = -4142;
const XL_HUNDREDS: i32 = -2;
const XL_THOUSANDS: i32 = -3;
const XL_TEN_THOUSANDS: i32 = -4;
const XL_HUNDRED_THOUSANDS: i32 = -5;
const XL_MILLIONS: i32 = -6;
const XL_TEN_MILLIONS: i32 = -7;
const XL_HUNDRED_MILLIONS: i32 = -8;
const XL_THOUSAND_MILLIONS: i32 = -9;
const XL_MILLION_MILLIONS: i32 = -10;
const XL_DAYS: i32 = 0;
const XL_MONTHS: i32 = 1;
const XL_YEARS: i32 = 2;
const XL_MOVE_AND_SIZE: i32 = 1;
const XL_MOVE: i32 = 2;
const XL_FREE_FLOATING: i32 = 3;
const XL_WBA_TEMPLATE_WORKSHEET: i32 = -4167;
const XL_WBA_TEMPLATE_CHART: i32 = -4109;
const XL_WBA_TEMPLATE_EXCEL4_MACRO_SHEET: i32 = 3;
const XL_WBA_TEMPLATE_EXCEL4_INTL_MACRO_SHEET: i32 = 4;
const XL_OPEN_XML_WORKBOOK: i32 = 51;
const XL_OPEN_XML_WORKBOOK_MACRO_ENABLED: i32 = 52;
const XL_OPEN_XML_TEMPLATE_MACRO_ENABLED: i32 = 53;
const XL_OPEN_XML_TEMPLATE: i32 = 54;
const XL_OPEN_XML_STRICT_WORKBOOK: i32 = 61;
const XL_A1: i32 = 1;
const XL_R1C1: i32 = -4150;
const XL_DOWN: i32 = -4121;
const XL_TO_LEFT: i32 = -4159;
const XL_TO_RIGHT: i32 = -4161;
const XL_UP: i32 = -4162;
const XL_SHIFT_DOWN: i32 = -4121;
const XL_SHIFT_TO_LEFT: i32 = -4159;
const XL_SHIFT_TO_RIGHT: i32 = -4161;
const XL_SHIFT_UP: i32 = -4162;
const XL_COPY: i32 = 1;
const XL_CUT: i32 = 2;
const XL_SCREEN: i32 = 1;
const XL_PRINTER: i32 = 2;
const XL_PICTURE: i32 = -4147;
const XL_BITMAP: i32 = 2;
const XL_TYPE_PDF: i32 = 0;
const XL_TYPE_XPS: i32 = 1;
const XL_QUALITY_STANDARD: i32 = 0;
const XL_QUALITY_MINIMUM: i32 = 1;
const MSO_ELEMENT_CHART_TITLE_NONE: i32 = 0;
const MSO_ELEMENT_CHART_TITLE_CENTERED_OVERLAY: i32 = 1;
const MSO_ELEMENT_CHART_TITLE_ABOVE_CHART: i32 = 2;
const MSO_ELEMENT_ERROR_BAR_NONE: i32 = 700;
const MSO_ELEMENT_ERROR_BAR_STANDARD_ERROR: i32 = 701;
const MSO_ELEMENT_ERROR_BAR_PERCENTAGE: i32 = 702;
const MSO_ELEMENT_ERROR_BAR_STANDARD_DEVIATION: i32 = 703;
const MSO_ELEMENT_DATA_LABEL_NONE: i32 = 200;
const MSO_ELEMENT_DATA_LABEL_SHOW: i32 = 201;
const MSO_ELEMENT_DATA_LABEL_CENTER: i32 = 202;
const MSO_ELEMENT_DATA_LABEL_INSIDE_END: i32 = 203;
const MSO_ELEMENT_DATA_LABEL_INSIDE_BASE: i32 = 204;
const MSO_ELEMENT_DATA_LABEL_OUTSIDE_END: i32 = 205;
const MSO_ELEMENT_DATA_LABEL_LEFT: i32 = 206;
const MSO_ELEMENT_DATA_LABEL_RIGHT: i32 = 207;
const MSO_ELEMENT_DATA_LABEL_TOP: i32 = 208;
const MSO_ELEMENT_DATA_LABEL_BOTTOM: i32 = 209;
const MSO_ELEMENT_DATA_LABEL_BEST_FIT: i32 = 210;
const MSO_ELEMENT_DATA_LABEL_CALLOUT: i32 = 211;
const MSO_ELEMENT_LEGEND_NONE: i32 = 100;
const MSO_ELEMENT_LEGEND_RIGHT: i32 = 101;
const MSO_ELEMENT_LEGEND_TOP: i32 = 102;
const MSO_ELEMENT_LEGEND_LEFT: i32 = 103;
const MSO_ELEMENT_LEGEND_BOTTOM: i32 = 104;
const MSO_ELEMENT_LEGEND_RIGHT_OVERLAY: i32 = 105;
const MSO_ELEMENT_LEGEND_LEFT_OVERLAY: i32 = 106;
const MSO_ELEMENT_DATA_TABLE_NONE: i32 = 500;
const MSO_ELEMENT_DATA_TABLE_SHOW: i32 = 501;
const MSO_ELEMENT_DATA_TABLE_WITH_LEGEND_KEYS: i32 = 502;
const MSO_ELEMENT_TRENDLINE_NONE: i32 = 600;
const MSO_ELEMENT_TRENDLINE_ADD_LINEAR: i32 = 601;
const MSO_ELEMENT_TRENDLINE_ADD_EXPONENTIAL: i32 = 602;
const MSO_ELEMENT_TRENDLINE_ADD_LINEAR_FORECAST: i32 = 603;
const MSO_ELEMENT_TRENDLINE_ADD_TWO_PERIOD_MOVING_AVERAGE: i32 = 604;
const MSO_ELEMENT_LINE_NONE: i32 = 800;
const MSO_ELEMENT_LINE_DROP_LINE: i32 = 801;
const MSO_ELEMENT_LINE_HI_LO_LINE: i32 = 802;
const MSO_ELEMENT_LINE_SERIES_LINE: i32 = 803;
const MSO_ELEMENT_LINE_DROP_HI_LO_LINE: i32 = 804;
const MSO_ELEMENT_UP_DOWN_BARS_NONE: i32 = 900;
const MSO_ELEMENT_UP_DOWN_BARS_SHOW: i32 = 901;
const MSO_ELEMENT_PLOT_AREA_NONE: i32 = 1000;
const MSO_ELEMENT_PLOT_AREA_SHOW: i32 = 1001;
const MSO_ELEMENT_CHART_WALL_NONE: i32 = 1100;
const MSO_ELEMENT_CHART_WALL_SHOW: i32 = 1101;
const MSO_ELEMENT_CHART_FLOOR_NONE: i32 = 1200;
const MSO_ELEMENT_CHART_FLOOR_SHOW: i32 = 1201;
const MSO_ELEMENT_PRIMARY_VALUE_GRIDLINES_NONE: i32 = 328;
const MSO_ELEMENT_PRIMARY_VALUE_GRIDLINES_MINOR: i32 = 329;
const MSO_ELEMENT_PRIMARY_VALUE_GRIDLINES_MAJOR: i32 = 330;
const MSO_ELEMENT_PRIMARY_VALUE_GRIDLINES_MINOR_MAJOR: i32 = 331;
const MSO_ELEMENT_PRIMARY_CATEGORY_GRIDLINES_NONE: i32 = 332;
const MSO_ELEMENT_PRIMARY_CATEGORY_GRIDLINES_MINOR: i32 = 333;
const MSO_ELEMENT_PRIMARY_CATEGORY_GRIDLINES_MAJOR: i32 = 334;
const MSO_ELEMENT_PRIMARY_CATEGORY_GRIDLINES_MINOR_MAJOR: i32 = 335;
const MSO_ELEMENT_SECONDARY_VALUE_GRIDLINES_NONE: i32 = 336;
const MSO_ELEMENT_SECONDARY_VALUE_GRIDLINES_MINOR: i32 = 337;
const MSO_ELEMENT_SECONDARY_VALUE_GRIDLINES_MAJOR: i32 = 338;
const MSO_ELEMENT_SECONDARY_VALUE_GRIDLINES_MINOR_MAJOR: i32 = 339;
const MSO_ELEMENT_SECONDARY_CATEGORY_GRIDLINES_NONE: i32 = 340;
const MSO_ELEMENT_SECONDARY_CATEGORY_GRIDLINES_MINOR: i32 = 341;
const MSO_ELEMENT_SECONDARY_CATEGORY_GRIDLINES_MAJOR: i32 = 342;
const MSO_ELEMENT_SECONDARY_CATEGORY_GRIDLINES_MINOR_MAJOR: i32 = 343;
const MSO_ELEMENT_SERIES_AXIS_GRIDLINES_NONE: i32 = 344;
const MSO_ELEMENT_SERIES_AXIS_GRIDLINES_MINOR: i32 = 345;
const MSO_ELEMENT_SERIES_AXIS_GRIDLINES_MAJOR: i32 = 346;
const MSO_ELEMENT_SERIES_AXIS_GRIDLINES_MINOR_MAJOR: i32 = 347;
const MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_NONE: i32 = 348;
const MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_SHOW: i32 = 349;
const MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_WITHOUT_LABELS: i32 = 350;
const MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_REVERSE: i32 = 351;
const MSO_ELEMENT_PRIMARY_VALUE_AXIS_NONE: i32 = 352;
const MSO_ELEMENT_PRIMARY_VALUE_AXIS_SHOW: i32 = 353;
const MSO_ELEMENT_PRIMARY_VALUE_AXIS_THOUSANDS: i32 = 354;
const MSO_ELEMENT_PRIMARY_VALUE_AXIS_MILLIONS: i32 = 355;
const MSO_ELEMENT_PRIMARY_VALUE_AXIS_BILLIONS: i32 = 356;
const MSO_ELEMENT_PRIMARY_VALUE_AXIS_LOG_SCALE: i32 = 357;
const MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_NONE: i32 = 358;
const MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_SHOW: i32 = 359;
const MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_WITHOUT_LABELS: i32 = 360;
const MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_REVERSE: i32 = 361;
const MSO_ELEMENT_SECONDARY_VALUE_AXIS_NONE: i32 = 362;
const MSO_ELEMENT_SECONDARY_VALUE_AXIS_SHOW: i32 = 363;
const MSO_ELEMENT_SECONDARY_VALUE_AXIS_THOUSANDS: i32 = 364;
const MSO_ELEMENT_SECONDARY_VALUE_AXIS_MILLIONS: i32 = 365;
const MSO_ELEMENT_SECONDARY_VALUE_AXIS_BILLIONS: i32 = 366;
const MSO_ELEMENT_SECONDARY_VALUE_AXIS_LOG_SCALE: i32 = 367;
const MSO_ELEMENT_SERIES_AXIS_NONE: i32 = 368;
const MSO_ELEMENT_SERIES_AXIS_SHOW: i32 = 369;
const MSO_ELEMENT_SERIES_AXIS_WITHOUT_LABELING: i32 = 370;
const MSO_ELEMENT_SERIES_AXIS_REVERSE: i32 = 371;
const MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_THOUSANDS: i32 = 372;
const MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_MILLIONS: i32 = 373;
const MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_BILLIONS: i32 = 374;
const MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_LOG_SCALE: i32 = 375;
const MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_THOUSANDS: i32 = 376;
const MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_MILLIONS: i32 = 377;
const MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_BILLIONS: i32 = 378;
const MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_LOG_SCALE: i32 = 379;
const MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_NONE: i32 = 300;
const MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_ADJACENT_TO_AXIS: i32 = 301;
const MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_BELOW_AXIS: i32 = 302;
const MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_ROTATED: i32 = 303;
const MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_VERTICAL: i32 = 304;
const MSO_ELEMENT_PRIMARY_CATEGORY_AXIS_TITLE_HORIZONTAL: i32 = 305;
const MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_NONE: i32 = 306;
const MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_ADJACENT_TO_AXIS: i32 = 307;
const MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_BELOW_AXIS: i32 = 308;
const MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_ROTATED: i32 = 309;
const MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_VERTICAL: i32 = 310;
const MSO_ELEMENT_PRIMARY_VALUE_AXIS_TITLE_HORIZONTAL: i32 = 311;
const MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_NONE: i32 = 312;
const MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_ADJACENT_TO_AXIS: i32 = 313;
const MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_BELOW_AXIS: i32 = 314;
const MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_ROTATED: i32 = 315;
const MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_VERTICAL: i32 = 316;
const MSO_ELEMENT_SECONDARY_CATEGORY_AXIS_TITLE_HORIZONTAL: i32 = 317;
const MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_NONE: i32 = 318;
const MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_ADJACENT_TO_AXIS: i32 = 319;
const MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_BELOW_AXIS: i32 = 320;
const MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_ROTATED: i32 = 321;
const MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_VERTICAL: i32 = 322;
const MSO_ELEMENT_SECONDARY_VALUE_AXIS_TITLE_HORIZONTAL: i32 = 323;
const MSO_ELEMENT_SERIES_AXIS_TITLE_NONE: i32 = 324;
const MSO_ELEMENT_SERIES_AXIS_TITLE_ROTATED: i32 = 325;
const MSO_ELEMENT_SERIES_AXIS_TITLE_VERTICAL: i32 = 326;
const MSO_ELEMENT_SERIES_AXIS_TITLE_HORIZONTAL: i32 = 327;
const MSO_SHAPE_MIXED: i32 = -2;
const MSO_SHAPE_CHART: i32 = 3;
const MSO_BRING_TO_FRONT: i32 = 0;
const MSO_SEND_TO_BACK: i32 = 1;
const MSO_BRING_FORWARD: i32 = 2;
const MSO_SEND_BACKWARD: i32 = 3;
const MSO_BRING_IN_FRONT_OF_TEXT: i32 = 4;
const MSO_SEND_BEHIND_TEXT: i32 = 5;
const MSO_FLIP_HORIZONTAL: i32 = 0;
const MSO_FLIP_VERTICAL: i32 = 1;
const MSO_FALSE: i32 = 0;
const MSO_TRUE: i32 = -1;
const MSO_PICTURE_AUTOMATIC: i32 = 1;
const MSO_AUTO_SIZE_NONE: i32 = 0;
const MSO_ANCHOR_NONE: i32 = 1;
const MSO_ANCHOR_TOP: i32 = 1;
const MSO_ARROWHEAD_LENGTH_MEDIUM: i32 = 2;
const MSO_ARROWHEAD_NONE: i32 = 1;
const MSO_ARROWHEAD_WIDTH_MEDIUM: i32 = 2;
const MSO_LINE_SINGLE: i32 = 1;
const MSO_LINE_SOLID: i32 = 1;
const MSO_SOFT_EDGE_TYPE_NONE: i32 = 0;
const MSO_TEXT_ORIENTATION_HORIZONTAL: i32 = 1;
const MSO_SCALE_FROM_TOP_LEFT: i32 = 0;
const MSO_SCALE_FROM_MIDDLE: i32 = 1;
const MSO_SCALE_FROM_BOTTOM_RIGHT: i32 = 2;
const XL_PASTE_ALL: i32 = -4104;
const XL_PASTE_COMMENTS: i32 = -4144;
const XL_PASTE_FORMATS: i32 = -4122;
const XL_PASTE_FORMULAS: i32 = -4123;
const XL_PASTE_VALIDATION: i32 = 6;
const XL_PASTE_ALL_EXCEPT_BORDERS: i32 = 7;
const XL_PASTE_COLUMN_WIDTHS: i32 = 8;
const XL_PASTE_FORMULAS_AND_NUMBER_FORMATS: i32 = 11;
const XL_PASTE_VALUES: i32 = -4163;
const XL_PASTE_VALUES_AND_NUMBER_FORMATS: i32 = 12;
const XL_PASTE_ALL_USING_SOURCE_THEME: i32 = 13;
const XL_PASTE_ALL_MERGING_CONDITIONAL_FORMATS: i32 = 14;
const XL_PASTE_SPECIAL_OPERATION_NONE: i32 = -4142;
const XL_PASTE_SPECIAL_OPERATION_ADD: i32 = 2;
const XL_PASTE_SPECIAL_OPERATION_SUBTRACT: i32 = 3;
const XL_PASTE_SPECIAL_OPERATION_MULTIPLY: i32 = 4;
const XL_PASTE_SPECIAL_OPERATION_DIVIDE: i32 = 5;
const XL_FIND_LOOK_IN_FORMULAS: i32 = -4123;
const XL_FIND_LOOK_IN_VALUES: i32 = -4163;
const XL_LOOK_AT_WHOLE: i32 = 1;
const XL_LOOK_AT_PART: i32 = 2;
const XL_SEARCH_BY_ROWS: i32 = 1;
const XL_SEARCH_BY_COLUMNS: i32 = 2;
const XL_SEARCH_NEXT: i32 = 1;
const XL_SEARCH_PREVIOUS: i32 = 2;
const XL_SORT_ASCENDING: i32 = 1;
const XL_SORT_DESCENDING: i32 = 2;
const XL_SORT_VALUES: i32 = 1;
const XL_SORT_LABELS: i32 = 2;
const XL_SORT_COLUMNS: i32 = 1;
const XL_SORT_ROWS: i32 = 2;
const XL_YES: i32 = 1;
const XL_NO: i32 = 2;
const XL_GUESS: i32 = 0;
const XL_PINYIN: i32 = 1;
const XL_STROKE: i32 = 2;
const XL_SORT_NORMAL: i32 = 0;
const XL_SORT_TEXT_AS_NUMBERS: i32 = 1;
const XL_COUNTRY_CODE: i32 = 1;
const XL_COUNTRY_SETTING: i32 = 2;
const XL_DECIMAL_SEPARATOR: i32 = 3;
const XL_THOUSANDS_SEPARATOR: i32 = 4;
const XL_LIST_SEPARATOR: i32 = 5;
const XL_UPPER_CASE_ROW_LETTER: i32 = 6;
const XL_UPPER_CASE_COLUMN_LETTER: i32 = 7;
const XL_LOWER_CASE_ROW_LETTER: i32 = 8;
const XL_LOWER_CASE_COLUMN_LETTER: i32 = 9;
const XL_LEFT_BRACKET: i32 = 10;
const XL_RIGHT_BRACKET: i32 = 11;
const XL_LEFT_BRACE: i32 = 12;
const XL_RIGHT_BRACE: i32 = 13;
const XL_COLUMN_SEPARATOR: i32 = 14;
const XL_ROW_SEPARATOR: i32 = 15;
const XL_ALTERNATE_ARRAY_SEPARATOR: i32 = 16;
const XL_DATE_SEPARATOR: i32 = 17;
const XL_TIME_SEPARATOR: i32 = 18;
const XL_YEAR_CODE: i32 = 19;
const XL_MONTH_CODE: i32 = 20;
const XL_DAY_CODE: i32 = 21;
const XL_HOUR_CODE: i32 = 22;
const XL_MINUTE_CODE: i32 = 23;
const XL_SECOND_CODE: i32 = 24;
const XL_CURRENCY_CODE: i32 = 25;
const XL_GENERAL_FORMAT_NAME: i32 = 26;
const XL_CURRENCY_DIGITS: i32 = 27;
const XL_CURRENCY_NEGATIVE: i32 = 28;
const XL_NONCURRENCY_DIGITS: i32 = 29;
const XL_MONTH_NAME_CHARS: i32 = 30;
const XL_WEEKDAY_NAME_CHARS: i32 = 31;
const XL_DATE_ORDER: i32 = 32;
const XL_24_HOUR_CLOCK: i32 = 33;
const XL_NON_ENGLISH_FUNCTIONS: i32 = 34;
const XL_METRIC: i32 = 35;
const XL_CURRENCY_SPACE_BEFORE: i32 = 36;
const XL_CURRENCY_BEFORE: i32 = 37;
const XL_CURRENCY_MINUS_SIGN: i32 = 38;
const XL_CURRENCY_TRAILING_ZEROS: i32 = 39;
const XL_CURRENCY_LEADING_ZEROS: i32 = 40;
const XL_MONTH_LEADING_ZERO: i32 = 41;
const XL_DAY_LEADING_ZERO: i32 = 42;
const XL_4_DIGIT_YEARS: i32 = 43;
const XL_MDY: i32 = 44;
const XL_TIME_LEADING_ZERO: i32 = 45;
const CONTENT_TYPES_PART_NAME: &str = "[Content_Types].xml";
const WORKBOOK_PART_NAME: &str = "xl/workbook.xml";
const WORKBOOK_RELS_PART_NAME: &str = "xl/_rels/workbook.xml.rels";
const SHARED_STRINGS_PART_NAME: &str = "xl/sharedStrings.xml";
const WORKBOOK_XLSX_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const WORKBOOK_XLSM_CONTENT_TYPE: &str = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
const WORKBOOK_XLTX_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml";
const WORKBOOK_XLTM_CONTENT_TYPE: &str = "application/vnd.ms-excel.template.macroEnabled.main+xml";
const WORKSHEET_PART_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const SHARED_STRINGS_PART_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";
const CHARTSHEET_PART_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml";
const DIALOGSHEET_PART_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml";
const MACROSHEET_PART_CONTENT_TYPE: &str = "application/vnd.ms-excel.macrosheet+xml";
const DRAWING_PART_CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
const CHART_PART_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const WORKSHEET_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
const CHARTSHEET_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet";
const DIALOGSHEET_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/dialogsheet";
const MACROSHEET_RELATIONSHIP_TYPE: &str =
    "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet";
const DRAWING_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
const CHART_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
const CHART_COLOR_STYLE_RELATIONSHIP_TYPE: &str =
    "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle";
const VBA_PROJECT_PART_NAME: &str = "xl/vbaProject.bin";

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum RuntimeSheetTemplate {
    Worksheet,
    Chart,
    DialogSheet,
    Excel4MacroSheet,
    Excel4IntlMacroSheet,
}

impl RuntimeSheetTemplate {
    fn from_xl_wba_template(value: f64) -> Option<Self> {
        if value == f64::from(XL_WBA_TEMPLATE_WORKSHEET) {
            Some(Self::Worksheet)
        } else if value == f64::from(XL_WBA_TEMPLATE_CHART) {
            Some(Self::Chart)
        } else if value == f64::from(XL_WBA_TEMPLATE_EXCEL4_MACRO_SHEET) {
            Some(Self::Excel4MacroSheet)
        } else if value == f64::from(XL_WBA_TEMPLATE_EXCEL4_INTL_MACRO_SHEET) {
            Some(Self::Excel4IntlMacroSheet)
        } else {
            None
        }
    }

    fn from_xl_sheet_type(value: f64) -> Option<Self> {
        if value == f64::from(XL_SHEET_TYPE_WORKSHEET) {
            Some(Self::Worksheet)
        } else if value == f64::from(XL_SHEET_TYPE_CHART) {
            Some(Self::Chart)
        } else if value == f64::from(XL_SHEET_TYPE_DIALOG_SHEET) {
            Some(Self::DialogSheet)
        } else if value == f64::from(XL_SHEET_TYPE_EXCEL4_MACRO_SHEET) {
            Some(Self::Excel4MacroSheet)
        } else if value == f64::from(XL_SHEET_TYPE_EXCEL4_INTL_MACRO_SHEET) {
            Some(Self::Excel4IntlMacroSheet)
        } else {
            None
        }
    }

    fn worksheet_name_prefix(self) -> &'static str {
        match self {
            Self::Worksheet => "Sheet",
            Self::Chart => "Chart",
            Self::DialogSheet => "Dialog",
            Self::Excel4MacroSheet => "Macro",
            Self::Excel4IntlMacroSheet => "IntlMacro",
        }
    }

    fn sheet_kind(self) -> SheetKind {
        match self {
            Self::Worksheet => SheetKind::Worksheet,
            Self::Chart => SheetKind::ChartSheet,
            Self::DialogSheet => SheetKind::DialogSheet,
            Self::Excel4MacroSheet | Self::Excel4IntlMacroSheet => SheetKind::MacroSheet,
        }
    }
}

const COMMENTS_PART_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
const VML_DRAWING_CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.vmlDrawing";
const RELATIONSHIPS_PART_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-package.relationships+xml";
const PINNED_OM_TEMPLATE_JSON: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../specs/pinned/office_idl_excel_om.template.json"
));
#[cfg(test)]
/// The formula implementation from the function-name helpers through the reference-text boundary,
/// in the order the parser-coverage test scans it.
const FORMULA_IMPLEMENTATION_SOURCE: &str = concat!(
    include_str!("calc/text.rs"),
    include_str!("calc/engineering.rs"),
    include_str!("calc/matrix.rs"),
    include_str!("calc/financial.rs"),
    include_str!("calc/date_time.rs"),
    include_str!("calc/context.rs"),
    include_str!("calc/lookup.rs"),
    include_str!("calc/aggregate_functions.rs"),
    include_str!("calc/evaluator.rs"),
    include_str!("calc/mod.rs"),
    include_str!("calc/parser_text.rs"),
    include_str!("calc/parser_lookup.rs"),
    include_str!("calc/parser_statistics.rs"),
    include_str!("calc/parser_logic.rs"),
    include_str!("calc/parser_financial.rs"),
    include_str!("calc/parser_math.rs"),
    include_str!("calc/parser_date_time.rs"),
    include_str!("calc/reference_text.rs"),
);

/// Purpose-specific dirty state for one open workbook.
///
/// Prompt state is intentionally independent from the state that must be serialized. In
/// particular, assigning `Workbook.Saved = true` clears only `prompt_dirty`.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct WorkbookDirtyDomains {
    pub prompt_dirty: bool,
    pub semantic_dirty: bool,
    pub serialization_dirty: bool,
    pub formula_cache_dirty: bool,
    pub package_graph_dirty: bool,
    pub external_refresh_dirty: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct RuntimeCalculationSnapshot {
    input_digest: [u8; 32],
    state: WorkbookCalculationState,
}

#[derive(Debug, Clone)]
struct RuntimeWorkbook {
    loaded: LoadedXlsxWorkbook,
    external_data_policy: ExternalDataPolicy,
    chart_support_part_sources: BTreeMap<ChartId, Vec<RuntimeChartSupportPartSource>>,
    read_only: bool,
    source_path: Option<PathBuf>,
    prompt_dirty: bool,
    semantic_dirty: bool,
    formula_cache_dirty: bool,
    package_graph_dirty: bool,
    external_refresh_dirty: bool,
    calculation_snapshot: Option<RuntimeCalculationSnapshot>,
    incremental_index: Option<std::sync::Arc<recalculation::IncrementalIndex>>,
}

#[derive(Debug)]
struct RuntimeWorkbookMutationSnapshot {
    target_handle_value: u64,
    original_target: RuntimeWorkbook,
    workbook_handles: BTreeSet<u64>,
    objects: BTreeMap<u64, RuntimeObjectKind>,
    stale_objects: BTreeSet<u64>,
    next_handle: u64,
    next_object_handle: u64,
    next_created_workbook_index: u64,
    active_workbook: Option<WorkbookHandle>,
    active_chart: Option<(WorkbookHandle, ChartId, Option<ChartObjectsParent>)>,
    selection: Option<RuntimeSelection>,
    selection_range: Option<RangeSet>,
    last_goto_selection: Option<RuntimeSelection>,
    last_goto_range: Option<(WorkbookHandle, RangeSet)>,
    find_state: Option<RuntimeFindState>,
    cut_copy_mode: Option<i32>,
    clipboard: Option<RuntimeClipboard>,
}

impl RuntimeWorkbook {
    fn saved_for_prompt(&self) -> bool {
        !self.prompt_dirty
    }

    fn set_saved_for_prompt(&mut self, saved: bool) {
        self.prompt_dirty = !saved;
    }

    fn mark_semantic_dirty(&mut self) {
        self.prompt_dirty = true;
        self.semantic_dirty = true;
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct RuntimeChartSupportPartSource {
    relationship_id: String,
    relationship_type: String,
    target: String,
    target_mode: Option<String>,
    part: Option<RuntimeChartSupportPart>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct RuntimeChartSupportPart {
    bytes: Vec<u8>,
    content_type: Option<String>,
    compression: CompressionMethod,
}

#[derive(Debug, Clone, Copy)]
struct RuntimeSelection {
    workbook: WorkbookHandle,
    sheet_id: SheetId,
    rect: Rect,
}

#[derive(Debug, Clone)]
struct RuntimeClipboard {
    mode: i32,
    workbook: WorkbookHandle,
    range: RangeSet,
}

#[derive(Debug, Clone)]
struct RuntimeFindState {
    workbook: WorkbookHandle,
    range: RangeSet,
    what: String,
    look_in: i32,
    look_at: i32,
    search_order: i32,
    match_case: bool,
    last_match: Option<(u32, u32)>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum RangeProjection {
    Cells,
    Rows,
    Columns,
}

#[derive(Debug, Clone, Copy)]
enum RuntimeNamesScope {
    Workbook,
    Worksheet(SheetId),
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum RuntimeSheetCollectionKind {
    Worksheets,
    Sheets,
    Charts,
}

impl RuntimeSheetCollectionKind {
    fn member_name(self) -> &'static str {
        match self {
            Self::Worksheets => "Worksheets",
            Self::Sheets => "Sheets",
            Self::Charts => "Charts",
        }
    }

    fn focus_surface_name(self) -> &'static str {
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

#[derive(Debug, Clone, Copy)]
enum ChartFormatParent {
    ChartArea {
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    PlotArea {
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    ChartTitle {
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Legend {
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    LegendEntry {
        chart_id: ChartId,
        entry_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    LegendKey {
        chart_id: ChartId,
        entry_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    DataTable {
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Axis {
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    AxisTitle {
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    DisplayUnitLabel {
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    TickLabels {
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Gridlines {
        chart_id: ChartId,
        axis_index: usize,
        major: bool,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Series {
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    DataLabels {
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    LeaderLines {
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    DataLabel {
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Point {
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    ChartGroupLines {
        chart_id: ChartId,
        group_index: usize,
        kind: ChartGroupLineKind,
        chart_object_parent: Option<ChartObjectsParent>,
    },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ChartGroupLineKind {
    SeriesLines,
    DropLines,
    HiLoLines,
    UpBars,
    DownBars,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ChartGroupShortcutKind {
    Area,
    Bar,
    Column,
    Doughnut,
    Line,
    Pie,
    Radar,
    Surface,
    Scatter,
}

impl ChartGroupShortcutKind {
    fn from_member(member: &str) -> Option<Self> {
        match member {
            "AreaGroups" => Some(Self::Area),
            "BarGroups" => Some(Self::Bar),
            "ColumnGroups" => Some(Self::Column),
            "DoughnutGroups" => Some(Self::Doughnut),
            "LineGroups" => Some(Self::Line),
            "PieGroups" => Some(Self::Pie),
            "RadarGroups" => Some(Self::Radar),
            "SurfaceGroups" => Some(Self::Surface),
            "XYGroups" => Some(Self::Scatter),
            _ => None,
        }
    }
}

impl ChartGroupLineKind {
    fn from_chart_group_member(member: &str) -> Option<Self> {
        match member {
            "SeriesLines" => Some(Self::SeriesLines),
            "DropLines" => Some(Self::DropLines),
            "HiLoLines" => Some(Self::HiLoLines),
            "UpBars" => Some(Self::UpBars),
            "DownBars" => Some(Self::DownBars),
            _ => None,
        }
    }

    fn surface_name(self) -> &'static str {
        match self {
            Self::SeriesLines => "SeriesLines",
            Self::DropLines => "DropLines",
            Self::HiLoLines => "HiLoLines",
            Self::UpBars => "UpBars",
            Self::DownBars => "DownBars",
        }
    }

    fn display_name(self) -> &'static str {
        match self {
            Self::SeriesLines => "Series Lines",
            Self::DropLines => "Drop Lines",
            Self::HiLoLines => "High-Low Lines",
            Self::UpBars => "Up Bars",
            Self::DownBars => "Down Bars",
        }
    }
}

#[derive(Debug, Clone, Copy)]
enum BorderParent {
    ChartArea {
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    PlotArea {
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    ChartTitle {
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Legend {
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    LegendKey {
        chart_id: ChartId,
        entry_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Axis {
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    AxisTitle {
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    DisplayUnitLabel {
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    DataTable {
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Gridlines {
        chart_id: ChartId,
        axis_index: usize,
        major: bool,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    LeaderLines {
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    DataLabels {
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    DataLabel {
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Point {
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    ChartGroupLines {
        chart_id: ChartId,
        group_index: usize,
        kind: ChartGroupLineKind,
        chart_object_parent: Option<ChartObjectsParent>,
    },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ChartFormatChildKind {
    Fill,
    Glow,
    Line,
    PictureFormat,
    Shadow,
    SoftEdge,
    TextFrame2,
    ThreeD,
}

impl ChartFormatChildKind {
    fn surface_name(self) -> &'static str {
        match self {
            Self::Fill => "FillFormat",
            Self::Glow => "GlowFormat",
            Self::Line => "LineFormat",
            Self::PictureFormat => "PictureFormat",
            Self::Shadow => "ShadowFormat",
            Self::SoftEdge => "SoftEdgeFormat",
            Self::TextFrame2 => "TextFrame2",
            Self::ThreeD => "ThreeDFormat",
        }
    }

    fn from_chart_format_member(member: &str) -> Option<Self> {
        match member {
            "Fill" => Some(Self::Fill),
            "Glow" => Some(Self::Glow),
            "Line" => Some(Self::Line),
            "PictureFormat" => Some(Self::PictureFormat),
            "Shadow" => Some(Self::Shadow),
            "SoftEdge" => Some(Self::SoftEdge),
            "TextFrame2" => Some(Self::TextFrame2),
            "ThreeD" => Some(Self::ThreeD),
            _ => None,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum ShapeRangeSource {
    ChartObjects {
        sheet_id: SheetId,
        parent: ChartObjectsParent,
        chart_object_ids: Option<Vec<ChartObjectId>>,
    },
    ChartObject {
        chart_object_id: ChartObjectId,
        parent: ChartObjectsParent,
    },
}

impl ShapeRangeSource {
    fn parent(&self) -> ChartObjectsParent {
        match self {
            ShapeRangeSource::ChartObjects { parent, .. }
            | ShapeRangeSource::ChartObject { parent, .. } => *parent,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ChartObjectsParent {
    Worksheet(SheetId),
    Chart(ChartId),
}

#[derive(Debug, Clone)]
enum RuntimeObjectKind {
    Application,
    WorksheetFunction,
    WorkbooksCollection,
    Workbook {
        workbook: WorkbookHandle,
    },
    WorksheetsCollection {
        workbook: WorkbookHandle,
        kind: RuntimeSheetCollectionKind,
    },
    Worksheet {
        workbook: WorkbookHandle,
        sheet_id: SheetId,
    },
    Range {
        workbook: WorkbookHandle,
        range: RangeSet,
        projection: RangeProjection,
    },
    Areas {
        workbook: WorkbookHandle,
        range: RangeSet,
    },
    Names {
        workbook: WorkbookHandle,
        scope: RuntimeNamesScope,
    },
    Name {
        workbook: WorkbookHandle,
        name_id: DefinedNameId,
    },
    ChartObjects {
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        parent: ChartObjectsParent,
        chart_object_ids: Option<Vec<ChartObjectId>>,
    },
    ChartObject {
        workbook: WorkbookHandle,
        chart_object_id: ChartObjectId,
        parent: Option<ChartObjectsParent>,
    },
    ShapeRange {
        workbook: WorkbookHandle,
        source: ShapeRangeSource,
    },
    Chart {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    ChartArea {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    PlotArea {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    ChartTitle {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Legend {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    LegendEntries {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    LegendEntry {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        entry_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    LegendKey {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        entry_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    DataTable {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    ChartFormat {
        workbook: WorkbookHandle,
        parent: ChartFormatParent,
    },
    Adjustments {
        workbook: WorkbookHandle,
        parent: ChartFormatParent,
    },
    ChartFormatChild {
        workbook: WorkbookHandle,
        parent: ChartFormatParent,
        kind: ChartFormatChildKind,
    },
    PictureCrop {
        workbook: WorkbookHandle,
        parent: ChartFormatParent,
    },
    Border {
        workbook: WorkbookHandle,
        parent: BorderParent,
    },
    DataLabels {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    DataLabel {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    ChartGroups {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        shortcut: Option<ChartGroupShortcutKind>,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    ChartGroup {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        group_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    ChartGroupLines {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        group_index: usize,
        kind: ChartGroupLineKind,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    CategoryCollection {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        group_index: usize,
        full: bool,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    ChartCategory {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        group_index: usize,
        category_index: usize,
        full: bool,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Axes {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Axis {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    TickLabels {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    AxisTitle {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    DisplayUnitLabel {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Gridlines {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        major: bool,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    SeriesCollection {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_group_filter: Option<ChartAxisGroup>,
        group_index_filter: Option<usize>,
        full: bool,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Series {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    LeaderLines {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Points {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
    Point {
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    },
}

#[derive(Debug)]
pub struct ExcelRuntime {
    codec: XlsxCodec,
    dispatch_registry: OmFocusSurfaceRegistry,
    root_application: ObjectHandle,
    display_alerts: bool,
    calculation: i32,
    calculation_mode_overridden: bool,
    default_chart_type: ChartType,
    screen_updating: bool,
    enable_events: bool,
    user_name: String,
    default_file_path: String,
    caption: String,
    status_bar: Option<String>,
    display_status_bar: bool,
    display_formula_bar: bool,
    display_scroll_bars: bool,
    display_full_screen: bool,
    use_system_separators: bool,
    decimal_separator: String,
    thousands_separator: String,
    show_windows_in_taskbar: bool,
    interactive: bool,
    cut_copy_mode: Option<i32>,
    clipboard: Option<RuntimeClipboard>,
    find_state: Option<RuntimeFindState>,
    last_goto_selection: Option<RuntimeSelection>,
    last_goto_range: Option<(WorkbookHandle, RangeSet)>,
    next_handle: u64,
    next_object_handle: u64,
    next_created_workbook_index: u64,
    active_workbook: Option<WorkbookHandle>,
    active_chart: Option<(WorkbookHandle, ChartId, Option<ChartObjectsParent>)>,
    selection: Option<RuntimeSelection>,
    selection_range: Option<RangeSet>,
    workbooks: BTreeMap<u64, RuntimeWorkbook>,
    objects: BTreeMap<u64, RuntimeObjectKind>,
    stale_objects: BTreeSet<u64>,
    environment: RuntimeEnvironment,
    random_state: std::sync::atomic::AtomicU64,
    #[cfg(test)]
    persistence_failure_point: Option<persistence::PersistenceFailurePoint>,
}

impl ExcelRuntime {
    pub fn new() -> Self {
        let mut objects = BTreeMap::new();
        objects.insert(
            ROOT_APPLICATION_HANDLE_VALUE,
            RuntimeObjectKind::Application,
        );

        Self {
            codec: XlsxCodec,
            dispatch_registry: build_focus_surface_registry_from_json(PINNED_OM_TEMPLATE_JSON)
                .expect("pinned OM focus registry"),
            root_application: ObjectHandle(ROOT_APPLICATION_HANDLE_VALUE),
            display_alerts: true,
            calculation: XL_CALCULATION_AUTOMATIC,
            calculation_mode_overridden: false,
            default_chart_type: ChartType::Bar,
            screen_updating: true,
            enable_events: true,
            user_name: String::new(),
            default_file_path: String::new(),
            caption: APPLICATION_NAME.to_string(),
            status_bar: None,
            display_status_bar: true,
            display_formula_bar: true,
            display_scroll_bars: true,
            display_full_screen: false,
            use_system_separators: true,
            decimal_separator: ".".to_string(),
            thousands_separator: ",".to_string(),
            show_windows_in_taskbar: true,
            interactive: true,
            cut_copy_mode: None,
            clipboard: None,
            find_state: None,
            last_goto_selection: None,
            last_goto_range: None,
            next_handle: 1,
            next_object_handle: FIRST_DYNAMIC_OBJECT_HANDLE_VALUE,
            next_created_workbook_index: 1,
            active_workbook: None,
            active_chart: None,
            selection: None,
            selection_range: None,
            workbooks: BTreeMap::new(),
            objects,
            stale_objects: BTreeSet::new(),
            random_state: std::sync::atomic::AtomicU64::new(
                RuntimeEnvironment::default().initial_random_state(),
            ),
            environment: RuntimeEnvironment::default(),
            #[cfg(test)]
            persistence_failure_point: None,
        }
    }

    /// The workbook's iterative calculation settings (`calcPr@iterate`/`iterateCount`/
    /// `iterateDelta`).
    pub fn workbook_iteration(&self, workbook: WorkbookHandle) -> OmResult<WorkbookIteration> {
        Ok(self
            .runtime_workbook(workbook)?
            .loaded
            .calculation_properties
            .iteration())
    }

    /// Replaces the workbook's iterative calculation settings; they are written on the next save.
    pub fn set_workbook_iteration(
        &mut self,
        workbook: WorkbookHandle,
        iteration: WorkbookIteration,
    ) -> OmResult<()> {
        self.runtime_workbook_mut(workbook)?
            .loaded
            .calculation_properties
            .set_iteration(iteration)
    }

    /// The clock, time-zone offset, and random seed formula evaluation uses.
    pub fn environment(&self) -> &RuntimeEnvironment {
        &self.environment
    }

    /// Replaces the evaluation environment and restarts the session random stream from its seed.
    pub fn set_environment(&mut self, environment: RuntimeEnvironment) {
        self.random_state = std::sync::atomic::AtomicU64::new(environment.initial_random_state());
        self.environment = environment;
    }

    pub fn root_application(&self) -> ObjectHandle {
        self.root_application
    }

    pub fn dispatch_registry(&self) -> &OmFocusSurfaceRegistry {
        &self.dispatch_registry
    }

    pub fn open_workbook(&mut self, spec: OpenWorkbookSpec) -> OmResult<WorkbookHandle> {
        self.open_workbook_with_external_data_policy(spec, ExternalDataPolicy::OfflinePreserve)
    }

    /// Opens a workbook under an explicit external-data policy. The default offline policy parses
    /// and preserves cached package data without contacting any external source.
    pub fn open_workbook_with_external_data_policy(
        &mut self,
        spec: OpenWorkbookSpec,
        external_data_policy: ExternalDataPolicy,
    ) -> OmResult<WorkbookHandle> {
        self.open_workbook_with_display_name_and_external_data_policy(
            spec,
            None,
            None,
            external_data_policy,
        )
    }

    fn allocate_created_workbook_name(&mut self) -> String {
        let workbook_name = format!("Book{}", self.next_created_workbook_index);
        self.next_created_workbook_index += 1;
        workbook_name
    }

    pub fn create_workbook(&mut self) -> OmResult<WorkbookHandle> {
        self.create_detached_workbook(OpenWorkbookSpec {
            bytes: blank_workbook_bytes(),
            format_hint: Some(FileFormat::Xlsx),
            profile: ExcelProfile::Excel365,
            read_only: false,
        })
    }

    fn create_workbook_from_template_kind(
        &mut self,
        template: RuntimeSheetTemplate,
    ) -> OmResult<WorkbookHandle> {
        let workbook = self.create_workbook()?;
        if template != RuntimeSheetTemplate::Worksheet {
            let original_sheet_id = self
                .runtime_workbook(workbook)?
                .loaded
                .state
                .worksheets()
                .first()
                .map(|worksheet| worksheet.id)
                .ok_or_else(|| {
                    OmError::new(OmErrorCode::InvalidState, "workbook has no worksheets")
                })?;
            let sheet_type = match template {
                RuntimeSheetTemplate::Chart => XL_SHEET_TYPE_CHART,
                RuntimeSheetTemplate::Excel4MacroSheet => XL_SHEET_TYPE_EXCEL4_MACRO_SHEET,
                RuntimeSheetTemplate::Excel4IntlMacroSheet => XL_SHEET_TYPE_EXCEL4_INTL_MACRO_SHEET,
                RuntimeSheetTemplate::DialogSheet | RuntimeSheetTemplate::Worksheet => {
                    unreachable!(
                        "workbook templates do not create dialog sheets or worksheets here"
                    )
                }
            };
            self.add_worksheet(
                workbook,
                &[
                    OmValue::Missing,
                    OmValue::Number(1.0),
                    OmValue::Missing,
                    OmValue::Number(f64::from(sheet_type)),
                ],
            )?;
            self.delete_worksheet(workbook, original_sheet_id, false)?;
            self.runtime_workbook_mut(workbook)?.prompt_dirty = false;
        }
        Ok(workbook)
    }

    fn create_detached_workbook(&mut self, spec: OpenWorkbookSpec) -> OmResult<WorkbookHandle> {
        let workbook_name = self.allocate_created_workbook_name();
        self.open_workbook_with_display_name(spec, Some(workbook_name), None)
    }

    fn open_detached_workbook_from_path(
        &mut self,
        path: &str,
        display_name: Option<String>,
    ) -> OmResult<WorkbookHandle> {
        let bytes = fs::read(path).map_err(|error| {
            OmError::new(
                OmErrorCode::Io,
                format!("failed to read workbook template {path}: {error}"),
            )
        })?;
        self.open_workbook_with_display_name(
            OpenWorkbookSpec {
                bytes,
                format_hint: None,
                profile: ExcelProfile::Excel365,
                read_only: false,
            },
            display_name,
            None,
        )
    }

    fn open_workbook_with_display_name(
        &mut self,
        spec: OpenWorkbookSpec,
        display_name: Option<String>,
        source_path: Option<PathBuf>,
    ) -> OmResult<WorkbookHandle> {
        self.open_workbook_with_display_name_and_external_data_policy(
            spec,
            display_name,
            source_path,
            ExternalDataPolicy::OfflinePreserve,
        )
    }

    fn open_workbook_with_display_name_and_external_data_policy(
        &mut self,
        spec: OpenWorkbookSpec,
        display_name: Option<String>,
        source_path: Option<PathBuf>,
        external_data_policy: ExternalDataPolicy,
    ) -> OmResult<WorkbookHandle> {
        let mut loaded = self.codec.load(
            &spec.bytes,
            LoadOptions {
                profile: spec.profile,
                preserve_unknown_parts: true,
                read_calc_chain: true,
            },
        )?;

        if external_data_policy == ExternalDataPolicy::Refuse
            && loaded
                .source_or_current_external_data_inventory()?
                .has_artifacts()
        {
            return Err(OmError::external_data_policy_refused(
                "external-data policy refused a workbook containing external data sources",
            ));
        }

        if let Some(format_hint) = spec.format_hint
            && format_hint != loaded.detected_format
        {
            return Err(OmError::new(
                OmErrorCode::InvalidArgument,
                format!(
                    "format hint {format_hint:?} does not match detected workbook format {:?}",
                    loaded.detected_format
                ),
            ));
        }

        if let Some(display_name) = display_name.filter(|value| !value.is_empty()) {
            loaded.state.set_display_name(display_name);
        }
        expand_shared_formula_children(&mut loaded.state)?;

        let handle_value = self.next_handle;
        let workbook_id = WorkbookId(handle_value);
        loaded.state.assign_workbook_id(workbook_id)?;
        self.next_handle += 1;
        if self.calculation_mode_overridden {
            loaded
                .calculation_properties
                .set_mode(workbook_calculation_mode_from_xl(self.calculation));
        } else if self.workbooks.is_empty() {
            self.calculation =
                xl_calculation_from_workbook_mode(loaded.calculation_properties.mode());
        }
        let workbook_handle = WorkbookHandle(ObjectHandle(handle_value));
        let default_selection = loaded
            .state
            .worksheets()
            .iter()
            .find(|worksheet| worksheet.visibility == SheetVisibility::Visible)
            .map(|worksheet| RuntimeSelection {
                workbook: workbook_handle,
                sheet_id: worksheet.id,
                rect: Rect::single_cell(1, 1),
            });

        self.workbooks.insert(
            handle_value,
            RuntimeWorkbook {
                loaded,
                external_data_policy,
                chart_support_part_sources: BTreeMap::new(),
                read_only: spec.read_only,
                source_path,
                prompt_dirty: false,
                semantic_dirty: false,
                formula_cache_dirty: false,
                package_graph_dirty: false,
                external_refresh_dirty: false,
                calculation_snapshot: None,
                incremental_index: None,
            },
        );
        self.objects.insert(
            handle_value,
            RuntimeObjectKind::Workbook {
                workbook: workbook_handle,
            },
        );
        self.active_workbook = Some(workbook_handle);
        self.active_chart = None;
        self.selection = default_selection;

        Ok(workbook_handle)
    }

    /// Serializes a workbook snapshot without changing its runtime save baseline.
    pub fn save_workbook(
        &self,
        workbook: WorkbookHandle,
        spec: SaveWorkbookSpec,
    ) -> OmResult<Vec<u8>> {
        Ok(self
            .save_workbook_with_active_content_policy(
                workbook,
                spec,
                ActiveContentPolicy::Preserve,
            )?
            .bytes)
    }

    /// Serializes a workbook snapshot under an explicit active-content policy without changing
    /// the runtime save baseline. `Strip` returns a deterministic removal audit with the bytes.
    pub fn save_workbook_with_active_content_policy(
        &self,
        workbook: WorkbookHandle,
        spec: SaveWorkbookSpec,
        active_content_policy: ActiveContentPolicy,
    ) -> OmResult<ActiveContentSaveOutput> {
        if active_content_policy == ActiveContentPolicy::Refuse
            && self.workbook_has_active_content_artifacts(workbook)?
        {
            return Err(OmError::active_content_policy_refused(
                "active-content policy refused a workbook containing active-content artifacts",
            ));
        }

        if active_content_policy == ActiveContentPolicy::Strip {
            let source_format = self.runtime_workbook(workbook)?.loaded.detected_format;
            if source_format != spec.format && !format_allows_vba_project(spec.format) {
                let source_spec = SaveWorkbookSpec {
                    format: source_format,
                    profile: spec.profile,
                    lossless: spec.lossless,
                };
                let source_loaded = self.materialized_workbook_for_save(workbook, &source_spec)?;
                let stripped = self.codec.save_with_active_content_audit(
                    &source_loaded,
                    SaveOptions {
                        profile: spec.profile,
                        lossless: spec.lossless,
                        active_content_policy,
                    },
                )?;
                let mut stripped_loaded = self.codec.load(
                    &stripped.bytes,
                    LoadOptions {
                        profile: spec.profile,
                        preserve_unknown_parts: true,
                        read_calc_chain: true,
                    },
                )?;
                stripped_loaded
                    .state
                    .assign_workbook_id(source_loaded.state.model().id)?;
                stripped_loaded
                    .state
                    .set_display_name(source_loaded.state.model().display_name.clone());
                let retagged = retag_loaded_workbook_format(&stripped_loaded, spec.format)?;
                let bytes = self.codec.save(
                    &retagged,
                    SaveOptions {
                        profile: spec.profile,
                        lossless: spec.lossless,
                        active_content_policy: ActiveContentPolicy::Preserve,
                    },
                )?;
                return Ok(ActiveContentSaveOutput {
                    bytes,
                    audit: stripped.audit,
                });
            }
        }

        let loaded = self.materialized_workbook_for_save(workbook, &spec)?;
        self.codec.save_with_active_content_audit(
            &loaded,
            SaveOptions {
                profile: spec.profile,
                lossless: spec.lossless,
                active_content_policy,
            },
        )
    }

    /// Writes a verified workbook snapshot and commits it as the next baseline only after the
    /// host writer accepts and flushes every byte.
    pub fn save_workbook_to_writer<W: Write + ?Sized>(
        &mut self,
        workbook: WorkbookHandle,
        spec: SaveWorkbookSpec,
        writer: &mut W,
    ) -> OmResult<()> {
        let prepared = self.prepare_workbook_save(workbook, spec)?;
        writer.write_all(&prepared.bytes).map_err(|error| {
            OmError::new(
                OmErrorCode::Io,
                format!("failed to write workbook stream: {error}"),
            )
        })?;
        writer.flush().map_err(|error| {
            OmError::new(
                OmErrorCode::Io,
                format!("failed to flush workbook stream: {error}"),
            )
        })?;
        self.commit_workbook_save_baseline(workbook, prepared.next_loaded, None, None)
    }

    fn prepare_workbook_save(
        &self,
        workbook: WorkbookHandle,
        spec: SaveWorkbookSpec,
    ) -> OmResult<PreparedXlsxSave> {
        let loaded = self.materialized_workbook_for_save(workbook, &spec)?;
        self.codec.prepare_save_owned(
            loaded,
            SaveOptions {
                profile: spec.profile,
                lossless: spec.lossless,
                active_content_policy: ActiveContentPolicy::Preserve,
            },
        )
    }

    fn take_persistence_failure_point(&mut self) -> Option<persistence::PersistenceFailurePoint> {
        #[cfg(test)]
        {
            self.persistence_failure_point.take()
        }
        #[cfg(not(test))]
        {
            None
        }
    }

    fn materialized_workbook_for_save(
        &self,
        workbook: WorkbookHandle,
        spec: &SaveWorkbookSpec,
    ) -> OmResult<LoadedXlsxWorkbook> {
        let runtime = self.runtime_workbook(workbook)?;
        let mut loaded = self.loaded_workbook_for_save_format(runtime, spec.format)?;
        loaded = materialize_state_only_chart_graphs(loaded)?;
        if let Some(calculation_snapshot) = runtime.calculation_snapshot
            && calculation_snapshot.input_digest
                == recalculation::calculation_input_digest(&runtime.loaded.state)
        {
            loaded
                .calculation_properties
                .request_state(calculation_snapshot.state);
        }
        if !runtime.chart_support_part_sources.is_empty() {
            let mut used_part_names = loaded
                .package
                .parts()
                .iter()
                .map(|part| part.name.clone())
                .collect::<BTreeSet<_>>();
            let mut content_types_xml = loaded
                .package
                .part(CONTENT_TYPES_PART_NAME)
                .ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::Parse,
                        format!("workbook package is missing {CONTENT_TYPES_PART_NAME}"),
                    )
                })?
                .bytes
                .clone();
            let mut content_types_dirty = false;

            for (chart_id, support_sources) in &runtime.chart_support_part_sources {
                if support_sources.is_empty() {
                    continue;
                }
                let Some(chart_part_uri) = loaded
                    .state
                    .charts
                    .get(chart_id)
                    .and_then(|chart| chart.raw_part_uri.clone())
                else {
                    continue;
                };
                let chart_rels_part_uri =
                    worksheet_relationships_part_uri_for(chart_part_uri.as_str());
                used_part_names.insert(chart_rels_part_uri.clone());
                let existing_relationships_part = loaded.package.part(&chart_rels_part_uri);
                let relationship_bytes = existing_relationships_part
                    .map(|part| part.bytes.clone())
                    .unwrap_or_else(|| {
                        br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>"#
                            .to_vec()
                    });
                let (materialized, updated_content_types_xml) =
                    materialize_chart_support_relationships(
                        &mut loaded.package,
                        chart_part_uri.as_str(),
                        relationship_bytes,
                        content_types_xml,
                        &mut used_part_names,
                        support_sources,
                    )?;
                content_types_xml = updated_content_types_xml;
                content_types_dirty |= materialized.content_types_dirty;
                let MaterializedChartSupportRelationships {
                    relationship_bytes,
                    relationships: target_support_relationships,
                    part_bytes: target_support_part_bytes,
                    ..
                } = materialized;
                if loaded.package.contains(&chart_rels_part_uri) {
                    loaded
                        .package
                        .replace_part_bytes(&chart_rels_part_uri, relationship_bytes.clone())?;
                } else {
                    loaded.package.add_part(OpcPart {
                        name: chart_rels_part_uri.clone(),
                        content_type: Some(RELATIONSHIPS_PART_CONTENT_TYPE.to_string()),
                        compression: CompressionMethod::Stored,
                        bytes: relationship_bytes.clone(),
                    })?;
                }

                let sheet_id = loaded
                    .state
                    .chart_sheets
                    .iter()
                    .find_map(|(sheet_id, binding)| {
                        (binding.chart_id == *chart_id).then_some(*sheet_id)
                    })
                    .or_else(|| {
                        loaded.state.drawings.values().find_map(|drawing| {
                            drawing
                                .objects
                                .iter()
                                .any(|object| match object {
                                    DrawingObjectModel::ChartFrame(chart_object) => {
                                        chart_object.chart_id == *chart_id
                                    }
                                    DrawingObjectModel::UnsupportedRaw { .. } => false,
                                })
                                .then_some(drawing.host_sheet_id)
                        })
                    });
                if let Some(sheet_id) = sheet_id {
                    let target_sheet_part_uri = loaded
                        .state
                        .worksheets()
                        .iter()
                        .find(|worksheet| worksheet.id == sheet_id)
                        .and_then(|worksheet| worksheet.part_uri.clone());
                    let support_parts = loaded
                        .sheet_drawing_support_parts
                        .entry(sheet_id)
                        .or_insert_with(SheetDrawingSupportParts::default);
                    support_parts.sheet_part_uri = target_sheet_part_uri;
                    if support_parts
                        .chart_part_uris
                        .iter()
                        .all(|part_uri| part_uri != &chart_part_uri)
                    {
                        support_parts.chart_part_uris.push(chart_part_uri.clone());
                    }
                    if let Some(chart_part) = loaded.package.part(chart_part_uri.as_str()) {
                        support_parts
                            .chart_part_source_bytes
                            .insert(chart_part_uri.clone(), chart_part.bytes.clone());
                    }
                    if support_parts
                        .chart_relationships_part_uris
                        .iter()
                        .all(|part_uri| part_uri != &chart_rels_part_uri)
                    {
                        support_parts
                            .chart_relationships_part_uris
                            .push(chart_rels_part_uri.clone());
                    }
                    support_parts
                        .chart_relationships_part_source_bytes
                        .insert(chart_rels_part_uri.clone(), relationship_bytes);
                    for (target_part_uri, bytes) in target_support_part_bytes {
                        if support_parts
                            .chart_support_part_uris
                            .iter()
                            .all(|part_uri| part_uri != &target_part_uri)
                        {
                            support_parts
                                .chart_support_part_uris
                                .push(target_part_uri.clone());
                        }
                        support_parts
                            .chart_support_part_source_bytes
                            .insert(target_part_uri, bytes);
                    }
                    let chart_summary = support_parts
                        .chart_summaries
                        .entry(chart_part_uri)
                        .or_default();
                    chart_summary.relationships_part_uri = Some(chart_rels_part_uri);
                    chart_summary.support_relationships = target_support_relationships;
                }
            }

            if content_types_dirty {
                loaded
                    .package
                    .replace_part_bytes(CONTENT_TYPES_PART_NAME, content_types_xml)?;
            }
        }
        {
            let package_snapshot = loaded.package.clone();
            let part_changed =
                |part_uri: &str, source_bytes: &[u8]| match package_snapshot.part(part_uri) {
                    Some(part) => part.bytes != source_bytes,
                    None => true,
                };

            if loaded
                .support_parts
                .content_types_source_bytes
                .as_deref()
                .is_some_and(|source_bytes| part_changed(CONTENT_TYPES_PART_NAME, source_bytes))
            {
                loaded.support_parts.content_types_source_bytes = None;
                loaded.support_parts.content_types_summary = None;
            }
            if loaded
                .support_parts
                .package_relationships_part_source_bytes
                .as_deref()
                .is_some_and(|source_bytes| part_changed("_rels/.rels", source_bytes))
            {
                loaded.support_parts.package_relationships_part_source_bytes = None;
                loaded.support_parts.package_relationships_summary = None;
            }
            if let Some(workbook_rels_part_uri) = loaded
                .support_parts
                .workbook_relationships_part_uri
                .as_deref()
                && loaded
                    .support_parts
                    .workbook_relationships_part_source_bytes
                    .as_deref()
                    .is_some_and(|source_bytes| part_changed(workbook_rels_part_uri, source_bytes))
            {
                loaded
                    .support_parts
                    .workbook_relationships_part_source_bytes = None;
                loaded.support_parts.workbook_relationships_summary = None;
            }

            for support_parts in loaded.worksheet_support_parts.values_mut() {
                if let Some(relationships_part_uri) =
                    support_parts.relationships_part_uri.as_deref()
                    && support_parts
                        .relationships_part_source_bytes
                        .as_deref()
                        .is_some_and(|source_bytes| {
                            part_changed(relationships_part_uri, source_bytes)
                        })
                {
                    support_parts.relationships_part_source_bytes = None;
                    support_parts.relationships_summary = None;
                }

                let changed_comment_parts = support_parts
                    .comment_part_source_bytes
                    .iter()
                    .filter_map(|(part_uri, source_bytes)| {
                        part_changed(part_uri, source_bytes).then(|| part_uri.clone())
                    })
                    .collect::<Vec<_>>();
                for part_uri in changed_comment_parts {
                    support_parts.comment_part_source_bytes.remove(&part_uri);
                    support_parts.comment_summaries.remove(&part_uri);
                    support_parts.comment_anchor_refs.remove(&part_uri);
                }

                let changed_vml_parts = support_parts
                    .vml_drawing_part_source_bytes
                    .iter()
                    .filter_map(|(part_uri, source_bytes)| {
                        part_changed(part_uri, source_bytes).then(|| part_uri.clone())
                    })
                    .collect::<Vec<_>>();
                for part_uri in changed_vml_parts {
                    support_parts
                        .vml_drawing_part_source_bytes
                        .remove(&part_uri);
                    support_parts.vml_drawing_summaries.remove(&part_uri);
                }
            }

            for support_parts in loaded.sheet_drawing_support_parts.values_mut() {
                if support_parts
                    .sheet_part_source_bytes
                    .as_deref()
                    .zip(support_parts.sheet_part_uri.as_deref())
                    .is_some_and(|(source_bytes, part_uri)| part_changed(part_uri, source_bytes))
                {
                    support_parts.sheet_part_source_bytes = None;
                }
                if support_parts
                    .relationships_part_source_bytes
                    .as_deref()
                    .zip(support_parts.relationships_part_uri.as_deref())
                    .is_some_and(|(source_bytes, part_uri)| part_changed(part_uri, source_bytes))
                {
                    support_parts.relationships_part_source_bytes = None;
                }

                let changed_drawing_parts = support_parts
                    .drawing_part_source_bytes
                    .iter()
                    .filter_map(|(part_uri, source_bytes)| {
                        part_changed(part_uri, source_bytes).then(|| part_uri.clone())
                    })
                    .collect::<Vec<_>>();
                for part_uri in changed_drawing_parts {
                    support_parts.drawing_part_source_bytes.remove(&part_uri);
                    support_parts.drawing_summaries.remove(&part_uri);
                }

                let changed_drawing_relationship_parts = support_parts
                    .drawing_relationships_part_source_bytes
                    .iter()
                    .filter_map(|(part_uri, source_bytes)| {
                        part_changed(part_uri, source_bytes).then(|| part_uri.clone())
                    })
                    .collect::<Vec<_>>();
                for part_uri in changed_drawing_relationship_parts {
                    support_parts
                        .drawing_relationships_part_source_bytes
                        .remove(&part_uri);
                }

                let changed_chart_parts = support_parts
                    .chart_part_source_bytes
                    .iter()
                    .filter_map(|(part_uri, source_bytes)| {
                        part_changed(part_uri, source_bytes).then(|| part_uri.clone())
                    })
                    .collect::<Vec<_>>();
                for part_uri in changed_chart_parts {
                    support_parts.chart_part_source_bytes.remove(&part_uri);
                    support_parts.chart_summaries.remove(&part_uri);
                }

                let changed_chart_relationship_parts = support_parts
                    .chart_relationships_part_source_bytes
                    .iter()
                    .filter_map(|(part_uri, source_bytes)| {
                        part_changed(part_uri, source_bytes).then(|| part_uri.clone())
                    })
                    .collect::<Vec<_>>();
                for part_uri in changed_chart_relationship_parts {
                    support_parts
                        .chart_relationships_part_source_bytes
                        .remove(&part_uri);
                    support_parts.chart_summaries.retain(|_, summary| {
                        summary.relationships_part_uri.as_deref() != Some(part_uri.as_str())
                    });
                }

                let changed_chart_support_parts = support_parts
                    .chart_support_part_source_bytes
                    .iter()
                    .filter_map(|(part_uri, source_bytes)| {
                        part_changed(part_uri, source_bytes).then(|| part_uri.clone())
                    })
                    .collect::<Vec<_>>();
                for part_uri in changed_chart_support_parts {
                    support_parts
                        .chart_support_part_source_bytes
                        .remove(&part_uri);
                }

                let changed_drawing_opaque_parts = support_parts
                    .drawing_opaque_relationship_part_source_bytes
                    .iter()
                    .filter_map(|(part_uri, source_bytes)| {
                        part_changed(part_uri, source_bytes).then(|| part_uri.clone())
                    })
                    .collect::<Vec<_>>();
                for part_uri in changed_drawing_opaque_parts {
                    support_parts
                        .drawing_opaque_relationship_part_source_bytes
                        .remove(&part_uri);
                }

                let changed_chart_opaque_parts = support_parts
                    .chart_opaque_relationship_part_source_bytes
                    .iter()
                    .filter_map(|(part_uri, source_bytes)| {
                        part_changed(part_uri, source_bytes).then(|| part_uri.clone())
                    })
                    .collect::<Vec<_>>();
                for part_uri in changed_chart_opaque_parts {
                    support_parts
                        .chart_opaque_relationship_part_source_bytes
                        .remove(&part_uri);
                }
            }
        }
        Ok(loaded)
    }

    fn loaded_workbook_for_save_format(
        &self,
        runtime: &RuntimeWorkbook,
        format: FileFormat,
    ) -> OmResult<LoadedXlsxWorkbook> {
        if format == runtime.loaded.detected_format {
            return Ok(runtime.loaded.clone());
        }
        retag_loaded_workbook_format(&runtime.loaded, format)
    }

    pub fn close_workbook(&mut self, workbook: WorkbookHandle) -> OmResult<()> {
        let WorkbookHandle(ObjectHandle(handle_value)) = workbook;
        if self.workbooks.remove(&handle_value).is_none() {
            return if self.stale_objects.contains(&handle_value) {
                Err(OmError::invalid_state("stale workbook handle"))
            } else {
                Err(OmError::new(
                    OmErrorCode::NotFound,
                    "unknown workbook handle",
                ))
            };
        }

        self.objects.remove(&handle_value);
        self.stale_objects.insert(handle_value);
        let owned_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| {
                runtime_object_owner(object.clone())
                    .filter(|owner| *owner == workbook)
                    .map(|_| object_id)
            })
            .collect::<Vec<_>>();
        for object_id in owned_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }

        if self.active_workbook == Some(workbook) {
            self.active_workbook = self
                .workbooks
                .keys()
                .next_back()
                .copied()
                .map(|id| WorkbookHandle(ObjectHandle(id)));
        }
        if self
            .active_chart
            .is_some_and(|(chart_workbook, _, _)| chart_workbook == workbook)
        {
            self.active_chart = None;
        }
        if self
            .selection
            .is_some_and(|selection| selection.workbook == workbook)
        {
            self.selection = self
                .active_workbook
                .and_then(|active_workbook| self.default_selection(active_workbook).ok());
        }
        if self
            .clipboard
            .as_ref()
            .is_some_and(|clipboard| clipboard.workbook == workbook)
        {
            self.clipboard = None;
            self.cut_copy_mode = None;
        }
        if self
            .find_state
            .as_ref()
            .is_some_and(|state| state.workbook == workbook)
        {
            self.find_state = None;
        }
        if self
            .last_goto_selection
            .is_some_and(|selection| selection.workbook == workbook)
        {
            self.last_goto_selection = None;
        }
        if self
            .last_goto_range
            .as_ref()
            .is_some_and(|(goto_workbook, _)| *goto_workbook == workbook)
        {
            self.last_goto_range = None;
        }
        Ok(())
    }

    pub fn workbook_model(&self, workbook: WorkbookHandle) -> OmResult<&WorkbookModel> {
        Ok(self.runtime_workbook(workbook)?.loaded.state.model())
    }

    pub fn workbook_state(&self, workbook: WorkbookHandle) -> OmResult<&WorkbookState> {
        Ok(&self.runtime_workbook(workbook)?.loaded.state)
    }

    /// Returns independently observable dirty domains for an open workbook.
    pub fn workbook_dirty_domains(
        &self,
        workbook: WorkbookHandle,
    ) -> OmResult<WorkbookDirtyDomains> {
        let runtime = self.runtime_workbook(workbook)?;
        let has_dirty_worksheets = runtime
            .loaded
            .state
            .worksheet_data()
            .values()
            .any(|worksheet| worksheet.dirty);
        let has_dirty_charts = runtime.loaded.state.charts.values().any(|chart| {
            chart.dirty
                || chart.content_dirty
                || chart.series_topology_dirty
                || chart.series.iter().any(|series| series.filter_dirty)
                || chart.groups.iter().any(|group| group.dirty)
        });
        let has_dirty_drawings = runtime.loaded.state.drawings.values().any(|drawing| {
            drawing.dirty
                || drawing.objects.iter().any(|object| {
                    matches!(
                        object,
                        DrawingObjectModel::ChartFrame(chart_object) if chart_object.dirty
                    )
                })
        });
        let has_pending_package_graph = !runtime
            .loaded
            .pending_drawing_relationship_graphs
            .is_empty()
            || !runtime.loaded.pending_chart_relationship_graphs.is_empty()
            || !runtime.chart_support_part_sources.is_empty();
        let source_has_calc_chain = runtime
            .loaded
            .support_parts
            .calc_chain_relationship
            .is_some()
            || runtime.loaded.support_parts.calc_chain_part_uri.is_some();
        let package_graph_dirty = runtime.package_graph_dirty
            || has_pending_package_graph
            || (source_has_calc_chain
                && (has_dirty_worksheets
                    || runtime.loaded.state.defined_names.is_dirty()
                    || runtime.calculation_snapshot.is_some()));
        let serialization_dirty = runtime.semantic_dirty
            || runtime.formula_cache_dirty
            || package_graph_dirty
            || runtime.calculation_snapshot.is_some()
            || runtime.loaded.calculation_properties.is_dirty()
            || has_dirty_worksheets
            || runtime.loaded.state.defined_names.is_dirty()
            || has_dirty_charts
            || has_dirty_drawings;

        Ok(WorkbookDirtyDomains {
            prompt_dirty: runtime.prompt_dirty,
            semantic_dirty: runtime.semantic_dirty,
            serialization_dirty,
            formula_cache_dirty: runtime.formula_cache_dirty,
            package_graph_dirty,
            external_refresh_dirty: runtime.external_refresh_dirty,
        })
    }

    pub fn worksheets(&self, workbook: WorkbookHandle) -> OmResult<&[WorksheetModel]> {
        Ok(self.runtime_workbook(workbook)?.loaded.state.worksheets())
    }

    pub fn opaque_parts(&self, workbook: WorkbookHandle) -> OmResult<&[OpaquePart]> {
        Ok(&self.runtime_workbook(workbook)?.loaded.state.opaque_parts)
    }

    pub fn workbook_has_digital_signature_artifacts(
        &self,
        workbook: WorkbookHandle,
    ) -> OmResult<bool> {
        Ok(self
            .runtime_workbook(workbook)?
            .loaded
            .digital_signature_inventory()
            .has_artifacts())
    }

    pub fn workbook_has_active_content_artifacts(
        &self,
        workbook: WorkbookHandle,
    ) -> OmResult<bool> {
        self.runtime_workbook(workbook)?
            .loaded
            .has_source_or_current_active_content_artifacts()
    }

    pub fn workbook_external_data_access_report(
        &self,
        workbook: WorkbookHandle,
    ) -> OmResult<ExternalDataAccessReport> {
        let runtime = self.runtime_workbook(workbook)?;
        Ok(ExternalDataAccessReport::offline(
            runtime.external_data_policy,
            runtime.loaded.source_or_current_external_data_inventory()?,
        ))
    }

    pub fn is_read_only(&self, workbook: WorkbookHandle) -> OmResult<bool> {
        Ok(self.runtime_workbook(workbook)?.read_only)
    }

    pub fn get_range_values(&self, spec: GetRangeValuesSpec) -> OmResult<office_common::OmArray> {
        self.runtime_workbook(spec.workbook)?
            .loaded
            .state
            .get_range_values(&spec.range)
    }

    pub fn get_range_formulas(&self, spec: GetRangeValuesSpec) -> OmResult<office_common::OmArray> {
        self.runtime_workbook(spec.workbook)?
            .loaded
            .state
            .get_range_formulas(&spec.range)
    }

    pub fn set_range_values(&mut self, spec: SetRangeValuesSpec) -> OmResult<()> {
        let runtime = self.runtime_workbook_mut(spec.workbook)?;
        if runtime.read_only {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "cannot modify a read-only workbook",
            ));
        }

        let changed = runtime
            .loaded
            .state
            .set_range_values_with_change(&spec.range, &spec.values)?;
        if changed {
            runtime.mark_semantic_dirty();
        }
        Ok(())
    }

    pub fn set_range_formulas(&mut self, spec: SetRangeValuesSpec) -> OmResult<()> {
        let runtime = self.runtime_workbook_mut(spec.workbook)?;
        if runtime.read_only {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "cannot modify a read-only workbook",
            ));
        }

        let changed = runtime
            .loaded
            .state
            .set_range_formulas_with_change(&spec.range, &spec.values)?;
        if changed {
            runtime.mark_semantic_dirty();
        }
        Ok(())
    }

    pub fn set_range_dynamic_array_formulas(&mut self, spec: SetRangeValuesSpec) -> OmResult<()> {
        let runtime = self.runtime_workbook_mut(spec.workbook)?;
        if runtime.read_only {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "cannot modify a read-only workbook",
            ));
        }

        let changed = runtime
            .loaded
            .state
            .set_range_dynamic_array_formulas_with_change(&spec.range, &spec.values)?;
        if changed {
            runtime.mark_semantic_dirty();
        }
        Ok(())
    }

    pub fn set_range_r1c1_formulas(&mut self, spec: SetRangeValuesSpec) -> OmResult<()> {
        let runtime = self.runtime_workbook_mut(spec.workbook)?;
        if runtime.read_only {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "cannot modify a read-only workbook",
            ));
        }

        let changed = runtime
            .loaded
            .state
            .set_range_r1c1_formulas_with_change(&spec.range, &spec.values)?;
        if changed {
            runtime.mark_semantic_dirty();
        }
        Ok(())
    }

    pub fn set_range_dynamic_array_r1c1_formulas(
        &mut self,
        spec: SetRangeValuesSpec,
    ) -> OmResult<()> {
        let runtime = self.runtime_workbook_mut(spec.workbook)?;
        if runtime.read_only {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "cannot modify a read-only workbook",
            ));
        }

        let changed = runtime
            .loaded
            .state
            .set_range_dynamic_array_r1c1_formulas_with_change(&spec.range, &spec.values)?;
        if changed {
            runtime.mark_semantic_dirty();
        }
        Ok(())
    }

    pub fn dispatch_get(
        &mut self,
        handle: ObjectHandle,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let object = self.runtime_object(handle)?;
        let focus_surface = Self::runtime_object_focus_surface(&object);
        if let Some(surface) = focus_surface
            && self.focus_member_declared(surface, member)
        {
            self.focus_member_supported(surface, member, false)?;
        }

        match object {
            RuntimeObjectKind::Application => self.dispatch_get_application(member, args),
            RuntimeObjectKind::WorksheetFunction => {
                self.dispatch_get_worksheet_function(member, args)
            }
            RuntimeObjectKind::WorkbooksCollection => self.dispatch_get_workbooks(member, args),
            RuntimeObjectKind::Workbook { workbook } => {
                self.dispatch_get_workbook(workbook, member, args)
            }
            RuntimeObjectKind::WorksheetsCollection { workbook, kind } => {
                self.dispatch_get_sheet_collection(workbook, kind, member, args)
            }
            RuntimeObjectKind::Worksheet { workbook, sheet_id } => {
                self.dispatch_get_worksheet(workbook, sheet_id, member, args)
            }
            RuntimeObjectKind::Range {
                workbook,
                range,
                projection,
            } => self.dispatch_get_range_set(workbook, range, projection, member, args),
            RuntimeObjectKind::Areas { workbook, range } => {
                self.dispatch_get_areas(workbook, range, member, args)
            }
            RuntimeObjectKind::Names { workbook, scope } => {
                self.dispatch_get_names(workbook, scope, member, args)
            }
            RuntimeObjectKind::Name { workbook, name_id } => {
                self.dispatch_get_name(workbook, name_id, member, args)
            }
            RuntimeObjectKind::ChartObjects {
                workbook,
                sheet_id,
                parent,
                chart_object_ids,
            } => self.dispatch_get_chart_objects(
                workbook,
                sheet_id,
                parent,
                chart_object_ids.as_deref(),
                member,
                args,
            ),
            RuntimeObjectKind::ChartObject {
                workbook,
                chart_object_id,
                parent,
            } => self.dispatch_get_chart_object(workbook, chart_object_id, parent, member, args),
            RuntimeObjectKind::ShapeRange { workbook, source } => {
                self.dispatch_get_shape_range(workbook, source, member, args)
            }
            RuntimeObjectKind::Chart {
                workbook,
                chart_id,
                chart_object_parent,
            } => self.dispatch_get_chart(workbook, chart_id, chart_object_parent, member, args),
            RuntimeObjectKind::ChartArea {
                workbook,
                chart_id,
                chart_object_parent,
            } => self.dispatch_get_chart_child_container(
                "ChartArea",
                workbook,
                chart_id,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::PlotArea {
                workbook,
                chart_id,
                chart_object_parent,
            } => self.dispatch_get_chart_child_container(
                "PlotArea",
                workbook,
                chart_id,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::ChartTitle {
                workbook,
                chart_id,
                chart_object_parent,
            } => {
                self.dispatch_get_chart_title(workbook, chart_id, chart_object_parent, member, args)
            }
            RuntimeObjectKind::Legend {
                workbook,
                chart_id,
                chart_object_parent,
            } => self.dispatch_get_legend(workbook, chart_id, chart_object_parent, member, args),
            RuntimeObjectKind::LegendEntries {
                workbook,
                chart_id,
                chart_object_parent,
            } => self.dispatch_get_legend_entries(
                workbook,
                chart_id,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::LegendEntry {
                workbook,
                chart_id,
                entry_index,
                chart_object_parent,
            } => self.dispatch_get_legend_entry(
                workbook,
                chart_id,
                entry_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::LegendKey {
                workbook,
                chart_id,
                entry_index,
                chart_object_parent,
            } => self.dispatch_get_legend_key(
                workbook,
                chart_id,
                entry_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::DataTable {
                workbook,
                chart_id,
                chart_object_parent,
            } => {
                self.dispatch_get_data_table(workbook, chart_id, chart_object_parent, member, args)
            }
            RuntimeObjectKind::ChartFormat { workbook, parent } => {
                self.dispatch_get_chart_format(workbook, parent, member, args)
            }
            RuntimeObjectKind::Adjustments { workbook, parent } => {
                self.dispatch_get_adjustments(workbook, parent, member, args)
            }
            RuntimeObjectKind::ChartFormatChild {
                workbook,
                parent,
                kind,
            } => self.dispatch_get_chart_format_child(workbook, parent, kind, member, args),
            RuntimeObjectKind::PictureCrop { workbook, parent } => {
                self.dispatch_get_picture_crop(workbook, parent, member, args)
            }
            RuntimeObjectKind::Border { workbook, parent } => {
                self.dispatch_get_border(workbook, parent, member, args)
            }
            RuntimeObjectKind::DataLabels {
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
            } => self.dispatch_get_data_labels(
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::LeaderLines {
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
            } => self.dispatch_get_leader_lines(
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::DataLabel {
                workbook,
                chart_id,
                series_index,
                point_index,
                chart_object_parent,
            } => self.dispatch_get_data_label(
                workbook,
                chart_id,
                series_index,
                point_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::ChartGroups {
                workbook,
                chart_id,
                shortcut,
                chart_object_parent,
            } => self.dispatch_get_chart_groups(
                workbook,
                chart_id,
                shortcut,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::ChartGroup {
                workbook,
                chart_id,
                group_index,
                chart_object_parent,
            } => self.dispatch_get_chart_group(
                workbook,
                chart_id,
                group_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::ChartGroupLines {
                workbook,
                chart_id,
                group_index,
                kind,
                chart_object_parent,
            } => self.dispatch_get_chart_group_lines(
                workbook,
                chart_id,
                group_index,
                kind,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::CategoryCollection {
                workbook,
                chart_id,
                group_index,
                full,
                chart_object_parent,
            } => self.dispatch_get_category_collection(
                workbook,
                chart_id,
                group_index,
                full,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::ChartCategory {
                workbook,
                chart_id,
                group_index,
                category_index,
                full,
                chart_object_parent,
            } => self.dispatch_get_chart_category(
                workbook,
                chart_id,
                group_index,
                category_index,
                full,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::Axes {
                workbook,
                chart_id,
                chart_object_parent,
            } => self.dispatch_get_axes(workbook, chart_id, chart_object_parent, member, args),
            RuntimeObjectKind::Axis {
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
            } => self.dispatch_get_axis(
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::TickLabels {
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
            } => self.dispatch_get_tick_labels(
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::AxisTitle {
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
            } => self.dispatch_get_axis_title(
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::DisplayUnitLabel {
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
            } => self.dispatch_get_display_unit_label(
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::Gridlines {
                workbook,
                chart_id,
                axis_index,
                major,
                chart_object_parent,
            } => self.dispatch_get_gridlines(
                workbook,
                chart_id,
                axis_index,
                major,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::SeriesCollection {
                workbook,
                chart_id,
                axis_group_filter,
                group_index_filter,
                full,
                chart_object_parent,
            } => self.dispatch_get_series_collection(
                workbook,
                chart_id,
                axis_group_filter,
                group_index_filter,
                full,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::Series {
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
            } => self.dispatch_get_series(
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::Points {
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
            } => self.dispatch_get_points(
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::Point {
                workbook,
                chart_id,
                series_index,
                point_index,
                chart_object_parent,
            } => self.dispatch_get_point(
                workbook,
                chart_id,
                series_index,
                point_index,
                chart_object_parent,
                member,
                args,
            ),
        }
    }

    pub fn dispatch_set(
        &mut self,
        handle: ObjectHandle,
        member: &str,
        value: OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        let object = self.runtime_object(handle)?;
        let focus_surface = Self::runtime_object_focus_surface(&object);
        if let Some(surface) = focus_surface
            && self.focus_member_declared(surface, member)
        {
            self.focus_member_supported(surface, member, true)?;
        }

        match object {
            RuntimeObjectKind::Application => self.dispatch_set_application(member, value, args),
            RuntimeObjectKind::WorksheetFunction => Err(OmError::unsupported(format!(
                "WorksheetFunction.{member} is not writable"
            ))),
            RuntimeObjectKind::Workbook { workbook } => {
                self.dispatch_set_workbook(workbook, member, value, args)
            }
            RuntimeObjectKind::Worksheet { workbook, sheet_id } => {
                self.dispatch_set_worksheet(workbook, sheet_id, member, value, args)
            }
            RuntimeObjectKind::Range {
                workbook,
                range,
                projection,
            } => self.dispatch_set_range_set(workbook, range, projection, member, value, args),
            RuntimeObjectKind::Areas { .. } | RuntimeObjectKind::Names { .. } => {
                Err(OmError::unsupported(format!(
                    "member {member} is not writable for this object handle"
                )))
            }
            RuntimeObjectKind::Name { workbook, name_id } => {
                self.dispatch_set_name(workbook, name_id, member, value, args)
            }
            RuntimeObjectKind::ChartObject {
                workbook,
                chart_object_id,
                ..
            } => self.dispatch_set_chart_object(workbook, chart_object_id, member, value, args),
            RuntimeObjectKind::ShapeRange { workbook, source } => {
                self.dispatch_set_shape_range(workbook, source, member, value, args)
            }
            RuntimeObjectKind::Series {
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
            } => self.dispatch_set_series(
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
                member,
                value,
                args,
            ),
            RuntimeObjectKind::ChartObjects {
                workbook,
                sheet_id,
                chart_object_ids,
                ..
            } => self.dispatch_set_chart_objects(
                workbook,
                sheet_id,
                chart_object_ids,
                member,
                value,
                args,
            ),
            RuntimeObjectKind::ChartArea {
                workbook, chart_id, ..
            } => self.dispatch_set_chart_area(workbook, chart_id, member, value, args),
            RuntimeObjectKind::PlotArea {
                workbook, chart_id, ..
            } => self.dispatch_set_plot_area(workbook, chart_id, member, value, args),
            RuntimeObjectKind::ChartFormat { .. }
            | RuntimeObjectKind::Adjustments { .. }
            | RuntimeObjectKind::ChartFormatChild { .. }
            | RuntimeObjectKind::PictureCrop { .. }
            | RuntimeObjectKind::Border { .. }
            | RuntimeObjectKind::Gridlines { .. }
            | RuntimeObjectKind::ChartGroups { .. }
            | RuntimeObjectKind::CategoryCollection { .. }
            | RuntimeObjectKind::ChartCategory { .. }
            | RuntimeObjectKind::Axes { .. }
            | RuntimeObjectKind::SeriesCollection { .. }
            | RuntimeObjectKind::LeaderLines { .. }
            | RuntimeObjectKind::Points { .. } => Err(OmError::unsupported(format!(
                "member {member} is not writable for this object handle"
            ))),
            RuntimeObjectKind::Point {
                workbook,
                chart_id,
                series_index,
                point_index,
                ..
            } => self.dispatch_set_point(
                workbook,
                chart_id,
                series_index,
                point_index,
                member,
                value,
                args,
            ),
            RuntimeObjectKind::DataLabel {
                workbook,
                chart_id,
                series_index,
                point_index,
                ..
            } => self.dispatch_set_data_label(
                workbook,
                chart_id,
                series_index,
                point_index,
                member,
                value,
                args,
            ),
            RuntimeObjectKind::ChartGroup {
                workbook,
                chart_id,
                group_index,
                chart_object_parent,
            } => self.dispatch_set_chart_group(
                workbook,
                chart_id,
                group_index,
                chart_object_parent,
                member,
                value,
                args,
            ),
            RuntimeObjectKind::ChartGroupLines { kind, .. } => Err(OmError::unsupported(format!(
                "{}.{member} is not writable",
                kind.surface_name()
            ))),
            RuntimeObjectKind::Chart {
                workbook, chart_id, ..
            } => self.dispatch_set_chart(workbook, chart_id, member, value, args),
            RuntimeObjectKind::ChartTitle {
                workbook, chart_id, ..
            } => self.dispatch_set_chart_title(workbook, chart_id, member, value, args),
            RuntimeObjectKind::Legend {
                workbook, chart_id, ..
            } => self.dispatch_set_legend(workbook, chart_id, member, value, args),
            RuntimeObjectKind::LegendEntries { .. } => Err(OmError::unsupported(format!(
                "LegendEntries.{member} is not writable"
            ))),
            RuntimeObjectKind::LegendEntry { .. } => Err(OmError::unsupported(format!(
                "LegendEntry.{member} is not writable"
            ))),
            RuntimeObjectKind::LegendKey { .. } => Err(OmError::unsupported(format!(
                "LegendKey.{member} is not writable"
            ))),
            RuntimeObjectKind::DataTable {
                workbook, chart_id, ..
            } => self.dispatch_set_data_table(workbook, chart_id, member, value, args),
            RuntimeObjectKind::DataLabels {
                workbook,
                chart_id,
                series_index,
                ..
            } => {
                self.dispatch_set_data_labels(workbook, chart_id, series_index, member, value, args)
            }
            RuntimeObjectKind::Axis {
                workbook,
                chart_id,
                axis_index,
                ..
            } => self.dispatch_set_axis(workbook, chart_id, axis_index, member, value, args),
            RuntimeObjectKind::TickLabels {
                workbook,
                chart_id,
                axis_index,
                ..
            } => self.dispatch_set_tick_labels(workbook, chart_id, axis_index, member, value, args),
            RuntimeObjectKind::AxisTitle {
                workbook,
                chart_id,
                axis_index,
                ..
            } => self.dispatch_set_axis_title(workbook, chart_id, axis_index, member, value, args),
            RuntimeObjectKind::DisplayUnitLabel {
                workbook,
                chart_id,
                axis_index,
                ..
            } => self.dispatch_set_display_unit_label(
                workbook, chart_id, axis_index, member, value, args,
            ),
            RuntimeObjectKind::WorkbooksCollection => Err(OmError::unsupported(format!(
                "member {member} is not writable for this object handle"
            ))),
            RuntimeObjectKind::WorksheetsCollection { workbook, kind } => {
                self.dispatch_set_worksheets_collection(workbook, kind, member, value, args)
            }
        }
    }

    pub fn dispatch_invoke(
        &mut self,
        handle: ObjectHandle,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let object = self.runtime_object(handle)?;
        let focus_surface = Self::runtime_object_focus_surface(&object);
        if let Some(surface) = focus_surface
            && self.focus_member_declared(surface, member)
        {
            self.focus_member_supported(surface, member, false)?;
        }

        match object {
            RuntimeObjectKind::Application => self.dispatch_invoke_application(member, args),
            RuntimeObjectKind::WorksheetFunction => {
                self.dispatch_invoke_worksheet_function(member, args)
            }
            RuntimeObjectKind::WorkbooksCollection => self.dispatch_invoke_workbooks(member, args),
            RuntimeObjectKind::Workbook { workbook } => {
                self.dispatch_invoke_workbook(workbook, member, args)
            }
            RuntimeObjectKind::WorksheetsCollection { workbook, kind } => {
                self.dispatch_invoke_sheet_collection(workbook, kind, member, args)
            }
            RuntimeObjectKind::Worksheet { workbook, sheet_id } => {
                self.dispatch_invoke_worksheet(workbook, sheet_id, member, args)
            }
            RuntimeObjectKind::Range {
                workbook,
                range,
                projection,
            } => self.dispatch_invoke_range(workbook, range, projection, member, args),
            RuntimeObjectKind::Areas { workbook, range } => {
                self.dispatch_invoke_areas(workbook, range, member, args)
            }
            RuntimeObjectKind::Names { workbook, scope } => {
                self.dispatch_invoke_names(workbook, scope, member, args)
            }
            RuntimeObjectKind::Name { workbook, name_id } => {
                self.dispatch_invoke_name(workbook, name_id, member, args)
            }
            RuntimeObjectKind::ChartObjects {
                workbook,
                sheet_id,
                parent,
                chart_object_ids,
                ..
            } => self.dispatch_invoke_chart_objects(
                workbook,
                sheet_id,
                parent,
                chart_object_ids.as_deref(),
                member,
                args,
            ),
            RuntimeObjectKind::ChartObject {
                workbook,
                chart_object_id,
                parent,
            } => self.dispatch_invoke_chart_object(workbook, chart_object_id, parent, member, args),
            RuntimeObjectKind::ShapeRange { workbook, source } => {
                self.dispatch_invoke_shape_range(workbook, source, member, args)
            }
            RuntimeObjectKind::Chart {
                workbook,
                chart_id,
                chart_object_parent,
            } => self.dispatch_invoke_chart(
                workbook,
                chart_id,
                chart_object_parent,
                handle,
                member,
                args,
            ),
            RuntimeObjectKind::Axes {
                workbook,
                chart_id,
                chart_object_parent,
            } => self.dispatch_invoke_axes(workbook, chart_id, chart_object_parent, member, args),
            RuntimeObjectKind::ChartGroups {
                workbook,
                chart_id,
                shortcut,
                chart_object_parent,
            } => self.dispatch_invoke_chart_groups(
                workbook,
                chart_id,
                shortcut,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::ChartGroup {
                workbook,
                chart_id,
                group_index,
                chart_object_parent,
            } => self.dispatch_invoke_chart_group(
                workbook,
                chart_id,
                group_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::ChartGroupLines {
                workbook,
                chart_id,
                group_index,
                kind,
                chart_object_parent,
            } => self.dispatch_invoke_chart_group_lines(
                workbook,
                chart_id,
                group_index,
                kind,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::CategoryCollection {
                workbook,
                chart_id,
                group_index,
                full,
                chart_object_parent,
            } => self.dispatch_invoke_category_collection(
                workbook,
                chart_id,
                group_index,
                full,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::ChartCategory { .. } => Err(OmError::unsupported(format!(
                "ChartCategory.{member} is not implemented as a method"
            ))),
            RuntimeObjectKind::SeriesCollection {
                workbook,
                chart_id,
                axis_group_filter,
                group_index_filter,
                full,
                chart_object_parent,
            } => self.dispatch_invoke_series_collection(
                workbook,
                chart_id,
                axis_group_filter,
                group_index_filter,
                full,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::Series {
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
            } => self.dispatch_invoke_series(
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::Points {
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
            } => self.dispatch_invoke_points(
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::Point {
                workbook,
                chart_id,
                series_index,
                point_index,
                chart_object_parent,
            } => self.dispatch_invoke_point(
                workbook,
                chart_id,
                series_index,
                point_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::ChartArea {
                workbook,
                chart_id,
                chart_object_parent,
            } => self.dispatch_invoke_chart_area(
                workbook,
                chart_id,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::PlotArea {
                workbook,
                chart_id,
                chart_object_parent,
            } => self.dispatch_invoke_plot_area(
                workbook,
                chart_id,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::Axis {
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
            } => self.dispatch_invoke_axis(
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::ChartTitle {
                workbook,
                chart_id,
                chart_object_parent,
            } => self.dispatch_invoke_chart_title(
                workbook,
                chart_id,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::Legend {
                workbook,
                chart_id,
                chart_object_parent,
            } => self.dispatch_invoke_legend(workbook, chart_id, chart_object_parent, member, args),
            RuntimeObjectKind::LegendEntries {
                workbook,
                chart_id,
                chart_object_parent,
            } => match member {
                "Item" => self.dispatch_invoke_legend_entries(
                    workbook,
                    chart_id,
                    chart_object_parent,
                    member,
                    args,
                ),
                _ => Err(OmError::unsupported(format!(
                    "LegendEntries.{member} is not implemented as a method"
                ))),
            },
            RuntimeObjectKind::LegendEntry {
                workbook,
                chart_id,
                entry_index,
                chart_object_parent,
            } => self.dispatch_invoke_legend_entry(
                workbook,
                chart_id,
                entry_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::LegendKey { .. } => Err(OmError::unsupported(format!(
                "LegendKey.{member} is not implemented as a method"
            ))),
            RuntimeObjectKind::DataTable {
                workbook,
                chart_id,
                chart_object_parent,
            } => self.dispatch_invoke_data_table(
                workbook,
                chart_id,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::ChartFormat { .. } => Err(OmError::unsupported(format!(
                "member {member} is not implemented as a method for this format handle"
            ))),
            RuntimeObjectKind::ChartFormatChild {
                workbook,
                parent,
                kind,
            } => self.dispatch_invoke_chart_format_child(workbook, parent, kind, member, args),
            RuntimeObjectKind::PictureCrop { .. } => Err(OmError::unsupported(format!(
                "Crop.{member} is not implemented as a method"
            ))),
            RuntimeObjectKind::Border { .. } => Err(OmError::unsupported(format!(
                "Border.{member} is not implemented as a method"
            ))),
            RuntimeObjectKind::Adjustments { workbook, parent } => {
                self.dispatch_invoke_adjustments(workbook, parent, member, args)
            }
            RuntimeObjectKind::DataLabels {
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
            } => self.dispatch_invoke_data_labels_member(
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::LeaderLines {
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
            } => self.dispatch_invoke_leader_lines(
                workbook,
                chart_id,
                series_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::DataLabel {
                workbook,
                chart_id,
                series_index,
                point_index,
                chart_object_parent,
            } => self.dispatch_invoke_data_label(
                workbook,
                chart_id,
                series_index,
                point_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::Gridlines {
                workbook,
                chart_id,
                axis_index,
                major,
                chart_object_parent,
            } => self.dispatch_invoke_gridlines(
                workbook,
                chart_id,
                axis_index,
                major,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::AxisTitle {
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
            } => self.dispatch_invoke_axis_title(
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::DisplayUnitLabel {
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
            } => self.dispatch_invoke_display_unit_label(
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
                member,
                args,
            ),
            RuntimeObjectKind::TickLabels {
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
            } => self.dispatch_invoke_tick_labels(
                workbook,
                chart_id,
                axis_index,
                chart_object_parent,
                member,
                args,
            ),
        }
    }

    fn runtime_workbook(&self, workbook: WorkbookHandle) -> OmResult<&RuntimeWorkbook> {
        let WorkbookHandle(ObjectHandle(handle_value)) = workbook;
        if self.stale_objects.contains(&handle_value) {
            return Err(OmError::invalid_state("stale workbook handle"));
        }
        self.workbooks
            .get(&handle_value)
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown workbook handle"))
    }

    fn ensure_pivot_sheet_lifecycle_supported(
        runtime: &RuntimeWorkbook,
        operation: &str,
    ) -> OmResult<()> {
        if runtime.loaded.support_parts.pivot_inventory.is_empty() {
            return Ok(());
        }
        Err(OmError::unsupported(format!(
            "{operation} is not supported while preserving a pivot package graph"
        )))
    }

    fn runtime_workbook_mut(&mut self, workbook: WorkbookHandle) -> OmResult<&mut RuntimeWorkbook> {
        let WorkbookHandle(ObjectHandle(handle_value)) = workbook;
        if self.stale_objects.contains(&handle_value) {
            return Err(OmError::invalid_state("stale workbook handle"));
        }
        self.workbooks
            .get_mut(&handle_value)
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown workbook handle"))
    }

    fn begin_runtime_workbook_mutation(
        &mut self,
        target_workbook: WorkbookHandle,
    ) -> OmResult<RuntimeWorkbookMutationSnapshot> {
        let WorkbookHandle(ObjectHandle(target_handle_value)) = target_workbook;
        let prepared_target = self.runtime_workbook(target_workbook)?.clone();
        let snapshot = RuntimeWorkbookMutationSnapshot {
            target_handle_value,
            original_target: self
                .workbooks
                .insert(target_handle_value, prepared_target)
                .expect("validated target workbook must remain registered"),
            workbook_handles: self.workbooks.keys().copied().collect(),
            objects: self.objects.clone(),
            stale_objects: self.stale_objects.clone(),
            next_handle: self.next_handle,
            next_object_handle: self.next_object_handle,
            next_created_workbook_index: self.next_created_workbook_index,
            active_workbook: self.active_workbook,
            active_chart: self.active_chart,
            selection: self.selection,
            selection_range: self.selection_range.clone(),
            last_goto_selection: self.last_goto_selection,
            last_goto_range: self.last_goto_range.clone(),
            find_state: self.find_state.clone(),
            cut_copy_mode: self.cut_copy_mode,
            clipboard: self.clipboard.clone(),
        };
        Ok(snapshot)
    }

    fn rollback_runtime_workbook_mutation(&mut self, snapshot: RuntimeWorkbookMutationSnapshot) {
        self.workbooks
            .retain(|handle_value, _| snapshot.workbook_handles.contains(handle_value));
        self.workbooks
            .insert(snapshot.target_handle_value, snapshot.original_target);
        self.objects = snapshot.objects;
        self.stale_objects = snapshot.stale_objects;
        self.next_handle = snapshot.next_handle;
        self.next_object_handle = snapshot.next_object_handle;
        self.next_created_workbook_index = snapshot.next_created_workbook_index;
        self.active_workbook = snapshot.active_workbook;
        self.active_chart = snapshot.active_chart;
        self.selection = snapshot.selection;
        self.selection_range = snapshot.selection_range;
        self.last_goto_selection = snapshot.last_goto_selection;
        self.last_goto_range = snapshot.last_goto_range;
        self.find_state = snapshot.find_state;
        self.cut_copy_mode = snapshot.cut_copy_mode;
        self.clipboard = snapshot.clipboard;
    }

    fn runtime_object(&self, handle: ObjectHandle) -> OmResult<RuntimeObjectKind> {
        if let Some(object) = self.objects.get(&handle.0).cloned() {
            return Ok(object);
        }
        if self.stale_objects.contains(&handle.0) {
            return Err(OmError::invalid_state("stale object handle"));
        }
        Err(OmError::new(OmErrorCode::NotFound, "unknown object handle"))
    }

    fn register_object(&mut self, object: RuntimeObjectKind) -> ObjectHandle {
        let handle = ObjectHandle(self.next_object_handle);
        self.next_object_handle += 1;
        self.objects.insert(handle.0, object);
        handle
    }

    fn set_headless_copy_mode(&mut self) {
        self.cut_copy_mode = Some(XL_COPY);
        self.clipboard = None;
    }

    fn set_headless_cut_mode(&mut self) {
        self.cut_copy_mode = Some(XL_CUT);
        self.clipboard = None;
    }

    fn runtime_object_focus_surface(object: &RuntimeObjectKind) -> Option<&'static str> {
        match object {
            RuntimeObjectKind::WorksheetFunction => Some("WorksheetFunction"),
            RuntimeObjectKind::ChartObjects { .. } => Some("ChartObjects"),
            RuntimeObjectKind::ChartObject { .. } => Some("ChartObject"),
            RuntimeObjectKind::ShapeRange { .. } => Some("ShapeRange"),
            RuntimeObjectKind::Chart { .. } => Some("Chart"),
            RuntimeObjectKind::ChartArea { .. } => Some("ChartArea"),
            RuntimeObjectKind::PlotArea { .. } => Some("PlotArea"),
            RuntimeObjectKind::ChartTitle { .. } => Some("ChartTitle"),
            RuntimeObjectKind::Legend { .. } => Some("Legend"),
            RuntimeObjectKind::LegendEntries { .. } => Some("LegendEntries"),
            RuntimeObjectKind::LegendEntry { .. } => Some("LegendEntry"),
            RuntimeObjectKind::LegendKey { .. } => Some("LegendKey"),
            RuntimeObjectKind::DataTable { .. } => Some("DataTable"),
            RuntimeObjectKind::ChartFormat { .. } => Some("ChartFormat"),
            RuntimeObjectKind::Adjustments { .. } => Some("Adjustments"),
            RuntimeObjectKind::ChartFormatChild { kind, .. } => Some(kind.surface_name()),
            RuntimeObjectKind::PictureCrop { .. } => Some("Crop"),
            RuntimeObjectKind::Border { .. } => Some("Border"),
            RuntimeObjectKind::DataLabels { .. } => Some("DataLabels"),
            RuntimeObjectKind::LeaderLines { .. } => Some("LeaderLines"),
            RuntimeObjectKind::DataLabel { .. } => Some("DataLabel"),
            RuntimeObjectKind::ChartGroups { .. } => Some("ChartGroups"),
            RuntimeObjectKind::ChartGroup { .. } => Some("ChartGroup"),
            RuntimeObjectKind::ChartGroupLines { kind, .. } => Some(kind.surface_name()),
            RuntimeObjectKind::CategoryCollection { .. } => Some("CategoryCollection"),
            RuntimeObjectKind::ChartCategory { .. } => Some("ChartCategory"),
            RuntimeObjectKind::Axes { .. } => Some("Axes"),
            RuntimeObjectKind::Axis { .. } => Some("Axis"),
            RuntimeObjectKind::TickLabels { .. } => Some("TickLabels"),
            RuntimeObjectKind::AxisTitle { .. } => Some("AxisTitle"),
            RuntimeObjectKind::DisplayUnitLabel { .. } => Some("DisplayUnitLabel"),
            RuntimeObjectKind::Gridlines { .. } => Some("Gridlines"),
            RuntimeObjectKind::SeriesCollection { .. } => Some("SeriesCollection"),
            RuntimeObjectKind::Series { .. } => Some("Series"),
            RuntimeObjectKind::Points { .. } => Some("Points"),
            RuntimeObjectKind::Point { .. } => Some("Point"),
            _ => None,
        }
    }

    fn focus_member_declared(&self, surface: &str, member: &str) -> bool {
        self.dispatch_registry
            .focus_surfaces
            .iter()
            .find(|entry| entry.name == surface)
            .is_some_and(|entry| entry.members.iter().any(|entry| entry.name == member))
    }

    fn focus_member_supported(&self, surface: &str, member: &str, write: bool) -> OmResult<()> {
        if write
            && matches!(
                (surface, member),
                (
                    "Name",
                    "Name"
                        | "Visible"
                        | "RefersTo"
                        | "RefersToLocal"
                        | "RefersToR1C1"
                        | "RefersToR1C1Local"
                ) | (
                    "PlotArea",
                    "Left"
                        | "Top"
                        | "Width"
                        | "Height"
                        | "InsideLeft"
                        | "InsideTop"
                        | "InsideWidth"
                        | "InsideHeight"
                )
            )
        {
            return Ok(());
        }
        if !write
            && matches!(
                (surface, member),
                ("Application" | "Workbook" | "Worksheet", "Names")
                    | ("Application", "WorksheetFunction")
                    | (
                        "Workbook" | "Worksheet",
                        "PrintPreview" | "PrintOut" | "CheckSpelling" | "ExportAsFixedFormat"
                    )
                    | ("Worksheet", "Paste" | "PasteSpecial")
                    | ("Range", "CopyPicture")
                    | ("Application", "ActiveChart")
                    | ("Worksheet", "ChartObjects")
                    | (
                        "Names",
                        "Count" | "Item" | "Add" | "Creator" | "Application" | "Parent"
                    )
                    | (
                        "Sheets",
                        "Count"
                            | "Item"
                            | "Add"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Visible"
                            | "Delete"
                            | "Copy"
                            | "Move"
                            | "PrintPreview"
                            | "PrintOut"
                            | "Select"
                    )
                    | (
                        "Charts",
                        "Count"
                            | "Item"
                            | "Add"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Visible"
                            | "Delete"
                            | "Copy"
                            | "Move"
                            | "PrintPreview"
                            | "PrintOut"
                            | "Select"
                    )
                    | (
                        "Name",
                        "Name"
                            | "RefersTo"
                            | "RefersToLocal"
                            | "RefersToR1C1"
                            | "RefersToR1C1Local"
                            | "RefersToRange"
                            | "Visible"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Delete"
                    )
                    | ("WorksheetFunction", "Application" | "Creator" | "Parent")
                    | (
                        "ChartObjects",
                        "Count"
                            | "Item"
                            | "Add"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Left"
                            | "Top"
                            | "Width"
                            | "Height"
                            | "Placement"
                            | "Visible"
                            | "ProtectChartObject"
                            | "PrintObject"
                            | "Locked"
                            | "RoundedCorners"
                            | "ShapeRange"
                            | "Select"
                            | "BringToFront"
                            | "Copy"
                            | "Cut"
                            | "Duplicate"
                            | "CopyPicture"
                            | "Delete"
                            | "SendToBack"
                    )
                    | (
                        "ChartObject",
                        "Name"
                            | "Chart"
                            | "Index"
                            | "ZOrder"
                            | "Placement"
                            | "Left"
                            | "Top"
                            | "Width"
                            | "Height"
                            | "Visible"
                            | "OnAction"
                            | "PrintObject"
                            | "Locked"
                            | "ProtectChartObject"
                            | "RoundedCorners"
                            | "ShapeRange"
                            | "TopLeftCell"
                            | "BottomRightCell"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Activate"
                            | "Select"
                            | "BringToFront"
                            | "Copy"
                            | "Cut"
                            | "Duplicate"
                            | "CopyPicture"
                            | "Delete"
                            | "SendToBack"
                            | "IncrementLeft"
                            | "IncrementTop"
                            | "IncrementRotation"
                            | "ScaleWidth"
                            | "ScaleHeight"
                    )
                    | (
                        "ShapeRange",
                        "Count"
                            | "Item"
                            | "Name"
                            | "Chart"
                            | "Index"
                            | "ID"
                            | "Type"
                            | "AutoShapeType"
                            | "AlternativeText"
                            | "Title"
                            | "HasChart"
                            | "HasSmartArt"
                            | "LockAspectRatio"
                            | "Rotation"
                            | "HorizontalFlip"
                            | "VerticalFlip"
                            | "ZOrder"
                            | "ZOrderPosition"
                            | "Placement"
                            | "Left"
                            | "Top"
                            | "Width"
                            | "Height"
                            | "Visible"
                            | "OnAction"
                            | "PrintObject"
                            | "Locked"
                            | "ProtectChartObject"
                            | "RoundedCorners"
                            | "TopLeftCell"
                            | "BottomRightCell"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Copy"
                            | "Cut"
                            | "Duplicate"
                            | "CopyPicture"
                            | "Delete"
                            | "Flip"
                            | "Select"
                            | "IncrementLeft"
                            | "IncrementTop"
                            | "IncrementRotation"
                            | "ScaleWidth"
                            | "ScaleHeight"
                    )
                    | (
                        "Chart",
                        "Name"
                            | "ChartType"
                            | "ChartStyle"
                            | "Index"
                            | "BarShape"
                            | "Elevation"
                            | "HeightPercent"
                            | "Rotation"
                            | "DepthPercent"
                            | "GapDepth"
                            | "Perspective"
                            | "RightAngleAxes"
                            | "DisplayBlanksAs"
                            | "PlotVisibleOnly"
                            | "ShowDataLabelsOverMaximum"
                            | "ProtectContents"
                            | "ProtectDrawingObjects"
                            | "ProtectData"
                            | "ProtectFormatting"
                            | "ProtectSelection"
                            | "ProtectionMode"
                            | "ChartArea"
                            | "PlotArea"
                            | "HasTitle"
                            | "ChartTitle"
                            | "HasDataTable"
                            | "DataTable"
                            | "HasAxis"
                            | "HasLegend"
                            | "Legend"
                            | "ChartGroups"
                            | "AreaGroups"
                            | "BarGroups"
                            | "ColumnGroups"
                            | "DoughnutGroups"
                            | "LineGroups"
                            | "PieGroups"
                            | "RadarGroups"
                            | "SurfaceGroups"
                            | "XYGroups"
                            | "Axes"
                            | "SeriesCollection"
                            | "FullSeriesCollection"
                            | "ChartObjects"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Next"
                            | "Previous"
                            | "Visible"
                            | "Activate"
                            | "Select"
                            | "Copy"
                            | "Move"
                            | "Protect"
                            | "Unprotect"
                            | "Refresh"
                            | "CheckSpelling"
                            | "Deselect"
                            | "ClearToMatchColorStyle"
                            | "ClearToMatchStyle"
                            | "ApplyLayout"
                            | "ApplyCustomType"
                            | "SetSourceData"
                            | "Location"
                            | "ChartWizard"
                            | "ApplyDataLabels"
                            | "ApplyChartTemplate"
                            | "SaveChartTemplate"
                            | "SetDefaultChart"
                            | "SetBackgroundPicture"
                            | "Paste"
                            | "Evaluate"
                            | "CopyPicture"
                            | "SetElement"
                            | "Export"
                            | "ExportAsFixedFormat"
                            | "PrintPreview"
                            | "PrintOut"
                            | "Delete"
                    )
                    | (
                        "ChartArea",
                        "Name"
                            | "Format"
                            | "Border"
                            | "Left"
                            | "Top"
                            | "Width"
                            | "Height"
                            | "RoundedCorners"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Copy"
                            | "Clear"
                            | "ClearFormats"
                            | "ClearContents"
                    )
                    | (
                        "PlotArea",
                        "Name"
                            | "Format"
                            | "Border"
                            | "Left"
                            | "Top"
                            | "Width"
                            | "Height"
                            | "InsideLeft"
                            | "InsideTop"
                            | "InsideWidth"
                            | "InsideHeight"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Copy"
                            | "Clear"
                            | "ClearFormats"
                            | "ClearContents"
                    )
                    | (
                        "ChartTitle",
                        "Name"
                            | "Format"
                            | "Border"
                            | "Text"
                            | "Caption"
                            | "Left"
                            | "Top"
                            | "Width"
                            | "Height"
                            | "Orientation"
                            | "ReadingOrder"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Delete"
                    )
                    | (
                        "Legend",
                        "Name"
                            | "Format"
                            | "Border"
                            | "LegendEntries"
                            | "Position"
                            | "IncludeInLayout"
                            | "Left"
                            | "Top"
                            | "Width"
                            | "Height"
                            | "Orientation"
                            | "ReadingOrder"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Clear"
                            | "Delete"
                    )
                    | (
                        "LegendEntries",
                        "Count" | "Item" | "Creator" | "Application" | "Parent"
                    )
                    | (
                        "LegendEntry",
                        "Index"
                            | "Format"
                            | "LegendKey"
                            | "Left"
                            | "Top"
                            | "Width"
                            | "Height"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                    )
                    | (
                        "LegendKey",
                        "Format"
                            | "Border"
                            | "Left"
                            | "Top"
                            | "Width"
                            | "Height"
                            | "Creator"
                            | "Application"
                            | "Parent"
                    )
                    | (
                        "DataTable",
                        "HasBorderHorizontal"
                            | "HasBorderVertical"
                            | "HasBorderOutline"
                            | "ShowLegendKey"
                            | "Format"
                            | "Border"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Delete"
                    )
                    | (
                        "ChartFormat",
                        "Creator"
                            | "Application"
                            | "Adjustments"
                            | "AutoShapeType"
                            | "Parent"
                            | "Fill"
                            | "Glow"
                            | "Line"
                            | "PictureFormat"
                            | "Shadow"
                            | "SoftEdge"
                            | "TextFrame2"
                            | "ThreeD"
                    )
                    | (
                        "Adjustments",
                        "Application" | "Count" | "Creator" | "Item" | "Parent"
                    )
                    | (
                        "FillFormat",
                        "Creator" | "Application" | "Parent" | "Visible" | "Transparency"
                    )
                    | (
                        "GlowFormat",
                        "Creator"
                            | "Application"
                            | "Parent"
                            | "Radius"
                            | "Transparency"
                            | "Visible"
                    )
                    | (
                        "LineFormat",
                        "Creator"
                            | "Application"
                            | "Parent"
                            | "BeginArrowheadLength"
                            | "BeginArrowheadStyle"
                            | "BeginArrowheadWidth"
                            | "DashStyle"
                            | "EndArrowheadLength"
                            | "EndArrowheadStyle"
                            | "EndArrowheadWidth"
                            | "InsetPen"
                            | "Style"
                            | "Transparency"
                            | "Visible"
                            | "Weight"
                    )
                    | (
                        "PictureFormat",
                        "Creator"
                            | "Application"
                            | "Parent"
                            | "Brightness"
                            | "ColorType"
                            | "Contrast"
                            | "Crop"
                            | "IncrementBrightness"
                            | "IncrementContrast"
                            | "CropLeft"
                            | "CropTop"
                            | "CropRight"
                            | "CropBottom"
                            | "TransparentBackground"
                            | "TransparencyColor"
                    )
                    | (
                        "ShadowFormat",
                        "Creator"
                            | "Application"
                            | "Parent"
                            | "Blur"
                            | "Obscured"
                            | "OffsetX"
                            | "OffsetY"
                            | "Size"
                            | "Visible"
                            | "Transparency"
                    )
                    | (
                        "SoftEdgeFormat",
                        "Creator" | "Application" | "Parent" | "Radius" | "Type"
                    )
                    | (
                        "TextFrame2",
                        "Creator"
                            | "Application"
                            | "Parent"
                            | "AutoSize"
                            | "HasText"
                            | "HorizontalAnchor"
                            | "MarginBottom"
                            | "MarginLeft"
                            | "MarginRight"
                            | "MarginTop"
                            | "NoTextRotation"
                            | "Orientation"
                            | "VerticalAnchor"
                            | "WordWrap"
                    )
                    | (
                        "ThreeDFormat",
                        "Creator"
                            | "Application"
                            | "Parent"
                            | "BevelBottomDepth"
                            | "BevelBottomInset"
                            | "BevelTopDepth"
                            | "BevelTopInset"
                            | "ContourWidth"
                            | "Depth"
                            | "FieldOfView"
                            | "LightAngle"
                            | "Perspective"
                            | "ProjectText"
                            | "RotationX"
                            | "RotationY"
                            | "RotationZ"
                            | "Visible"
                            | "Z"
                    )
                    | (
                        "ChartGroups",
                        "Count" | "Item" | "Creator" | "Application" | "Parent"
                    )
                    | (
                        "ChartGroup",
                        "ChartType"
                            | "Index"
                            | "AxisGroup"
                            | "SeriesLines"
                            | "DropLines"
                            | "HiLoLines"
                            | "UpBars"
                            | "DownBars"
                            | "RadarAxisLabels"
                            | "VaryByCategories"
                            | "GapWidth"
                            | "Overlap"
                            | "HasRadarAxisLabels"
                            | "HasSeriesLines"
                            | "HasDropLines"
                            | "HasHiLoLines"
                            | "HasUpDownBars"
                            | "FirstSliceAngle"
                            | "Explosion"
                            | "BubbleScale"
                            | "ShowNegativeBubbles"
                            | "Has3DShading"
                            | "DoughnutHoleSize"
                            | "SecondPlotSize"
                            | "SizeRepresents"
                            | "SplitType"
                            | "SplitValue"
                            | "SeriesCollection"
                            | "CategoryCollection"
                            | "FullCategoryCollection"
                            | "Creator"
                            | "Application"
                            | "Parent"
                    )
                    | (
                        "CategoryCollection",
                        "Count" | "Item" | "Creator" | "Application" | "Parent"
                    )
                    | (
                        "ChartCategory",
                        "Name" | "Index" | "IsFiltered" | "Creator" | "Application" | "Parent"
                    )
                    | (
                        "SeriesLines",
                        "Name"
                            | "Format"
                            | "Border"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Delete"
                            | "ClearFormats"
                            | "Copy"
                    )
                    | (
                        "DropLines",
                        "Name"
                            | "Format"
                            | "Border"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Delete"
                            | "ClearFormats"
                            | "Copy"
                    )
                    | (
                        "HiLoLines",
                        "Name"
                            | "Format"
                            | "Border"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Delete"
                            | "ClearFormats"
                            | "Copy"
                    )
                    | (
                        "UpBars",
                        "Name"
                            | "Format"
                            | "Border"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Delete"
                            | "ClearFormats"
                            | "Copy"
                    )
                    | (
                        "DownBars",
                        "Name"
                            | "Format"
                            | "Border"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Delete"
                            | "ClearFormats"
                            | "Copy"
                    )
                    | (
                        "Axes",
                        "Count" | "Item" | "Creator" | "Application" | "Parent"
                    )
                    | (
                        "Axis",
                        "Type"
                            | "Format"
                            | "AxisGroup"
                            | "AxisBetweenCategories"
                            | "CategoryType"
                            | "DisplayUnit"
                            | "DisplayUnitCustom"
                            | "HasDisplayUnitLabel"
                            | "DisplayUnitLabel"
                            | "BaseUnit"
                            | "BaseUnitIsAuto"
                            | "HasTitle"
                            | "HasMajorGridlines"
                            | "HasMinorGridlines"
                            | "MajorGridlines"
                            | "MinorGridlines"
                            | "AxisTitle"
                            | "ReversePlotOrder"
                            | "ScaleType"
                            | "LogBase"
                            | "Crosses"
                            | "CrossesAt"
                            | "MinimumScale"
                            | "MaximumScale"
                            | "MajorUnit"
                            | "MinorUnit"
                            | "MinimumScaleIsAuto"
                            | "MaximumScaleIsAuto"
                            | "MajorUnitIsAuto"
                            | "MinorUnitIsAuto"
                            | "MajorUnitScale"
                            | "MinorUnitScale"
                            | "MajorTickMark"
                            | "MinorTickMark"
                            | "TickLabelPosition"
                            | "TickLabels"
                            | "TickLabelSpacing"
                            | "TickLabelSpacingIsAuto"
                            | "TickMarkSpacing"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Delete"
                    )
                    | (
                        "TickLabels",
                        "Name"
                            | "AutoScaleFont"
                            | "Depth"
                            | "Format"
                            | "NumberFormat"
                            | "NumberFormatLocal"
                            | "MultiLevel"
                            | "NumberFormatLinked"
                            | "Offset"
                            | "Orientation"
                            | "ReadingOrder"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Delete"
                    )
                    | (
                        "Gridlines",
                        "Name"
                            | "Format"
                            | "Border"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Delete"
                    )
                    | (
                        "DisplayUnitLabel",
                        "Name"
                            | "Format"
                            | "Border"
                            | "Text"
                            | "Caption"
                            | "Left"
                            | "Top"
                            | "Width"
                            | "Height"
                            | "Orientation"
                            | "ReadingOrder"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Delete"
                    )
                    | (
                        "AxisTitle",
                        "Name"
                            | "Format"
                            | "Border"
                            | "Text"
                            | "Caption"
                            | "Left"
                            | "Top"
                            | "Width"
                            | "Height"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Delete"
                    )
                    | (
                        "SeriesCollection",
                        "Count"
                            | "Item"
                            | "NewSeries"
                            | "Add"
                            | "Creator"
                            | "Application"
                            | "Parent"
                    )
                    | (
                        "Series",
                        "Name"
                            | "Format"
                            | "ChartType"
                            | "Values"
                            | "XValues"
                            | "BubbleSizes"
                            | "BarShape"
                            | "Smooth"
                            | "MarkerStyle"
                            | "MarkerSize"
                            | "Formula"
                            | "AxisGroup"
                            | "HasDataLabels"
                            | "HasLeaderLines"
                            | "LeaderLines"
                            | "DataLabels"
                            | "Points"
                            | "PlotOrder"
                            | "InvertIfNegative"
                            | "IsFiltered"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "ApplyDataLabels"
                            | "ClearFormats"
                            | "Copy"
                            | "Paste"
                            | "Delete"
                    )
                    | (
                        "LeaderLines",
                        "Format"
                            | "Border"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Select"
                            | "Delete"
                    )
                    | (
                        "DataLabels",
                        "Name"
                            | "Format"
                            | "Border"
                            | "Count"
                            | "Item"
                            | "Type"
                            | "ShowLegendKey"
                            | "HasLeaderLines"
                            | "ShowSeriesName"
                            | "ShowCategoryName"
                            | "ShowValue"
                            | "ShowPercentage"
                            | "ShowBubbleSize"
                            | "NumberFormat"
                            | "NumberFormatLocal"
                            | "NumberFormatLinked"
                            | "Position"
                            | "Separator"
                            | "Orientation"
                            | "ReadingOrder"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Delete"
                            | "Propagate"
                            | "Select"
                            | "ClearFormats"
                    )
                    | (
                        "DataLabel",
                        "Name"
                            | "Format"
                            | "Border"
                            | "Index"
                            | "Type"
                            | "ShowLegendKey"
                            | "HasLeaderLines"
                            | "ShowSeriesName"
                            | "ShowCategoryName"
                            | "ShowValue"
                            | "ShowPercentage"
                            | "ShowBubbleSize"
                            | "NumberFormat"
                            | "NumberFormatLocal"
                            | "NumberFormatLinked"
                            | "Position"
                            | "Separator"
                            | "Orientation"
                            | "ReadingOrder"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "Delete"
                            | "Select"
                            | "ClearFormats"
                    )
                    | (
                        "Points",
                        "Count" | "Item" | "Creator" | "Application" | "Parent"
                    )
                    | (
                        "Point",
                        "Name"
                            | "Format"
                            | "Border"
                            | "Index"
                            | "Explosion"
                            | "HasDataLabel"
                            | "DataLabel"
                            | "Creator"
                            | "Application"
                            | "Parent"
                            | "ApplyDataLabels"
                            | "Copy"
                            | "Select"
                            | "ClearFormats"
                    )
            )
        {
            return Ok(());
        }

        let Some(surface_entry) = self
            .dispatch_registry
            .focus_surfaces
            .iter()
            .find(|entry| entry.name == surface)
        else {
            return Err(OmError::unsupported(format!(
                "surface {surface} is not available in the pinned OM registry"
            )));
        };
        let Some(member_entry) = surface_entry
            .members
            .iter()
            .find(|entry| entry.name == member)
        else {
            return Err(OmError::new(
                OmErrorCode::NotFound,
                format!("member {surface}.{member} is not available in the pinned OM registry"),
            ));
        };
        if matches!(member_entry.support, SupportState::Unsupported) {
            return Err(OmError::unsupported(format!(
                "member {surface}.{member} is marked unsupported in the pinned OM registry"
            )));
        };
        if write
            && !matches!(
                member_entry.access,
                AccessMode::Write | AccessMode::Readwrite
            )
        {
            return Err(OmError::unsupported(format!(
                "member {surface}.{member} is not writable in the pinned OM registry"
            )));
        }
        Ok(())
    }

    fn evaluate_formula_expression(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        expression: &str,
        context: &str,
    ) -> OmResult<OmValue> {
        let calc_context = self.calc_context(workbook)?;
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        let mut evaluator = FormulaEvaluator::new(state, &calc_context);
        let result = evaluator.evaluate_formula_text(sheet_id, expression, None);
        self.commit_calc_context(&calc_context);
        match result {
            Ok(value) => Ok(OmValue::from(value)),
            Err(error) => match error.into_cell_value() {
                Some(value) => Ok(OmValue::from(value)),
                None => Err(OmError::unsupported(format!(
                    "{context} formula is not supported"
                ))),
            },
        }
    }

    fn sheet_collection_ids_in_order(
        &self,
        workbook: WorkbookHandle,
        collection_kind: RuntimeSheetCollectionKind,
    ) -> OmResult<Vec<SheetId>> {
        let runtime = self.runtime_workbook(workbook)?;
        Ok(runtime
            .loaded
            .state
            .worksheets()
            .iter()
            .filter(|worksheet| collection_kind.includes(worksheet.kind))
            .map(|worksheet| worksheet.id)
            .collect())
    }

    fn ensure_sheet_block_can_be_deleted_from_workbook(
        &self,
        workbook: WorkbookHandle,
        sheet_ids: &[SheetId],
    ) -> OmResult<()> {
        let runtime = self.runtime_workbook(workbook)?;
        if runtime.read_only {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "cannot modify a read-only workbook",
            ));
        }
        if sheet_ids.is_empty() {
            return Ok(());
        }
        let deleting_sheet_ids = sheet_ids.iter().copied().collect::<BTreeSet<_>>();
        if runtime.loaded.state.worksheets().len() <= deleting_sheet_ids.len() {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "cannot delete every sheet in a workbook",
            ));
        }
        let visible_sheet_remains = runtime.loaded.state.worksheets().iter().any(|worksheet| {
            worksheet.visibility == SheetVisibility::Visible
                && !deleting_sheet_ids.contains(&worksheet.id)
        });
        if !visible_sheet_remains {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "cannot delete the last visible worksheet in a workbook",
            ));
        }
        Ok(())
    }

    fn copy_sheet_block_to_workbook(
        &mut self,
        workbook: WorkbookHandle,
        sheet_ids: &[SheetId],
        target_workbook: WorkbookHandle,
        base_insertion_index: usize,
        operation: &str,
    ) -> OmResult<Vec<SheetId>> {
        let snapshot = self.begin_runtime_workbook_mutation(target_workbook)?;
        let result = (|| {
            let mut copied_sheet_ids = Vec::with_capacity(sheet_ids.len());
            for (offset, sheet_id) in sheet_ids.iter().copied().enumerate() {
                let insertion_index =
                    base_insertion_index.checked_add(offset).ok_or_else(|| {
                        OmError::invalid_argument(format!("{operation} target index is too large"))
                    })?;
                let copied_sheet = self.copy_basic_worksheet_to_workbook(
                    workbook,
                    sheet_id,
                    target_workbook,
                    insertion_index,
                )?;
                let RuntimeObjectKind::Worksheet {
                    sheet_id: copied_sheet_id,
                    ..
                } = self.runtime_object(copied_sheet.0)?
                else {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        format!("{operation} did not create a sheet"),
                    ));
                };
                copied_sheet_ids.push(copied_sheet_id);
            }
            Ok(copied_sheet_ids)
        })();

        if result.is_err() {
            self.rollback_runtime_workbook_mutation(snapshot);
        }

        result
    }

    fn create_workbook_from_sheet_block(
        &mut self,
        workbook: WorkbookHandle,
        sheet_ids: &[SheetId],
        operation: &str,
    ) -> OmResult<(WorkbookHandle, Vec<SheetId>)> {
        let source_sheet_names = sheet_ids
            .iter()
            .copied()
            .map(|sheet_id| {
                self.worksheet_model(workbook, sheet_id)
                    .map(|worksheet| worksheet.name.clone())
            })
            .collect::<OmResult<Vec<_>>>()?;
        let copied_workbook = self.create_workbook()?;
        let default_sheet_id = self
            .runtime_workbook(copied_workbook)?
            .loaded
            .state
            .worksheets()
            .first()
            .map(|worksheet| worksheet.id)
            .ok_or_else(|| OmError::new(OmErrorCode::InvalidState, "workbook has no worksheets"))?;
        let base_insertion_index = self
            .runtime_workbook(copied_workbook)?
            .loaded
            .state
            .worksheets()
            .len();
        let copied_sheet_ids = self.copy_sheet_block_to_workbook(
            workbook,
            sheet_ids,
            copied_workbook,
            base_insertion_index,
            operation,
        )?;
        self.delete_worksheet(copied_workbook, default_sheet_id, false)?;
        for (copied_sheet_id, source_name) in copied_sheet_ids
            .iter()
            .copied()
            .zip(source_sheet_names.into_iter())
        {
            let copied_sheet = self.register_worksheet_handle(copied_workbook, copied_sheet_id);
            self.dispatch_set(copied_sheet.0, "Name", OmValue::Text(source_name), &[])?;
        }
        let active_sheet_id = copied_sheet_ids
            .first()
            .copied()
            .ok_or_else(|| OmError::new(OmErrorCode::InvalidState, "no sheets copied"))?;
        self.set_selection(copied_workbook, active_sheet_id, Rect::single_cell(1, 1));
        Ok((copied_workbook, copied_sheet_ids))
    }

    fn worksheet_placement_index(
        &self,
        workbook: WorkbookHandle,
        before: Option<&OmValue>,
        after: Option<&OmValue>,
        operation: &str,
    ) -> OmResult<Option<usize>> {
        if matches!(before, Some(value) if !om_value_is_omitted(value))
            && matches!(after, Some(value) if !om_value_is_omitted(value))
        {
            return Err(OmError::invalid_argument(format!(
                "{operation} cannot specify both Before and After"
            )));
        }
        if let Some(value) = before.filter(|value| !om_value_is_omitted(value)) {
            let worksheet_index = match value {
                OmValue::Object(handle) => {
                    let (target_workbook, sheet_id) =
                        self.placement_sheet_object(*handle, operation, "Before")?;
                    if target_workbook != workbook {
                        return Err(OmError::invalid_argument(format!(
                            "{operation} Before sheet must belong to the same workbook"
                        )));
                    }
                    self.runtime_workbook(workbook)?
                        .loaded
                        .state
                        .worksheets()
                        .iter()
                        .position(|worksheet| worksheet.id == sheet_id)
                }
                OmValue::Number(index) => {
                    let label = format!("{operation} Before index");
                    let index = coerce_positive_index(*index, &label)?;
                    Some(index as usize - 1)
                }
                OmValue::Text(name) => self
                    .runtime_workbook(workbook)?
                    .loaded
                    .state
                    .worksheets()
                    .iter()
                    .position(|worksheet| worksheet.name.eq_ignore_ascii_case(name)),
                _ => {
                    return Err(OmError::type_mismatch(format!(
                        "{operation} Before expects a Worksheet object, numeric index, or worksheet name when provided"
                    )));
                }
            };
            return worksheet_index
                .map(Some)
                .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"));
        }
        if let Some(value) = after.filter(|value| !om_value_is_omitted(value)) {
            let worksheet_index = match value {
                OmValue::Object(handle) => {
                    let (target_workbook, sheet_id) =
                        self.placement_sheet_object(*handle, operation, "After")?;
                    if target_workbook != workbook {
                        return Err(OmError::invalid_argument(format!(
                            "{operation} After sheet must belong to the same workbook"
                        )));
                    }
                    self.runtime_workbook(workbook)?
                        .loaded
                        .state
                        .worksheets()
                        .iter()
                        .position(|worksheet| worksheet.id == sheet_id)
                }
                OmValue::Number(index) => {
                    let label = format!("{operation} After index");
                    let index = coerce_positive_index(*index, &label)?;
                    Some(index as usize - 1)
                }
                OmValue::Text(name) => self
                    .runtime_workbook(workbook)?
                    .loaded
                    .state
                    .worksheets()
                    .iter()
                    .position(|worksheet| worksheet.name.eq_ignore_ascii_case(name)),
                _ => {
                    return Err(OmError::type_mismatch(format!(
                        "{operation} After expects a Worksheet object, numeric index, or worksheet name when provided"
                    )));
                }
            };
            return worksheet_index
                .map(|index| Some(index + 1))
                .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"));
        }

        Ok(None)
    }

    fn worksheet_placement_target(
        &self,
        workbook: WorkbookHandle,
        before: Option<&OmValue>,
        after: Option<&OmValue>,
        operation: &str,
    ) -> OmResult<Option<(WorkbookHandle, usize)>> {
        if matches!(before, Some(value) if !om_value_is_omitted(value))
            && matches!(after, Some(value) if !om_value_is_omitted(value))
        {
            return Err(OmError::invalid_argument(format!(
                "{operation} cannot specify both Before and After"
            )));
        }
        if let Some(value) = before.filter(|value| !om_value_is_omitted(value)) {
            let (target_workbook, worksheet_index) = match value {
                OmValue::Object(handle) => {
                    let (target_workbook, sheet_id) =
                        self.placement_sheet_object(*handle, operation, "Before")?;
                    (
                        target_workbook,
                        self.runtime_workbook(target_workbook)?
                            .loaded
                            .state
                            .worksheets()
                            .iter()
                            .position(|worksheet| worksheet.id == sheet_id),
                    )
                }
                OmValue::Number(index) => {
                    let label = format!("{operation} Before index");
                    let index = coerce_positive_index(*index, &label)?;
                    (workbook, Some(index as usize - 1))
                }
                OmValue::Text(name) => (
                    workbook,
                    self.runtime_workbook(workbook)?
                        .loaded
                        .state
                        .worksheets()
                        .iter()
                        .position(|worksheet| worksheet.name.eq_ignore_ascii_case(name)),
                ),
                _ => {
                    return Err(OmError::type_mismatch(format!(
                        "{operation} Before expects a Worksheet object, numeric index, or worksheet name when provided"
                    )));
                }
            };
            return worksheet_index
                .map(|index| Some((target_workbook, index)))
                .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"));
        }
        if let Some(value) = after.filter(|value| !om_value_is_omitted(value)) {
            let (target_workbook, worksheet_index) = match value {
                OmValue::Object(handle) => {
                    let (target_workbook, sheet_id) =
                        self.placement_sheet_object(*handle, operation, "After")?;
                    (
                        target_workbook,
                        self.runtime_workbook(target_workbook)?
                            .loaded
                            .state
                            .worksheets()
                            .iter()
                            .position(|worksheet| worksheet.id == sheet_id),
                    )
                }
                OmValue::Number(index) => {
                    let label = format!("{operation} After index");
                    let index = coerce_positive_index(*index, &label)?;
                    (workbook, Some(index as usize - 1))
                }
                OmValue::Text(name) => (
                    workbook,
                    self.runtime_workbook(workbook)?
                        .loaded
                        .state
                        .worksheets()
                        .iter()
                        .position(|worksheet| worksheet.name.eq_ignore_ascii_case(name)),
                ),
                _ => {
                    return Err(OmError::type_mismatch(format!(
                        "{operation} After expects a Worksheet object, numeric index, or worksheet name when provided"
                    )));
                }
            };
            return worksheet_index
                .map(|index| Some((target_workbook, index + 1)))
                .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"));
        }

        Ok(None)
    }

    fn placement_sheet_object(
        &self,
        handle: ObjectHandle,
        operation: &str,
        position_label: &str,
    ) -> OmResult<(WorkbookHandle, SheetId)> {
        match self.runtime_object(handle)? {
            RuntimeObjectKind::Worksheet { workbook, sheet_id } => Ok((workbook, sheet_id)),
            RuntimeObjectKind::Chart {
                workbook, chart_id, ..
            } => {
                let Some(sheet_id) = self.chart_sheet_id_for_chart(workbook, chart_id)? else {
                    return Err(OmError::type_mismatch(format!(
                        "{operation} {position_label} expects a Worksheet or chart sheet object, numeric index, or worksheet name when provided"
                    )));
                };
                Ok((workbook, sheet_id))
            }
            _ => Err(OmError::type_mismatch(format!(
                "{operation} {position_label} expects a Worksheet or chart sheet object, numeric index, or worksheet name when provided"
            ))),
        }
    }

    fn add_worksheet(
        &mut self,
        workbook: WorkbookHandle,
        args: &[OmValue],
    ) -> OmResult<WorksheetHandle> {
        if args.len() > 4 {
            return Err(OmError::invalid_argument(
                "Worksheets.Add accepts at most Before, After, Count, and Type arguments",
            ));
        }
        let count = match args.get(2) {
            None => 1usize,
            Some(value) => match value {
                OmValue::Missing | OmValue::Empty | OmValue::Null => 1usize,
                OmValue::Number(count)
                    if count.is_finite()
                        && count.fract() == 0.0
                        && *count >= 1.0
                        && *count <= usize::MAX as f64 =>
                {
                    *count as usize
                }
                OmValue::Number(_) => {
                    return Err(OmError::invalid_argument(
                        "Worksheets.Add Count must be a positive integer",
                    ));
                }
                _ => {
                    return Err(OmError::type_mismatch(
                        "Worksheets.Add Count expects a numeric value when provided",
                    ));
                }
            },
        };
        let (template_path, sheet_template) = match args.get(3) {
            None | Some(OmValue::Missing | OmValue::Empty | OmValue::Null) => {
                (None, RuntimeSheetTemplate::Worksheet)
            }
            Some(OmValue::Number(sheet_type)) => {
                let sheet_template = RuntimeSheetTemplate::from_xl_sheet_type(*sheet_type)
                    .ok_or_else(|| {
                        OmError::unsupported(
                            "Worksheets.Add supports numeric XlSheetType values xlWorksheet, xlChart, xlDialogSheet, xlExcel4MacroSheet, and xlExcel4IntlMacroSheet",
                        )
                    })?;
                (None, sheet_template)
            }
            Some(OmValue::Text(path)) => (Some(path.as_str()), RuntimeSheetTemplate::Worksheet),
            Some(_) => {
                return Err(OmError::type_mismatch(
                    "Worksheets.Add Type expects an XlSheetType numeric value or template path when provided",
                ));
            }
        };

        if sheet_template == RuntimeSheetTemplate::Chart {
            Self::ensure_pivot_sheet_lifecycle_supported(
                self.runtime_workbook(workbook)?,
                "Charts.Add",
            )?;
        }
        let base_insertion_index = self
            .worksheet_placement_index(workbook, args.first(), args.get(1), "Worksheets.Add")?
            .unwrap_or_else(|| {
                self.selection
                    .filter(|selection| selection.workbook == workbook)
                    .and_then(|selection| {
                        self.runtime_workbook(workbook)
                            .ok()?
                            .loaded
                            .state
                            .worksheets()
                            .iter()
                            .position(|worksheet| worksheet.id == selection.sheet_id)
                    })
                    .unwrap_or(0)
            });

        let snapshot = self.begin_runtime_workbook_mutation(workbook)?;
        let result = (|| {
            if let Some(template_path) = template_path {
                let template_display_name = Path::new(template_path)
                    .file_name()
                    .and_then(|value| value.to_str())
                    .map(str::to_owned);
                let template_workbook =
                    self.open_detached_workbook_from_path(template_path, template_display_name)?;
                let result = (|| {
                    let template_sheet_id = self
                        .runtime_workbook(template_workbook)?
                        .loaded
                        .state
                        .worksheets()
                        .first()
                        .map(|worksheet| worksheet.id)
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "worksheet template workbook has no worksheets",
                            )
                        })?;
                    let mut last_sheet = None;
                    for offset in 0..count {
                        let insertion_index =
                            base_insertion_index.checked_add(offset).ok_or_else(|| {
                                OmError::invalid_argument("Worksheets.Add Count is too large")
                            })?;
                        last_sheet = Some(self.copy_basic_worksheet_to_workbook(
                            template_workbook,
                            template_sheet_id,
                            workbook,
                            insertion_index,
                        )?);
                    }
                    Ok(last_sheet.expect("Worksheets.Add count should be positive"))
                })();
                let close_result = self.close_workbook(template_workbook);
                return match (result, close_result) {
                    (Ok(value), Ok(())) => Ok(value),
                    (Ok(_), Err(error)) => Err(error),
                    (Err(error), _) => Err(error),
                };
            }

            let default_chart_type = self.default_chart_type.clone();
            let default_chart_axes = default_chart_axes_for_type(&default_chart_type);
            let mut last_sheet_id = None;
            for offset in 0..count {
                let insertion_index =
                    base_insertion_index.checked_add(offset).ok_or_else(|| {
                        OmError::invalid_argument("Worksheets.Add Count is too large")
                    })?;
                let sheet_id = {
                    let runtime = self.runtime_workbook_mut(workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }

                    let workbook_xml = runtime
                        .loaded
                        .package
                        .part(WORKBOOK_PART_NAME)
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::Parse,
                                format!("workbook package is missing {WORKBOOK_PART_NAME}"),
                            )
                        })?
                        .bytes
                        .clone();
                    let content_types_xml = runtime
                        .loaded
                        .package
                        .part(CONTENT_TYPES_PART_NAME)
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::Parse,
                                format!("workbook package is missing {CONTENT_TYPES_PART_NAME}"),
                            )
                        })?
                        .bytes
                        .clone();
                    let workbook_rels_part = runtime.loaded.package.part(WORKBOOK_RELS_PART_NAME);
                    let workbook_rels_xml = workbook_rels_part
                        .map(|part| part.bytes.clone())
                        .unwrap_or_else(|| {
                            br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>"#
                                .to_vec()
                        });
                    let workbook_rels_compression = workbook_rels_part
                        .map(|part| part.compression)
                        .unwrap_or(CompressionMethod::Stored);
                    let worksheet_compression = runtime
                        .loaded
                        .package
                        .parts()
                        .iter()
                        .find(|part| {
                            part.name.starts_with("xl/worksheets/") && part.name.ends_with(".xml")
                        })
                        .map(|part| part.compression)
                        .unwrap_or(CompressionMethod::Stored);

                    let worksheet_name = unique_worksheet_name_with_prefix(
                        runtime.loaded.state.worksheets(),
                        sheet_template.worksheet_name_prefix(),
                    );
                    let sheet_id = SheetId(
                        runtime
                            .loaded
                            .state
                            .worksheets()
                            .iter()
                            .map(|worksheet| worksheet.id.0)
                            .max()
                            .unwrap_or(0)
                            + 1,
                    );
                    let mut used_relationship_ids = BTreeSet::new();
                    let mut reader = Reader::from_reader(Cursor::new(workbook_rels_xml.as_slice()));
                    reader.config_mut().trim_text(true);
                    let mut buffer = Vec::new();
                    loop {
                        match reader.read_event_into(&mut buffer) {
                            Ok(Event::Start(element)) | Ok(Event::Empty(element))
                                if xml_local_name(element.name().as_ref()) == b"Relationship" =>
                            {
                                for attr in element.attributes() {
                                    let attr = attr.map_err(runtime_xml_error)?;
                                    if attr.key.as_ref() != b"Id" {
                                        continue;
                                    }
                                    used_relationship_ids.insert(
                                        attr.decode_and_unescape_value(reader.decoder())
                                            .map_err(runtime_xml_error)?
                                            .into_owned(),
                                    );
                                }
                            }
                            Ok(Event::Eof) => break,
                            Ok(_) => {}
                            Err(error) => return Err(runtime_xml_error(error)),
                        }
                        buffer.clear();
                    }

                    let relationship_id = (1..)
                        .map(|index| format!("rId{index}"))
                        .find(|candidate| !used_relationship_ids.contains(candidate))
                        .expect("workbook relationship id");
                    let sheet_kind = sheet_template.sheet_kind();
                    let mut used_part_names = runtime
                        .loaded
                        .package
                        .parts()
                        .iter()
                        .map(|part| part.name.clone())
                        .collect::<BTreeSet<_>>();
                    let (part_uri, sheet_part_content_type, workbook_relationship_type) =
                        match sheet_template {
                            RuntimeSheetTemplate::Chart => (
                                next_available_sequential_part_uri(
                                    &mut used_part_names,
                                    "xl/chartsheets/sheet",
                                    ".xml",
                                ),
                                CHARTSHEET_PART_CONTENT_TYPE,
                                CHARTSHEET_RELATIONSHIP_TYPE,
                            ),
                            RuntimeSheetTemplate::DialogSheet => (
                                next_available_sequential_part_uri(
                                    &mut used_part_names,
                                    "xl/dialogsheets/sheet",
                                    ".xml",
                                ),
                                DIALOGSHEET_PART_CONTENT_TYPE,
                                DIALOGSHEET_RELATIONSHIP_TYPE,
                            ),
                            RuntimeSheetTemplate::Excel4MacroSheet
                            | RuntimeSheetTemplate::Excel4IntlMacroSheet => (
                                next_available_sequential_part_uri(
                                    &mut used_part_names,
                                    "xl/macrosheets/sheet",
                                    ".xml",
                                ),
                                MACROSHEET_PART_CONTENT_TYPE,
                                MACROSHEET_RELATIONSHIP_TYPE,
                            ),
                            _ => (
                                next_available_sequential_part_uri(
                                    &mut used_part_names,
                                    "xl/worksheets/sheet",
                                    ".xml",
                                ),
                                WORKSHEET_PART_CONTENT_TYPE,
                                WORKSHEET_RELATIONSHIP_TYPE,
                            ),
                        };
                    let relationship_target = part_uri
                        .strip_prefix("xl/")
                        .unwrap_or(part_uri.as_str())
                        .to_string();
                    let mut content_types_xml = append_content_type_override_if_missing(
                        content_types_xml.as_slice(),
                        part_uri.as_str(),
                        sheet_part_content_type,
                    )?;

                    let mut chart_sheet_assets = None;
                    let sheet_xml = if sheet_template == RuntimeSheetTemplate::Chart {
                        let chart_id = ChartId(
                            runtime
                                .loaded
                                .state
                                .charts
                                .keys()
                                .map(|chart_id| chart_id.0)
                                .max()
                                .unwrap_or_default()
                                + 1,
                        );
                        let drawing_id = DrawingId(
                            runtime
                                .loaded
                                .state
                                .drawings
                                .keys()
                                .map(|drawing_id| drawing_id.0)
                                .max()
                                .unwrap_or_default()
                                + 1,
                        );
                        let chart_object_id = ChartObjectId(
                            runtime
                                .loaded
                                .state
                                .drawings
                                .values()
                                .flat_map(|drawing| drawing.objects.iter())
                                .filter_map(|object| match object {
                                    DrawingObjectModel::ChartFrame(chart_object) => {
                                        Some(chart_object.id.0)
                                    }
                                    DrawingObjectModel::UnsupportedRaw { id, .. } => Some(id.0),
                                })
                                .max()
                                .unwrap_or_default()
                                + 1,
                        );
                        let drawing_part_uri = next_available_sequential_part_uri(
                            &mut used_part_names,
                            "xl/drawings/drawing",
                            ".xml",
                        );
                        let drawing_rels_part_uri =
                            worksheet_relationships_part_uri_for(drawing_part_uri.as_str());
                        used_part_names.insert(drawing_rels_part_uri.clone());
                        let chart_part_uri = next_available_sequential_part_uri(
                            &mut used_part_names,
                            "xl/charts/chart",
                            ".xml",
                        );
                        let chartsheet_rels_part_uri =
                            worksheet_relationships_part_uri_for(part_uri.as_str());
                        used_part_names.insert(chartsheet_rels_part_uri.clone());
                        let sheet_drawing_relationship_id = "rId1";
                        let drawing_chart_relationship_id = "rId1";
                        let chart_object_name = "Chart 1";
                        let escaped_chart_object_name =
                            partial_escape(chart_object_name).to_string();
                        let chart = ChartModel {
                            id: chart_id,
                            workbook_id: runtime.loaded.state.model().id,
                            chart_type: default_chart_type.clone(),
                            style: None,
                            series: Vec::new(),
                            title: None,
                            legend: None,
                            axes: default_chart_axes.clone(),
                            groups: Vec::new(),
                            vary_by_categories: None,
                            gap_width: None,
                            gap_depth: None,
                            overlap: None,
                            bar_shape: None,
                            has_series_lines: None,
                            has_drop_lines: None,
                            has_hi_lo_lines: None,
                            has_up_down_bars: None,
                            first_slice_angle: None,
                            explosion: None,
                            bubble_scale: None,
                            show_negative_bubbles: None,
                            has_3d_shading: None,
                            doughnut_hole_size: None,
                            second_plot_size: None,
                            size_represents: None,
                            split_type: None,
                            split_value: None,
                            data_labels: None,
                            data_table: None,
                            data_table_dirty: false,
                            plot_area_layout: None,
                            plot_area_layout_dirty: false,
                            show_data_labels_over_maximum: None,
                            display_blanks_as: None,
                            plot_visible_only: None,
                            view_3d: None,
                            view_3d_dirty: false,
                            rounded_corners: None,
                            protection: None,
                            protection_dirty: false,
                            raw_part_uri: Some(chart_part_uri.clone()),
                            series_topology_dirty: false,
                            content_dirty: false,
                            dirty: false,
                        };
                        let drawing = DrawingModel {
                            id: drawing_id,
                            workbook_id: runtime.loaded.state.model().id,
                            host_sheet_id: sheet_id,
                            objects: vec![DrawingObjectModel::ChartFrame(ChartObjectModel {
                                id: chart_object_id,
                                anchor_attrs: BTreeMap::new(),
                                position_attrs: BTreeMap::new(),
                                extents_attrs: BTreeMap::new(),
                                marker_attrs: Default::default(),
                                graphic_frame_attrs: BTreeMap::new(),
                                graphic_frame_transform_xml: None,
                                graphic_data_attrs: BTreeMap::new(),
                                graphic_data_child_xmls: Vec::new(),
                                chart_reference_attrs: BTreeMap::new(),
                                non_visual_frame_attrs: BTreeMap::new(),
                                graphic_attrs: BTreeMap::new(),
                                non_visual_id: u32::try_from(chart_object_id.0).ok(),
                                non_visual_attrs: BTreeMap::new(),
                                non_visual_child_xml: None,
                                non_visual_frame_properties_xml: None,
                                client_data_attrs: BTreeMap::new(),
                                client_data_xml: None,
                                anchor_extension_xmls: Vec::new(),
                                workbook_id: runtime.loaded.state.model().id,
                                host_sheet_id: sheet_id,
                                chart_id,
                                name: chart_object_name.to_string(),
                                anchor: Some(DrawingAnchor::Absolute(AbsoluteAnchor {
                                    position: PointEmu {
                                        x: office_common::Emu(0),
                                        y: office_common::Emu(0),
                                    },
                                    extents: SizeEmu {
                                        cx: office_common::Emu(5_486_400),
                                        cy: office_common::Emu(3_200_400),
                                    },
                                })),
                                placement: ObjectPlacement::FreeFloating,
                                z_order: Some(0),
                                raw_binding: Some(format!(
                                    "{drawing_part_uri}#{drawing_chart_relationship_id}"
                                )),
                                dirty: false,
                            })],
                            raw_part_uri: Some(drawing_part_uri.clone()),
                            dirty: false,
                        };

                        runtime.loaded.package.add_part(OpcPart {
                        name: chartsheet_rels_part_uri,
                        content_type: Some(RELATIONSHIPS_PART_CONTENT_TYPE.to_string()),
                        compression: worksheet_compression,
                        bytes: format!(
                            r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="{sheet_drawing_relationship_id}" Type="{DRAWING_RELATIONSHIP_TYPE}" Target="{}"/>
</Relationships>"#,
                            relative_relationship_target(&part_uri, &drawing_part_uri)
                        )
                        .into_bytes(),
                    })?;
                        runtime.loaded.package.add_part(OpcPart {
                            name: drawing_rels_part_uri,
                            content_type: Some(RELATIONSHIPS_PART_CONTENT_TYPE.to_string()),
                            compression: worksheet_compression,
                            bytes: format!(
                                r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="{drawing_chart_relationship_id}" Type="{CHART_RELATIONSHIP_TYPE}" Target="{}"/>
</Relationships>"#,
                                relative_relationship_target(&drawing_part_uri, &chart_part_uri)
                            )
                            .into_bytes(),
                        })?;
                        runtime.loaded.package.add_part(OpcPart {
                        name: drawing_part_uri.clone(),
                        content_type: Some(DRAWING_PART_CONTENT_TYPE.to_string()),
                        compression: worksheet_compression,
                        bytes: format!(
                            r#"<?xml version="1.0" encoding="UTF-8"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:absoluteAnchor>
    <xdr:pos x="0" y="0"/>
    <xdr:ext cx="5486400" cy="3200400"/>
    <xdr:graphicFrame>
      <xdr:nvGraphicFramePr><xdr:cNvPr id="{}" name="{escaped_chart_object_name}"/></xdr:nvGraphicFramePr>
      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="{drawing_chart_relationship_id}"/></a:graphicData></a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:absoluteAnchor>
</xdr:wsDr>"#,
                            chart_object_id.0
                        )
                        .into_bytes(),
                    })?;
                        runtime.loaded.package.add_part(OpcPart {
                            name: chart_part_uri.clone(),
                            content_type: Some(CHART_PART_CONTENT_TYPE.to_string()),
                            compression: worksheet_compression,
                            bytes: encode_chart_model_xml(None, &chart)?,
                        })?;
                        content_types_xml = append_content_type_override_if_missing(
                            content_types_xml.as_slice(),
                            drawing_part_uri.as_str(),
                            DRAWING_PART_CONTENT_TYPE,
                        )?;
                        content_types_xml = append_content_type_override_if_missing(
                            content_types_xml.as_slice(),
                            chart_part_uri.as_str(),
                            CHART_PART_CONTENT_TYPE,
                        )?;
                        chart_sheet_assets = Some((chart, drawing));
                        format!(
                        r#"<?xml version="1.0" encoding="UTF-8"?>
<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <drawing r:id="{sheet_drawing_relationship_id}"/>
</chartsheet>"#
                    )
                    .into_bytes()
                    } else if sheet_template == RuntimeSheetTemplate::DialogSheet {
                        blank_dialogsheet_xml_bytes()
                    } else if matches!(
                        sheet_template,
                        RuntimeSheetTemplate::Excel4MacroSheet
                            | RuntimeSheetTemplate::Excel4IntlMacroSheet
                    ) {
                        br#"<?xml version="1.0" encoding="UTF-8"?>
<xm:macrosheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>"#
                        .to_vec()
                    } else {
                        blank_worksheet_xml_bytes()
                    };

                    runtime
                        .loaded
                        .package
                        .replace_part_bytes(CONTENT_TYPES_PART_NAME, content_types_xml)?;
                    runtime.loaded.package.replace_part_bytes(
                        WORKBOOK_PART_NAME,
                        insert_sheet_into_workbook_xml(
                            workbook_xml.as_slice(),
                            insertion_index,
                            worksheet_name.as_str(),
                            sheet_id,
                            relationship_id.as_str(),
                        )?,
                    )?;
                    let updated_workbook_rels = append_empty_xml_child_before_container_end(
                        workbook_rels_xml.as_slice(),
                        b"Relationships",
                        {
                            let mut element = BytesStart::new("Relationship");
                            element.push_attribute(("Id", relationship_id.as_str()));
                            element.push_attribute(("Type", workbook_relationship_type));
                            element.push_attribute(("Target", relationship_target.as_str()));
                            element
                        },
                    )?;
                    if runtime.loaded.package.contains(WORKBOOK_RELS_PART_NAME) {
                        runtime
                            .loaded
                            .package
                            .replace_part_bytes(WORKBOOK_RELS_PART_NAME, updated_workbook_rels)?;
                    } else {
                        runtime.loaded.package.add_part(OpcPart {
                            name: WORKBOOK_RELS_PART_NAME.to_string(),
                            content_type: Some(
                                "application/vnd.openxmlformats-package.relationships+xml"
                                    .to_string(),
                            ),
                            compression: workbook_rels_compression,
                            bytes: updated_workbook_rels,
                        })?;
                    }
                    runtime.loaded.package.add_part(OpcPart {
                        name: part_uri.clone(),
                        content_type: Some(sheet_part_content_type.to_string()),
                        compression: worksheet_compression,
                        bytes: sheet_xml.clone(),
                    })?;
                    if let Some((chart, drawing)) = chart_sheet_assets {
                        let chart_id = chart.id;
                        let drawing_id = drawing.id;
                        runtime.loaded.state.charts.insert(chart_id, chart);
                        runtime.loaded.state.drawings.insert(drawing_id, drawing);
                        runtime.loaded.state.chart_sheets.insert(
                            sheet_id,
                            ChartSheetBinding {
                                sheet_id,
                                chart_id,
                                drawing_id: Some(drawing_id),
                                raw_part_uri: Some(part_uri.clone()),
                            },
                        );
                    }

                    let worksheet_index =
                        insertion_index.min(runtime.loaded.state.worksheets().len());
                    runtime.loaded.state.insert_worksheet_with_data(
                        worksheet_index,
                        WorksheetModel {
                            id: sheet_id,
                            workbook_id: runtime.loaded.state.model().id,
                            name: worksheet_name,
                            kind: sheet_kind,
                            visibility: SheetVisibility::Visible,
                            relationship_id: Some(relationship_id),
                            part_uri: Some(part_uri.clone()),
                        },
                        WorksheetData {
                            source_xml: sheet_xml,
                            ..WorksheetData::default()
                        },
                    )?;
                    if sheet_kind == SheetKind::Worksheet {
                        runtime.loaded.worksheet_support_parts.insert(
                            sheet_id,
                            WorksheetSupportParts {
                                worksheet_part_uri: Some(part_uri),
                                relationships_part_uri: None,
                                relationships_part_source_bytes: None,
                                relationships_summary: None,
                                hyperlinks_part_summary: None,
                                comment_part_uris: Vec::new(),
                                comment_anchor_refs: BTreeMap::new(),
                                comment_part_source_bytes: BTreeMap::new(),
                                comment_summaries: BTreeMap::new(),
                                vml_drawing_part_uris: Vec::new(),
                                vml_drawing_part_source_bytes: BTreeMap::new(),
                                vml_drawing_summaries: BTreeMap::new(),
                                hyperlink_summaries: Vec::new(),
                                hyperlink_refs: Vec::new(),
                                hyperlink_bindings: Vec::new(),
                                hyperlink_relationship_ids: Vec::new(),
                                legacy_drawing_relationships: Vec::new(),
                                legacy_drawing_relationship_ids: Vec::new(),
                                legacy_drawing_summaries: Vec::new(),
                                comment_relationships: Vec::new(),
                                comment_relationship_ids: Vec::new(),
                            },
                        );
                    }
                    runtime.mark_semantic_dirty();

                    sheet_id
                };
                last_sheet_id = Some(sheet_id);
            }

            let sheet_id = last_sheet_id.expect("Worksheets.Add count should be positive");

            self.invalidate_workbook_calc_chain(workbook)?;
            self.find_state = None;
            self.cut_copy_mode = None;
            self.clipboard = None;
            self.set_selection(workbook, sheet_id, Rect::single_cell(1, 1));
            Ok(self.register_worksheet_handle(workbook, sheet_id))
        })();

        if result.is_err() {
            self.rollback_runtime_workbook_mutation(snapshot);
        }

        result
    }

    fn spawn_single_sheet_workbook_from_source(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        selection_rect: Rect,
    ) -> OmResult<WorkbookHandle> {
        let (detected_format, source_sheet_ids) = {
            let runtime = self.runtime_workbook(workbook)?;
            (
                runtime.loaded.detected_format,
                runtime
                    .loaded
                    .state
                    .worksheets()
                    .iter()
                    .map(|worksheet| worksheet.id)
                    .collect::<Vec<_>>(),
            )
        };
        let source_bytes = self.save_workbook(
            workbook,
            SaveWorkbookSpec {
                format: detected_format,
                profile: ExcelProfile::Excel365,
                lossless: true,
            },
        )?;

        let workbook_name = format!("Book{}", self.next_created_workbook_index);
        self.next_created_workbook_index += 1;
        let copied_workbook = self.open_workbook_with_display_name(
            OpenWorkbookSpec {
                bytes: source_bytes,
                format_hint: Some(detected_format),
                profile: ExcelProfile::Excel365,
                read_only: false,
            },
            Some(workbook_name),
            None,
        )?;
        for other_sheet_id in source_sheet_ids
            .iter()
            .copied()
            .filter(|other_sheet_id| *other_sheet_id != sheet_id)
        {
            self.delete_worksheet(copied_workbook, other_sheet_id, false)?;
        }
        self.runtime_workbook_mut(copied_workbook)?
            .mark_semantic_dirty();
        self.set_selection(copied_workbook, sheet_id, selection_rect);
        Ok(copied_workbook)
    }

    fn copy_basic_worksheet_to_workbook(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        target_workbook: WorkbookHandle,
        insertion_index: usize,
    ) -> OmResult<WorksheetHandle> {
        if self.worksheet_model(workbook, sheet_id)?.kind == SheetKind::ChartSheet {
            let (source_drawing, source_primary_chart_id) = {
                let runtime = self.runtime_workbook(workbook)?;
                let chart_binding = runtime
                    .loaded
                    .state
                    .chart_sheets
                    .get(&sheet_id)
                    .ok_or_else(|| {
                        OmError::new(
                            OmErrorCode::InvalidState,
                            "chart sheet is missing a chart binding",
                        )
                    })?;
                (
                    chart_binding.drawing_id.and_then(|drawing_id| {
                        runtime.loaded.state.drawings.get(&drawing_id).cloned()
                    }),
                    chart_binding.chart_id,
                )
            };
            let source_pending_drawing_relationship_graph = source_drawing
                .as_ref()
                .map(|drawing| {
                    self.pending_drawing_relationship_graph_for_drawing(workbook, sheet_id, drawing)
                })
                .transpose()?
                .flatten();
            let source_primary_chart = self.chart_model(workbook, source_primary_chart_id)?.clone();
            let source_primary_pending_chart_relationship_graph = self
                .pending_chart_relationship_graph_for_chart(
                    workbook,
                    sheet_id,
                    &source_primary_chart,
                )?;
            let requires_full_drawing_copy = source_drawing.as_ref().is_some_and(|drawing| {
                !matches!(
                    drawing.objects.as_slice(),
                    [DrawingObjectModel::ChartFrame(chart_object)]
                        if chart_object.chart_id == source_primary_chart_id
                )
            }) || source_pending_drawing_relationship_graph
                .is_some()
                || source_primary_pending_chart_relationship_graph.is_some();

            if requires_full_drawing_copy {
                let source_drawing = source_drawing.ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::InvalidState,
                        "chart sheet drawing inventory is missing",
                    )
                })?;
                let (source_name, source_visibility, source_charts) = {
                    let runtime = self.runtime_workbook(workbook)?;
                    let worksheet = runtime
                        .loaded
                        .state
                        .worksheets()
                        .iter()
                        .find(|worksheet| worksheet.id == sheet_id)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"))?;
                    let chart_binding = runtime
                        .loaded
                        .state
                        .chart_sheets
                        .get(&sheet_id)
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "chart sheet is missing a chart binding",
                            )
                        })?;
                    let mut chart_ids = BTreeSet::new();
                    let mut primary_chart_count = 0usize;
                    for object in &source_drawing.objects {
                        match object {
                            DrawingObjectModel::ChartFrame(chart_object) => {
                                if !chart_ids.insert(chart_object.chart_id) {
                                    return Err(OmError::unsupported(format!(
                                        "chart sheet drawing binds chart {} more than once",
                                        chart_object.chart_id.0
                                    )));
                                }
                                if chart_object.chart_id == chart_binding.chart_id {
                                    primary_chart_count += 1;
                                }
                            }
                            DrawingObjectModel::UnsupportedRaw {
                                id, raw_anchor_xml, ..
                            } => {
                                if raw_anchor_xml.trim().is_empty() {
                                    return Err(OmError::new(
                                        OmErrorCode::InvalidState,
                                        format!("opaque drawing object {} has no anchor XML", id.0),
                                    ));
                                }
                            }
                        }
                    }
                    if primary_chart_count != 1 {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "chart sheet drawing must contain exactly one primary chart frame",
                        ));
                    }
                    let source_charts = chart_ids
                        .into_iter()
                        .map(|chart_id| {
                            runtime
                                .loaded
                                .state
                                .charts
                                .get(&chart_id)
                                .cloned()
                                .map(|chart| (chart_id, chart))
                                .ok_or_else(|| {
                                    OmError::new(
                                        OmErrorCode::InvalidState,
                                        format!(
                                            "chart sheet drawing references missing chart {}",
                                            chart_id.0
                                        ),
                                    )
                                })
                        })
                        .collect::<OmResult<BTreeMap<_, _>>>()?;
                    (worksheet.name.clone(), worksheet.visibility, source_charts)
                };
                let source_chart_support_part_sources = source_charts
                    .iter()
                    .map(|(chart_id, chart)| {
                        Ok((
                            *chart_id,
                            self.chart_support_part_sources_for_chart(workbook, sheet_id, chart)?,
                        ))
                    })
                    .collect::<OmResult<BTreeMap<_, _>>>()?;
                let source_pending_chart_relationship_graphs = source_charts
                    .iter()
                    .map(|(chart_id, chart)| {
                        Ok((
                            *chart_id,
                            self.pending_chart_relationship_graph_for_chart(
                                workbook, sheet_id, chart,
                            )?,
                        ))
                    })
                    .collect::<OmResult<BTreeMap<_, _>>>()?;

                let (
                    target_workbook_id,
                    copied_sheet_id,
                    copied_drawing_id,
                    mut next_chart_id,
                    mut next_drawing_object_id,
                    copied_name,
                ) = {
                    let runtime = self.runtime_workbook(target_workbook)?;
                    if runtime.read_only {
                        return Err(OmError::new(
                            OmErrorCode::InvalidState,
                            "cannot modify a read-only workbook",
                        ));
                    }
                    let copied_name =
                        if runtime.loaded.state.worksheets().iter().all(|worksheet| {
                            !worksheet.name.eq_ignore_ascii_case(source_name.as_str())
                        }) {
                            source_name.clone()
                        } else {
                            let mut suffix = 2usize;
                            loop {
                                let suffix_text = format!(" ({suffix})");
                                let base_len = 31usize.saturating_sub(suffix_text.chars().count());
                                let base = source_name.chars().take(base_len).collect::<String>();
                                let candidate = format!("{base}{suffix_text}");
                                if runtime.loaded.state.worksheets().iter().all(|worksheet| {
                                    !worksheet.name.eq_ignore_ascii_case(candidate.as_str())
                                }) {
                                    break candidate;
                                }
                                suffix += 1;
                            }
                        };
                    (
                        runtime.loaded.state.model().id,
                        SheetId(
                            runtime
                                .loaded
                                .state
                                .worksheets()
                                .iter()
                                .map(|worksheet| worksheet.id.0)
                                .max()
                                .unwrap_or_default()
                                + 1,
                        ),
                        DrawingId(
                            runtime
                                .loaded
                                .state
                                .drawings
                                .keys()
                                .map(|drawing_id| drawing_id.0)
                                .max()
                                .unwrap_or_default()
                                + 1,
                        ),
                        runtime
                            .loaded
                            .state
                            .charts
                            .keys()
                            .map(|chart_id| chart_id.0)
                            .max()
                            .unwrap_or_default()
                            + 1,
                        runtime
                            .loaded
                            .state
                            .drawings
                            .values()
                            .flat_map(|drawing| drawing.objects.iter())
                            .map(|object| match object {
                                DrawingObjectModel::ChartFrame(chart_object) => chart_object.id.0,
                                DrawingObjectModel::UnsupportedRaw { id, .. } => id.0,
                            })
                            .max()
                            .unwrap_or_default()
                            + 1,
                        copied_name,
                    )
                };

                let mut chart_id_map = BTreeMap::new();
                let mut copied_charts = BTreeMap::new();
                let mut copied_chart_support_part_sources = BTreeMap::new();
                let mut copied_pending_chart_relationship_graphs = BTreeMap::new();
                let mut copied_objects = Vec::with_capacity(source_drawing.objects.len());
                for source_object in &source_drawing.objects {
                    match source_object {
                        DrawingObjectModel::ChartFrame(source_chart_object) => {
                            let copied_chart_id = ChartId(next_chart_id);
                            next_chart_id += 1;
                            chart_id_map.insert(source_chart_object.chart_id, copied_chart_id);
                            let mut copied_chart = source_charts
                                .get(&source_chart_object.chart_id)
                                .expect("source chart inventory validated above")
                                .clone();
                            copied_chart.id = copied_chart_id;
                            copied_chart.workbook_id = target_workbook_id;
                            copied_chart.raw_part_uri = None;
                            copied_chart.content_dirty = true;
                            copied_chart.dirty = true;
                            copied_charts.insert(copied_chart_id, copied_chart);
                            if let Some(support_sources) =
                                source_chart_support_part_sources.get(&source_chart_object.chart_id)
                                && !support_sources.is_empty()
                            {
                                copied_chart_support_part_sources
                                    .insert(copied_chart_id, support_sources.clone());
                            }
                            if let Some(graph) = source_pending_chart_relationship_graphs
                                .get(&source_chart_object.chart_id)
                                .and_then(Option::as_ref)
                            {
                                copied_pending_chart_relationship_graphs
                                    .insert(copied_chart_id, graph.clone());
                            }

                            let mut copied_chart_object = source_chart_object.clone();
                            copied_chart_object.id = ChartObjectId(next_drawing_object_id);
                            next_drawing_object_id += 1;
                            copied_chart_object.workbook_id = target_workbook_id;
                            copied_chart_object.host_sheet_id = copied_sheet_id;
                            copied_chart_object.chart_id = copied_chart_id;
                            copied_chart_object.raw_binding = None;
                            copied_chart_object.dirty = true;
                            copied_objects
                                .push(DrawingObjectModel::ChartFrame(copied_chart_object));
                        }
                        DrawingObjectModel::UnsupportedRaw { .. } => {
                            let mut copied_object = source_object.clone();
                            let DrawingObjectModel::UnsupportedRaw {
                                id, raw_part_uri, ..
                            } = &mut copied_object
                            else {
                                unreachable!("opaque drawing object clone")
                            };
                            *id = DrawingObjectId(next_drawing_object_id);
                            next_drawing_object_id += 1;
                            *raw_part_uri = None;
                            copied_objects.push(copied_object);
                        }
                    }
                }
                let copied_primary_chart_id = *chart_id_map
                    .get(&source_primary_chart_id)
                    .expect("primary chart frame validated above");
                let copied_drawing = DrawingModel {
                    id: copied_drawing_id,
                    workbook_id: target_workbook_id,
                    host_sheet_id: copied_sheet_id,
                    objects: copied_objects,
                    raw_part_uri: None,
                    dirty: true,
                };

                {
                    let runtime = self.runtime_workbook_mut(target_workbook)?;
                    let worksheet_index =
                        insertion_index.min(runtime.loaded.state.worksheets().len());
                    runtime.loaded.state.insert_worksheet_with_data(
                        worksheet_index,
                        WorksheetModel {
                            id: copied_sheet_id,
                            workbook_id: target_workbook_id,
                            name: copied_name,
                            kind: SheetKind::ChartSheet,
                            visibility: source_visibility,
                            relationship_id: None,
                            part_uri: None,
                        },
                        WorksheetData::default(),
                    )?;
                    runtime.loaded.state.charts.extend(copied_charts);
                    runtime
                        .loaded
                        .pending_chart_relationship_graphs
                        .extend(copied_pending_chart_relationship_graphs);
                    runtime
                        .loaded
                        .state
                        .drawings
                        .insert(copied_drawing_id, copied_drawing);
                    runtime.loaded.state.chart_sheets.insert(
                        copied_sheet_id,
                        ChartSheetBinding {
                            sheet_id: copied_sheet_id,
                            chart_id: copied_primary_chart_id,
                            drawing_id: Some(copied_drawing_id),
                            raw_part_uri: None,
                        },
                    );
                    if let Some(graph) = source_pending_drawing_relationship_graph {
                        runtime
                            .loaded
                            .pending_drawing_relationship_graphs
                            .insert(copied_drawing_id, graph);
                    }
                    runtime
                        .chart_support_part_sources
                        .extend(copied_chart_support_part_sources);
                    runtime.mark_semantic_dirty();
                }
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;
                self.set_selection(target_workbook, copied_sheet_id, Rect::single_cell(1, 1));
                return Ok(self.register_worksheet_handle(target_workbook, copied_sheet_id));
            }

            let result = (|| {
                let (source_name, source_visibility, source_chart) = {
                    let runtime = self.runtime_workbook(workbook)?;
                    let worksheet = runtime
                        .loaded
                        .state
                        .worksheets()
                        .iter()
                        .find(|worksheet| worksheet.id == sheet_id)
                        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"))?;
                    let chart_binding = runtime
                        .loaded
                        .state
                        .chart_sheets
                        .get(&sheet_id)
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "chart sheet is missing a chart binding",
                            )
                        })?;
                    let chart = runtime
                        .loaded
                        .state
                        .charts
                        .get(&chart_binding.chart_id)
                        .ok_or_else(|| {
                            OmError::new(OmErrorCode::InvalidState, "chart sheet chart is missing")
                        })?
                        .clone();
                    if runtime
                        .loaded
                        .state
                        .drawings
                        .values()
                        .filter(|drawing| drawing.host_sheet_id == sheet_id)
                        .flat_map(|drawing| drawing.objects.iter())
                        .any(|object| matches!(object, DrawingObjectModel::UnsupportedRaw { .. }))
                    {
                        return Err(OmError::unsupported(
                            "copying a chart sheet with opaque drawing objects is not yet supported",
                        ));
                    }
                    (worksheet.name.clone(), worksheet.visibility, chart)
                };
                let source_chart_support_parts =
                    self.chart_support_part_sources_for_chart(workbook, sheet_id, &source_chart)?;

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

                {
                    let runtime = self.runtime_workbook_mut(target_workbook)?;
                    let chart_binding = runtime
                        .loaded
                        .state
                        .chart_sheets
                        .get(&added_sheet_id)
                        .cloned()
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "copied chart sheet is missing a chart binding",
                            )
                        })?;
                    let target_chart_raw_part_uri = runtime
                        .loaded
                        .state
                        .charts
                        .get(&chart_binding.chart_id)
                        .and_then(|chart| chart.raw_part_uri.clone());
                    let target_sheet_part_uri = runtime
                        .loaded
                        .state
                        .worksheets()
                        .iter()
                        .find(|worksheet| worksheet.id == added_sheet_id)
                        .and_then(|worksheet| worksheet.part_uri.clone());
                    if let Some(target_chart_part_uri) = target_chart_raw_part_uri.as_deref()
                        && !source_chart_support_parts.is_empty()
                    {
                        let chart_rels_part_uri =
                            worksheet_relationships_part_uri_for(target_chart_part_uri);
                        let mut used_part_names = runtime
                            .loaded
                            .package
                            .parts()
                            .iter()
                            .map(|part| part.name.clone())
                            .collect::<BTreeSet<_>>();
                        used_part_names.insert(chart_rels_part_uri.clone());
                        let content_types_xml = runtime
                            .loaded
                            .package
                            .part(CONTENT_TYPES_PART_NAME)
                            .ok_or_else(|| {
                                OmError::new(
                                    OmErrorCode::Parse,
                                    format!(
                                        "workbook package is missing {CONTENT_TYPES_PART_NAME}"
                                    ),
                                )
                            })?
                            .bytes
                            .clone();
                        let (materialized, content_types_xml) =
                            materialize_chart_support_relationships(
                                &mut runtime.loaded.package,
                                target_chart_part_uri,
                                br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>"#
                                    .to_vec(),
                                content_types_xml,
                                &mut used_part_names,
                                &source_chart_support_parts,
                            )?;
                        let MaterializedChartSupportRelationships {
                            relationship_bytes,
                            relationships: target_support_relationships,
                            part_bytes: target_support_part_bytes,
                            content_types_dirty,
                        } = materialized;
                        if runtime.loaded.package.contains(&chart_rels_part_uri) {
                            runtime.loaded.package.replace_part_bytes(
                                &chart_rels_part_uri,
                                relationship_bytes.clone(),
                            )?;
                        } else {
                            runtime.loaded.package.add_part(OpcPart {
                                name: chart_rels_part_uri.clone(),
                                content_type: Some(RELATIONSHIPS_PART_CONTENT_TYPE.to_string()),
                                compression: CompressionMethod::Stored,
                                bytes: relationship_bytes.clone(),
                            })?;
                        }
                        if content_types_dirty {
                            runtime
                                .loaded
                                .package
                                .replace_part_bytes(CONTENT_TYPES_PART_NAME, content_types_xml)?;
                        }
                        let support_parts = runtime
                            .loaded
                            .sheet_drawing_support_parts
                            .entry(added_sheet_id)
                            .or_insert_with(SheetDrawingSupportParts::default);
                        support_parts.sheet_part_uri = target_sheet_part_uri.clone();
                        if support_parts
                            .chart_part_uris
                            .iter()
                            .all(|part_uri| part_uri != target_chart_part_uri)
                        {
                            support_parts
                                .chart_part_uris
                                .push(target_chart_part_uri.to_string());
                        }
                        if let Some(target_chart_part) =
                            runtime.loaded.package.part(target_chart_part_uri)
                        {
                            support_parts.chart_part_source_bytes.insert(
                                target_chart_part_uri.to_string(),
                                target_chart_part.bytes.clone(),
                            );
                        }
                        if support_parts
                            .chart_relationships_part_uris
                            .iter()
                            .all(|part_uri| part_uri != &chart_rels_part_uri)
                        {
                            support_parts
                                .chart_relationships_part_uris
                                .push(chart_rels_part_uri.clone());
                        }
                        support_parts
                            .chart_relationships_part_source_bytes
                            .insert(chart_rels_part_uri.clone(), relationship_bytes);
                        for (target_part_uri, bytes) in target_support_part_bytes {
                            if support_parts
                                .chart_support_part_uris
                                .iter()
                                .all(|part_uri| part_uri != &target_part_uri)
                            {
                                support_parts
                                    .chart_support_part_uris
                                    .push(target_part_uri.clone());
                            }
                            support_parts
                                .chart_support_part_source_bytes
                                .insert(target_part_uri, bytes);
                        }
                        let chart_summary = support_parts
                            .chart_summaries
                            .entry(target_chart_part_uri.to_string())
                            .or_default();
                        chart_summary.relationships_part_uri = Some(chart_rels_part_uri);
                        chart_summary.support_relationships = target_support_relationships;
                    }
                    let mut copied_chart = source_chart;
                    copied_chart.id = chart_binding.chart_id;
                    copied_chart.workbook_id = runtime.loaded.state.model().id;
                    copied_chart.raw_part_uri = target_chart_raw_part_uri;
                    copied_chart.content_dirty = true;
                    copied_chart.dirty = true;
                    runtime
                        .loaded
                        .state
                        .charts
                        .insert(chart_binding.chart_id, copied_chart);
                    runtime
                        .loaded
                        .state
                        .set_worksheet_visibility(added_sheet_id, source_visibility)?;
                    runtime.mark_semantic_dirty();
                }
                self.find_state = None;
                self.cut_copy_mode = None;
                self.clipboard = None;

                let copied_name = {
                    let worksheets = &self
                        .runtime_workbook(target_workbook)?
                        .loaded
                        .state
                        .worksheets();
                    if !worksheets.iter().any(|worksheet| {
                        worksheet.id != added_sheet_id
                            && worksheet.name.eq_ignore_ascii_case(source_name.as_str())
                    }) {
                        source_name.clone()
                    } else {
                        let mut suffix = 2usize;
                        loop {
                            let suffix_text = format!(" ({suffix})");
                            let base_len = 31usize.saturating_sub(suffix_text.chars().count());
                            let base = source_name.chars().take(base_len).collect::<String>();
                            let candidate = format!("{base}{suffix_text}");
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
                self.dispatch_set(added_sheet.0, "Name", OmValue::Text(copied_name), &[])?;
                Ok(added_sheet)
            })();
            return result;
        }
        let source_sheet_kind = self.worksheet_model(workbook, sheet_id)?.kind;
        if matches!(
            source_sheet_kind,
            SheetKind::MacroSheet | SheetKind::DialogSheet
        ) {
            let (source_name, source_visibility, source_sheet_data) = {
                let runtime = self.runtime_workbook(workbook)?;
                let worksheet = runtime
                    .loaded
                    .state
                    .worksheets()
                    .iter()
                    .find(|worksheet| worksheet.id == sheet_id)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"))?;
                (
                    worksheet.name.clone(),
                    worksheet.visibility,
                    runtime
                        .loaded
                        .state
                        .worksheet_data_for_sheet(sheet_id)?
                        .clone(),
                )
            };
            let sheet_type = match source_sheet_kind {
                SheetKind::MacroSheet => XL_SHEET_TYPE_EXCEL4_MACRO_SHEET,
                SheetKind::DialogSheet => XL_SHEET_TYPE_DIALOG_SHEET,
                SheetKind::Worksheet | SheetKind::ChartSheet => unreachable!(),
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
                            OmError::new(OmErrorCode::InvalidState, "workbook has no worksheets")
                        })?;
                    vec![
                        OmValue::Missing,
                        OmValue::Object(
                            self.register_worksheet_handle(target_workbook, last_sheet_id)
                                .0,
                        ),
                        OmValue::Missing,
                        OmValue::Number(f64::from(sheet_type)),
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
                        OmValue::Number(f64::from(sheet_type)),
                    ]
                }
            };
            let added_sheet = self.add_worksheet(target_workbook, &placement_args)?;
            let added_sheet_id = match self.runtime_object(added_sheet.0)? {
                RuntimeObjectKind::Worksheet { sheet_id, .. } => sheet_id,
                _ => unreachable!("worksheet handle should resolve to a worksheet object"),
            };
            let target_part_uri = self
                .worksheet_model(target_workbook, added_sheet_id)?
                .part_uri
                .clone()
                .ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::InvalidState,
                        "target worksheet is missing a part uri",
                    )
                })?;

            {
                let runtime = self.runtime_workbook_mut(target_workbook)?;
                runtime.loaded.package.replace_part_bytes(
                    target_part_uri.as_str(),
                    source_sheet_data.source_xml.clone(),
                )?;
                runtime.loaded.state.replace_worksheet_data_for_sheet(
                    added_sheet_id,
                    WorksheetData {
                        cells: BTreeMap::new(),
                        source_xml: source_sheet_data.source_xml,
                        dirty: false,
                        dirty_cells: BTreeSet::new(),
                        ..WorksheetData::default()
                    },
                )?;
                runtime
                    .loaded
                    .state
                    .set_worksheet_visibility(added_sheet_id, source_visibility)?;
                runtime.mark_semantic_dirty();
            }
            self.find_state = None;
            self.cut_copy_mode = None;
            self.clipboard = None;

            let copied_name = {
                let worksheets = &self
                    .runtime_workbook(target_workbook)?
                    .loaded
                    .state
                    .worksheets();
                if !worksheets.iter().any(|worksheet| {
                    worksheet.id != added_sheet_id
                        && worksheet.name.eq_ignore_ascii_case(source_name.as_str())
                }) {
                    source_name.clone()
                } else {
                    let mut suffix = 2usize;
                    loop {
                        let suffix_text = format!(" ({suffix})");
                        let base_len = 31usize.saturating_sub(suffix_text.chars().count());
                        let base = source_name.chars().take(base_len).collect::<String>();
                        let candidate = format!("{base}{suffix_text}");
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
            self.dispatch_set(added_sheet.0, "Name", OmValue::Text(copied_name), &[])?;
            return Ok(added_sheet);
        }
        let source_pending_drawing_relationship_graphs = self
            .runtime_workbook(workbook)?
            .loaded
            .state
            .drawings
            .values()
            .filter(|drawing| drawing.host_sheet_id == sheet_id)
            .cloned()
            .collect::<Vec<_>>()
            .iter()
            .map(|drawing| {
                self.pending_drawing_relationship_graph_for_drawing(workbook, sheet_id, drawing)
            })
            .collect::<OmResult<Vec<_>>>()?
            .into_iter()
            .flatten()
            .map(|graph| (graph.source_drawing_part_uri.clone(), graph))
            .collect::<BTreeMap<_, _>>();
        let source_charts_for_pending_relationship_graphs = {
            let runtime = self.runtime_workbook(workbook)?;
            runtime
                .loaded
                .state
                .drawings
                .values()
                .filter(|drawing| drawing.host_sheet_id == sheet_id)
                .flat_map(|drawing| drawing.objects.iter())
                .filter_map(|object| match object {
                    DrawingObjectModel::ChartFrame(chart_object) => runtime
                        .loaded
                        .state
                        .charts
                        .get(&chart_object.chart_id)
                        .cloned()
                        .map(|chart| (chart_object.chart_id, chart)),
                    DrawingObjectModel::UnsupportedRaw { .. } => None,
                })
                .collect::<BTreeMap<_, _>>()
        };
        let source_pending_chart_relationship_graphs =
            source_charts_for_pending_relationship_graphs
                .iter()
                .map(|(chart_id, chart)| {
                    Ok((
                        *chart_id,
                        self.pending_chart_relationship_graph_for_chart(workbook, sheet_id, chart)?,
                    ))
                })
                .collect::<OmResult<BTreeMap<_, _>>>()?;
        let source_chart_support_part_sources = source_charts_for_pending_relationship_graphs
            .iter()
            .map(|(chart_id, chart)| {
                Ok((
                    *chart_id,
                    self.chart_support_part_sources_for_chart(workbook, sheet_id, chart)?,
                ))
            })
            .collect::<OmResult<BTreeMap<_, _>>>()?;
        let snapshot = self.spawn_single_sheet_workbook_from_source(
            workbook,
            sheet_id,
            Rect::single_cell(1, 1),
        )?;
        let result = (|| {
            let (
                source_name,
                source_visibility,
                source_sheet_data,
                source_support_parts,
                source_relationships_part,
                source_comment_parts,
                source_vml_parts,
                source_shared_strings_part,
                source_drawings,
                source_charts,
                source_has_drawing_support,
            ) = {
                let runtime = self.runtime_workbook(snapshot)?;
                let worksheet = runtime
                    .loaded
                    .state
                    .worksheets()
                    .iter()
                    .find(|worksheet| worksheet.id == sheet_id)
                    .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"))?;
                let sheet_data = runtime
                    .loaded
                    .state
                    .worksheet_data_for_sheet(sheet_id)?
                    .clone();
                let support_parts = runtime
                    .loaded
                    .worksheet_support_parts
                    .get(&sheet_id)
                    .cloned()
                    .ok_or_else(|| {
                        OmError::new(
                            OmErrorCode::InvalidState,
                            "worksheet support parts are missing",
                        )
                    })?;
                let source_has_drawing_support = runtime
                    .loaded
                    .sheet_drawing_support_parts
                    .get(&sheet_id)
                    .is_some_and(|support_parts| {
                        !support_parts.drawing_relationship_ids.is_empty()
                            || !support_parts.drawing_part_uris.is_empty()
                            || !support_parts.chart_part_uris.is_empty()
                    });
                let relationships_part = support_parts
                    .relationships_part_uri
                    .as_deref()
                    .map(|part_uri| {
                        let package_part = runtime.loaded.package.part(part_uri);
                        let mut source_bytes = support_parts
                            .relationships_part_source_bytes
                            .clone()
                            .or_else(|| package_part.map(|part| part.bytes.clone()))
                            .ok_or_else(|| {
                                OmError::new(
                                    OmErrorCode::InvalidState,
                                    "worksheet relationships part is missing",
                                )
                            })?;
                        if source_has_drawing_support {
                            source_bytes = strip_relationship_entries_by_type_or_target(
                                source_bytes.as_slice(),
                                &[DRAWING_RELATIONSHIP_TYPE],
                                &[],
                            )?;
                        }
                        Ok((
                            source_bytes,
                            package_part
                                .map(|part| part.compression)
                                .unwrap_or(CompressionMethod::Stored),
                        ))
                    })
                    .transpose()?;
                let comment_parts = support_parts
                    .comment_part_uris
                    .iter()
                    .map(|part_uri| {
                        let package_part = runtime.loaded.package.part(part_uri);
                        let source_bytes = support_parts
                            .comment_part_source_bytes
                            .get(part_uri)
                            .cloned()
                            .or_else(|| package_part.map(|part| part.bytes.clone()))
                            .ok_or_else(|| {
                                OmError::new(
                                    OmErrorCode::InvalidState,
                                    format!("worksheet comment part is missing: {part_uri}"),
                                )
                            })?;
                        Ok((
                            part_uri.clone(),
                            (
                                source_bytes,
                                package_part
                                    .map(|part| part.compression)
                                    .unwrap_or(CompressionMethod::Stored),
                            ),
                        ))
                    })
                    .collect::<OmResult<BTreeMap<_, _>>>()?;
                let vml_parts = support_parts
                    .vml_drawing_part_uris
                    .iter()
                    .map(|part_uri| {
                        let package_part = runtime.loaded.package.part(part_uri);
                        let source_bytes = support_parts
                            .vml_drawing_part_source_bytes
                            .get(part_uri)
                            .cloned()
                            .or_else(|| package_part.map(|part| part.bytes.clone()))
                            .ok_or_else(|| {
                                OmError::new(
                                    OmErrorCode::InvalidState,
                                    format!("worksheet VML drawing part is missing: {part_uri}"),
                                )
                            })?;
                        Ok((
                            part_uri.clone(),
                            (
                                source_bytes,
                                package_part
                                    .map(|part| part.compression)
                                    .unwrap_or(CompressionMethod::Stored),
                            ),
                        ))
                    })
                    .collect::<OmResult<BTreeMap<_, _>>>()?;
                let source_shared_strings_part = runtime
                    .loaded
                    .package
                    .part(SHARED_STRINGS_PART_NAME)
                    .map(|part| {
                        (
                            part.bytes.clone(),
                            part.content_type.clone(),
                            part.compression,
                        )
                    });
                let source_drawings = runtime
                    .loaded
                    .state
                    .drawings
                    .values()
                    .filter(|drawing| drawing.host_sheet_id == sheet_id)
                    .cloned()
                    .collect::<Vec<_>>();
                let source_chart_ids = source_drawings
                    .iter()
                    .flat_map(|drawing| drawing.objects.iter())
                    .filter_map(|object| match object {
                        DrawingObjectModel::ChartFrame(chart_object) => Some(chart_object.chart_id),
                        DrawingObjectModel::UnsupportedRaw { .. } => None,
                    })
                    .collect::<BTreeSet<_>>();
                let mut source_charts = BTreeMap::new();
                for chart_id in source_chart_ids {
                    let chart = runtime
                        .loaded
                        .state
                        .charts
                        .get(&chart_id)
                        .ok_or_else(|| {
                            OmError::new(OmErrorCode::InvalidState, "worksheet chart is missing")
                        })?
                        .clone();
                    source_charts.insert(chart_id, chart);
                }
                (
                    worksheet.name.clone(),
                    worksheet.visibility,
                    sheet_data,
                    support_parts,
                    relationships_part,
                    comment_parts,
                    vml_parts,
                    source_shared_strings_part,
                    source_drawings,
                    source_charts,
                    source_has_drawing_support,
                )
            };
            for object in source_drawings
                .iter()
                .flat_map(|drawing| drawing.objects.iter())
            {
                let DrawingObjectModel::UnsupportedRaw {
                    id, raw_anchor_xml, ..
                } = object
                else {
                    continue;
                };
                if raw_anchor_xml.trim().is_empty() {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        format!("opaque drawing object {} has no anchor XML", id.0),
                    ));
                }
            }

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
                            OmError::new(OmErrorCode::InvalidState, "workbook has no worksheets")
                        })?;
                    vec![
                        OmValue::Missing,
                        OmValue::Object(
                            self.register_worksheet_handle(target_workbook, last_sheet_id)
                                .0,
                        ),
                    ]
                } else {
                    let before_sheet_id = worksheets[insertion_index].id;
                    vec![OmValue::Object(
                        self.register_worksheet_handle(target_workbook, before_sheet_id)
                            .0,
                    )]
                }
            };
            let added_sheet = self.add_worksheet(target_workbook, &placement_args)?;
            let added_sheet_id = match self.runtime_object(added_sheet.0)? {
                RuntimeObjectKind::Worksheet { sheet_id, .. } => sheet_id,
                _ => unreachable!("worksheet handle should resolve to a worksheet object"),
            };
            let target_part_uri = self
                .worksheet_model(target_workbook, added_sheet_id)?
                .part_uri
                .clone()
                .ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::InvalidState,
                        "target worksheet is missing a part uri",
                    )
                })?;

            {
                let runtime = self.runtime_workbook_mut(target_workbook)?;
                let mut copied_sheet_data = source_sheet_data;
                runtime.loaded.package.replace_part_bytes(
                    target_part_uri.as_str(),
                    copied_sheet_data.source_xml.clone(),
                )?;
                let target_relationships_part_uri =
                    worksheet_relationships_part_uri_for(target_part_uri.as_str());
                let mut used_part_names = runtime
                    .loaded
                    .package
                    .parts()
                    .iter()
                    .map(|part| part.name.clone())
                    .collect::<BTreeSet<_>>();
                let comment_part_uri_map = source_support_parts
                    .comment_part_uris
                    .iter()
                    .map(|part_uri| {
                        (
                            part_uri.clone(),
                            next_available_sequential_part_uri(
                                &mut used_part_names,
                                "xl/comments",
                                ".xml",
                            ),
                        )
                    })
                    .collect::<BTreeMap<_, _>>();
                let vml_part_uri_map = source_support_parts
                    .vml_drawing_part_uris
                    .iter()
                    .map(|part_uri| {
                        (
                            part_uri.clone(),
                            next_available_sequential_part_uri(
                                &mut used_part_names,
                                "xl/drawings/vmlDrawing",
                                ".vml",
                            ),
                        )
                    })
                    .collect::<BTreeMap<_, _>>();
                let rewritten_relationship_targets = source_support_parts
                    .comment_relationships
                    .iter()
                    .filter_map(|binding| {
                        comment_part_uri_map
                            .get(&binding.target)
                            .cloned()
                            .map(|target| (binding.relationship_id.clone(), target))
                    })
                    .chain(
                        source_support_parts
                            .legacy_drawing_relationships
                            .iter()
                            .filter_map(|binding| {
                                vml_part_uri_map
                                    .get(&binding.target)
                                    .cloned()
                                    .map(|target| (binding.relationship_id.clone(), target))
                            }),
                    )
                    .collect::<BTreeMap<_, _>>();
                let mut content_types_xml = runtime
                    .loaded
                    .package
                    .part(CONTENT_TYPES_PART_NAME)
                    .ok_or_else(|| {
                        OmError::new(
                            OmErrorCode::Parse,
                            format!("workbook package is missing {CONTENT_TYPES_PART_NAME}"),
                        )
                    })?
                    .bytes
                    .clone();
                for part_uri in comment_part_uri_map.values() {
                    content_types_xml = append_content_type_override_if_missing(
                        content_types_xml.as_slice(),
                        part_uri.as_str(),
                        COMMENTS_PART_CONTENT_TYPE,
                    )?;
                }
                if !vml_part_uri_map.is_empty() {
                    content_types_xml = append_content_type_default_if_missing(
                        content_types_xml.as_slice(),
                        "vml",
                        VML_DRAWING_CONTENT_TYPE,
                    )?;
                }
                if let Some((bytes, content_type, compression)) =
                    source_shared_strings_part.as_ref()
                {
                    if let Some(target_shared_strings_part) =
                        runtime.loaded.package.part(SHARED_STRINGS_PART_NAME)
                    {
                        if target_shared_strings_part.bytes.as_slice() != bytes.as_slice() {
                            copied_sheet_data.dirty = true;
                            copied_sheet_data
                                .dirty_cells
                                .extend(copied_sheet_data.cells.keys().copied());
                        }
                    } else {
                        let content_type = content_type
                            .as_deref()
                            .unwrap_or(SHARED_STRINGS_PART_CONTENT_TYPE);
                        runtime.loaded.package.add_part(OpcPart {
                            name: SHARED_STRINGS_PART_NAME.to_string(),
                            content_type: Some(content_type.to_string()),
                            compression: *compression,
                            bytes: bytes.clone(),
                        })?;
                        content_types_xml = append_content_type_override_if_missing(
                            content_types_xml.as_slice(),
                            SHARED_STRINGS_PART_NAME,
                            content_type,
                        )?;
                    }
                }
                runtime
                    .loaded
                    .package
                    .replace_part_bytes(CONTENT_TYPES_PART_NAME, content_types_xml)?;

                let rewritten_relationships_part =
                    if let Some((relationships_bytes, relationships_compression)) =
                        source_relationships_part.as_ref()
                    {
                        let rewritten_bytes = if rewritten_relationship_targets.is_empty() {
                            relationships_bytes.clone()
                        } else {
                            rewrite_relationship_targets(
                                relationships_bytes.as_slice(),
                                &rewritten_relationship_targets,
                                target_part_uri.as_str(),
                            )?
                        };
                        if runtime
                            .loaded
                            .package
                            .contains(&target_relationships_part_uri)
                        {
                            runtime.loaded.package.replace_part_bytes(
                                target_relationships_part_uri.as_str(),
                                rewritten_bytes.clone(),
                            )?;
                        } else {
                            runtime.loaded.package.add_part(OpcPart {
                                name: target_relationships_part_uri.clone(),
                                content_type: Some(RELATIONSHIPS_PART_CONTENT_TYPE.to_string()),
                                compression: *relationships_compression,
                                bytes: rewritten_bytes.clone(),
                            })?;
                        }
                        Some(rewritten_bytes)
                    } else {
                        None
                    };
                for (source_part_uri, target_part_uri) in &comment_part_uri_map {
                    let (part_bytes, compression) =
                        source_comment_parts.get(source_part_uri).ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                format!("worksheet comment part is missing: {source_part_uri}"),
                            )
                        })?;
                    runtime.loaded.package.add_part(OpcPart {
                        name: target_part_uri.clone(),
                        content_type: Some(COMMENTS_PART_CONTENT_TYPE.to_string()),
                        compression: *compression,
                        bytes: part_bytes.clone(),
                    })?;
                }
                for (source_part_uri, target_part_uri) in &vml_part_uri_map {
                    let (part_bytes, compression) =
                        source_vml_parts.get(source_part_uri).ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                format!("worksheet VML drawing part is missing: {source_part_uri}"),
                            )
                        })?;
                    runtime.loaded.package.add_part(OpcPart {
                        name: target_part_uri.clone(),
                        content_type: Some(VML_DRAWING_CONTENT_TYPE.to_string()),
                        compression: *compression,
                        bytes: part_bytes.clone(),
                    })?;
                }
                runtime
                    .loaded
                    .state
                    .replace_worksheet_data_for_sheet(added_sheet_id, copied_sheet_data)?;
                runtime
                    .loaded
                    .state
                    .set_worksheet_visibility(added_sheet_id, source_visibility)?;

                let mut copied_support_parts = source_support_parts;
                copied_support_parts.worksheet_part_uri = Some(target_part_uri.clone());
                copied_support_parts.relationships_part_uri = rewritten_relationships_part
                    .as_ref()
                    .map(|_| target_relationships_part_uri);
                copied_support_parts.relationships_part_source_bytes = rewritten_relationships_part;
                if source_has_drawing_support || !rewritten_relationship_targets.is_empty() {
                    copied_support_parts.relationships_summary = None;
                }
                copied_support_parts.comment_part_uris = copied_support_parts
                    .comment_part_uris
                    .iter()
                    .map(|part_uri| {
                        comment_part_uri_map
                            .get(part_uri)
                            .cloned()
                            .unwrap_or_else(|| part_uri.clone())
                    })
                    .collect();
                copied_support_parts.comment_anchor_refs = copied_support_parts
                    .comment_anchor_refs
                    .iter()
                    .map(|(part_uri, refs)| {
                        (
                            comment_part_uri_map
                                .get(part_uri)
                                .cloned()
                                .unwrap_or_else(|| part_uri.clone()),
                            refs.clone(),
                        )
                    })
                    .collect();
                copied_support_parts.comment_part_source_bytes = copied_support_parts
                    .comment_part_source_bytes
                    .iter()
                    .map(|(part_uri, bytes)| {
                        (
                            comment_part_uri_map
                                .get(part_uri)
                                .cloned()
                                .unwrap_or_else(|| part_uri.clone()),
                            bytes.clone(),
                        )
                    })
                    .collect();
                copied_support_parts.comment_summaries = copied_support_parts
                    .comment_summaries
                    .iter()
                    .map(|(part_uri, summary)| {
                        (
                            comment_part_uri_map
                                .get(part_uri)
                                .cloned()
                                .unwrap_or_else(|| part_uri.clone()),
                            summary.clone(),
                        )
                    })
                    .collect();
                copied_support_parts.vml_drawing_part_uris = copied_support_parts
                    .vml_drawing_part_uris
                    .iter()
                    .map(|part_uri| {
                        vml_part_uri_map
                            .get(part_uri)
                            .cloned()
                            .unwrap_or_else(|| part_uri.clone())
                    })
                    .collect();
                copied_support_parts.vml_drawing_part_source_bytes = copied_support_parts
                    .vml_drawing_part_source_bytes
                    .iter()
                    .map(|(part_uri, bytes)| {
                        (
                            vml_part_uri_map
                                .get(part_uri)
                                .cloned()
                                .unwrap_or_else(|| part_uri.clone()),
                            bytes.clone(),
                        )
                    })
                    .collect();
                copied_support_parts.vml_drawing_summaries = copied_support_parts
                    .vml_drawing_summaries
                    .iter()
                    .map(|(part_uri, summary)| {
                        (
                            vml_part_uri_map
                                .get(part_uri)
                                .cloned()
                                .unwrap_or_else(|| part_uri.clone()),
                            summary.clone(),
                        )
                    })
                    .collect();
                copied_support_parts.comment_relationships = copied_support_parts
                    .comment_relationships
                    .iter()
                    .map(|binding| excel_xlsx::WorksheetRelationshipBinding {
                        relationship_id: binding.relationship_id.clone(),
                        target: comment_part_uri_map
                            .get(&binding.target)
                            .cloned()
                            .unwrap_or_else(|| binding.target.clone()),
                    })
                    .collect();
                copied_support_parts.legacy_drawing_relationships = copied_support_parts
                    .legacy_drawing_relationships
                    .iter()
                    .map(|binding| excel_xlsx::WorksheetRelationshipBinding {
                        relationship_id: binding.relationship_id.clone(),
                        target: vml_part_uri_map
                            .get(&binding.target)
                            .cloned()
                            .unwrap_or_else(|| binding.target.clone()),
                    })
                    .collect();
                runtime
                    .loaded
                    .worksheet_support_parts
                    .insert(added_sheet_id, copied_support_parts);
                if !source_drawings.is_empty() {
                    let workbook_id = runtime.loaded.state.model().id;
                    let mut next_drawing_id = runtime
                        .loaded
                        .state
                        .drawings
                        .keys()
                        .map(|drawing_id| drawing_id.0)
                        .max()
                        .unwrap_or_default()
                        + 1;
                    let mut next_chart_id = runtime
                        .loaded
                        .state
                        .charts
                        .keys()
                        .map(|chart_id| chart_id.0)
                        .max()
                        .unwrap_or_default()
                        + 1;
                    let mut next_chart_object_id = runtime
                        .loaded
                        .state
                        .drawings
                        .values()
                        .flat_map(|drawing| drawing.objects.iter())
                        .filter_map(|object| match object {
                            DrawingObjectModel::ChartFrame(chart_object) => Some(chart_object.id.0),
                            DrawingObjectModel::UnsupportedRaw { id, .. } => Some(id.0),
                        })
                        .max()
                        .unwrap_or_default()
                        + 1;
                    let mut chart_id_map = BTreeMap::<ChartId, ChartId>::new();
                    for source_drawing in &source_drawings {
                        let drawing_id = DrawingId(next_drawing_id);
                        next_drawing_id += 1;
                        let mut copied_objects = Vec::new();
                        for object in &source_drawing.objects {
                            match object {
                                DrawingObjectModel::ChartFrame(source_chart_object) => {
                                    let chart_id = if let Some(chart_id) =
                                        chart_id_map.get(&source_chart_object.chart_id)
                                    {
                                        *chart_id
                                    } else {
                                        let chart_id = ChartId(next_chart_id);
                                        next_chart_id += 1;
                                        let source_chart = source_charts
                                            .get(&source_chart_object.chart_id)
                                            .ok_or_else(|| {
                                                OmError::new(
                                                    OmErrorCode::InvalidState,
                                                    "worksheet chart is missing",
                                                )
                                            })?;
                                        let mut copied_chart = source_chart.clone();
                                        copied_chart.id = chart_id;
                                        copied_chart.workbook_id = workbook_id;
                                        copied_chart.raw_part_uri = None;
                                        copied_chart.content_dirty = true;
                                        copied_chart.dirty = true;
                                        runtime.loaded.state.charts.insert(chart_id, copied_chart);
                                        if let Some(support_sources) =
                                            source_chart_support_part_sources
                                                .get(&source_chart_object.chart_id)
                                            && !support_sources.is_empty()
                                        {
                                            runtime
                                                .chart_support_part_sources
                                                .insert(chart_id, support_sources.clone());
                                        }
                                        if let Some(graph) =
                                            source_pending_chart_relationship_graphs
                                                .get(&source_chart_object.chart_id)
                                                .and_then(Option::as_ref)
                                        {
                                            runtime
                                                .loaded
                                                .pending_chart_relationship_graphs
                                                .insert(chart_id, graph.clone());
                                        }
                                        chart_id_map.insert(source_chart_object.chart_id, chart_id);
                                        chart_id
                                    };
                                    let chart_object_id = ChartObjectId(next_chart_object_id);
                                    next_chart_object_id += 1;
                                    let mut copied_chart_object = source_chart_object.clone();
                                    copied_chart_object.id = chart_object_id;
                                    copied_chart_object.workbook_id = workbook_id;
                                    copied_chart_object.host_sheet_id = added_sheet_id;
                                    copied_chart_object.chart_id = chart_id;
                                    copied_chart_object.non_visual_id =
                                        u32::try_from(chart_object_id.0).ok();
                                    copied_chart_object.raw_binding = None;
                                    copied_chart_object.dirty = true;
                                    copied_objects
                                        .push(DrawingObjectModel::ChartFrame(copied_chart_object));
                                }
                                DrawingObjectModel::UnsupportedRaw { .. } => {
                                    let mut copied_object = object.clone();
                                    let DrawingObjectModel::UnsupportedRaw {
                                        id, raw_part_uri, ..
                                    } = &mut copied_object
                                    else {
                                        unreachable!("opaque drawing object clone")
                                    };
                                    *id = DrawingObjectId(next_chart_object_id);
                                    next_chart_object_id += 1;
                                    *raw_part_uri = None;
                                    copied_objects.push(copied_object);
                                }
                            }
                        }
                        if !copied_objects.is_empty() {
                            let mut copied_drawing = source_drawing.clone();
                            copied_drawing.id = drawing_id;
                            copied_drawing.workbook_id = workbook_id;
                            copied_drawing.host_sheet_id = added_sheet_id;
                            copied_drawing.objects = copied_objects;
                            copied_drawing.raw_part_uri = None;
                            copied_drawing.dirty = true;
                            runtime
                                .loaded
                                .state
                                .drawings
                                .insert(drawing_id, copied_drawing);
                            if let Some(graph) =
                                source_drawing.raw_part_uri.as_ref().and_then(|part_uri| {
                                    source_pending_drawing_relationship_graphs.get(part_uri)
                                })
                            {
                                runtime
                                    .loaded
                                    .pending_drawing_relationship_graphs
                                    .insert(drawing_id, graph.clone());
                            }
                        }
                    }
                }
            }
            self.find_state = None;
            self.cut_copy_mode = None;
            self.clipboard = None;

            let copied_name = {
                let worksheets = &self
                    .runtime_workbook(target_workbook)?
                    .loaded
                    .state
                    .worksheets();
                if !worksheets.iter().any(|worksheet| {
                    worksheet.id != added_sheet_id
                        && worksheet.name.eq_ignore_ascii_case(source_name.as_str())
                }) {
                    source_name.clone()
                } else {
                    let mut suffix = 2usize;
                    loop {
                        let suffix_text = format!(" ({suffix})");
                        let base_len = 31usize.saturating_sub(suffix_text.chars().count());
                        let base = source_name.chars().take(base_len).collect::<String>();
                        let candidate = format!("{base}{suffix_text}");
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
            self.dispatch_set(added_sheet.0, "Name", OmValue::Text(copied_name), &[])?;
            Ok(added_sheet)
        })();
        let close_result = self.close_workbook(snapshot);
        match (result, close_result) {
            (Ok(value), Ok(())) => Ok(value),
            (Ok(_), Err(error)) => Err(error),
            (Err(error), _) => Err(error),
        }
    }

    fn move_worksheet(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        args: &[OmValue],
    ) -> OmResult<()> {
        if args.len() > 2 {
            return Err(OmError::invalid_argument(
                "Worksheet.Move accepts at most Before and After arguments",
            ));
        }

        let placement_target =
            self.worksheet_placement_target(workbook, args.first(), args.get(1), "Worksheet.Move")?;

        if placement_target.is_none() {
            let (read_only, source_sheet_count) = {
                let runtime = self.runtime_workbook(workbook)?;
                (runtime.read_only, runtime.loaded.state.worksheets().len())
            };
            if read_only {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    "cannot modify a read-only workbook",
                ));
            }
            Self::ensure_pivot_sheet_lifecycle_supported(
                self.runtime_workbook(workbook)?,
                "Worksheet.Move",
            )?;
            let selection_rect = self
                .selection
                .filter(|selection| {
                    selection.workbook == workbook && selection.sheet_id == sheet_id
                })
                .map(|selection| selection.rect)
                .unwrap_or(Rect::single_cell(1, 1));
            self.spawn_single_sheet_workbook_from_source(workbook, sheet_id, selection_rect)?;

            if source_sheet_count > 1 {
                self.delete_worksheet(workbook, sheet_id, false)?;
            } else {
                self.close_workbook(workbook)?;
            }
            return Ok(());
        }

        let (target_workbook, insertion_index) =
            placement_target.expect("Worksheet.Move placement target");
        if target_workbook != workbook {
            let (read_only, source_sheet_count) = {
                let runtime = self.runtime_workbook(workbook)?;
                (runtime.read_only, runtime.loaded.state.worksheets().len())
            };
            if read_only {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    "cannot modify a read-only workbook",
                ));
            }
            Self::ensure_pivot_sheet_lifecycle_supported(
                self.runtime_workbook(workbook)?,
                "Worksheet.Move",
            )?;
            Self::ensure_pivot_sheet_lifecycle_supported(
                self.runtime_workbook(target_workbook)?,
                "Worksheet.Move",
            )?;
            self.copy_basic_worksheet_to_workbook(
                workbook,
                sheet_id,
                target_workbook,
                insertion_index,
            )?;
            if source_sheet_count > 1 {
                self.delete_worksheet(workbook, sheet_id, false)?;
            } else {
                self.close_workbook(workbook)?;
            }
            return Ok(());
        }

        let runtime = self.runtime_workbook_mut(workbook)?;
        if runtime.read_only {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "cannot modify a read-only workbook",
            ));
        }

        let current_index = runtime
            .loaded
            .state
            .worksheets()
            .iter()
            .position(|worksheet| worksheet.id == sheet_id)
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"))?;
        let mut target_index = insertion_index.min(runtime.loaded.state.worksheets().len());
        if target_index > current_index {
            target_index -= 1;
        }
        if target_index == current_index {
            return Ok(());
        }

        let mut reordered_worksheets = runtime.loaded.state.worksheets().to_vec();
        let worksheet = reordered_worksheets.remove(current_index);
        reordered_worksheets.insert(target_index, worksheet);
        let ordered_sheet_ids = reordered_worksheets
            .iter()
            .map(|worksheet| worksheet.id)
            .collect::<Vec<_>>();
        runtime
            .loaded
            .state
            .validate_worksheet_reorder(ordered_sheet_ids.as_slice())?;
        let workbook_xml = runtime
            .loaded
            .package
            .part(WORKBOOK_PART_NAME)
            .ok_or_else(|| {
                OmError::new(
                    OmErrorCode::Parse,
                    format!("workbook package is missing {WORKBOOK_PART_NAME}"),
                )
            })?
            .bytes
            .clone();
        runtime.loaded.package.replace_part_bytes(
            WORKBOOK_PART_NAME,
            reorder_workbook_sheet_entries(workbook_xml.as_slice(), &reordered_worksheets)?,
        )?;
        runtime
            .loaded
            .state
            .reorder_worksheets(ordered_sheet_ids.as_slice())?;
        runtime.mark_semantic_dirty();
        self.find_state = None;
        self.cut_copy_mode = None;
        self.clipboard = None;

        Ok(())
    }

    fn delete_worksheet(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        respect_display_alerts: bool,
    ) -> OmResult<bool> {
        let deleted_was_active = self.active_workbook == Some(workbook)
            && self.selection.is_some_and(|selection| {
                selection.workbook == workbook && selection.sheet_id == sheet_id
            });
        let replacement_sheet_id = {
            let runtime = self.runtime_workbook(workbook)?;
            if runtime.read_only {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    "cannot modify a read-only workbook",
                ));
            }
            if runtime.loaded.state.worksheets().len() <= 1 {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    "cannot delete the last worksheet in a workbook",
                ));
            }
            let worksheet_index = runtime
                .loaded
                .state
                .worksheets()
                .iter()
                .position(|worksheet| worksheet.id == sheet_id)
                .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"))?;
            if runtime.loaded.state.worksheets()[worksheet_index].visibility
                == SheetVisibility::Visible
                && runtime
                    .loaded
                    .state
                    .worksheets()
                    .iter()
                    .filter(|worksheet| worksheet.visibility == SheetVisibility::Visible)
                    .count()
                    <= 1
            {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    "cannot delete the last visible worksheet in a workbook",
                ));
            }
            if respect_display_alerts && self.display_alerts {
                return Ok(false);
            }
            runtime
                .loaded
                .state
                .worksheets()
                .iter()
                .enumerate()
                .find(|(index, worksheet)| {
                    *index != worksheet_index && worksheet.visibility == SheetVisibility::Visible
                })
                .map(|(_, worksheet)| worksheet.id)
                .or_else(|| {
                    if worksheet_index < runtime.loaded.state.worksheets().len() - 1 {
                        Some(runtime.loaded.state.worksheets()[worksheet_index + 1].id)
                    } else {
                        Some(runtime.loaded.state.worksheets()[worksheet_index - 1].id)
                    }
                })
                .expect("replacement worksheet should exist")
        };
        let removed_package_graph_part_uris = {
            let (charts, drawings, mut removed_owner_part_uris) = {
                let runtime = self.runtime_workbook(workbook)?;
                let state = &runtime.loaded.state;
                let drawings = state
                    .drawings
                    .values()
                    .filter(|drawing| drawing.host_sheet_id == sheet_id)
                    .cloned()
                    .collect::<Vec<_>>();
                let mut hosted_chart_ids = state
                    .drawings
                    .values()
                    .filter(|drawing| drawing.host_sheet_id == sheet_id)
                    .flat_map(|drawing| drawing.objects.iter())
                    .filter_map(|object| match object {
                        DrawingObjectModel::ChartFrame(chart_object) => Some(chart_object.chart_id),
                        DrawingObjectModel::UnsupportedRaw { .. } => None,
                    })
                    .collect::<BTreeSet<_>>();
                if let Some(binding) = state.chart_sheets.get(&sheet_id) {
                    hosted_chart_ids.insert(binding.chart_id);
                }
                let charts = hosted_chart_ids
                    .into_iter()
                    .filter(|chart_id| {
                        !state
                            .chart_sheets
                            .iter()
                            .any(|(candidate_sheet_id, binding)| {
                                *candidate_sheet_id != sheet_id && binding.chart_id == *chart_id
                            })
                            && !state.drawings.values().any(|drawing| {
                                drawing.host_sheet_id != sheet_id
                                    && drawing.objects.iter().any(|object| match object {
                                        DrawingObjectModel::ChartFrame(chart_object) => {
                                            chart_object.chart_id == *chart_id
                                        }
                                        DrawingObjectModel::UnsupportedRaw { .. } => false,
                                    })
                            })
                    })
                    .filter_map(|chart_id| state.charts.get(&chart_id).cloned())
                    .collect::<Vec<_>>();
                let mut removed_owner_part_uris = state
                    .worksheets()
                    .iter()
                    .find(|worksheet| worksheet.id == sheet_id)
                    .and_then(|worksheet| worksheet.part_uri.clone())
                    .into_iter()
                    .collect::<BTreeSet<_>>();
                removed_owner_part_uris.extend(
                    state
                        .drawings
                        .values()
                        .filter(|drawing| drawing.host_sheet_id == sheet_id)
                        .filter_map(|drawing| drawing.raw_part_uri.clone()),
                );
                (charts, drawings, removed_owner_part_uris)
            };
            let mut chart_graphs = Vec::new();
            for chart in charts {
                let Some(chart_part_uri) = chart.raw_part_uri.as_ref() else {
                    continue;
                };
                removed_owner_part_uris.insert(chart_part_uri.clone());
                if let Some(graph) =
                    self.pending_chart_relationship_graph_for_chart(workbook, sheet_id, &chart)?
                {
                    chart_graphs.push(graph);
                }
            }
            let mut drawing_graphs = Vec::new();
            for drawing in drawings {
                if let Some(graph) = self
                    .pending_drawing_relationship_graph_for_drawing(workbook, sheet_id, &drawing)?
                {
                    drawing_graphs.push(graph);
                }
            }
            let part_graphs = chart_graphs
                .iter()
                .map(|graph| &graph.parts)
                .chain(drawing_graphs.iter().map(|graph| &graph.parts))
                .collect::<Vec<_>>();
            exclusively_owned_package_graph_part_uris(
                &self.runtime_workbook(workbook)?.loaded.package,
                &removed_owner_part_uris,
                &part_graphs,
            )?
        };

        let snapshot = self.begin_runtime_workbook_mutation(workbook)?;
        let result = (|| {
            let (removed_chart_object_ids, removed_chart_ids) = {
                let runtime = self.runtime_workbook_mut(workbook)?;
                let (_, removed_worksheet, _) =
                    runtime.loaded.state.remove_worksheet_with_data(sheet_id)?;
                let removed_support_parts =
                    runtime.loaded.worksheet_support_parts.remove(&sheet_id);
                let removed_sheet_drawing_support_parts =
                    runtime.loaded.sheet_drawing_support_parts.remove(&sheet_id);
                let removed_chart_sheet_binding =
                    runtime.loaded.state.chart_sheets.remove(&sheet_id);
                let removed_drawing_ids = runtime
                    .loaded
                    .state
                    .drawings
                    .iter()
                    .filter_map(|(drawing_id, drawing)| {
                        (drawing.host_sheet_id == sheet_id).then_some(*drawing_id)
                    })
                    .collect::<Vec<_>>();
                let mut removed_chart_object_ids = BTreeSet::new();
                let mut removed_chart_ids = BTreeSet::new();
                let mut drawing_chart_part_uris_to_remove = BTreeSet::<String>::new();
                for drawing_id in removed_drawing_ids {
                    runtime
                        .loaded
                        .pending_drawing_relationship_graphs
                        .remove(&drawing_id);
                    if let Some(drawing) = runtime.loaded.state.drawings.remove(&drawing_id) {
                        if let Some(part_uri) = drawing.raw_part_uri {
                            drawing_chart_part_uris_to_remove
                                .insert(worksheet_relationships_part_uri_for(part_uri.as_str()));
                            drawing_chart_part_uris_to_remove.insert(part_uri);
                        }
                        for object in drawing.objects {
                            if let DrawingObjectModel::ChartFrame(chart_object) = object {
                                removed_chart_object_ids.insert(chart_object.id);
                                removed_chart_ids.insert(chart_object.chart_id);
                            }
                        }
                    }
                }
                if let Some(binding) = removed_chart_sheet_binding {
                    removed_chart_ids.insert(binding.chart_id);
                }
                let removed_chart_ids = removed_chart_ids
                    .into_iter()
                    .filter(|chart_id| {
                        !runtime
                            .loaded
                            .state
                            .chart_sheets
                            .values()
                            .any(|binding| binding.chart_id == *chart_id)
                            && !runtime.loaded.state.drawings.values().any(|drawing| {
                                drawing.objects.iter().any(|object| match object {
                                    DrawingObjectModel::ChartFrame(chart_object) => {
                                        chart_object.chart_id == *chart_id
                                    }
                                    DrawingObjectModel::UnsupportedRaw { .. } => false,
                                })
                            })
                    })
                    .collect::<Vec<_>>();
                let removed_chart_ids_for_handles = removed_chart_ids.clone();
                let mut removed_chart_part_uris = BTreeSet::<String>::new();
                for chart_id in removed_chart_ids {
                    runtime
                        .loaded
                        .pending_chart_relationship_graphs
                        .remove(&chart_id);
                    runtime.chart_support_part_sources.remove(&chart_id);
                    if let Some(chart) = runtime.loaded.state.charts.remove(&chart_id)
                        && let Some(part_uri) = chart.raw_part_uri
                    {
                        removed_chart_part_uris.insert(part_uri.clone());
                        drawing_chart_part_uris_to_remove.insert(part_uri);
                    }
                }
                if let Some(support_parts) = removed_sheet_drawing_support_parts.as_ref() {
                    drawing_chart_part_uris_to_remove
                        .extend(support_parts.drawing_part_uris.iter().cloned());
                    drawing_chart_part_uris_to_remove.extend(
                        support_parts
                            .drawing_relationships_part_uris
                            .iter()
                            .cloned(),
                    );
                    for chart_part_uri in &removed_chart_part_uris {
                        if let Some(summary) = support_parts.chart_summaries.get(chart_part_uri) {
                            if let Some(chart_rels_part_uri) =
                                summary.relationships_part_uri.as_ref()
                            {
                                drawing_chart_part_uris_to_remove
                                    .insert(chart_rels_part_uri.clone());
                            }
                            for relationship in &summary.support_relationships {
                                drawing_chart_part_uris_to_remove
                                    .insert(relationship.target.clone());
                            }
                        }
                    }
                }

                let workbook_xml = runtime
                    .loaded
                    .package
                    .part(WORKBOOK_PART_NAME)
                    .ok_or_else(|| {
                        OmError::new(
                            OmErrorCode::Parse,
                            format!("workbook package is missing {WORKBOOK_PART_NAME}"),
                        )
                    })?
                    .bytes
                    .clone();
                runtime.loaded.package.replace_part_bytes(
                    WORKBOOK_PART_NAME,
                    strip_workbook_sheet_entry(
                        workbook_xml.as_slice(),
                        sheet_id,
                        removed_worksheet.relationship_id.as_deref(),
                    )?,
                )?;

                let workbook_rels_part_name = runtime
                    .loaded
                    .support_parts
                    .workbook_relationships_part_uri
                    .clone()
                    .unwrap_or_else(|| WORKBOOK_RELS_PART_NAME.to_string());
                let mut relationship_ids_to_strip = Vec::<String>::new();
                if let Some(relationship_id) = removed_worksheet.relationship_id.as_ref() {
                    relationship_ids_to_strip.push(relationship_id.clone());
                }
                if !relationship_ids_to_strip.is_empty()
                    && let Some(workbook_rels_xml) = runtime
                        .loaded
                        .package
                        .part(workbook_rels_part_name.as_str())
                        .map(|part| part.bytes.clone())
                {
                    runtime.loaded.package.replace_part_bytes(
                        workbook_rels_part_name.as_str(),
                        strip_relationship_entries_by_id(
                            workbook_rels_xml.as_slice(),
                            &relationship_ids_to_strip,
                        )?,
                    )?;
                }

                let mut package_parts_to_remove = BTreeSet::<String>::new();
                let mut content_type_overrides_to_strip = Vec::<String>::new();
                if let Some(part_uri) = removed_worksheet.part_uri.as_ref() {
                    package_parts_to_remove.insert(part_uri.clone());
                    content_type_overrides_to_strip.push(part_uri.clone());
                    if removed_support_parts.is_none() {
                        package_parts_to_remove
                            .insert(worksheet_relationships_part_uri_for(part_uri));
                    }
                }
                if let Some(relationships_part_uri) = removed_support_parts
                    .as_ref()
                    .and_then(|support_parts| support_parts.relationships_part_uri.as_deref())
                {
                    package_parts_to_remove.insert(relationships_part_uri.to_string());
                }
                for part_uri in drawing_chart_part_uris_to_remove {
                    package_parts_to_remove.insert(part_uri.clone());
                    content_type_overrides_to_strip.push(part_uri);
                }
                for part_uri in removed_package_graph_part_uris {
                    package_parts_to_remove
                        .insert(worksheet_relationships_part_uri_for(part_uri.as_str()));
                    package_parts_to_remove.insert(part_uri.clone());
                    content_type_overrides_to_strip.push(part_uri);
                }
                for part_uri in package_parts_to_remove {
                    runtime.loaded.package.remove_part(part_uri.as_str());
                }
                if !content_type_overrides_to_strip.is_empty()
                    && let Some(content_types_xml) = runtime
                        .loaded
                        .package
                        .part(CONTENT_TYPES_PART_NAME)
                        .map(|part| part.bytes.clone())
                {
                    runtime.loaded.package.replace_part_bytes(
                        CONTENT_TYPES_PART_NAME,
                        strip_content_type_overrides(
                            content_types_xml.as_slice(),
                            &content_type_overrides_to_strip,
                        )?,
                    )?;
                }

                runtime.mark_semantic_dirty();
                (
                    removed_chart_object_ids.into_iter().collect::<Vec<_>>(),
                    removed_chart_ids_for_handles,
                )
            };

            self.invalidate_workbook_calc_chain(workbook)?;
            self.invalidate_sheet_object_handles(workbook, sheet_id);
            for chart_object_id in removed_chart_object_ids {
                self.stale_chart_object_handles_for_id(workbook, chart_object_id);
            }
            for chart_id in removed_chart_ids {
                self.stale_chart_handles_for_chart(workbook, chart_id);
            }
            if deleted_was_active {
                self.set_selection(workbook, replacement_sheet_id, Rect::single_cell(1, 1));
            }
            self.find_state = None;
            self.cut_copy_mode = None;
            self.clipboard = None;
            if let Some((chart_workbook, chart_id, _)) = self.active_chart
                && chart_workbook == workbook
                && self.chart_model(workbook, chart_id).is_err()
            {
                self.active_chart = None;
            }

            Ok(true)
        })();

        if result.is_err() {
            self.rollback_runtime_workbook_mutation(snapshot);
        }

        result
    }

    fn resolve_workbook_item(&self, args: &[OmValue]) -> OmResult<OmValue> {
        if args.len() != 1 {
            return Err(OmError::invalid_argument(
                "Workbooks.Item expects a single workbook index or name",
            ));
        }

        let workbook = match &args[0] {
            OmValue::Number(index) => {
                let index = coerce_positive_index(*index, "Workbooks.Item index")?;
                self.workbooks
                    .keys()
                    .nth(index as usize - 1)
                    .copied()
                    .map(|handle| WorkbookHandle(ObjectHandle(handle)))
            }
            OmValue::Text(name) => self
                .workbooks
                .iter()
                .find(|(_, runtime)| {
                    runtime
                        .loaded
                        .state
                        .model()
                        .display_name
                        .eq_ignore_ascii_case(name)
                })
                .map(|(&handle, _)| WorkbookHandle(ObjectHandle(handle))),
            _ => {
                return Err(OmError::type_mismatch(
                    "Workbooks.Item expects a numeric index or workbook name",
                ));
            }
        }
        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "workbook item not found"))?;

        Ok(OmValue::Object(workbook.0))
    }

    fn resolve_sheet_collection_item(
        &mut self,
        workbook: WorkbookHandle,
        collection_kind: RuntimeSheetCollectionKind,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let collection_name = collection_kind.member_name();
        if args.len() != 1 {
            return Err(OmError::invalid_argument(format!(
                "{collection_name}.Item expects a single sheet index or name"
            )));
        }

        let sheet_id = match &args[0] {
            OmValue::Number(index) => {
                let index =
                    coerce_positive_index(*index, &format!("{collection_name}.Item index"))?;
                self.runtime_workbook(workbook)?
                    .loaded
                    .state
                    .worksheets()
                    .iter()
                    .filter(|worksheet| collection_kind.includes(worksheet.kind))
                    .nth(index as usize - 1)
                    .map(|worksheet| worksheet.id)
            }
            OmValue::Text(name) => self
                .runtime_workbook(workbook)?
                .loaded
                .state
                .worksheets()
                .iter()
                .filter(|worksheet| collection_kind.includes(worksheet.kind))
                .find(|worksheet| worksheet.name.eq_ignore_ascii_case(name))
                .map(|worksheet| worksheet.id),
            _ => {
                return Err(OmError::type_mismatch(format!(
                    "{collection_name}.Item expects a numeric index or sheet name"
                )));
            }
        }
        .ok_or_else(|| {
            OmError::new(
                OmErrorCode::NotFound,
                format!("{collection_name} item not found"),
            )
        })?;

        if collection_kind == RuntimeSheetCollectionKind::Charts {
            let chart_id = self
                .runtime_workbook(workbook)?
                .loaded
                .state
                .chart_sheets
                .get(&sheet_id)
                .map(|binding| binding.chart_id)
                .ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::InvalidState,
                        "chart sheet is missing a chart binding",
                    )
                })?;
            return Ok(OmValue::Object(
                self.register_chart_handle(workbook, chart_id),
            ));
        }

        if collection_kind == RuntimeSheetCollectionKind::Sheets {
            return Ok(OmValue::Object(
                self.register_sheet_object_handle(workbook, sheet_id)?,
            ));
        }

        Ok(OmValue::Object(
            self.register_worksheet_handle(workbook, sheet_id).0,
        ))
    }

    fn register_worksheet_handle(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
    ) -> WorksheetHandle {
        WorksheetHandle(self.register_object(RuntimeObjectKind::Worksheet { workbook, sheet_id }))
    }

    fn register_sheet_object_handle(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
    ) -> OmResult<ObjectHandle> {
        let chart_id = {
            let state = &self.runtime_workbook(workbook)?.loaded.state;
            let worksheet = state
                .worksheets()
                .iter()
                .find(|worksheet| worksheet.id == sheet_id)
                .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"))?;
            if worksheet.kind == SheetKind::ChartSheet {
                Some(
                    state
                        .chart_sheets
                        .get(&sheet_id)
                        .map(|binding| binding.chart_id)
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                "chart sheet is missing a chart binding",
                            )
                        })?,
                )
            } else {
                None
            }
        };
        Ok(match chart_id {
            Some(chart_id) => self.register_chart_handle(workbook, chart_id),
            None => self.register_worksheet_handle(workbook, sheet_id).0,
        })
    }

    fn register_range_handle(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        rect: Rect,
    ) -> RangeHandle {
        self.register_projected_range_handle(workbook, sheet_id, rect, RangeProjection::Cells)
    }

    fn register_range_set_handle(
        &mut self,
        workbook: WorkbookHandle,
        range: RangeSet,
    ) -> RangeHandle {
        self.register_projected_range_set_handle(workbook, range, RangeProjection::Cells)
    }

    fn register_projected_range_handle(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        rect: Rect,
        projection: RangeProjection,
    ) -> RangeHandle {
        let workbook_id = self
            .workbook_model(workbook)
            .expect("registered range handles require a valid workbook")
            .id;
        let range = RangeSet::single_rect(workbook_id, sheet_id, rect)
            .expect("runtime range handles require valid 1-based rectangles");
        self.register_projected_range_set_handle(workbook, range, projection)
    }

    fn register_projected_range_set_handle(
        &mut self,
        workbook: WorkbookHandle,
        range: RangeSet,
        projection: RangeProjection,
    ) -> RangeHandle {
        RangeHandle(self.register_object(RuntimeObjectKind::Range {
            workbook,
            range,
            projection,
        }))
    }

    fn register_areas_handle(&mut self, workbook: WorkbookHandle, range: RangeSet) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::Areas { workbook, range })
    }

    fn register_names_handle(
        &mut self,
        workbook: WorkbookHandle,
        scope: RuntimeNamesScope,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::Names { workbook, scope })
    }

    fn register_name_handle(
        &mut self,
        workbook: WorkbookHandle,
        name_id: DefinedNameId,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::Name { workbook, name_id })
    }

    fn register_chart_objects_handle(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
    ) -> ObjectHandle {
        self.register_chart_objects_handle_with_parent(
            workbook,
            sheet_id,
            ChartObjectsParent::Worksheet(sheet_id),
        )
    }

    fn register_chart_objects_handle_with_parent(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        parent: ChartObjectsParent,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::ChartObjects {
            workbook,
            sheet_id,
            parent,
            chart_object_ids: None,
        })
    }

    fn register_chart_objects_selection_handle_with_parent(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        parent: ChartObjectsParent,
        chart_object_ids: Vec<ChartObjectId>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::ChartObjects {
            workbook,
            sheet_id,
            parent,
            chart_object_ids: Some(chart_object_ids),
        })
    }

    fn register_chart_object_handle(
        &mut self,
        workbook: WorkbookHandle,
        chart_object_id: ChartObjectId,
    ) -> ObjectHandle {
        self.register_chart_object_handle_with_parent_origin(workbook, chart_object_id, None)
    }

    fn register_chart_object_handle_with_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_object_id: ChartObjectId,
        parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::ChartObject {
            workbook,
            chart_object_id,
            parent,
        })
    }

    fn register_shape_range_handle(
        &mut self,
        workbook: WorkbookHandle,
        source: ShapeRangeSource,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::ShapeRange { workbook, source })
    }

    fn register_chart_handle(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
    ) -> ObjectHandle {
        self.register_chart_handle_with_chart_object_parent_origin(workbook, chart_id, None)
    }

    fn register_chart_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::Chart {
            workbook,
            chart_id,
            chart_object_parent,
        })
    }

    fn register_chart_title_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::ChartTitle {
            workbook,
            chart_id,
            chart_object_parent,
        })
    }

    fn register_legend_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::Legend {
            workbook,
            chart_id,
            chart_object_parent,
        })
    }

    fn register_legend_entries_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::LegendEntries {
            workbook,
            chart_id,
            chart_object_parent,
        })
    }

    fn register_legend_entry_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        entry_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::LegendEntry {
            workbook,
            chart_id,
            entry_index,
            chart_object_parent,
        })
    }

    fn register_legend_key_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        entry_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::LegendKey {
            workbook,
            chart_id,
            entry_index,
            chart_object_parent,
        })
    }

    fn register_data_table_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::DataTable {
            workbook,
            chart_id,
            chart_object_parent,
        })
    }

    fn register_data_labels_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::DataLabels {
            workbook,
            chart_id,
            series_index,
            chart_object_parent,
        })
    }

    fn register_leader_lines_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::LeaderLines {
            workbook,
            chart_id,
            series_index,
            chart_object_parent,
        })
    }

    fn register_data_label_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::DataLabel {
            workbook,
            chart_id,
            series_index,
            point_index,
            chart_object_parent,
        })
    }

    fn register_chart_groups_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        shortcut: Option<ChartGroupShortcutKind>,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::ChartGroups {
            workbook,
            chart_id,
            shortcut,
            chart_object_parent,
        })
    }

    fn register_chart_group_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        group_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::ChartGroup {
            workbook,
            chart_id,
            group_index,
            chart_object_parent,
        })
    }

    fn register_category_collection_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        group_index: usize,
        full: bool,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::CategoryCollection {
            workbook,
            chart_id,
            group_index,
            full,
            chart_object_parent,
        })
    }

    fn register_chart_category_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        group_index: usize,
        category_index: usize,
        full: bool,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::ChartCategory {
            workbook,
            chart_id,
            group_index,
            category_index,
            full,
            chart_object_parent,
        })
    }

    fn register_axes_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::Axes {
            workbook,
            chart_id,
            chart_object_parent,
        })
    }

    fn register_axis_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::Axis {
            workbook,
            chart_id,
            axis_index,
            chart_object_parent,
        })
    }

    fn register_series_collection_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::SeriesCollection {
            workbook,
            chart_id,
            axis_group_filter: None,
            group_index_filter: None,
            full: false,
            chart_object_parent,
        })
    }

    fn register_full_series_collection_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::SeriesCollection {
            workbook,
            chart_id,
            axis_group_filter: None,
            group_index_filter: None,
            full: true,
            chart_object_parent,
        })
    }

    fn register_series_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::Series {
            workbook,
            chart_id,
            series_index,
            chart_object_parent,
        })
    }

    fn register_points_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::Points {
            workbook,
            chart_id,
            series_index,
            chart_object_parent,
        })
    }

    fn register_point_handle_with_chart_object_parent_origin(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
        chart_object_parent: Option<ChartObjectsParent>,
    ) -> ObjectHandle {
        self.register_object(RuntimeObjectKind::Point {
            workbook,
            chart_id,
            series_index,
            point_index,
            chart_object_parent,
        })
    }

    fn defined_name(
        &self,
        workbook: WorkbookHandle,
        name_id: DefinedNameId,
    ) -> OmResult<&office_common::DefinedName> {
        self.runtime_workbook(workbook)?
            .loaded
            .state
            .defined_names
            .get(name_id)
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown defined name"))
    }

    fn chart_object_entries_for_sheet(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
    ) -> OmResult<Vec<(ChartObjectId, String)>> {
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        if !state
            .worksheets()
            .iter()
            .any(|worksheet| worksheet.id == sheet_id)
        {
            return Err(OmError::new(OmErrorCode::NotFound, "unknown worksheet"));
        }
        let chart_sheet_primary_chart_id = state
            .chart_sheets
            .get(&sheet_id)
            .map(|binding| binding.chart_id);
        let mut entries = state
            .drawings
            .values()
            .filter(|drawing| drawing.host_sheet_id == sheet_id)
            .flat_map(|drawing| drawing.objects.iter())
            .filter_map(|object| match object {
                DrawingObjectModel::ChartFrame(chart_object)
                    if Some(chart_object.chart_id) != chart_sheet_primary_chart_id =>
                {
                    Some((
                        chart_object.z_order.unwrap_or(u32::MAX),
                        chart_object.id,
                        chart_object.name.clone(),
                    ))
                }
                DrawingObjectModel::ChartFrame(_) => None,
                DrawingObjectModel::UnsupportedRaw { .. } => None,
            })
            .enumerate()
            .map(|(fallback_index, (z_order, chart_object_id, name))| {
                (z_order, fallback_index, chart_object_id, name)
            })
            .collect::<Vec<_>>();
        entries.sort_by_key(|(z_order, fallback_index, _, _)| (*z_order, *fallback_index));
        Ok(entries
            .into_iter()
            .map(|(_, _, chart_object_id, name)| (chart_object_id, name))
            .collect())
    }

    fn chart_object_entries_for_selection(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        chart_object_ids: Option<&[ChartObjectId]>,
    ) -> OmResult<Vec<(ChartObjectId, String)>> {
        let entries = self.chart_object_entries_for_sheet(workbook, sheet_id)?;
        let Some(chart_object_ids) = chart_object_ids else {
            return Ok(entries);
        };

        let mut selected = Vec::with_capacity(chart_object_ids.len());
        for chart_object_id in chart_object_ids {
            let Some((_, name)) = entries
                .iter()
                .find(|(candidate_id, _)| candidate_id == chart_object_id)
            else {
                return Err(OmError::new(
                    OmErrorCode::NotFound,
                    "chart object not found",
                ));
            };
            selected.push((*chart_object_id, name.clone()));
        }
        Ok(selected)
    }

    fn shape_range_chart_object_entries(
        &self,
        workbook: WorkbookHandle,
        source: &ShapeRangeSource,
    ) -> OmResult<Vec<(ChartObjectId, String)>> {
        match source {
            ShapeRangeSource::ChartObjects {
                sheet_id,
                chart_object_ids,
                ..
            } => self.chart_object_entries_for_selection(
                workbook,
                *sheet_id,
                chart_object_ids.as_deref(),
            ),
            ShapeRangeSource::ChartObject {
                chart_object_id, ..
            } => {
                let chart_object = self.chart_object_model(workbook, *chart_object_id)?;
                Ok(vec![(chart_object.id, chart_object.name.clone())])
            }
        }
    }

    fn shape_range_delegate_handle(
        &mut self,
        workbook: WorkbookHandle,
        source: &ShapeRangeSource,
        member: &str,
    ) -> OmResult<ObjectHandle> {
        match source {
            ShapeRangeSource::ChartObject {
                chart_object_id,
                parent,
            } => {
                self.chart_object_model(workbook, *chart_object_id)?;
                Ok(self.register_chart_object_handle_with_parent_origin(
                    workbook,
                    *chart_object_id,
                    Some(*parent),
                ))
            }
            ShapeRangeSource::ChartObjects {
                sheet_id,
                parent,
                chart_object_ids,
            } => {
                let single_shape_member =
                    matches!(member, "Name" | "Chart" | "Index" | "ZOrder" | "OnAction");
                if single_shape_member {
                    let entries = self.chart_object_entries_for_selection(
                        workbook,
                        *sheet_id,
                        chart_object_ids.as_deref(),
                    )?;
                    let [(chart_object_id, _)] = entries.as_slice() else {
                        return Err(OmError::unsupported(format!(
                            "ShapeRange.{member} is only available for a single chart object"
                        )));
                    };
                    return Ok(self.register_chart_object_handle_with_parent_origin(
                        workbook,
                        *chart_object_id,
                        Some(*parent),
                    ));
                }
                match chart_object_ids {
                    Some(chart_object_ids) => Ok(self
                        .register_chart_objects_selection_handle_with_parent(
                            workbook,
                            *sheet_id,
                            *parent,
                            chart_object_ids.clone(),
                        )),
                    None => Ok(self
                        .register_chart_objects_handle_with_parent(workbook, *sheet_id, *parent)),
                }
            }
        }
    }

    fn chart_object_model(
        &self,
        workbook: WorkbookHandle,
        chart_object_id: ChartObjectId,
    ) -> OmResult<&ChartObjectModel> {
        self.runtime_workbook(workbook)?
            .loaded
            .state
            .drawings
            .values()
            .flat_map(|drawing| drawing.objects.iter())
            .find_map(|object| match object {
                DrawingObjectModel::ChartFrame(chart_object)
                    if chart_object.id == chart_object_id =>
                {
                    Some(chart_object)
                }
                _ => None,
            })
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart object not found"))
    }

    fn chart_model(&self, workbook: WorkbookHandle, chart_id: ChartId) -> OmResult<&ChartModel> {
        self.runtime_workbook(workbook)?
            .loaded
            .state
            .charts
            .get(&chart_id)
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))
    }

    fn validate_legend_entry_index(
        &self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        entry_index: usize,
    ) -> OmResult<()> {
        let chart = self.chart_model(workbook, chart_id)?;
        if !chart.legend.as_ref().is_some_and(|legend| legend.visible) {
            return Err(OmError::new(
                OmErrorCode::NotFound,
                "chart legend not found",
            ));
        }
        if entry_index >= chart.series.len() {
            return Err(OmError::new(
                OmErrorCode::NotFound,
                "legend entry not found",
            ));
        }
        Ok(())
    }

    fn pending_drawing_relationship_graph_for_drawing(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        drawing: &DrawingModel,
    ) -> OmResult<Option<PendingDrawingRelationshipGraph>> {
        let runtime = self.runtime_workbook(workbook)?;
        if let Some(graph) = runtime
            .loaded
            .pending_drawing_relationship_graphs
            .get(&drawing.id)
        {
            return Ok(Some(graph.clone()));
        }
        let Some(source_drawing_part_uri) = drawing.raw_part_uri.as_deref() else {
            if drawing.objects.iter().any(|object| {
                matches!(
                    object,
                    DrawingObjectModel::UnsupportedRaw {
                        relationship_ids,
                        ..
                    } if !relationship_ids.is_empty()
                )
            }) {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!(
                        "drawing {} has relationship-backed objects without a source part",
                        drawing.id.0
                    ),
                ));
            }
            return Ok(None);
        };
        let Some(support_parts) = runtime.loaded.sheet_drawing_support_parts.get(&sheet_id) else {
            return Ok(None);
        };
        let Some(summary) = support_parts.drawing_summaries.get(source_drawing_part_uri) else {
            if drawing.objects.iter().any(|object| {
                matches!(
                    object,
                    DrawingObjectModel::UnsupportedRaw {
                        relationship_ids,
                        ..
                    } if !relationship_ids.is_empty()
                )
            }) {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!("drawing {} relationship summary is missing", drawing.id.0),
                ));
            }
            return Ok(None);
        };
        if summary.opaque_relationships.is_empty() {
            if drawing.objects.iter().any(|object| {
                matches!(
                    object,
                    DrawingObjectModel::UnsupportedRaw {
                        relationship_ids,
                        ..
                    } if !relationship_ids.is_empty()
                )
            }) {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!(
                        "drawing {} has opaque relationship ids missing from its package inventory",
                        drawing.id.0
                    ),
                ));
            }
            return Ok(None);
        }
        let root_relationships_part_uri =
            worksheet_relationships_part_uri_for(source_drawing_part_uri);
        let root_relationships_part = runtime
            .loaded
            .package
            .part(&root_relationships_part_uri)
            .ok_or_else(|| {
                OmError::new(
                    OmErrorCode::InvalidState,
                    format!(
                        "drawing {} relationship part is missing: {}",
                        drawing.id.0, root_relationships_part_uri
                    ),
                )
            })?;
        let root_relationships_part_source_bytes = support_parts
            .drawing_relationships_part_source_bytes
            .get(&root_relationships_part_uri)
            .cloned()
            .unwrap_or_else(|| root_relationships_part.bytes.clone());
        let root_relationships = summary
            .opaque_relationships
            .iter()
            .map(|relationship| PendingPackageRelationship {
                relationship_id: relationship.relationship_id.clone(),
                relationship_type: relationship.relationship_type.clone(),
                target: relationship.target.clone(),
                target_mode: relationship.target_mode.clone(),
            })
            .collect::<Vec<_>>();
        for relationship in &root_relationships {
            validate_pending_runtime_relationship(relationship)?;
        }
        let expected_relationship_ids = drawing
            .objects
            .iter()
            .filter_map(|object| match object {
                DrawingObjectModel::UnsupportedRaw {
                    relationship_ids, ..
                } => Some(relationship_ids),
                DrawingObjectModel::ChartFrame(_) => None,
            })
            .flatten()
            .map(String::as_str)
            .collect::<BTreeSet<_>>();
        let inventoried_relationship_ids = root_relationships
            .iter()
            .map(|relationship| relationship.relationship_id.as_str())
            .collect::<BTreeSet<_>>();
        if !expected_relationship_ids.is_subset(&inventoried_relationship_ids) {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!(
                    "drawing {} has opaque relationship ids missing from its package inventory",
                    drawing.id.0
                ),
            ));
        }

        let mut parts = BTreeMap::new();
        for relationship in &root_relationships {
            if !pending_package_relationship_is_external(relationship) {
                collect_pending_package_part_graph(
                    &runtime.loaded.package,
                    &relationship.target,
                    &mut parts,
                )?;
            }
        }
        Ok(Some(PendingDrawingRelationshipGraph {
            source_drawing_part_uri: source_drawing_part_uri.to_string(),
            root_relationships_part_source_bytes,
            root_relationships_part_compression: root_relationships_part.compression,
            root_relationships,
            parts,
        }))
    }

    fn pending_chart_relationship_graph_for_chart(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        chart: &ChartModel,
    ) -> OmResult<Option<PendingChartRelationshipGraph>> {
        let runtime = self.runtime_workbook(workbook)?;
        if let Some(graph) = runtime
            .loaded
            .pending_chart_relationship_graphs
            .get(&chart.id)
        {
            return Ok(Some(graph.clone()));
        }
        let Some(source_chart_part_uri) = chart.raw_part_uri.as_deref() else {
            return Ok(None);
        };
        let Some(support_parts) = runtime.loaded.sheet_drawing_support_parts.get(&sheet_id) else {
            return Ok(None);
        };
        let Some(summary) = support_parts.chart_summaries.get(source_chart_part_uri) else {
            return Ok(None);
        };
        if summary.opaque_relationships.is_empty() {
            return Ok(None);
        }
        let source_chart_part = runtime
            .loaded
            .package
            .part(source_chart_part_uri)
            .ok_or_else(|| {
                OmError::new(
                    OmErrorCode::InvalidState,
                    format!("chart part is missing: {source_chart_part_uri}"),
                )
            })?;
        let root_relationships_part_uri =
            worksheet_relationships_part_uri_for(source_chart_part_uri);
        let root_relationships_part = runtime
            .loaded
            .package
            .part(&root_relationships_part_uri)
            .ok_or_else(|| {
                OmError::new(
                    OmErrorCode::InvalidState,
                    format!("chart relationship part is missing: {root_relationships_part_uri}"),
                )
            })?;
        let root_relationships_part_source_bytes = support_parts
            .chart_relationships_part_source_bytes
            .get(&root_relationships_part_uri)
            .cloned()
            .unwrap_or_else(|| root_relationships_part.bytes.clone());
        let root_relationships = summary
            .opaque_relationships
            .iter()
            .map(|relationship| PendingPackageRelationship {
                relationship_id: relationship.relationship_id.clone(),
                relationship_type: relationship.relationship_type.clone(),
                target: relationship.target.clone(),
                target_mode: relationship.target_mode.clone(),
            })
            .collect::<Vec<_>>();
        for relationship in &root_relationships {
            validate_pending_runtime_relationship(relationship)?;
        }
        let mut parts = BTreeMap::new();
        for relationship in &root_relationships {
            if !pending_package_relationship_is_external(relationship) {
                collect_pending_package_part_graph(
                    &runtime.loaded.package,
                    &relationship.target,
                    &mut parts,
                )?;
            }
        }
        Ok(Some(PendingChartRelationshipGraph {
            source_chart_part_uri: source_chart_part_uri.to_string(),
            source_chart_part_bytes: source_chart_part.bytes.clone(),
            source_chart_part_compression: source_chart_part.compression,
            root_relationships_part_source_bytes,
            root_relationships_part_compression: root_relationships_part.compression,
            root_relationships,
            parts,
        }))
    }

    fn chart_support_part_sources_for_chart(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        chart: &ChartModel,
    ) -> OmResult<Vec<RuntimeChartSupportPartSource>> {
        let runtime = self.runtime_workbook(workbook)?;
        if let Some(sources) = runtime.chart_support_part_sources.get(&chart.id) {
            return Ok(sources.clone());
        }
        let Some(chart_part_uri) = chart.raw_part_uri.as_deref() else {
            return Ok(Vec::new());
        };
        let Some(summary) = runtime
            .loaded
            .sheet_drawing_support_parts
            .get(&sheet_id)
            .and_then(|support_parts| support_parts.chart_summaries.get(chart_part_uri))
        else {
            return Ok(Vec::new());
        };

        summary
            .support_relationships
            .iter()
            .map(|relationship| {
                let external = relationship
                    .target_mode
                    .as_deref()
                    .is_some_and(|target_mode| target_mode.eq_ignore_ascii_case("External"));
                let part = if external {
                    None
                } else {
                    let support_part = runtime
                        .loaded
                        .package
                        .part(&relationship.target)
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::InvalidState,
                                format!("chart support part is missing: {}", relationship.target),
                            )
                        })?;
                    Some(RuntimeChartSupportPart {
                        bytes: support_part.bytes.clone(),
                        content_type: support_part.content_type.clone(),
                        compression: support_part.compression,
                    })
                };
                Ok(RuntimeChartSupportPartSource {
                    relationship_id: relationship.relationship_id.clone(),
                    relationship_type: relationship.relationship_type.clone(),
                    target: relationship.target.clone(),
                    target_mode: relationship.target_mode.clone(),
                    part,
                })
            })
            .collect()
    }

    fn chart_sheet_id_for_chart(
        &self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
    ) -> OmResult<Option<SheetId>> {
        self.chart_model(workbook, chart_id)?;
        Ok(self
            .runtime_workbook(workbook)?
            .loaded
            .state
            .chart_sheets
            .iter()
            .find_map(|(sheet_id, binding)| (binding.chart_id == chart_id).then_some(*sheet_id)))
    }

    fn embedded_chart_object_for_chart(
        &self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
    ) -> OmResult<Option<(SheetId, ChartObjectId, String)>> {
        if self.chart_sheet_id_for_chart(workbook, chart_id)?.is_some() {
            return Ok(None);
        }
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        Ok(state.drawings.values().find_map(|drawing| {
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
                    Some((
                        chart_object.host_sheet_id,
                        chart_object.id,
                        chart_object.name.clone(),
                    ))
                }
                DrawingObjectModel::ChartFrame(_) | DrawingObjectModel::UnsupportedRaw { .. } => {
                    None
                }
            })
        }))
    }

    fn delete_chart_object(
        &mut self,
        workbook: WorkbookHandle,
        chart_object_id: ChartObjectId,
    ) -> OmResult<bool> {
        let chart_object = self.chart_object_model(workbook, chart_object_id)?.clone();
        let chart = self.chart_model(workbook, chart_object.chart_id)?.clone();
        let raw_binding = chart_object.raw_binding.clone();
        let chart_will_be_removed = {
            let state = &self.runtime_workbook(workbook)?.loaded.state;
            !state
                .chart_sheets
                .values()
                .any(|binding| binding.chart_id == chart_object.chart_id)
                && !state.drawings.values().any(|drawing| {
                    drawing.objects.iter().any(|object| match object {
                        DrawingObjectModel::ChartFrame(candidate) => {
                            candidate.chart_id == chart_object.chart_id
                                && candidate.id != chart_object_id
                        }
                        DrawingObjectModel::UnsupportedRaw { .. } => false,
                    })
                })
        };
        let removed_chart_graph_part_uris = if chart_will_be_removed {
            if let Some(chart_part_uri) = chart.raw_part_uri.as_ref()
                && let Some(graph) = self.pending_chart_relationship_graph_for_chart(
                    workbook,
                    chart_object.host_sheet_id,
                    &chart,
                )?
            {
                exclusively_owned_package_graph_part_uris(
                    &self.runtime_workbook(workbook)?.loaded.package,
                    &BTreeSet::from([chart_part_uri.clone()]),
                    &[&graph.parts],
                )?
            } else {
                BTreeSet::new()
            }
        } else {
            BTreeSet::new()
        };

        let chart_was_removed = {
            let runtime = self.runtime_workbook_mut(workbook)?;
            if runtime.read_only {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    "cannot modify a read-only workbook",
                ));
            }
            let Some((drawing_id, object_index)) =
                runtime
                    .loaded
                    .state
                    .drawings
                    .iter()
                    .find_map(|(drawing_id, drawing)| {
                        drawing
                            .objects
                            .iter()
                            .position(|object| match object {
                                DrawingObjectModel::ChartFrame(candidate) => {
                                    candidate.id == chart_object_id
                                }
                                DrawingObjectModel::UnsupportedRaw { .. } => false,
                            })
                            .map(|object_index| (*drawing_id, object_index))
                    })
            else {
                return Err(OmError::new(
                    OmErrorCode::NotFound,
                    "chart object not found",
                ));
            };

            let drawing_raw_part_uri = runtime
                .loaded
                .state
                .drawings
                .get(&drawing_id)
                .and_then(|drawing| drawing.raw_part_uri.clone());
            let drawing_is_empty = {
                let drawing = runtime
                    .loaded
                    .state
                    .drawings
                    .get_mut(&drawing_id)
                    .expect("drawing id located above");
                drawing.objects.remove(object_index);
                drawing.dirty = true;
                drawing.objects.is_empty()
            };
            let mut removed_chart_part_uri = None;
            let mut removed_chart_support_part_uris = Vec::<String>::new();
            let mut chart_was_removed = false;
            let chart_still_referenced = runtime
                .loaded
                .state
                .chart_sheets
                .values()
                .any(|binding| binding.chart_id == chart_object.chart_id)
                || runtime.loaded.state.drawings.values().any(|drawing| {
                    drawing.objects.iter().any(|object| match object {
                        DrawingObjectModel::ChartFrame(candidate) => {
                            candidate.chart_id == chart_object.chart_id
                        }
                        DrawingObjectModel::UnsupportedRaw { .. } => false,
                    })
                });
            if !chart_still_referenced
                && let Some(removed_chart) =
                    runtime.loaded.state.charts.remove(&chart_object.chart_id)
            {
                chart_was_removed = true;
                removed_chart_part_uri = removed_chart.raw_part_uri;
                runtime
                    .loaded
                    .pending_chart_relationship_graphs
                    .remove(&chart_object.chart_id);
                runtime
                    .chart_support_part_sources
                    .remove(&chart_object.chart_id);
            }

            if drawing_is_empty {
                runtime.loaded.state.drawings.remove(&drawing_id);
                runtime
                    .loaded
                    .pending_drawing_relationship_graphs
                    .remove(&drawing_id);
            }

            if let Some(raw_binding) = raw_binding.as_deref()
                && let Some((drawing_part_uri, chart_relationship_id)) =
                    raw_binding.rsplit_once('#')
            {
                let drawing_relationship_ids = runtime
                    .loaded
                    .sheet_drawing_support_parts
                    .get(&chart_object.host_sheet_id)
                    .map(|support_parts| {
                        support_parts
                            .drawing_relationships
                            .iter()
                            .filter_map(|binding| {
                                (binding.target == drawing_part_uri)
                                    .then_some(binding.relationship_id.clone())
                            })
                            .collect::<Vec<_>>()
                    })
                    .unwrap_or_default();
                if let Some(support_parts) = runtime
                    .loaded
                    .sheet_drawing_support_parts
                    .get_mut(&chart_object.host_sheet_id)
                {
                    if drawing_is_empty {
                        support_parts
                            .drawing_part_uris
                            .retain(|part_uri| part_uri != drawing_part_uri);
                        support_parts
                            .drawing_part_source_bytes
                            .remove(drawing_part_uri);
                        support_parts.drawing_summaries.remove(drawing_part_uri);
                        let drawing_rels_part_uri =
                            worksheet_relationships_part_uri_for(drawing_part_uri);
                        support_parts
                            .drawing_relationships_part_uris
                            .retain(|part_uri| part_uri != &drawing_rels_part_uri);
                        support_parts
                            .drawing_relationships_part_source_bytes
                            .remove(&drawing_rels_part_uri);
                        for relationship_id in &drawing_relationship_ids {
                            support_parts
                                .drawing_relationship_ids
                                .retain(|candidate| candidate != relationship_id);
                            support_parts
                                .drawing_relationships
                                .retain(|binding| &binding.relationship_id != relationship_id);
                        }
                    } else if let Some(summary) =
                        support_parts.drawing_summaries.get_mut(drawing_part_uri)
                    {
                        summary.anchors.retain(|anchor| {
                            !anchor
                                .chart_relationship_ids
                                .iter()
                                .any(|relationship_id| relationship_id == chart_relationship_id)
                        });
                        summary
                            .chart_relationship_ids
                            .retain(|relationship_id| relationship_id != chart_relationship_id);
                        summary
                            .chart_relationships
                            .retain(|binding| binding.relationship_id != chart_relationship_id);
                    }

                    if let Some(chart_part_uri) = removed_chart_part_uri.as_ref() {
                        if let Some(summary) = support_parts.chart_summaries.remove(chart_part_uri)
                        {
                            if let Some(chart_rels_part_uri) = summary.relationships_part_uri {
                                support_parts
                                    .chart_relationships_part_uris
                                    .retain(|part_uri| part_uri != &chart_rels_part_uri);
                                support_parts
                                    .chart_relationships_part_source_bytes
                                    .remove(&chart_rels_part_uri);
                            }
                            for relationship in summary.support_relationships {
                                removed_chart_support_part_uris.push(relationship.target);
                            }
                        }
                        support_parts
                            .chart_part_uris
                            .retain(|part_uri| part_uri != chart_part_uri);
                        support_parts.chart_part_source_bytes.remove(chart_part_uri);
                        for part_uri in &removed_chart_support_part_uris {
                            support_parts
                                .chart_support_part_uris
                                .retain(|candidate| candidate != part_uri);
                            support_parts
                                .chart_support_part_source_bytes
                                .remove(part_uri);
                        }
                        for part_uri in &removed_chart_graph_part_uris {
                            support_parts
                                .chart_opaque_relationship_part_uris
                                .retain(|candidate| candidate != part_uri);
                            support_parts
                                .chart_opaque_relationship_part_source_bytes
                                .remove(part_uri);
                        }
                    }
                }

                if drawing_is_empty {
                    if let Some(drawing_part_uri) = drawing_raw_part_uri.as_ref() {
                        runtime.loaded.package.remove_part(drawing_part_uri);
                        runtime.loaded.package.remove_part(
                            worksheet_relationships_part_uri_for(drawing_part_uri).as_str(),
                        );
                    }
                    if !drawing_relationship_ids.is_empty() {
                        let worksheet_part_uri = runtime
                            .loaded
                            .state
                            .worksheets()
                            .iter()
                            .find(|worksheet| worksheet.id == chart_object.host_sheet_id)
                            .and_then(|worksheet| worksheet.part_uri.clone())
                            .ok_or_else(|| {
                                OmError::new(
                                    OmErrorCode::InvalidState,
                                    "chart object host worksheet is missing a part uri",
                                )
                            })?;
                        if let Some(worksheet_xml) = runtime
                            .loaded
                            .package
                            .part(worksheet_part_uri.as_str())
                            .map(|part| part.bytes.clone())
                        {
                            let relationship_ids = drawing_relationship_ids
                                .iter()
                                .map(String::as_str)
                                .collect::<BTreeSet<_>>();
                            let mut reader =
                                Reader::from_reader(Cursor::new(worksheet_xml.as_slice()));
                            reader.config_mut().trim_text(false);
                            let mut writer = Writer::new(Cursor::new(Vec::new()));
                            let mut buffer = Vec::new();
                            let mut skip_depth = 0usize;
                            loop {
                                match reader.read_event_into(&mut buffer) {
                                    Ok(Event::Start(_)) if skip_depth > 0 => {
                                        skip_depth += 1;
                                    }
                                    Ok(Event::End(_)) if skip_depth > 0 => {
                                        skip_depth -= 1;
                                    }
                                    Ok(Event::Empty(element))
                                        if xml_local_name(element.name().as_ref())
                                            == b"drawing" =>
                                    {
                                        let mut should_strip = false;
                                        for attr in element.attributes() {
                                            let attr = attr.map_err(runtime_xml_error)?;
                                            if attr.key.as_ref() != b"r:id" {
                                                continue;
                                            }
                                            let value = attr
                                                .decode_and_unescape_value(reader.decoder())
                                                .map_err(runtime_xml_error)?
                                                .into_owned();
                                            if relationship_ids.contains(value.as_str()) {
                                                should_strip = true;
                                                break;
                                            }
                                        }
                                        if !should_strip {
                                            writer
                                                .write_event(Event::Empty(element.into_owned()))
                                                .map_err(runtime_xml_error)?;
                                        }
                                    }
                                    Ok(Event::Start(element))
                                        if xml_local_name(element.name().as_ref())
                                            == b"drawing" =>
                                    {
                                        let mut should_strip = false;
                                        for attr in element.attributes() {
                                            let attr = attr.map_err(runtime_xml_error)?;
                                            if attr.key.as_ref() != b"r:id" {
                                                continue;
                                            }
                                            let value = attr
                                                .decode_and_unescape_value(reader.decoder())
                                                .map_err(runtime_xml_error)?
                                                .into_owned();
                                            if relationship_ids.contains(value.as_str()) {
                                                should_strip = true;
                                                break;
                                            }
                                        }
                                        if should_strip {
                                            skip_depth = 1;
                                        } else {
                                            writer
                                                .write_event(Event::Start(element.into_owned()))
                                                .map_err(runtime_xml_error)?;
                                        }
                                    }
                                    Ok(Event::Eof) => break,
                                    Ok(event) if skip_depth == 0 => writer
                                        .write_event(event.into_owned())
                                        .map_err(runtime_xml_error)?,
                                    Ok(_) => {}
                                    Err(error) => return Err(runtime_xml_error(error)),
                                }
                                buffer.clear();
                            }
                            runtime.loaded.package.replace_part_bytes(
                                worksheet_part_uri.as_str(),
                                writer.into_inner().into_inner(),
                            )?;
                        }
                        let worksheet_rels_part_uri =
                            worksheet_relationships_part_uri_for(worksheet_part_uri.as_str());
                        if let Some(worksheet_rels_xml) = runtime
                            .loaded
                            .package
                            .part(worksheet_rels_part_uri.as_str())
                            .map(|part| part.bytes.clone())
                        {
                            let updated_worksheet_rels = strip_relationship_entries_by_id(
                                worksheet_rels_xml.as_slice(),
                                &drawing_relationship_ids,
                            )?;
                            runtime.loaded.package.replace_part_bytes(
                                worksheet_rels_part_uri.as_str(),
                                updated_worksheet_rels.clone(),
                            )?;
                            if let Some(worksheet_support_parts) = runtime
                                .loaded
                                .worksheet_support_parts
                                .get_mut(&chart_object.host_sheet_id)
                            {
                                worksheet_support_parts.relationships_part_source_bytes =
                                    Some(updated_worksheet_rels);
                            }
                        }
                        if let Some(worksheet_support_parts) = runtime
                            .loaded
                            .worksheet_support_parts
                            .get_mut(&chart_object.host_sheet_id)
                            && let Some(summary) =
                                worksheet_support_parts.relationships_summary.as_mut()
                        {
                            let removed_relationship_ids = drawing_relationship_ids
                                .iter()
                                .map(String::as_str)
                                .collect::<BTreeSet<_>>();
                            let removed_indexes = summary
                                .relationship_ids
                                .iter()
                                .enumerate()
                                .filter_map(|(index, relationship_id)| {
                                    removed_relationship_ids
                                        .contains(relationship_id.as_str())
                                        .then_some(index)
                                })
                                .collect::<BTreeSet<_>>();
                            summary.relationship_ids = summary
                                .relationship_ids
                                .iter()
                                .enumerate()
                                .filter_map(|(index, relationship_id)| {
                                    (!removed_indexes.contains(&index))
                                        .then_some(relationship_id.clone())
                                })
                                .collect();
                            summary.relationship_attr_maps = summary
                                .relationship_attr_maps
                                .iter()
                                .enumerate()
                                .filter_map(|(index, attr_map)| {
                                    (!removed_indexes.contains(&index)).then_some(attr_map.clone())
                                })
                                .collect();
                            summary.relationship_inner_xmls = summary
                                .relationship_inner_xmls
                                .iter()
                                .enumerate()
                                .filter_map(|(index, inner_xml)| {
                                    (!removed_indexes.contains(&index)).then_some(inner_xml.clone())
                                })
                                .collect();
                            let mut relationship_index = 0usize;
                            summary.root_child_names.retain(|child_name| {
                                if child_name != "Relationship" {
                                    return true;
                                }
                                let remove = removed_indexes.contains(&relationship_index);
                                relationship_index += 1;
                                !remove
                            });
                        }
                    }
                } else if let Some(drawing_xml) = runtime
                    .loaded
                    .package
                    .part(drawing_part_uri)
                    .map(|part| part.bytes.clone())
                {
                    let mut reader = Reader::from_reader(Cursor::new(drawing_xml.as_slice()));
                    reader.config_mut().trim_text(false);
                    let mut writer = Writer::new(Cursor::new(Vec::new()));
                    let mut buffer = Vec::new();
                    let mut anchor_depth = 0usize;
                    let mut anchor_contains_deleted_chart = false;
                    let mut pending_anchor_events = Vec::<Event<'static>>::new();
                    loop {
                        match reader.read_event_into(&mut buffer) {
                            Ok(Event::Start(element)) => {
                                let local_name = xml_local_name(element.name().as_ref()).to_vec();
                                let is_anchor = matches!(
                                    local_name.as_slice(),
                                    b"twoCellAnchor" | b"oneCellAnchor" | b"absoluteAnchor"
                                );
                                if anchor_depth == 0 && is_anchor {
                                    anchor_depth = 1;
                                    anchor_contains_deleted_chart = false;
                                    pending_anchor_events.push(Event::Start(element.into_owned()));
                                } else if anchor_depth > 0 {
                                    if local_name.as_slice() == b"chart" {
                                        for attr in element.attributes() {
                                            let attr = attr.map_err(runtime_xml_error)?;
                                            if attr.key.as_ref() != b"r:id" {
                                                continue;
                                            }
                                            let value = attr
                                                .decode_and_unescape_value(reader.decoder())
                                                .map_err(runtime_xml_error)?
                                                .into_owned();
                                            if value == chart_relationship_id {
                                                anchor_contains_deleted_chart = true;
                                                break;
                                            }
                                        }
                                    }
                                    anchor_depth += 1;
                                    pending_anchor_events.push(Event::Start(element.into_owned()));
                                } else {
                                    writer
                                        .write_event(Event::Start(element.into_owned()))
                                        .map_err(runtime_xml_error)?;
                                }
                            }
                            Ok(Event::Empty(element)) => {
                                let local_name = xml_local_name(element.name().as_ref()).to_vec();
                                if anchor_depth > 0 {
                                    if local_name.as_slice() == b"chart" {
                                        for attr in element.attributes() {
                                            let attr = attr.map_err(runtime_xml_error)?;
                                            if attr.key.as_ref() != b"r:id" {
                                                continue;
                                            }
                                            let value = attr
                                                .decode_and_unescape_value(reader.decoder())
                                                .map_err(runtime_xml_error)?
                                                .into_owned();
                                            if value == chart_relationship_id {
                                                anchor_contains_deleted_chart = true;
                                                break;
                                            }
                                        }
                                    }
                                    pending_anchor_events.push(Event::Empty(element.into_owned()));
                                } else {
                                    writer
                                        .write_event(Event::Empty(element.into_owned()))
                                        .map_err(runtime_xml_error)?;
                                }
                            }
                            Ok(Event::End(element)) => {
                                let local_name = xml_local_name(element.name().as_ref()).to_vec();
                                if anchor_depth > 0 {
                                    pending_anchor_events.push(Event::End(element.into_owned()));
                                    if matches!(
                                        local_name.as_slice(),
                                        b"twoCellAnchor" | b"oneCellAnchor" | b"absoluteAnchor"
                                    ) && anchor_depth == 1
                                    {
                                        if !anchor_contains_deleted_chart {
                                            for event in pending_anchor_events.drain(..) {
                                                writer
                                                    .write_event(event)
                                                    .map_err(runtime_xml_error)?;
                                            }
                                        } else {
                                            pending_anchor_events.clear();
                                        }
                                        anchor_depth = 0;
                                        anchor_contains_deleted_chart = false;
                                    } else {
                                        anchor_depth = anchor_depth.saturating_sub(1);
                                    }
                                } else {
                                    writer
                                        .write_event(Event::End(element.into_owned()))
                                        .map_err(runtime_xml_error)?;
                                }
                            }
                            Ok(Event::Eof) => break,
                            Ok(event) if anchor_depth > 0 => {
                                pending_anchor_events.push(event.into_owned());
                            }
                            Ok(event) => writer
                                .write_event(event.into_owned())
                                .map_err(runtime_xml_error)?,
                            Err(error) => return Err(runtime_xml_error(error)),
                        }
                        buffer.clear();
                    }
                    runtime
                        .loaded
                        .package
                        .replace_part_bytes(drawing_part_uri, writer.into_inner().into_inner())?;
                    let drawing_rels_part_uri =
                        worksheet_relationships_part_uri_for(drawing_part_uri);
                    if let Some(drawing_rels_xml) = runtime
                        .loaded
                        .package
                        .part(drawing_rels_part_uri.as_str())
                        .map(|part| part.bytes.clone())
                    {
                        runtime.loaded.package.replace_part_bytes(
                            drawing_rels_part_uri.as_str(),
                            strip_relationship_entries_by_id(
                                drawing_rels_xml.as_slice(),
                                &[chart_relationship_id.to_string()],
                            )?,
                        )?;
                    }
                }
            }

            let mut content_type_overrides_to_strip = Vec::<String>::new();
            if drawing_is_empty && let Some(drawing_part_uri) = drawing_raw_part_uri.as_ref() {
                content_type_overrides_to_strip.push(drawing_part_uri.clone());
            }
            if let Some(chart_part_uri) = removed_chart_part_uri {
                let chart_rels_part_uri =
                    worksheet_relationships_part_uri_for(chart_part_uri.as_str());
                runtime.loaded.package.remove_part(chart_part_uri.as_str());
                runtime
                    .loaded
                    .package
                    .remove_part(chart_rels_part_uri.as_str());
                content_type_overrides_to_strip.push(chart_part_uri);
            }
            for part_uri in removed_chart_support_part_uris {
                runtime.loaded.package.remove_part(part_uri.as_str());
                content_type_overrides_to_strip.push(part_uri);
            }
            for part_uri in removed_chart_graph_part_uris {
                runtime.loaded.package.remove_part(part_uri.as_str());
                runtime
                    .loaded
                    .package
                    .remove_part(worksheet_relationships_part_uri_for(part_uri.as_str()).as_str());
                content_type_overrides_to_strip.push(part_uri);
            }
            if !content_type_overrides_to_strip.is_empty()
                && let Some(content_types_xml) = runtime
                    .loaded
                    .package
                    .part(CONTENT_TYPES_PART_NAME)
                    .map(|part| part.bytes.clone())
            {
                runtime.loaded.package.replace_part_bytes(
                    CONTENT_TYPES_PART_NAME,
                    strip_content_type_overrides(
                        content_types_xml.as_slice(),
                        &content_type_overrides_to_strip,
                    )?,
                )?;
            }

            runtime.mark_semantic_dirty();
            chart_was_removed
        };

        self.stale_chart_object_handles_for_id(workbook, chart_object_id);
        if chart_was_removed {
            self.stale_chart_handles_for_chart(workbook, chart_object.chart_id);
            if self
                .active_chart
                .is_some_and(|(active_workbook, active_chart_id, _)| {
                    active_workbook == workbook && active_chart_id == chart_object.chart_id
                })
            {
                self.active_chart = None;
            }
        }
        self.find_state = None;
        self.cut_copy_mode = None;
        self.clipboard = None;

        Ok(true)
    }

    fn duplicate_chart_object(
        &mut self,
        workbook: WorkbookHandle,
        chart_object_id: ChartObjectId,
    ) -> OmResult<ChartObjectId> {
        let source_chart_object = self.chart_object_model(workbook, chart_object_id)?.clone();
        if matches!(
            source_chart_object.anchor.as_ref(),
            None | Some(DrawingAnchor::UnsupportedRaw)
        ) {
            return Err(OmError::unsupported(
                "ChartObject.Duplicate requires a supported drawing anchor",
            ));
        }
        let source_chart = self
            .chart_model(workbook, source_chart_object.chart_id)?
            .clone();
        let host_sheet_id = source_chart_object.host_sheet_id;
        let source_chart_support_part_sources =
            self.chart_support_part_sources_for_chart(workbook, host_sheet_id, &source_chart)?;
        let source_pending_chart_relationship_graph = self
            .pending_chart_relationship_graph_for_chart(workbook, host_sheet_id, &source_chart)?;

        let runtime = self.runtime_workbook_mut(workbook)?;
        if runtime.read_only {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "cannot modify a read-only workbook",
            ));
        }
        if !runtime
            .loaded
            .state
            .worksheets()
            .iter()
            .any(|worksheet| worksheet.id == host_sheet_id)
        {
            return Err(OmError::new(
                OmErrorCode::NotFound,
                "chart object host worksheet was not found",
            ));
        }
        let Some(drawing_id) =
            runtime
                .loaded
                .state
                .drawings
                .iter()
                .find_map(|(drawing_id, drawing)| {
                    drawing
                        .objects
                        .iter()
                        .any(|object| match object {
                            DrawingObjectModel::ChartFrame(candidate) => {
                                candidate.id == chart_object_id
                            }
                            DrawingObjectModel::UnsupportedRaw { .. } => false,
                        })
                        .then_some(*drawing_id)
                })
        else {
            return Err(OmError::new(
                OmErrorCode::NotFound,
                "chart object not found",
            ));
        };

        let workbook_id = runtime.loaded.state.model().id;
        let new_chart_id = ChartId(
            runtime
                .loaded
                .state
                .charts
                .keys()
                .map(|chart_id| chart_id.0)
                .max()
                .unwrap_or_default()
                + 1,
        );
        let new_chart_object_id = ChartObjectId(
            runtime
                .loaded
                .state
                .drawings
                .values()
                .flat_map(|drawing| drawing.objects.iter())
                .filter_map(|object| match object {
                    DrawingObjectModel::ChartFrame(chart_object) => Some(chart_object.id.0),
                    DrawingObjectModel::UnsupportedRaw { id, .. } => Some(id.0),
                })
                .max()
                .unwrap_or_default()
                + 1,
        );
        let existing_chart_object_names = runtime
            .loaded
            .state
            .drawings
            .values()
            .filter(|drawing| drawing.host_sheet_id == host_sheet_id)
            .flat_map(|drawing| drawing.objects.iter())
            .filter_map(|object| match object {
                DrawingObjectModel::ChartFrame(chart_object) => Some(chart_object.name.as_str()),
                DrawingObjectModel::UnsupportedRaw { .. } => None,
            })
            .collect::<Vec<_>>();
        let mut chart_object_number = existing_chart_object_names.len() + 1;
        let chart_object_name = loop {
            let candidate = format!("Chart {chart_object_number}");
            if !existing_chart_object_names
                .iter()
                .any(|name| name.eq_ignore_ascii_case(&candidate))
            {
                break candidate;
            }
            chart_object_number += 1;
        };
        let z_order = runtime
            .loaded
            .state
            .drawings
            .get(&drawing_id)
            .expect("drawing id located above")
            .objects
            .iter()
            .enumerate()
            .filter_map(|(fallback_index, object)| match object {
                DrawingObjectModel::ChartFrame(chart_object) => chart_object
                    .z_order
                    .or_else(|| u32::try_from(fallback_index).ok()),
                DrawingObjectModel::UnsupportedRaw { .. } => u32::try_from(fallback_index).ok(),
            })
            .max()
            .map_or(Some(0), |existing_z_order| existing_z_order.checked_add(1));

        let mut duplicated_chart = source_chart;
        duplicated_chart.id = new_chart_id;
        duplicated_chart.workbook_id = workbook_id;
        duplicated_chart.raw_part_uri = None;
        duplicated_chart.content_dirty = true;
        duplicated_chart.dirty = true;
        runtime
            .loaded
            .state
            .charts
            .insert(new_chart_id, duplicated_chart);
        if !source_chart_support_part_sources.is_empty() {
            runtime
                .chart_support_part_sources
                .insert(new_chart_id, source_chart_support_part_sources);
        }
        if let Some(pending_chart_relationship_graph) = source_pending_chart_relationship_graph {
            runtime
                .loaded
                .pending_chart_relationship_graphs
                .insert(new_chart_id, pending_chart_relationship_graph);
        }

        let mut duplicated_chart_object = source_chart_object;
        duplicated_chart_object.id = new_chart_object_id;
        duplicated_chart_object.workbook_id = workbook_id;
        duplicated_chart_object.host_sheet_id = host_sheet_id;
        duplicated_chart_object.chart_id = new_chart_id;
        duplicated_chart_object.name = chart_object_name;
        duplicated_chart_object.non_visual_id = u32::try_from(new_chart_object_id.0).ok();
        duplicated_chart_object.raw_binding = None;
        duplicated_chart_object.z_order = z_order;
        duplicated_chart_object.dirty = true;

        let drawing = runtime
            .loaded
            .state
            .drawings
            .get_mut(&drawing_id)
            .expect("drawing id located above");
        drawing
            .objects
            .push(DrawingObjectModel::ChartFrame(duplicated_chart_object));
        drawing.dirty = true;
        runtime.mark_semantic_dirty();

        self.find_state = None;
        self.cut_copy_mode = None;
        self.clipboard = None;

        Ok(new_chart_object_id)
    }

    fn move_chart_objects_z_order(
        &mut self,
        workbook: WorkbookHandle,
        chart_object_ids: &[ChartObjectId],
        member: &str,
    ) -> OmResult<()> {
        let Some((first_chart_object_id, remaining_chart_object_ids)) =
            chart_object_ids.split_first()
        else {
            return Err(OmError::new(
                OmErrorCode::NotFound,
                "chart object not found",
            ));
        };
        let host_sheet_id = self
            .chart_object_model(workbook, *first_chart_object_id)?
            .host_sheet_id;
        for chart_object_id in remaining_chart_object_ids {
            let chart_object = self.chart_object_model(workbook, *chart_object_id)?;
            if chart_object.host_sheet_id != host_sheet_id {
                return Err(OmError::unsupported(
                    "ShapeRange.ZOrder is unavailable for mixed-sheet ranges",
                ));
            }
        }
        let mut ordered_chart_object_ids = self
            .chart_object_entries_for_sheet(workbook, host_sheet_id)?
            .into_iter()
            .map(|(chart_object_id, _)| chart_object_id)
            .collect::<Vec<_>>();
        if !chart_object_ids
            .iter()
            .all(|chart_object_id| ordered_chart_object_ids.contains(chart_object_id))
        {
            return Err(OmError::new(
                OmErrorCode::NotFound,
                "chart object not found",
            ));
        }
        if self.runtime_workbook(workbook)?.read_only {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "cannot modify a read-only workbook",
            ));
        }
        if ordered_chart_object_ids.len() <= 1
            || ordered_chart_object_ids
                .iter()
                .all(|chart_object_id| chart_object_ids.contains(chart_object_id))
        {
            return Ok(());
        }
        match member {
            "BringToFront" => {
                let selected = ordered_chart_object_ids
                    .iter()
                    .copied()
                    .filter(|chart_object_id| chart_object_ids.contains(chart_object_id))
                    .collect::<Vec<_>>();
                ordered_chart_object_ids
                    .retain(|chart_object_id| !chart_object_ids.contains(chart_object_id));
                ordered_chart_object_ids.extend(selected);
            }
            "SendToBack" => {
                let mut reordered = ordered_chart_object_ids
                    .iter()
                    .copied()
                    .filter(|chart_object_id| chart_object_ids.contains(chart_object_id))
                    .collect::<Vec<_>>();
                reordered.extend(
                    ordered_chart_object_ids
                        .iter()
                        .copied()
                        .filter(|chart_object_id| !chart_object_ids.contains(chart_object_id)),
                );
                ordered_chart_object_ids = reordered;
            }
            "BringForward" => {
                if ordered_chart_object_ids.len() >= 2 {
                    for index in (0..ordered_chart_object_ids.len() - 1).rev() {
                        if chart_object_ids.contains(&ordered_chart_object_ids[index])
                            && !chart_object_ids.contains(&ordered_chart_object_ids[index + 1])
                        {
                            ordered_chart_object_ids.swap(index, index + 1);
                        }
                    }
                }
            }
            "SendBackward" => {
                for index in 1..ordered_chart_object_ids.len() {
                    if chart_object_ids.contains(&ordered_chart_object_ids[index])
                        && !chart_object_ids.contains(&ordered_chart_object_ids[index - 1])
                    {
                        ordered_chart_object_ids.swap(index, index - 1);
                    }
                }
            }
            _ => {
                return Err(OmError::unsupported(format!(
                    "ChartObject.{member} is not implemented as a z-order method"
                )));
            }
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
            if drawing.host_sheet_id != host_sheet_id {
                continue;
            }
            let mut drawing_dirty = false;
            for object in &mut drawing.objects {
                let DrawingObjectModel::ChartFrame(chart_object) = object else {
                    continue;
                };
                let Some(new_position) = ordered_chart_object_ids
                    .iter()
                    .position(|candidate_id| *candidate_id == chart_object.id)
                else {
                    continue;
                };
                let new_z_order = u32::try_from(new_position).ok();
                if chart_object.z_order != new_z_order {
                    chart_object.z_order = new_z_order;
                    chart_object.dirty = true;
                    drawing_dirty = true;
                }
            }
            if drawing_dirty {
                drawing.dirty = true;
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

    fn series_model(
        &self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
    ) -> OmResult<&SeriesModel> {
        self.chart_model(workbook, chart_id)?
            .series
            .get(series_index)
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "series not found"))
    }

    fn validate_point_index(
        &self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
    ) -> OmResult<()> {
        let point_count =
            chart_series_point_count(self.series_model(workbook, chart_id, series_index)?);
        if point_index >= point_count {
            return Err(OmError::new(OmErrorCode::NotFound, "point not found"));
        }
        Ok(())
    }

    fn leader_lines_visible(
        &self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
    ) -> OmResult<bool> {
        let labels =
            chart_series_effective_data_labels(self.chart_model(workbook, chart_id)?, series_index);
        if labels.is_none() && self.series_model(workbook, chart_id, series_index).is_err() {
            return Err(OmError::new(OmErrorCode::NotFound, "series not found"));
        }
        Ok(labels
            .and_then(|labels| labels.has_leader_lines)
            .unwrap_or(false))
    }

    fn validate_data_label_index(
        &self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
    ) -> OmResult<Option<&ChartDataLabelsModel>> {
        let chart = self.chart_model(workbook, chart_id)?;
        if chart.series.get(series_index).is_none() {
            return Err(OmError::new(OmErrorCode::NotFound, "series not found"));
        }
        let label_count = chart_data_labels_count_for_chart_series(chart, series_index);
        if point_index >= label_count {
            return Err(OmError::new(OmErrorCode::NotFound, "data label not found"));
        }
        Ok(chart_point_effective_data_labels(
            chart,
            series_index,
            point_index,
        ))
    }

    fn axis_model(
        &self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
    ) -> OmResult<&AxisModel> {
        self.chart_model(workbook, chart_id)?
            .axes
            .get(axis_index)
            .filter(|axis| axis.deleted != Some(true))
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "axis not found"))
    }

    fn chart_group_model(
        &self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        group_index: usize,
    ) -> OmResult<&ChartModel> {
        let chart = self.chart_model(workbook, chart_id)?;
        if chart_group_axis_group(chart, group_index).is_ok() {
            Ok(chart)
        } else {
            Err(OmError::new(OmErrorCode::NotFound, "chart group not found"))
        }
    }

    fn chart_category_count_for_group(
        &self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        group_index: usize,
        full: bool,
    ) -> OmResult<usize> {
        let chart = self.chart_group_model(workbook, chart_id, group_index)?;
        let axis_group = chart_group_axis_group(chart, group_index)?;
        Ok(chart
            .series
            .iter()
            .find(|series| series.axis_group == axis_group)
            .map(|series| chart_series_category_count(series, full))
            .unwrap_or(0))
    }

    fn chart_category_name_for_index(
        &self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        group_index: usize,
        category_index: usize,
        full: bool,
    ) -> OmResult<String> {
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        let chart = state
            .charts
            .get(&chart_id)
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
        let axis_group = chart_group_axis_group(chart, group_index)?;
        let Some(series) = chart
            .series
            .iter()
            .find(|series| series.axis_group == axis_group)
        else {
            return Err(OmError::new(
                OmErrorCode::NotFound,
                "chart category not found",
            ));
        };
        let category_count = chart_series_category_count(series, full);
        if category_index >= category_count {
            return Err(OmError::new(
                OmErrorCode::NotFound,
                "chart category not found",
            ));
        }
        Ok(series
            .x_values
            .as_ref()
            .and_then(|source| {
                chart_source_category_value_text_for_index(state, source, category_index, full)
            })
            .unwrap_or_else(|| (category_index + 1).to_string()))
    }

    fn chart_category_is_filtered_for_index(
        &self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        group_index: usize,
        category_index: usize,
        full: bool,
    ) -> OmResult<bool> {
        if !full {
            return Ok(false);
        }
        let chart = self.chart_group_model(workbook, chart_id, group_index)?;
        let axis_group = chart_group_axis_group(chart, group_index)?;
        let Some(source) = chart
            .series
            .iter()
            .find(|series| series.axis_group == axis_group)
            .and_then(|series| series.x_values.as_ref())
        else {
            return Ok(false);
        };
        Ok(chart_source_full_category_is_filtered(
            source,
            category_index,
        ))
    }

    fn chart_group_radar_axis_index(
        &self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        group_index: usize,
    ) -> OmResult<usize> {
        let chart = self.chart_group_model(workbook, chart_id, group_index)?;
        if !chart_type_supports_radar_axis_labels(&chart.chart_type) {
            return Err(OmError::unsupported(
                "ChartGroup.RadarAxisLabels is only supported for radar chart groups",
            ));
        }
        let axis_group = chart_group_axis_group(chart, group_index)?;
        chart
            .axes
            .iter()
            .position(|axis| {
                axis.deleted != Some(true)
                    && axis.axis_group == axis_group
                    && matches!(axis.kind, ChartAxisKind::Category | ChartAxisKind::Date)
            })
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "radar axis labels not found"))
    }

    fn apply_chart_data_labels(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        data_labels: ChartDataLabelsModel,
    ) -> OmResult<()> {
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
        if chart.data_labels.as_ref() != Some(&data_labels) {
            chart.data_labels = Some(data_labels.clone());
            changed = true;
        }
        for group in &mut chart.groups {
            if group.data_labels.as_ref() != Some(&data_labels) {
                group.data_labels = Some(data_labels.clone());
                group.dirty = true;
                changed = true;
            }
        }
        for series in &mut chart.series {
            if series.data_labels.is_some() {
                series.data_labels = None;
                changed = true;
            }
            if !series.point_data_labels.is_empty() {
                series.point_data_labels.clear();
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

    fn chart_axis_index_for_type(
        &self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_type: i32,
        axis_group: ChartAxisGroup,
    ) -> OmResult<Option<usize>> {
        Ok(self
            .chart_model(workbook, chart_id)?
            .axes
            .iter()
            .position(|axis| {
                axis.deleted != Some(true)
                    && match axis_type {
                        XL_CATEGORY => {
                            axis.axis_group == axis_group
                                && matches!(
                                    axis.kind,
                                    ChartAxisKind::Category | ChartAxisKind::Date
                                )
                        }
                        XL_VALUE => {
                            axis.axis_group == axis_group && axis.kind == ChartAxisKind::Value
                        }
                        XL_SERIES_AXIS => {
                            axis.axis_group == axis_group && axis.kind == ChartAxisKind::Series
                        }
                        _ => false,
                    }
            }))
    }

    fn set_chart_axis_presence(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_type: i32,
        axis_group: ChartAxisGroup,
        has_axis: bool,
    ) -> OmResult<bool> {
        if !matches!(axis_type, XL_CATEGORY | XL_VALUE | XL_SERIES_AXIS) {
            return Err(OmError::invalid_argument(
                "Chart axis visibility supports category, value, and series axes",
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
            let mut chart = runtime
                .loaded
                .state
                .charts
                .get(&chart_id)
                .cloned()
                .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
            if !chart_type_has_axes(&chart.chart_type) && has_axis {
                return Err(OmError::unsupported(
                    "axis visibility is unavailable for chart types without axes",
                ));
            }
            let axis_matches = |axis: &AxisModel| match axis_type {
                XL_CATEGORY => {
                    axis.axis_group == axis_group
                        && matches!(axis.kind, ChartAxisKind::Category | ChartAxisKind::Date)
                }
                XL_VALUE => axis.axis_group == axis_group && axis.kind == ChartAxisKind::Value,
                XL_SERIES_AXIS => {
                    axis.axis_group == axis_group && axis.kind == ChartAxisKind::Series
                }
                _ => false,
            };
            let axis_indices = chart
                .axes
                .iter()
                .enumerate()
                .filter_map(|(axis_index, axis)| axis_matches(axis).then_some(axis_index))
                .collect::<Vec<_>>();
            let mut topology_changed = false;
            let changed = if has_axis {
                if axis_indices
                    .iter()
                    .any(|axis_index| chart.axes[*axis_index].deleted != Some(true))
                {
                    false
                } else if !axis_indices.is_empty() {
                    for axis_index in axis_indices {
                        chart.axes[axis_index].deleted = Some(false);
                    }
                    true
                } else {
                    let (kind, preferred_axis_id) = match (axis_type, axis_group) {
                        (XL_CATEGORY, ChartAxisGroup::Primary) => (ChartAxisKind::Category, 10),
                        (XL_VALUE, ChartAxisGroup::Primary) => (ChartAxisKind::Value, 20),
                        (XL_SERIES_AXIS, ChartAxisGroup::Primary) => (ChartAxisKind::Series, 30),
                        (XL_CATEGORY, ChartAxisGroup::Secondary) => (ChartAxisKind::Category, 40),
                        (XL_VALUE, ChartAxisGroup::Secondary) => (ChartAxisKind::Value, 50),
                        (XL_SERIES_AXIS, ChartAxisGroup::Secondary) => (ChartAxisKind::Series, 60),
                        _ => unreachable!("axis type validated above"),
                    };
                    topology_changed =
                        ensure_chart_axis(&mut chart, kind, axis_group, preferred_axis_id);
                    topology_changed
                }
            } else {
                let mut hidden = false;
                for axis_index in axis_indices {
                    if chart.axes[axis_index].deleted != Some(true) {
                        chart.axes[axis_index].deleted = Some(true);
                        hidden = true;
                    }
                }
                hidden
            };
            if topology_changed {
                reconcile_chart_axis_crossings(&mut chart.axes);
            }
            if changed {
                chart.content_dirty = true;
                chart.dirty = true;
                preflight_chart_model_xml(runtime, &chart)?;
            }
            (changed, chart)
        };
        let (changed, candidate) = candidate;
        if changed {
            let runtime = self.runtime_workbook_mut(workbook)?;
            let chart = runtime
                .loaded
                .state
                .charts
                .get_mut(&chart_id)
                .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart not found"))?;
            *chart = candidate;
            runtime.mark_semantic_dirty();
            self.stale_axis_handles_for_chart(workbook, chart_id);
            self.find_state = None;
            self.cut_copy_mode = None;
            self.clipboard = None;
        }
        Ok(changed)
    }

    fn stale_axis_handles_for_chart(&mut self, workbook: WorkbookHandle, chart_id: ChartId) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::Axes {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::Axis {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::TickLabels {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::AxisTitle {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::Axis {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::AxisTitle {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DisplayUnitLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::TickLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Gridlines {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::Axis {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::AxisTitle {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DisplayUnitLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::TickLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Gridlines {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::Axis {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::AxisTitle {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DisplayUnitLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::TickLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Gridlines {
                            chart_id: object_chart_id,
                            ..
                        },
                    ..
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::PictureCrop {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::Axis {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::AxisTitle {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DisplayUnitLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::TickLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Gridlines {
                            chart_id: object_chart_id,
                            ..
                        },
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::Border {
                    workbook: object_workbook,
                    parent:
                        BorderParent::Axis {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::AxisTitle {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::DisplayUnitLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::Gridlines {
                            chart_id: object_chart_id,
                            ..
                        },
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::DisplayUnitLabel {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::Gridlines {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn stale_chart_object_handles_for_id(
        &mut self,
        workbook: WorkbookHandle,
        chart_object_id: ChartObjectId,
    ) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::ChartObject {
                    workbook: object_workbook,
                    chart_object_id: object_chart_object_id,
                    ..
                } if *object_workbook == workbook && *object_chart_object_id == chart_object_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::ShapeRange {
                    workbook: object_workbook,
                    source:
                        ShapeRangeSource::ChartObject {
                            chart_object_id: object_chart_object_id,
                            ..
                        },
                } if *object_workbook == workbook && *object_chart_object_id == chart_object_id => {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn stale_chart_handles_for_chart(&mut self, workbook: WorkbookHandle, chart_id: ChartId) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::Chart {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::ChartArea {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::PlotArea {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::ChartTitle {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::Legend {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::LegendEntries {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::LegendEntry {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::LegendKey {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::DataTable {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::ChartArea {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::PlotArea {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::ChartTitle {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Legend {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::LegendEntry {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::LegendKey {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataTable {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Axis {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::AxisTitle {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DisplayUnitLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::TickLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Gridlines {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Series {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::LeaderLines {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Point {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::ChartGroupLines {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::ChartArea {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::PlotArea {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::ChartTitle {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Legend {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::LegendEntry {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::LegendKey {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataTable {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Axis {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::AxisTitle {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DisplayUnitLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::TickLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Gridlines {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Series {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::LeaderLines {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Point {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::ChartGroupLines {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::ChartArea {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::PlotArea {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::ChartTitle {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Legend {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::LegendEntry {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::LegendKey {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataTable {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Axis {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::AxisTitle {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DisplayUnitLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::TickLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Gridlines {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Series {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::LeaderLines {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Point {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::ChartGroupLines {
                            chart_id: object_chart_id,
                            ..
                        },
                    ..
                }
                | RuntimeObjectKind::Border {
                    workbook: object_workbook,
                    parent:
                        BorderParent::ChartArea {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::PlotArea {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::ChartTitle {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::Legend {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::LegendKey {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::DataTable {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::Gridlines {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::Axis {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::AxisTitle {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::DisplayUnitLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::LeaderLines {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::DataLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::DataLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::Point {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::ChartGroupLines {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::DataLabels {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::LeaderLines {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::DataLabel {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::ChartGroups {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::ChartGroup {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::ChartGroupLines {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::Axes {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::Axis {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::TickLabels {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::AxisTitle {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::DisplayUnitLabel {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::Gridlines {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::SeriesCollection {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::Series {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::Points {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::Point {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn stale_axis_title_handles_for_axis(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
    ) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::AxisTitle {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    axis_index: object_axis_index,
                    ..
                }
                | RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::AxisTitle {
                            chart_id: object_chart_id,
                            axis_index: object_axis_index,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::AxisTitle {
                            chart_id: object_chart_id,
                            axis_index: object_axis_index,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::AxisTitle {
                            chart_id: object_chart_id,
                            axis_index: object_axis_index,
                            ..
                        },
                    ..
                } if *object_workbook == workbook
                    && *object_chart_id == chart_id
                    && *object_axis_index == axis_index =>
                {
                    Some(object_id)
                }
                RuntimeObjectKind::Border {
                    workbook: object_workbook,
                    parent:
                        BorderParent::AxisTitle {
                            chart_id: object_chart_id,
                            axis_index: object_axis_index,
                            ..
                        },
                } if *object_workbook == workbook
                    && *object_chart_id == chart_id
                    && *object_axis_index == axis_index =>
                {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn stale_display_unit_label_handles_for_axis(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
    ) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::DisplayUnitLabel {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    axis_index: object_axis_index,
                    ..
                }
                | RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::DisplayUnitLabel {
                            chart_id: object_chart_id,
                            axis_index: object_axis_index,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::DisplayUnitLabel {
                            chart_id: object_chart_id,
                            axis_index: object_axis_index,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::DisplayUnitLabel {
                            chart_id: object_chart_id,
                            axis_index: object_axis_index,
                            ..
                        },
                    ..
                } if *object_workbook == workbook
                    && *object_chart_id == chart_id
                    && *object_axis_index == axis_index =>
                {
                    Some(object_id)
                }
                RuntimeObjectKind::Border {
                    workbook: object_workbook,
                    parent:
                        BorderParent::DisplayUnitLabel {
                            chart_id: object_chart_id,
                            axis_index: object_axis_index,
                            ..
                        },
                } if *object_workbook == workbook
                    && *object_chart_id == chart_id
                    && *object_axis_index == axis_index =>
                {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn stale_gridline_handles_for_axis(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        axis_index: usize,
        major: bool,
    ) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::Gridlines {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    axis_index: object_axis_index,
                    major: object_major,
                    ..
                }
                | RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::Gridlines {
                            chart_id: object_chart_id,
                            axis_index: object_axis_index,
                            major: object_major,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::Gridlines {
                            chart_id: object_chart_id,
                            axis_index: object_axis_index,
                            major: object_major,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::Gridlines {
                            chart_id: object_chart_id,
                            axis_index: object_axis_index,
                            major: object_major,
                            ..
                        },
                    ..
                } if *object_workbook == workbook
                    && *object_chart_id == chart_id
                    && *object_axis_index == axis_index
                    && *object_major == major =>
                {
                    Some(object_id)
                }
                RuntimeObjectKind::Border {
                    workbook: object_workbook,
                    parent:
                        BorderParent::Gridlines {
                            chart_id: object_chart_id,
                            axis_index: object_axis_index,
                            major: object_major,
                            ..
                        },
                } if *object_workbook == workbook
                    && *object_chart_id == chart_id
                    && *object_axis_index == axis_index
                    && *object_major == major =>
                {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn stale_chart_group_handles_for_chart(&mut self, workbook: WorkbookHandle, chart_id: ChartId) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::ChartGroup {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::ChartGroupLines {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::CategoryCollection {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::ChartCategory {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::SeriesCollection {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    group_index_filter: Some(_),
                    ..
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::ChartGroupLines {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::ChartGroupLines {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::ChartGroupLines {
                            chart_id: object_chart_id,
                            ..
                        },
                    ..
                }
                | RuntimeObjectKind::PictureCrop {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::ChartGroupLines {
                            chart_id: object_chart_id,
                            ..
                        },
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::Border {
                    workbook: object_workbook,
                    parent:
                        BorderParent::ChartGroupLines {
                            chart_id: object_chart_id,
                            ..
                        },
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn stale_chart_group_line_handles_for_group(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        group_index: usize,
        kind: ChartGroupLineKind,
    ) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::ChartGroupLines {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    group_index: object_group_index,
                    kind: object_kind,
                    ..
                }
                | RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::ChartGroupLines {
                            chart_id: object_chart_id,
                            group_index: object_group_index,
                            kind: object_kind,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::ChartGroupLines {
                            chart_id: object_chart_id,
                            group_index: object_group_index,
                            kind: object_kind,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::ChartGroupLines {
                            chart_id: object_chart_id,
                            group_index: object_group_index,
                            kind: object_kind,
                            ..
                        },
                    ..
                } if *object_workbook == workbook
                    && *object_chart_id == chart_id
                    && *object_group_index == group_index
                    && (*object_kind == kind
                        || matches!(
                            (kind, *object_kind),
                            (ChartGroupLineKind::UpBars, ChartGroupLineKind::DownBars)
                                | (ChartGroupLineKind::DownBars, ChartGroupLineKind::UpBars)
                        )) =>
                {
                    Some(object_id)
                }
                RuntimeObjectKind::Border {
                    workbook: object_workbook,
                    parent:
                        BorderParent::ChartGroupLines {
                            chart_id: object_chart_id,
                            group_index: object_group_index,
                            kind: object_kind,
                            ..
                        },
                } if *object_workbook == workbook
                    && *object_chart_id == chart_id
                    && *object_group_index == group_index
                    && (*object_kind == kind
                        || matches!(
                            (kind, *object_kind),
                            (ChartGroupLineKind::UpBars, ChartGroupLineKind::DownBars)
                                | (ChartGroupLineKind::DownBars, ChartGroupLineKind::UpBars)
                        )) =>
                {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn stale_leader_lines_handles_for_series(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
    ) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::LeaderLines {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    series_index: object_series_index,
                    ..
                }
                | RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::LeaderLines {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::LeaderLines {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::LeaderLines {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            ..
                        },
                    ..
                } if *object_workbook == workbook
                    && *object_chart_id == chart_id
                    && *object_series_index == series_index =>
                {
                    Some(object_id)
                }
                RuntimeObjectKind::Border {
                    workbook: object_workbook,
                    parent:
                        BorderParent::LeaderLines {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            ..
                        },
                } if *object_workbook == workbook
                    && *object_chart_id == chart_id
                    && *object_series_index == series_index =>
                {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn stale_chart_title_handles_for_chart(&mut self, workbook: WorkbookHandle, chart_id: ChartId) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::ChartTitle {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::ChartTitle {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::ChartTitle {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::ChartTitle {
                            chart_id: object_chart_id,
                            ..
                        },
                    ..
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::Border {
                    workbook: object_workbook,
                    parent:
                        BorderParent::ChartTitle {
                            chart_id: object_chart_id,
                            ..
                        },
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn stale_legend_handles_for_chart(&mut self, workbook: WorkbookHandle, chart_id: ChartId) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::Legend {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::LegendEntries {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::LegendEntry {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::LegendKey {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::Legend {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::LegendEntry {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::LegendKey {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::Legend {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::LegendEntry {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::LegendKey {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::Legend {
                            chart_id: object_chart_id,
                            ..
                        },
                    ..
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::LegendEntry {
                            chart_id: object_chart_id,
                            ..
                        },
                    ..
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::LegendKey {
                            chart_id: object_chart_id,
                            ..
                        },
                    ..
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::Border {
                    workbook: object_workbook,
                    parent:
                        BorderParent::Legend {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::LegendKey {
                            chart_id: object_chart_id,
                            ..
                        },
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn stale_data_table_handles_for_chart(&mut self, workbook: WorkbookHandle, chart_id: ChartId) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::DataTable {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::DataTable {
                            chart_id: object_chart_id,
                            ..
                        },
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::DataTable {
                            chart_id: object_chart_id,
                            ..
                        },
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::DataTable {
                            chart_id: object_chart_id,
                            ..
                        },
                    ..
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::Border {
                    workbook: object_workbook,
                    parent:
                        BorderParent::DataTable {
                            chart_id: object_chart_id,
                            ..
                        },
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn stale_data_labels_handles_for_series(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
    ) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::DataLabels {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    series_index: object_series_index,
                    ..
                }
                | RuntimeObjectKind::DataLabel {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    series_index: object_series_index,
                    ..
                }
                | RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::DataLabels {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            ..
                        }
                        | ChartFormatParent::DataLabel {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::DataLabels {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            ..
                        }
                        | ChartFormatParent::DataLabel {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::DataLabels {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            ..
                        }
                        | ChartFormatParent::DataLabel {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            ..
                        },
                    ..
                } if *object_workbook == workbook
                    && *object_chart_id == chart_id
                    && *object_series_index == series_index =>
                {
                    Some(object_id)
                }
                RuntimeObjectKind::Border {
                    workbook: object_workbook,
                    parent:
                        BorderParent::DataLabels {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            ..
                        }
                        | BorderParent::DataLabel {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            ..
                        },
                } if *object_workbook == workbook
                    && *object_chart_id == chart_id
                    && *object_series_index == series_index =>
                {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn stale_data_label_handles_for_point(
        &mut self,
        workbook: WorkbookHandle,
        chart_id: ChartId,
        series_index: usize,
        point_index: usize,
    ) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::DataLabel {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    series_index: object_series_index,
                    point_index: object_point_index,
                    ..
                }
                | RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::DataLabel {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            point_index: object_point_index,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::DataLabel {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            point_index: object_point_index,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::DataLabel {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            point_index: object_point_index,
                            ..
                        },
                    ..
                } if *object_workbook == workbook
                    && *object_chart_id == chart_id
                    && *object_series_index == series_index
                    && *object_point_index == point_index =>
                {
                    Some(object_id)
                }
                RuntimeObjectKind::Border {
                    workbook: object_workbook,
                    parent:
                        BorderParent::DataLabel {
                            chart_id: object_chart_id,
                            series_index: object_series_index,
                            point_index: object_point_index,
                            ..
                        },
                } if *object_workbook == workbook
                    && *object_chart_id == chart_id
                    && *object_series_index == series_index
                    && *object_point_index == point_index =>
                {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn stale_series_handles_for_chart(&mut self, workbook: WorkbookHandle, chart_id: ChartId) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::Series {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::Points {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::Point {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::DataLabels {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::DataLabel {
                    workbook: object_workbook,
                    chart_id: object_chart_id,
                    ..
                }
                | RuntimeObjectKind::ChartFormat {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::Series {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::LeaderLines {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Point {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::Adjustments {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::Series {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::LeaderLines {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Point {
                            chart_id: object_chart_id,
                            ..
                        },
                }
                | RuntimeObjectKind::ChartFormatChild {
                    workbook: object_workbook,
                    parent:
                        ChartFormatParent::Series {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::LeaderLines {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::DataLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | ChartFormatParent::Point {
                            chart_id: object_chart_id,
                            ..
                        },
                    ..
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::Border {
                    workbook: object_workbook,
                    parent:
                        BorderParent::LeaderLines {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::DataLabels {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::DataLabel {
                            chart_id: object_chart_id,
                            ..
                        }
                        | BorderParent::Point {
                            chart_id: object_chart_id,
                            ..
                        },
                } if *object_workbook == workbook && *object_chart_id == chart_id => {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }

    fn chart_object_geometry_value(chart_object: &ChartObjectModel, member: &str) -> OmResult<f64> {
        let Some(anchor) = chart_object.anchor.as_ref() else {
            return Err(OmError::unsupported(
                "ChartObject geometry is unavailable for unsupported drawing anchors",
            ));
        };
        let value = match (anchor, member) {
            (DrawingAnchor::Absolute(anchor), "Left") => anchor.position.x,
            (DrawingAnchor::Absolute(anchor), "Top") => anchor.position.y,
            (DrawingAnchor::Absolute(anchor), "Width") => anchor.extents.cx,
            (DrawingAnchor::Absolute(anchor), "Height") => anchor.extents.cy,
            (DrawingAnchor::OneCell(anchor), "Left") => anchor.from.col_offset,
            (DrawingAnchor::OneCell(anchor), "Top") => anchor.from.row_offset,
            (DrawingAnchor::OneCell(anchor), "Width") => anchor.extents.cx,
            (DrawingAnchor::OneCell(anchor), "Height") => anchor.extents.cy,
            (DrawingAnchor::TwoCell(anchor), "Left") => anchor.from.col_offset,
            (DrawingAnchor::TwoCell(anchor), "Top") => anchor.from.row_offset,
            (DrawingAnchor::TwoCell(anchor), "Width") => {
                office_common::Emu((anchor.to.col_offset.0 - anchor.from.col_offset.0).max(0))
            }
            (DrawingAnchor::TwoCell(anchor), "Height") => {
                office_common::Emu((anchor.to.row_offset.0 - anchor.from.row_offset.0).max(0))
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
        Ok(value.to_points().0)
    }

    fn names_in_scope(
        &self,
        workbook: WorkbookHandle,
        scope: RuntimeNamesScope,
    ) -> OmResult<Vec<DefinedNameId>> {
        let name_scope = runtime_name_scope(scope);
        Ok(self
            .runtime_workbook(workbook)?
            .loaded
            .state
            .defined_names
            .iter()
            .filter(|defined_name| defined_name.scope == name_scope)
            .map(|defined_name| defined_name.id)
            .collect())
    }

    fn range_set_first_area(range: &RangeSet) -> OmResult<(SheetId, Rect)> {
        let Some(area) = range.areas().first().copied() else {
            return Err(OmError::invalid_argument(
                "range set must contain at least one area",
            ));
        };
        match area.scope {
            SheetScope::Single(sheet_id) => Ok((sheet_id, area.rect)),
            SheetScope::Multi3D { .. } => Err(OmError::unsupported(
                "3D range handles are not supported by this operation yet",
            )),
        }
    }

    fn range_set_single_area(range: &RangeSet) -> OmResult<(SheetId, Rect)> {
        if range.areas().len() != 1 {
            return Err(OmError::unsupported(
                "multi-area range handles are not supported by this operation yet",
            ));
        }

        let area = range.areas()[0];
        match area.scope {
            SheetScope::Single(sheet_id) => Ok((sheet_id, area.rect)),
            SheetScope::Multi3D { .. } => Err(OmError::unsupported(
                "3D range handles are not supported by this operation yet",
            )),
        }
    }

    fn range_set_single_sheet_rects(range: &RangeSet) -> OmResult<(SheetId, Vec<Rect>)> {
        let mut sheet_id = None;
        let mut rects = Vec::with_capacity(range.areas().len());
        for area in range.areas() {
            let SheetScope::Single(area_sheet_id) = area.scope else {
                return Err(OmError::unsupported(
                    "3D range handles are not supported by this operation yet",
                ));
            };
            match sheet_id {
                Some(existing_sheet_id) if existing_sheet_id != area_sheet_id => {
                    return Err(OmError::invalid_argument(
                        "range handles must belong to a single worksheet",
                    ));
                }
                Some(_) => {}
                None => sheet_id = Some(area_sheet_id),
            }
            rects.push(area.rect);
        }
        let sheet_id = sheet_id
            .ok_or_else(|| OmError::invalid_argument("range set must contain at least one area"))?;
        Ok((sheet_id, rects))
    }

    fn range_set_targets_sheet(range: &RangeSet, sheet_id: SheetId) -> bool {
        range.areas().iter().any(|area| match area.scope {
            SheetScope::Single(area_sheet_id) => area_sheet_id == sheet_id,
            SheetScope::Multi3D { start, end } => start == sheet_id || end == sheet_id,
        })
    }

    fn worksheet_model(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
    ) -> OmResult<&WorksheetModel> {
        self.runtime_workbook(workbook)?
            .loaded
            .state
            .worksheets()
            .iter()
            .find(|worksheet| worksheet.id == sheet_id)
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"))
    }

    fn ensure_worksheet_visible(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        operation: &str,
    ) -> OmResult<()> {
        if self.worksheet_model(workbook, sheet_id)?.visibility != SheetVisibility::Visible {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!("{operation} cannot target a hidden worksheet"),
            ));
        }
        Ok(())
    }

    fn ensure_grid_worksheet(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        operation: &str,
    ) -> OmResult<()> {
        if self.worksheet_model(workbook, sheet_id)?.kind != SheetKind::Worksheet {
            return Err(OmError::unsupported(format!(
                "{operation} is only available on worksheets"
            )));
        }
        Ok(())
    }

    fn ensure_range_set_targets_grid_worksheets(
        &self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        operation: &str,
    ) -> OmResult<()> {
        for area in range.areas() {
            match area.scope {
                SheetScope::Single(sheet_id) => {
                    self.ensure_grid_worksheet(workbook, sheet_id, operation)?
                }
                SheetScope::Multi3D { .. } => {
                    return Err(OmError::unsupported(format!(
                        "{operation} does not support 3D sheet ranges"
                    )));
                }
            }
        }
        Ok(())
    }

    fn used_range_rect(&self, workbook: WorkbookHandle, sheet_id: SheetId) -> OmResult<Rect> {
        let worksheet_data = self
            .runtime_workbook(workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet(sheet_id)?;
        let mut rows = worksheet_data.cells.keys().map(|(row, _)| *row);
        let mut cols = worksheet_data.cells.keys().map(|(_, col)| *col);
        let Some(row_first) = rows.next() else {
            return Ok(Rect::single_cell(1, 1));
        };
        let Some(col_first) = cols.next() else {
            return Ok(Rect::single_cell(1, 1));
        };
        let row_last = worksheet_data
            .cells
            .keys()
            .map(|(row, _)| *row)
            .max()
            .unwrap_or(row_first);
        let col_last = worksheet_data
            .cells
            .keys()
            .map(|(_, col)| *col)
            .max()
            .unwrap_or(col_first);

        Ok(Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        })
    }

    fn default_selection(&self, workbook: WorkbookHandle) -> OmResult<RuntimeSelection> {
        let sheet_id = self
            .runtime_workbook(workbook)?
            .loaded
            .state
            .worksheets()
            .iter()
            .find(|worksheet| worksheet.visibility == SheetVisibility::Visible)
            .map(|worksheet| worksheet.id)
            .ok_or_else(|| {
                OmError::new(OmErrorCode::NotFound, "workbook has no visible worksheets")
            })?;
        Ok(RuntimeSelection {
            workbook,
            sheet_id,
            rect: Rect::single_cell(1, 1),
        })
    }

    fn active_sheet_id(&self, workbook: WorkbookHandle) -> OmResult<SheetId> {
        Ok(self
            .selection
            .filter(|selection| selection.workbook == workbook)
            .map(|selection| selection.sheet_id)
            .unwrap_or(self.default_selection(workbook)?.sheet_id))
    }

    fn resolve_application_range_text(
        &self,
        reference: &str,
    ) -> OmResult<(WorkbookHandle, RangeSet)> {
        let parts = split_reference_union_text(reference)?;
        let mut target_workbook = None;
        let mut areas = Vec::with_capacity(parts.len());

        for part in parts {
            let (workbook, sheet_id, rect) = self.resolve_application_reference_text(part)?;
            match target_workbook {
                Some(existing_workbook) if existing_workbook != workbook => {
                    return Err(OmError::invalid_argument(
                        "Application.Range multi-area references must belong to the same workbook",
                    ));
                }
                Some(_) => {}
                None => target_workbook = Some(workbook),
            }
            areas.push(RangeArea::new(SheetScope::Single(sheet_id), rect)?);
        }

        let target_workbook = target_workbook.ok_or_else(|| {
            OmError::invalid_argument(
                "Application string references must use A1 notation or SheetName!A1 notation",
            )
        })?;
        let workbook_id = self.workbook_model(target_workbook)?.id;
        Ok((target_workbook, RangeSet::new(workbook_id, areas)?))
    }

    fn resolve_worksheet_range_text(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        reference: &str,
    ) -> OmResult<RangeSet> {
        let parts = split_reference_union_text(reference)?;
        let mut areas = Vec::with_capacity(parts.len());
        for part in parts {
            if part.contains('!') {
                return Err(OmError::parse(
                    "Worksheet.Range text references must be relative A1 references",
                ));
            }
            areas.push(RangeArea::new(
                SheetScope::Single(sheet_id),
                parse_rect_a1(part)?,
            )?);
        }
        RangeSet::new(self.workbook_model(workbook)?.id, areas)
    }

    fn resolve_application_reference_text(
        &self,
        reference: &str,
    ) -> OmResult<(WorkbookHandle, SheetId, Rect)> {
        let Some(active_workbook) = self.active_workbook else {
            return Err(OmError::invalid_state("application has no active workbook"));
        };
        let reference = reference.trim();
        let (sheet_qualifier, a1_reference) = match reference.rsplit_once('!') {
            Some((sheet_name, a1_reference)) => {
                let sheet_name = sheet_name.trim();
                if sheet_name.is_empty() {
                    return Err(OmError::invalid_argument(
                        "Application string references must use A1 notation or SheetName!A1 notation",
                    ));
                }
                let sheet_name = if sheet_name.starts_with('\'') {
                    if !sheet_name.ends_with('\'') || sheet_name.len() < 2 {
                        return Err(OmError::invalid_argument(
                            "Application string references use unmatched worksheet quoting",
                        ));
                    }
                    sheet_name[1..sheet_name.len() - 1].replace("''", "'")
                } else {
                    sheet_name.to_string()
                };
                (Some(sheet_name), a1_reference)
            }
            None => (None, reference),
        };
        let rect = parse_rect_a1(a1_reference).map_err(|_| {
            OmError::invalid_argument(
                "Application string references must use A1 notation or SheetName!A1 notation",
            )
        })?;
        let (target_workbook, sheet_name) = match sheet_qualifier {
            Some(sheet_qualifier) => self
                .resolve_application_reference_sheet_qualifier(active_workbook, &sheet_qualifier)?,
            None => (active_workbook, None),
        };
        let sheet_id = match sheet_name {
            Some(sheet_name) => self
                .runtime_workbook(target_workbook)?
                .loaded
                .state
                .worksheets()
                .iter()
                .find(|worksheet| worksheet.name.eq_ignore_ascii_case(&sheet_name))
                .map(|worksheet| worksheet.id)
                .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown worksheet"))?,
            None => self.active_sheet_id(target_workbook)?,
        };

        Ok((target_workbook, sheet_id, rect))
    }

    fn resolve_application_reference_sheet_qualifier(
        &self,
        active_workbook: WorkbookHandle,
        qualifier: &str,
    ) -> OmResult<(WorkbookHandle, Option<String>)> {
        if let Some(qualified) = qualifier.strip_prefix('[') {
            let Some(close_index) = qualified.find(']') else {
                return Err(OmError::invalid_argument(
                    "Application string references use invalid workbook qualification",
                ));
            };
            let workbook_name = &qualified[..close_index];
            let sheet_name = &qualified[close_index + 1..];
            if workbook_name.is_empty() || sheet_name.is_empty() {
                return Err(OmError::invalid_argument(
                    "Application string references require workbook and worksheet names",
                ));
            }
            let workbook = self.resolve_workbook_display_name(active_workbook, workbook_name)?;
            Ok((workbook, Some(sheet_name.to_string())))
        } else {
            Ok((active_workbook, Some(qualifier.to_string())))
        }
    }

    fn resolve_workbook_display_name(
        &self,
        active_workbook: WorkbookHandle,
        workbook_name: &str,
    ) -> OmResult<WorkbookHandle> {
        if self
            .workbook_model(active_workbook)?
            .display_name
            .eq_ignore_ascii_case(workbook_name)
        {
            return Ok(active_workbook);
        }
        self.workbooks
            .iter()
            .find(|(_, runtime)| {
                runtime
                    .loaded
                    .state
                    .model()
                    .display_name
                    .eq_ignore_ascii_case(workbook_name)
            })
            .map(|(&handle, _)| WorkbookHandle(ObjectHandle(handle)))
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "unknown workbook"))
    }

    fn coerce_range_scalar_text(value: &OmValue, label: &str) -> OmResult<String> {
        match value {
            OmValue::Missing | OmValue::Empty | OmValue::Null => Ok(String::new()),
            OmValue::Text(text) => Ok(text.clone()),
            OmValue::Bool(value) => Ok(if *value { "TRUE" } else { "FALSE" }.to_string()),
            OmValue::Number(number) => Ok(format_find_number(*number)),
            OmValue::Error(error) => Ok(formula_cell_error_text(error).to_string()),
            OmValue::Object(_) | OmValue::Array(_) => Err(OmError::type_mismatch(format!(
                "{label} expects a scalar value"
            ))),
        }
    }

    fn coerce_range_find_enum(
        value: Option<&OmValue>,
        default: i32,
        label: &str,
        supported: &[i32],
    ) -> OmResult<i32> {
        match value {
            None | Some(OmValue::Missing | OmValue::Empty | OmValue::Null) => Ok(default),
            Some(OmValue::Number(number)) => {
                if !number.is_finite()
                    || number.fract() != 0.0
                    || *number < i32::MIN as f64
                    || *number > i32::MAX as f64
                {
                    return Err(OmError::invalid_argument(format!(
                        "{label} expects an integral enum value"
                    )));
                }
                let value = *number as i32;
                if supported.contains(&value) {
                    Ok(value)
                } else {
                    Err(OmError::unsupported(format!(
                        "{label} {value} is not implemented"
                    )))
                }
            }
            Some(_) => Err(OmError::type_mismatch(format!(
                "{label} expects a numeric enum value when provided"
            ))),
        }
    }

    fn coerce_range_find_after_cell(
        &self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        value: Option<&OmValue>,
        default: (u32, u32),
        context: &str,
    ) -> OmResult<(u32, u32)> {
        let (sheet_id, rects) = Self::range_set_single_sheet_rects(range)?;
        match value {
            None | Some(OmValue::Missing | OmValue::Empty | OmValue::Null) => Ok(default),
            Some(OmValue::Object(handle)) => match self.runtime_object(*handle)? {
                RuntimeObjectKind::Range {
                    workbook: after_workbook,
                    range: after_range,
                    ..
                } => {
                    if after_range.areas().len() != 1 {
                        return Err(OmError::invalid_argument(format!(
                            "{context} After must be a single cell"
                        )));
                    }
                    let (after_sheet_id, after_rect) = Self::range_set_single_area(&after_range)?;
                    if after_workbook != workbook || after_sheet_id != sheet_id {
                        return Err(OmError::invalid_argument(format!(
                            "{context} After must belong to the searched worksheet"
                        )));
                    }
                    if after_rect.height() != 1 || after_rect.width() != 1 {
                        return Err(OmError::invalid_argument(format!(
                            "{context} After must be a single cell"
                        )));
                    }
                    let after_is_inside = rects.iter().any(|rect| {
                        (rect.row_first..=rect.row_last).contains(&after_rect.row_first)
                            && (rect.col_first..=rect.col_last).contains(&after_rect.col_first)
                    });
                    if !after_is_inside {
                        return Err(OmError::invalid_argument(format!(
                            "{context} After must be inside the searched range"
                        )));
                    }
                    Ok((after_rect.row_first, after_rect.col_first))
                }
                _ => Err(OmError::type_mismatch(format!(
                    "{context} After expects a Range object when provided"
                ))),
            },
            Some(_) => Err(OmError::type_mismatch(format!(
                "{context} After expects a Range object when provided"
            ))),
        }
    }

    fn find_range_cell(
        &self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        after_cell: (u32, u32),
        criteria: &RuntimeFindState,
        search_direction: i32,
    ) -> OmResult<Option<(u32, u32)>> {
        let (sheet_id, rects) = Self::range_set_single_sheet_rects(range)?;
        let position_count = excel_model::checked_materialized_cell_count(&rects)?;
        let mut positions = Vec::with_capacity(position_count);
        match criteria.search_order {
            XL_SEARCH_BY_ROWS => {
                for rect in &rects {
                    for row in rect.row_first..=rect.row_last {
                        for col in rect.col_first..=rect.col_last {
                            positions.push((row, col));
                        }
                    }
                }
            }
            XL_SEARCH_BY_COLUMNS => {
                for rect in &rects {
                    for col in rect.col_first..=rect.col_last {
                        for row in rect.row_first..=rect.row_last {
                            positions.push((row, col));
                        }
                    }
                }
            }
            _ => unreachable!("unsupported search order was rejected"),
        }
        let after_index = positions
            .iter()
            .position(|position| *position == after_cell)
            .expect("validated after cell should be inside search positions");
        let needle = if criteria.match_case {
            criteria.what.clone()
        } else {
            criteria.what.to_lowercase()
        };

        let context = self.calc_context(workbook)?;
        let state = &self.runtime_workbook(workbook)?.loaded.state;
        let worksheet = state.worksheet_data_for_sheet(sheet_id)?;
        let mut evaluator = FormulaEvaluator::new(state, &context);
        let mut index = after_index;
        for _ in 0..positions.len() {
            index = if search_direction == XL_SEARCH_NEXT {
                (index + 1) % positions.len()
            } else if index == 0 {
                positions.len() - 1
            } else {
                index - 1
            };
            let (row, col) = positions[index];
            let candidate = worksheet
                .cells
                .get(&(row, col))
                .map(|cell| match criteria.look_in {
                    XL_FIND_LOOK_IN_FORMULAS => {
                        if let Some(formula) = cell.formula.as_ref() {
                            let formula_text = if formula.is_r1c1 {
                                convert_formula_r1c1_to_a1(&formula.text, row, col)
                            } else {
                                formula.text.clone()
                            };
                            format!("={formula_text}")
                        } else {
                            find_cell_value_text(&cell.value)
                        }
                    }
                    XL_FIND_LOOK_IN_VALUES => {
                        let value = if cell.formula.is_some() {
                            evaluator
                                .evaluate_formula_cell(sheet_id, row, col)
                                .unwrap_or_else(|| cell.value.clone())
                        } else {
                            cell.value.clone()
                        };
                        find_cell_value_text(&value)
                    }
                    _ => unreachable!("unsupported LookIn was rejected"),
                })
                .unwrap_or_default();
            let candidate = if criteria.match_case {
                candidate
            } else {
                candidate.to_lowercase()
            };
            let matched = if needle.is_empty() {
                candidate.is_empty()
            } else if criteria.look_at == XL_LOOK_AT_WHOLE {
                candidate == needle
            } else {
                candidate.contains(&needle)
            };
            if matched {
                return Ok(Some((row, col)));
            }
        }
        Ok(None)
    }

    fn set_selection(&mut self, workbook: WorkbookHandle, sheet_id: SheetId, rect: Rect) {
        self.active_workbook = Some(workbook);
        self.selection = Some(RuntimeSelection {
            workbook,
            sheet_id,
            rect,
        });
        self.selection_range = None;
        self.active_chart = self.runtime_workbook(workbook).ok().and_then(|runtime| {
            runtime
                .loaded
                .state
                .chart_sheets
                .get(&sheet_id)
                .map(|binding| (workbook, binding.chart_id, None))
        });
    }

    fn set_range_selection(
        &mut self,
        workbook: WorkbookHandle,
        range: RangeSet,
        operation: &str,
    ) -> OmResult<()> {
        self.ensure_range_set_targets_grid_worksheets(workbook, &range, operation)?;
        let (sheet_id, rects) = Self::range_set_single_sheet_rects(&range)?;
        let rect = rects[0];
        self.set_selection(workbook, sheet_id, rect);
        self.selection_range = Some(range);
        Ok(())
    }

    fn remember_selection(&mut self, workbook: WorkbookHandle, sheet_id: SheetId, rect: Rect) {
        let target_visible = self
            .worksheet_model(workbook, sheet_id)
            .map(|worksheet| worksheet.visibility == SheetVisibility::Visible)
            .unwrap_or(false);
        if self.active_workbook == Some(workbook) && target_visible {
            self.set_selection(workbook, sheet_id, rect);
        }
    }

    fn remember_range_selection(
        &mut self,
        workbook: WorkbookHandle,
        range: &RangeSet,
        operation: &str,
    ) -> OmResult<()> {
        let (sheet_id, rect) = Self::range_set_first_area(range)?;
        let target_visible = self
            .worksheet_model(workbook, sheet_id)
            .map(|worksheet| worksheet.visibility == SheetVisibility::Visible)
            .unwrap_or(false);
        if self.active_workbook == Some(workbook) && target_visible {
            if Self::range_set_single_sheet_rects(range).is_ok() {
                self.set_range_selection(workbook, range.clone(), operation)?;
            } else {
                self.set_selection(workbook, sheet_id, rect);
            }
        }
        Ok(())
    }

    fn current_region_rect(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        seed_rect: Rect,
    ) -> OmResult<Rect> {
        let worksheet_data = self
            .runtime_workbook(workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet(sheet_id)?;
        for &(row, col) in worksheet_data.cells.keys() {
            ExcelLimits::validate_cell(row, col).map_err(|error| {
                OmError::new(
                    OmErrorCode::InvalidState,
                    format!(
                        "worksheet {} cell coordinate R{row}C{col} is invalid: {}",
                        sheet_id.0, error.message
                    ),
                )
            })?;
        }
        let cell_is_occupied = |row: u32, col: u32| {
            worksheet_data.cells.get(&(row, col)).is_some_and(|cell| {
                cell.formula.is_some() || !matches!(cell.value, office_common::CellValue::Blank)
            })
        };
        let row_has_occupied = |row: u32, col_first: u32, col_last: u32| {
            (col_first..=col_last).any(|col| cell_is_occupied(row, col))
        };
        let col_has_occupied = |col: u32, row_first: u32, row_last: u32| {
            (row_first..=row_last).any(|row| cell_is_occupied(row, col))
        };

        let occupied_cells = worksheet_data
            .cells
            .iter()
            .filter(|((row, col), cell)| {
                *row >= seed_rect.row_first
                    && *row <= seed_rect.row_last
                    && *col >= seed_rect.col_first
                    && *col <= seed_rect.col_last
                    && (cell.formula.is_some()
                        || !matches!(cell.value, office_common::CellValue::Blank))
            })
            .map(|((row, col), _)| (*row, *col))
            .collect::<Vec<_>>();
        let Some((first_row, first_col)) = occupied_cells.first().copied() else {
            return Ok(seed_rect);
        };

        let mut region = Rect {
            row_first: occupied_cells
                .iter()
                .map(|(row, _)| *row)
                .min()
                .unwrap_or(first_row),
            row_last: occupied_cells
                .iter()
                .map(|(row, _)| *row)
                .max()
                .unwrap_or(first_row),
            col_first: occupied_cells
                .iter()
                .map(|(_, col)| *col)
                .min()
                .unwrap_or(first_col),
            col_last: occupied_cells
                .iter()
                .map(|(_, col)| *col)
                .max()
                .unwrap_or(first_col),
        };

        loop {
            let mut changed = false;

            while region.row_first > 1
                && row_has_occupied(region.row_first - 1, region.col_first, region.col_last)
            {
                region.row_first -= 1;
                changed = true;
            }
            while region.row_last < EXCEL_MAX_ROW_INDEX
                && row_has_occupied(region.row_last + 1, region.col_first, region.col_last)
            {
                region.row_last += 1;
                changed = true;
            }
            while region.col_first > 1
                && col_has_occupied(region.col_first - 1, region.row_first, region.row_last)
            {
                region.col_first -= 1;
                changed = true;
            }
            while region.col_last < EXCEL_MAX_COLUMN_INDEX
                && col_has_occupied(region.col_last + 1, region.row_first, region.row_last)
            {
                region.col_last += 1;
                changed = true;
            }

            if !changed {
                return Ok(region);
            }
        }
    }

    fn range_ref(
        &self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        rect: Rect,
    ) -> OmResult<RangeRef> {
        Ok(RangeRef::single_rect(
            self.workbook_model(workbook)?.id,
            sheet_id,
            rect,
        ))
    }

    fn clear_workbook_dirty_state(&mut self, workbook: WorkbookHandle) -> OmResult<()> {
        let runtime = self.runtime_workbook_mut(workbook)?;
        runtime.prompt_dirty = false;
        runtime.semantic_dirty = false;
        runtime.formula_cache_dirty = false;
        runtime.package_graph_dirty = false;
        runtime.external_refresh_dirty = false;
        runtime.calculation_snapshot = None;
        runtime.loaded.state.mark_worksheet_data_clean();
        runtime.loaded.state.defined_names.mark_clean();
        for chart in runtime.loaded.state.charts.values_mut() {
            chart.content_dirty = false;
            chart.series_topology_dirty = false;
            chart.dirty = false;
            for series in &mut chart.series {
                series.filter_dirty = false;
            }
            for (group_index, group) in chart.groups.iter_mut().enumerate() {
                group.loaded_index = Some(group_index);
                group.dirty = false;
            }
        }
        for drawing in runtime.loaded.state.drawings.values_mut() {
            drawing.dirty = false;
            for object in &mut drawing.objects {
                if let DrawingObjectModel::ChartFrame(chart_object) = object {
                    chart_object.dirty = false;
                }
            }
        }
        Ok(())
    }

    fn commit_workbook_save_baseline(
        &mut self,
        workbook: WorkbookHandle,
        next_loaded: LoadedXlsxWorkbook,
        source_path: Option<PathBuf>,
        display_name: Option<String>,
    ) -> OmResult<()> {
        let runtime = self.runtime_workbook_mut(workbook)?;
        runtime.loaded = next_loaded;
        runtime.chart_support_part_sources.clear();
        if let Some(source_path) = source_path {
            runtime.source_path = Some(source_path);
        }
        if let Some(display_name) = display_name {
            runtime.loaded.state.set_display_name(display_name);
        }
        self.clear_workbook_dirty_state(workbook)
    }

    fn invalidate_workbook_calc_chain(&mut self, workbook: WorkbookHandle) -> OmResult<bool> {
        let runtime = self.runtime_workbook_mut(workbook)?;
        let workbook_rels_part_name = runtime
            .loaded
            .support_parts
            .workbook_relationships_part_uri
            .clone()
            .unwrap_or_else(|| WORKBOOK_RELS_PART_NAME.to_string());
        let calc_chain_relationship_id = runtime
            .loaded
            .support_parts
            .calc_chain_relationship
            .take()
            .map(|relationship| relationship.id);
        let calc_chain_part_uri = runtime.loaded.support_parts.calc_chain_part_uri.take();
        let changed = calc_chain_relationship_id.is_some() || calc_chain_part_uri.is_some();
        runtime.package_graph_dirty |= changed;

        if let Some(calc_chain_relationship_id) = calc_chain_relationship_id
            && let Some(workbook_rels_xml) = runtime
                .loaded
                .package
                .part(workbook_rels_part_name.as_str())
                .map(|part| part.bytes.clone())
        {
            runtime.loaded.package.replace_part_bytes(
                workbook_rels_part_name.as_str(),
                strip_relationship_entries_by_id(
                    workbook_rels_xml.as_slice(),
                    &[calc_chain_relationship_id],
                )?,
            )?;
        }

        if let Some(calc_chain_part_uri) = calc_chain_part_uri {
            runtime
                .loaded
                .package
                .remove_part(calc_chain_part_uri.as_str());
            if let Some(content_types_xml) = runtime
                .loaded
                .package
                .part(CONTENT_TYPES_PART_NAME)
                .map(|part| part.bytes.clone())
            {
                runtime.loaded.package.replace_part_bytes(
                    CONTENT_TYPES_PART_NAME,
                    strip_content_type_overrides(
                        content_types_xml.as_slice(),
                        &[calc_chain_part_uri],
                    )?,
                )?;
            }
        }

        Ok(changed)
    }

    fn invalidate_sheet_object_handles(&mut self, workbook: WorkbookHandle, sheet_id: SheetId) {
        let stale_object_ids = self
            .objects
            .iter()
            .filter_map(|(&object_id, object)| match object {
                RuntimeObjectKind::Worksheet {
                    workbook: object_workbook,
                    sheet_id: object_sheet_id,
                } if *object_workbook == workbook && *object_sheet_id == sheet_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::Range {
                    workbook: object_workbook,
                    range: object_range,
                    ..
                } if *object_workbook == workbook
                    && Self::range_set_targets_sheet(object_range, sheet_id) =>
                {
                    Some(object_id)
                }
                RuntimeObjectKind::Areas {
                    workbook: object_workbook,
                    range: object_range,
                } if *object_workbook == workbook
                    && Self::range_set_targets_sheet(object_range, sheet_id) =>
                {
                    Some(object_id)
                }
                RuntimeObjectKind::ChartObjects {
                    workbook: object_workbook,
                    sheet_id: object_sheet_id,
                    ..
                } if *object_workbook == workbook && *object_sheet_id == sheet_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::ChartObject {
                    workbook: object_workbook,
                    chart_object_id,
                    ..
                } if *object_workbook == workbook
                    && self
                        .chart_object_model(workbook, *chart_object_id)
                        .is_ok_and(|chart_object| chart_object.host_sheet_id == sheet_id) =>
                {
                    Some(object_id)
                }
                RuntimeObjectKind::ShapeRange {
                    workbook: object_workbook,
                    source:
                        ShapeRangeSource::ChartObjects {
                            sheet_id: object_sheet_id,
                            ..
                        },
                } if *object_workbook == workbook && *object_sheet_id == sheet_id => {
                    Some(object_id)
                }
                RuntimeObjectKind::ShapeRange {
                    workbook: object_workbook,
                    source:
                        ShapeRangeSource::ChartObject {
                            chart_object_id, ..
                        },
                } if *object_workbook == workbook
                    && self
                        .chart_object_model(workbook, *chart_object_id)
                        .is_ok_and(|chart_object| chart_object.host_sheet_id == sheet_id) =>
                {
                    Some(object_id)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        for object_id in stale_object_ids {
            self.objects.remove(&object_id);
            self.stale_objects.insert(object_id);
        }
    }
}

fn xml_local_name(name: &[u8]) -> &[u8] {
    name.rsplit(|byte| *byte == b':').next().unwrap_or(name)
}

fn xml_bool_attr_value_is_true(value: &str) -> bool {
    value == "1" || value.eq_ignore_ascii_case("true") || value.eq_ignore_ascii_case("on")
}

fn rotation_units_from_degrees(degrees: f64, context: &str) -> OmResult<i64> {
    if !degrees.is_finite() || degrees.abs() > i64::MAX as f64 / 60_000.0 {
        return Err(OmError::invalid_argument(format!(
            "{context} expects a finite degrees value"
        )));
    }
    Ok((degrees * 60_000.0).round() as i64)
}

fn graphic_frame_rotation_units(raw_xml: Option<&str>) -> OmResult<i64> {
    let Some(raw_xml) = raw_xml else {
        return Ok(0);
    };
    let mut reader = Reader::from_reader(Cursor::new(raw_xml.as_bytes()));
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element)) | Ok(Event::Empty(element))
                if xml_local_name(element.name().as_ref()) == b"xfrm" =>
            {
                for attr in element.attributes() {
                    let attr = attr.map_err(runtime_xml_error)?;
                    if xml_local_name(attr.key.as_ref()) != b"rot" {
                        continue;
                    }
                    let value = attr
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(runtime_xml_error)?
                        .into_owned();
                    return value.parse::<i64>().map_err(runtime_xml_error);
                }
                return Ok(0);
            }
            Ok(Event::Eof) => return Ok(0),
            Ok(_) => {}
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }
}

fn rewrite_graphic_frame_transform_rotation(
    element: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
    rotation_units: i64,
) -> OmResult<BytesStart<'static>> {
    let mut rewritten =
        BytesStart::new(String::from_utf8_lossy(element.name().as_ref()).into_owned());
    for attr in element.attributes() {
        let attr = attr.map_err(runtime_xml_error)?;
        if xml_local_name(attr.key.as_ref()) == b"rot" {
            continue;
        }
        let key = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
        let value = attr
            .decode_and_unescape_value(decoder)
            .map_err(runtime_xml_error)?
            .into_owned();
        rewritten.push_attribute((key.as_str(), value.as_str()));
    }
    if rotation_units != 0 {
        let rotation_units = rotation_units.to_string();
        rewritten.push_attribute(("rot", rotation_units.as_str()));
    }
    Ok(rewritten)
}

fn default_graphic_frame_transform_xml(rotation_units: i64) -> Option<String> {
    (rotation_units != 0).then(|| {
        format!(
            r#"<xdr:xfrm rot="{rotation_units}"><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>"#
        )
    })
}

fn set_graphic_frame_rotation_xml(
    raw_xml: Option<&str>,
    rotation_units: i64,
) -> OmResult<Option<String>> {
    let Some(raw_xml) = raw_xml else {
        return Ok(default_graphic_frame_transform_xml(rotation_units));
    };
    let mut reader = Reader::from_reader(Cursor::new(raw_xml.as_bytes()));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();
    let mut saw_transform = false;
    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element)) => {
                if xml_local_name(element.name().as_ref()) == b"xfrm" {
                    saw_transform = true;
                    let rewritten = rewrite_graphic_frame_transform_rotation(
                        &element,
                        reader.decoder(),
                        rotation_units,
                    )?;
                    writer
                        .write_event(Event::Start(rewritten))
                        .map_err(runtime_xml_error)?;
                } else {
                    writer
                        .write_event(Event::Start(element.into_owned()))
                        .map_err(runtime_xml_error)?;
                }
            }
            Ok(Event::Empty(element)) => {
                if xml_local_name(element.name().as_ref()) == b"xfrm" {
                    saw_transform = true;
                    let rewritten = rewrite_graphic_frame_transform_rotation(
                        &element,
                        reader.decoder(),
                        rotation_units,
                    )?;
                    writer
                        .write_event(Event::Empty(rewritten))
                        .map_err(runtime_xml_error)?;
                } else {
                    writer
                        .write_event(Event::Empty(element.into_owned()))
                        .map_err(runtime_xml_error)?;
                }
            }
            Ok(Event::Eof) => break,
            Ok(event) => writer
                .write_event(event.into_owned())
                .map_err(runtime_xml_error)?,
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }
    if !saw_transform {
        return Ok(default_graphic_frame_transform_xml(rotation_units));
    }
    String::from_utf8(writer.into_inner().into_inner())
        .map(Some)
        .map_err(runtime_xml_error)
}

fn graphic_frame_transform_bool_attr(raw_xml: Option<&str>, attr_name: &[u8]) -> OmResult<bool> {
    let Some(raw_xml) = raw_xml else {
        return Ok(false);
    };
    let mut reader = Reader::from_reader(Cursor::new(raw_xml.as_bytes()));
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element)) | Ok(Event::Empty(element))
                if xml_local_name(element.name().as_ref()) == b"xfrm" =>
            {
                for attr in element.attributes() {
                    let attr = attr.map_err(runtime_xml_error)?;
                    if xml_local_name(attr.key.as_ref()) != attr_name {
                        continue;
                    }
                    let value = attr
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(runtime_xml_error)?
                        .into_owned();
                    return Ok(xml_bool_attr_value_is_true(value.as_str()));
                }
                return Ok(false);
            }
            Ok(Event::Eof) => return Ok(false),
            Ok(_) => {}
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }
}

fn rewrite_graphic_frame_transform_bool_attr(
    element: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
    attr_name: &[u8],
    attr_name_text: &str,
    enabled: bool,
) -> OmResult<BytesStart<'static>> {
    let mut rewritten =
        BytesStart::new(String::from_utf8_lossy(element.name().as_ref()).into_owned());
    for attr in element.attributes() {
        let attr = attr.map_err(runtime_xml_error)?;
        if xml_local_name(attr.key.as_ref()) == attr_name {
            continue;
        }
        let key = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
        let value = attr
            .decode_and_unescape_value(decoder)
            .map_err(runtime_xml_error)?
            .into_owned();
        rewritten.push_attribute((key.as_str(), value.as_str()));
    }
    if enabled {
        rewritten.push_attribute((attr_name_text, "1"));
    }
    Ok(rewritten)
}

fn default_graphic_frame_transform_bool_xml(attr_name_text: &str, enabled: bool) -> Option<String> {
    enabled.then(|| {
        format!(
            r#"<xdr:xfrm {attr_name_text}="1"><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>"#
        )
    })
}

fn set_graphic_frame_transform_bool_attr_xml(
    raw_xml: Option<&str>,
    attr_name: &[u8],
    attr_name_text: &str,
    enabled: bool,
) -> OmResult<Option<String>> {
    let Some(raw_xml) = raw_xml else {
        return Ok(default_graphic_frame_transform_bool_xml(
            attr_name_text,
            enabled,
        ));
    };
    let mut reader = Reader::from_reader(Cursor::new(raw_xml.as_bytes()));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();
    let mut saw_transform = false;
    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element)) => {
                if xml_local_name(element.name().as_ref()) == b"xfrm" {
                    saw_transform = true;
                    let rewritten = rewrite_graphic_frame_transform_bool_attr(
                        &element,
                        reader.decoder(),
                        attr_name,
                        attr_name_text,
                        enabled,
                    )?;
                    writer
                        .write_event(Event::Start(rewritten))
                        .map_err(runtime_xml_error)?;
                } else {
                    writer
                        .write_event(Event::Start(element.into_owned()))
                        .map_err(runtime_xml_error)?;
                }
            }
            Ok(Event::Empty(element)) => {
                if xml_local_name(element.name().as_ref()) == b"xfrm" {
                    saw_transform = true;
                    let rewritten = rewrite_graphic_frame_transform_bool_attr(
                        &element,
                        reader.decoder(),
                        attr_name,
                        attr_name_text,
                        enabled,
                    )?;
                    writer
                        .write_event(Event::Empty(rewritten))
                        .map_err(runtime_xml_error)?;
                } else {
                    writer
                        .write_event(Event::Empty(element.into_owned()))
                        .map_err(runtime_xml_error)?;
                }
            }
            Ok(Event::Eof) => break,
            Ok(event) => writer
                .write_event(event.into_owned())
                .map_err(runtime_xml_error)?,
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }
    if !saw_transform {
        return Ok(default_graphic_frame_transform_bool_xml(
            attr_name_text,
            enabled,
        ));
    }
    String::from_utf8(writer.into_inner().into_inner())
        .map(Some)
        .map_err(runtime_xml_error)
}

fn graphic_frame_lock_aspect_ratio(raw_xml: Option<&str>) -> OmResult<bool> {
    let Some(raw_xml) = raw_xml else {
        return Ok(false);
    };
    let mut reader = Reader::from_reader(Cursor::new(raw_xml.as_bytes()));
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element)) | Ok(Event::Empty(element))
                if xml_local_name(element.name().as_ref()) == b"graphicFrameLocks" =>
            {
                for attr in element.attributes() {
                    let attr = attr.map_err(runtime_xml_error)?;
                    if xml_local_name(attr.key.as_ref()) != b"noChangeAspect" {
                        continue;
                    }
                    let value = attr
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(runtime_xml_error)?
                        .into_owned();
                    return Ok(xml_bool_attr_value_is_true(value.as_str()));
                }
                return Ok(false);
            }
            Ok(Event::Eof) => return Ok(false),
            Ok(_) => {}
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }
}

fn rewrite_graphic_frame_lock_aspect_ratio_attr(
    element: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
    enabled: bool,
) -> OmResult<BytesStart<'static>> {
    let mut rewritten =
        BytesStart::new(String::from_utf8_lossy(element.name().as_ref()).into_owned());
    for attr in element.attributes() {
        let attr = attr.map_err(runtime_xml_error)?;
        if xml_local_name(attr.key.as_ref()) == b"noChangeAspect" {
            continue;
        }
        let key = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
        let value = attr
            .decode_and_unescape_value(decoder)
            .map_err(runtime_xml_error)?
            .into_owned();
        rewritten.push_attribute((key.as_str(), value.as_str()));
    }
    if enabled {
        rewritten.push_attribute(("noChangeAspect", "1"));
    }
    Ok(rewritten)
}

fn default_graphic_frame_lock_aspect_ratio_xml(enabled: bool) -> Option<String> {
    enabled.then(|| {
        r#"<xdr:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></xdr:cNvGraphicFramePr>"#
            .to_string()
    })
}

fn set_graphic_frame_lock_aspect_ratio_xml(
    raw_xml: Option<&str>,
    enabled: bool,
) -> OmResult<Option<String>> {
    let Some(raw_xml) = raw_xml else {
        return Ok(default_graphic_frame_lock_aspect_ratio_xml(enabled));
    };
    let mut reader = Reader::from_reader(Cursor::new(raw_xml.as_bytes()));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();
    let mut saw_frame_properties = false;
    let mut saw_locks = false;
    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element)) => {
                let local_name = xml_local_name(element.name().as_ref()).to_vec();
                if local_name == b"cNvGraphicFramePr" {
                    saw_frame_properties = true;
                }
                if local_name == b"graphicFrameLocks" {
                    saw_locks = true;
                    let rewritten = rewrite_graphic_frame_lock_aspect_ratio_attr(
                        &element,
                        reader.decoder(),
                        enabled,
                    )?;
                    writer
                        .write_event(Event::Start(rewritten))
                        .map_err(runtime_xml_error)?;
                } else {
                    writer
                        .write_event(Event::Start(element.into_owned()))
                        .map_err(runtime_xml_error)?;
                }
            }
            Ok(Event::Empty(element)) => {
                let local_name = xml_local_name(element.name().as_ref()).to_vec();
                if local_name == b"cNvGraphicFramePr" {
                    saw_frame_properties = true;
                    if enabled {
                        let start = element.into_owned();
                        let end = BytesEnd::new(
                            String::from_utf8_lossy(start.name().as_ref()).into_owned(),
                        );
                        writer
                            .write_event(Event::Start(start))
                            .map_err(runtime_xml_error)?;
                        let mut locks = BytesStart::new("a:graphicFrameLocks");
                        locks.push_attribute(("noChangeAspect", "1"));
                        writer
                            .write_event(Event::Empty(locks))
                            .map_err(runtime_xml_error)?;
                        writer
                            .write_event(Event::End(end))
                            .map_err(runtime_xml_error)?;
                    } else {
                        writer
                            .write_event(Event::Empty(element.into_owned()))
                            .map_err(runtime_xml_error)?;
                    }
                } else if local_name == b"graphicFrameLocks" {
                    saw_locks = true;
                    let rewritten = rewrite_graphic_frame_lock_aspect_ratio_attr(
                        &element,
                        reader.decoder(),
                        enabled,
                    )?;
                    writer
                        .write_event(Event::Empty(rewritten))
                        .map_err(runtime_xml_error)?;
                } else {
                    writer
                        .write_event(Event::Empty(element.into_owned()))
                        .map_err(runtime_xml_error)?;
                }
            }
            Ok(Event::End(element)) => {
                if xml_local_name(element.name().as_ref()) == b"cNvGraphicFramePr" {
                    if !saw_locks && enabled {
                        let mut locks = BytesStart::new("a:graphicFrameLocks");
                        locks.push_attribute(("noChangeAspect", "1"));
                        writer
                            .write_event(Event::Empty(locks))
                            .map_err(runtime_xml_error)?;
                    }
                    writer
                        .write_event(Event::End(element.into_owned()))
                        .map_err(runtime_xml_error)?;
                } else {
                    writer
                        .write_event(Event::End(element.into_owned()))
                        .map_err(runtime_xml_error)?;
                }
            }
            Ok(Event::Eof) => break,
            Ok(event) => writer
                .write_event(event.into_owned())
                .map_err(runtime_xml_error)?,
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }
    if !saw_frame_properties {
        return Ok(if enabled {
            default_graphic_frame_lock_aspect_ratio_xml(enabled)
        } else {
            Some(raw_xml.to_string())
        });
    }
    String::from_utf8(writer.into_inner().into_inner())
        .map(Some)
        .map_err(runtime_xml_error)
}

fn om_value_is_omitted(value: &OmValue) -> bool {
    matches!(value, OmValue::Missing | OmValue::Empty | OmValue::Null)
}

fn validate_copy_picture_args(args: &[OmValue], max_args: usize, context: &str) -> OmResult<()> {
    if args.len() > max_args {
        return Err(OmError::invalid_argument(format!(
            "{context} accepts at most {}",
            if max_args == 3 {
                "Appearance, Format, and Size arguments"
            } else {
                "Appearance and Format arguments"
            }
        )));
    }

    let validate_enum = |index: usize, label: &str, valid_values: &[i32]| -> OmResult<()> {
        let Some(value) = args.get(index) else {
            return Ok(());
        };
        if om_value_is_omitted(value) {
            return Ok(());
        }
        let OmValue::Number(number) = value else {
            return Err(OmError::type_mismatch(format!(
                "{context} {label} expects a numeric value when provided"
            )));
        };
        if !number.is_finite()
            || number.fract() != 0.0
            || *number < i32::MIN as f64
            || *number > i32::MAX as f64
        {
            return Err(OmError::invalid_argument(format!(
                "{context} {label} expects an integer value when provided"
            )));
        }
        let value = *number as i32;
        if !valid_values.contains(&value) {
            return Err(OmError::invalid_argument(format!(
                "{context} {label} is not a supported Excel constant"
            )));
        }
        Ok(())
    };

    validate_enum(0, "Appearance", &[XL_SCREEN, XL_PRINTER])?;
    validate_enum(1, "Format", &[XL_PICTURE, XL_BITMAP])?;
    if max_args == 3 {
        validate_enum(2, "Size", &[XL_SCREEN, XL_PRINTER])?;
    }
    Ok(())
}

fn validate_optional_integer_arg(args: &[OmValue], index: usize, label: &str) -> OmResult<()> {
    match args.get(index) {
        None => Ok(()),
        Some(value) if om_value_is_omitted(value) => Ok(()),
        Some(OmValue::Number(value)) => {
            if !value.is_finite()
                || value.fract() != 0.0
                || *value < i32::MIN as f64
                || *value > i32::MAX as f64
            {
                return Err(OmError::invalid_argument(format!(
                    "{label} expects an integer value when provided"
                )));
            }
            Ok(())
        }
        Some(_) => Err(OmError::type_mismatch(format!(
            "{label} expects a numeric value when provided"
        ))),
    }
}

fn validate_optional_bool_arg(args: &[OmValue], index: usize, label: &str) -> OmResult<()> {
    match args.get(index) {
        None => Ok(()),
        Some(value) if om_value_is_omitted(value) => Ok(()),
        Some(OmValue::Bool(_)) => Ok(()),
        Some(_) => Err(OmError::type_mismatch(format!(
            "{label} expects a boolean value when provided"
        ))),
    }
}

fn validate_optional_text_arg(args: &[OmValue], index: usize, label: &str) -> OmResult<()> {
    match args.get(index) {
        None => Ok(()),
        Some(value) if om_value_is_omitted(value) => Ok(()),
        Some(OmValue::Text(_)) => Ok(()),
        Some(_) => Err(OmError::type_mismatch(format!(
            "{label} expects a string value when provided"
        ))),
    }
}

fn unsupported_execution_backend(object_name: &str, member: &str, backend_name: &str) -> OmError {
    OmError::unsupported(format!(
        "{object_name}.{member} is unsupported because no {backend_name} backend is configured"
    ))
}

fn validate_check_spelling_args(args: &[OmValue], object_name: &str) -> OmResult<()> {
    if args.len() > 4 {
        return Err(OmError::invalid_argument(format!(
            "{object_name}.CheckSpelling accepts at most CustomDictionary, IgnoreUppercase, AlwaysSuggest, and SpellLang arguments"
        )));
    }
    if let Some(value) = args.first()
        && !om_value_is_omitted(value)
        && !matches!(value, OmValue::Text(_))
    {
        return Err(OmError::type_mismatch(format!(
            "{object_name}.CheckSpelling CustomDictionary expects a text value when provided"
        )));
    }
    if let Some(value) = args.get(1) {
        let label = format!("{object_name}.CheckSpelling IgnoreUppercase");
        coerce_optional_bool_arg(value, false, &label)?;
    }
    if let Some(value) = args.get(2) {
        let label = format!("{object_name}.CheckSpelling AlwaysSuggest");
        coerce_optional_bool_arg(value, false, &label)?;
    }
    let label = format!("{object_name}.CheckSpelling SpellLang");
    validate_optional_integer_arg(args, 3, &label)?;
    Ok(())
}

fn validate_export_as_fixed_format_args(args: &[OmValue], object_name: &str) -> OmResult<()> {
    if args.is_empty() || args.len() > 9 {
        return Err(OmError::invalid_argument(format!(
            "{object_name}.ExportAsFixedFormat expects Type and up to 8 optional arguments"
        )));
    }
    let OmValue::Number(format_type) = &args[0] else {
        return Err(OmError::type_mismatch(format!(
            "{object_name}.ExportAsFixedFormat Type expects a numeric value"
        )));
    };
    if !format_type.is_finite()
        || format_type.fract() != 0.0
        || *format_type < i32::MIN as f64
        || *format_type > i32::MAX as f64
    {
        return Err(OmError::invalid_argument(format!(
            "{object_name}.ExportAsFixedFormat Type expects an integer value"
        )));
    }
    if !matches!(*format_type as i32, XL_TYPE_PDF | XL_TYPE_XPS) {
        return Err(OmError::invalid_argument(format!(
            "{object_name}.ExportAsFixedFormat Type supports xlTypePDF and xlTypeXPS"
        )));
    }
    if let Some(value) = args.get(1)
        && !om_value_is_omitted(value)
        && !matches!(value, OmValue::Text(_))
    {
        return Err(OmError::type_mismatch(format!(
            "{object_name}.ExportAsFixedFormat FileName expects a text value when provided"
        )));
    }
    if let Some(value) = args.get(2)
        && !om_value_is_omitted(value)
    {
        let OmValue::Number(quality) = value else {
            return Err(OmError::type_mismatch(format!(
                "{object_name}.ExportAsFixedFormat Quality expects a numeric value when provided"
            )));
        };
        if !quality.is_finite()
            || quality.fract() != 0.0
            || *quality < i32::MIN as f64
            || *quality > i32::MAX as f64
        {
            return Err(OmError::invalid_argument(format!(
                "{object_name}.ExportAsFixedFormat Quality expects an integer value"
            )));
        }
        if !matches!(*quality as i32, XL_QUALITY_STANDARD | XL_QUALITY_MINIMUM) {
            return Err(OmError::invalid_argument(format!(
                "{object_name}.ExportAsFixedFormat Quality supports xlQualityStandard and xlQualityMinimum"
            )));
        }
    }
    if let Some(value) = args.get(3) {
        let label = format!("{object_name}.ExportAsFixedFormat IncludeDocProperties");
        coerce_optional_bool_arg(value, true, &label)?;
    }
    if let Some(value) = args.get(4) {
        let label = format!("{object_name}.ExportAsFixedFormat IgnorePrintAreas");
        coerce_optional_bool_arg(value, false, &label)?;
    }
    for (index, label) in [(5, "From"), (6, "To")] {
        if let Some(value) = args.get(index) {
            if om_value_is_omitted(value) {
                continue;
            }
            let label = format!("{object_name}.ExportAsFixedFormat {label}");
            coerce_u32_arg(value, &label)?;
        }
    }
    if let Some(value) = args.get(7) {
        let label = format!("{object_name}.ExportAsFixedFormat OpenAfterPublish");
        coerce_optional_bool_arg(value, false, &label)?;
    }
    Ok(())
}

fn validate_print_preview_args(args: &[OmValue], object_name: &str) -> OmResult<()> {
    if args.len() > 1 {
        return Err(OmError::invalid_argument(format!(
            "{object_name}.PrintPreview accepts at most an EnableChanges argument"
        )));
    }
    if let Some(value) = args.first() {
        let label = format!("{object_name}.PrintPreview EnableChanges");
        coerce_optional_bool_arg(value, true, &label)?;
    }
    Ok(())
}

fn validate_print_out_args(args: &[OmValue], object_name: &str) -> OmResult<()> {
    if args.len() > 9 {
        return Err(OmError::invalid_argument(format!(
            "{object_name}.PrintOut accepts at most From, To, Copies, Preview, ActivePrinter, PrintToFile, Collate, PrToFileName, and IgnorePrintAreas arguments"
        )));
    }
    for (index, label) in ["From", "To", "Copies"].into_iter().enumerate() {
        if let Some(value) = args.get(index) {
            if om_value_is_omitted(value) {
                continue;
            }
            let label = format!("{object_name}.PrintOut {label}");
            coerce_u32_arg(value, &label)?;
        }
    }
    if let Some(value) = args.get(3) {
        let label = format!("{object_name}.PrintOut Preview");
        coerce_optional_bool_arg(value, false, &label)?;
    }
    if let Some(value) = args.get(4)
        && !om_value_is_omitted(value)
        && !matches!(value, OmValue::Text(_))
    {
        return Err(OmError::type_mismatch(format!(
            "{object_name}.PrintOut ActivePrinter must be text when provided"
        )));
    }
    if let Some(value) = args.get(5) {
        let label = format!("{object_name}.PrintOut PrintToFile");
        coerce_optional_bool_arg(value, false, &label)?;
    }
    if let Some(value) = args.get(6) {
        let label = format!("{object_name}.PrintOut Collate");
        coerce_optional_bool_arg(value, false, &label)?;
    }
    if let Some(value) = args.get(7)
        && !om_value_is_omitted(value)
        && !matches!(value, OmValue::Text(_))
    {
        return Err(OmError::type_mismatch(format!(
            "{object_name}.PrintOut PrToFileName must be text when provided"
        )));
    }
    if let Some(value) = args.get(8) {
        let label = format!("{object_name}.PrintOut IgnorePrintAreas");
        coerce_optional_bool_arg(value, false, &label)?;
    }
    Ok(())
}

fn sheet_visibility_to_excel_value(visibility: SheetVisibility) -> i32 {
    match visibility {
        SheetVisibility::Visible => XL_SHEET_VISIBLE,
        SheetVisibility::Hidden => XL_SHEET_HIDDEN,
        SheetVisibility::VeryHidden => XL_SHEET_VERY_HIDDEN,
    }
}

fn coerce_sheet_visibility(value: OmValue) -> OmResult<SheetVisibility> {
    match value {
        OmValue::Bool(true) => Ok(SheetVisibility::Visible),
        OmValue::Bool(false) => Ok(SheetVisibility::Hidden),
        OmValue::Number(number) => {
            if !number.is_finite()
                || number.fract() != 0.0
                || number < i32::MIN as f64
                || number > i32::MAX as f64
            {
                return Err(OmError::invalid_argument(
                    "Worksheet.Visible expects an integral XlSheetVisibility value",
                ));
            }
            match number as i32 {
                XL_SHEET_VISIBLE => Ok(SheetVisibility::Visible),
                XL_SHEET_HIDDEN => Ok(SheetVisibility::Hidden),
                XL_SHEET_VERY_HIDDEN => Ok(SheetVisibility::VeryHidden),
                _ => Err(OmError::invalid_argument(
                    "Worksheet.Visible supports xlSheetVisible, xlSheetHidden, and xlSheetVeryHidden",
                )),
            }
        }
        _ => Err(OmError::type_mismatch(
            "Worksheet.Visible expects a boolean or XlSheetVisibility numeric value",
        )),
    }
}

fn coerce_cut_copy_mode(value: OmValue) -> OmResult<Option<i32>> {
    match value {
        OmValue::Bool(false) => Ok(None),
        OmValue::Bool(true) => Err(OmError::invalid_argument(
            "Application.CutCopyMode expects false, xlCopy, or xlCut",
        )),
        OmValue::Number(number) => {
            if !number.is_finite()
                || number.fract() != 0.0
                || number < i32::MIN as f64
                || number > i32::MAX as f64
            {
                return Err(OmError::invalid_argument(
                    "Application.CutCopyMode expects an integral XlCutCopyMode value",
                ));
            }
            match number as i32 {
                XL_COPY => Ok(Some(XL_COPY)),
                XL_CUT => Ok(Some(XL_CUT)),
                _ => Err(OmError::invalid_argument(
                    "Application.CutCopyMode supports xlCopy and xlCut numeric values",
                )),
            }
        }
        _ => Err(OmError::type_mismatch(
            "Application.CutCopyMode expects false or an XlCutCopyMode numeric value",
        )),
    }
}

fn format_find_number(number: f64) -> String {
    if number.is_finite()
        && number.fract() == 0.0
        && number >= i64::MIN as f64
        && number <= i64::MAX as f64
    {
        (number as i64).to_string()
    } else {
        number.to_string()
    }
}

fn find_cell_value_text(value: &CellValue) -> String {
    match value {
        CellValue::Blank => String::new(),
        CellValue::Bool(true) => "TRUE".to_string(),
        CellValue::Bool(false) => "FALSE".to_string(),
        CellValue::Number(number) => format_find_number(*number),
        CellValue::Text(text) => text.clone(),
        CellValue::Error(error) => formula_cell_error_text(error).to_string(),
        CellValue::IsoDateTime(value) => value.as_str().to_string(),
        CellValue::RichText(value) => value.as_str().to_string(),
    }
}

fn file_format_to_excel_value(format: FileFormat) -> i32 {
    match format {
        FileFormat::Xlsx => XL_OPEN_XML_WORKBOOK,
        FileFormat::Xlsm => XL_OPEN_XML_WORKBOOK_MACRO_ENABLED,
        FileFormat::Xltx => XL_OPEN_XML_TEMPLATE,
        FileFormat::Xltm => XL_OPEN_XML_TEMPLATE_MACRO_ENABLED,
        FileFormat::StrictXlsx => XL_OPEN_XML_STRICT_WORKBOOK,
    }
}

fn file_format_from_path(path: &Path, current_format: FileFormat) -> Option<FileFormat> {
    match path
        .extension()
        .and_then(|value| value.to_str())
        .map(|value| value.to_ascii_lowercase())
        .as_deref()
    {
        Some("xlsx") if current_format == FileFormat::StrictXlsx => Some(FileFormat::StrictXlsx),
        Some("xlsx") => Some(FileFormat::Xlsx),
        Some("xlsm") => Some(FileFormat::Xlsm),
        Some("xltx") => Some(FileFormat::Xltx),
        Some("xltm") => Some(FileFormat::Xltm),
        _ => None,
    }
}

fn workbook_main_content_type(format: FileFormat) -> OmResult<&'static str> {
    match format {
        FileFormat::Xlsx => Ok(WORKBOOK_XLSX_CONTENT_TYPE),
        FileFormat::Xlsm => Ok(WORKBOOK_XLSM_CONTENT_TYPE),
        FileFormat::Xltx => Ok(WORKBOOK_XLTX_CONTENT_TYPE),
        FileFormat::Xltm => Ok(WORKBOOK_XLTM_CONTENT_TYPE),
        FileFormat::StrictXlsx => Err(OmError::unsupported(
            "strict OOXML workbook save conversion is not implemented",
        )),
    }
}

fn format_allows_vba_project(format: FileFormat) -> bool {
    matches!(format, FileFormat::Xlsm | FileFormat::Xltm)
}

fn retag_loaded_workbook_format(
    loaded: &LoadedXlsxWorkbook,
    format: FileFormat,
) -> OmResult<LoadedXlsxWorkbook> {
    if format == loaded.detected_format && loaded.state.model().format == format {
        return Ok(loaded.clone());
    }
    let source_is_strict = loaded.detected_format == FileFormat::StrictXlsx
        || loaded.state.model().format == FileFormat::StrictXlsx;
    if source_is_strict != (format == FileFormat::StrictXlsx) {
        return Err(OmError::unsupported(
            "Strict and Transitional OOXML conversion is not implemented",
        ));
    }
    let source_is_macro_enabled = format_allows_vba_project(loaded.detected_format)
        || format_allows_vba_project(loaded.state.model().format);
    if source_is_macro_enabled
        && !format_allows_vba_project(format)
        && loaded.has_source_or_current_active_content_artifacts()?
    {
        return Err(OmError::active_content_conversion_unsupported(
            "macro-enabled workbook conversion to a non-macro format requires an explicit active-content policy",
        ));
    }
    let content_type = workbook_main_content_type(format)?;
    let workbook_part_name = loaded
        .support_parts
        .workbook_part_uri
        .as_deref()
        .unwrap_or(WORKBOOK_PART_NAME);

    let mut retagged = loaded.clone();
    let content_types_xml = retagged
        .package
        .part(CONTENT_TYPES_PART_NAME)
        .ok_or_else(|| {
            OmError::new(
                OmErrorCode::Parse,
                format!("workbook package is missing {CONTENT_TYPES_PART_NAME}"),
            )
        })?
        .bytes
        .clone();
    let content_types_xml = set_content_type_override(
        content_types_xml.as_slice(),
        workbook_part_name,
        content_type,
    )?;
    retagged
        .package
        .replace_part_bytes(CONTENT_TYPES_PART_NAME, content_types_xml)?;
    retagged.package =
        retag_package_part_content_type(retagged.package, workbook_part_name, content_type)?;
    retagged.support_parts.content_types_source_bytes = None;
    retagged.support_parts.content_types_summary = None;
    retagged.detected_format = format;
    retagged.state.set_format(format);
    Ok(retagged)
}

fn retag_package_part_content_type(
    package: OpcPackage,
    part_name: &str,
    content_type: &str,
) -> OmResult<OpcPackage> {
    let normalized_part_name = part_name.trim_start_matches('/');
    let mut parts = package.parts().to_vec();
    for part in &mut parts {
        if part.name == normalized_part_name {
            part.content_type = Some(content_type.to_string());
        }
    }
    OpcPackage::try_new(parts)
}

fn runtime_xml_error(error: impl std::fmt::Display) -> OmError {
    OmError::new(OmErrorCode::Parse, error.to_string())
}

fn append_empty_xml_child_before_container_end(
    xml: &[u8],
    container_name: &[u8],
    child: BytesStart<'static>,
) -> OmResult<Vec<u8>> {
    let mut reader = Reader::from_reader(Cursor::new(xml));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();
    let mut container_seen = false;
    let qualify_child = |container_qualified_name: &[u8]| -> OmResult<BytesStart<'static>> {
        let child_name = child.name();
        let local_name = String::from_utf8_lossy(xml_local_name(child_name.as_ref())).into_owned();
        let qualified_name = if let Some(separator) = container_qualified_name
            .iter()
            .position(|byte| *byte == b':')
        {
            format!(
                "{}:{local_name}",
                String::from_utf8_lossy(&container_qualified_name[..separator])
            )
        } else {
            local_name
        };
        let mut qualified = BytesStart::new(qualified_name);
        for attr in child.attributes().with_checks(false) {
            let attr = attr.map_err(runtime_xml_error)?;
            let key = attr.key.as_ref().to_vec();
            let value = attr.value.into_owned();
            qualified.push_attribute((key.as_slice(), value.as_slice()));
        }
        Ok(qualified)
    };

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element))
                if xml_local_name(element.name().as_ref()) == container_name =>
            {
                container_seen = true;
                writer
                    .write_event(Event::Start(element.into_owned()))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::Empty(element))
                if xml_local_name(element.name().as_ref()) == container_name =>
            {
                container_seen = true;
                let container_qualified_name = element.name().as_ref().to_vec();
                let qualified_name = String::from_utf8_lossy(element.name().as_ref()).into_owned();
                writer
                    .write_event(Event::Start(element.into_owned()))
                    .map_err(runtime_xml_error)?;
                writer
                    .write_event(Event::Empty(qualify_child(&container_qualified_name)?))
                    .map_err(runtime_xml_error)?;
                writer
                    .write_event(Event::End(BytesEnd::new(qualified_name)))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::End(element))
                if xml_local_name(element.name().as_ref()) == container_name =>
            {
                if !container_seen {
                    return Err(OmError::new(
                        OmErrorCode::Parse,
                        format!(
                            "XML container {} was not found",
                            String::from_utf8_lossy(container_name)
                        ),
                    ));
                }
                writer
                    .write_event(Event::Empty(qualify_child(element.name().as_ref())?))
                    .map_err(runtime_xml_error)?;
                writer
                    .write_event(Event::End(element.into_owned()))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::Eof) => break,
            Ok(event) => writer
                .write_event(event.into_owned())
                .map_err(runtime_xml_error)?,
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }

    if !container_seen {
        return Err(OmError::new(
            OmErrorCode::Parse,
            format!(
                "XML container {} was not found",
                String::from_utf8_lossy(container_name)
            ),
        ));
    }

    Ok(writer.into_inner().into_inner())
}

struct MaterializedChartSupportRelationships {
    relationship_bytes: Vec<u8>,
    relationships: Vec<ChartSupportRelationshipBinding>,
    part_bytes: BTreeMap<String, Vec<u8>>,
    content_types_dirty: bool,
}

fn materialize_chart_support_relationships(
    package: &mut OpcPackage,
    chart_part_uri: &str,
    mut relationship_bytes: Vec<u8>,
    mut content_types_xml: Vec<u8>,
    used_part_names: &mut BTreeSet<String>,
    sources: &[RuntimeChartSupportPartSource],
) -> OmResult<(MaterializedChartSupportRelationships, Vec<u8>)> {
    let mut used_relationship_ids =
        parse_pending_package_relationships(relationship_bytes.as_slice(), chart_part_uri)?
            .into_iter()
            .map(|relationship| relationship.relationship_id)
            .collect::<BTreeSet<_>>();
    let mut relationships = Vec::with_capacity(sources.len());
    let mut part_bytes = BTreeMap::new();
    let mut content_types_dirty = false;

    for source in sources {
        if !used_relationship_ids.insert(source.relationship_id.clone()) {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!(
                    "chart relationship id is duplicated while copying support parts: {}",
                    source.relationship_id
                ),
            ));
        }
        let external = source
            .target_mode
            .as_deref()
            .is_some_and(|target_mode| target_mode.eq_ignore_ascii_case("External"));
        let (relationship_target, materialized_target) = match (&source.part, external) {
            (None, true) => (source.target.clone(), source.target.clone()),
            (Some(_), true) => {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    "external chart support relationship unexpectedly owns a package part",
                ));
            }
            (None, false) => {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!("chart support part is missing: {}", source.target),
                ));
            }
            (Some(part), false) => {
                let file_name = source
                    .target
                    .rsplit('/')
                    .next()
                    .unwrap_or(source.target.as_str());
                let target_part_uri = if source.relationship_type
                    == CHART_COLOR_STYLE_RELATIONSHIP_TYPE
                    || file_name.starts_with("colors")
                {
                    next_available_sequential_part_uri(used_part_names, "xl/charts/colors", ".xml")
                } else {
                    next_available_sequential_part_uri(used_part_names, "xl/charts/style", ".xml")
                };
                package.add_part(OpcPart {
                    name: target_part_uri.clone(),
                    content_type: part.content_type.clone(),
                    compression: part.compression,
                    bytes: part.bytes.clone(),
                })?;
                if let Some(content_type) = part.content_type.as_deref() {
                    content_types_xml = append_content_type_override_if_missing(
                        content_types_xml.as_slice(),
                        target_part_uri.as_str(),
                        content_type,
                    )?;
                    content_types_dirty = true;
                }
                part_bytes.insert(target_part_uri.clone(), part.bytes.clone());
                (
                    relative_relationship_target(chart_part_uri, &target_part_uri),
                    target_part_uri,
                )
            }
        };

        let mut relationship = BytesStart::new("Relationship");
        relationship.push_attribute(("Id", source.relationship_id.as_str()));
        relationship.push_attribute(("Type", source.relationship_type.as_str()));
        relationship.push_attribute(("Target", relationship_target.as_str()));
        if let Some(target_mode) = source.target_mode.as_deref() {
            relationship.push_attribute(("TargetMode", target_mode));
        }
        relationship_bytes = append_empty_xml_child_before_container_end(
            relationship_bytes.as_slice(),
            b"Relationships",
            relationship,
        )?;
        relationships.push(ChartSupportRelationshipBinding {
            relationship_id: source.relationship_id.clone(),
            relationship_type: source.relationship_type.clone(),
            target: materialized_target,
            target_mode: source.target_mode.clone(),
        });
    }

    Ok((
        MaterializedChartSupportRelationships {
            relationship_bytes,
            relationships,
            part_bytes,
            content_types_dirty,
        },
        content_types_xml,
    ))
}

fn pending_package_relationship_is_external(relationship: &PendingPackageRelationship) -> bool {
    relationship
        .target_mode
        .as_deref()
        .is_some_and(|target_mode| target_mode.eq_ignore_ascii_case("External"))
}

fn validate_pending_runtime_relationship(
    relationship: &PendingPackageRelationship,
) -> OmResult<()> {
    if relationship.relationship_id.trim().is_empty()
        || relationship.relationship_type.trim().is_empty()
        || relationship.target.trim().is_empty()
    {
        return Err(OmError::new(
            OmErrorCode::InvalidState,
            "opaque package relationship requires an id, type, and target",
        ));
    }
    if relationship.target_mode.as_deref().is_some_and(|mode| {
        !mode.eq_ignore_ascii_case("External") && !mode.eq_ignore_ascii_case("Internal")
    }) {
        return Err(OmError::new(
            OmErrorCode::InvalidState,
            format!(
                "opaque package relationship {} has unsupported TargetMode",
                relationship.relationship_id
            ),
        ));
    }
    Ok(())
}

fn collect_pending_package_part_graph(
    package: &OpcPackage,
    source_part_uri: &str,
    parts: &mut BTreeMap<String, PendingPackagePart>,
) -> OmResult<()> {
    if parts.contains_key(source_part_uri) {
        return Ok(());
    }
    let source_part = package.part(source_part_uri).ok_or_else(|| {
        OmError::new(
            OmErrorCode::InvalidState,
            format!("opaque relationship target part is missing: {source_part_uri}"),
        )
    })?;
    let relationships_part_uri = worksheet_relationships_part_uri_for(source_part_uri);
    let relationships_part = package.part(&relationships_part_uri);
    let relationships = relationships_part
        .map(|part| parse_pending_package_relationships(part.bytes.as_slice(), source_part_uri))
        .transpose()?
        .unwrap_or_default();
    parts.insert(
        source_part_uri.to_string(),
        PendingPackagePart {
            source_part_uri: source_part_uri.to_string(),
            bytes: source_part.bytes.clone(),
            content_type: source_part.content_type.clone(),
            compression: source_part.compression,
            relationships_part_source_bytes: relationships_part.map(|part| part.bytes.clone()),
            relationships_part_compression: relationships_part.map(|part| part.compression),
            relationships: relationships.clone(),
        },
    );
    for relationship in relationships {
        if !pending_package_relationship_is_external(&relationship) {
            collect_pending_package_part_graph(package, &relationship.target, parts)?;
        }
    }
    Ok(())
}

fn exclusively_owned_package_graph_part_uris(
    package: &OpcPackage,
    removed_owner_part_uris: &BTreeSet<String>,
    part_graphs: &[&BTreeMap<String, PendingPackagePart>],
) -> OmResult<BTreeSet<String>> {
    let mut candidate_parts = BTreeMap::<String, &PendingPackagePart>::new();
    for graph in part_graphs {
        for (part_uri, part) in *graph {
            candidate_parts.entry(part_uri.clone()).or_insert(part);
        }
    }
    if candidate_parts.is_empty() {
        return Ok(BTreeSet::new());
    }
    let candidate_part_uris = candidate_parts.keys().cloned().collect::<BTreeSet<_>>();
    let mut shared_roots = BTreeSet::new();

    for relationships_part in package
        .parts()
        .iter()
        .filter(|part| part.name.ends_with(".rels"))
    {
        let owner_part_uri = if relationships_part.name == "_rels/.rels" {
            String::new()
        } else if let Some((parent, relationships_file_name)) =
            relationships_part.name.rsplit_once("/_rels/")
            && let Some(file_name) = relationships_file_name.strip_suffix(".rels")
        {
            format!("{parent}/{file_name}")
        } else {
            continue;
        };
        if removed_owner_part_uris.contains(&owner_part_uri)
            || candidate_part_uris.contains(&owner_part_uri)
        {
            continue;
        }
        for relationship in parse_pending_package_relationships(
            relationships_part.bytes.as_slice(),
            owner_part_uri.as_str(),
        )? {
            if !pending_package_relationship_is_external(&relationship)
                && candidate_part_uris.contains(&relationship.target)
            {
                shared_roots.insert(relationship.target);
            }
        }
    }

    let mut preserved_part_uris = BTreeSet::new();
    let mut pending = shared_roots.into_iter().collect::<Vec<_>>();
    while let Some(part_uri) = pending.pop() {
        if !preserved_part_uris.insert(part_uri.clone()) {
            continue;
        }
        let Some(part) = candidate_parts.get(&part_uri) else {
            continue;
        };
        for relationship in &part.relationships {
            if !pending_package_relationship_is_external(relationship)
                && candidate_part_uris.contains(&relationship.target)
            {
                pending.push(relationship.target.clone());
            }
        }
    }

    Ok(candidate_part_uris
        .difference(&preserved_part_uris)
        .cloned()
        .collect())
}

fn parse_pending_package_relationships(
    relationships_xml: &[u8],
    source_part_uri: &str,
) -> OmResult<Vec<PendingPackageRelationship>> {
    let mut reader = Reader::from_reader(Cursor::new(relationships_xml));
    reader.config_mut().trim_text(true);
    let mut buffer = Vec::new();
    let mut relationships = Vec::new();
    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element)) | Ok(Event::Empty(element))
                if xml_local_name(element.name().as_ref()) == b"Relationship" =>
            {
                let mut relationship_id = None;
                let mut relationship_type = None;
                let mut target = None;
                let mut target_mode = None;
                for attr in element.attributes() {
                    let attr = attr.map_err(runtime_xml_error)?;
                    let value = attr
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(runtime_xml_error)?
                        .into_owned();
                    match attr.key.as_ref() {
                        b"Id" => relationship_id = Some(value),
                        b"Type" => relationship_type = Some(value),
                        b"Target" => target = Some(value),
                        b"TargetMode" => target_mode = Some(value),
                        _ => {}
                    }
                }
                let relationship_id = relationship_id.ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::InvalidState,
                        format!(
                            "relationship in {} has no Id",
                            worksheet_relationships_part_uri_for(source_part_uri)
                        ),
                    )
                })?;
                let relationship_type = relationship_type.ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::InvalidState,
                        format!("relationship {relationship_id} has no Type"),
                    )
                })?;
                let target = target.ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::InvalidState,
                        format!("relationship {relationship_id} has no Target"),
                    )
                })?;
                let external = target_mode
                    .as_deref()
                    .is_some_and(|mode| mode.eq_ignore_ascii_case("External"));
                let target = if external {
                    target
                } else {
                    normalize_pending_package_target(&target, source_part_uri).ok_or_else(|| {
                        OmError::new(
                            OmErrorCode::InvalidState,
                            format!(
                                "relationship {relationship_id} has an invalid internal Target"
                            ),
                        )
                    })?
                };
                relationships.push(PendingPackageRelationship {
                    relationship_id,
                    relationship_type,
                    target,
                    target_mode,
                });
                validate_pending_runtime_relationship(
                    relationships.last().expect("relationship pushed above"),
                )?;
            }
            Ok(Event::Eof) => break,
            Ok(_) => {}
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }
    Ok(relationships)
}

fn normalize_pending_package_target(target: &str, source_part_uri: &str) -> Option<String> {
    let mut segments = if target.starts_with('/') {
        Vec::new()
    } else {
        source_part_uri
            .rsplit_once('/')
            .map_or("", |(parent, _)| parent)
            .split('/')
            .filter(|segment| !segment.is_empty())
            .map(str::to_string)
            .collect::<Vec<_>>()
    };
    for segment in target.split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                segments.pop();
            }
            _ => segments.push(segment.to_string()),
        }
    }
    (!segments.is_empty()).then(|| segments.join("/"))
}

fn worksheet_relationships_part_uri_for(worksheet_part_uri: &str) -> String {
    if let Some((prefix, file_name)) = worksheet_part_uri.rsplit_once('/') {
        format!("{prefix}/_rels/{file_name}.rels")
    } else {
        format!("_rels/{worksheet_part_uri}.rels")
    }
}

fn next_available_sequential_part_uri(
    used_part_names: &mut BTreeSet<String>,
    prefix: &str,
    suffix: &str,
) -> String {
    let mut index = 1usize;
    loop {
        let candidate = format!("{prefix}{index}{suffix}");
        if used_part_names.insert(candidate.clone()) {
            return candidate;
        }
        index += 1;
    }
}

fn unique_worksheet_name_with_prefix(worksheets: &[WorksheetModel], prefix: &str) -> String {
    (1..)
        .find_map(|index| {
            let candidate = format!("{prefix}{index}");
            (!worksheets
                .iter()
                .any(|worksheet| worksheet.name.eq_ignore_ascii_case(candidate.as_str())))
            .then_some(candidate)
        })
        .expect("worksheet name index")
}

fn relative_relationship_target(worksheet_part_uri: &str, target_part_uri: &str) -> String {
    let Some((parent, _)) = worksheet_part_uri.rsplit_once('/') else {
        return target_part_uri.to_string();
    };
    let base_segments = parent
        .split('/')
        .filter(|segment| !segment.is_empty())
        .collect::<Vec<_>>();
    let target_segments = target_part_uri
        .split('/')
        .filter(|segment| !segment.is_empty())
        .collect::<Vec<_>>();
    let shared_prefix_len = base_segments
        .iter()
        .zip(target_segments.iter())
        .take_while(|(lhs, rhs)| lhs == rhs)
        .count();
    let mut relative_segments = vec![".."; base_segments.len().saturating_sub(shared_prefix_len)];
    relative_segments.extend_from_slice(&target_segments[shared_prefix_len..]);
    if relative_segments.is_empty() {
        target_part_uri.to_string()
    } else {
        relative_segments.join("/")
    }
}

fn rewrite_relationship_targets(
    rels_xml: &[u8],
    rewritten_targets: &BTreeMap<String, String>,
    worksheet_part_uri: &str,
) -> OmResult<Vec<u8>> {
    let mut reader = Reader::from_reader(Cursor::new(rels_xml));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element))
                if xml_local_name(element.name().as_ref()) == b"Relationship" =>
            {
                writer
                    .write_event(Event::Start(rewrite_relationship_target(
                        &element,
                        reader.decoder(),
                        rewritten_targets,
                        worksheet_part_uri,
                    )?))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::Empty(element))
                if xml_local_name(element.name().as_ref()) == b"Relationship" =>
            {
                writer
                    .write_event(Event::Empty(rewrite_relationship_target(
                        &element,
                        reader.decoder(),
                        rewritten_targets,
                        worksheet_part_uri,
                    )?))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::Eof) => {
                writer.write_event(Event::Eof).map_err(runtime_xml_error)?;
                break;
            }
            Ok(event) => writer
                .write_event(event.into_owned())
                .map_err(runtime_xml_error)?,
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }

    Ok(writer.into_inner().into_inner())
}

fn rewrite_relationship_target(
    element: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
    rewritten_targets: &BTreeMap<String, String>,
    worksheet_part_uri: &str,
) -> OmResult<BytesStart<'static>> {
    let mut relationship_id = None::<String>;
    for attr in element.attributes() {
        let attr = attr.map_err(runtime_xml_error)?;
        if attr.key.as_ref() == b"Id" {
            relationship_id = Some(
                attr.decode_and_unescape_value(decoder)
                    .map_err(runtime_xml_error)?
                    .into_owned(),
            );
            break;
        }
    }
    let Some(relationship_id) = relationship_id else {
        return Ok(element.to_owned());
    };
    let Some(target_part_uri) = rewritten_targets.get(&relationship_id) else {
        return Ok(element.to_owned());
    };
    let target = relative_relationship_target(worksheet_part_uri, target_part_uri);

    let qualified_name = String::from_utf8_lossy(element.name().as_ref()).into_owned();
    let mut rewritten = BytesStart::new(qualified_name);
    let mut saw_target = false;
    for attr in element.attributes() {
        let attr = attr.map_err(runtime_xml_error)?;
        let key = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
        let value = attr
            .decode_and_unescape_value(decoder)
            .map_err(runtime_xml_error)?
            .into_owned();
        let value = if attr.key.as_ref() == b"Target" {
            saw_target = true;
            target.as_str()
        } else {
            value.as_str()
        };
        rewritten.push_attribute((key.as_str(), value));
    }
    if !saw_target {
        rewritten.push_attribute(("Target", target.as_str()));
    }
    Ok(rewritten)
}

fn content_types_has_override(content_types_xml: &[u8], part_uri: &str) -> OmResult<bool> {
    let wanted_part_name = format!("/{}", part_uri.trim_start_matches('/'));
    let mut reader = Reader::from_reader(Cursor::new(content_types_xml));
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element)) | Ok(Event::Empty(element))
                if xml_local_name(element.name().as_ref()) == b"Override" =>
            {
                for attr in element.attributes() {
                    let attr = attr.map_err(runtime_xml_error)?;
                    if attr.key.as_ref() != b"PartName" {
                        continue;
                    }
                    let value = attr
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(runtime_xml_error)?
                        .into_owned();
                    if value == wanted_part_name {
                        return Ok(true);
                    }
                }
            }
            Ok(Event::Eof) => return Ok(false),
            Ok(_) => {}
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }
}

fn content_types_has_default(
    content_types_xml: &[u8],
    extension: &str,
    content_type: &str,
) -> OmResult<bool> {
    let mut reader = Reader::from_reader(Cursor::new(content_types_xml));
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element)) | Ok(Event::Empty(element))
                if xml_local_name(element.name().as_ref()) == b"Default" =>
            {
                let mut seen_extension = false;
                let mut seen_content_type = false;
                for attr in element.attributes() {
                    let attr = attr.map_err(runtime_xml_error)?;
                    let value = attr
                        .decode_and_unescape_value(reader.decoder())
                        .map_err(runtime_xml_error)?
                        .into_owned();
                    match attr.key.as_ref() {
                        b"Extension" if value == extension => seen_extension = true,
                        b"ContentType" if value == content_type => seen_content_type = true,
                        _ => {}
                    }
                }
                if seen_extension && seen_content_type {
                    return Ok(true);
                }
            }
            Ok(Event::Eof) => return Ok(false),
            Ok(_) => {}
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }
}

fn append_content_type_override_if_missing(
    content_types_xml: &[u8],
    part_uri: &str,
    content_type: &str,
) -> OmResult<Vec<u8>> {
    if content_types_has_override(content_types_xml, part_uri)? {
        return Ok(content_types_xml.to_vec());
    }
    append_empty_xml_child_before_container_end(content_types_xml, b"Types", {
        let mut element = BytesStart::new("Override");
        element.push_attribute((
            "PartName",
            format!("/{}", part_uri.trim_start_matches('/')).as_str(),
        ));
        element.push_attribute(("ContentType", content_type));
        element
    })
}

fn append_content_type_default_if_missing(
    content_types_xml: &[u8],
    extension: &str,
    content_type: &str,
) -> OmResult<Vec<u8>> {
    if content_types_has_default(content_types_xml, extension, content_type)? {
        return Ok(content_types_xml.to_vec());
    }
    append_empty_xml_child_before_container_end(content_types_xml, b"Types", {
        let mut element = BytesStart::new("Default");
        element.push_attribute(("Extension", extension));
        element.push_attribute(("ContentType", content_type));
        element
    })
}

fn set_content_type_override(
    content_types_xml: &[u8],
    part_uri: &str,
    content_type: &str,
) -> OmResult<Vec<u8>> {
    let wanted_part_name = format!("/{}", part_uri.trim_start_matches('/'));
    let mut reader = Reader::from_reader(Cursor::new(content_types_xml));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();
    let mut found = false;

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Empty(element))
                if xml_local_name(element.name().as_ref()) == b"Override"
                    && content_type_override_matches_part(
                        &element,
                        reader.decoder(),
                        wanted_part_name.as_str(),
                    )? =>
            {
                found = true;
                writer
                    .write_event(Event::Empty(rewrite_content_type_override_element(
                        &element,
                        reader.decoder(),
                        content_type,
                    )?))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::Start(element))
                if xml_local_name(element.name().as_ref()) == b"Override"
                    && content_type_override_matches_part(
                        &element,
                        reader.decoder(),
                        wanted_part_name.as_str(),
                    )? =>
            {
                found = true;
                writer
                    .write_event(Event::Start(rewrite_content_type_override_element(
                        &element,
                        reader.decoder(),
                        content_type,
                    )?))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::Eof) => break,
            Ok(event) => writer
                .write_event(event.into_owned())
                .map_err(runtime_xml_error)?,
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }

    let content_types_xml = writer.into_inner().into_inner();
    if found {
        Ok(content_types_xml)
    } else {
        append_content_type_override_if_missing(
            content_types_xml.as_slice(),
            part_uri,
            content_type,
        )
    }
}

fn content_type_override_matches_part(
    element: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
    part_name: &str,
) -> OmResult<bool> {
    for attr in element.attributes() {
        let attr = attr.map_err(runtime_xml_error)?;
        if attr.key.as_ref() != b"PartName" {
            continue;
        }
        let value = attr
            .decode_and_unescape_value(decoder)
            .map_err(runtime_xml_error)?
            .into_owned();
        return Ok(value == part_name);
    }
    Ok(false)
}

fn rewrite_content_type_override_element(
    element: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
    content_type: &str,
) -> OmResult<BytesStart<'static>> {
    let mut rewritten =
        BytesStart::new(String::from_utf8_lossy(element.name().as_ref()).into_owned());
    let mut saw_content_type = false;
    for attr in element.attributes() {
        let attr = attr.map_err(runtime_xml_error)?;
        let key = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
        let value = attr
            .decode_and_unescape_value(decoder)
            .map_err(runtime_xml_error)?
            .into_owned();
        if attr.key.as_ref() == b"ContentType" {
            saw_content_type = true;
            rewritten.push_attribute((key.as_str(), content_type));
        } else {
            rewritten.push_attribute((key.as_str(), value.as_str()));
        }
    }
    if !saw_content_type {
        rewritten.push_attribute(("ContentType", content_type));
    }
    Ok(rewritten)
}

fn insert_sheet_into_workbook_xml(
    workbook_xml: &[u8],
    insert_at: usize,
    worksheet_name: &str,
    sheet_id: SheetId,
    relationship_id: &str,
) -> OmResult<Vec<u8>> {
    let mut reader = Reader::from_reader(Cursor::new(workbook_xml));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();
    let mut sheets_seen = false;
    let mut inside_sheets = false;
    let mut sheets_depth = 0usize;
    let mut sheet_index = 0usize;
    let mut inserted = false;

    let mut inserted_sheet = BytesStart::new("sheet");
    inserted_sheet.push_attribute(("name", worksheet_name));
    inserted_sheet.push_attribute(("sheetId", sheet_id.0.to_string().as_str()));
    inserted_sheet.push_attribute(("r:id", relationship_id));

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element)) if xml_local_name(element.name().as_ref()) == b"sheets" => {
                sheets_seen = true;
                inside_sheets = true;
                sheets_depth = 1;
                writer
                    .write_event(Event::Start(element.into_owned()))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::Empty(element)) if xml_local_name(element.name().as_ref()) == b"sheets" => {
                sheets_seen = true;
                inserted = true;
                let qualified_name = String::from_utf8_lossy(element.name().as_ref()).into_owned();
                writer
                    .write_event(Event::Start(element.into_owned()))
                    .map_err(runtime_xml_error)?;
                writer
                    .write_event(Event::Empty(inserted_sheet.clone()))
                    .map_err(runtime_xml_error)?;
                writer
                    .write_event(Event::End(BytesEnd::new(qualified_name)))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::Start(element))
                if inside_sheets
                    && sheets_depth == 1
                    && xml_local_name(element.name().as_ref()) == b"sheet" =>
            {
                if !inserted && sheet_index == insert_at {
                    writer
                        .write_event(Event::Empty(inserted_sheet.clone()))
                        .map_err(runtime_xml_error)?;
                    inserted = true;
                }
                sheet_index += 1;
                sheets_depth += 1;
                writer
                    .write_event(Event::Start(element.into_owned()))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::Empty(element))
                if inside_sheets
                    && sheets_depth == 1
                    && xml_local_name(element.name().as_ref()) == b"sheet" =>
            {
                if !inserted && sheet_index == insert_at {
                    writer
                        .write_event(Event::Empty(inserted_sheet.clone()))
                        .map_err(runtime_xml_error)?;
                    inserted = true;
                }
                sheet_index += 1;
                writer
                    .write_event(Event::Empty(element.into_owned()))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::Start(element)) => {
                if inside_sheets {
                    sheets_depth += 1;
                }
                writer
                    .write_event(Event::Start(element.into_owned()))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::End(element)) if inside_sheets && sheets_depth == 1 => {
                if !inserted {
                    writer
                        .write_event(Event::Empty(inserted_sheet.clone()))
                        .map_err(runtime_xml_error)?;
                    inserted = true;
                }
                inside_sheets = false;
                sheets_depth = 0;
                writer
                    .write_event(Event::End(element.into_owned()))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::End(element)) => {
                if inside_sheets && sheets_depth > 0 {
                    sheets_depth -= 1;
                }
                writer
                    .write_event(Event::End(element.into_owned()))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::Eof) => break,
            Ok(event) => writer
                .write_event(event.into_owned())
                .map_err(runtime_xml_error)?,
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }

    if !sheets_seen {
        return Err(OmError::new(
            OmErrorCode::Parse,
            "workbook.xml does not contain a sheets container",
        ));
    }

    Ok(writer.into_inner().into_inner())
}

fn reorder_workbook_sheet_entries(
    workbook_xml: &[u8],
    worksheets: &[WorksheetModel],
) -> OmResult<Vec<u8>> {
    let mut reader = Reader::from_reader(Cursor::new(workbook_xml));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();
    let mut inside_sheets = false;
    let mut skip_sheet_depth = 0usize;
    let mut sheet_entries = Vec::<(SheetId, Option<String>, BytesStart<'static>)>::new();

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(_)) if skip_sheet_depth > 0 => {
                skip_sheet_depth += 1;
            }
            Ok(Event::End(_)) if skip_sheet_depth > 0 => {
                skip_sheet_depth -= 1;
            }
            Ok(Event::Start(element)) if xml_local_name(element.name().as_ref()) == b"sheets" => {
                inside_sheets = true;
                writer
                    .write_event(Event::Start(element.into_owned()))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::Empty(element)) if xml_local_name(element.name().as_ref()) == b"sheets" => {
                let qualified_name = String::from_utf8_lossy(element.name().as_ref()).into_owned();
                writer
                    .write_event(Event::Start(element.into_owned()))
                    .map_err(runtime_xml_error)?;
                for worksheet in worksheets {
                    let entry = sheet_entries
                        .iter()
                        .find(|(entry_sheet_id, entry_relationship_id, _)| {
                            *entry_sheet_id == worksheet.id
                                || entry_relationship_id.as_deref()
                                    == worksheet.relationship_id.as_deref()
                        })
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::Parse,
                                format!(
                                    "workbook.xml is missing a sheet entry for {}",
                                    worksheet.name
                                ),
                            )
                        })?;
                    writer
                        .write_event(Event::Empty(entry.2.clone()))
                        .map_err(runtime_xml_error)?;
                }
                writer
                    .write_event(Event::End(BytesEnd::new(qualified_name)))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::Empty(element))
                if inside_sheets && xml_local_name(element.name().as_ref()) == b"sheet" =>
            {
                sheet_entries.push(read_workbook_sheet_entry_identity(
                    &element,
                    reader.decoder(),
                )?);
            }
            Ok(Event::Start(element))
                if inside_sheets && xml_local_name(element.name().as_ref()) == b"sheet" =>
            {
                sheet_entries.push(read_workbook_sheet_entry_identity(
                    &element,
                    reader.decoder(),
                )?);
                skip_sheet_depth = 1;
            }
            Ok(Event::End(element))
                if inside_sheets && xml_local_name(element.name().as_ref()) == b"sheets" =>
            {
                for worksheet in worksheets {
                    let entry = sheet_entries
                        .iter()
                        .find(|(entry_sheet_id, entry_relationship_id, _)| {
                            *entry_sheet_id == worksheet.id
                                || entry_relationship_id.as_deref()
                                    == worksheet.relationship_id.as_deref()
                        })
                        .ok_or_else(|| {
                            OmError::new(
                                OmErrorCode::Parse,
                                format!(
                                    "workbook.xml is missing a sheet entry for {}",
                                    worksheet.name
                                ),
                            )
                        })?;
                    writer
                        .write_event(Event::Empty(entry.2.clone()))
                        .map_err(runtime_xml_error)?;
                }
                inside_sheets = false;
                writer
                    .write_event(Event::End(element.into_owned()))
                    .map_err(runtime_xml_error)?;
            }
            Ok(Event::Text(_)) | Ok(Event::CData(_)) | Ok(Event::Comment(_)) if inside_sheets => {}
            Ok(Event::Eof) => break,
            Ok(event) if skip_sheet_depth == 0 => writer
                .write_event(event.into_owned())
                .map_err(runtime_xml_error)?,
            Ok(_) => {}
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }

    Ok(writer.into_inner().into_inner())
}

fn read_workbook_sheet_entry_identity(
    element: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
) -> OmResult<(SheetId, Option<String>, BytesStart<'static>)> {
    let mut parsed_sheet_id = None::<SheetId>;
    let mut relationship_id = None::<String>;
    for attr in element.attributes() {
        let attr = attr.map_err(runtime_xml_error)?;
        let value = attr
            .decode_and_unescape_value(decoder)
            .map_err(runtime_xml_error)?
            .into_owned();
        match attr.key.as_ref() {
            b"sheetId" => {
                parsed_sheet_id = value.parse::<u64>().ok().map(SheetId);
            }
            b"r:id" => {
                relationship_id = Some(value);
            }
            _ => {}
        }
    }
    Ok((
        parsed_sheet_id.ok_or_else(|| {
            OmError::new(
                OmErrorCode::Parse,
                "workbook.xml sheet entry is missing a valid sheetId",
            )
        })?,
        relationship_id,
        element.to_owned(),
    ))
}

fn strip_workbook_sheet_entry(
    workbook_xml: &[u8],
    sheet_id: SheetId,
    relationship_id: Option<&str>,
) -> OmResult<Vec<u8>> {
    let mut reader = Reader::from_reader(Cursor::new(workbook_xml));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();
    let mut skip_depth = 0usize;

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(_)) if skip_depth > 0 => {
                skip_depth += 1;
            }
            Ok(Event::End(_)) if skip_depth > 0 => {
                skip_depth -= 1;
            }
            Ok(Event::Empty(element))
                if xml_local_name(element.name().as_ref()) == b"sheet"
                    && should_strip_workbook_sheet(
                        &element,
                        reader.decoder(),
                        sheet_id,
                        relationship_id,
                    )? => {}
            Ok(Event::Start(element))
                if xml_local_name(element.name().as_ref()) == b"sheet"
                    && should_strip_workbook_sheet(
                        &element,
                        reader.decoder(),
                        sheet_id,
                        relationship_id,
                    )? =>
            {
                skip_depth = 1;
            }
            Ok(Event::Eof) => break,
            Ok(event) if skip_depth == 0 => writer
                .write_event(event.into_owned())
                .map_err(runtime_xml_error)?,
            Ok(_) => {}
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }

    Ok(writer.into_inner().into_inner())
}

fn should_strip_workbook_sheet(
    element: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
    sheet_id: SheetId,
    relationship_id: Option<&str>,
) -> OmResult<bool> {
    let mut matches_sheet_id = false;
    let mut matches_relationship_id = false;
    for attr in element.attributes() {
        let attr = attr.map_err(runtime_xml_error)?;
        let value = attr
            .decode_and_unescape_value(decoder)
            .map_err(runtime_xml_error)?
            .into_owned();
        match attr.key.as_ref() {
            b"sheetId" => {
                matches_sheet_id = value.parse::<u64>().ok() == Some(sheet_id.0);
            }
            b"r:id" => {
                matches_relationship_id = relationship_id == Some(value.as_str());
            }
            _ => {}
        }
    }
    Ok(matches_sheet_id || matches_relationship_id)
}

fn strip_relationship_entries_by_id(
    rels_xml: &[u8],
    relationship_ids: &[String],
) -> OmResult<Vec<u8>> {
    let relationship_ids = relationship_ids
        .iter()
        .map(String::as_str)
        .collect::<BTreeSet<_>>();
    let mut reader = Reader::from_reader(Cursor::new(rels_xml));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();
    let mut skip_depth = 0usize;

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(_)) if skip_depth > 0 => {
                skip_depth += 1;
            }
            Ok(Event::End(_)) if skip_depth > 0 => {
                skip_depth -= 1;
            }
            Ok(Event::Empty(element))
                if xml_local_name(element.name().as_ref()) == b"Relationship"
                    && should_strip_relationship_entry(
                        &element,
                        reader.decoder(),
                        &relationship_ids,
                    )? => {}
            Ok(Event::Start(element))
                if xml_local_name(element.name().as_ref()) == b"Relationship"
                    && should_strip_relationship_entry(
                        &element,
                        reader.decoder(),
                        &relationship_ids,
                    )? =>
            {
                skip_depth = 1;
            }
            Ok(Event::Eof) => break,
            Ok(event) if skip_depth == 0 => writer
                .write_event(event.into_owned())
                .map_err(runtime_xml_error)?,
            Ok(_) => {}
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }

    Ok(writer.into_inner().into_inner())
}

fn strip_relationship_entries_by_type_or_target(
    rels_xml: &[u8],
    relationship_types: &[&str],
    relationship_targets: &[&str],
) -> OmResult<Vec<u8>> {
    let relationship_types = relationship_types.iter().copied().collect::<BTreeSet<_>>();
    let relationship_targets = relationship_targets
        .iter()
        .copied()
        .collect::<BTreeSet<_>>();
    let mut reader = Reader::from_reader(Cursor::new(rels_xml));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();
    let mut skip_depth = 0usize;

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(_)) if skip_depth > 0 => {
                skip_depth += 1;
            }
            Ok(Event::End(_)) if skip_depth > 0 => {
                skip_depth -= 1;
            }
            Ok(Event::Empty(element))
                if xml_local_name(element.name().as_ref()) == b"Relationship"
                    && should_strip_relationship_entry_by_type_or_target(
                        &element,
                        reader.decoder(),
                        &relationship_types,
                        &relationship_targets,
                    )? => {}
            Ok(Event::Start(element))
                if xml_local_name(element.name().as_ref()) == b"Relationship"
                    && should_strip_relationship_entry_by_type_or_target(
                        &element,
                        reader.decoder(),
                        &relationship_types,
                        &relationship_targets,
                    )? =>
            {
                skip_depth = 1;
            }
            Ok(Event::Eof) => break,
            Ok(event) if skip_depth == 0 => writer
                .write_event(event.into_owned())
                .map_err(runtime_xml_error)?,
            Ok(_) => {}
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }

    Ok(writer.into_inner().into_inner())
}

fn should_strip_relationship_entry(
    element: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
    relationship_ids: &BTreeSet<&str>,
) -> OmResult<bool> {
    for attr in element.attributes() {
        let attr = attr.map_err(runtime_xml_error)?;
        if attr.key.as_ref() != b"Id" {
            continue;
        }
        let value = attr
            .decode_and_unescape_value(decoder)
            .map_err(runtime_xml_error)?
            .into_owned();
        if relationship_ids.contains(value.as_str()) {
            return Ok(true);
        }
    }
    Ok(false)
}

fn should_strip_relationship_entry_by_type_or_target(
    element: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
    relationship_types: &BTreeSet<&str>,
    relationship_targets: &BTreeSet<&str>,
) -> OmResult<bool> {
    for attr in element.attributes() {
        let attr = attr.map_err(runtime_xml_error)?;
        let value = attr
            .decode_and_unescape_value(decoder)
            .map_err(runtime_xml_error)?
            .into_owned();
        match attr.key.as_ref() {
            b"Type" if relationship_types.contains(value.as_str()) => return Ok(true),
            b"Target" => {
                if relationship_targets.contains(value.trim_start_matches('/'))
                    || relationship_targets.iter().any(|target| {
                        value.ends_with(target)
                            && value.len() > target.len()
                            && value.as_bytes()[value.len() - target.len() - 1] == b'/'
                    })
                {
                    return Ok(true);
                }
            }
            _ => {}
        }
    }
    Ok(false)
}

fn strip_content_type_overrides(
    content_types_xml: &[u8],
    part_names: &[String],
) -> OmResult<Vec<u8>> {
    let part_names = part_names
        .iter()
        .map(|part_name| format!("/{}", part_name.trim_start_matches('/')))
        .collect::<BTreeSet<_>>();
    let mut reader = Reader::from_reader(Cursor::new(content_types_xml));
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Cursor::new(Vec::new()));
    let mut buffer = Vec::new();
    let mut skip_depth = 0usize;

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(_)) if skip_depth > 0 => {
                skip_depth += 1;
            }
            Ok(Event::End(_)) if skip_depth > 0 => {
                skip_depth -= 1;
            }
            Ok(Event::Empty(element))
                if xml_local_name(element.name().as_ref()) == b"Override"
                    && should_strip_content_type_override(
                        &element,
                        reader.decoder(),
                        &part_names,
                    )? => {}
            Ok(Event::Start(element))
                if xml_local_name(element.name().as_ref()) == b"Override"
                    && should_strip_content_type_override(
                        &element,
                        reader.decoder(),
                        &part_names,
                    )? =>
            {
                skip_depth = 1;
            }
            Ok(Event::Eof) => break,
            Ok(event) if skip_depth == 0 => writer
                .write_event(event.into_owned())
                .map_err(runtime_xml_error)?,
            Ok(_) => {}
            Err(error) => return Err(runtime_xml_error(error)),
        }
        buffer.clear();
    }

    Ok(writer.into_inner().into_inner())
}

fn should_strip_content_type_override(
    element: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
    part_names: &BTreeSet<String>,
) -> OmResult<bool> {
    for attr in element.attributes() {
        let attr = attr.map_err(runtime_xml_error)?;
        if attr.key.as_ref() != b"PartName" {
            continue;
        }
        let value = attr
            .decode_and_unescape_value(decoder)
            .map_err(runtime_xml_error)?
            .into_owned();
        if part_names.contains(value.as_str()) {
            return Ok(true);
        }
    }
    Ok(false)
}

pub fn supports_format(format: FileFormat) -> bool {
    matches!(
        format,
        FileFormat::Xlsx | FileFormat::Xlsm | FileFormat::Xltx | FileFormat::Xltm
    )
}

fn blank_workbook_bytes() -> Vec<u8> {
    let package = OpcPackage::try_new(vec![
        OpcPart {
            name: CONTENT_TYPES_PART_NAME.to_string(),
            content_type: None,
            compression: CompressionMethod::Stored,
            bytes: br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#
                .to_vec(),
        },
        OpcPart {
            name: "_rels/.rels".to_string(),
            content_type: None,
            compression: CompressionMethod::Stored,
            bytes: br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#
                .to_vec(),
        },
        OpcPart {
            name: WORKBOOK_PART_NAME.to_string(),
            content_type: None,
            compression: CompressionMethod::Stored,
            bytes: br#"<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"#
                .to_vec(),
        },
        OpcPart {
            name: WORKBOOK_RELS_PART_NAME.to_string(),
            content_type: None,
            compression: CompressionMethod::Stored,
            bytes: br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#
                .to_vec(),
        },
        OpcPart {
            name: "xl/worksheets/sheet1.xml".to_string(),
            content_type: None,
            compression: CompressionMethod::Stored,
            bytes: blank_worksheet_xml_bytes(),
        },
    ])
    .expect("blank workbook OPC package should have valid part identities");

    package.to_bytes().expect("blank workbook package bytes")
}

fn blank_worksheet_xml_bytes() -> Vec<u8> {
    br#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData/>
</worksheet>"#
        .to_vec()
}

fn blank_dialogsheet_xml_bytes() -> Vec<u8> {
    br#"<?xml version="1.0" encoding="UTF-8"?>
<dialogsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#
        .to_vec()
}

fn chart_group_xml_name(chart_type: &ChartType) -> Option<&'static str> {
    match chart_type {
        ChartType::Area | ChartType::AreaStacked | ChartType::AreaStacked100 => Some("areaChart"),
        ChartType::Area3D | ChartType::Area3DStacked | ChartType::Area3DStacked100 => {
            Some("area3DChart")
        }
        ChartType::Bar
        | ChartType::BarStacked
        | ChartType::BarStacked100
        | ChartType::Column
        | ChartType::ColumnStacked
        | ChartType::ColumnStacked100 => Some("barChart"),
        ChartType::Bar3DClustered
        | ChartType::Bar3DStacked
        | ChartType::Bar3DStacked100
        | ChartType::Column3D
        | ChartType::Column3DClustered
        | ChartType::Column3DStacked
        | ChartType::Column3DStacked100
        | ChartType::CylinderColumn
        | ChartType::CylinderColumnClustered
        | ChartType::CylinderColumnStacked
        | ChartType::CylinderColumnStacked100
        | ChartType::CylinderBarClustered
        | ChartType::CylinderBarStacked
        | ChartType::CylinderBarStacked100
        | ChartType::ConeColumn
        | ChartType::ConeColumnClustered
        | ChartType::ConeColumnStacked
        | ChartType::ConeColumnStacked100
        | ChartType::ConeBarClustered
        | ChartType::ConeBarStacked
        | ChartType::ConeBarStacked100
        | ChartType::PyramidColumn
        | ChartType::PyramidColumnClustered
        | ChartType::PyramidColumnStacked
        | ChartType::PyramidColumnStacked100
        | ChartType::PyramidBarClustered
        | ChartType::PyramidBarStacked
        | ChartType::PyramidBarStacked100 => Some("bar3DChart"),
        ChartType::Line
        | ChartType::LineMarkers
        | ChartType::LineMarkersStacked
        | ChartType::LineMarkersStacked100
        | ChartType::LineStacked
        | ChartType::LineStacked100 => Some("lineChart"),
        ChartType::Line3D => Some("line3DChart"),
        ChartType::Scatter
        | ChartType::ScatterLines
        | ChartType::ScatterLinesNoMarkers
        | ChartType::ScatterSmooth
        | ChartType::ScatterSmoothNoMarkers => Some("scatterChart"),
        ChartType::Bubble | ChartType::Bubble3DEffect => Some("bubbleChart"),
        ChartType::Doughnut | ChartType::DoughnutExploded => Some("doughnutChart"),
        ChartType::Pie | ChartType::PieExploded => Some("pieChart"),
        ChartType::Pie3D | ChartType::Pie3DExploded => Some("pie3DChart"),
        ChartType::PieOfPie | ChartType::BarOfPie => Some("ofPieChart"),
        ChartType::Radar | ChartType::RadarMarkers | ChartType::RadarFilled => Some("radarChart"),
        ChartType::StockHLC
        | ChartType::StockOHLC
        | ChartType::StockVHLC
        | ChartType::StockVOHLC => Some("stockChart"),
        ChartType::Surface | ChartType::SurfaceWireframe => Some("surface3DChart"),
        ChartType::SurfaceTopView | ChartType::SurfaceTopViewWireframe => Some("surfaceChart"),
        ChartType::Unknown | ChartType::Unsupported(_) => None,
    }
}

fn chart_filtered_series_wrapper_name(chart_type: &ChartType) -> Option<&'static str> {
    match chart_type {
        ChartType::Area
        | ChartType::Area3D
        | ChartType::AreaStacked
        | ChartType::Area3DStacked
        | ChartType::AreaStacked100
        | ChartType::Area3DStacked100 => Some("filteredAreaSeries"),
        ChartType::Bar
        | ChartType::Bar3DClustered
        | ChartType::BarStacked
        | ChartType::Bar3DStacked
        | ChartType::BarStacked100
        | ChartType::Bar3DStacked100
        | ChartType::Column
        | ChartType::Column3D
        | ChartType::Column3DClustered
        | ChartType::ColumnStacked
        | ChartType::Column3DStacked
        | ChartType::ColumnStacked100
        | ChartType::Column3DStacked100
        | ChartType::CylinderColumn
        | ChartType::CylinderColumnClustered
        | ChartType::CylinderColumnStacked
        | ChartType::CylinderColumnStacked100
        | ChartType::CylinderBarClustered
        | ChartType::CylinderBarStacked
        | ChartType::CylinderBarStacked100
        | ChartType::ConeColumn
        | ChartType::ConeColumnClustered
        | ChartType::ConeColumnStacked
        | ChartType::ConeColumnStacked100
        | ChartType::ConeBarClustered
        | ChartType::ConeBarStacked
        | ChartType::ConeBarStacked100
        | ChartType::PyramidColumn
        | ChartType::PyramidColumnClustered
        | ChartType::PyramidColumnStacked
        | ChartType::PyramidColumnStacked100
        | ChartType::PyramidBarClustered
        | ChartType::PyramidBarStacked
        | ChartType::PyramidBarStacked100 => Some("filteredBarSeries"),
        ChartType::Line
        | ChartType::Line3D
        | ChartType::LineMarkers
        | ChartType::LineMarkersStacked
        | ChartType::LineMarkersStacked100
        | ChartType::LineStacked
        | ChartType::LineStacked100 => Some("filteredLineSeries"),
        ChartType::Scatter
        | ChartType::ScatterLines
        | ChartType::ScatterLinesNoMarkers
        | ChartType::ScatterSmooth
        | ChartType::ScatterSmoothNoMarkers => Some("filteredScatterSeries"),
        ChartType::Bubble | ChartType::Bubble3DEffect => Some("filteredBubbleSeries"),
        ChartType::Doughnut
        | ChartType::DoughnutExploded
        | ChartType::Pie
        | ChartType::Pie3D
        | ChartType::PieExploded
        | ChartType::Pie3DExploded
        | ChartType::PieOfPie
        | ChartType::BarOfPie => Some("filteredPieSeries"),
        ChartType::Radar | ChartType::RadarMarkers | ChartType::RadarFilled => {
            Some("filteredRadarSeries")
        }
        ChartType::Surface
        | ChartType::SurfaceWireframe
        | ChartType::SurfaceTopView
        | ChartType::SurfaceTopViewWireframe => Some("filteredSurfaceSeries"),
        ChartType::StockHLC
        | ChartType::StockOHLC
        | ChartType::StockVHLC
        | ChartType::StockVOHLC
        | ChartType::Unknown
        | ChartType::Unsupported(_) => None,
    }
}

fn chart_type_is_volume_stock(chart_type: &ChartType) -> bool {
    matches!(chart_type, ChartType::StockVHLC | ChartType::StockVOHLC)
}

fn volume_stock_series_count(chart_type: &ChartType) -> Option<usize> {
    match chart_type {
        ChartType::StockVHLC => Some(4),
        ChartType::StockVOHLC => Some(5),
        _ => None,
    }
}

fn chart_type_for_axis_group(chart: &ChartModel, axis_group: ChartAxisGroup) -> ChartType {
    match (&chart.chart_type, axis_group) {
        (ChartType::StockVHLC | ChartType::StockVOHLC, ChartAxisGroup::Primary) => {
            ChartType::Column
        }
        (ChartType::StockVHLC, ChartAxisGroup::Secondary) => ChartType::StockHLC,
        (ChartType::StockVOHLC, ChartAxisGroup::Secondary) => ChartType::StockOHLC,
        _ => chart.chart_type.clone(),
    }
}

fn chart_type_for_series(chart: &ChartModel, series: &SeriesModel) -> ChartType {
    if chart_group_overlay_is_stable(chart)
        && let Some(raw_index) = series.raw_index
        && let Some(group) = chart
            .groups
            .iter()
            .find(|group| group.series_raw_indices.contains(&raw_index))
    {
        return group.chart_type.clone();
    }
    chart_type_for_axis_group(chart, series.axis_group)
}

fn series_collection_indices(
    chart: &ChartModel,
    axis_group_filter: Option<ChartAxisGroup>,
    group_index_filter: Option<usize>,
    full: bool,
) -> Vec<usize> {
    let group_raw_indices = group_index_filter
        .and_then(|group_index| chart.groups.get(group_index))
        .map(|group| {
            group
                .series_raw_indices
                .iter()
                .copied()
                .collect::<BTreeSet<_>>()
        });
    let mut indices = chart
        .series
        .iter()
        .enumerate()
        .filter_map(|(series_index, series)| {
            ((full || !series.is_filtered)
                && group_raw_indices.as_ref().map_or_else(
                    || {
                        axis_group_filter
                            .map(|axis_group| series.axis_group == axis_group)
                            .unwrap_or(true)
                    },
                    |raw_indices| {
                        series
                            .raw_index
                            .is_some_and(|raw_index| raw_indices.contains(&raw_index))
                    },
                ))
            .then_some(series_index)
        })
        .collect::<Vec<_>>();
    if full {
        indices.sort_by_key(|series_index| {
            (
                chart.series[*series_index]
                    .order
                    .unwrap_or(*series_index as u32),
                *series_index,
            )
        });
    }
    indices
}

fn next_chart_series_raw_index(chart: &ChartModel) -> OmResult<u32> {
    let next = chart
        .series
        .iter()
        .filter_map(|series| series.raw_index)
        .max()
        .map(|index| index.checked_add(1))
        .unwrap_or(Some(0));
    next.ok_or_else(|| OmError::invalid_argument("chart series index space is exhausted"))
}

fn chart_type_uses_xy_values(chart_type: &ChartType) -> bool {
    matches!(
        chart_type,
        ChartType::Scatter
            | ChartType::ScatterLines
            | ChartType::ScatterLinesNoMarkers
            | ChartType::ScatterSmooth
            | ChartType::ScatterSmoothNoMarkers
            | ChartType::Bubble
            | ChartType::Bubble3DEffect
    )
}

fn chart_type_uses_bubble_size(chart_type: &ChartType) -> bool {
    matches!(chart_type, ChartType::Bubble | ChartType::Bubble3DEffect)
}

fn chart_type_bar_direction_xml_value(chart_type: &ChartType) -> Option<&'static str> {
    match chart_type {
        ChartType::Bar
        | ChartType::BarStacked
        | ChartType::BarStacked100
        | ChartType::Bar3DClustered
        | ChartType::Bar3DStacked
        | ChartType::Bar3DStacked100
        | ChartType::CylinderBarClustered
        | ChartType::CylinderBarStacked
        | ChartType::CylinderBarStacked100
        | ChartType::ConeBarClustered
        | ChartType::ConeBarStacked
        | ChartType::ConeBarStacked100
        | ChartType::PyramidBarClustered
        | ChartType::PyramidBarStacked
        | ChartType::PyramidBarStacked100 => Some("bar"),
        ChartType::Column
        | ChartType::ColumnStacked
        | ChartType::ColumnStacked100
        | ChartType::Column3D
        | ChartType::Column3DClustered
        | ChartType::Column3DStacked
        | ChartType::Column3DStacked100
        | ChartType::CylinderColumn
        | ChartType::CylinderColumnClustered
        | ChartType::CylinderColumnStacked
        | ChartType::CylinderColumnStacked100
        | ChartType::ConeColumn
        | ChartType::ConeColumnClustered
        | ChartType::ConeColumnStacked
        | ChartType::ConeColumnStacked100
        | ChartType::PyramidColumn
        | ChartType::PyramidColumnClustered
        | ChartType::PyramidColumnStacked
        | ChartType::PyramidColumnStacked100 => Some("col"),
        _ => None,
    }
}

fn chart_type_grouping_xml_value(chart_type: &ChartType) -> Option<&'static str> {
    match chart_type {
        ChartType::Area | ChartType::Area3D => Some("standard"),
        ChartType::AreaStacked | ChartType::Area3DStacked => Some("stacked"),
        ChartType::AreaStacked100 | ChartType::Area3DStacked100 => Some("percentStacked"),
        ChartType::Bar
        | ChartType::Column
        | ChartType::Bar3DClustered
        | ChartType::Column3DClustered
        | ChartType::CylinderColumnClustered
        | ChartType::CylinderBarClustered
        | ChartType::ConeColumnClustered
        | ChartType::ConeBarClustered
        | ChartType::PyramidColumnClustered
        | ChartType::PyramidBarClustered => Some("clustered"),
        ChartType::Column3D
        | ChartType::CylinderColumn
        | ChartType::ConeColumn
        | ChartType::PyramidColumn => Some("standard"),
        ChartType::BarStacked
        | ChartType::ColumnStacked
        | ChartType::Bar3DStacked
        | ChartType::Column3DStacked
        | ChartType::CylinderColumnStacked
        | ChartType::CylinderBarStacked
        | ChartType::ConeColumnStacked
        | ChartType::ConeBarStacked
        | ChartType::PyramidColumnStacked
        | ChartType::PyramidBarStacked => Some("stacked"),
        ChartType::BarStacked100
        | ChartType::ColumnStacked100
        | ChartType::Bar3DStacked100
        | ChartType::Column3DStacked100
        | ChartType::CylinderColumnStacked100
        | ChartType::CylinderBarStacked100
        | ChartType::ConeColumnStacked100
        | ChartType::ConeBarStacked100
        | ChartType::PyramidColumnStacked100
        | ChartType::PyramidBarStacked100 => Some("percentStacked"),
        ChartType::Line | ChartType::LineMarkers => Some("standard"),
        ChartType::LineStacked | ChartType::LineMarkersStacked => Some("stacked"),
        ChartType::LineStacked100 | ChartType::LineMarkersStacked100 => Some("percentStacked"),
        _ => None,
    }
}

fn chart_bar_shape_to_excel_value(shape: ChartBarShape) -> i32 {
    match shape {
        ChartBarShape::Box => XL_BOX,
        ChartBarShape::PyramidToPoint => XL_PYRAMID_TO_POINT,
        ChartBarShape::PyramidToMax => XL_PYRAMID_TO_MAX,
        ChartBarShape::Cylinder => XL_CYLINDER,
        ChartBarShape::ConeToPoint => XL_CONE_TO_POINT,
        ChartBarShape::ConeToMax => XL_CONE_TO_MAX,
    }
}

fn chart_bar_shape_from_excel_value(value: i32) -> OmResult<ChartBarShape> {
    match value {
        XL_BOX => Ok(ChartBarShape::Box),
        XL_PYRAMID_TO_POINT => Ok(ChartBarShape::PyramidToPoint),
        XL_PYRAMID_TO_MAX => Ok(ChartBarShape::PyramidToMax),
        XL_CYLINDER => Ok(ChartBarShape::Cylinder),
        XL_CONE_TO_POINT => Ok(ChartBarShape::ConeToPoint),
        XL_CONE_TO_MAX => Ok(ChartBarShape::ConeToMax),
        _ => Err(OmError::unsupported(
            "Chart.BarShape supports xlBox, xlPyramidToPoint, xlPyramidToMax, xlCylinder, xlConeToPoint, and xlConeToMax",
        )),
    }
}

fn chart_marker_style_to_excel_value(style: ChartMarkerStyle) -> i32 {
    match style {
        ChartMarkerStyle::Automatic => XL_MARKER_STYLE_AUTOMATIC,
        ChartMarkerStyle::Circle => XL_MARKER_STYLE_CIRCLE,
        ChartMarkerStyle::Dash => XL_MARKER_STYLE_DASH,
        ChartMarkerStyle::Diamond => XL_MARKER_STYLE_DIAMOND,
        ChartMarkerStyle::Dot => XL_MARKER_STYLE_DOT,
        ChartMarkerStyle::None => XL_MARKER_STYLE_NONE,
        ChartMarkerStyle::Picture => XL_MARKER_STYLE_PICTURE,
        ChartMarkerStyle::Plus => XL_MARKER_STYLE_PLUS,
        ChartMarkerStyle::Square => XL_MARKER_STYLE_SQUARE,
        ChartMarkerStyle::Star => XL_MARKER_STYLE_STAR,
        ChartMarkerStyle::Triangle => XL_MARKER_STYLE_TRIANGLE,
        ChartMarkerStyle::X => XL_MARKER_STYLE_X,
    }
}

fn chart_marker_style_from_excel_value(value: i32) -> OmResult<ChartMarkerStyle> {
    match value {
        XL_MARKER_STYLE_AUTOMATIC => Ok(ChartMarkerStyle::Automatic),
        XL_MARKER_STYLE_CIRCLE => Ok(ChartMarkerStyle::Circle),
        XL_MARKER_STYLE_DASH => Ok(ChartMarkerStyle::Dash),
        XL_MARKER_STYLE_DIAMOND => Ok(ChartMarkerStyle::Diamond),
        XL_MARKER_STYLE_DOT => Ok(ChartMarkerStyle::Dot),
        XL_MARKER_STYLE_NONE => Ok(ChartMarkerStyle::None),
        XL_MARKER_STYLE_PICTURE => Ok(ChartMarkerStyle::Picture),
        XL_MARKER_STYLE_PLUS => Ok(ChartMarkerStyle::Plus),
        XL_MARKER_STYLE_SQUARE => Ok(ChartMarkerStyle::Square),
        XL_MARKER_STYLE_STAR => Ok(ChartMarkerStyle::Star),
        XL_MARKER_STYLE_TRIANGLE => Ok(ChartMarkerStyle::Triangle),
        XL_MARKER_STYLE_X => Ok(ChartMarkerStyle::X),
        _ => Err(OmError::unsupported(
            "Series.MarkerStyle supports Excel XlMarkerStyle constants",
        )),
    }
}

fn chart_bar_shape_from_chart_type(chart_type: &ChartType) -> Option<ChartBarShape> {
    match chart_type {
        ChartType::Bar3DClustered
        | ChartType::Bar3DStacked
        | ChartType::Bar3DStacked100
        | ChartType::Column3D
        | ChartType::Column3DClustered
        | ChartType::Column3DStacked
        | ChartType::Column3DStacked100 => Some(ChartBarShape::Box),
        ChartType::CylinderColumn
        | ChartType::CylinderColumnClustered
        | ChartType::CylinderColumnStacked
        | ChartType::CylinderColumnStacked100
        | ChartType::CylinderBarClustered
        | ChartType::CylinderBarStacked
        | ChartType::CylinderBarStacked100 => Some(ChartBarShape::Cylinder),
        ChartType::ConeColumn
        | ChartType::ConeColumnClustered
        | ChartType::ConeColumnStacked
        | ChartType::ConeColumnStacked100
        | ChartType::ConeBarClustered
        | ChartType::ConeBarStacked
        | ChartType::ConeBarStacked100 => Some(ChartBarShape::ConeToPoint),
        ChartType::PyramidColumn
        | ChartType::PyramidColumnClustered
        | ChartType::PyramidColumnStacked
        | ChartType::PyramidColumnStacked100
        | ChartType::PyramidBarClustered
        | ChartType::PyramidBarStacked
        | ChartType::PyramidBarStacked100 => Some(ChartBarShape::PyramidToPoint),
        _ => None,
    }
}

fn chart_effective_bar_shape(chart: &ChartModel) -> Option<ChartBarShape> {
    if chart_type_supports_bar_shape(&chart.chart_type) {
        chart
            .bar_shape
            .or_else(|| chart_bar_shape_from_chart_type(&chart.chart_type))
    } else {
        None
    }
}

fn chart_type_with_bar_shape(
    chart_type: &ChartType,
    bar_shape: ChartBarShape,
) -> OmResult<ChartType> {
    let direction = chart_type_bar_direction_xml_value(chart_type).ok_or_else(|| {
        OmError::unsupported("Chart.BarShape is only supported for 3D bar and column chart types")
    })?;
    let grouping = chart_type_grouping_xml_value(chart_type).unwrap_or("clustered");
    Ok(match (direction, grouping, bar_shape) {
        ("col", "stacked", ChartBarShape::Box) => ChartType::Column3DStacked,
        ("col", "percentStacked", ChartBarShape::Box) => ChartType::Column3DStacked100,
        ("col", "clustered", ChartBarShape::Box) => ChartType::Column3DClustered,
        ("col", _, ChartBarShape::Box) => ChartType::Column3D,
        (_, "stacked", ChartBarShape::Box) => ChartType::Bar3DStacked,
        (_, "percentStacked", ChartBarShape::Box) => ChartType::Bar3DStacked100,
        (_, _, ChartBarShape::Box) => ChartType::Bar3DClustered,
        ("col", "stacked", ChartBarShape::Cylinder) => ChartType::CylinderColumnStacked,
        ("col", "percentStacked", ChartBarShape::Cylinder) => ChartType::CylinderColumnStacked100,
        ("col", "clustered", ChartBarShape::Cylinder) => ChartType::CylinderColumnClustered,
        ("col", _, ChartBarShape::Cylinder) => ChartType::CylinderColumn,
        (_, "stacked", ChartBarShape::Cylinder) => ChartType::CylinderBarStacked,
        (_, "percentStacked", ChartBarShape::Cylinder) => ChartType::CylinderBarStacked100,
        (_, _, ChartBarShape::Cylinder) => ChartType::CylinderBarClustered,
        ("col", "stacked", ChartBarShape::ConeToPoint | ChartBarShape::ConeToMax) => {
            ChartType::ConeColumnStacked
        }
        ("col", "percentStacked", ChartBarShape::ConeToPoint | ChartBarShape::ConeToMax) => {
            ChartType::ConeColumnStacked100
        }
        ("col", "clustered", ChartBarShape::ConeToPoint | ChartBarShape::ConeToMax) => {
            ChartType::ConeColumnClustered
        }
        ("col", _, ChartBarShape::ConeToPoint | ChartBarShape::ConeToMax) => ChartType::ConeColumn,
        (_, "stacked", ChartBarShape::ConeToPoint | ChartBarShape::ConeToMax) => {
            ChartType::ConeBarStacked
        }
        (_, "percentStacked", ChartBarShape::ConeToPoint | ChartBarShape::ConeToMax) => {
            ChartType::ConeBarStacked100
        }
        (_, _, ChartBarShape::ConeToPoint | ChartBarShape::ConeToMax) => {
            ChartType::ConeBarClustered
        }
        ("col", "stacked", ChartBarShape::PyramidToPoint | ChartBarShape::PyramidToMax) => {
            ChartType::PyramidColumnStacked
        }
        ("col", "percentStacked", ChartBarShape::PyramidToPoint | ChartBarShape::PyramidToMax) => {
            ChartType::PyramidColumnStacked100
        }
        ("col", "clustered", ChartBarShape::PyramidToPoint | ChartBarShape::PyramidToMax) => {
            ChartType::PyramidColumnClustered
        }
        ("col", _, ChartBarShape::PyramidToPoint | ChartBarShape::PyramidToMax) => {
            ChartType::PyramidColumn
        }
        (_, "stacked", ChartBarShape::PyramidToPoint | ChartBarShape::PyramidToMax) => {
            ChartType::PyramidBarStacked
        }
        (_, "percentStacked", ChartBarShape::PyramidToPoint | ChartBarShape::PyramidToMax) => {
            ChartType::PyramidBarStacked100
        }
        (_, _, ChartBarShape::PyramidToPoint | ChartBarShape::PyramidToMax) => {
            ChartType::PyramidBarClustered
        }
    })
}

fn chart_type_has_axes(chart_type: &ChartType) -> bool {
    !matches!(
        chart_type,
        ChartType::Doughnut
            | ChartType::DoughnutExploded
            | ChartType::Pie
            | ChartType::Pie3D
            | ChartType::PieExploded
            | ChartType::Pie3DExploded
            | ChartType::PieOfPie
            | ChartType::BarOfPie
    )
}

fn chart_type_supports_3d_view(chart_type: &ChartType) -> bool {
    matches!(
        chart_type,
        ChartType::Area3D
            | ChartType::Area3DStacked
            | ChartType::Area3DStacked100
            | ChartType::Bar3DClustered
            | ChartType::Bar3DStacked
            | ChartType::Bar3DStacked100
            | ChartType::Column3D
            | ChartType::Column3DClustered
            | ChartType::Column3DStacked
            | ChartType::Column3DStacked100
            | ChartType::CylinderColumn
            | ChartType::CylinderColumnClustered
            | ChartType::CylinderColumnStacked
            | ChartType::CylinderColumnStacked100
            | ChartType::CylinderBarClustered
            | ChartType::CylinderBarStacked
            | ChartType::CylinderBarStacked100
            | ChartType::ConeColumn
            | ChartType::ConeColumnClustered
            | ChartType::ConeColumnStacked
            | ChartType::ConeColumnStacked100
            | ChartType::ConeBarClustered
            | ChartType::ConeBarStacked
            | ChartType::ConeBarStacked100
            | ChartType::PyramidColumn
            | ChartType::PyramidColumnClustered
            | ChartType::PyramidColumnStacked
            | ChartType::PyramidColumnStacked100
            | ChartType::PyramidBarClustered
            | ChartType::PyramidBarStacked
            | ChartType::PyramidBarStacked100
            | ChartType::Line3D
            | ChartType::Pie3D
            | ChartType::Pie3DExploded
            | ChartType::Surface
            | ChartType::SurfaceWireframe
    )
}

fn chart_type_uses_3d_bar_view(chart_type: &ChartType) -> bool {
    matches!(
        chart_type,
        ChartType::Bar3DClustered
            | ChartType::Bar3DStacked
            | ChartType::Bar3DStacked100
            | ChartType::CylinderBarClustered
            | ChartType::CylinderBarStacked
            | ChartType::CylinderBarStacked100
            | ChartType::ConeBarClustered
            | ChartType::ConeBarStacked
            | ChartType::ConeBarStacked100
            | ChartType::PyramidBarClustered
            | ChartType::PyramidBarStacked
            | ChartType::PyramidBarStacked100
    )
}

fn chart_type_supports_right_angle_axes(chart_type: &ChartType) -> bool {
    matches!(chart_type, ChartType::Line3D)
        || matches!(
            chart_type,
            ChartType::Bar3DClustered
                | ChartType::Bar3DStacked
                | ChartType::Bar3DStacked100
                | ChartType::Column3D
                | ChartType::Column3DClustered
                | ChartType::Column3DStacked
                | ChartType::Column3DStacked100
                | ChartType::CylinderColumn
                | ChartType::CylinderColumnClustered
                | ChartType::CylinderColumnStacked
                | ChartType::CylinderColumnStacked100
                | ChartType::CylinderBarClustered
                | ChartType::CylinderBarStacked
                | ChartType::CylinderBarStacked100
                | ChartType::ConeColumn
                | ChartType::ConeColumnClustered
                | ChartType::ConeColumnStacked
                | ChartType::ConeColumnStacked100
                | ChartType::ConeBarClustered
                | ChartType::ConeBarStacked
                | ChartType::ConeBarStacked100
                | ChartType::PyramidColumn
                | ChartType::PyramidColumnClustered
                | ChartType::PyramidColumnStacked
                | ChartType::PyramidColumnStacked100
                | ChartType::PyramidBarClustered
                | ChartType::PyramidBarStacked
                | ChartType::PyramidBarStacked100
        )
}

fn ensure_chart_supports_3d_view(chart_type: &ChartType, member: &str) -> OmResult<()> {
    if chart_type_supports_3d_view(chart_type) {
        Ok(())
    } else {
        Err(OmError::unsupported(format!(
            "Chart.{member} is only supported for 3D chart types"
        )))
    }
}

fn ensure_chart_supports_right_angle_axes(chart_type: &ChartType) -> OmResult<()> {
    if chart_type_supports_right_angle_axes(chart_type) {
        Ok(())
    } else {
        Err(OmError::unsupported(
            "Chart.RightAngleAxes is only supported for 3D line, column, and bar chart types",
        ))
    }
}

fn ensure_chart_supports_gap_depth(chart_type: &ChartType) -> OmResult<()> {
    if chart_type_supports_gap_depth(chart_type) {
        Ok(())
    } else {
        Err(OmError::unsupported(
            "Chart.GapDepth is only supported for 3D area, bar, column, and line chart types",
        ))
    }
}

fn ensure_chart_supports_bar_shape(chart_type: &ChartType) -> OmResult<()> {
    if chart_type_supports_bar_shape(chart_type) {
        Ok(())
    } else {
        Err(OmError::unsupported(
            "Chart.BarShape is only supported for 3D bar and column chart types",
        ))
    }
}

fn chart_type_supports_bar_shape(chart_type: &ChartType) -> bool {
    matches!(chart_group_xml_name(chart_type), Some("bar3DChart"))
}

fn chart_type_supports_series_smooth(chart_type: &ChartType) -> bool {
    matches!(
        chart_group_xml_name(chart_type),
        Some("lineChart" | "scatterChart")
    )
}

fn chart_type_supports_series_marker(chart_type: &ChartType) -> bool {
    matches!(
        chart_group_xml_name(chart_type),
        Some("lineChart" | "scatterChart" | "radarChart")
    )
}

fn chart_type_supports_high_low_lines(chart_type: &ChartType) -> bool {
    matches!(
        chart_group_xml_name(chart_type),
        Some("lineChart" | "stockChart")
    )
}

fn chart_type_supports_up_down_bars(chart_type: &ChartType) -> bool {
    matches!(
        chart_group_xml_name(chart_type),
        Some("lineChart" | "stockChart")
    )
}

fn chart_type_clears_standard_line_flags(chart_type: &ChartType) -> bool {
    matches!(
        chart_type,
        ChartType::Doughnut
            | ChartType::DoughnutExploded
            | ChartType::Pie
            | ChartType::Pie3D
            | ChartType::PieExploded
            | ChartType::Pie3DExploded
    )
}

fn chart_type_supports_radar_axis_labels(chart_type: &ChartType) -> bool {
    matches!(
        chart_type,
        ChartType::Radar | ChartType::RadarMarkers | ChartType::RadarFilled
    )
}

fn is_chart_group_shortcut_member(member: &str) -> bool {
    matches!(
        member,
        "AreaGroups"
            | "BarGroups"
            | "ColumnGroups"
            | "DoughnutGroups"
            | "LineGroups"
            | "PieGroups"
            | "RadarGroups"
            | "SurfaceGroups"
            | "XYGroups"
    )
}

fn chart_type_default_series_smooth(chart_type: &ChartType) -> bool {
    matches!(
        chart_type,
        ChartType::ScatterSmooth | ChartType::ScatterSmoothNoMarkers
    )
}

fn chart_type_supports_gap_depth(chart_type: &ChartType) -> bool {
    matches!(
        chart_group_xml_name(chart_type),
        Some("area3DChart" | "bar3DChart" | "line3DChart")
    )
}

fn chart_type_supports_explosion(chart_type: &ChartType) -> bool {
    matches!(
        chart_type,
        ChartType::Doughnut
            | ChartType::DoughnutExploded
            | ChartType::Pie
            | ChartType::Pie3D
            | ChartType::PieExploded
            | ChartType::Pie3DExploded
    )
}

fn chart_type_supports_first_slice_angle(chart_type: &ChartType) -> bool {
    matches!(
        chart_type,
        ChartType::Doughnut
            | ChartType::DoughnutExploded
            | ChartType::Pie
            | ChartType::Pie3D
            | ChartType::PieExploded
            | ChartType::Pie3DExploded
            | ChartType::PieOfPie
            | ChartType::BarOfPie
    )
}

fn chart_type_supports_doughnut_hole_size(chart_type: &ChartType) -> bool {
    matches!(
        chart_type,
        ChartType::Doughnut | ChartType::DoughnutExploded
    )
}

fn chart_type_supports_of_pie_settings(chart_type: &ChartType) -> bool {
    matches!(chart_type, ChartType::PieOfPie | ChartType::BarOfPie)
}

fn chart_axis_scale_type_to_excel_value(value: ChartAxisScaleType) -> i32 {
    match value {
        ChartAxisScaleType::Linear => XL_SCALE_LINEAR,
        ChartAxisScaleType::Logarithmic => XL_SCALE_LOGARITHMIC,
    }
}

fn chart_axis_scale_type_from_excel_value(value: i32) -> OmResult<ChartAxisScaleType> {
    match value {
        XL_SCALE_LINEAR => Ok(ChartAxisScaleType::Linear),
        XL_SCALE_LOGARITHMIC => Ok(ChartAxisScaleType::Logarithmic),
        _ => Err(OmError::unsupported(
            "Axis.ScaleType supports xlScaleLinear and xlScaleLogarithmic",
        )),
    }
}

fn chart_axis_time_unit_to_excel_value(value: ChartAxisTimeUnit) -> i32 {
    match value {
        ChartAxisTimeUnit::Days => XL_DAYS,
        ChartAxisTimeUnit::Months => XL_MONTHS,
        ChartAxisTimeUnit::Years => XL_YEARS,
    }
}

fn chart_axis_time_unit_from_excel_value(value: i32) -> OmResult<ChartAxisTimeUnit> {
    match value {
        XL_DAYS => Ok(ChartAxisTimeUnit::Days),
        XL_MONTHS => Ok(ChartAxisTimeUnit::Months),
        XL_YEARS => Ok(ChartAxisTimeUnit::Years),
        _ => Err(OmError::unsupported(
            "Axis time unit supports xlDays, xlMonths, and xlYears",
        )),
    }
}

fn chart_built_in_display_unit_to_excel_value(value: ChartBuiltInDisplayUnit) -> i32 {
    match value {
        ChartBuiltInDisplayUnit::Hundreds => XL_HUNDREDS,
        ChartBuiltInDisplayUnit::Thousands => XL_THOUSANDS,
        ChartBuiltInDisplayUnit::TenThousands => XL_TEN_THOUSANDS,
        ChartBuiltInDisplayUnit::HundredThousands => XL_HUNDRED_THOUSANDS,
        ChartBuiltInDisplayUnit::Millions => XL_MILLIONS,
        ChartBuiltInDisplayUnit::TenMillions => XL_TEN_MILLIONS,
        ChartBuiltInDisplayUnit::HundredMillions => XL_HUNDRED_MILLIONS,
        ChartBuiltInDisplayUnit::ThousandMillions => XL_THOUSAND_MILLIONS,
        ChartBuiltInDisplayUnit::MillionMillions => XL_MILLION_MILLIONS,
    }
}

fn chart_built_in_display_unit_from_excel_value(value: i32) -> OmResult<ChartBuiltInDisplayUnit> {
    match value {
        XL_HUNDREDS => Ok(ChartBuiltInDisplayUnit::Hundreds),
        XL_THOUSANDS => Ok(ChartBuiltInDisplayUnit::Thousands),
        XL_TEN_THOUSANDS => Ok(ChartBuiltInDisplayUnit::TenThousands),
        XL_HUNDRED_THOUSANDS => Ok(ChartBuiltInDisplayUnit::HundredThousands),
        XL_MILLIONS => Ok(ChartBuiltInDisplayUnit::Millions),
        XL_TEN_MILLIONS => Ok(ChartBuiltInDisplayUnit::TenMillions),
        XL_HUNDRED_MILLIONS => Ok(ChartBuiltInDisplayUnit::HundredMillions),
        XL_THOUSAND_MILLIONS => Ok(ChartBuiltInDisplayUnit::ThousandMillions),
        XL_MILLION_MILLIONS => Ok(ChartBuiltInDisplayUnit::MillionMillions),
        _ => Err(OmError::unsupported(
            "Axis.DisplayUnit supports xlNone, xlCustom, and XlDisplayUnit constants",
        )),
    }
}

fn chart_axis_display_unit_label_text(axis: &AxisModel) -> String {
    if let Some(label) = axis.display_unit_label.as_ref() {
        return label.text.clone();
    }
    match axis.display_unit {
        Some(ChartAxisDisplayUnit::BuiltIn(ChartBuiltInDisplayUnit::Hundreds)) => {
            "Hundreds".to_string()
        }
        Some(ChartAxisDisplayUnit::BuiltIn(ChartBuiltInDisplayUnit::Thousands)) => {
            "Thousands".to_string()
        }
        Some(ChartAxisDisplayUnit::BuiltIn(ChartBuiltInDisplayUnit::TenThousands)) => {
            "Ten Thousands".to_string()
        }
        Some(ChartAxisDisplayUnit::BuiltIn(ChartBuiltInDisplayUnit::HundredThousands)) => {
            "Hundred Thousands".to_string()
        }
        Some(ChartAxisDisplayUnit::BuiltIn(ChartBuiltInDisplayUnit::Millions)) => {
            "Millions".to_string()
        }
        Some(ChartAxisDisplayUnit::BuiltIn(ChartBuiltInDisplayUnit::TenMillions)) => {
            "Ten Millions".to_string()
        }
        Some(ChartAxisDisplayUnit::BuiltIn(ChartBuiltInDisplayUnit::HundredMillions)) => {
            "Hundred Millions".to_string()
        }
        Some(ChartAxisDisplayUnit::BuiltIn(ChartBuiltInDisplayUnit::ThousandMillions)) => {
            "Billions".to_string()
        }
        Some(ChartAxisDisplayUnit::BuiltIn(ChartBuiltInDisplayUnit::MillionMillions)) => {
            "Trillions".to_string()
        }
        Some(ChartAxisDisplayUnit::Custom(value)) => chart_number_xml_value(value),
        None => String::new(),
    }
}

fn chart_axis_crosses_to_excel_value(value: ChartAxisCrosses) -> i32 {
    match value {
        ChartAxisCrosses::Automatic => XL_AXIS_CROSSES_AUTOMATIC,
        ChartAxisCrosses::Custom => XL_AXIS_CROSSES_CUSTOM,
        ChartAxisCrosses::Maximum => XL_AXIS_CROSSES_MAXIMUM,
        ChartAxisCrosses::Minimum => XL_AXIS_CROSSES_MINIMUM,
    }
}

fn chart_axis_crosses_from_excel_value(value: i32) -> OmResult<ChartAxisCrosses> {
    match value {
        XL_AXIS_CROSSES_AUTOMATIC => Ok(ChartAxisCrosses::Automatic),
        XL_AXIS_CROSSES_CUSTOM => Ok(ChartAxisCrosses::Custom),
        XL_AXIS_CROSSES_MAXIMUM => Ok(ChartAxisCrosses::Maximum),
        XL_AXIS_CROSSES_MINIMUM => Ok(ChartAxisCrosses::Minimum),
        _ => Err(OmError::unsupported(
            "Axis.Crosses supports automatic, custom, maximum, and minimum axis crossings",
        )),
    }
}

fn chart_display_blanks_as_to_excel_value(value: ChartDisplayBlanksAs) -> i32 {
    match value {
        ChartDisplayBlanksAs::Gap => XL_NOT_PLOTTED,
        ChartDisplayBlanksAs::Span => XL_INTERPOLATED,
        ChartDisplayBlanksAs::Zero => XL_ZERO,
    }
}

fn chart_display_blanks_as_from_excel_value(value: i32) -> OmResult<ChartDisplayBlanksAs> {
    match value {
        XL_NOT_PLOTTED => Ok(ChartDisplayBlanksAs::Gap),
        XL_INTERPOLATED => Ok(ChartDisplayBlanksAs::Span),
        XL_ZERO => Ok(ChartDisplayBlanksAs::Zero),
        _ => Err(OmError::unsupported(
            "Chart.DisplayBlanksAs supports xlNotPlotted, xlZero, and xlInterpolated",
        )),
    }
}

fn chart_tick_mark_to_excel_value(value: ChartTickMark) -> i32 {
    match value {
        ChartTickMark::Cross => XL_TICK_MARK_CROSS,
        ChartTickMark::Inside => XL_TICK_MARK_INSIDE,
        ChartTickMark::None => XL_TICK_MARK_NONE,
        ChartTickMark::Outside => XL_TICK_MARK_OUTSIDE,
    }
}

fn chart_tick_mark_from_excel_value(value: i32) -> OmResult<ChartTickMark> {
    match value {
        XL_TICK_MARK_CROSS => Ok(ChartTickMark::Cross),
        XL_TICK_MARK_INSIDE => Ok(ChartTickMark::Inside),
        XL_TICK_MARK_NONE => Ok(ChartTickMark::None),
        XL_TICK_MARK_OUTSIDE => Ok(ChartTickMark::Outside),
        _ => Err(OmError::unsupported(
            "Axis tick mark supports xlTickMarkCross, xlTickMarkInside, xlTickMarkNone, and xlTickMarkOutside",
        )),
    }
}

fn chart_tick_label_position_to_excel_value(value: ChartTickLabelPosition) -> i32 {
    match value {
        ChartTickLabelPosition::High => XL_TICK_LABEL_POSITION_HIGH,
        ChartTickLabelPosition::Low => XL_TICK_LABEL_POSITION_LOW,
        ChartTickLabelPosition::NextToAxis => XL_TICK_LABEL_POSITION_NEXT_TO_AXIS,
        ChartTickLabelPosition::None => XL_TICK_LABEL_POSITION_NONE,
    }
}

fn chart_tick_label_position_from_excel_value(value: i32) -> OmResult<ChartTickLabelPosition> {
    match value {
        XL_TICK_LABEL_POSITION_HIGH => Ok(ChartTickLabelPosition::High),
        XL_TICK_LABEL_POSITION_LOW => Ok(ChartTickLabelPosition::Low),
        XL_TICK_LABEL_POSITION_NEXT_TO_AXIS => Ok(ChartTickLabelPosition::NextToAxis),
        XL_TICK_LABEL_POSITION_NONE => Ok(ChartTickLabelPosition::None),
        _ => Err(OmError::unsupported(
            "Axis.TickLabelPosition supports high, low, next to axis, and none",
        )),
    }
}

fn chart_data_label_position_to_excel_value(value: ChartDataLabelPosition) -> i32 {
    match value {
        ChartDataLabelPosition::Above => XL_LABEL_POSITION_ABOVE,
        ChartDataLabelPosition::Below => XL_LABEL_POSITION_BELOW,
        ChartDataLabelPosition::BestFit => XL_LABEL_POSITION_BEST_FIT,
        ChartDataLabelPosition::Center => XL_LABEL_POSITION_CENTER,
        ChartDataLabelPosition::InsideBase => XL_LABEL_POSITION_INSIDE_BASE,
        ChartDataLabelPosition::InsideEnd => XL_LABEL_POSITION_INSIDE_END,
        ChartDataLabelPosition::Left => XL_LABEL_POSITION_LEFT,
        ChartDataLabelPosition::OutsideEnd => XL_LABEL_POSITION_OUTSIDE_END,
        ChartDataLabelPosition::Right => XL_LABEL_POSITION_RIGHT,
    }
}

fn chart_data_label_position_from_excel_value(value: i32) -> OmResult<ChartDataLabelPosition> {
    match value {
        XL_LABEL_POSITION_ABOVE => Ok(ChartDataLabelPosition::Above),
        XL_LABEL_POSITION_BELOW => Ok(ChartDataLabelPosition::Below),
        XL_LABEL_POSITION_BEST_FIT => Ok(ChartDataLabelPosition::BestFit),
        XL_LABEL_POSITION_CENTER => Ok(ChartDataLabelPosition::Center),
        XL_LABEL_POSITION_INSIDE_BASE => Ok(ChartDataLabelPosition::InsideBase),
        XL_LABEL_POSITION_INSIDE_END => Ok(ChartDataLabelPosition::InsideEnd),
        XL_LABEL_POSITION_LEFT => Ok(ChartDataLabelPosition::Left),
        XL_LABEL_POSITION_OUTSIDE_END => Ok(ChartDataLabelPosition::OutsideEnd),
        XL_LABEL_POSITION_RIGHT => Ok(ChartDataLabelPosition::Right),
        XL_LABEL_POSITION_CUSTOM | XL_LABEL_POSITION_MIXED => Err(OmError::unsupported(
            "DataLabels.Position custom and mixed positions are not writable yet",
        )),
        _ => Err(OmError::unsupported(
            "DataLabels.Position supports above, below, best fit, center, inside base, inside end, left, outside end, and right",
        )),
    }
}

fn chart_data_labels_infer_type(data_labels: &ChartDataLabelsModel) -> Option<i32> {
    if data_labels.show_series_name.unwrap_or(false) {
        return None;
    }

    match (
        data_labels.show_category_name.unwrap_or(false),
        data_labels.show_value.unwrap_or(false),
        data_labels.show_percentage.unwrap_or(false),
        data_labels.show_bubble_size.unwrap_or(false),
    ) {
        (false, false, false, false) => Some(XL_DATA_LABELS_SHOW_NONE),
        (false, true, false, false) => Some(XL_DATA_LABELS_SHOW_VALUE),
        (false, false, true, false) => Some(XL_DATA_LABELS_SHOW_PERCENT),
        (true, false, false, false) => Some(XL_DATA_LABELS_SHOW_LABEL),
        (true, false, true, false) => Some(XL_DATA_LABELS_SHOW_LABEL_AND_PERCENT),
        (false, false, false, true) => Some(XL_DATA_LABELS_SHOW_BUBBLE_SIZES),
        _ => None,
    }
}

fn chart_data_labels_type_to_excel_value(data_labels: Option<&ChartDataLabelsModel>) -> i32 {
    data_labels
        .and_then(|data_labels| {
            data_labels
                .label_type
                .or_else(|| chart_data_labels_infer_type(data_labels))
        })
        .unwrap_or(XL_DATA_LABELS_SHOW_NONE)
}

fn chart_data_labels_refresh_type_after_flag_change(
    data_labels: &mut ChartDataLabelsModel,
    member: &str,
) {
    if matches!(
        member,
        "ShowSeriesName" | "ShowCategoryName" | "ShowValue" | "ShowPercentage" | "ShowBubbleSize"
    ) {
        data_labels.label_type = chart_data_labels_infer_type(data_labels);
    }
}

fn set_chart_data_labels_type(
    data_labels: &mut ChartDataLabelsModel,
    label_type: i32,
) -> OmResult<bool> {
    let (
        show_legend_key,
        show_series_name,
        show_category_name,
        show_value,
        show_percentage,
        show_bubble_size,
    ) = match label_type {
        XL_DATA_LABELS_SHOW_NONE => (false, false, false, false, false, false),
        XL_DATA_LABELS_SHOW_VALUE => (false, false, false, true, false, false),
        XL_DATA_LABELS_SHOW_PERCENT => (false, false, false, false, true, false),
        XL_DATA_LABELS_SHOW_LABEL => (false, false, true, false, false, false),
        XL_DATA_LABELS_SHOW_LABEL_AND_PERCENT => (false, false, true, false, true, false),
        XL_DATA_LABELS_SHOW_BUBBLE_SIZES => (false, false, false, false, false, true),
        _ => {
            return Err(OmError::unsupported(
                "DataLabels.Type supports none, value, percent, label, label and percent, and bubble size labels",
            ));
        }
    };

    let mut changed = data_labels.label_type != Some(label_type);
    data_labels.label_type = Some(label_type);
    for (target, value) in [
        (&mut data_labels.show_legend_key, show_legend_key),
        (&mut data_labels.show_series_name, show_series_name),
        (&mut data_labels.show_category_name, show_category_name),
        (&mut data_labels.show_value, show_value),
        (&mut data_labels.show_percentage, show_percentage),
        (&mut data_labels.show_bubble_size, show_bubble_size),
    ] {
        if *target != Some(value) {
            *target = Some(value);
            changed = true;
        }
    }
    if label_type == XL_DATA_LABELS_SHOW_NONE && data_labels.has_leader_lines != Some(false) {
        data_labels.has_leader_lines = Some(false);
        changed = true;
    }
    Ok(changed)
}

fn parse_chart_data_labels_args(args: &[OmValue], owner: &str) -> OmResult<ChartDataLabelsModel> {
    if args.len() > 10 {
        return Err(OmError::invalid_argument(format!(
            "{owner}.ApplyDataLabels accepts at most Type, LegendKey, AutoText, HasLeaderLines, ShowSeriesName, ShowCategoryName, ShowValue, ShowPercentage, ShowBubbleSize, and Separator arguments"
        )));
    }
    let label_type = match args.first() {
        None | Some(OmValue::Missing | OmValue::Empty | OmValue::Null) => None,
        Some(OmValue::Number(value)) => {
            if !value.is_finite()
                || value.fract() != 0.0
                || *value < i32::MIN as f64
                || *value > i32::MAX as f64
            {
                return Err(OmError::invalid_argument(format!(
                    "{owner}.ApplyDataLabels Type expects an integer value when provided"
                )));
            }
            Some(*value as i32)
        }
        Some(_) => {
            return Err(OmError::type_mismatch(format!(
                "{owner}.ApplyDataLabels Type expects a numeric value when provided"
            )));
        }
    };
    let optional_bool = |index: usize, label: &str| -> OmResult<Option<bool>> {
        match args.get(index) {
            None | Some(OmValue::Missing | OmValue::Empty | OmValue::Null) => Ok(None),
            Some(OmValue::Bool(value)) => Ok(Some(*value)),
            Some(_) => Err(OmError::type_mismatch(format!(
                "{owner}.ApplyDataLabels {label} expects a boolean value when provided"
            ))),
        }
    };
    // AutoText affects Excel's automatic label text generation. The current model
    // does not persist it yet, but the OM still validates the argument.
    let _auto_text = optional_bool(2, "AutoText")?;
    let mut data_labels = ChartDataLabelsModel {
        label_type,
        show_legend_key: optional_bool(1, "LegendKey")?,
        has_leader_lines: optional_bool(3, "HasLeaderLines")?,
        show_series_name: optional_bool(4, "ShowSeriesName")?,
        show_category_name: optional_bool(5, "ShowCategoryName")?,
        show_value: optional_bool(6, "ShowValue")?,
        show_percentage: optional_bool(7, "ShowPercentage")?,
        show_bubble_size: optional_bool(8, "ShowBubbleSize")?,
        number_format: None,
        number_format_linked: None,
        position: None,
        separator: match args.get(9) {
            None | Some(OmValue::Missing | OmValue::Empty | OmValue::Null) => None,
            Some(OmValue::Text(value)) => Some(value.clone()),
            Some(_) => {
                return Err(OmError::type_mismatch(format!(
                    "{owner}.ApplyDataLabels Separator expects a text value when provided"
                )));
            }
        },
        dirty: true,
    };
    match label_type {
        Some(XL_DATA_LABELS_SHOW_NONE) => {
            data_labels.show_legend_key.get_or_insert(false);
            data_labels.show_series_name.get_or_insert(false);
            data_labels.show_category_name.get_or_insert(false);
            data_labels.show_value.get_or_insert(false);
            data_labels.show_percentage.get_or_insert(false);
            data_labels.show_bubble_size.get_or_insert(false);
        }
        Some(XL_DATA_LABELS_SHOW_VALUE) => {
            data_labels.show_value.get_or_insert(true);
        }
        Some(XL_DATA_LABELS_SHOW_PERCENT) => {
            data_labels.show_percentage.get_or_insert(true);
        }
        Some(XL_DATA_LABELS_SHOW_LABEL) => {
            data_labels.show_category_name.get_or_insert(true);
        }
        Some(XL_DATA_LABELS_SHOW_LABEL_AND_PERCENT) => {
            data_labels.show_category_name.get_or_insert(true);
            data_labels.show_percentage.get_or_insert(true);
        }
        Some(XL_DATA_LABELS_SHOW_BUBBLE_SIZES) => {
            data_labels.show_bubble_size.get_or_insert(true);
        }
        _ => {}
    }
    Ok(data_labels)
}

fn chart_data_labels_default_visible_model() -> ChartDataLabelsModel {
    ChartDataLabelsModel {
        label_type: Some(XL_DATA_LABELS_SHOW_VALUE),
        show_legend_key: None,
        has_leader_lines: None,
        show_series_name: None,
        show_category_name: None,
        show_value: Some(true),
        show_percentage: None,
        show_bubble_size: None,
        number_format: None,
        number_format_linked: None,
        position: None,
        separator: None,
        dirty: true,
    }
}

fn chart_data_labels_disabled_model() -> ChartDataLabelsModel {
    ChartDataLabelsModel {
        label_type: Some(XL_DATA_LABELS_SHOW_NONE),
        show_legend_key: Some(false),
        has_leader_lines: Some(false),
        show_series_name: Some(false),
        show_category_name: Some(false),
        show_value: Some(false),
        show_percentage: Some(false),
        show_bubble_size: Some(false),
        number_format: None,
        number_format_linked: None,
        position: None,
        separator: None,
        dirty: true,
    }
}

fn chart_data_labels_visible(data_labels: Option<&ChartDataLabelsModel>) -> bool {
    data_labels.is_some_and(|data_labels| {
        data_labels.show_legend_key.unwrap_or(false)
            || data_labels.show_series_name.unwrap_or(false)
            || data_labels.show_category_name.unwrap_or(false)
            || data_labels.show_value.unwrap_or(false)
            || data_labels.show_percentage.unwrap_or(false)
            || data_labels.show_bubble_size.unwrap_or(false)
    })
}

fn chart_series_effective_data_labels(
    chart: &ChartModel,
    series_index: usize,
) -> Option<&ChartDataLabelsModel> {
    chart
        .series
        .get(series_index)
        .and_then(|series| series.data_labels.as_ref())
        .or(chart.data_labels.as_ref())
}

fn chart_point_effective_data_labels(
    chart: &ChartModel,
    series_index: usize,
    point_index: usize,
) -> Option<&ChartDataLabelsModel> {
    chart
        .series
        .get(series_index)
        .and_then(|series| {
            u32::try_from(point_index)
                .ok()
                .and_then(|index| series.point_data_labels.get(&index))
                .or(series.data_labels.as_ref())
        })
        .or(chart.data_labels.as_ref())
}

fn chart_data_labels_count_for_chart_series(chart: &ChartModel, series_index: usize) -> usize {
    let Some(series) = chart.series.get(series_index) else {
        return 0;
    };
    if chart_data_labels_visible(chart_series_effective_data_labels(chart, series_index))
        || series
            .point_data_labels
            .values()
            .any(|data_labels| chart_data_labels_visible(Some(data_labels)))
    {
        chart_series_point_count(series).max(1)
    } else {
        0
    }
}

fn chart_series_point_count(series: &SeriesModel) -> usize {
    series
        .values
        .as_ref()
        .map(chart_source_point_count)
        .unwrap_or(0)
}

fn chart_series_category_count(series: &SeriesModel, full: bool) -> usize {
    series.x_values.as_ref().map_or_else(
        || chart_series_point_count(series),
        |source| {
            if full {
                source
                    .full_reference
                    .as_ref()
                    .map(|reference| {
                        chart_reference_target_point_count(reference.resolved.as_ref())
                    })
                    .unwrap_or_else(|| chart_source_point_count(source))
            } else {
                chart_source_point_count(source)
            }
        },
    )
}

fn chart_source_point_count(source: &ChartSourceExpr) -> usize {
    chart_reference_target_point_count(source.resolved.as_ref())
}

fn chart_reference_target_point_count(target: Option<&ReferenceTarget>) -> usize {
    match target {
        Some(ReferenceTarget::Range(range)) => range.areas().iter().fold(0usize, |total, area| {
            total.saturating_add(chart_range_area_point_count(area))
        }),
        Some(ReferenceTarget::Array(array)) => array.rows.saturating_mul(array.cols),
        Some(ReferenceTarget::Value(_)) => 1,
        Some(_) | None => 1,
    }
}

fn chart_source_value_text_for_index(
    state: &WorkbookState,
    source: &ChartSourceExpr,
    index: usize,
) -> Option<String> {
    chart_reference_target_value_text_for_index(state, source.resolved.as_ref(), index)
}

fn chart_source_category_value_text_for_index(
    state: &WorkbookState,
    source: &ChartSourceExpr,
    index: usize,
    full: bool,
) -> Option<String> {
    let target = if full {
        source
            .full_reference
            .as_ref()
            .and_then(|reference| reference.resolved.as_ref())
            .or(source.resolved.as_ref())
    } else {
        source.resolved.as_ref()
    };
    chart_reference_target_value_text_for_index(state, target, index)
}

fn chart_reference_target_value_text_for_index(
    state: &WorkbookState,
    target: Option<&ReferenceTarget>,
    mut index: usize,
) -> Option<String> {
    match target {
        Some(ReferenceTarget::Range(range)) => {
            for area in range.areas() {
                let cell_count = chart_range_area_point_count(area);
                if index >= cell_count {
                    index -= cell_count;
                    continue;
                }
                let SheetScope::Single(sheet_id) = area.scope else {
                    return None;
                };
                let row_offset = index / area.rect.width() as usize;
                let col_offset = index % area.rect.width() as usize;
                let row = area.rect.row_first + row_offset as u32;
                let col = area.rect.col_first + col_offset as u32;
                return Some(
                    state
                        .cell(sheet_id, row, col)
                        .map(|cell| find_cell_value_text(&cell.value))
                        .unwrap_or_default(),
                );
            }
            None
        }
        Some(ReferenceTarget::Array(array)) => array.values.get(index).and_then(om_value_text),
        Some(ReferenceTarget::Value(value)) if index == 0 => Some(find_cell_value_text(value)),
        _ => None,
    }
}

fn chart_source_full_category_is_filtered(source: &ChartSourceExpr, index: usize) -> bool {
    let Some(full_reference) = source.full_reference.as_ref() else {
        return false;
    };
    let Some(cell) = chart_reference_target_cell_for_index(full_reference.resolved.as_ref(), index)
    else {
        return false;
    };
    !chart_reference_target_contains_cell(source.resolved.as_ref(), cell)
}

fn chart_reference_target_cell_for_index(
    target: Option<&ReferenceTarget>,
    mut index: usize,
) -> Option<(SheetId, u32, u32)> {
    let Some(ReferenceTarget::Range(range)) = target else {
        return None;
    };
    for area in range.areas() {
        let cell_count = chart_range_area_point_count(area);
        if index >= cell_count {
            index -= cell_count;
            continue;
        }
        let SheetScope::Single(sheet_id) = area.scope else {
            return None;
        };
        let row_offset = index / area.rect.width() as usize;
        let col_offset = index % area.rect.width() as usize;
        return Some((
            sheet_id,
            area.rect.row_first + row_offset as u32,
            area.rect.col_first + col_offset as u32,
        ));
    }
    None
}

fn chart_range_area_point_count(area: &RangeArea) -> usize {
    area.checked_cell_count_usize().unwrap_or(usize::MAX)
}

fn chart_reference_target_contains_cell(
    target: Option<&ReferenceTarget>,
    (sheet_id, row, col): (SheetId, u32, u32),
) -> bool {
    let Some(ReferenceTarget::Range(range)) = target else {
        return false;
    };
    range.areas().iter().any(|area| {
        area.scope == SheetScope::Single(sheet_id)
            && area.rect.row_first <= row
            && row <= area.rect.row_last
            && area.rect.col_first <= col
            && col <= area.rect.col_last
    })
}

fn om_value_text(value: &OmValue) -> Option<String> {
    match value {
        OmValue::Missing | OmValue::Empty | OmValue::Null => Some(String::new()),
        OmValue::Bool(true) => Some("TRUE".to_string()),
        OmValue::Bool(false) => Some("FALSE".to_string()),
        OmValue::Number(number) => Some(format_find_number(*number)),
        OmValue::Text(text) => Some(text.clone()),
        OmValue::Error(error) => Some(formula_cell_error_text(error).to_string()),
        OmValue::Object(_) | OmValue::Array(_) => None,
    }
}

fn chart_number_xml_value(value: f64) -> String {
    if value.fract() == 0.0 {
        format!("{value:.0}")
    } else {
        value.to_string()
    }
}

fn preflight_chart_model_xml(runtime: &RuntimeWorkbook, chart: &ChartModel) -> OmResult<()> {
    let source_xml = if let Some(chart_part_uri) = chart.raw_part_uri.as_deref() {
        Some(
            runtime
                .loaded
                .package
                .part(chart_part_uri)
                .ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::InvalidState,
                        format!("dirty chart part is missing: {chart_part_uri}"),
                    )
                })?
                .bytes
                .as_slice(),
        )
    } else {
        None
    };
    encode_chart_model_xml(source_xml, chart)?;
    Ok(())
}

fn chart_type_from_excel_value(value: i32) -> OmResult<ChartType> {
    match value {
        XL_AREA => Ok(ChartType::Area),
        XL_3D_AREA => Ok(ChartType::Area3D),
        XL_AREA_STACKED => Ok(ChartType::AreaStacked),
        XL_3D_AREA_STACKED => Ok(ChartType::Area3DStacked),
        XL_AREA_STACKED_100 => Ok(ChartType::AreaStacked100),
        XL_3D_AREA_STACKED_100 => Ok(ChartType::Area3DStacked100),
        XL_BAR_CLUSTERED => Ok(ChartType::Bar),
        XL_3D_BAR_CLUSTERED => Ok(ChartType::Bar3DClustered),
        XL_BAR_STACKED => Ok(ChartType::BarStacked),
        XL_3D_BAR_STACKED => Ok(ChartType::Bar3DStacked),
        XL_BAR_STACKED_100 => Ok(ChartType::BarStacked100),
        XL_3D_BAR_STACKED_100 => Ok(ChartType::Bar3DStacked100),
        XL_COLUMN_CLUSTERED => Ok(ChartType::Column),
        XL_3D_COLUMN => Ok(ChartType::Column3D),
        XL_3D_COLUMN_CLUSTERED => Ok(ChartType::Column3DClustered),
        XL_COLUMN_STACKED => Ok(ChartType::ColumnStacked),
        XL_3D_COLUMN_STACKED => Ok(ChartType::Column3DStacked),
        XL_COLUMN_STACKED_100 => Ok(ChartType::ColumnStacked100),
        XL_3D_COLUMN_STACKED_100 => Ok(ChartType::Column3DStacked100),
        XL_LINE => Ok(ChartType::Line),
        XL_3D_LINE => Ok(ChartType::Line3D),
        XL_LINE_MARKERS => Ok(ChartType::LineMarkers),
        XL_LINE_MARKERS_STACKED => Ok(ChartType::LineMarkersStacked),
        XL_LINE_MARKERS_STACKED_100 => Ok(ChartType::LineMarkersStacked100),
        XL_LINE_STACKED => Ok(ChartType::LineStacked),
        XL_LINE_STACKED_100 => Ok(ChartType::LineStacked100),
        XL_XY_SCATTER => Ok(ChartType::Scatter),
        XL_XY_SCATTER_LINES => Ok(ChartType::ScatterLines),
        XL_XY_SCATTER_LINES_NO_MARKERS => Ok(ChartType::ScatterLinesNoMarkers),
        XL_XY_SCATTER_SMOOTH => Ok(ChartType::ScatterSmooth),
        XL_XY_SCATTER_SMOOTH_NO_MARKERS => Ok(ChartType::ScatterSmoothNoMarkers),
        XL_BUBBLE => Ok(ChartType::Bubble),
        XL_BUBBLE_3D_EFFECT => Ok(ChartType::Bubble3DEffect),
        XL_DOUGHNUT => Ok(ChartType::Doughnut),
        XL_DOUGHNUT_EXPLODED => Ok(ChartType::DoughnutExploded),
        XL_PIE => Ok(ChartType::Pie),
        XL_3D_PIE => Ok(ChartType::Pie3D),
        XL_PIE_EXPLODED => Ok(ChartType::PieExploded),
        XL_3D_PIE_EXPLODED => Ok(ChartType::Pie3DExploded),
        XL_PIE_OF_PIE => Ok(ChartType::PieOfPie),
        XL_BAR_OF_PIE => Ok(ChartType::BarOfPie),
        XL_RADAR => Ok(ChartType::Radar),
        XL_RADAR_MARKERS => Ok(ChartType::RadarMarkers),
        XL_RADAR_FILLED => Ok(ChartType::RadarFilled),
        XL_STOCK_HLC => Ok(ChartType::StockHLC),
        XL_STOCK_OHLC => Ok(ChartType::StockOHLC),
        XL_STOCK_VHLC => Ok(ChartType::StockVHLC),
        XL_STOCK_VOHLC => Ok(ChartType::StockVOHLC),
        XL_SURFACE => Ok(ChartType::Surface),
        XL_SURFACE_WIREFRAME => Ok(ChartType::SurfaceWireframe),
        XL_SURFACE_TOP_VIEW => Ok(ChartType::SurfaceTopView),
        XL_SURFACE_TOP_VIEW_WIREFRAME => Ok(ChartType::SurfaceTopViewWireframe),
        XL_CYLINDER_COL => Ok(ChartType::CylinderColumn),
        XL_CYLINDER_COL_CLUSTERED => Ok(ChartType::CylinderColumnClustered),
        XL_CYLINDER_COL_STACKED => Ok(ChartType::CylinderColumnStacked),
        XL_CYLINDER_COL_STACKED_100 => Ok(ChartType::CylinderColumnStacked100),
        XL_CYLINDER_BAR_CLUSTERED => Ok(ChartType::CylinderBarClustered),
        XL_CYLINDER_BAR_STACKED => Ok(ChartType::CylinderBarStacked),
        XL_CYLINDER_BAR_STACKED_100 => Ok(ChartType::CylinderBarStacked100),
        XL_CONE_COL => Ok(ChartType::ConeColumn),
        XL_CONE_COL_CLUSTERED => Ok(ChartType::ConeColumnClustered),
        XL_CONE_COL_STACKED => Ok(ChartType::ConeColumnStacked),
        XL_CONE_COL_STACKED_100 => Ok(ChartType::ConeColumnStacked100),
        XL_CONE_BAR_CLUSTERED => Ok(ChartType::ConeBarClustered),
        XL_CONE_BAR_STACKED => Ok(ChartType::ConeBarStacked),
        XL_CONE_BAR_STACKED_100 => Ok(ChartType::ConeBarStacked100),
        XL_PYRAMID_COL => Ok(ChartType::PyramidColumn),
        XL_PYRAMID_COL_CLUSTERED => Ok(ChartType::PyramidColumnClustered),
        XL_PYRAMID_COL_STACKED => Ok(ChartType::PyramidColumnStacked),
        XL_PYRAMID_COL_STACKED_100 => Ok(ChartType::PyramidColumnStacked100),
        XL_PYRAMID_BAR_CLUSTERED => Ok(ChartType::PyramidBarClustered),
        XL_PYRAMID_BAR_STACKED => Ok(ChartType::PyramidBarStacked),
        XL_PYRAMID_BAR_STACKED_100 => Ok(ChartType::PyramidBarStacked100),
        _ => Err(OmError::unsupported(
            "XlChartType supports area, bar, column, line, scatter, bubble, doughnut, pie, radar, stock, surface, and shaped 3D chart types",
        )),
    }
}

fn chart_type_to_excel_value(chart_type: &ChartType) -> OmResult<i32> {
    match chart_type {
        ChartType::Area => Ok(XL_AREA),
        ChartType::Area3D => Ok(XL_3D_AREA),
        ChartType::AreaStacked => Ok(XL_AREA_STACKED),
        ChartType::Area3DStacked => Ok(XL_3D_AREA_STACKED),
        ChartType::AreaStacked100 => Ok(XL_AREA_STACKED_100),
        ChartType::Area3DStacked100 => Ok(XL_3D_AREA_STACKED_100),
        ChartType::Bar => Ok(XL_BAR_CLUSTERED),
        ChartType::Bar3DClustered => Ok(XL_3D_BAR_CLUSTERED),
        ChartType::BarStacked => Ok(XL_BAR_STACKED),
        ChartType::Bar3DStacked => Ok(XL_3D_BAR_STACKED),
        ChartType::BarStacked100 => Ok(XL_BAR_STACKED_100),
        ChartType::Bar3DStacked100 => Ok(XL_3D_BAR_STACKED_100),
        ChartType::Column => Ok(XL_COLUMN_CLUSTERED),
        ChartType::Column3D => Ok(XL_3D_COLUMN),
        ChartType::Column3DClustered => Ok(XL_3D_COLUMN_CLUSTERED),
        ChartType::ColumnStacked => Ok(XL_COLUMN_STACKED),
        ChartType::Column3DStacked => Ok(XL_3D_COLUMN_STACKED),
        ChartType::ColumnStacked100 => Ok(XL_COLUMN_STACKED_100),
        ChartType::Column3DStacked100 => Ok(XL_3D_COLUMN_STACKED_100),
        ChartType::Line => Ok(XL_LINE),
        ChartType::Line3D => Ok(XL_3D_LINE),
        ChartType::LineMarkers => Ok(XL_LINE_MARKERS),
        ChartType::LineMarkersStacked => Ok(XL_LINE_MARKERS_STACKED),
        ChartType::LineMarkersStacked100 => Ok(XL_LINE_MARKERS_STACKED_100),
        ChartType::LineStacked => Ok(XL_LINE_STACKED),
        ChartType::LineStacked100 => Ok(XL_LINE_STACKED_100),
        ChartType::Scatter => Ok(XL_XY_SCATTER),
        ChartType::ScatterLines => Ok(XL_XY_SCATTER_LINES),
        ChartType::ScatterLinesNoMarkers => Ok(XL_XY_SCATTER_LINES_NO_MARKERS),
        ChartType::ScatterSmooth => Ok(XL_XY_SCATTER_SMOOTH),
        ChartType::ScatterSmoothNoMarkers => Ok(XL_XY_SCATTER_SMOOTH_NO_MARKERS),
        ChartType::Bubble => Ok(XL_BUBBLE),
        ChartType::Bubble3DEffect => Ok(XL_BUBBLE_3D_EFFECT),
        ChartType::Doughnut => Ok(XL_DOUGHNUT),
        ChartType::DoughnutExploded => Ok(XL_DOUGHNUT_EXPLODED),
        ChartType::Pie => Ok(XL_PIE),
        ChartType::Pie3D => Ok(XL_3D_PIE),
        ChartType::PieExploded => Ok(XL_PIE_EXPLODED),
        ChartType::Pie3DExploded => Ok(XL_3D_PIE_EXPLODED),
        ChartType::PieOfPie => Ok(XL_PIE_OF_PIE),
        ChartType::BarOfPie => Ok(XL_BAR_OF_PIE),
        ChartType::Radar => Ok(XL_RADAR),
        ChartType::RadarMarkers => Ok(XL_RADAR_MARKERS),
        ChartType::RadarFilled => Ok(XL_RADAR_FILLED),
        ChartType::StockHLC => Ok(XL_STOCK_HLC),
        ChartType::StockOHLC => Ok(XL_STOCK_OHLC),
        ChartType::StockVHLC => Ok(XL_STOCK_VHLC),
        ChartType::StockVOHLC => Ok(XL_STOCK_VOHLC),
        ChartType::Surface => Ok(XL_SURFACE),
        ChartType::SurfaceWireframe => Ok(XL_SURFACE_WIREFRAME),
        ChartType::SurfaceTopView => Ok(XL_SURFACE_TOP_VIEW),
        ChartType::SurfaceTopViewWireframe => Ok(XL_SURFACE_TOP_VIEW_WIREFRAME),
        ChartType::CylinderColumn => Ok(XL_CYLINDER_COL),
        ChartType::CylinderColumnClustered => Ok(XL_CYLINDER_COL_CLUSTERED),
        ChartType::CylinderColumnStacked => Ok(XL_CYLINDER_COL_STACKED),
        ChartType::CylinderColumnStacked100 => Ok(XL_CYLINDER_COL_STACKED_100),
        ChartType::CylinderBarClustered => Ok(XL_CYLINDER_BAR_CLUSTERED),
        ChartType::CylinderBarStacked => Ok(XL_CYLINDER_BAR_STACKED),
        ChartType::CylinderBarStacked100 => Ok(XL_CYLINDER_BAR_STACKED_100),
        ChartType::ConeColumn => Ok(XL_CONE_COL),
        ChartType::ConeColumnClustered => Ok(XL_CONE_COL_CLUSTERED),
        ChartType::ConeColumnStacked => Ok(XL_CONE_COL_STACKED),
        ChartType::ConeColumnStacked100 => Ok(XL_CONE_COL_STACKED_100),
        ChartType::ConeBarClustered => Ok(XL_CONE_BAR_CLUSTERED),
        ChartType::ConeBarStacked => Ok(XL_CONE_BAR_STACKED),
        ChartType::ConeBarStacked100 => Ok(XL_CONE_BAR_STACKED_100),
        ChartType::PyramidColumn => Ok(XL_PYRAMID_COL),
        ChartType::PyramidColumnClustered => Ok(XL_PYRAMID_COL_CLUSTERED),
        ChartType::PyramidColumnStacked => Ok(XL_PYRAMID_COL_STACKED),
        ChartType::PyramidColumnStacked100 => Ok(XL_PYRAMID_COL_STACKED_100),
        ChartType::PyramidBarClustered => Ok(XL_PYRAMID_BAR_CLUSTERED),
        ChartType::PyramidBarStacked => Ok(XL_PYRAMID_BAR_STACKED),
        ChartType::PyramidBarStacked100 => Ok(XL_PYRAMID_BAR_STACKED_100),
        ChartType::Unknown => Err(OmError::unsupported(
            "Chart.ChartType is unavailable for unknown chart types",
        )),
        ChartType::Unsupported(name) => Err(OmError::unsupported(format!(
            "Chart.ChartType is unavailable for unsupported chart type {name}"
        ))),
    }
}

fn default_chart_axes() -> Vec<AxisModel> {
    let mut axes = vec![
        default_chart_axis(Some("10".to_string()), ChartAxisKind::Category),
        default_chart_axis(Some("20".to_string()), ChartAxisKind::Value),
    ];
    reconcile_chart_axis_crossings(&mut axes);
    axes
}

fn default_chart_axes_for_type(chart_type: &ChartType) -> Vec<AxisModel> {
    if !chart_type_has_axes(chart_type) {
        return Vec::new();
    }
    if matches!(
        chart_type,
        ChartType::Scatter
            | ChartType::ScatterLines
            | ChartType::ScatterLinesNoMarkers
            | ChartType::ScatterSmooth
            | ChartType::ScatterSmoothNoMarkers
            | ChartType::Bubble
            | ChartType::Bubble3DEffect
    ) {
        let mut axes = vec![
            default_chart_axis(Some("10".to_string()), ChartAxisKind::Value),
            default_chart_axis(Some("20".to_string()), ChartAxisKind::Value),
        ];
        axes[0].cross_axis_raw_id = Some("20".to_string());
        axes[1].cross_axis_raw_id = Some("10".to_string());
        return axes;
    }
    default_chart_axes()
}

fn default_chart_axis(raw_id: Option<String>, kind: ChartAxisKind) -> AxisModel {
    AxisModel {
        raw_id,
        cross_axis_raw_id: None,
        deleted: None,
        kind,
        axis_group: ChartAxisGroup::Primary,
        title: None,
        has_major_gridlines: None,
        has_minor_gridlines: None,
        major_tick_mark: None,
        minor_tick_mark: None,
        tick_label_position: None,
        tick_label_number_format: None,
        tick_label_number_format_linked: None,
        tick_label_spacing: None,
        tick_mark_spacing: None,
        axis_between_categories: None,
        category_type_auto: None,
        base_unit: None,
        major_unit_scale: None,
        minor_unit_scale: None,
        display_unit: None,
        has_display_unit_label: None,
        display_unit_label: None,
        reverse_plot_order: None,
        scale_type: None,
        log_base: None,
        crosses: None,
        crosses_at: None,
        minimum_scale: None,
        maximum_scale: None,
        major_unit: None,
        minor_unit: None,
    }
}

fn ensure_chart_axis(
    chart: &mut ChartModel,
    kind: ChartAxisKind,
    axis_group: ChartAxisGroup,
    preferred_axis_id: u32,
) -> bool {
    if let Some(axis) = chart.axes.iter_mut().find(|axis| {
        axis.axis_group == axis_group
            && (axis.kind == kind
                || (matches!(kind, ChartAxisKind::Category | ChartAxisKind::Date)
                    && matches!(axis.kind, ChartAxisKind::Category | ChartAxisKind::Date)))
    }) {
        if axis.deleted == Some(true) {
            axis.deleted = Some(false);
            return true;
        }
        return false;
    }
    let axis_id = next_chart_axis_raw_id(chart, preferred_axis_id);
    let mut axis = default_chart_axis(Some(axis_id), kind);
    axis.axis_group = axis_group;
    chart.axes.push(axis);
    true
}

fn next_chart_axis_raw_id(chart: &ChartModel, preferred_axis_id: u32) -> String {
    let used_axis_ids = chart
        .axes
        .iter()
        .filter_map(|axis| axis.raw_id.as_deref())
        .collect::<BTreeSet<_>>();
    let mut axis_id = preferred_axis_id;
    while used_axis_ids.contains(axis_id.to_string().as_str()) {
        axis_id += 10;
    }
    axis_id.to_string()
}

fn reconcile_chart_axis_crossings(axes: &mut [AxisModel]) -> bool {
    let mut changed = false;
    for axis_index in 0..axes.len() {
        let target = chart_axis_cross_target_id(axes, &axes[axis_index]);
        if axes[axis_index].cross_axis_raw_id != target {
            axes[axis_index].cross_axis_raw_id = target;
            changed = true;
        }
    }
    changed
}

fn chart_axis_cross_target_id(axes: &[AxisModel], axis: &AxisModel) -> Option<String> {
    if let Some(axis_id) = axis.cross_axis_raw_id.as_ref()
        && axes
            .iter()
            .any(|candidate| candidate.raw_id.as_ref() == Some(axis_id))
    {
        return Some(axis_id.clone());
    }
    match axis.kind {
        ChartAxisKind::Value => axes
            .iter()
            .find(|candidate| {
                candidate.axis_group == axis.axis_group
                    && matches!(
                        candidate.kind,
                        ChartAxisKind::Category | ChartAxisKind::Date
                    )
            })
            .or_else(|| {
                axes.iter().find(|candidate| {
                    candidate.axis_group == ChartAxisGroup::Primary
                        && matches!(
                            candidate.kind,
                            ChartAxisKind::Category | ChartAxisKind::Date
                        )
                })
            }),
        ChartAxisKind::Category | ChartAxisKind::Date | ChartAxisKind::Series => axes
            .iter()
            .find(|candidate| {
                candidate.axis_group == axis.axis_group && candidate.kind == ChartAxisKind::Value
            })
            .or_else(|| {
                axes.iter().find(|candidate| {
                    candidate.axis_group == ChartAxisGroup::Primary
                        && candidate.kind == ChartAxisKind::Value
                })
            })
            .or_else(|| {
                axes.iter()
                    .find(|candidate| candidate.kind == ChartAxisKind::Value)
            }),
    }
    .and_then(|target| target.raw_id.clone())
}

fn normalize_volume_stock_chart(chart: &mut ChartModel) -> bool {
    if !chart_type_is_volume_stock(&chart.chart_type) {
        return false;
    }
    let mut ordered_series = chart
        .series
        .iter()
        .enumerate()
        .map(|(index, series)| (series.order.unwrap_or(index as u32), index))
        .collect::<Vec<_>>();
    ordered_series.sort_by_key(|(order, index)| (*order, *index));
    let volume_series_index = ordered_series.first().map(|(_, index)| *index);
    let mut changed = false;
    for (series_index, series) in chart.series.iter_mut().enumerate() {
        let axis_group = if Some(series_index) == volume_series_index {
            ChartAxisGroup::Primary
        } else {
            ChartAxisGroup::Secondary
        };
        if series.axis_group != axis_group {
            series.axis_group = axis_group;
            changed = true;
        }
    }
    changed |= ensure_chart_axis(chart, ChartAxisKind::Category, ChartAxisGroup::Primary, 10);
    changed |= ensure_chart_axis(chart, ChartAxisKind::Value, ChartAxisGroup::Primary, 20);
    changed |= ensure_chart_axis(chart, ChartAxisKind::Value, ChartAxisGroup::Secondary, 50);
    changed |= reconcile_chart_axis_crossings(&mut chart.axes);
    changed
}

fn reconcile_loaded_volume_stock_group_membership(chart: &mut ChartModel) -> OmResult<()> {
    if !chart_type_is_volume_stock(&chart.chart_type) || chart.groups.is_empty() {
        return Ok(());
    }
    let expected_series_count = volume_stock_series_count(&chart.chart_type)
        .expect("volume-stock chart types have a fixed series count");
    if chart.series.len() != expected_series_count {
        return Err(OmError::invalid_argument(format!(
            "loaded volume-stock SetSourceData requires exactly {expected_series_count} series"
        )));
    }
    if chart.groups.len() != 2
        || chart.groups[0].axis_group != ChartAxisGroup::Primary
        || chart.groups[1].axis_group != ChartAxisGroup::Secondary
        || chart.groups[0].chart_type != ChartType::Column
        || !matches!(
            chart.groups[1].chart_type,
            ChartType::StockHLC | ChartType::StockOHLC
        )
    {
        return Err(OmError::unsupported(
            "loaded volume-stock chart group topology is not recognized",
        ));
    }
    let membership = chart
        .series
        .iter()
        .map(|series| {
            let raw_index = series.raw_index.ok_or_else(|| {
                OmError::new(
                    OmErrorCode::InvalidState,
                    "loaded volume-stock series has no stable c:idx identity",
                )
            })?;
            Ok((series.axis_group, raw_index))
        })
        .collect::<OmResult<Vec<_>>>()?;
    for group in &mut chart.groups {
        group.series_raw_indices.clear();
    }
    for (axis_group, raw_index) in membership {
        let group_index = match axis_group {
            ChartAxisGroup::Primary => 0,
            ChartAxisGroup::Secondary => 1,
        };
        chart.groups[group_index].series_raw_indices.push(raw_index);
    }
    chart.series_topology_dirty = true;
    Ok(())
}

fn chart_object_placement_value(placement: &ObjectPlacement) -> OmResult<i32> {
    match placement {
        ObjectPlacement::MoveAndSize => Ok(XL_MOVE_AND_SIZE),
        ObjectPlacement::MoveOnly => Ok(XL_MOVE),
        ObjectPlacement::FreeFloating => Ok(XL_FREE_FLOATING),
        ObjectPlacement::Unknown => Err(OmError::unsupported(
            "ChartObject.Placement is unavailable for unknown drawing placement",
        )),
    }
}

fn chart_source_expr_for_range(
    workbook_id: WorkbookId,
    sheet_id: SheetId,
    rect: Rect,
    worksheet_name: &str,
) -> OmResult<ChartSourceExpr> {
    chart_source_expr_for_range_areas(
        workbook_id,
        vec![(sheet_id, rect, worksheet_name.to_string())],
    )
}

fn chart_source_expr_for_range_areas(
    workbook_id: WorkbookId,
    areas: Vec<(SheetId, Rect, String)>,
) -> OmResult<ChartSourceExpr> {
    let mut raw_parts = Vec::with_capacity(areas.len());
    let mut range_areas = Vec::with_capacity(areas.len());
    for (sheet_id, rect, worksheet_name) in areas {
        raw_parts.push(format!(
            "{}{}",
            formula_sheet_address_qualifier(&worksheet_name),
            format_rect_address_with_flags(rect, true, true)
        ));
        range_areas.push(RangeArea::new(SheetScope::Single(sheet_id), rect)?);
    }

    Ok(ChartSourceExpr {
        raw: FormulaSource {
            text: raw_parts.join(","),
            is_r1c1: false,
        },
        resolved: Some(ReferenceTarget::Range(RangeSet::new(
            workbook_id,
            range_areas,
        )?)),
        full_reference: None,
        cache: None,
        dirty: true,
    })
}

fn chart_source_expr_text(source: Option<&excel_model::ChartSourceExpr>) -> Option<String> {
    source.map(|source| {
        if source.raw.text.starts_with('=') {
            source.raw.text.clone()
        } else {
            format!("={}", source.raw.text)
        }
    })
}

fn series_formula_text(series: &SeriesModel, series_index: usize) -> String {
    let formula_arg_text = |source: Option<&excel_model::ChartSourceExpr>| {
        source.map(|source| {
            let text = source.raw.text.trim_start_matches('=').to_string();
            let mut in_string = false;
            let mut in_quote = false;
            let mut depth = 0usize;
            let mut has_top_level_comma = false;
            let mut chars = text.chars().peekable();
            while let Some(ch) = chars.next() {
                match ch {
                    '"' if !in_quote => {
                        if in_string && chars.peek() == Some(&'"') {
                            chars.next();
                        } else {
                            in_string = !in_string;
                        }
                    }
                    '\'' if !in_string => {
                        if in_quote && chars.peek() == Some(&'\'') {
                            chars.next();
                        } else {
                            in_quote = !in_quote;
                        }
                    }
                    '(' | '{' if !in_string && !in_quote => depth += 1,
                    ')' | '}' if !in_string && !in_quote && depth > 0 => depth -= 1,
                    ',' if !in_string && !in_quote && depth == 0 => {
                        has_top_level_comma = true;
                        break;
                    }
                    _ => {}
                }
            }
            if has_top_level_comma {
                format!("({text})")
            } else {
                text
            }
        })
    };
    let name = formula_arg_text(series.name.as_ref()).unwrap_or_default();
    let x_values = formula_arg_text(series.x_values.as_ref()).unwrap_or_default();
    let values = formula_arg_text(series.values.as_ref()).unwrap_or_default();
    let order = series_plot_order(series, series_index);
    if let Some(bubble_size) = formula_arg_text(series.bubble_size.as_ref()) {
        format!("=SERIES({name},{x_values},{values},{order},{bubble_size})")
    } else {
        format!("=SERIES({name},{x_values},{values},{order})")
    }
}

fn series_plot_order(series: &SeriesModel, series_index: usize) -> u32 {
    series
        .order
        .map(|order| order + 1)
        .unwrap_or((series_index + 1) as u32)
}

fn update_series_plot_order(
    series: &mut [SeriesModel],
    series_index: usize,
    plot_order: u32,
) -> bool {
    let mut ordered_indices = series
        .iter()
        .enumerate()
        .map(|(index, series)| (series.order.unwrap_or(index as u32), index))
        .collect::<Vec<_>>();
    ordered_indices.sort_by_key(|(order, index)| (*order, *index));
    let Some(current_position) = ordered_indices
        .iter()
        .position(|(_, index)| *index == series_index)
    else {
        return false;
    };
    let target_position = plot_order as usize - 1;
    let moved = ordered_indices.remove(current_position);
    ordered_indices.insert(target_position, moved);

    let mut changed = false;
    for (position, (_, index)) in ordered_indices.into_iter().enumerate() {
        let order = position as u32;
        if series[index].order != Some(order) {
            series[index].order = Some(order);
            changed = true;
        }
    }
    changed
}

fn runtime_object_owner(object: RuntimeObjectKind) -> Option<WorkbookHandle> {
    match object {
        RuntimeObjectKind::Application
        | RuntimeObjectKind::WorksheetFunction
        | RuntimeObjectKind::WorkbooksCollection => None,
        RuntimeObjectKind::Workbook { workbook }
        | RuntimeObjectKind::WorksheetsCollection { workbook, .. }
        | RuntimeObjectKind::Worksheet { workbook, .. }
        | RuntimeObjectKind::Range { workbook, .. }
        | RuntimeObjectKind::Areas { workbook, .. }
        | RuntimeObjectKind::Names { workbook, .. }
        | RuntimeObjectKind::Name { workbook, .. }
        | RuntimeObjectKind::ChartObjects { workbook, .. }
        | RuntimeObjectKind::ChartObject { workbook, .. }
        | RuntimeObjectKind::ShapeRange { workbook, .. }
        | RuntimeObjectKind::Chart { workbook, .. }
        | RuntimeObjectKind::ChartArea { workbook, .. }
        | RuntimeObjectKind::PlotArea { workbook, .. }
        | RuntimeObjectKind::ChartTitle { workbook, .. }
        | RuntimeObjectKind::Legend { workbook, .. }
        | RuntimeObjectKind::LegendEntries { workbook, .. }
        | RuntimeObjectKind::LegendEntry { workbook, .. }
        | RuntimeObjectKind::LegendKey { workbook, .. }
        | RuntimeObjectKind::DataTable { workbook, .. }
        | RuntimeObjectKind::ChartFormat { workbook, .. }
        | RuntimeObjectKind::Adjustments { workbook, .. }
        | RuntimeObjectKind::ChartFormatChild { workbook, .. }
        | RuntimeObjectKind::PictureCrop { workbook, .. }
        | RuntimeObjectKind::Border { workbook, .. }
        | RuntimeObjectKind::DataLabels { workbook, .. }
        | RuntimeObjectKind::LeaderLines { workbook, .. }
        | RuntimeObjectKind::DataLabel { workbook, .. }
        | RuntimeObjectKind::ChartGroups { workbook, .. }
        | RuntimeObjectKind::ChartGroup { workbook, .. }
        | RuntimeObjectKind::ChartGroupLines { workbook, .. }
        | RuntimeObjectKind::CategoryCollection { workbook, .. }
        | RuntimeObjectKind::ChartCategory { workbook, .. }
        | RuntimeObjectKind::Axes { workbook, .. }
        | RuntimeObjectKind::Axis { workbook, .. }
        | RuntimeObjectKind::TickLabels { workbook, .. }
        | RuntimeObjectKind::AxisTitle { workbook, .. }
        | RuntimeObjectKind::DisplayUnitLabel { workbook, .. }
        | RuntimeObjectKind::Gridlines { workbook, .. }
        | RuntimeObjectKind::SeriesCollection { workbook, .. }
        | RuntimeObjectKind::Series { workbook, .. }
        | RuntimeObjectKind::Points { workbook, .. }
        | RuntimeObjectKind::Point { workbook, .. } => Some(workbook),
    }
}

fn runtime_name_scope(scope: RuntimeNamesScope) -> NameScope {
    match scope {
        RuntimeNamesScope::Workbook => NameScope::Workbook,
        RuntimeNamesScope::Worksheet(sheet_id) => NameScope::Worksheet(sheet_id),
    }
}

fn coerce_u32_arg(value: &OmValue, label: &str) -> OmResult<u32> {
    match value {
        OmValue::Number(number) => coerce_positive_index(*number, label),
        _ => Err(OmError::type_mismatch(format!("{label} must be numeric"))),
    }
}

fn chart_axis_group_from_excel_value(value: u32, label: &str) -> OmResult<ChartAxisGroup> {
    match value {
        XL_PRIMARY => Ok(ChartAxisGroup::Primary),
        XL_SECONDARY => Ok(ChartAxisGroup::Secondary),
        _ => Err(OmError::invalid_argument(format!(
            "{label} supports xlPrimary and xlSecondary"
        ))),
    }
}

fn chart_object_z_order_operation(command: &OmValue, surface: &str) -> OmResult<&'static str> {
    let OmValue::Number(command) = command else {
        return Err(OmError::type_mismatch(format!(
            "{surface}.ZOrder expects a numeric MsoZOrderCmd argument"
        )));
    };
    if !command.is_finite()
        || command.fract() != 0.0
        || *command < i32::MIN as f64
        || *command > i32::MAX as f64
    {
        return Err(OmError::invalid_argument(format!(
            "{surface}.ZOrder expects an integral MsoZOrderCmd argument"
        )));
    }
    match *command as i32 {
        MSO_BRING_TO_FRONT => Ok("BringToFront"),
        MSO_SEND_TO_BACK => Ok("SendToBack"),
        MSO_BRING_FORWARD => Ok("BringForward"),
        MSO_SEND_BACKWARD => Ok("SendBackward"),
        MSO_BRING_IN_FRONT_OF_TEXT | MSO_SEND_BEHIND_TEXT => Err(OmError::unsupported(format!(
            "{surface}.ZOrder text wrapping commands are not supported for chart objects"
        ))),
        _ => Err(OmError::invalid_argument(format!(
            "{surface}.ZOrder expects a supported MsoZOrderCmd value"
        ))),
    }
}

fn chart_group_axis_groups(chart: &ChartModel) -> Vec<ChartAxisGroup> {
    if chart_group_overlay_is_stable(chart) {
        return chart.groups.iter().map(|group| group.axis_group).collect();
    }
    if chart_type_is_volume_stock(&chart.chart_type) {
        return vec![ChartAxisGroup::Primary, ChartAxisGroup::Secondary];
    }
    let mut groups = Vec::new();
    if chart.series.is_empty()
        || chart
            .series
            .iter()
            .any(|series| series.axis_group == ChartAxisGroup::Primary)
    {
        groups.push(ChartAxisGroup::Primary);
    }
    if chart
        .series
        .iter()
        .any(|series| series.axis_group == ChartAxisGroup::Secondary)
    {
        groups.push(ChartAxisGroup::Secondary);
    }
    groups
}

fn chart_group_indices(chart: &ChartModel, shortcut: Option<ChartGroupShortcutKind>) -> Vec<usize> {
    chart_group_axis_groups(chart)
        .iter()
        .enumerate()
        .filter_map(|(index, _)| {
            shortcut
                .is_none_or(|shortcut| {
                    chart_group_chart_type(chart, index).is_ok_and(|chart_type| {
                        chart_type_matches_group_shortcut(&chart_type, shortcut)
                    })
                })
                .then_some(index)
        })
        .collect()
}

fn chart_type_matches_group_shortcut(
    chart_type: &ChartType,
    shortcut: ChartGroupShortcutKind,
) -> bool {
    match shortcut {
        ChartGroupShortcutKind::Area => matches!(
            chart_type,
            ChartType::Area
                | ChartType::Area3D
                | ChartType::AreaStacked
                | ChartType::Area3DStacked
                | ChartType::AreaStacked100
                | ChartType::Area3DStacked100
        ),
        ChartGroupShortcutKind::Bar => matches!(
            chart_type,
            ChartType::Bar
                | ChartType::Bar3DClustered
                | ChartType::BarStacked
                | ChartType::Bar3DStacked
                | ChartType::BarStacked100
                | ChartType::Bar3DStacked100
                | ChartType::CylinderBarClustered
                | ChartType::CylinderBarStacked
                | ChartType::CylinderBarStacked100
                | ChartType::ConeBarClustered
                | ChartType::ConeBarStacked
                | ChartType::ConeBarStacked100
                | ChartType::PyramidBarClustered
                | ChartType::PyramidBarStacked
                | ChartType::PyramidBarStacked100
        ),
        ChartGroupShortcutKind::Column => matches!(
            chart_type,
            ChartType::Column
                | ChartType::Column3D
                | ChartType::Column3DClustered
                | ChartType::ColumnStacked
                | ChartType::Column3DStacked
                | ChartType::ColumnStacked100
                | ChartType::Column3DStacked100
                | ChartType::CylinderColumn
                | ChartType::CylinderColumnClustered
                | ChartType::CylinderColumnStacked
                | ChartType::CylinderColumnStacked100
                | ChartType::ConeColumn
                | ChartType::ConeColumnClustered
                | ChartType::ConeColumnStacked
                | ChartType::ConeColumnStacked100
                | ChartType::PyramidColumn
                | ChartType::PyramidColumnClustered
                | ChartType::PyramidColumnStacked
                | ChartType::PyramidColumnStacked100
        ),
        ChartGroupShortcutKind::Doughnut => {
            matches!(
                chart_type,
                ChartType::Doughnut | ChartType::DoughnutExploded
            )
        }
        ChartGroupShortcutKind::Line => matches!(
            chart_type,
            ChartType::Line
                | ChartType::Line3D
                | ChartType::LineMarkers
                | ChartType::LineMarkersStacked
                | ChartType::LineMarkersStacked100
                | ChartType::LineStacked
                | ChartType::LineStacked100
        ),
        ChartGroupShortcutKind::Pie => matches!(
            chart_type,
            ChartType::Pie
                | ChartType::Pie3D
                | ChartType::PieExploded
                | ChartType::Pie3DExploded
                | ChartType::PieOfPie
                | ChartType::BarOfPie
        ),
        ChartGroupShortcutKind::Radar => matches!(
            chart_type,
            ChartType::Radar | ChartType::RadarMarkers | ChartType::RadarFilled
        ),
        ChartGroupShortcutKind::Surface => matches!(
            chart_type,
            ChartType::Surface
                | ChartType::SurfaceWireframe
                | ChartType::SurfaceTopView
                | ChartType::SurfaceTopViewWireframe
        ),
        ChartGroupShortcutKind::Scatter => matches!(
            chart_type,
            ChartType::Scatter
                | ChartType::ScatterLines
                | ChartType::ScatterLinesNoMarkers
                | ChartType::ScatterSmooth
                | ChartType::ScatterSmoothNoMarkers
        ),
    }
}

fn chart_group_axis_group(chart: &ChartModel, group_index: usize) -> OmResult<ChartAxisGroup> {
    chart_group_axis_groups(chart)
        .get(group_index)
        .copied()
        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "chart group not found"))
}

fn chart_group_chart_type(chart: &ChartModel, group_index: usize) -> OmResult<ChartType> {
    if chart_group_overlay_is_stable(chart)
        && let Some(group) = chart.groups.get(group_index)
    {
        return Ok(group.chart_type.clone());
    }
    Ok(chart_type_for_axis_group(
        chart,
        chart_group_axis_group(chart, group_index)?,
    ))
}

fn chart_group_overlay_is_stable(chart: &ChartModel) -> bool {
    if chart.groups.is_empty() {
        return false;
    }
    let mut series_by_raw_index = BTreeMap::<u32, ChartAxisGroup>::new();
    for series in &chart.series {
        let Some(raw_index) = series.raw_index else {
            return false;
        };
        if series_by_raw_index
            .insert(raw_index, series.axis_group)
            .is_some()
        {
            return false;
        }
    }
    let mut grouped_raw_indices = BTreeSet::new();
    for group in &chart.groups {
        for raw_index in &group.series_raw_indices {
            if !grouped_raw_indices.insert(*raw_index)
                || series_by_raw_index.get(raw_index) != Some(&group.axis_group)
            {
                return false;
            }
        }
    }
    grouped_raw_indices.len() == series_by_raw_index.len()
}

fn chart_group_index_for_series_raw_index(chart: &ChartModel, raw_index: u32) -> OmResult<usize> {
    let mut matches = chart
        .groups
        .iter()
        .enumerate()
        .filter_map(|(group_index, group)| {
            group
                .series_raw_indices
                .contains(&raw_index)
                .then_some(group_index)
        });
    let group_index = matches.next().ok_or_else(|| {
        OmError::new(
            OmErrorCode::InvalidState,
            format!("chart series c:idx {raw_index} has no owning chart group"),
        )
    })?;
    if matches.next().is_some() {
        return Err(OmError::new(
            OmErrorCode::InvalidState,
            format!("chart series c:idx {raw_index} belongs to multiple chart groups"),
        ));
    }
    Ok(group_index)
}

fn resolve_series_insert_group(
    chart: &ChartModel,
    axis_group: ChartAxisGroup,
    requested_group_index: Option<usize>,
) -> OmResult<Option<usize>> {
    if chart.groups.is_empty() {
        return Ok(None);
    }
    if chart_type_is_volume_stock(&chart.chart_type) {
        return Err(OmError::unsupported(
            "loaded volume-stock series topology changes require an atomic cardinality-preserving edit",
        ));
    }
    if !chart_group_overlay_is_stable(chart) {
        return Err(OmError::new(
            OmErrorCode::InvalidState,
            "loaded chart series-to-group partition is inconsistent",
        ));
    }
    let group_index = if let Some(group_index) = requested_group_index {
        let group = chart
            .groups
            .get(group_index)
            .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "target chart group not found"))?;
        if group.axis_group != axis_group {
            return Err(OmError::invalid_argument(
                "target chart group does not use the requested axis group",
            ));
        }
        group_index
    } else {
        chart
            .groups
            .iter()
            .position(|group| group.axis_group == axis_group)
            .ok_or_else(|| {
                OmError::unsupported(
                    "loaded chart has no existing group for the requested axis group",
                )
            })?
    };
    Ok(Some(group_index))
}

fn attach_series_to_chart_group(chart: &mut ChartModel, group_index: usize, raw_index: u32) {
    let group = &mut chart.groups[group_index];
    if !group.series_raw_indices.contains(&raw_index) {
        group.series_raw_indices.push(raw_index);
        chart.series_topology_dirty = true;
    }
}

fn detach_series_from_chart_group(chart: &mut ChartModel, raw_index: u32) -> OmResult<usize> {
    let group_index = chart_group_index_for_series_raw_index(chart, raw_index)?;
    chart.groups[group_index]
        .series_raw_indices
        .retain(|candidate| *candidate != raw_index);
    chart.series_topology_dirty = true;
    Ok(group_index)
}

fn prune_unreferenced_chart_axes(chart: &mut ChartModel, candidate_axis_ids: &[String]) -> bool {
    let remaining_axis_ids = chart
        .groups
        .iter()
        .flat_map(|group| group.axis_ids.iter())
        .collect::<BTreeSet<_>>();
    let candidate_axis_ids = candidate_axis_ids.iter().collect::<BTreeSet<_>>();
    let axis_count = chart.axes.len();
    chart.axes.retain(|axis| {
        axis.raw_id.as_ref().is_none_or(|axis_id| {
            !candidate_axis_ids.contains(axis_id) || remaining_axis_ids.contains(axis_id)
        })
    });
    let changed = chart.axes.len() != axis_count;
    if changed {
        reconcile_chart_axis_crossings(&mut chart.axes);
    }
    changed
}

fn prune_empty_chart_group(chart: &mut ChartModel, group_index: usize) -> (bool, bool) {
    if chart.groups.len() <= 1
        || chart
            .groups
            .get(group_index)
            .is_none_or(|group| !group.series_raw_indices.is_empty())
        || (chart.groups[group_index].axis_group == ChartAxisGroup::Primary
            && chart
                .groups
                .iter()
                .enumerate()
                .filter(|(index, _)| *index != group_index)
                .all(|(_, group)| group.axis_group == ChartAxisGroup::Secondary))
    {
        return (false, false);
    }
    let removed_group = chart.groups.remove(group_index);
    let axis_topology_changed =
        prune_unreferenced_chart_axes(chart, removed_group.axis_ids.as_slice());
    if chart.groups.len() == 1 {
        let group = chart.groups[0].clone();
        chart.chart_type = group.chart_type;
        chart.vary_by_categories = group.vary_by_categories;
        chart.gap_width = group.gap_width;
        chart.gap_depth = group.gap_depth;
        chart.overlap = group.overlap;
        chart.bar_shape = group.bar_shape;
        chart.has_series_lines = group.has_series_lines;
        chart.has_drop_lines = group.has_drop_lines;
        chart.has_hi_lo_lines = group.has_hi_lo_lines;
        chart.has_up_down_bars = group.has_up_down_bars;
        chart.first_slice_angle = group.first_slice_angle;
        chart.explosion = group.explosion;
        chart.bubble_scale = group.bubble_scale;
        chart.show_negative_bubbles = group.show_negative_bubbles;
        chart.has_3d_shading = group.has_3d_shading;
        chart.doughnut_hole_size = group.doughnut_hole_size;
        chart.second_plot_size = group.second_plot_size;
        chart.size_represents = group.size_represents;
        chart.split_type = group.split_type;
        chart.split_value = group.split_value;
        chart.data_labels = group.data_labels;
    }
    (true, axis_topology_changed)
}

fn ensure_loaded_chart_group_target_axes(
    chart: &mut ChartModel,
    source_group_index: usize,
    axis_group: ChartAxisGroup,
) -> OmResult<(Vec<String>, bool)> {
    let source_group = chart
        .groups
        .get(source_group_index)
        .ok_or_else(|| OmError::new(OmErrorCode::NotFound, "source chart group not found"))?;
    let source_chart_type = source_group.chart_type.clone();
    if axis_group == ChartAxisGroup::Secondary && chart_type_supports_3d_view(&source_chart_type) {
        return Err(OmError::invalid_argument(
            "3D chart groups can only use the primary axis group",
        ));
    }
    if !chart_type_has_axes(&source_chart_type) {
        return Err(OmError::unsupported(
            "AxisGroup is unavailable for chart types without axes",
        ));
    }
    let source_axis_ids = source_group.axis_ids.clone();
    let source_axes = source_axis_ids
        .iter()
        .map(|axis_id| {
            chart
                .axes
                .iter()
                .find(|axis| axis.raw_id.as_ref() == Some(axis_id))
                .map(|axis| axis.kind)
                .ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::InvalidState,
                        format!("loaded chart group references unknown axis {axis_id}"),
                    )
                })
        })
        .collect::<OmResult<Vec<_>>>()?;
    let mut axis_topology_changed = false;
    let source_uses_value_axis_pair = chart_type_uses_xy_values(&source_chart_type)
        && source_axes.len() == 2
        && source_axes.iter().all(|kind| *kind == ChartAxisKind::Value);
    let target_axis_ids = if source_uses_value_axis_pair {
        let bound_target_value_axis_ids = chart.groups.iter().find_map(|group| {
            (group.axis_group == axis_group
                && group.axis_ids.len() == 2
                && group.axis_ids.iter().all(|axis_id| {
                    chart.axes.iter().any(|axis| {
                        axis.raw_id.as_ref() == Some(axis_id)
                            && axis.axis_group == axis_group
                            && axis.kind == ChartAxisKind::Value
                    })
                }))
            .then(|| group.axis_ids.clone())
        });
        let target_value_axes = chart
            .axes
            .iter()
            .filter(|axis| axis.axis_group == axis_group && axis.kind == ChartAxisKind::Value)
            .collect::<Vec<_>>();
        if let Some(axis_ids) = bound_target_value_axis_ids {
            axis_ids
        } else if target_value_axes.is_empty() {
            let preferred_axis_ids = match axis_group {
                ChartAxisGroup::Primary => [10, 20],
                ChartAxisGroup::Secondary => [40, 50],
            };
            let first_axis_id = next_chart_axis_raw_id(chart, preferred_axis_ids[0]);
            let mut first_axis =
                default_chart_axis(Some(first_axis_id.clone()), ChartAxisKind::Value);
            first_axis.axis_group = axis_group;
            let first_axis_index = chart.axes.len();
            chart.axes.push(first_axis);
            let second_axis_id = next_chart_axis_raw_id(chart, preferred_axis_ids[1]);
            chart.axes[first_axis_index].cross_axis_raw_id = Some(second_axis_id.clone());
            let mut second_axis =
                default_chart_axis(Some(second_axis_id.clone()), ChartAxisKind::Value);
            second_axis.axis_group = axis_group;
            second_axis.cross_axis_raw_id = Some(first_axis_id.clone());
            chart.axes.push(second_axis);
            axis_topology_changed = true;
            reconcile_chart_axis_crossings(&mut chart.axes);
            vec![first_axis_id, second_axis_id]
        } else {
            if target_value_axes.len() != 2 {
                return Err(OmError::unsupported(
                    "moving a loaded XY chart group requires exactly two target value axes",
                ));
            }
            target_value_axes
                .into_iter()
                .map(|axis| {
                    axis.raw_id.clone().ok_or_else(|| {
                        OmError::new(
                            OmErrorCode::InvalidState,
                            "loaded XY target axis has no stable identity",
                        )
                    })
                })
                .collect::<OmResult<Vec<_>>>()?
        }
    } else {
        if source_axes
            .iter()
            .filter(|kind| **kind == ChartAxisKind::Value)
            .count()
            != 1
            || !source_axes
                .iter()
                .any(|kind| matches!(kind, ChartAxisKind::Category | ChartAxisKind::Date))
            || source_axes.contains(&ChartAxisKind::Series)
        {
            return Err(OmError::unsupported(
                "moving a loaded chart group requires one value axis and a category or date axis",
            ));
        }
        let preferred_value_axis_id = match axis_group {
            ChartAxisGroup::Primary => 20,
            ChartAxisGroup::Secondary => 50,
        };
        axis_topology_changed = ensure_chart_axis(
            chart,
            ChartAxisKind::Value,
            axis_group,
            preferred_value_axis_id,
        );
        if axis_topology_changed {
            axis_topology_changed |= reconcile_chart_axis_crossings(&mut chart.axes);
        }
        let target_value_axis_id = chart
            .axes
            .iter()
            .find(|axis| axis.axis_group == axis_group && axis.kind == ChartAxisKind::Value)
            .and_then(|axis| axis.raw_id.clone())
            .ok_or_else(|| {
                OmError::new(
                    OmErrorCode::InvalidState,
                    "target chart axis group has no value axis identity",
                )
            })?;
        source_axis_ids
            .iter()
            .zip(source_axes.iter())
            .map(
                |(source_axis_id, source_axis_kind)| match source_axis_kind {
                    ChartAxisKind::Value => Ok(target_value_axis_id.clone()),
                    ChartAxisKind::Category | ChartAxisKind::Date => Ok(chart
                        .axes
                        .iter()
                        .find(|axis| {
                            axis.axis_group == axis_group
                                && (axis.kind == *source_axis_kind
                                    || matches!(
                                        (axis.kind, source_axis_kind),
                                        (ChartAxisKind::Category, ChartAxisKind::Date)
                                            | (ChartAxisKind::Date, ChartAxisKind::Category)
                                    ))
                        })
                        .and_then(|axis| axis.raw_id.clone())
                        .unwrap_or_else(|| source_axis_id.clone())),
                    ChartAxisKind::Series => Err(OmError::unsupported(
                        "moving a loaded target series-axis group is not supported losslessly",
                    )),
                },
            )
            .collect::<OmResult<Vec<_>>>()?
    };
    Ok((target_axis_ids, axis_topology_changed))
}

fn move_series_to_chart_group(
    chart: &mut ChartModel,
    raw_index: u32,
    axis_group: ChartAxisGroup,
) -> OmResult<(bool, bool)> {
    if chart.groups.is_empty() {
        return Ok((false, false));
    }
    if chart_type_is_volume_stock(&chart.chart_type) {
        return Err(OmError::unsupported(
            "loaded volume-stock series group moves are not supported losslessly",
        ));
    }
    if !chart_group_overlay_is_stable(chart) {
        return Err(OmError::new(
            OmErrorCode::InvalidState,
            "loaded chart series-to-group partition is inconsistent",
        ));
    }
    let source_group_index = chart_group_index_for_series_raw_index(chart, raw_index)?;
    if chart.groups[source_group_index].axis_group == axis_group {
        return Ok((false, false));
    }
    let source_chart_type = chart.groups[source_group_index].chart_type.clone();
    let mut axis_topology_changed = false;
    let target_group_index =
        if let Some(group_index) = chart.groups.iter().position(|group| {
            group.axis_group == axis_group && group.chart_type == source_chart_type
        }) {
            group_index
        } else {
            let (target_axis_ids, changed) =
                ensure_loaded_chart_group_target_axes(chart, source_group_index, axis_group)?;
            axis_topology_changed |= changed;
            let mut new_group = chart.groups[source_group_index].clone();
            new_group.loaded_index = None;
            new_group.axis_group = axis_group;
            new_group.axis_ids = target_axis_ids;
            new_group.series_raw_indices.clear();
            new_group.dirty = true;
            let target_group_index = chart.groups.len();
            chart.groups.push(new_group);
            target_group_index
        };
    detach_series_from_chart_group(chart, raw_index)?;
    attach_series_to_chart_group(chart, target_group_index, raw_index);
    let (group_topology_changed, removed_axes) = prune_empty_chart_group(chart, source_group_index);
    Ok((
        axis_topology_changed || removed_axes,
        group_topology_changed,
    ))
}

fn chart_plot_by_from_optional_arg(value: Option<&OmValue>, label: &str) -> OmResult<Option<i32>> {
    match value {
        None => Ok(None),
        Some(value) if om_value_is_omitted(value) => Ok(None),
        Some(OmValue::Number(number)) => {
            if !number.is_finite()
                || number.fract() != 0.0
                || *number < i32::MIN as f64
                || *number > i32::MAX as f64
            {
                return Err(OmError::invalid_argument(format!(
                    "{label} expects an integer value when provided"
                )));
            }
            let plot_by = *number as i32;
            if !matches!(plot_by, XL_PLOT_BY_ROWS | XL_PLOT_BY_COLUMNS) {
                return Err(OmError::invalid_argument(format!(
                    "{label} supports xlRows and xlColumns"
                )));
            }
            Ok(Some(plot_by))
        }
        Some(_) => Err(OmError::type_mismatch(format!(
            "{label} expects a numeric value when provided"
        ))),
    }
}

fn coerce_i32_arg(value: &OmValue, label: impl AsRef<str>) -> OmResult<i32> {
    let label = label.as_ref();
    match value {
        OmValue::Number(number)
            if number.is_finite()
                && number.fract() == 0.0
                && *number >= i32::MIN as f64
                && *number <= i32::MAX as f64 =>
        {
            Ok(*number as i32)
        }
        OmValue::Number(_) => Err(OmError::invalid_argument(format!(
            "{label} must be an integer"
        ))),
        _ => Err(OmError::type_mismatch(format!("{label} must be numeric"))),
    }
}

fn coerce_chart_view_3d_integer(value: &OmValue, member: &str) -> OmResult<i32> {
    let OmValue::Number(number) = value else {
        return Err(OmError::type_mismatch(format!(
            "Chart.{member} expects a numeric value"
        )));
    };
    if !number.is_finite() {
        return Err(OmError::invalid_argument(format!(
            "Chart.{member} expects a finite numeric value"
        )));
    }
    let value = number.round();
    if value < i32::MIN as f64 || value > i32::MAX as f64 {
        return Err(OmError::invalid_argument(format!(
            "Chart.{member} value is out of range"
        )));
    }
    Ok(value as i32)
}

fn coerce_positive_index(value: f64, label: &str) -> OmResult<u32> {
    if !value.is_finite() || value.fract() != 0.0 || value < 1.0 || value > u32::MAX as f64 {
        return Err(OmError::invalid_argument(format!(
            "{label} must be a positive 1-based integer"
        )));
    }
    Ok(value as u32)
}

fn parse_cells_args(args: &[OmValue]) -> OmResult<(u32, u32)> {
    if args.len() != 2 {
        return Err(OmError::invalid_argument(
            "Worksheet.Cells expects row and column arguments",
        ));
    }
    let column = match &args[1] {
        OmValue::Number(number) => {
            let index = coerce_positive_index(*number, "Worksheet.Cells column")?;
            if index > EXCEL_MAX_COLUMN_INDEX {
                return Err(OmError::invalid_argument(
                    "Worksheet.Cells column is out of bounds",
                ));
            }
            index
        }
        OmValue::Text(reference) => {
            let reference = reference.trim().replace('$', "").to_ascii_uppercase();
            if reference.is_empty() || !reference.chars().all(|ch| ch.is_ascii_alphabetic()) {
                return Err(OmError::invalid_argument(
                    "Worksheet.Cells column text selector must be a column label like \"B\"",
                ));
            }

            let mut index = 0u32;
            for ch in reference.bytes() {
                index = index
                    .checked_mul(26)
                    .and_then(|value| value.checked_add((ch - b'A' + 1) as u32))
                    .ok_or_else(|| {
                        OmError::invalid_argument(
                            "Worksheet.Cells column text selector overflows column bounds",
                        )
                    })?;
            }
            if index > EXCEL_MAX_COLUMN_INDEX {
                return Err(OmError::invalid_argument(
                    "Worksheet.Cells column text selector is out of bounds",
                ));
            }
            index
        }
        _ => {
            return Err(OmError::type_mismatch(
                "Worksheet.Cells column must be numeric or a column label string",
            ));
        }
    };
    let row = coerce_u32_arg(&args[0], "Worksheet.Cells row")?;
    if row > EXCEL_MAX_ROW_INDEX {
        return Err(OmError::invalid_argument(
            "Worksheet.Cells row is out of bounds",
        ));
    }
    Ok((row, column))
}

fn coerce_optional_bool_arg(value: &OmValue, default: bool, label: &str) -> OmResult<bool> {
    match value {
        OmValue::Missing | OmValue::Empty | OmValue::Null => Ok(default),
        OmValue::Bool(value) => Ok(*value),
        _ => Err(OmError::type_mismatch(format!(
            "{label} must be boolean when provided"
        ))),
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum RangeAddressReferenceStyle {
    A1,
    R1C1,
}

fn coerce_optional_reference_style_arg(value: &OmValue) -> OmResult<RangeAddressReferenceStyle> {
    match value {
        OmValue::Missing | OmValue::Empty | OmValue::Null => Ok(RangeAddressReferenceStyle::A1),
        OmValue::Number(number) => {
            if !number.is_finite()
                || number.fract() != 0.0
                || *number < i32::MIN as f64
                || *number > i32::MAX as f64
            {
                return Err(OmError::invalid_argument(
                    "Range.Address ReferenceStyle expects an integral XlReferenceStyle value",
                ));
            }
            match *number as i32 {
                XL_A1 => Ok(RangeAddressReferenceStyle::A1),
                XL_R1C1 => Ok(RangeAddressReferenceStyle::R1C1),
                _ => Err(OmError::invalid_argument(
                    "Range.Address ReferenceStyle supports xlA1 and xlR1C1",
                )),
            }
        }
        _ => Err(OmError::type_mismatch(
            "Range.Address ReferenceStyle expects a numeric XlReferenceStyle value when provided",
        )),
    }
}

fn coerce_evaluate_expression_arg<'a>(args: &'a [OmValue], context: &str) -> OmResult<&'a str> {
    let [value] = args else {
        return Err(OmError::invalid_argument(format!(
            "{context} expects one formula text argument"
        )));
    };
    match value {
        OmValue::Text(expression) => Ok(expression),
        _ => Err(OmError::type_mismatch(format!(
            "{context} expects a formula text argument"
        ))),
    }
}

#[cfg(test)]
mod tests;
