use std::collections::{BTreeMap, BTreeSet};

use office_common::r1c1::{convert_formula_a1_to_r1c1, convert_formula_r1c1_to_a1};
use office_common::{
    CellValue, ChartId, DefinedName, DefinedNameId, DrawingId, ExcelLimits, FormulaSource,
    NameScope, NameValidationMode, ObjectPlacement, OmArray, OmError, OmErrorCode, OmResult,
    OmValue, OpaquePart, RangeRef, RangeSet, Rect, ReferenceShift, ReferenceTarget,
    RetargetBlocker, SharedBytes, SheetId, SheetKind, SheetMatch, SheetScope, SheetVisibility,
    StructuralAxis, StructuralShift, StyleId, WorkbookId, WorkbookModel, WorksheetModel,
    retarget_formula_references, retarget_unqualified_references,
};

mod cell_map;
mod charts;
mod colors;
mod conditional_formats;
mod copy_paths;
mod filters;
mod formats;
mod hyperlinks;
mod linked_books;
mod names;
mod notes;
mod page_setup;
mod pivots;
mod rect_index;
mod reference_changes;
mod row_deletions;
mod rules;
mod shared_formulas;
mod sheet_copies;
mod sparklines;
mod structured_references;
mod tables;
mod threads;
mod validations;
mod views;

pub use cell_map::{CellDifference, CellMap, Cells, CellsWithin};
pub use charts::{
    AxisModel, ChartAxisCrosses, ChartAxisDisplayUnit, ChartAxisGroup, ChartAxisKind,
    ChartAxisScaleType, ChartAxisTimeUnit, ChartBarShape, ChartBuiltInDisplayUnit, ChartCacheKind,
    ChartCacheSnapshot, ChartCellMarkerXmlAttrs, ChartDataLabelPosition, ChartDataLabelsModel,
    ChartDataTableModel, ChartDisplayBlanksAs, ChartGroupModel, ChartLayoutMode, ChartLayoutTarget,
    ChartLegendPosition, ChartManualLayout, ChartMarkerStyle, ChartMarkerXmlAttrs, ChartModel,
    ChartObjectModel, ChartPointModel, ChartProtectionModel, ChartSheetBinding,
    ChartSizeRepresents, ChartSourceExpr, ChartSourceReference, ChartSplitType, ChartText,
    ChartTickLabelPosition, ChartTickMark, ChartType, ChartView3DModel, DrawingModel,
    DrawingObjectModel, LegendModel, SeriesModel, resolve_chart_source_reference,
    resolve_chart_source_reference_with_names,
};
pub use colors::{ColorBase, StyleColor};
pub use conditional_formats::{
    BarAxis, BarDirection, ColorPoint, ConditionKind, ConditionalFormat, DataBar, DatePeriod,
    ExtendedBar, IconChoice, IconSet, RuleFormat, TextCondition, Threshold, ThresholdKind,
    icon_count,
};
pub use copy_paths::CopyPath;
pub use filters::{
    AutoFilter, DateGroup, FilterColumn, FilterCondition, FilterCriteria, FilterOperator, SortBy,
    SortCondition, SortDraft, SortHeader, SortKey, SortPlace, SortState,
};
pub use formats::{ColumnLayout, DEFAULT_STYLE, RowLayout, SheetFormat, WorksheetLayoutChanges};
pub use hyperlinks::Hyperlink;
pub use linked_books::BookLink;
pub use names::DefinedNameTable;
pub use notes::{Note, NoteRun, NoteRunProperty, text_length, text_part};
pub use page_setup::{
    HeadersFooters, PageKind, PageMargins, PageSection, PageSetup, PageTexts, PrintedErrors,
    PrintedNotes, page_sections, with_page_section,
};
pub use pivots::{
    EMPTY_PIVOT_COLUMNS, EMPTY_PIVOT_ROWS, PIVOT_VALUES_FIELD, PivotAxis, PivotBaseItem,
    PivotCache, PivotCacheField, PivotChanges, PivotDataField, PivotField, PivotFieldGroup,
    PivotFilter, PivotFunction, PivotGroupUnit, PivotGrouping, PivotItem, PivotItemKind, PivotLine,
    PivotLineKind, PivotLocation, PivotOptions, PivotPageField, PivotRecordValue, PivotReportForm,
    PivotShowAs, PivotSort, PivotSource, PivotStyle, PivotSubtotal, PivotTable, PivotTop,
    PivotTopKind, PivotValue, SlicerCache, SlicerCacheKind, SlicerCrossFilter, SlicerItem,
    SlicerItems, end_of_values, range_with_page_fields,
};
pub use rect_index::{FormulaGroupIndex, RectIndex};
pub use reference_changes::{CutCells, ReferenceChange};
pub use rules::{
    CellRule, add_range, copied_rules, formulas_agree, have_overlaps, intersection, joined_runs,
    ranges_of_cells, rule_anchor, rule_formula_at, set_rule_ranges, within, without,
};
use rules::{retargeted_rule, shifted_rule};
use shared_formulas::ReplacedCells;
pub use sheet_copies::{SheetCopies, SheetCopy};
use sparklines::moved_groups;
pub use sparklines::{Sparkline, SparklineGroup, SparklineLook};
pub use structured_references::{
    StructuredReference, TableArea, TableSpecifier, file_structured_references,
    structured_references, table_column_reference, table_text_key,
};
pub use tables::{
    ColumnTotals, ShiftCheck, Table, TableColumn, TableFormula, TableHeaders, TableKind,
    TableSource, TableSourceChange, TableStyle, TotalsCalculation,
};
pub use threads::{Person, Thread, ThreadComment, derived_guid};
pub use validations::{
    DataValidation, RangeValidation, RuleOperator, ValidationAlert, ValidationKind, ValidationTexts,
};
pub use views::{
    Pane, PanePosition, PaneSelection, PaneState, SheetView, ViewKind, WorkbookWindow,
};

/// What a worksheet knows about one cell. A large workbook has millions of these, so it stays
/// small: what few cells have is behind a pointer.
#[derive(Debug, Clone, PartialEq)]
pub struct CellData {
    pub value: CellValue,
    pub formula: Option<FormulaSource>,
    pub style_id: Option<StyleId>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum CellBatchMutationKind {
    Replace,
    Rearrange,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CellShiftDirection {
    Up,
    Left,
    Down,
    Right,
}

/// Cells that move to make room for new ones or to close a gap.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CellShift {
    /// The new cells, or the ones that go.
    pub rect: Rect,
    pub direction: CellShiftDirection,
    /// See [`StructuralShift::until`].
    pub until: Option<u32>,
    /// See [`StructuralShift::grows_from`].
    pub grows_from: Option<u32>,
    /// The table that takes in new cells that are right after it.
    pub grown_table: Option<u32>,
}

impl CellShift {
    pub fn new(rect: Rect, direction: CellShiftDirection) -> Self {
        Self {
            rect,
            direction,
            until: None,
            grows_from: None,
            grown_table: None,
        }
    }

    /// The shift as references and ranges follow it. Cells that do not span whole rows or
    /// columns move within a band.
    pub fn structural(self) -> StructuralShift {
        let rect = self.rect;
        let is_vertical = matches!(
            self.direction,
            CellShiftDirection::Up | CellShiftDirection::Down
        );
        let (axis, first, count, band, whole) = if is_vertical {
            (
                StructuralAxis::Rows,
                rect.row_first,
                rect.height(),
                (rect.col_first, rect.col_last),
                (1, ExcelLimits::MAX_COLUMN_INDEX),
            )
        } else {
            (
                StructuralAxis::Columns,
                rect.col_first,
                rect.width(),
                (rect.row_first, rect.row_last),
                (1, ExcelLimits::MAX_ROW_INDEX),
            )
        };
        StructuralShift {
            axis,
            first,
            count,
            insert: matches!(
                self.direction,
                CellShiftDirection::Down | CellShiftDirection::Right
            ),
            band: (band != whole).then_some(band),
            until: self.until,
            grows_from: self.grows_from,
        }
    }

    /// All cells that move, are new, or go.
    fn affected(self) -> Rect {
        let rect = self.rect;
        match self.direction {
            CellShiftDirection::Up | CellShiftDirection::Down => Rect {
                row_last: self.until.unwrap_or(ExcelLimits::MAX_ROW_INDEX),
                ..rect
            },
            CellShiftDirection::Left | CellShiftDirection::Right => Rect {
                col_last: self.until.unwrap_or(ExcelLimits::MAX_COLUMN_INDEX),
                ..rect
            },
        }
    }
}

/// The cells whose formulas change, with the new ones.
type FormulaRewrites = Vec<(SheetId, (u32, u32), String)>;

/// The worksheet of a formula group and the cell that it starts from.
type GroupKey = (SheetId, (u32, u32));

#[derive(Debug, Clone, PartialEq, Default)]
pub struct WorksheetData {
    pub cells: CellMap,
    pub source_xml: SharedBytes,
    pub dirty: bool,
    pub dirty_cells: BTreeSet<(u32, u32)>,
    pub dynamic_array_formulas: BTreeSet<(u32, u32)>,
    pub spill_ranges: BTreeMap<(u32, u32), Rect>,
    pub spill_owners: BTreeMap<(u32, u32), (u32, u32)>,
    pub formula_groups: BTreeMap<(u32, u32), FormulaGroup>,
    pub structural_owners: WorksheetStructuralOwners,
    /// Whole-row and whole-column shifts applied since `source_xml` was read, in order. The
    /// XLSX rewriter replays them onto source-keyed worksheet elements.
    pub structural_shifts: Vec<StructuralShift>,
    /// The rows, columns, and merges of `structural_owners` that `source_xml` does not have yet.
    pub layout_changes: WorksheetLayoutChanges,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FormulaGroupKind {
    Shared,
    DataTable,
    /// A `t="array"` formula without dynamic-array cell metadata: a fixed-size legacy (CSE) array.
    LegacyArray,
}

/// A worksheet formula group keyed by its anchor cell. A shared group owns its master plus the
/// explicit child cells that reference its `si`; data-table and legacy-array groups own every cell
/// in `range`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FormulaGroup {
    pub kind: FormulaGroupKind,
    pub range: Rect,
    pub shared_index: Option<u32>,
    pub members: BTreeSet<(u32, u32)>,
    /// The cells that a data table puts its values into, one after the other.
    pub inputs: BTreeSet<(u32, u32)>,
}

impl FormulaGroup {
    pub fn owns(&self, anchor: (u32, u32), key: (u32, u32)) -> bool {
        match self.kind {
            FormulaGroupKind::Shared => key == anchor || self.members.contains(&key),
            FormulaGroupKind::DataTable | FormulaGroupKind::LegacyArray => {
                key.0 >= self.range.row_first
                    && key.0 <= self.range.row_last
                    && key.1 >= self.range.col_first
                    && key.1 <= self.range.col_last
            }
        }
    }
}

#[derive(Debug, Clone, PartialEq, Default)]
pub struct WorksheetStructuralOwners {
    pub merged_ranges: Vec<Rect>,
    pub validations: Vec<DataValidation>,
    pub row_metadata_ranges: Vec<Rect>,
    pub column_metadata_ranges: Vec<Rect>,
    /// The styles that whole rows and columns give to the cells they do not store.
    pub row_styles: BTreeMap<u32, StyleId>,
    pub column_styles: Vec<(Rect, StyleId)>,
    /// The heights, widths, and visibility that whole rows and columns state.
    pub row_layouts: BTreeMap<u32, RowLayout>,
    pub column_layouts: Vec<(Rect, ColumnLayout)>,
    pub sheet_format: SheetFormat,
    /// The relationships of the tables that the worksheet's source names.
    pub table_relationship_ids: Vec<String>,
    pub tables: Vec<Table>,
    /// The worksheet's own filter, whether it or an advanced filter hides rows now, and the order
    /// in which cells outside it were last sorted.
    pub auto_filter: Option<AutoFilter>,
    pub filter_mode: bool,
    pub sort_state: Option<SortState>,
    /// The sort orders that are put together. Files do not have them.
    pub sort_drafts: BTreeMap<SortPlace, SortDraft>,
    pub conditional_formats: Vec<ConditionalFormat>,
    /// The key of the newest conditional format.
    pub last_conditional_format: u32,
    pub sparkline_groups: Vec<SparklineGroup>,
    pub hyperlinks: Vec<Hyperlink>,
    /// The notes by row and column.
    pub notes: Vec<Note>,
    /// The key of the newest link or note.
    pub last_annotation: u32,
    pub view: SheetView,
    pub page_setup: PageSetup,
    /// Where the worksheet's pivot tables are, page fields included.
    pub pivot_table_ranges: Vec<Rect>,
}

/// The cells a raw drawing anchor covers: `Some(None)` for an `absoluteAnchor`, which is not tied
/// to cells, the one-based rectangle between a cell anchor's `from` and `to` markers (`from` alone
/// for a `oneCellAnchor`), or `None` when the anchor cannot be read.
fn raw_anchor_cell_rect(raw_anchor_xml: &str) -> Option<Option<Rect>> {
    let open_tag = raw_anchor_xml.trim_start();
    let open_tag = &open_tag[..open_tag.find(['>', ' ', '/'])?];
    if open_tag.ends_with("absoluteAnchor") {
        return Some(None);
    }
    // The index just after the first `<local>` or `<prefix:local>` opening tag from `start`.
    let open_tag_end = |start: usize, local: &str| -> Option<usize> {
        let rest = &raw_anchor_xml[start..];
        let suffix = format!("{local}>");
        rest.match_indices(&suffix)
            .map(|(index, _)| index)
            .find(|&index| {
                rest[..index].rfind('<').is_some_and(|open| {
                    let name = &rest[open + 1..index];
                    !name.contains(['/', '>', ' ']) && (name.is_empty() || name.ends_with(':'))
                })
            })
            .map(|index| start + index + suffix.len())
    };
    // The number in the first `local` element from `start`, and the index after it.
    let number_after = |start: usize, local: &str| -> Option<(u32, usize)> {
        let value_start = open_tag_end(start, local)?;
        let value_end = value_start + raw_anchor_xml[value_start..].find('<')?;
        let value = raw_anchor_xml[value_start..value_end]
            .trim()
            .parse::<u32>()
            .ok()?;
        Some((value, value_end))
    };
    let marker = |local: &str| -> Option<(u32, u32)> {
        let after_open = open_tag_end(0, local)?;
        let (col, after_col) = number_after(after_open, "col")?;
        let (row, _) = number_after(after_col, "row")?;
        Some((row + 1, col + 1))
    };
    let from = marker("from")?;
    let to = if open_tag.ends_with("twoCellAnchor") {
        marker("to")?
    } else if open_tag.ends_with("oneCellAnchor") {
        from
    } else {
        return None;
    };
    Some(Some(Rect {
        row_first: from.0.min(to.0),
        row_last: from.0.max(to.0),
        col_first: from.1.min(to.1),
        col_last: from.1.max(to.1),
    }))
}

/// The rules of a worksheet after cells moved.
struct MovedRules<R> {
    rules: Vec<R>,
    /// Whether the rules differ from what moving the worksheet's source gives.
    must_be_written: bool,
}

/// Moves the rules of the worksheet that `shift` edits, or of another without one. A formula that
/// cannot be moved is counted from zero among all of them.
fn moved_rules<R: CellRule + PartialEq>(
    rules: &[R],
    shift: Option<StructuralShift>,
    retarget: impl Fn(&str) -> Result<String, RetargetBlocker>,
) -> Result<MovedRules<R>, usize> {
    let mut moved = MovedRules {
        rules: Vec::with_capacity(rules.len()),
        must_be_written: false,
    };
    let mut formula_count = 0;
    for rule in rules {
        let blocked = |(index, _)| formula_count + index;
        let Some(shift) = shift else {
            let new = retargeted_rule(rule, &retarget).map_err(blocked)?;
            moved.must_be_written |= new != *rule;
            moved.rules.push(new);
            formula_count += rule.formulas().len();
            continue;
        };
        let new = shifted_rule(rule, shift, &retarget).map_err(blocked)?;
        // The save moves the ranges and formulas of the source one by one.
        let ranges = rule
            .ranges()
            .iter()
            .flat_map(|range| shift.shift_rule_rect_split(*range))
            .collect::<Vec<_>>();
        moved.must_be_written |= match new.as_slice() {
            [] => !ranges.is_empty(),
            [new] => {
                new.ranges() != ranges
                    || new
                        .formulas()
                        .iter()
                        .zip(rule.formulas())
                        .any(|(new, old)| *new != retarget_unqualified_references(old, shift))
            }
            _ => true,
        };
        moved.rules.extend(new);
        formula_count += rule.formulas().len();
    }
    Ok(moved)
}

/// A dynamic or fixed-size array taken off its cells while they move.
struct DetachedArray {
    anchor: (u32, u32),
    group: Option<FormulaGroup>,
    spill_range: Option<Rect>,
    children: Vec<(u32, u32)>,
}

/// What a program or a person writes into a cell.
#[derive(Debug, Clone, PartialEq)]
pub struct EnteredCell {
    pub row: u32,
    pub col: u32,
    pub value: CellValue,
    pub formula: Option<FormulaSource>,
    /// Whether the formula may spill, as one of `Range.Formula2` does.
    pub is_dynamic_array: bool,
}

impl EnteredCell {
    pub fn value(row: u32, col: u32, value: CellValue) -> Self {
        Self {
            row,
            col,
            value,
            formula: None,
            is_dynamic_array: false,
        }
    }
}

impl WorksheetData {
    /// The style that a cell the worksheet does not store takes from its row or, failing that,
    /// its column. A value written there keeps it.
    pub fn inherited_style(&self, (row, col): (u32, u32)) -> Option<StyleId> {
        let owners = &self.structural_owners;
        owners.row_styles.get(&row).copied().or_else(|| {
            owners
                .column_styles
                .iter()
                .find(|(range, _)| (range.col_first..=range.col_last).contains(&col))
                .map(|(_, style)| *style)
        })
    }

    fn spill_owner_for_key(&self, key: (u32, u32)) -> Option<(u32, u32)> {
        self.spill_owners.get(&key).copied().or_else(|| {
            self.spill_ranges.iter().find_map(|(anchor, spill_range)| {
                (key != *anchor
                    && key.0 >= spill_range.row_first
                    && key.0 <= spill_range.row_last
                    && key.1 >= spill_range.col_first
                    && key.1 <= spill_range.col_last)
                    .then_some(*anchor)
            })
        })
    }

    pub fn formula_group_owner_for_key(
        &self,
        key: (u32, u32),
    ) -> Option<((u32, u32), &FormulaGroup)> {
        self.formula_groups
            .iter()
            .find(|(anchor, group)| group.owns(**anchor, key))
            .map(|(anchor, group)| (*anchor, group))
    }

    fn ensure_formula_group_is_not_modified(
        &self,
        key: (u32, u32),
        operation: &str,
    ) -> OmResult<()> {
        let Some((anchor, group)) = self.formula_groups.iter().find(|(anchor, group)| {
            group.kind != FormulaGroupKind::Shared && group.owns(**anchor, key)
        }) else {
            return Ok(());
        };
        let member = if group.kind == FormulaGroupKind::DataTable {
            "data table cell"
        } else {
            "legacy array cell"
        };
        Err(OmError::new(
            OmErrorCode::InvalidState,
            format!(
                "cannot {operation} {member} R{}C{}; formula group anchor is R{}C{}",
                key.0, key.1, anchor.0, anchor.1,
            ),
        ))
    }

    fn ensure_spill_children_are_not_edited(
        &self,
        keys: impl IntoIterator<Item = (u32, u32)>,
    ) -> OmResult<()> {
        for key in keys {
            self.ensure_formula_group_is_not_modified(key, "edit")?;
            if let Some(anchor) = self.spill_owner_for_key(key) {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!(
                        "cannot edit spill child R{}C{}; spill anchor is R{}C{}",
                        key.0, key.1, anchor.0, anchor.1,
                    ),
                ));
            }
        }
        Ok(())
    }

    fn ensure_spill_topology_is_not_modified(
        &self,
        keys: impl IntoIterator<Item = (u32, u32)>,
        operation: &str,
    ) -> OmResult<()> {
        for key in keys {
            self.ensure_formula_group_is_not_modified(key, operation)?;
            if self.lacks_shared_formula_text(key) {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!(
                        "cannot {operation} shared formula cell R{}C{} without its formula text",
                        key.0, key.1,
                    ),
                ));
            }
            if let Some(anchor) = self.spill_owner_for_key(key) {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!(
                        "cannot {operation} spill child R{}C{}; spill anchor is R{}C{}",
                        key.0, key.1, anchor.0, anchor.1
                    ),
                ));
            }
            if self.spill_ranges.contains_key(&key) || self.dynamic_array_formulas.contains(&key) {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!("cannot {operation} spill anchor R{}C{}", key.0, key.1),
                ));
            }
        }
        Ok(())
    }

    /// Takes the arrays anchored at `anchors` off their cells.
    fn detach_arrays(&mut self, anchors: &[(u32, u32)]) -> Vec<DetachedArray> {
        anchors
            .iter()
            .map(|&anchor| {
                self.dynamic_array_formulas.remove(&anchor);
                let children = self
                    .spill_owners
                    .iter()
                    .filter_map(|(&child, &owner)| (owner == anchor).then_some(child))
                    .collect::<Vec<_>>();
                for child in &children {
                    self.spill_owners.remove(child);
                }
                DetachedArray {
                    anchor,
                    group: self.formula_groups.remove(&anchor),
                    spill_range: self.spill_ranges.remove(&anchor),
                    children,
                }
            })
            .collect()
    }

    /// Puts arrays back on the cells `shift` moved theirs to, dropping the ones it deleted.
    fn attach_arrays(&mut self, arrays: Vec<DetachedArray>, shift: Option<StructuralShift>) {
        let cell = |key| shift.map_or(Some(key), |shift| shift.shift_cell(key));
        let rect = |range| shift.map_or(Some(range), |shift| shift.shift_rect(range));
        for array in arrays {
            let Some(anchor) = cell(array.anchor) else {
                continue;
            };
            if let Some(mut group) = array.group {
                group.range = rect(group.range).unwrap_or(group.range);
                self.formula_groups.insert(anchor, group);
                continue;
            }
            self.dynamic_array_formulas.insert(anchor);
            if let Some(range) = array.spill_range.and_then(rect) {
                self.spill_ranges.insert(anchor, range);
            }
            self.spill_owners.extend(
                array
                    .children
                    .into_iter()
                    .filter_map(|child| cell(child).map(|child| (child, anchor))),
            );
        }
    }

    fn prepare_cell_for_edit(&mut self, key: (u32, u32)) {
        self.prepare_cell_for_edit_with_change(key);
    }

    fn prepare_cell_for_edit_with_change(&mut self, key: (u32, u32)) -> bool {
        let removed_spill_owner = self.spill_owners.remove(&key).is_some();
        let removed_spill_range = self.spill_ranges.contains_key(&key);
        if removed_spill_range {
            self.clear_owned_spill_unchecked(key);
        }
        let removed_dynamic_formula = self.dynamic_array_formulas.remove(&key);
        removed_spill_owner || removed_spill_range || removed_dynamic_formula
    }

    pub fn clear_owned_spill(&mut self, anchor: (u32, u32)) -> OmResult<()> {
        ExcelLimits::validate_cell(anchor.0, anchor.1)?;
        self.clear_owned_spill_unchecked(anchor);
        Ok(())
    }

    fn clear_owned_spill_unchecked(&mut self, anchor: (u32, u32)) {
        let owned_cells = self
            .spill_owners
            .iter()
            .filter_map(|(&key, &owner)| (owner == anchor).then_some(key))
            .collect::<Vec<_>>();
        for key in owned_cells {
            self.spill_owners.remove(&key);
            let remove = if let Some(cell) = self.cells.get_mut(&key) {
                cell.value = CellValue::Blank;
                cell.formula = None;
                cell.style_id.is_none()
            } else {
                false
            };
            if remove {
                self.cells.remove(&key);
            }
            self.dirty = true;
            self.dirty_cells.insert(key);
        }
        self.spill_ranges.remove(&anchor);
    }
}

/// Sheet ids with this bit set name sheets of external workbooks, whose cells are the values
/// Excel cached for them in the workbook's `externalLink` parts.
const EXTERNAL_SHEET_ID_BIT: u64 = 1 << 63;

/// A workbook an `externalLink` part points at, with the values Excel cached for it. Formulas
/// read `[n]Sheet!A1` from the cache while the link is not updated.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct ExternalBookCache {
    /// The linked file as the link's relationship names it.
    pub target: Option<String>,
    pub sheet_names: Vec<String>,
    /// Cached cell values, one entry per sheet in `sheet_names` order.
    pub sheets: Vec<WorksheetData>,
    pub defined_names: Vec<ExternalDefinedName>,
}

/// A defined name of an external workbook as its link caches it.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct ExternalDefinedName {
    pub name: String,
    /// The name's formula in the linked workbook, such as `=Sheet1!$A$1`.
    pub refers_to: Option<String>,
    /// The zero-based sheet a sheet-scoped name belongs to, or `None` for a workbook name.
    pub sheet: Option<usize>,
}

#[derive(Debug, Clone, PartialEq)]
pub struct WorkbookState {
    model: WorkbookModel,
    worksheets: Vec<WorksheetModel>,
    worksheet_data: BTreeMap<SheetId, WorksheetData>,
    pub defined_names: DefinedNameTable,
    pub charts: BTreeMap<ChartId, ChartModel>,
    pub drawings: BTreeMap<DrawingId, DrawingModel>,
    pub chart_sheets: BTreeMap<SheetId, ChartSheetBinding>,
    pub opaque_parts: Vec<OpaquePart>,
    /// External link caches in `externalReferences` order: `[n]` names entry `n - 1`. Links that
    /// are not workbooks (DDE, OLE) keep their place as `None`.
    pub external_books: Vec<Option<ExternalBookCache>>,
    /// What references had to follow since the package was read, in order. The save replays it
    /// onto the references of parts that keep their source text, such as charts and pivot caches.
    pub reference_changes: Vec<ReferenceChange>,
    /// Parts that came into the package later, with the number of `reference_changes` before
    /// that. Those are not for them.
    pub later_parts: BTreeMap<String, usize>,
    /// Tables since the package was read that got another name or became plain cells. The save
    /// replays them onto pivot caches and connections, which name their source table.
    pub table_source_changes: Vec<TableSourceChange>,
    /// What the window shows of the workbook.
    pub window: WorkbookWindow,
}

#[derive(Debug, Clone, PartialEq)]
pub struct WorkbookStateParts {
    pub model: WorkbookModel,
    pub worksheets: Vec<WorksheetModel>,
    pub worksheet_data: BTreeMap<SheetId, WorksheetData>,
    pub defined_names: DefinedNameTable,
    pub charts: BTreeMap<ChartId, ChartModel>,
    pub drawings: BTreeMap<DrawingId, DrawingModel>,
    pub chart_sheets: BTreeMap<SheetId, ChartSheetBinding>,
    pub opaque_parts: Vec<OpaquePart>,
}

impl WorkbookState {
    pub fn try_new(parts: WorkbookStateParts) -> OmResult<Self> {
        let WorkbookStateParts {
            model,
            worksheets,
            worksheet_data,
            defined_names,
            charts,
            drawings,
            chart_sheets,
            opaque_parts,
        } = parts;
        let state = Self {
            model,
            worksheets,
            worksheet_data,
            defined_names,
            charts,
            drawings,
            chart_sheets,
            opaque_parts,
            external_books: Vec::new(),
            reference_changes: Vec::new(),
            later_parts: BTreeMap::new(),
            table_source_changes: Vec::new(),
            window: WorkbookWindow::default(),
        };
        state.validate_for_save()?;
        Ok(state)
    }

    pub fn into_parts(self) -> WorkbookStateParts {
        let Self {
            model,
            worksheets,
            worksheet_data,
            defined_names,
            charts,
            drawings,
            chart_sheets,
            opaque_parts,
            external_books: _,
            reference_changes: _,
            later_parts: _,
            table_source_changes: _,
            window: _,
        } = self;
        WorkbookStateParts {
            model,
            worksheets,
            worksheet_data,
            defined_names,
            charts,
            drawings,
            chart_sheets,
            opaque_parts,
        }
    }

    pub fn model(&self) -> &WorkbookModel {
        &self.model
    }

    pub fn worksheets(&self) -> &[WorksheetModel] {
        &self.worksheets
    }

    pub fn set_display_name(&mut self, display_name: impl Into<String>) -> bool {
        let display_name = display_name.into();
        if self.model.display_name == display_name {
            return false;
        }
        self.model.display_name = display_name;
        true
    }

    pub fn set_date1904(&mut self, date1904: bool) -> bool {
        if self.model.date1904 == date1904 {
            return false;
        }
        self.model.date1904 = date1904;
        true
    }

    pub fn set_is_addin(&mut self, is_addin: bool) -> bool {
        if self.model.is_addin == is_addin {
            return false;
        }
        self.model.is_addin = is_addin;
        true
    }

    pub fn set_format(&mut self, format: office_common::FileFormat) -> bool {
        if self.model.format == format {
            return false;
        }
        self.model.format = format;
        true
    }

    /// Gives a worksheet another name, and with it every formula that names the worksheet.
    pub fn rename_worksheet(
        &mut self,
        sheet_id: SheetId,
        name: impl Into<String>,
    ) -> OmResult<bool> {
        let worksheet_index = self.worksheet_index(sheet_id)?;
        let mut renamed = self.worksheets[worksheet_index].clone();
        renamed.name = name.into();
        self.validate_worksheet_metadata(&renamed)?;
        if self.worksheets.iter().any(|worksheet| {
            worksheet.id != sheet_id && worksheet.name.eq_ignore_ascii_case(&renamed.name)
        }) {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!("duplicate worksheet name: {}", renamed.name),
            ));
        }
        if self.worksheets[worksheet_index].name == renamed.name {
            return Ok(false);
        }
        let new_name = renamed.name.clone();
        let old = std::mem::replace(&mut self.worksheets[worksheet_index], renamed);
        self.follow_worksheet_name(old.name, new_name)?;
        Ok(true)
    }

    pub fn set_worksheet_visibility(
        &mut self,
        sheet_id: SheetId,
        visibility: SheetVisibility,
    ) -> OmResult<bool> {
        let worksheet_index = self.worksheet_index(sheet_id)?;
        let current_visibility = self.worksheets[worksheet_index].visibility;
        if current_visibility == visibility {
            return Ok(false);
        }
        self.worksheets[worksheet_index].visibility = visibility;
        if visibility != SheetVisibility::Visible {
            self.leave_sheet(sheet_id, worksheet_index)?;
        }
        Ok(true)
    }

    pub fn bind_chart_sheet_package(
        &mut self,
        sheet_id: SheetId,
        relationship_id: impl Into<String>,
        part_uri: impl Into<String>,
    ) -> OmResult<bool> {
        let worksheet_index = self.worksheet_index(sheet_id)?;
        let relationship_id = relationship_id.into();
        let part_uri = part_uri.into();
        let worksheet = &self.worksheets[worksheet_index];
        if worksheet.kind != SheetKind::ChartSheet {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!("worksheet {} is not a chart sheet", sheet_id.0),
            ));
        }
        let chart_sheet = self.chart_sheets.get(&sheet_id).ok_or_else(|| {
            OmError::new(
                OmErrorCode::InvalidState,
                format!("chart sheet {} has no chart binding", sheet_id.0),
            )
        })?;
        if chart_sheet.sheet_id != sheet_id {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!(
                    "chart sheet binding key {} does not match model sheet {}",
                    sheet_id.0, chart_sheet.sheet_id.0
                ),
            ));
        }
        match (
            worksheet.relationship_id.as_deref(),
            worksheet.part_uri.as_deref(),
            chart_sheet.raw_part_uri.as_deref(),
        ) {
            (None, None, None) => {}
            (Some(current_relationship_id), Some(current_part_uri), Some(current_raw_part_uri))
                if current_relationship_id == relationship_id
                    && current_part_uri == part_uri
                    && current_raw_part_uri == part_uri => {}
            (Some(_), Some(_), Some(_)) => {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!(
                        "chart sheet {} is already bound to a different package part",
                        sheet_id.0
                    ),
                ));
            }
            _ => {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!(
                        "chart sheet {} has an incomplete package binding",
                        sheet_id.0
                    ),
                ));
            }
        }

        let mut bound = worksheet.clone();
        bound.relationship_id = Some(relationship_id.clone());
        bound.part_uri = Some(part_uri.clone());
        self.validate_worksheet_metadata(&bound)?;
        if self.worksheets.iter().any(|existing| {
            existing.id != sheet_id
                && existing.relationship_id.as_deref() == Some(relationship_id.as_str())
        }) {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!("duplicate worksheet relationship id {relationship_id}"),
            ));
        }
        if self.worksheets.iter().any(|existing| {
            existing.id != sheet_id
                && existing
                    .part_uri
                    .as_deref()
                    .is_some_and(|current| current.eq_ignore_ascii_case(&part_uri))
        }) {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!("duplicate worksheet part URI {part_uri}"),
            ));
        }

        let changed = self.worksheets[worksheet_index] != bound
            || chart_sheet.raw_part_uri.as_deref() != Some(part_uri.as_str());
        if !changed {
            return Ok(false);
        }
        self.worksheets[worksheet_index] = bound;
        self.chart_sheets
            .get_mut(&sheet_id)
            .expect("chart sheet binding presence was checked before mutation")
            .raw_part_uri = Some(part_uri);
        Ok(true)
    }

    pub fn validate_worksheet_reorder(&self, ordered_sheet_ids: &[SheetId]) -> OmResult<bool> {
        if ordered_sheet_ids.len() != self.worksheets.len() {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!(
                    "worksheet order contains {} ids for {} worksheets",
                    ordered_sheet_ids.len(),
                    self.worksheets.len()
                ),
            ));
        }

        let current_ids = self
            .worksheets
            .iter()
            .map(|worksheet| worksheet.id)
            .collect::<Vec<_>>();
        let current_id_set = current_ids.iter().copied().collect::<BTreeSet<_>>();
        if current_id_set.len() != current_ids.len() {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "worksheet collection contains duplicate ids",
            ));
        }
        let requested_ids = ordered_sheet_ids.iter().copied().collect::<BTreeSet<_>>();
        if requested_ids.len() != ordered_sheet_ids.len() || requested_ids != current_id_set {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "worksheet order must be an exact permutation of the current worksheet ids",
            ));
        }

        Ok(current_ids != ordered_sheet_ids)
    }

    pub fn reorder_worksheets(&mut self, ordered_sheet_ids: &[SheetId]) -> OmResult<bool> {
        if !self.validate_worksheet_reorder(ordered_sheet_ids)? {
            return Ok(false);
        }
        let worksheets_by_id = self
            .worksheets
            .iter()
            .map(|worksheet| (worksheet.id, worksheet.clone()))
            .collect::<BTreeMap<_, _>>();
        let reordered = ordered_sheet_ids
            .iter()
            .map(|sheet_id| {
                worksheets_by_id
                    .get(sheet_id)
                    .expect("worksheet order identity set was validated above")
                    .clone()
            })
            .collect::<Vec<_>>();
        self.name_active_sheet();
        self.worksheets = reordered;
        Ok(true)
    }

    pub fn validate_for_save(&self) -> OmResult<()> {
        if self.worksheets.is_empty() {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "workbook must contain at least one worksheet",
            ));
        }

        let mut worksheet_ids = BTreeSet::new();
        let mut worksheet_names = BTreeSet::new();
        let mut worksheet_relationship_ids = BTreeSet::new();
        let mut worksheet_part_uris = BTreeSet::new();

        for worksheet in &self.worksheets {
            self.validate_worksheet_metadata(worksheet)?;
            if !worksheet_ids.insert(worksheet.id) {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!("duplicate worksheet id {}", worksheet.id.0),
                ));
            }
            if !worksheet_names.insert(worksheet.name.to_ascii_lowercase()) {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!("duplicate worksheet name: {}", worksheet.name),
                ));
            }
            if let (Some(relationship_id), Some(part_uri)) =
                (&worksheet.relationship_id, &worksheet.part_uri)
            {
                if !worksheet_relationship_ids.insert(relationship_id) {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        format!("duplicate worksheet relationship id {relationship_id}"),
                    ));
                }
                if !worksheet_part_uris.insert(part_uri.to_ascii_lowercase()) {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        format!("duplicate worksheet part URI {part_uri}"),
                    ));
                }
            }
            if !self.worksheet_data.contains_key(&worksheet.id) {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!(
                        "worksheet {} ({}) has no worksheet data",
                        worksheet.name, worksheet.id.0
                    ),
                ));
            }
        }

        for defined_name in self.defined_names.iter() {
            if let NameScope::Worksheet(sheet_id) = defined_name.scope
                && !worksheet_ids.contains(&sheet_id)
            {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!(
                        "defined name {} is scoped to unknown worksheet {}",
                        defined_name.display_name, sheet_id.0
                    ),
                ));
            }
        }

        for (&sheet_id, worksheet) in &self.worksheet_data {
            if !worksheet_ids.contains(&sheet_id) {
                return Err(OmError::new(
                    OmErrorCode::InvalidState,
                    format!("worksheet data references unknown worksheet {}", sheet_id.0),
                ));
            }
            worksheet.validate_tables(sheet_id)?;
            let mut row_metadata_rows = BTreeSet::new();
            for range in &worksheet.structural_owners.row_metadata_ranges {
                if ExcelLimits::validate_rect(*range).is_err()
                    || range.row_first != range.row_last
                    || range.col_first != 1
                    || range.col_last != ExcelLimits::MAX_COLUMN_INDEX
                    || !row_metadata_rows.insert(range.row_first)
                {
                    return Err(OmError::invalid_state(format!(
                        "worksheet {} has invalid structural row metadata ownership",
                        sheet_id.0,
                    )));
                }
            }
            for range in &worksheet.structural_owners.column_metadata_ranges {
                if ExcelLimits::validate_rect(*range).is_err()
                    || range.row_first != 1
                    || range.row_last != ExcelLimits::MAX_ROW_INDEX
                {
                    return Err(OmError::invalid_state(format!(
                        "worksheet {} has invalid structural column metadata ownership",
                        sheet_id.0,
                    )));
                }
            }
            for (&(row, col), cell) in &worksheet.cells {
                if let Some(detail) = cell.value.validation_detail() {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        format!("worksheet {} cell R{}C{} {detail}", sheet_id.0, row, col),
                    ));
                }
            }
            for (&anchor, group) in &worksheet.formula_groups {
                let rect_contains = |range: &Rect, key: (u32, u32)| {
                    key.0 >= range.row_first
                        && key.0 <= range.row_last
                        && key.1 >= range.col_first
                        && key.1 <= range.col_last
                };
                ExcelLimits::validate_rect(group.range)?;
                match group.kind {
                    FormulaGroupKind::Shared => {
                        if worksheet
                            .cells
                            .get(&anchor)
                            .is_none_or(|cell| cell.formula.is_none())
                        {
                            return Err(OmError::new(
                                OmErrorCode::InvalidState,
                                format!(
                                    "worksheet {} shared formula master R{}C{} has no formula cell",
                                    sheet_id.0, anchor.0, anchor.1
                                ),
                            ));
                        }
                        if let Some(member) = std::iter::once(anchor)
                            .chain(group.members.iter().copied())
                            .find(|&key| !rect_contains(&group.range, key))
                        {
                            return Err(OmError::new(
                                OmErrorCode::InvalidState,
                                format!(
                                    "worksheet {} formula group member R{}C{} is outside its group range",
                                    sheet_id.0, member.0, member.1
                                ),
                            ));
                        }
                    }
                    FormulaGroupKind::DataTable | FormulaGroupKind::LegacyArray => {
                        let label = if group.kind == FormulaGroupKind::DataTable {
                            "data table"
                        } else {
                            "legacy array"
                        };
                        if (group.range.row_first, group.range.col_first) != anchor {
                            return Err(OmError::new(
                                OmErrorCode::InvalidState,
                                format!(
                                    "worksheet {} {label} anchor R{}C{} is not the top-left of its range",
                                    sheet_id.0, anchor.0, anchor.1
                                ),
                            ));
                        }
                        if group.kind == FormulaGroupKind::LegacyArray
                            && worksheet
                                .cells
                                .get(&anchor)
                                .is_none_or(|cell| cell.formula.is_none())
                        {
                            return Err(OmError::new(
                                OmErrorCode::InvalidState,
                                format!(
                                    "worksheet {} legacy array anchor R{}C{} has no formula cell",
                                    sheet_id.0, anchor.0, anchor.1
                                ),
                            ));
                        }
                    }
                }
                let spill_conflict = match group.kind {
                    FormulaGroupKind::Shared => std::iter::once(anchor)
                        .chain(group.members.iter().copied())
                        .find(|&key| {
                            worksheet
                                .spill_ranges
                                .values()
                                .any(|range| rect_contains(range, key))
                        }),
                    FormulaGroupKind::DataTable | FormulaGroupKind::LegacyArray => {
                        worksheet.spill_ranges.values().find_map(|range| {
                            (range.row_first <= group.range.row_last
                                && group.range.row_first <= range.row_last
                                && range.col_first <= group.range.col_last
                                && group.range.col_first <= range.col_last)
                                .then_some((
                                    range.row_first.max(group.range.row_first),
                                    range.col_first.max(group.range.col_first),
                                ))
                        })
                    }
                };
                if let Some(key) = spill_conflict {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        format!(
                            "worksheet {} formula group cell R{}C{} overlaps an array spill range",
                            sheet_id.0, key.0, key.1
                        ),
                    ));
                }
            }
            for &anchor in &worksheet.dynamic_array_formulas {
                if worksheet
                    .cells
                    .get(&anchor)
                    .is_none_or(|cell| cell.formula.is_none())
                {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        format!(
                            "worksheet {} dynamic-array anchor R{}C{} has no formula cell",
                            sheet_id.0, anchor.0, anchor.1
                        ),
                    ));
                }
            }

            let mut previous_spill_ranges = Vec::new();
            for (&anchor, spill_range) in &worksheet.spill_ranges {
                if !worksheet.dynamic_array_formulas.contains(&anchor) {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        format!(
                            "worksheet {} spill range at R{}C{} has no dynamic-array formula owner",
                            sheet_id.0, anchor.0, anchor.1
                        ),
                    ));
                }
                if anchor.0 < spill_range.row_first
                    || anchor.0 > spill_range.row_last
                    || anchor.1 < spill_range.col_first
                    || anchor.1 > spill_range.col_last
                {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        format!(
                            "worksheet {} spill anchor R{}C{} is outside its spill range",
                            sheet_id.0, anchor.0, anchor.1
                        ),
                    ));
                }
                if previous_spill_ranges.iter().any(|existing: &&Rect| {
                    existing.row_first <= spill_range.row_last
                        && spill_range.row_first <= existing.row_last
                        && existing.col_first <= spill_range.col_last
                        && spill_range.col_first <= existing.col_last
                }) {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        format!(
                            "worksheet {} has overlapping spill range at R{}C{}",
                            sheet_id.0, anchor.0, anchor.1
                        ),
                    ));
                }
                previous_spill_ranges.push(spill_range);
            }

            for (&child, &anchor) in &worksheet.spill_owners {
                let Some(spill_range) = worksheet.spill_ranges.get(&anchor) else {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        format!(
                            "worksheet {} spill child R{}C{} references unknown anchor R{}C{}",
                            sheet_id.0, child.0, child.1, anchor.0, anchor.1
                        ),
                    ));
                };
                if child == anchor
                    || child.0 < spill_range.row_first
                    || child.0 > spill_range.row_last
                    || child.1 < spill_range.col_first
                    || child.1 > spill_range.col_last
                {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        format!(
                            "worksheet {} spill child R{}C{} is outside owner R{}C{} spill range",
                            sheet_id.0, child.0, child.1, anchor.0, anchor.1
                        ),
                    ));
                }
                let Some(child_cell) = worksheet.cells.get(&child) else {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        format!(
                            "worksheet {} spill child R{}C{} has no materialized cell",
                            sheet_id.0, child.0, child.1
                        ),
                    ));
                };
                if child_cell.formula.is_some() {
                    return Err(OmError::new(
                        OmErrorCode::InvalidState,
                        format!(
                            "worksheet {} spill child R{}C{} cannot contain a formula",
                            sheet_id.0, child.0, child.1
                        ),
                    ));
                }
            }
        }

        Ok(())
    }

    fn validate_worksheet_metadata(&self, worksheet: &WorksheetModel) -> OmResult<()> {
        if worksheet.id.0 == 0 || worksheet.id.0 > u64::from(u32::MAX) {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!(
                    "worksheet {} has id {} outside the supported unsigned 32-bit range",
                    worksheet.name, worksheet.id.0
                ),
            ));
        }
        if worksheet.name.trim().is_empty() {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!("worksheet {} has an empty name", worksheet.id.0),
            ));
        }
        if worksheet.name.chars().count() > 31 {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!(
                    "worksheet {} name exceeds Excel's 31-character limit",
                    worksheet.name
                ),
            ));
        }
        if worksheet
            .name
            .chars()
            .any(|ch| matches!(ch, ':' | '\\' | '/' | '?' | '*' | '[' | ']') || ch.is_control())
        {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!(
                    "worksheet {} name contains invalid characters",
                    worksheet.name
                ),
            ));
        }
        if worksheet.workbook_id != self.model.id {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!(
                    "worksheet {} ({}) has workbook id {}, expected {}",
                    worksheet.name, worksheet.id.0, worksheet.workbook_id.0, self.model.id.0
                ),
            ));
        }
        match (&worksheet.relationship_id, &worksheet.part_uri) {
            (None, None) if worksheet.kind == office_common::SheetKind::ChartSheet => Ok(()),
            (None, None) => Err(OmError::new(
                OmErrorCode::InvalidState,
                format!(
                    "worksheet {} ({}) has no package binding; only an unbound chart-sheet record awaiting graph preflight may omit both relationship id and part URI",
                    worksheet.name, worksheet.id.0
                ),
            )),
            (Some(relationship_id), Some(part_uri))
                if !relationship_id.is_empty() && !part_uri.is_empty() =>
            {
                Ok(())
            }
            _ => Err(OmError::new(
                OmErrorCode::InvalidState,
                format!(
                    "worksheet {} ({}) must have both a non-empty relationship id and part URI, or neither",
                    worksheet.name, worksheet.id.0
                ),
            )),
        }
    }

    pub fn assign_workbook_id(&mut self, workbook_id: WorkbookId) -> OmResult<()> {
        let mut rebound_charts = self.charts.clone();
        for (&chart_id, chart) in &mut rebound_charts {
            chart.workbook_id = workbook_id;
            for (series_index, series) in chart.series.iter_mut().enumerate() {
                for (source_name, source) in [
                    ("name", series.name.as_mut()),
                    ("x-values", series.x_values.as_mut()),
                    ("values", series.values.as_mut()),
                    ("bubble-size", series.bubble_size.as_mut()),
                ] {
                    let Some(source) = source else {
                        continue;
                    };
                    if let Some(ReferenceTarget::Range(range)) = source.resolved.as_mut() {
                        let updated_range = RangeSet::new(workbook_id, range.areas().to_vec())
                            .map_err(|error| {
                                OmError::new(
                                    OmErrorCode::InvalidState,
                                    format!(
                                        "cannot reassign workbook id for chart {} series {} {} range: {}",
                                        chart_id.0,
                                        series_index + 1,
                                        source_name,
                                        error.message
                                    ),
                                )
                            })?;
                        *range = updated_range;
                    }
                    if let Some(ReferenceTarget::Range(range)) = source
                        .full_reference
                        .as_mut()
                        .and_then(|reference| reference.resolved.as_mut())
                    {
                        let updated_range = RangeSet::new(workbook_id, range.areas().to_vec())
                            .map_err(|error| {
                                OmError::new(
                                    OmErrorCode::InvalidState,
                                    format!(
                                        "cannot reassign workbook id for chart {} series {} {} full range: {}",
                                        chart_id.0,
                                        series_index + 1,
                                        source_name,
                                        error.message
                                    ),
                                )
                            })?;
                        *range = updated_range;
                    }
                }
            }
        }

        self.model.id = workbook_id;
        for worksheet in &mut self.worksheets {
            worksheet.workbook_id = workbook_id;
        }
        self.charts = rebound_charts;
        for drawing in self.drawings.values_mut() {
            drawing.workbook_id = workbook_id;
            for object in &mut drawing.objects {
                if let DrawingObjectModel::ChartFrame(chart_object) = object {
                    chart_object.workbook_id = workbook_id;
                }
            }
        }
        Ok(())
    }

    pub fn set_worksheet_source_xml(
        &mut self,
        sheet_id: SheetId,
        source_xml: impl Into<SharedBytes>,
    ) -> OmResult<()> {
        self.worksheet_data_for_sheet_mut(sheet_id)?.source_xml = source_xml.into();
        Ok(())
    }

    /// Replaces a worksheet's source XML with the bytes just saved, together with the structural
    /// inventory read from them, so recorded structural shifts are no longer pending.
    pub fn rebase_worksheet_source(
        &mut self,
        sheet_id: SheetId,
        source_xml: SharedBytes,
        structural_owners: WorksheetStructuralOwners,
    ) -> OmResult<()> {
        let worksheet = self.worksheet_data_for_sheet_mut(sheet_id)?;
        worksheet.source_xml = source_xml;
        let old = std::mem::replace(&mut worksheet.structural_owners, structural_owners);
        worksheet
            .structural_owners
            .keep_conditional_format_keys(&old);
        worksheet.structural_owners.keep_annotation_keys(&old);
        worksheet.structural_shifts.clear();
        worksheet.layout_changes = WorksheetLayoutChanges::default();
        Ok(())
    }

    pub fn insert_cell(
        &mut self,
        sheet_id: SheetId,
        row: u32,
        col: u32,
        cell: CellData,
    ) -> OmResult<()> {
        ExcelLimits::validate_cell(row, col)?;
        cell.value.validate()?;
        let worksheet = self.worksheet_data_for_sheet_mut(sheet_id)?;
        worksheet.cells.insert((row, col), cell);
        worksheet.dirty = true;
        worksheet.dirty_cells.insert((row, col));
        Ok(())
    }

    pub fn cell(&self, sheet_id: SheetId, row: u32, col: u32) -> Option<&CellData> {
        self.worksheet_data
            .get(&sheet_id)
            .and_then(|worksheet| worksheet.cells.get(&(row, col)))
    }

    pub fn defined_names(&self) -> &DefinedNameTable {
        &self.defined_names
    }

    pub fn defined_names_mut(&mut self) -> &mut DefinedNameTable {
        &mut self.defined_names
    }

    pub fn charts(&self) -> &BTreeMap<ChartId, ChartModel> {
        &self.charts
    }

    pub fn charts_mut(&mut self) -> &mut BTreeMap<ChartId, ChartModel> {
        &mut self.charts
    }

    pub fn drawings(&self) -> &BTreeMap<DrawingId, DrawingModel> {
        &self.drawings
    }

    pub fn drawings_mut(&mut self) -> &mut BTreeMap<DrawingId, DrawingModel> {
        &mut self.drawings
    }

    pub fn chart_sheets(&self) -> &BTreeMap<SheetId, ChartSheetBinding> {
        &self.chart_sheets
    }

    pub fn chart_sheets_mut(&mut self) -> &mut BTreeMap<SheetId, ChartSheetBinding> {
        &mut self.chart_sheets
    }

    pub fn chart_sheet(&self, sheet_id: SheetId) -> Option<&ChartSheetBinding> {
        self.chart_sheets.get(&sheet_id)
    }

    pub fn add_defined_name(
        &mut self,
        scope: NameScope,
        display_name: impl Into<String>,
        refers_to: FormulaSource,
        validation_mode: NameValidationMode,
    ) -> OmResult<DefinedNameId> {
        self.defined_names
            .add(scope, display_name, refers_to, validation_mode)
    }

    pub fn remove_defined_name(&mut self, scope: NameScope, name: &str) -> OmResult<DefinedName> {
        self.defined_names.remove(scope, name)
    }

    pub fn lookup_name(&self, current_sheet: Option<SheetId>, name: &str) -> Option<&DefinedName> {
        self.defined_names.lookup(current_sheet, name)
    }

    pub fn lookup_name_in_scope(&self, scope: NameScope, name: &str) -> Option<&DefinedName> {
        self.defined_names.lookup_in_scope(scope, name)
    }

    pub fn worksheet_data_for_sheet(&self, sheet_id: SheetId) -> OmResult<&WorksheetData> {
        self.ensure_worksheet_exists(sheet_id)?;
        self.worksheet_data.get(&sheet_id).ok_or_else(|| {
            OmError::new(
                OmErrorCode::NotFound,
                format!("unknown worksheet data for sheet {}", sheet_id.0),
            )
        })
    }

    pub fn worksheet_data_for_sheet_mut(
        &mut self,
        sheet_id: SheetId,
    ) -> OmResult<&mut WorksheetData> {
        self.ensure_worksheet_exists(sheet_id)?;
        self.worksheet_data.get_mut(&sheet_id).ok_or_else(|| {
            OmError::new(
                OmErrorCode::NotFound,
                format!("unknown worksheet data for sheet {}", sheet_id.0),
            )
        })
    }

    pub fn worksheet_data(&self) -> &BTreeMap<SheetId, WorksheetData> {
        &self.worksheet_data
    }

    /// The id formulas use for sheet `sheet` (zero-based) of external book `[book]`.
    pub fn external_sheet_id(book: usize, sheet: usize) -> SheetId {
        SheetId(EXTERNAL_SHEET_ID_BIT | ((book as u64) << 32) | sheet as u64)
    }

    /// Resolves an external sheet qualifier, `[1]Sheet1` or `[Book2.xlsx]Sheet1`, to the id of
    /// its cached sheet. A bracketed file name matches a link target's file name, and a path
    /// before it (`C:\Data\[Book2.xlsx]Sheet1`) is ignored.
    pub fn resolve_external_sheet(&self, qualifier: &str) -> Option<SheetId> {
        let qualifier = &qualifier[qualifier.find('[')?..];
        let (book, sheet) = qualifier.strip_prefix('[')?.split_once(']')?;
        let (book_index, cache) = self.external_book(book)?;
        let sheet_index = cache
            .sheet_names
            .iter()
            .position(|name| name.eq_ignore_ascii_case(sheet))?;
        Some(Self::external_sheet_id(book_index, sheet_index))
    }

    /// The one-based index and cache of an external book named by position (`1`) or by the file
    /// name of its link target (`Book2.xlsx`).
    pub fn external_book(&self, book: &str) -> Option<(usize, &ExternalBookCache)> {
        let book_index = match book.parse::<usize>() {
            Ok(index) => index,
            Err(_) => {
                self.external_books.iter().position(|cache| {
                    let target = cache.as_ref().and_then(|cache| cache.target.as_deref());
                    let target = target
                        .map(office_common::decoded_link_target)
                        .unwrap_or_default();
                    let file = target.rsplit(['/', '\\']).next();
                    file.is_some_and(|file| file.eq_ignore_ascii_case(book))
                })? + 1
            }
        };
        let cache = self
            .external_books
            .get(book_index.checked_sub(1)?)?
            .as_ref()?;
        Some((book_index, cache))
    }

    /// The one-based index of the external book and the zero-based one of its sheet that a
    /// sheet id stands for, unless it is that of a sheet of this workbook.
    pub fn external_sheet(sheet_id: SheetId) -> Option<(usize, usize)> {
        let book = ((sheet_id.0 & !EXTERNAL_SHEET_ID_BIT) >> 32) as usize;
        let sheet = (sheet_id.0 & 0xffff_ffff) as usize;
        (sheet_id.0 & EXTERNAL_SHEET_ID_BIT != 0).then_some((book, sheet))
    }

    /// The cells a formula reads for a sheet id: a worksheet of this workbook, or the cached
    /// values of an external sheet.
    pub fn formula_sheet_data(&self, sheet_id: SheetId) -> Option<&WorksheetData> {
        let Some((book, sheet)) = Self::external_sheet(sheet_id) else {
            return self.worksheet_data.get(&sheet_id);
        };
        self.external_books
            .get(book.checked_sub(1)?)?
            .as_ref()?
            .sheets
            .get(sheet)
    }

    pub fn replace_worksheet_data_for_sheet(
        &mut self,
        sheet_id: SheetId,
        worksheet_data: WorksheetData,
    ) -> OmResult<WorksheetData> {
        let current = self.worksheet_data_for_sheet_mut(sheet_id)?;
        Ok(std::mem::replace(current, worksheet_data))
    }

    pub fn insert_worksheet_with_data(
        &mut self,
        index: usize,
        worksheet: WorksheetModel,
        worksheet_data: WorksheetData,
    ) -> OmResult<()> {
        if index > self.worksheets.len() {
            return Err(OmError::invalid_argument(format!(
                "worksheet insertion index {index} exceeds worksheet count {}",
                self.worksheets.len()
            )));
        }
        self.validate_worksheet_metadata(&worksheet)?;
        if self
            .worksheets
            .iter()
            .any(|existing| existing.id == worksheet.id)
            || self.worksheet_data.contains_key(&worksheet.id)
        {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!("duplicate worksheet id {}", worksheet.id.0),
            ));
        }
        if self
            .worksheets
            .iter()
            .any(|existing| existing.name.eq_ignore_ascii_case(&worksheet.name))
        {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!("duplicate worksheet name: {}", worksheet.name),
            ));
        }
        if let Some(relationship_id) = worksheet.relationship_id.as_deref()
            && self
                .worksheets
                .iter()
                .any(|existing| existing.relationship_id.as_deref() == Some(relationship_id))
        {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!("duplicate worksheet relationship id {relationship_id}"),
            ));
        }
        if let Some(part_uri) = worksheet.part_uri.as_deref()
            && self.worksheets.iter().any(|existing| {
                existing
                    .part_uri
                    .as_deref()
                    .is_some_and(|existing| existing.eq_ignore_ascii_case(part_uri))
            })
        {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                format!("duplicate worksheet part URI {part_uri}"),
            ));
        }

        let sheet_id = worksheet.id;
        self.name_active_sheet();
        self.worksheets.insert(index, worksheet);
        self.worksheet_data.insert(sheet_id, worksheet_data);
        Ok(())
    }

    /// Takes a worksheet out of the workbook. What refers to it refers to nothing from then on.
    pub fn remove_worksheet_with_data(
        &mut self,
        sheet_id: SheetId,
    ) -> OmResult<(usize, WorksheetModel, WorksheetData)> {
        if self.worksheets.len() == 1 {
            return Err(OmError::new(
                OmErrorCode::InvalidState,
                "workbook must contain at least one worksheet",
            ));
        }
        let worksheet_index = self
            .worksheets
            .iter()
            .position(|worksheet| worksheet.id == sheet_id)
            .ok_or_else(|| {
                OmError::new(
                    OmErrorCode::NotFound,
                    format!("unknown worksheet {}", sheet_id.0),
                )
            })?;
        if !self.worksheet_data.contains_key(&sheet_id) {
            return Err(OmError::new(
                OmErrorCode::NotFound,
                format!("unknown worksheet data for sheet {}", sheet_id.0),
            ));
        }

        let sheets = self.worksheets.iter().map(|sheet| sheet.name.clone());
        let sheets = sheets.collect::<Vec<_>>();
        let worksheet = self.worksheets.remove(worksheet_index);
        let worksheet_data = self
            .worksheet_data
            .remove(&sheet_id)
            .expect("worksheet data presence was checked before mutation");
        self.leave_sheet(sheet_id, worksheet_index)?;
        self.follow_removed_worksheet(&worksheet, &worksheet_data, sheets)?;
        Ok((worksheet_index, worksheet, worksheet_data))
    }

    pub fn mark_worksheet_data_clean(&mut self) {
        for worksheet in self.worksheet_data.values_mut() {
            worksheet.dirty = false;
            worksheet.dirty_cells.clear();
        }
    }

    fn ensure_worksheet_exists(&self, sheet_id: SheetId) -> OmResult<()> {
        self.worksheet_index(sheet_id).map(|_| ())
    }

    fn worksheet_index(&self, sheet_id: SheetId) -> OmResult<usize> {
        self.worksheets
            .iter()
            .position(|worksheet| worksheet.id == sheet_id)
            .ok_or_else(|| {
                OmError::new(
                    OmErrorCode::NotFound,
                    format!("unknown worksheet {}", sheet_id.0),
                )
            })
    }

    pub fn get_range_values(&self, range: &RangeRef) -> OmResult<OmArray> {
        let (sheet_id, rect) = self.single_sheet_rect(range)?;
        let worksheet = self.worksheet_data_for_sheet(sheet_id)?;
        let mut values = Vec::with_capacity(rect.checked_cell_count_usize()?);

        for row in rect.row_first..=rect.row_last {
            for col in rect.col_first..=rect.col_last {
                let value = worksheet
                    .cells
                    .get(&(row, col))
                    .map(|cell| OmValue::from(cell.value.clone()))
                    .unwrap_or(OmValue::Empty);
                values.push(value);
            }
        }

        OmArray::new(rect.height() as usize, rect.width() as usize, values)
    }

    pub fn get_range_formulas(&self, range: &RangeRef) -> OmResult<OmArray> {
        let (sheet_id, rect) = self.single_sheet_rect(range)?;
        let worksheet = self.worksheet_data_for_sheet(sheet_id)?;
        let mut values = Vec::with_capacity(rect.checked_cell_count_usize()?);

        for row in rect.row_first..=rect.row_last {
            for col in rect.col_first..=rect.col_last {
                let value = match worksheet.cells.get(&(row, col)) {
                    Some(cell) => match &cell.formula {
                        Some(formula) => OmValue::Text(format!("={}", formula.text)),
                        None => OmValue::from(cell.value.clone()),
                    },
                    None => OmValue::Empty,
                };
                values.push(value);
            }
        }

        OmArray::new(rect.height() as usize, rect.width() as usize, values)
    }

    pub fn set_range_values(&mut self, range: &RangeRef, values: &OmArray) -> OmResult<()> {
        self.set_range_values_with_change(range, values).map(|_| ())
    }

    pub fn set_range_values_with_change(
        &mut self,
        range: &RangeRef,
        values: &OmArray,
    ) -> OmResult<bool> {
        let (sheet_id, rects) = self.same_sheet_rects(range)?;
        let mut updates = Vec::new();

        if rects.len() == 1 {
            let rect = rects[0];
            if values.rows != rect.height() as usize || values.cols != rect.width() as usize {
                return Err(OmError::invalid_argument(format!(
                    "range dimensions {}x{} do not match value matrix {}x{}",
                    rect.height(),
                    rect.width(),
                    values.rows,
                    values.cols,
                )));
            }

            updates.reserve(values.values.len());
            for row_offset in 0..values.rows {
                for col_offset in 0..values.cols {
                    let row = rect.row_first + row_offset as u32;
                    let col = rect.col_first + col_offset as u32;
                    let value = CellValue::try_from(
                        values.values[row_offset * values.cols + col_offset].clone(),
                    )?;
                    updates.push(EnteredCell::value(row, col, value));
                }
            }
        } else {
            if values.rows != 1 || values.cols != 1 {
                return Err(OmError::unsupported(
                    "multi-area range value assignment currently supports scalar values only",
                ));
            }

            let value = CellValue::try_from(values.values[0].clone())?;
            updates.reserve(checked_rect_cell_count_sum(&rects)?);
            for rect in &rects {
                for row in rect.row_first..=rect.row_last {
                    for col in rect.col_first..=rect.col_last {
                        updates.push(EnteredCell::value(row, col, value.clone()));
                    }
                }
            }
        }

        self.write_entered_cells(sheet_id, ReplacedCells::Areas(&rects), updates)
    }

    /// Writes values and formulas into cells, and makes what depends on them follow.
    pub fn enter_cells(&mut self, sheet_id: SheetId, cells: Vec<EnteredCell>) -> OmResult<bool> {
        for cell in &cells {
            ExcelLimits::validate_cell(cell.row, cell.col)?;
        }
        let keys = cells.iter().map(|cell| (cell.row, cell.col)).collect();
        self.write_entered_cells(sheet_id, ReplacedCells::Keys(&keys), cells)
    }

    fn write_entered_cells(
        &mut self,
        sheet_id: SheetId,
        replaced: ReplacedCells<'_>,
        cells: Vec<EnteredCell>,
    ) -> OmResult<bool> {
        let worksheet = self.worksheet_data_for_sheet_mut(sheet_id)?;
        worksheet.ensure_headers_get_no_formula(
            (cells.iter())
                .filter(|cell| cell.formula.is_some())
                .map(|cell| (cell.row, cell.col)),
        )?;
        worksheet
            .ensure_spill_children_are_not_edited(cells.iter().map(|cell| (cell.row, cell.col)))?;
        let mut changed = worksheet.leave_shared_formulas(replaced);
        for cell in cells {
            let EnteredCell {
                row,
                col,
                value,
                formula,
                is_dynamic_array,
            } = cell;
            let key = (row, col);
            let is_dynamic_formula = is_dynamic_array && formula.is_some();
            let unchanged = worksheet.cells.get(&key).is_some_and(|existing| {
                existing.value == value
                    && existing.formula == formula
                    && worksheet.dynamic_array_formulas.contains(&key) == is_dynamic_formula
                    && (formula.is_some()
                        || !worksheet.spill_owners.contains_key(&key)
                            && !worksheet.spill_ranges.contains_key(&key))
            });
            if unchanged {
                continue;
            }
            let metadata_changed = worksheet.prepare_cell_for_edit_with_change(key);
            let is_empty = matches!(value, CellValue::Blank) && formula.is_none();
            if let Some(existing) = worksheet.cells.get_mut(&key) {
                existing.value = value;
                existing.formula = formula;
                if is_empty && existing.style_id.is_none() {
                    worksheet.cells.remove(&key);
                }
            } else if !is_empty {
                let style_id = worksheet.inherited_style(key);
                worksheet.cells.insert(
                    key,
                    CellData {
                        value,
                        formula,
                        style_id,
                    },
                );
            } else if !metadata_changed {
                continue;
            }
            worksheet.dirty = true;
            worksheet.dirty_cells.insert(key);
            changed = true;
            if is_dynamic_formula {
                worksheet.dynamic_array_formulas.insert(key);
            }
        }

        self.follow_table_cells(sheet_id, replaced)?;
        Ok(changed)
    }

    pub fn set_range_formulas(&mut self, range: &RangeRef, values: &OmArray) -> OmResult<()> {
        self.set_range_formulas_with_change(range, values)
            .map(|_| ())
    }

    pub fn set_range_formulas_with_change(
        &mut self,
        range: &RangeRef,
        values: &OmArray,
    ) -> OmResult<bool> {
        self.set_range_formulas_impl(range, values, false, false)
    }

    pub fn set_range_dynamic_array_formulas(
        &mut self,
        range: &RangeRef,
        values: &OmArray,
    ) -> OmResult<()> {
        self.set_range_dynamic_array_formulas_with_change(range, values)
            .map(|_| ())
    }

    pub fn set_range_dynamic_array_formulas_with_change(
        &mut self,
        range: &RangeRef,
        values: &OmArray,
    ) -> OmResult<bool> {
        self.set_range_formulas_impl(range, values, true, false)
    }

    pub fn set_range_r1c1_formulas(&mut self, range: &RangeRef, values: &OmArray) -> OmResult<()> {
        self.set_range_r1c1_formulas_with_change(range, values)
            .map(|_| ())
    }

    pub fn set_range_r1c1_formulas_with_change(
        &mut self,
        range: &RangeRef,
        values: &OmArray,
    ) -> OmResult<bool> {
        self.set_range_formulas_impl(range, values, false, true)
    }

    pub fn set_range_dynamic_array_r1c1_formulas(
        &mut self,
        range: &RangeRef,
        values: &OmArray,
    ) -> OmResult<()> {
        self.set_range_dynamic_array_r1c1_formulas_with_change(range, values)
            .map(|_| ())
    }

    pub fn set_range_dynamic_array_r1c1_formulas_with_change(
        &mut self,
        range: &RangeRef,
        values: &OmArray,
    ) -> OmResult<bool> {
        self.set_range_formulas_impl(range, values, true, true)
    }

    fn set_range_formulas_impl(
        &mut self,
        range: &RangeRef,
        values: &OmArray,
        dynamic_array: bool,
        is_r1c1: bool,
    ) -> OmResult<bool> {
        let (sheet_id, rects) = self.same_sheet_rects(range)?;
        let mut updates = Vec::new();

        if rects.len() == 1 {
            let rect = rects[0];
            if values.rows != rect.height() as usize || values.cols != rect.width() as usize {
                return Err(OmError::invalid_argument(format!(
                    "range dimensions {}x{} do not match formula matrix {}x{}",
                    rect.height(),
                    rect.width(),
                    values.rows,
                    values.cols,
                )));
            }

            updates.reserve(values.values.len());
            for row_offset in 0..values.rows {
                for col_offset in 0..values.cols {
                    let row = rect.row_first + row_offset as u32;
                    let col = rect.col_first + col_offset as u32;
                    let value = values.values[row_offset * values.cols + col_offset].clone();
                    let (cell_value, formula) = match value {
                        OmValue::Text(text) => {
                            if let Some(formula_text) = text.strip_prefix('=') {
                                (
                                    CellValue::Blank,
                                    Some(FormulaSource {
                                        text: formula_text.to_string(),
                                        is_r1c1,
                                    }),
                                )
                            } else {
                                (CellValue::Text(text), None)
                            }
                        }
                        other => (CellValue::try_from(other)?, None),
                    };
                    updates.push(EnteredCell {
                        row,
                        col,
                        value: cell_value,
                        formula,
                        is_dynamic_array: dynamic_array,
                    });
                }
            }
        } else {
            if values.rows != 1 || values.cols != 1 {
                return Err(OmError::unsupported(
                    "multi-area range formula assignment currently supports scalar values only",
                ));
            }

            let (cell_value, formula) = match values.values[0].clone() {
                OmValue::Text(text) => {
                    if let Some(formula_text) = text.strip_prefix('=') {
                        (
                            CellValue::Blank,
                            Some(FormulaSource {
                                text: formula_text.to_string(),
                                is_r1c1,
                            }),
                        )
                    } else {
                        (CellValue::Text(text), None)
                    }
                }
                other => (CellValue::try_from(other)?, None),
            };
            updates.reserve(checked_rect_cell_count_sum(&rects)?);
            let first = (rects[0].row_first, rects[0].col_first);
            for rect in &rects {
                for row in rect.row_first..=rect.row_last {
                    for col in rect.col_first..=rect.col_last {
                        let formula = formula
                            .as_ref()
                            .map(|formula| formula.copied(first, (row, col)));
                        updates.push(EnteredCell {
                            row,
                            col,
                            value: cell_value.clone(),
                            formula,
                            is_dynamic_array: dynamic_array,
                        });
                    }
                }
            }
        }

        self.write_entered_cells(sheet_id, ReplacedCells::Areas(&rects), updates)
    }

    pub fn replace_cells_with_change(
        &mut self,
        sheet_id: SheetId,
        replacements: BTreeMap<(u32, u32), Option<CellData>>,
    ) -> OmResult<bool> {
        self.write_cells(sheet_id, replacements, CellBatchMutationKind::Replace)
    }

    pub fn rearrange_cells_with_change(
        &mut self,
        sheet_id: SheetId,
        replacements: BTreeMap<(u32, u32), Option<CellData>>,
    ) -> OmResult<bool> {
        self.write_cells(sheet_id, replacements, CellBatchMutationKind::Rearrange)
    }

    pub fn shift_cells_with_change(
        &mut self,
        sheet_id: SheetId,
        rect: Rect,
        direction: CellShiftDirection,
    ) -> OmResult<bool> {
        self.shift_cells(sheet_id, CellShift::new(rect, direction))
    }

    /// Inserts or deletes cells and moves the ones after them, with everything that refers to
    /// them. A shift that something cannot follow is refused before anything changes.
    pub fn shift_cells(&mut self, sheet_id: SheetId, cells: CellShift) -> OmResult<bool> {
        self.shift_cells_or_rest(sheet_id, cells, true)
    }

    /// How the sheets that references name, or are on, relate to a worksheet that is edited.
    fn sheet_matcher(
        &self,
        sheet_id: SheetId,
    ) -> impl Fn(Option<SheetId>, Option<&str>) -> SheetMatch + use<> {
        let sheet_names = self
            .worksheets
            .iter()
            .map(|worksheet| (worksheet.name.to_lowercase(), worksheet.id))
            .collect::<BTreeMap<_, _>>();
        move |owner, qualifier| match qualifier {
            None => match owner {
                Some(owner) if owner == sheet_id => SheetMatch::Edited,
                Some(_) => SheetMatch::Other,
                None => SheetMatch::Unknown,
            },
            Some(name) => match sheet_names.get(&name.to_lowercase()) {
                Some(&id) if id == sheet_id => SheetMatch::Edited,
                // A sheet the workbook does not have holds no cell this edit moves.
                Some(_) | None => SheetMatch::Other,
            },
        }
    }

    /// The formulas of cells that change with a shift of cells, by the cells before it, and the
    /// shared-formula groups that become ordinary formulas because of that.
    fn formula_rewrites(
        &self,
        sheet_id: SheetId,
        shift: &impl ReferenceShift,
        member: &str,
    ) -> OmResult<(FormulaRewrites, BTreeSet<GroupKey>)> {
        let classify = self.sheet_matcher(sheet_id);
        let mut formula_rewrites = Vec::new();
        let mut unshared_groups = BTreeSet::new();
        for (&owner_sheet_id, owner) in &self.worksheet_data {
            for (&(row, col), cell) in &owner.cells {
                let Some(formula) = &cell.formula else {
                    continue;
                };
                let blocked = || {
                    OmError::unsupported(format!(
                        "Range.{member} structural formula retarget is not implemented for worksheet {} cell R{}C{}",
                        owner_sheet_id.0, row, col
                    ))
                };
                let rewritten = if formula.is_r1c1 {
                    // R1C1 references are relative to their cell, so the formula is retargeted in
                    // A1 form at the cell's old position and rewritten relative to where it lands.
                    let a1 = convert_formula_r1c1_to_a1(&formula.text, row, col);
                    let retargeted = retarget_formula_references(&a1, shift, false, |q| {
                        classify(Some(owner_sheet_id), q)
                    })
                    .map_err(|_| blocked())?;
                    let (new_row, new_col) = if owner_sheet_id == sheet_id {
                        shift.cell((row, col)).unwrap_or((row, col))
                    } else {
                        (row, col)
                    };
                    let moved = convert_formula_a1_to_r1c1(&retargeted, new_row, new_col);
                    if moved == convert_formula_a1_to_r1c1(&a1, row, col) {
                        formula.text.clone()
                    } else {
                        moved
                    }
                } else {
                    retarget_formula_references(&formula.text, shift, false, |q| {
                        classify(Some(owner_sheet_id), q)
                    })
                    .map_err(|_| blocked())?
                };
                if rewritten != formula.text {
                    // A shared formula's children derive from its master, so a group whose
                    // members diverge is unshared into ordinary formulas.
                    if let Some((anchor, group)) = owner.formula_group_owner_for_key((row, col))
                        && group.kind == FormulaGroupKind::Shared
                    {
                        unshared_groups.insert((owner_sheet_id, anchor));
                    }
                    formula_rewrites.push((owner_sheet_id, (row, col), rewritten));
                }
            }
        }
        Ok((formula_rewrites, unshared_groups))
    }

    /// Takes away shared-formula groups whose members get formulas of their own.
    fn take_shared_groups(
        &mut self,
        groups: &BTreeSet<GroupKey>,
        member: &str,
    ) -> OmResult<Vec<(GroupKey, FormulaGroup)>> {
        // Every member of an unshared group needs its own formula text, which the runtime expands
        // from the master when a workbook opens.
        for &(owner_sheet_id, anchor) in groups {
            let owner = self.worksheet_data_for_sheet(owner_sheet_id)?;
            let group = &owner.formula_groups[&anchor];
            if let Some(missing) = std::iter::once(anchor)
                .chain(group.members.iter().copied())
                .find(|key| {
                    owner
                        .cells
                        .get(key)
                        .is_none_or(|cell| cell.formula.is_none())
                })
            {
                return Err(OmError::unsupported(format!(
                    "Range.{member} structural shared formula retarget requires expanded formula text for worksheet {} cell R{}C{}",
                    owner_sheet_id.0, missing.0, missing.1,
                )));
            }
        }
        let mut taken = Vec::new();
        for &(owner_sheet_id, anchor) in groups {
            let owner = self.worksheet_data_for_sheet_mut(owner_sheet_id)?;
            if let Some(group) = owner.formula_groups.remove(&anchor) {
                taken.push(((owner_sheet_id, anchor), group));
            }
        }
        Ok(taken)
    }

    /// Marks the former members of shared-formula groups as rewritten, wherever they now are.
    fn mark_unshared(
        &mut self,
        sheet_id: SheetId,
        groups: Vec<(GroupKey, FormulaGroup)>,
        shift: &impl ReferenceShift,
    ) -> OmResult<()> {
        for ((owner_sheet_id, anchor), group) in groups {
            let owner = self.worksheet_data_for_sheet_mut(owner_sheet_id)?;
            for key in std::iter::once(anchor).chain(group.members) {
                if owner_sheet_id != sheet_id {
                    owner.dirty_cells.insert(key);
                } else if let Some(key) = shift.cell(key) {
                    owner.dirty_cells.insert(key);
                }
            }
            owner.dirty = true;
        }
        Ok(())
    }

    /// `shift_cells`, or all of it but the cells themselves, the formulas in them, and the styles
    /// and layouts of rows, which [`delete_rows`](Self::delete_rows) moves for many shifts at once.
    fn shift_cells_or_rest(
        &mut self,
        sheet_id: SheetId,
        cells: CellShift,
        moves_cells: bool,
    ) -> OmResult<bool> {
        let CellShift {
            rect, direction, ..
        } = cells;
        ExcelLimits::validate_rect(rect)?;
        let (operation, member) = match direction {
            CellShiftDirection::Up | CellShiftDirection::Left => ("delete", "Delete"),
            CellShiftDirection::Down | CellShiftDirection::Right => ("insert", "Insert"),
        };
        let shift = cells.structural();
        self.worksheet_data_for_sheet(sheet_id)?
            .ensure_inserted_format_fits(shift)?;
        let classify = self.sheet_matcher(sheet_id);
        let (formula_rewrites, mut unshared_groups) = if moves_cells {
            self.formula_rewrites(sheet_id, &shift, member)?
        } else {
            Default::default()
        };
        let mut name_rewrites = Vec::<(DefinedNameId, FormulaSource)>::new();
        let mut moved_validations = Vec::<(SheetId, MovedRules<DataValidation>)>::new();
        let mut moved_formats = Vec::<(SheetId, MovedRules<ConditionalFormat>)>::new();
        let mut moved_sparklines = Vec::<(SheetId, Vec<SparklineGroup>)>::new();
        for (&owner_sheet_id, owner) in &self.worksheet_data {
            let is_edited = owner_sheet_id == sheet_id;
            let retarget = |formula: &str| {
                retarget_formula_references(formula, shift, false, |q| {
                    classify(Some(owner_sheet_id), q)
                })
            };
            let blocked = |kind: &str, index: usize| {
                OmError::unsupported(format!(
                    "Range.{member} structural {kind} formula retarget is not implemented for worksheet {} formula {}",
                    owner_sheet_id.0,
                    index + 1,
                ))
            };
            let validations = &owner.structural_owners.validations;
            if !validations.is_empty() {
                let moved = moved_rules(validations, is_edited.then_some(shift), retarget)
                    .map_err(|index| blocked("data-validation", index))?;
                moved_validations.push((owner_sheet_id, moved));
            }
            let formats = &owner.structural_owners.conditional_formats;
            if !formats.is_empty() {
                let moved = moved_rules(formats, is_edited.then_some(shift), retarget)
                    .map_err(|index| blocked("conditional-format", index))?;
                moved_formats.push((owner_sheet_id, moved));
            }
            let groups = owner.sparkline_groups();
            let moved = moved_groups(groups, is_edited.then_some(shift), |formula| {
                retarget(formula).ok()
            });
            if moved != groups {
                moved_sparklines.push((owner_sheet_id, moved));
            }
            owner.ensure_tables_are_read(owner_sheet_id, member)?;
        }
        for defined_name in self.defined_names.iter() {
            let blocked = || {
                let scope = match defined_name.scope {
                    NameScope::Workbook => "workbook".to_string(),
                    NameScope::Worksheet(sheet_id) => format!("worksheet {}", sheet_id.0),
                };
                OmError::unsupported(format!(
                    "Range.{member} structural defined-name retarget is not implemented for {scope} name '{}'",
                    defined_name.display_name
                ))
            };
            let refers_to = &defined_name.refers_to;
            // Unqualified references have no sheet to classify. An R1C1 name is retargeted in A1
            // form relative to A1, where name text is anchored.
            let text = if refers_to.is_r1c1 {
                convert_formula_r1c1_to_a1(&refers_to.text, 1, 1)
            } else {
                refers_to.text.clone()
            };
            let retarget = |in_name| {
                retarget_formula_references(&text, shift, in_name, |q| classify(None, q))
                    .map_err(|_| blocked())
            };
            let rewritten = retarget(true)?;
            // What Excel makes of a relative print area or print title is not known.
            if defined_name.display_name.starts_with("_xlnm.") && rewritten != retarget(false)? {
                return Err(blocked());
            }
            if rewritten != text {
                let rewritten = if refers_to.is_r1c1 {
                    convert_formula_a1_to_r1c1(&rewritten, 1, 1)
                } else {
                    rewritten
                };
                name_rewrites.push((
                    defined_name.id,
                    FormulaSource {
                        text: rewritten,
                        is_r1c1: refers_to.is_r1c1,
                    },
                ));
            }
        }
        let tables = self.prepare_table_shift(sheet_id, cells, member, |owner, qualifier| {
            classify(Some(owner), qualifier)
        })?;
        let affected_rect = cells.affected();
        let (charts, drawings) =
            self.prepare_structural_graphic_retargets(sheet_id, shift, member, &|qualifier| {
                classify(None, qualifier)
            })?;
        let worksheet = self.worksheet_data_for_sheet(sheet_id)?;
        // Merged ranges and row and column metadata move, and the ones on deleted cells go. A band
        // that cuts through a merged range is refused. A merged range that loses rows or columns
        // shrinks. Whether the value of a deleted top-left cell moves to the new one is not
        // established, so that deletion is refused.
        let merged_blocks = |range: &&Rect| {
            // Excel unmerges ranges that a partial shift crosses.
            shift.cuts(**range)
                || shift.partially_deletes(**range)
                    && (!shift.is_whole()
                        || shift
                            .shift_cell((range.row_first, range.col_first))
                            .is_none()
                            && worksheet
                                .cells
                                .get(&(range.row_first, range.col_first))
                                .is_some_and(|cell| {
                                    cell.formula.is_some()
                                        || !matches!(cell.value, CellValue::Blank)
                                }))
        };
        if let Some(merged_range) = worksheet
            .structural_owners
            .merged_ranges
            .iter()
            .find(merged_blocks)
        {
            return Err(OmError::unsupported(format!(
                "Range.{member} structural merged-cell retarget is not implemented for worksheet {} range R{}C{}:R{}C{}",
                sheet_id.0,
                merged_range.row_first,
                merged_range.col_first,
                merged_range.row_last,
                merged_range.col_last,
            )));
        }
        // Excel lets no edit change the size of a pivot table.
        if let Some(range) = worksheet
            .structural_owners
            .pivot_table_ranges
            .iter()
            .find(|range| {
                shift.cuts(**range)
                    || shift.shift_rect(**range).is_none_or(|moved| {
                        moved.width() != range.width() || moved.height() != range.height()
                    })
            })
        {
            return Err(OmError::unsupported(format!(
                "Range.{member} cannot change part of the pivot table of worksheet {} at R{}C{}:R{}C{}",
                sheet_id.0, range.row_first, range.col_first, range.row_last, range.col_last,
            )));
        }
        let mut protected_keys = Vec::new();
        // An array moves with its cells or goes with them. An edit inside one would resize it,
        // which Excel refuses for a fixed-size array and answers with a new spill otherwise.
        let mut moved_arrays = Vec::new();
        let single_cell_arrays = worksheet
            .dynamic_array_formulas
            .iter()
            .filter(|anchor| !worksheet.spill_ranges.contains_key(anchor))
            .map(|&anchor| (anchor, Rect::single_cell(anchor.0, anchor.1)));
        let fixed_arrays = worksheet
            .formula_groups
            .iter()
            .filter(|(_, group)| group.kind == FormulaGroupKind::LegacyArray)
            .map(|(&anchor, group)| (anchor, group.range));
        for (anchor, range) in worksheet
            .spill_ranges
            .iter()
            .map(|(&anchor, &range)| (anchor, range))
            .chain(single_cell_arrays)
            .chain(fixed_arrays)
        {
            if !affected_rect.overlaps(&range) {
                continue;
            }
            let moved = Some(range)
                .filter(|range| !shift.cuts(*range))
                .map(|range| shift.shift_rect(range))
                .filter(|moved| {
                    moved.is_none_or(|moved| {
                        moved.width() == range.width() && moved.height() == range.height()
                    })
                });
            match moved {
                // An insert at the end of the grid would push cells off it.
                Some(moved) if moved.is_some() || operation == "delete" => {
                    moved_arrays.push(anchor);
                }
                _ => protected_keys.push((
                    affected_rect.row_first.max(range.row_first),
                    affected_rect.col_first.max(range.col_first),
                )),
            }
        }
        for (&anchor, group) in &worksheet.formula_groups {
            match group.kind {
                FormulaGroupKind::Shared
                    if moves_cells
                        && std::iter::once(anchor)
                            .chain(group.members.iter().copied())
                            .any(|(row, col)| affected_rect.contains(row, col)) =>
                {
                    unshared_groups.insert((sheet_id, anchor));
                }
                FormulaGroupKind::Shared | FormulaGroupKind::LegacyArray => {}
                FormulaGroupKind::DataTable => {
                    if affected_rect.overlaps(&group.range) {
                        protected_keys.push((
                            affected_rect.row_first.max(group.range.row_first),
                            affected_rect.col_first.max(group.range.col_first),
                        ));
                    }
                }
            }
        }
        protected_keys.sort_unstable();
        worksheet.ensure_spill_topology_is_not_modified(protected_keys, operation)?;

        let hidden_rows = if moves_cells {
            worksheet.hidden_rows_that_move(&shift)
        } else {
            BTreeSet::new()
        };
        let source_cells = if moves_cells {
            worksheet
                .cells
                .iter()
                .filter(|((row, col), _)| affected_rect.contains(*row, *col))
                .map(|(&key, cell)| (key, cell.clone()))
                .collect::<Vec<_>>()
        } else {
            Vec::new()
        };
        let mut replacements = source_cells
            .iter()
            .map(|(key, _)| (*key, None))
            .collect::<BTreeMap<_, _>>();
        for (key, cell) in source_cells {
            // The empty cells that a table takes in are after the last cell that moves.
            let is_taken_in = cells.until.is_some_and(|until| {
                let index = if shift.axis == StructuralAxis::Rows {
                    key.0
                } else {
                    key.1
                };
                index.saturating_add(shift.count) > until
            });
            if is_taken_in {
                continue;
            }
            match shift.shift_cell(key) {
                Some(key) => {
                    replacements.insert(key, Some(cell));
                }
                None if shift.insert => {
                    return Err(OmError::invalid_argument(format!(
                        "Range.Insert would shift cells beyond worksheet {}",
                        if shift.axis == StructuralAxis::Rows {
                            "rows"
                        } else {
                            "columns"
                        }
                    )));
                }
                None => {}
            }
        }

        let removed_groups = self.take_shared_groups(&unshared_groups, member)?;
        let detached_arrays = self
            .worksheet_data_for_sheet_mut(sheet_id)?
            .detach_arrays(&moved_arrays);
        let moved_keys = replacements.keys().copied().collect::<Vec<_>>();
        match self.apply_cell_batch_with_change(
            sheet_id,
            replacements,
            CellBatchMutationKind::Rearrange,
        ) {
            Ok(_) => {
                let worksheet = self.worksheet_data_for_sheet_mut(sheet_id)?;
                // Also a cell that is like the one before it in its place brings what the source
                // says about it.
                worksheet.dirty_cells.extend(moved_keys);
                worksheet.attach_arrays(detached_arrays, Some(shift));
            }
            Err(error) => {
                self.worksheet_data_for_sheet_mut(sheet_id)?
                    .attach_arrays(detached_arrays, None);
                for ((owner_sheet_id, anchor), group) in removed_groups {
                    self.worksheet_data_for_sheet_mut(owner_sheet_id)?
                        .formula_groups
                        .insert(anchor, group);
                }
                return Err(error);
            }
        }
        self.mark_unshared(sheet_id, removed_groups, &shift)?;
        self.apply_formula_rewrites(sheet_id, &shift, formula_rewrites)?;
        for (name_id, refers_to) in name_rewrites {
            self.defined_names.set_refers_to_by_id(name_id, refers_to)?;
        }
        self.charts = charts;
        self.drawings = drawings;
        let worksheet = self.worksheet_data_for_sheet_mut(sheet_id)?;
        for group in worksheet.formula_groups.values_mut() {
            let inputs = std::mem::take(&mut group.inputs);
            group.inputs = inputs
                .into_iter()
                .filter_map(|cell| shift.shift_cell(cell))
                .collect();
        }
        let owners = &mut worksheet.structural_owners;
        // Row metadata spans every column and column metadata every row, so each moves only along
        // its own axis.
        let axis_metadata = match shift.axis {
            StructuralAxis::Rows => &mut owners.row_metadata_ranges,
            StructuralAxis::Columns => &mut owners.column_metadata_ranges,
        };
        *axis_metadata = axis_metadata
            .iter()
            .filter_map(|range| shift.shift_rect(*range))
            .collect();
        if moves_cells {
            worksheet.shift_formats(shift);
        }
        if let Some((first, last)) = worksheet.shift_filters(shift)
            && moves_cells
        {
            worksheet.show_rows(first, last)?;
        }
        worksheet.shift_annotations(shift);
        let owners = &mut worksheet.structural_owners;
        // A merge that shrinks to one cell is no merge.
        owners.merged_ranges = owners
            .merged_ranges
            .iter()
            .filter_map(|range| shift.shift_rect(*range))
            .filter(|range| range.width() > 1 || range.height() > 1)
            .collect();
        for range in &mut owners.pivot_table_ranges {
            *range = shift.shift_rect(*range).unwrap_or(*range);
        }
        worksheet.structural_shifts.push(shift);
        worksheet.dirty = true;
        for (owner, moved) in moved_validations {
            let worksheet = self.worksheet_data_for_sheet_mut(owner)?;
            worksheet.structural_owners.validations = moved.rules;
            worksheet.layout_changes.validations |= moved.must_be_written;
            worksheet.dirty |= moved.must_be_written;
        }
        for (owner, moved) in moved_formats {
            let worksheet = self.worksheet_data_for_sheet_mut(owner)?;
            worksheet.structural_owners.conditional_formats = moved.rules;
            // A part that was split off is a rule of its own.
            worksheet.structural_owners.number_conditional_formats();
            worksheet.layout_changes.conditional_formats |= moved.must_be_written;
            worksheet.dirty |= moved.must_be_written;
        }
        for (owner, groups) in moved_sparklines {
            let worksheet = self.worksheet_data_for_sheet_mut(owner)?;
            worksheet.structural_owners.sparkline_groups = groups;
            worksheet.sparklines_changed(true);
        }
        self.finish_table_shift(sheet_id, tables)?;
        self.worksheet_data_for_sheet_mut(sheet_id)?
            .move_hidden_rows(&hidden_rows, &shift)?;
        if let Some(sheet_name) = self
            .worksheets
            .iter()
            .find(|worksheet| worksheet.id == sheet_id)
            .map(|worksheet| worksheet.name.clone())
        {
            self.reference_changes.push(ReferenceChange::Shifted {
                sheet_id,
                sheet_name,
                shift,
            });
        }
        Ok(true)
    }

    /// Charts and drawings after a whole-row or whole-column shift of `sheet_id`, prepared on
    /// copies so a refused shift changes nothing. Series sources on the edited sheet move like
    /// formulas, and chart frames hosted on it move their cell anchors; a move-only frame keeps its
    /// extent. A source whose cells are deleted becomes `#REF!`. Unresolved R1C1 or 3D sources, opaque
    /// drawing objects, and cell-bound absolute anchors are refused.
    fn prepare_structural_graphic_retargets(
        &self,
        sheet_id: SheetId,
        shift: StructuralShift,
        member: &str,
        classify: &dyn Fn(Option<&str>) -> SheetMatch,
    ) -> OmResult<(
        BTreeMap<ChartId, ChartModel>,
        BTreeMap<DrawingId, DrawingModel>,
    )> {
        let mut charts = self.charts.clone();
        for (&chart_id, chart) in &mut charts {
            let mut chart_changed = false;
            for (series_index, series) in chart.series.iter_mut().enumerate() {
                for (source_name, source) in [
                    ("name", series.name.as_mut()),
                    ("x-values", series.x_values.as_mut()),
                    ("values", series.values.as_mut()),
                    ("bubble-size", series.bubble_size.as_mut()),
                ] {
                    let Some(source) = source else {
                        continue;
                    };
                    let blocked = |detail: &str| {
                        OmError::unsupported(format!(
                            "Range.{member} structural chart source retarget is not implemented for chart {} series {} {source_name} {detail}",
                            chart_id.0,
                            series_index + 1,
                        ))
                    };
                    let mut source_changed = false;
                    let mut references = vec![(&mut source.raw, &mut source.resolved)];
                    if let Some(full_reference) = source.full_reference.as_mut() {
                        references.push((&mut full_reference.raw, &mut full_reference.resolved));
                    }
                    for (raw, resolved) in references {
                        let Some(target) = resolved.as_mut() else {
                            if raw.is_r1c1 {
                                return Err(blocked("unresolved reference"));
                            }
                            // Such as a series name of several cells, in a pivot chart.
                            let text =
                                retarget_formula_references(&raw.text, shift, false, classify)
                                    .map_err(|_| blocked("reference text"))?;
                            source_changed |= text != raw.text;
                            raw.text = text;
                            continue;
                        };
                        let ReferenceTarget::Range(range) = target else {
                            continue;
                        };
                        let mut areas = Vec::with_capacity(range.areas().len());
                        let (mut moved, mut deleted) = (false, false);
                        for area in range.areas() {
                            let mut area = *area;
                            match area.scope {
                                SheetScope::Multi3D { .. } => return Err(blocked("3D range")),
                                SheetScope::Single(owner) if owner == sheet_id => {
                                    match shift.shift_rect(area.rect) {
                                        Some(rect) => {
                                            moved |= rect != area.rect;
                                            area.rect = rect;
                                        }
                                        None => deleted = true,
                                    }
                                }
                                SheetScope::Single(_) => {}
                            }
                            areas.push(area);
                        }
                        if !moved && !deleted {
                            continue;
                        }
                        if raw.is_r1c1 {
                            return Err(blocked("R1C1 reference"));
                        }
                        raw.text = retarget_formula_references(&raw.text, shift, false, classify)
                            .map_err(|_| blocked("reference text"))?;
                        if deleted {
                            // The source reads `Sheet1!#REF!`, and the chart keeps the values it
                            // cached, as it does when a file already holds such a source.
                            *resolved = None;
                        } else {
                            *range = RangeSet::new(range.workbook_id(), areas)?;
                        }
                        source_changed = true;
                    }
                    if source_changed {
                        source.dirty = true;
                        chart_changed = true;
                    }
                }
            }
            if chart_changed {
                // The save moves the references of a chart part, which keeps the rest of its text.
                if chart.raw_part_uri.is_none() {
                    chart.content_dirty = true;
                    chart.dirty = true;
                }
            }
        }

        let moved_marker = |zero_based: u32| -> u32 {
            match shift.shift_index(zero_based + 1) {
                Some(moved) => moved - 1,
                // Pushed past the grid by an insert, or inside a deleted span.
                None if shift.insert => shift.axis_max() - 1,
                None => shift.first - 1,
            }
        };
        let axis_of = |marker: &office_common::CellMarker| match shift.axis {
            StructuralAxis::Rows => marker.row_zero_based,
            StructuralAxis::Columns => marker.col_zero_based,
        };
        let with_axis = |marker: &office_common::CellMarker, value: u32, collapsed: bool| {
            let mut marker = *marker;
            match shift.axis {
                StructuralAxis::Rows => {
                    marker.row_zero_based = value;
                    if collapsed {
                        marker.row_offset = office_common::Emu(0);
                    }
                }
                StructuralAxis::Columns => {
                    marker.col_zero_based = value;
                    if collapsed {
                        marker.col_offset = office_common::Emu(0);
                    }
                }
            }
            marker
        };
        let is_deleted = |zero_based: u32| shift.shift_index(zero_based + 1).is_none();
        let mut drawings = self.drawings.clone();
        for (&drawing_id, drawing) in &mut drawings {
            if drawing.host_sheet_id != sheet_id {
                continue;
            }
            let mut drawing_changed = false;
            for object in &mut drawing.objects {
                let chart_object = match object {
                    // Pictures and shapes move in the drawing part when the save replays the
                    // worksheet's recorded shifts; only cell or absolute anchors can be replayed.
                    // Banded shifts leave pictures and shapes in place, so one whose anchor cells
                    // the band reaches, or whose anchor cannot be read, is refused.
                    DrawingObjectModel::UnsupportedRaw {
                        id, raw_anchor_xml, ..
                    } if !shift.is_whole() => match raw_anchor_cell_rect(raw_anchor_xml) {
                        Some(None) => continue,
                        Some(Some(rect)) if !shift.reaches(rect) => continue,
                        _ => {
                            return Err(OmError::unsupported(format!(
                                "Range.{member} structural drawing anchor retarget is not implemented for drawing {} object {} worksheet {} opaque anchor",
                                drawing_id.0, id.0, sheet_id.0,
                            )));
                        }
                    },
                    DrawingObjectModel::UnsupportedRaw {
                        id, raw_anchor_xml, ..
                    } => {
                        let open_tag = raw_anchor_xml.trim_start();
                        let open_tag =
                            &open_tag[..open_tag.find(['>', ' ']).unwrap_or(open_tag.len())];
                        if ["twoCellAnchor", "oneCellAnchor", "absoluteAnchor"]
                            .iter()
                            .any(|kind| open_tag.ends_with(kind))
                        {
                            continue;
                        }
                        return Err(OmError::unsupported(format!(
                            "Range.{member} structural drawing anchor retarget is not implemented for drawing {} object {} worksheet {} opaque anchor",
                            drawing_id.0, id.0, sheet_id.0,
                        )));
                    }
                    DrawingObjectModel::ChartFrame(chart_object) => chart_object,
                };
                let blocked = |detail: &str| {
                    OmError::unsupported(format!(
                        "Range.{member} structural drawing anchor retarget is not implemented for drawing {} object {} worksheet {} {detail}",
                        drawing_id.0, chart_object.id.0, sheet_id.0,
                    ))
                };
                if !shift.is_whole() {
                    // Banded shifts leave chart frames in place; frames over shifted cells refuse.
                    let markers = match chart_object.anchor.as_ref() {
                        Some(office_common::DrawingAnchor::TwoCell(anchor)) => {
                            Some((anchor.from, anchor.to))
                        }
                        Some(office_common::DrawingAnchor::OneCell(anchor)) => {
                            Some((anchor.from, anchor.from))
                        }
                        Some(office_common::DrawingAnchor::Absolute(_))
                            if chart_object.placement == ObjectPlacement::FreeFloating =>
                        {
                            None
                        }
                        _ => return Err(blocked("anchor over shifted cells")),
                    };
                    if let Some((from, to)) = markers {
                        let rect = Rect {
                            row_first: from.row_zero_based + 1,
                            row_last: to.row_zero_based.max(from.row_zero_based) + 1,
                            col_first: from.col_zero_based + 1,
                            col_last: to.col_zero_based.max(from.col_zero_based) + 1,
                        };
                        if shift.reaches(rect) {
                            return Err(blocked(&format!(
                                "range R{}C{}:R{}C{}",
                                rect.row_first, rect.col_first, rect.row_last, rect.col_last
                            )));
                        }
                    }
                    continue;
                }
                let anchor = match chart_object.anchor.as_ref() {
                    Some(office_common::DrawingAnchor::TwoCell(anchor)) => {
                        let from = axis_of(&anchor.from);
                        let to = axis_of(&anchor.to);
                        let new_from = moved_marker(from);
                        let new_to = if chart_object.placement == ObjectPlacement::MoveOnly {
                            (new_from + (to - from.min(to))).min(shift.axis_max() - 1)
                        } else {
                            moved_marker(to).max(new_from)
                        };
                        let mut anchor = anchor.clone();
                        anchor.from = with_axis(&anchor.from, new_from, is_deleted(from));
                        anchor.to = with_axis(&anchor.to, new_to, is_deleted(to));
                        Some(office_common::DrawingAnchor::TwoCell(anchor))
                    }
                    Some(office_common::DrawingAnchor::OneCell(anchor)) => {
                        let from = axis_of(&anchor.from);
                        let mut anchor = anchor.clone();
                        anchor.from = with_axis(&anchor.from, moved_marker(from), is_deleted(from));
                        Some(office_common::DrawingAnchor::OneCell(anchor))
                    }
                    Some(office_common::DrawingAnchor::Absolute(_))
                        if chart_object.placement == ObjectPlacement::FreeFloating =>
                    {
                        None
                    }
                    Some(office_common::DrawingAnchor::Absolute(_)) => {
                        return Err(blocked("cell-bound absolute anchor"));
                    }
                    Some(office_common::DrawingAnchor::UnsupportedRaw) | None => {
                        return Err(blocked("unresolved anchor"));
                    }
                };
                if let Some(anchor) = anchor
                    && chart_object.anchor.as_ref() != Some(&anchor)
                {
                    chart_object.anchor = Some(anchor);
                    chart_object.dirty = true;
                    drawing_changed = true;
                }
            }
            if drawing_changed {
                drawing.dirty = true;
            }
        }
        Ok((charts, drawings))
    }

    /// Writes formula and defined-name texts that a whole-row or whole-column shift retargeted,
    /// placing each cell formula at the position its cell moved to.
    fn apply_formula_rewrites(
        &mut self,
        sheet_id: SheetId,
        shift: &impl ReferenceShift,
        rewrites: FormulaRewrites,
    ) -> OmResult<()> {
        for (owner_sheet_id, key, text) in rewrites {
            let key = if owner_sheet_id == sheet_id {
                match shift.cell(key) {
                    Some(key) => key,
                    None => continue,
                }
            } else {
                key
            };
            let worksheet = self.worksheet_data_for_sheet_mut(owner_sheet_id)?;
            let Some(formula) = worksheet
                .cells
                .get_mut(&key)
                .and_then(|cell| cell.formula.as_mut())
            else {
                continue;
            };
            formula.text = text;
            worksheet.dirty = true;
            worksheet.dirty_cells.insert(key);
        }
        Ok(())
    }

    pub fn fill_cells_with_change(
        &mut self,
        sheet_id: SheetId,
        source_keys: BTreeSet<(u32, u32)>,
        replacements: BTreeMap<(u32, u32), Option<CellData>>,
    ) -> OmResult<bool> {
        let worksheet = self.worksheet_data_for_sheet(sheet_id)?;
        for &(row, col) in &source_keys {
            ExcelLimits::validate_cell(row, col)?;
        }
        for &(row, col) in replacements.keys() {
            ExcelLimits::validate_cell(row, col)?;
        }
        if replacements.is_empty() {
            return Ok(false);
        }
        if source_keys.is_empty() {
            return Err(OmError::invalid_argument(
                "fill cell batch requires at least one source cell",
            ));
        }
        worksheet.ensure_spill_topology_is_not_modified(
            source_keys
                .iter()
                .copied()
                .chain(replacements.keys().copied()),
            "fill",
        )?;
        self.write_cells(sheet_id, replacements, CellBatchMutationKind::Rearrange)
    }

    pub fn validate_copy_source_cells(
        &self,
        sheet_id: SheetId,
        source_keys: &BTreeSet<(u32, u32)>,
    ) -> OmResult<()> {
        self.validate_transfer_source_cells(sheet_id, source_keys, "copy")
    }

    /// Refuses a copy or a cut into cells of an array before anything of it is written.
    pub fn validate_transfer_target_cells<'a>(
        &self,
        sheet_id: SheetId,
        target_keys: impl IntoIterator<Item = &'a (u32, u32)>,
        operation: &str,
    ) -> OmResult<()> {
        self.worksheet_data_for_sheet(sheet_id)?
            .ensure_spill_topology_is_not_modified(target_keys.into_iter().copied(), operation)
    }

    pub fn validate_cut_source_cells(
        &self,
        sheet_id: SheetId,
        source_keys: &BTreeSet<(u32, u32)>,
    ) -> OmResult<()> {
        self.validate_transfer_source_cells(sheet_id, source_keys, "cut")
    }

    fn validate_transfer_source_cells(
        &self,
        sheet_id: SheetId,
        source_keys: &BTreeSet<(u32, u32)>,
        operation: &str,
    ) -> OmResult<()> {
        if source_keys.is_empty() {
            return Err(OmError::invalid_argument(format!(
                "{operation} source requires at least one cell"
            )));
        }
        for &(row, col) in source_keys {
            ExcelLimits::validate_cell(row, col)?;
        }
        let worksheet = self.worksheet_data_for_sheet(sheet_id)?;
        worksheet.ensure_spill_topology_is_not_modified(source_keys.iter().copied(), operation)
    }

    pub fn copy_cells_with_change(
        &mut self,
        sheet_id: SheetId,
        replacements: BTreeMap<(u32, u32), Option<CellData>>,
    ) -> OmResult<bool> {
        self.transfer_cells_with_change(sheet_id, replacements, "copy into")
    }

    pub fn cut_cells_with_change(
        &mut self,
        sheet_id: SheetId,
        replacements: BTreeMap<(u32, u32), Option<CellData>>,
    ) -> OmResult<bool> {
        self.transfer_cells_with_change(sheet_id, replacements, "cut")
    }

    fn transfer_cells_with_change(
        &mut self,
        sheet_id: SheetId,
        replacements: BTreeMap<(u32, u32), Option<CellData>>,
        operation: &str,
    ) -> OmResult<bool> {
        let worksheet = self.worksheet_data_for_sheet(sheet_id)?;
        for &(row, col) in replacements.keys() {
            ExcelLimits::validate_cell(row, col)?;
        }
        if replacements.is_empty() {
            return Ok(false);
        }
        worksheet.ensure_spill_topology_is_not_modified(replacements.keys().copied(), operation)?;
        self.write_cells(sheet_id, replacements, CellBatchMutationKind::Rearrange)
    }

    /// Writes cells and brings the tables that they are in along.
    fn write_cells(
        &mut self,
        sheet_id: SheetId,
        replacements: BTreeMap<(u32, u32), Option<CellData>>,
        mutation_kind: CellBatchMutationKind,
    ) -> OmResult<bool> {
        let worksheet = self.worksheet_data_for_sheet(sheet_id)?;
        if worksheet.structural_owners.tables.is_empty() {
            return self.apply_cell_batch_with_change(sheet_id, replacements, mutation_kind);
        }
        worksheet.ensure_headers_get_no_formula(replacements.iter().filter_map(
            |(key, cell)| {
                cell.as_ref()?.formula.as_ref()?;
                Some(*key)
            },
        ))?;
        let keys = replacements.keys().copied().collect();
        let changed = self.apply_cell_batch_with_change(sheet_id, replacements, mutation_kind)?;
        self.follow_table_cells(sheet_id, ReplacedCells::Keys(&keys))?;
        Ok(changed)
    }

    fn apply_cell_batch_with_change(
        &mut self,
        sheet_id: SheetId,
        replacements: BTreeMap<(u32, u32), Option<CellData>>,
        mutation_kind: CellBatchMutationKind,
    ) -> OmResult<bool> {
        let worksheet = self.worksheet_data_for_sheet(sheet_id)?;
        let mut updates = Vec::with_capacity(replacements.len());
        for (key, replacement) in replacements {
            ExcelLimits::validate_cell(key.0, key.1)?;
            if let Some(cell) = &replacement {
                cell.value.validate()?;
            }
            if worksheet.cells.get(&key) != replacement.as_ref() {
                updates.push((key, replacement));
            }
        }
        match mutation_kind {
            CellBatchMutationKind::Replace => {
                worksheet
                    .ensure_spill_children_are_not_edited(updates.iter().map(|(key, _)| *key))?;
            }
            CellBatchMutationKind::Rearrange => {
                worksheet.ensure_spill_topology_is_not_modified(
                    updates.iter().map(|(key, _)| *key),
                    "rearrange",
                )?;
            }
        }

        let worksheet = self.worksheet_data_for_sheet_mut(sheet_id)?;
        if !worksheet.formula_groups.is_empty() {
            let keys = updates.iter().map(|(key, _)| *key).collect();
            worksheet.leave_shared_formulas(ReplacedCells::Keys(&keys));
        }
        for (key, replacement) in &updates {
            let preserve_dynamic_formula = mutation_kind == CellBatchMutationKind::Replace
                && worksheet.dynamic_array_formulas.contains(key)
                && replacement
                    .as_ref()
                    .is_some_and(|cell| cell.formula.is_some());
            worksheet.prepare_cell_for_edit_with_change(*key);
            match replacement {
                Some(cell) => {
                    worksheet.cells.insert(*key, cell.clone());
                }
                None => {
                    worksheet.cells.remove(key);
                }
            }
            if preserve_dynamic_formula {
                worksheet.dynamic_array_formulas.insert(*key);
            }
            worksheet.dirty = true;
            worksheet.dirty_cells.insert(*key);
        }

        Ok(!updates.is_empty())
    }

    pub fn clear_range_contents(&mut self, range: &RangeRef) -> OmResult<()> {
        self.clear_range_contents_with_change(range).map(|_| ())
    }

    pub fn clear_range_contents_with_change(&mut self, range: &RangeRef) -> OmResult<bool> {
        let (sheet_id, rects) = self.same_sheet_rects(range)?;
        let worksheet = self.worksheet_data_for_sheet_mut(sheet_id)?;
        worksheet.ensure_spill_children_are_not_edited(rects.iter().flat_map(|rect| {
            (rect.row_first..=rect.row_last)
                .flat_map(move |row| (rect.col_first..=rect.col_last).map(move |col| (row, col)))
        }))?;
        let mut changed_any = worksheet.leave_shared_formulas(ReplacedCells::Areas(&rects));
        for &rect in &rects {
            for row in rect.row_first..=rect.row_last {
                for col in rect.col_first..=rect.col_last {
                    let key = (row, col);
                    let mut changed = false;
                    let mut remove = false;

                    if worksheet.spill_owners.contains_key(&key)
                        || worksheet.spill_ranges.contains_key(&key)
                        || worksheet.dynamic_array_formulas.contains(&key)
                    {
                        worksheet.prepare_cell_for_edit(key);
                        changed = true;
                    }

                    if let Some(existing) = worksheet.cells.get_mut(&key) {
                        if matches!(existing.value, CellValue::Blank) && existing.formula.is_none()
                        {
                            if !changed {
                                continue;
                            }
                        } else {
                            existing.value = CellValue::Blank;
                            existing.formula = None;
                            remove = existing.style_id.is_none();
                            changed = true;
                        }
                    }

                    if changed {
                        changed_any = true;
                        if remove {
                            worksheet.cells.remove(&key);
                        }
                        worksheet.dirty = true;
                        worksheet.dirty_cells.insert(key);
                    }
                }
            }
        }

        changed_any |= worksheet.clear_hyperlinks(&rects);

        self.follow_table_cells(sheet_id, ReplacedCells::Areas(&rects))?;
        Ok(changed_any)
    }

    pub fn clear_range_with_change(&mut self, range: &RangeRef) -> OmResult<bool> {
        let (sheet_id, rects) = self.same_sheet_rects(range)?;
        let worksheet = self.worksheet_data_for_sheet_mut(sheet_id)?;
        worksheet.ensure_spill_children_are_not_edited(rects.iter().flat_map(|rect| {
            (rect.row_first..=rect.row_last)
                .flat_map(move |row| (rect.col_first..=rect.col_last).map(move |col| (row, col)))
        }))?;
        for rect in &rects {
            worksheet.ensure_restyle_fits(*rect)?;
        }
        let mut changed_any = worksheet.leave_shared_formulas(ReplacedCells::Areas(&rects));
        for &rect in &rects {
            for row in rect.row_first..=rect.row_last {
                for col in rect.col_first..=rect.col_last {
                    let key = (row, col);
                    let metadata_changed = worksheet.prepare_cell_for_edit_with_change(key);
                    let cell_changed = worksheet.cells.remove(&key).is_some();
                    if metadata_changed || cell_changed {
                        worksheet.dirty = true;
                        worksheet.dirty_cells.insert(key);
                        changed_any = true;
                    }
                }
            }
            changed_any |= worksheet.clear_formats(rect)?;
        }
        changed_any |= worksheet.clear_validations(&rects);
        changed_any |= worksheet.clear_conditional_formats(&rects);
        changed_any |= worksheet.clear_hyperlinks(&rects);
        changed_any |= worksheet.clear_notes(&rects);

        self.follow_table_cells(sheet_id, ReplacedCells::Areas(&rects))?;
        Ok(changed_any)
    }

    pub fn clear_range_formats_with_change(&mut self, range: &RangeRef) -> OmResult<bool> {
        let (sheet_id, rects) = self.same_sheet_rects(range)?;
        let worksheet = self.worksheet_data_for_sheet_mut(sheet_id)?;
        for rect in &rects {
            worksheet.ensure_restyle_fits(*rect)?;
        }
        let mut changed_any = worksheet.clear_conditional_formats(&rects);
        for rect in rects {
            changed_any |= worksheet.clear_formats(rect)?;
        }
        Ok(changed_any)
    }

    fn single_sheet_rect(&self, range: &RangeRef) -> OmResult<(SheetId, Rect)> {
        let (sheet_id, rects) = self.same_sheet_rects(range)?;
        if rects.len() != 1 {
            return Err(OmError::unsupported(
                "multi-area ranges are not supported for this worksheet operation",
            ));
        }

        Ok((sheet_id, rects[0]))
    }

    fn same_sheet_rects(&self, range: &RangeRef) -> OmResult<(SheetId, Vec<Rect>)> {
        if range.workbook_id != self.model.id {
            return Err(OmError::invalid_argument(format!(
                "range workbook {} does not match loaded workbook {}",
                range.workbook_id.0, self.model.id.0,
            )));
        }

        if range.areas.is_empty() {
            return Err(OmError::invalid_argument(
                "worksheet range must contain at least one area",
            ));
        }

        for rect in &range.areas {
            ExcelLimits::validate_rect(*rect)?;
        }

        let sheet_id = match range.scope {
            SheetScope::Single(sheet_id) => sheet_id,
            SheetScope::Multi3D { .. } => {
                return Err(OmError::unsupported(
                    "3D ranges are not supported in the core worksheet model yet",
                ));
            }
        };

        self.ensure_worksheet_exists(sheet_id)?;

        Ok((sheet_id, range.areas.clone()))
    }
}

fn checked_rect_cell_count_sum(rects: &[Rect]) -> OmResult<usize> {
    rects.iter().try_fold(0usize, |total, rect| {
        total
            .checked_add(rect.checked_cell_count_usize()?)
            .ok_or_else(|| OmError::resource_limit("worksheet range cell count exceeds usize"))
    })
}

#[cfg(test)]
mod tests {
    use super::{
        CellData, CellMap, CellShiftDirection, ChartModel, ChartObjectModel, ChartSheetBinding,
        ChartSourceExpr, ChartType, ConditionKind, ConditionalFormat, DataValidation,
        DefinedNameTable, DrawingModel, DrawingObjectModel, FormulaGroup, FormulaGroupKind,
        SeriesModel, ValidationKind, WorkbookState, WorkbookStateParts, WorksheetData,
        WorksheetStructuralOwners,
    };
    use std::collections::{BTreeMap, BTreeSet};

    use office_common::{
        CellMarker, CellValue, ChartId, ChartObjectId, DrawingAnchor, DrawingId, DrawingObjectId,
        Emu, ExcelLimits, FileFormat, FormulaSource, NameScope, NameValidationMode, ObjectHandle,
        ObjectPlacement, OmArray, OmErrorCode, OmValue, OneCellAnchor, PointEmu, RangeRef,
        RangeSet, Rect, ReferenceTarget, SheetId, SheetKind, SheetScope, SheetVisibility, SizeEmu,
        StyleId, TwoCellAnchor, WorkbookId, WorkbookModel, WorksheetModel,
    };

    fn sample_state() -> WorkbookState {
        let workbook_id = WorkbookId(7);
        let sheet_id = SheetId(3);
        WorkbookState {
            model: WorkbookModel {
                id: workbook_id,
                display_name: "Workbook".to_string(),
                format: FileFormat::Xlsx,
                date1904: false,
                is_addin: false,
            },
            worksheets: vec![WorksheetModel {
                id: sheet_id,
                workbook_id,
                name: "Sheet1".to_string(),
                kind: SheetKind::Worksheet,
                visibility: SheetVisibility::Visible,
                relationship_id: Some("rId1".to_string()),
                part_uri: Some("xl/worksheets/sheet1.xml".to_string()),
            }],
            worksheet_data: BTreeMap::from([(
                sheet_id,
                WorksheetData {
                    cells: CellMap::from([
                        (
                            (1, 1),
                            CellData {
                                value: CellValue::Number(42.0),
                                formula: None,
                                style_id: None,
                            },
                        ),
                        (
                            (2, 2),
                            CellData {
                                value: CellValue::Text("hello".to_string()),
                                formula: None,
                                style_id: Some(StyleId(9)),
                            },
                        ),
                    ]),
                    source_xml: b"<worksheet/>".to_vec().into(),
                    dirty: false,
                    dirty_cells: BTreeSet::new(),
                    ..WorksheetData::default()
                },
            )]),
            defined_names: DefinedNameTable::default(),
            window: Default::default(),
            charts: BTreeMap::new(),
            drawings: BTreeMap::new(),
            chart_sheets: BTreeMap::new(),
            opaque_parts: Vec::new(),
            external_books: Vec::new(),
            reference_changes: Vec::new(),
            later_parts: BTreeMap::new(),
            table_source_changes: Vec::new(),
        }
    }

    fn seed_two_by_two_spill(state: &mut WorkbookState) {
        let anchor = (3, 3);
        let worksheet = state
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data");
        worksheet.cells.insert(
            anchor,
            CellData {
                value: CellValue::Number(1.0),
                formula: Some(FormulaSource {
                    text: "SEQUENCE(2,2)".to_string(),
                    is_r1c1: false,
                }),
                style_id: None,
            },
        );
        for (key, value, style_id) in [
            ((3, 4), 2.0, None),
            ((4, 3), 3.0, None),
            ((4, 4), 4.0, Some(StyleId(17))),
        ] {
            worksheet.cells.insert(
                key,
                CellData {
                    value: CellValue::Number(value),
                    formula: None,
                    style_id,
                },
            );
            worksheet.spill_owners.insert(key, anchor);
        }
        worksheet.dynamic_array_formulas.insert(anchor);
        worksheet.spill_ranges.insert(
            anchor,
            Rect {
                row_first: 3,
                row_last: 4,
                col_first: 3,
                col_last: 4,
            },
        );
    }

    /// Seeds a shared group at `C6:C7` (master `C6`, child `C7`) and a data table at `E6:E7`,
    /// using formulas without cell references so structural commands reach group preflight.
    fn seed_formula_groups(state: &mut WorkbookState) {
        let worksheet = state
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data");
        for (key, formula) in [
            ((6, 3), Some("1+1")),
            ((7, 3), None),
            ((6, 5), None),
            ((7, 5), None),
        ] {
            worksheet.cells.insert(
                key,
                CellData {
                    value: CellValue::Number(2.0),
                    formula: formula.map(|text| FormulaSource {
                        text: text.to_string(),
                        is_r1c1: false,
                    }),
                    style_id: Some(StyleId(5)),
                },
            );
        }
        worksheet.formula_groups.insert(
            (6, 3),
            FormulaGroup {
                kind: FormulaGroupKind::Shared,
                range: Rect {
                    row_first: 6,
                    row_last: 7,
                    col_first: 3,
                    col_last: 3,
                },
                shared_index: Some(0),
                members: BTreeSet::from([(7, 3)]),
                inputs: BTreeSet::new(),
            },
        );
        worksheet.formula_groups.insert(
            (6, 5),
            FormulaGroup {
                kind: FormulaGroupKind::DataTable,
                range: Rect {
                    row_first: 6,
                    row_last: 7,
                    col_first: 5,
                    col_last: 5,
                },
                shared_index: None,
                members: BTreeSet::new(),
                inputs: BTreeSet::new(),
            },
        );
    }

    #[test]
    fn a_cell_stays_small() {
        assert!(size_of::<CellValue>() <= 24);
        assert!(size_of::<CellData>() <= 72);
    }

    #[test]
    fn formula_group_members_reject_structural_and_transfer_commands() {
        let mut state = sample_state();
        seed_formula_groups(&mut state);
        let before = state.clone();
        let moved = |key: (u32, u32)| {
            BTreeMap::from([(
                key,
                Some(CellData {
                    value: CellValue::Number(9.0),
                    formula: None,
                    style_id: None,
                }),
            )])
        };

        let results = [
            (
                "shift",
                state.shift_cells_with_change(
                    SheetId(3),
                    Rect::single_cell(1, 5),
                    CellShiftDirection::Down,
                ),
                "cannot insert data table cell R6C5; formula group anchor is R6C5",
            ),
            (
                "fill source",
                state.fill_cells_with_change(SheetId(3), BTreeSet::from([(7, 3)]), moved((20, 20))),
                "cannot fill shared formula cell R7C3 without its formula text",
            ),
            (
                "copy target",
                state.copy_cells_with_change(SheetId(3), moved((7, 5))),
                "cannot copy into data table cell R7C5; formula group anchor is R6C5",
            ),
            (
                "cut target",
                state.cut_cells_with_change(SheetId(3), moved((6, 5))),
                "cannot cut data table cell R6C5; formula group anchor is R6C5",
            ),
            (
                "rearrange",
                state.rearrange_cells_with_change(SheetId(3), moved((7, 3))),
                "cannot rearrange shared formula cell R7C3 without its formula text",
            ),
        ];
        for (label, result, message) in results {
            let error = result.expect_err(label);
            assert_eq!(error.code, OmErrorCode::InvalidState, "{label}");
            assert_eq!(error.message, message, "{label}");
        }
        let error = state
            .validate_cut_source_cells(SheetId(3), &BTreeSet::from([(7, 5)]))
            .expect_err("cut source");
        assert_eq!(
            error.message,
            "cannot cut data table cell R7C5; formula group anchor is R6C5"
        );
        assert_eq!(state, before);

        assert!(
            state
                .clear_range_formats_with_change(&RangeRef::single_rect(
                    WorkbookId(7),
                    SheetId(3),
                    Rect {
                        row_first: 6,
                        row_last: 7,
                        col_first: 3,
                        col_last: 5,
                    },
                ))
                .expect("format-only clears keep formula groups intact")
        );
        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet");
        assert_eq!(
            worksheet.formula_groups,
            before
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet")
                .formula_groups
        );
        state
            .validate_for_save()
            .expect("format-only clear stays savable");
    }

    type FormulaGroupSaveCase = (&'static str, fn(&mut WorksheetData), &'static str);

    #[test]
    fn save_preflight_rejects_incoherent_formula_groups() {
        let cases: [FormulaGroupSaveCase; 5] = [
            (
                "master without formula",
                |worksheet| {
                    worksheet.cells.get_mut(&(6, 3)).expect("master").formula = None;
                },
                "worksheet 3 shared formula master R6C3 has no formula cell",
            ),
            (
                "master outside range",
                |worksheet| {
                    worksheet
                        .formula_groups
                        .get_mut(&(6, 3))
                        .expect("shared group")
                        .range
                        .row_first = 7;
                },
                "worksheet 3 formula group member R6C3 is outside its group range",
            ),
            (
                "child outside range",
                |worksheet| {
                    worksheet
                        .formula_groups
                        .get_mut(&(6, 3))
                        .expect("shared group")
                        .members
                        .insert((9, 3));
                },
                "worksheet 3 formula group member R9C3 is outside its group range",
            ),
            (
                "data table anchor is not top-left",
                |worksheet| {
                    worksheet
                        .formula_groups
                        .get_mut(&(6, 5))
                        .expect("data table")
                        .range
                        .row_first = 5;
                },
                "worksheet 3 data table anchor R6C5 is not the top-left of its range",
            ),
            (
                "group overlaps spill",
                |worksheet| {
                    worksheet.dynamic_array_formulas.insert((6, 3));
                    worksheet
                        .spill_ranges
                        .insert((6, 3), Rect::single_cell(6, 3));
                },
                "worksheet 3 formula group cell R6C3 overlaps an array spill range",
            ),
        ];
        for (label, mutate, message) in cases {
            let mut state = sample_state();
            seed_formula_groups(&mut state);
            state
                .validate_for_save()
                .expect("seeded groups are savable");
            mutate(
                state
                    .worksheet_data_for_sheet_mut(SheetId(3))
                    .expect("worksheet data"),
            );
            let error = state.validate_for_save().expect_err(label);
            assert_eq!(error.code, OmErrorCode::InvalidState, "{label}");
            assert_eq!(error.message, message, "{label}");
        }
    }

    fn add_second_worksheet(state: &mut WorkbookState) {
        let mut second = state.worksheets[0].clone();
        second.id = SheetId(4);
        second.name = "Sheet2".to_string();
        second.relationship_id = Some("rId2".to_string());
        second.part_uri = Some("xl/worksheets/sheet2.xml".to_string());
        state.worksheets.push(second);
        state
            .worksheet_data
            .insert(SheetId(4), WorksheetData::default());
    }

    fn formula_source(text: &str) -> FormulaSource {
        FormulaSource {
            text: text.to_string(),
            is_r1c1: false,
        }
    }

    fn chart_model(
        chart_id: ChartId,
        workbook_id: WorkbookId,
        series: Vec<SeriesModel>,
    ) -> ChartModel {
        ChartModel {
            id: chart_id,
            workbook_id,
            chart_type: ChartType::Bar,
            style: None,
            series,
            title: None,
            legend: None,
            axes: Vec::new(),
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
            raw_part_uri: Some("xl/charts/chart1.xml".to_string()),
            series_topology_dirty: false,
            content_dirty: false,
            dirty: false,
        }
    }

    fn series_model_with_values(values: ChartSourceExpr) -> SeriesModel {
        SeriesModel {
            name: None,
            x_values: None,
            values: Some(values),
            bubble_size: None,
            bar_shape: None,
            smooth: None,
            marker_style: None,
            marker_size: None,
            invert_if_negative: None,
            points: BTreeMap::new(),
            data_labels: None,
            point_data_labels: BTreeMap::new(),
            raw_index: None,
            order: Some(0),
            axis_group: super::ChartAxisGroup::Primary,
            is_filtered: false,
            filter_dirty: false,
        }
    }

    fn malformed_empty_range_set() -> RangeSet {
        serde_json::from_str(r#"{"workbook_id":7,"areas":[]}"#)
            .expect("serde can currently materialize an invalid private-field range set")
    }

    #[test]
    fn workbook_state_validate_for_save_accepts_consistent_model() {
        sample_state()
            .validate_for_save()
            .expect("consistent workbook state");
    }

    #[test]
    fn non_finite_cell_values_fail_model_mutation_and_save_boundaries() {
        for value in [f64::NAN, f64::INFINITY, f64::NEG_INFINITY] {
            let invalid_cell = CellData {
                value: CellValue::Number(value),
                formula: None,
                style_id: None,
            };

            let mut insert_state = sample_state();
            let insert_before = insert_state.clone();
            let insert_error = insert_state
                .insert_cell(SheetId(3), 5, 5, invalid_cell.clone())
                .expect_err("insert_cell must reject a non-finite number");
            assert_eq!(insert_error.code, OmErrorCode::InvalidArgument);
            assert_eq!(insert_state, insert_before);

            let mut batch_state = sample_state();
            let batch_before = batch_state.clone();
            let batch_error = batch_state
                .copy_cells_with_change(
                    SheetId(3),
                    BTreeMap::from([((5, 5), Some(invalid_cell.clone()))]),
                )
                .expect_err("cell batch must reject a non-finite number");
            assert_eq!(batch_error.code, OmErrorCode::InvalidArgument);
            assert_eq!(batch_state, batch_before);

            let mut invalid_state = sample_state();
            invalid_state
                .worksheet_data
                .get_mut(&SheetId(3))
                .expect("worksheet data")
                .cells
                .insert((5, 5), invalid_cell);
            let save_error = invalid_state
                .validate_for_save()
                .expect_err("save preflight must reject a non-finite number");
            assert_eq!(save_error.code, OmErrorCode::InvalidState);
            assert_eq!(
                save_error.message,
                "worksheet 3 cell R5C5 numeric value must be finite"
            );
        }
    }

    #[test]
    fn raw_anchor_cell_rects_read_cell_markers() {
        let rect = |row_first, row_last, col_first, col_last| Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        };
        assert_eq!(
            super::raw_anchor_cell_rect(
                "<xdr:twoCellAnchor editAs=\"oneCell\"><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp/></xdr:twoCellAnchor>"
            ),
            Some(Some(rect(2, 5, 6, 8))),
        );
        assert_eq!(
            super::raw_anchor_cell_rect(
                "<oneCellAnchor><from><col>0</col><colOff>0</colOff><row>2</row><rowOff>0</rowOff></from><ext cx=\"1\" cy=\"1\"/><pic/></oneCellAnchor>"
            ),
            Some(Some(rect(3, 3, 1, 1))),
        );
        assert_eq!(
            super::raw_anchor_cell_rect(
                "<xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/></xdr:absoluteAnchor>"
            ),
            Some(None),
        );
        assert_eq!(
            super::raw_anchor_cell_rect("<xdr:twoCellAnchor><xdr:sp/></xdr:twoCellAnchor>"),
            None
        );
    }

    #[test]
    fn structural_shifts_retarget_r1c1_formulas_and_names() {
        let mut state = sample_state();
        let worksheet = state
            .worksheet_data
            .get_mut(&SheetId(3))
            .expect("worksheet data");
        for (key, text) in [
            // J10 and the J9 it reads both move, so the relative text is unchanged.
            ((10, 10), "R[-1]C+R1C1"),
            // K10 moves below the insertion; the K4 it reads stays.
            ((10, 11), "R[-6]C"),
            // A3 stays above the insertion; the A8 it reads moves.
            ((3, 1), "R[5]C"),
        ] {
            worksheet.cells.insert(
                key,
                CellData {
                    value: CellValue::Blank,
                    formula: Some(FormulaSource {
                        text: text.to_string(),
                        is_r1c1: true,
                    }),
                    style_id: None,
                },
            );
        }
        state
            .add_defined_name(
                NameScope::Workbook,
                "Anchor",
                FormulaSource {
                    text: "Sheet1!R10C1:R12C2".to_string(),
                    is_r1c1: true,
                },
                NameValidationMode::StrictExcel,
            )
            .expect("seed R1C1 name");

        assert!(
            state
                .shift_cells_with_change(
                    SheetId(3),
                    Rect {
                        row_first: 5,
                        row_last: 5,
                        col_first: 1,
                        col_last: ExcelLimits::MAX_COLUMN_INDEX,
                    },
                    CellShiftDirection::Down,
                )
                .expect("whole-row insert retargets R1C1 formulas")
        );
        let cells = &state.worksheet_data[&SheetId(3)].cells;
        let text_at = |key| {
            cells[&key]
                .formula
                .as_ref()
                .map(|formula| formula.text.as_str())
        };
        assert_eq!(text_at((11, 10)), Some("R[-1]C+R1C1"));
        assert_eq!(text_at((11, 11)), Some("R[-7]C"));
        assert_eq!(text_at((3, 1)), Some("R[6]C"));
        let name = state
            .lookup_name(None, "Anchor")
            .expect("R1C1 name after shift");
        assert_eq!(name.refers_to.text, "Sheet1!R11C1:R13C2");
        assert!(name.refers_to.is_r1c1);
    }

    #[test]
    fn structural_cell_shifts_fail_closed_for_reference_formulas() {
        // A banded insert in column A retargets an A1 reference inside the band.
        let mut state = sample_state();
        let formula_cell = CellData {
            value: CellValue::Blank,
            formula: Some(FormulaSource {
                text: "A1+B1".to_string(),
                is_r1c1: false,
            }),
            style_id: None,
        };
        state
            .worksheet_data
            .get_mut(&SheetId(3))
            .expect("worksheet data")
            .cells
            .insert((10, 10), formula_cell);
        assert!(
            state
                .shift_cells_with_change(
                    SheetId(3),
                    Rect::single_cell(1, 1),
                    CellShiftDirection::Down,
                )
                .expect("banded A1 shift retargets")
        );
        assert_eq!(
            state.worksheet_data[&SheetId(3)].cells[&(10, 10)]
                .formula
                .as_ref()
                .map(|formula| formula.text.as_str()),
            Some("A2+B1")
        );

        let mut missing_sheet = sample_state();
        missing_sheet
            .worksheet_data
            .get_mut(&SheetId(3))
            .expect("worksheet data")
            .cells
            .insert(
                (10, 10),
                CellData {
                    value: CellValue::Blank,
                    formula: Some(formula_source("Missing!A1")),
                    style_id: None,
                },
            );
        missing_sheet
            .shift_cells_with_change(
                SheetId(3),
                Rect::single_cell(1, 1),
                CellShiftDirection::Down,
            )
            .expect("a sheet the workbook does not have holds no moved cell");
        assert_eq!(
            missing_sheet.worksheet_data[&SheetId(3)].cells[&(10, 10)].formula,
            Some(formula_source("Missing!A1"))
        );

        // A 3D reference is about the other worksheets too, unless it has one worksheet only.
        for (formula, expected) in [
            ("SUM(Sheet1:Sheet1!A1)", "SUM(Sheet1:Sheet1!A2)"),
            ("SUM(Sheet1:Sheet2!A1)", "SUM(Sheet1:Sheet2!A1)"),
        ] {
            let mut state = sample_state();
            let cells = &mut state
                .worksheet_data
                .get_mut(&SheetId(3))
                .expect("worksheet data")
                .cells;
            cells.insert(
                (10, 10),
                CellData {
                    value: CellValue::Blank,
                    formula: Some(formula_source(formula)),
                    style_id: None,
                },
            );
            state
                .shift_cells_with_change(
                    SheetId(3),
                    Rect::single_cell(1, 1),
                    CellShiftDirection::Down,
                )
                .expect("3D references move or stay");
            assert_eq!(
                state.worksheet_data[&SheetId(3)].cells[&(10, 10)].formula,
                Some(formula_source(expected))
            );
        }
    }

    #[test]
    fn structural_cell_shifts_fail_closed_for_reference_defined_names() {
        for (scope, refers_to, is_r1c1, expected_scope) in [
            // Whether column A shifts them depends on the cell that uses the name.
            (NameScope::Workbook, "Sheet1!A$50", false, "workbook"),
            (
                NameScope::Worksheet(SheetId(3)),
                "Sheet1!R50C",
                true,
                "worksheet 3",
            ),
        ] {
            let mut state = sample_state();
            state
                .add_defined_name(
                    scope,
                    "ShiftOwner",
                    FormulaSource {
                        text: refers_to.to_string(),
                        is_r1c1,
                    },
                    NameValidationMode::StrictExcel,
                )
                .expect("seed defined name");
            let before = state.clone();

            let error = state
                .shift_cells_with_change(
                    SheetId(3),
                    Rect::single_cell(1, 1),
                    CellShiftDirection::Down,
                )
                .expect_err("reference-bearing defined name must fail closed");

            assert_eq!(error.code, OmErrorCode::Unsupported, "{refers_to}");
            assert_eq!(
                error.message,
                format!(
                    "Range.Insert structural defined-name retarget is not implemented for {expected_scope} name 'ShiftOwner'"
                ),
                "{refers_to}",
            );
            assert_eq!(state, before, "{refers_to}");
        }

        let mut state = sample_state();
        state
            .add_defined_name(
                NameScope::Workbook,
                "ConstantOwner",
                FormulaSource {
                    text: r#""A1""#.to_string(),
                    is_r1c1: false,
                },
                NameValidationMode::StrictExcel,
            )
            .expect("seed reference-free defined name");

        assert!(
            state
                .shift_cells_with_change(
                    SheetId(3),
                    Rect::single_cell(1, 1),
                    CellShiftDirection::Down,
                )
                .expect("reference-free defined name must remain eligible"),
        );
        assert_eq!(
            state
                .lookup_name_in_scope(NameScope::Workbook, "ConstantOwner")
                .expect("reference-free defined name after shift")
                .refers_to
                .text,
            r#""A1""#,
        );
    }

    #[test]
    fn structural_cell_shifts_inventory_chart_source_owners_atomically() {
        let chart_id = ChartId(11);
        let chart_range = Rect {
            row_first: 4,
            row_last: 5,
            col_first: 4,
            col_last: 5,
        };
        let chart_source = |workbook_id| ChartSourceExpr {
            raw: formula_source("Sheet1!$D$4:$E$5"),
            resolved: Some(ReferenceTarget::Range(
                RangeSet::single_rect(workbook_id, SheetId(3), chart_range)
                    .expect("chart source range"),
            )),
            full_reference: None,
            cache: None,
            dirty: false,
        };

        let mut blocked = sample_state();
        blocked.charts.insert(
            chart_id,
            chart_model(
                chart_id,
                blocked.model.id,
                vec![series_model_with_values(chart_source(blocked.model.id))],
            ),
        );
        let mut deleted = blocked;
        deleted
            .shift_cells_with_change(SheetId(3), chart_range, CellShiftDirection::Up)
            .expect("deleting a whole chart source");
        let source = deleted.charts[&chart_id].series[0]
            .values
            .as_ref()
            .expect("values source");
        assert_eq!(source.raw.text, "Sheet1!#REF!");
        assert_eq!(source.resolved, None);
        assert!(source.dirty);

        let mut full_reference = sample_state();
        full_reference.charts.insert(
            chart_id,
            chart_model(
                chart_id,
                full_reference.model.id,
                vec![series_model_with_values(ChartSourceExpr {
                    raw: formula_source("42"),
                    resolved: Some(ReferenceTarget::Value(CellValue::Number(42.0))),
                    full_reference: Some(super::ChartSourceReference {
                        raw: formula_source("Sheet1!$D$4:$E$5"),
                        resolved: Some(ReferenceTarget::Range(
                            RangeSet::single_rect(full_reference.model.id, SheetId(3), chart_range)
                                .expect("full chart source range"),
                        )),
                    }),
                    cache: None,
                    dirty: false,
                })],
            ),
        );
        full_reference
            .shift_cells_with_change(SheetId(3), chart_range, CellShiftDirection::Up)
            .expect("deleting a whole full chart source");
        let source = full_reference.charts[&chart_id].series[0]
            .values
            .as_ref()
            .expect("values source");
        assert_eq!(source.raw.text, "42");
        let full = source.full_reference.as_ref().expect("full reference");
        assert_eq!(full.raw.text, "Sheet1!#REF!");
        assert_eq!(full.resolved, None);

        let mut unresolved = sample_state();
        unresolved.charts.insert(
            chart_id,
            chart_model(
                chart_id,
                unresolved.model.id,
                vec![series_model_with_values(ChartSourceExpr {
                    raw: FormulaSource {
                        text: "R1C1:R2C2".to_string(),
                        is_r1c1: true,
                    },
                    resolved: None,
                    full_reference: None,
                    cache: None,
                    dirty: false,
                })],
            ),
        );
        let before = unresolved.clone();
        let error = unresolved
            .shift_cells_with_change(
                SheetId(3),
                Rect::single_cell(1, 1),
                CellShiftDirection::Down,
            )
            .expect_err("unresolved chart reference must fail closed");
        assert_eq!(error.code, OmErrorCode::Unsupported);
        assert!(
            error
                .message
                .contains("chart 11 series 1 values unresolved reference"),
            "{error:?}",
        );
        assert_eq!(unresolved, before);

        let mut name_of_two_cells = sample_state();
        let mut series = series_model_with_values(ChartSourceExpr {
            raw: formula_source("Sheet1!$B$2:$B$3"),
            resolved: None,
            full_reference: None,
            cache: None,
            dirty: false,
        });
        series.name = series.values.take();
        let model = chart_model(chart_id, name_of_two_cells.model.id, vec![series]);
        name_of_two_cells.charts.insert(chart_id, model);
        name_of_two_cells
            .shift_cells_with_change(
                SheetId(3),
                Rect::single_cell(1, 2),
                CellShiftDirection::Down,
            )
            .expect("the name moves with its cells");
        let name = name_of_two_cells.charts[&chart_id].series[0].name.as_ref();
        let name = name.expect("series name");
        assert_eq!(name.raw.text, "Sheet1!$B$3:$B$4");
        assert!(name.dirty);

        let mut allowed = sample_state();
        allowed.charts.insert(
            chart_id,
            chart_model(
                chart_id,
                allowed.model.id,
                vec![series_model_with_values(chart_source(allowed.model.id))],
            ),
        );
        let chart_before = allowed.charts.get(&chart_id).expect("chart").clone();
        assert!(
            allowed
                .shift_cells_with_change(
                    SheetId(3),
                    Rect::single_cell(1, 1),
                    CellShiftDirection::Down,
                )
                .expect("non-intersecting chart source must remain eligible"),
        );
        assert_eq!(allowed.charts.get(&chart_id), Some(&chart_before));
    }

    #[test]
    fn structural_cell_shifts_inventory_drawing_anchor_owners_atomically() {
        let chart_id = ChartId(11);
        let drawing_id = DrawingId(12);
        let object_id = ChartObjectId(21);
        let chart_object = |anchor, placement| ChartObjectModel {
            id: object_id,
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
            non_visual_id: Some(2),
            non_visual_attrs: BTreeMap::new(),
            non_visual_child_xml: None,
            non_visual_frame_properties_xml: None,
            client_data_attrs: BTreeMap::new(),
            client_data_xml: None,
            anchor_extension_xmls: Vec::new(),
            workbook_id: WorkbookId(7),
            host_sheet_id: SheetId(3),
            chart_id,
            name: "Chart 1".to_string(),
            anchor: Some(anchor),
            placement,
            z_order: Some(0),
            raw_binding: Some("xl/drawings/drawing1.xml#rIdChart1".to_string()),
            dirty: false,
        };
        let install_drawing = |state: &mut WorkbookState, object| {
            state
                .charts
                .insert(chart_id, chart_model(chart_id, state.model.id, Vec::new()));
            state.drawings.insert(
                drawing_id,
                DrawingModel {
                    id: drawing_id,
                    workbook_id: state.model.id,
                    host_sheet_id: SheetId(3),
                    objects: vec![object],
                    raw_part_uri: Some("xl/drawings/drawing1.xml".to_string()),
                    dirty: false,
                },
            );
        };
        let marker = |row_zero_based, col_zero_based| CellMarker {
            col_zero_based,
            col_offset: Emu(0),
            row_zero_based,
            row_offset: Emu(0),
        };
        let two_cell_anchor = || {
            DrawingAnchor::TwoCell(TwoCellAnchor {
                from: marker(3, 3),
                to: marker(4, 4),
                edit_as: Some("twoCell".to_string()),
            })
        };

        let mut blocked = sample_state();
        install_drawing(
            &mut blocked,
            DrawingObjectModel::ChartFrame(chart_object(
                two_cell_anchor(),
                ObjectPlacement::MoveAndSize,
            )),
        );
        let before = blocked.clone();
        let error = blocked
            .shift_cells_with_change(
                SheetId(3),
                Rect {
                    row_first: 1,
                    row_last: 1,
                    col_first: 4,
                    col_last: 5,
                },
                CellShiftDirection::Down,
            )
            .expect_err("intersecting two-cell drawing anchor must fail closed");
        assert_eq!(error.code, OmErrorCode::Unsupported);
        assert_eq!(
            error.message,
            "Range.Insert structural drawing anchor retarget is not implemented for drawing 12 object 21 worksheet 3 range R4C4:R5C5",
        );
        assert_eq!(blocked, before);

        let mut one_cell = sample_state();
        install_drawing(
            &mut one_cell,
            DrawingObjectModel::ChartFrame(chart_object(
                DrawingAnchor::OneCell(OneCellAnchor {
                    from: marker(3, 3),
                    extents: SizeEmu {
                        cx: Emu(914_400),
                        cy: Emu(457_200),
                    },
                }),
                ObjectPlacement::MoveOnly,
            )),
        );
        let before = one_cell.clone();
        let error = one_cell
            .shift_cells_with_change(
                SheetId(3),
                Rect::single_cell(1, 4),
                CellShiftDirection::Down,
            )
            .expect_err("intersecting one-cell drawing anchor must fail closed");
        assert_eq!(error.code, OmErrorCode::Unsupported);
        assert!(error.message.contains("worksheet 3 range R4C4:R4C4"));
        assert_eq!(one_cell, before);

        let mut opaque = sample_state();
        opaque.drawings.insert(
            drawing_id,
            DrawingModel {
                id: drawing_id,
                workbook_id: opaque.model.id,
                host_sheet_id: SheetId(3),
                objects: vec![DrawingObjectModel::UnsupportedRaw {
                    id: DrawingObjectId(22),
                    raw_part_uri: Some("xl/drawings/drawing1.xml".to_string()),
                    raw_anchor_xml: "<xdr:oneCellAnchor/>".to_string(),
                    root_namespace_attrs: BTreeMap::new(),
                    relationship_ids: Vec::new(),
                    non_visual_id: Some(3),
                }],
                raw_part_uri: Some("xl/drawings/drawing1.xml".to_string()),
                dirty: false,
            },
        );
        let before = opaque.clone();
        let error = opaque
            .shift_cells_with_change(
                SheetId(3),
                Rect::single_cell(20, 10),
                CellShiftDirection::Down,
            )
            .expect_err("opaque drawing anchor must fail closed");
        assert_eq!(error.code, OmErrorCode::Unsupported);
        assert!(
            error
                .message
                .contains("drawing 12 object 22 worksheet 3 opaque anchor")
        );
        assert_eq!(opaque, before);

        let mut allowed = sample_state();
        install_drawing(
            &mut allowed,
            DrawingObjectModel::ChartFrame(chart_object(
                two_cell_anchor(),
                ObjectPlacement::MoveAndSize,
            )),
        );
        let drawing_before = allowed.drawings.get(&drawing_id).expect("drawing").clone();
        assert!(
            allowed
                .shift_cells_with_change(
                    SheetId(3),
                    Rect::single_cell(1, 1),
                    CellShiftDirection::Down,
                )
                .expect("non-intersecting drawing anchor must remain eligible"),
        );
        assert_eq!(allowed.drawings.get(&drawing_id), Some(&drawing_before));

        let mut absolute = sample_state();
        install_drawing(
            &mut absolute,
            DrawingObjectModel::ChartFrame(chart_object(
                DrawingAnchor::Absolute(office_common::AbsoluteAnchor {
                    position: PointEmu {
                        x: Emu(25_400),
                        y: Emu(38_100),
                    },
                    extents: SizeEmu {
                        cx: Emu(1_270_000),
                        cy: Emu(635_000),
                    },
                }),
                ObjectPlacement::FreeFloating,
            )),
        );
        assert!(
            absolute
                .shift_cells_with_change(
                    SheetId(3),
                    Rect::single_cell(1, 1),
                    CellShiftDirection::Down,
                )
                .expect("absolute drawing anchor does not own worksheet cells"),
        );
    }

    #[test]
    fn structural_cell_shifts_reject_only_intersecting_merged_ranges() {
        let merged_range = Rect {
            row_first: 4,
            row_last: 5,
            col_first: 4,
            col_last: 5,
        };
        let mut blocked = sample_state();
        blocked
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data")
            .structural_owners = WorksheetStructuralOwners {
            merged_ranges: vec![merged_range],
            ..WorksheetStructuralOwners::default()
        };
        let before = blocked.clone();

        let error = blocked
            .shift_cells_with_change(
                SheetId(3),
                Rect {
                    row_first: 1,
                    row_last: 1,
                    col_first: 5,
                    col_last: 6,
                },
                CellShiftDirection::Down,
            )
            .expect_err("a band cutting through a merged range must fail closed");

        assert_eq!(error.code, OmErrorCode::Unsupported);
        assert_eq!(
            error.message,
            "Range.Insert structural merged-cell retarget is not implemented for worksheet 3 range R4C4:R5C5",
        );
        assert_eq!(blocked, before);

        let mut allowed = sample_state();
        allowed
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data")
            .structural_owners = WorksheetStructuralOwners {
            merged_ranges: vec![merged_range],
            ..WorksheetStructuralOwners::default()
        };
        assert!(
            allowed
                .shift_cells_with_change(
                    SheetId(3),
                    Rect::single_cell(1, 1),
                    CellShiftDirection::Down,
                )
                .expect("non-intersecting merged range must remain eligible"),
        );
        assert_eq!(
            allowed
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet data after shift")
                .structural_owners
                .merged_ranges,
            vec![merged_range],
        );

        let mut moved = blocked.clone();
        assert!(
            moved
                .shift_cells_with_change(
                    SheetId(3),
                    Rect {
                        row_first: 1,
                        row_last: 1,
                        col_first: 4,
                        col_last: 5,
                    },
                    CellShiftDirection::Down,
                )
                .expect("a merged range inside the band moves"),
        );
        assert_eq!(
            moved.worksheet_data[&SheetId(3)]
                .structural_owners
                .merged_ranges,
            vec![Rect {
                row_first: 5,
                row_last: 6,
                ..merged_range
            }],
        );
    }

    fn validation(ranges: &[Rect], formula: &str) -> DataValidation {
        DataValidation {
            ranges: ranges.to_vec(),
            kind: ValidationKind::Custom,
            first: Some(formula.to_string()),
            ..DataValidation::default()
        }
    }

    fn with_validations(validations: Vec<DataValidation>) -> WorkbookState {
        let mut state = sample_state();
        let mut second = state.worksheets[0].clone();
        second.id = SheetId(4);
        second.name = "Sheet2".to_string();
        state.worksheets.push(second);
        state
            .worksheet_data
            .insert(SheetId(4), WorksheetData::default());
        state
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data")
            .structural_owners
            .validations = validations;
        state
    }

    #[test]
    fn structural_cell_shifts_split_the_validations_they_cut() {
        let range = Rect {
            row_first: 4,
            row_last: 5,
            col_first: 4,
            col_last: 5,
        };
        let shift = |state: &mut WorkbookState| {
            state
                .shift_cells_with_change(
                    SheetId(3),
                    Rect {
                        row_first: 1,
                        row_last: 1,
                        col_first: 5,
                        col_last: 6,
                    },
                    CellShiftDirection::Down,
                )
                .expect("validations follow their cells")
        };
        let column = |col, row_first| Rect {
            row_first,
            row_last: row_first + 1,
            col_first: col,
            col_last: col,
        };

        // Moving the source gives the same, so the save need not write it anew.
        let mut state = with_validations(vec![validation(&[range], "$A$9>0")]);
        assert!(shift(&mut state));
        let worksheet = &state.worksheet_data[&SheetId(3)];
        assert_eq!(
            worksheet.validations(),
            [validation(&[column(4, 4), column(5, 5)], "$A$9>0")]
        );
        assert!(!worksheet.layout_changes.validations);

        let mut state = with_validations(vec![validation(&[range], "$A4>D4")]);
        assert!(shift(&mut state));
        let worksheet = &state.worksheet_data[&SheetId(3)];
        assert_eq!(
            worksheet.validations(),
            [
                validation(&[column(4, 4)], "$A4>D4"),
                validation(&[column(5, 5)], "$A4>E5"),
            ]
        );
        assert!(worksheet.layout_changes.validations);
    }

    #[test]
    fn structural_cell_shifts_move_the_references_of_rules() {
        let cell = Rect::single_cell(9, 9);
        // References that name their own worksheet move too, which the save cannot do alone.
        let mut state = with_validations(vec![validation(&[cell], "Sheet1!$D$4>$D$4")]);
        let before = state.clone();
        let insert = |state: &mut WorkbookState| {
            state.shift_cells_with_change(
                SheetId(3),
                Rect::single_cell(1, 4),
                CellShiftDirection::Down,
            )
        };
        assert!(insert(&mut state).expect("own references move"));
        let worksheet = &state.worksheet_data[&SheetId(3)];
        assert_eq!(
            worksheet.validations(),
            [validation(&[cell], "Sheet1!$D$5>$D$5")]
        );
        assert!(worksheet.layout_changes.validations);
        // So do those of a rule on another worksheet.
        let mut state = before.clone();
        state
            .shift_cells_with_change(
                SheetId(4),
                Rect::single_cell(1, 4),
                CellShiftDirection::Down,
            )
            .expect("a rule that is not about the worksheet stays");
        assert!(!state.worksheet_data[&SheetId(3)].layout_changes.validations);
        let mut state = with_validations(vec![validation(&[cell], "Sheet2!$D$4>$D$4")]);
        state
            .shift_cells_with_change(
                SheetId(4),
                Rect::single_cell(1, 4),
                CellShiftDirection::Down,
            )
            .expect("references to another worksheet move");
        let worksheet = &state.worksheet_data[&SheetId(3)];
        assert_eq!(
            worksheet.validations(),
            [validation(&[cell], "Sheet2!$D$5>$D$4")]
        );
        assert!(worksheet.layout_changes.validations && worksheet.dirty);

        let rule = validation(&[cell], "SUM(Sheet1:Sheet2!$D$4)>0");
        let mut state = with_validations(vec![rule.clone()]);
        assert!(insert(&mut state).expect("3D references stay"));
        assert_eq!(state.worksheet_data[&SheetId(3)].validations(), [rule]);

        let mut moved = sample_state();
        moved
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data")
            .structural_owners = WorksheetStructuralOwners {
            conditional_formats: vec![ConditionalFormat::new(
                vec![Rect::single_cell(6, 4)],
                ConditionKind::Expression,
                vec!["D6>$D$4".to_string()],
            )],
            ..WorksheetStructuralOwners::default()
        };
        assert!(insert(&mut moved).expect("own-sheet rule references retarget"));
        assert_eq!(
            moved.worksheet_data[&SheetId(3)]
                .structural_owners
                .conditional_formats,
            vec![ConditionalFormat {
                key: 1,
                ..ConditionalFormat::new(
                    vec![Rect::single_cell(7, 4)],
                    ConditionKind::Expression,
                    vec!["D7>$D$5".to_string()],
                )
            }],
        );
    }

    #[test]
    fn structural_cell_shifts_reject_table_relationship_owners() {
        let mut state = sample_state();
        state
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data")
            .structural_owners = WorksheetStructuralOwners {
            table_relationship_ids: vec!["rIdTable1".to_string()],
            ..WorksheetStructuralOwners::default()
        };
        let before = state.clone();

        let error = state
            .shift_cells_with_change(
                SheetId(3),
                Rect::single_cell(1, 1),
                CellShiftDirection::Down,
            )
            .expect_err("table relationship owner must fail closed");

        assert_eq!(error.code, OmErrorCode::Unsupported);
        assert_eq!(
            error.message,
            "Range.Insert is not supported while worksheet 3 has tables that were not read",
        );
        assert_eq!(state, before);
        assert_eq!(
            state
                .validate_for_save()
                .expect_err("unresolved table relationship must fail save validation")
                .code,
            OmErrorCode::InvalidState,
        );
    }

    #[test]
    fn structural_cell_shifts_fail_closed_on_row_and_column_metadata() {
        let row_metadata = Rect {
            row_first: 4,
            row_last: 4,
            col_first: 1,
            col_last: ExcelLimits::MAX_COLUMN_INDEX,
        };
        let column_metadata = Rect {
            row_first: 1,
            row_last: ExcelLimits::MAX_ROW_INDEX,
            col_first: 4,
            col_last: 5,
        };

        let mut row_blocked = sample_state();
        row_blocked
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data")
            .structural_owners
            .row_metadata_ranges = vec![row_metadata];
        // A banded shift moves cells, not whole rows, so row metadata stays put.
        assert!(
            row_blocked
                .shift_cells_with_change(
                    SheetId(3),
                    Rect::single_cell(1, 1),
                    CellShiftDirection::Down,
                )
                .expect("banded shift beside row metadata"),
        );
        assert_eq!(
            row_blocked.worksheet_data[&SheetId(3)]
                .structural_owners
                .row_metadata_ranges,
            vec![row_metadata],
        );

        let mut row_allowed = sample_state();
        row_allowed
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data")
            .structural_owners
            .row_metadata_ranges = vec![row_metadata];
        assert!(
            row_allowed
                .shift_cells_with_change(
                    SheetId(3),
                    Rect::single_cell(1, 1),
                    CellShiftDirection::Right,
                )
                .expect("shift outside row metadata must remain eligible"),
        );
        row_allowed
            .validate_for_save()
            .expect("row metadata owner must remain valid");

        let mut column_blocked = sample_state();
        column_blocked
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data")
            .structural_owners
            .column_metadata_ranges = vec![column_metadata];
        assert!(
            column_blocked
                .shift_cells_with_change(
                    SheetId(3),
                    Rect::single_cell(1, 1),
                    CellShiftDirection::Right,
                )
                .expect("banded shift beside column metadata"),
        );
        assert_eq!(
            column_blocked.worksheet_data[&SheetId(3)]
                .structural_owners
                .column_metadata_ranges,
            vec![column_metadata],
        );

        let mut column_allowed = sample_state();
        column_allowed
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data")
            .structural_owners
            .column_metadata_ranges = vec![column_metadata];
        assert!(
            column_allowed
                .shift_cells_with_change(
                    SheetId(3),
                    Rect::single_cell(1, 1),
                    CellShiftDirection::Down,
                )
                .expect("shift outside column metadata must remain eligible"),
        );
        column_allowed
            .validate_for_save()
            .expect("column metadata owner must remain valid");

        let mut invalid = sample_state();
        invalid
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data")
            .structural_owners
            .row_metadata_ranges = vec![Rect {
            col_last: ExcelLimits::MAX_COLUMN_INDEX - 1,
            ..row_metadata
        }];
        assert_eq!(
            invalid
                .validate_for_save()
                .expect_err("partial row metadata owner must fail validation")
                .code,
            OmErrorCode::InvalidState,
        );
    }

    #[test]
    fn workbook_state_validate_for_save_accepts_blocked_and_materialized_spills() {
        let mut blocked = sample_state();
        let blocked_worksheet = blocked
            .worksheet_data
            .get_mut(&SheetId(3))
            .expect("worksheet data");
        blocked_worksheet.cells.insert(
            (3, 3),
            CellData {
                value: CellValue::Error(office_common::CellError::Spill),
                formula: Some(formula_source("SEQUENCE(2,2)")),
                style_id: None,
            },
        );
        blocked_worksheet.dynamic_array_formulas.insert((3, 3));
        blocked
            .validate_for_save()
            .expect("blocked spill has no materialized range");

        let mut materialized = sample_state();
        seed_two_by_two_spill(&mut materialized);
        materialized
            .validate_for_save()
            .expect("materialized spill topology");
    }

    #[test]
    fn workbook_state_validate_for_save_rejects_empty_worksheet_collection() {
        let mut state = sample_state();
        state.worksheets.clear();

        let error = state
            .validate_for_save()
            .expect_err("empty workbook must fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("at least one worksheet"));
    }

    #[test]
    fn workbook_state_validate_for_save_rejects_worksheet_workbook_id_drift() {
        let mut state = sample_state();
        state.worksheets[0].workbook_id = WorkbookId(99);

        let error = state
            .validate_for_save()
            .expect_err("worksheet ownership drift must fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("worksheet Sheet1"));
        assert!(error.message.contains("workbook id 99"));
        assert!(error.message.contains("expected 7"));
    }

    #[test]
    fn workbook_state_validate_for_save_rejects_duplicate_worksheet_identity() {
        let mut state = sample_state();
        let mut duplicate = state.worksheets[0].clone();
        duplicate.name = "Sheet2".to_string();
        state.worksheets.push(duplicate);

        let error = state
            .validate_for_save()
            .expect_err("duplicate worksheet id must fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("duplicate worksheet id 3"));
    }

    #[test]
    fn workbook_state_validate_for_save_rejects_duplicate_worksheet_name() {
        let mut state = sample_state();
        add_second_worksheet(&mut state);
        state.worksheets[1].name = "sHeEt1".to_string();

        let error = state
            .validate_for_save()
            .expect_err("duplicate worksheet name must fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("duplicate worksheet name"));
        assert!(error.message.contains("sHeEt1"));
    }

    #[test]
    fn workbook_state_validate_for_save_rejects_duplicate_worksheet_relationship_id() {
        let mut state = sample_state();
        add_second_worksheet(&mut state);
        state.worksheets[1].relationship_id = Some("rId1".to_string());

        let error = state
            .validate_for_save()
            .expect_err("duplicate worksheet relationship id must fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(
            error
                .message
                .contains("duplicate worksheet relationship id rId1")
        );
    }

    #[test]
    fn workbook_state_validate_for_save_rejects_duplicate_worksheet_part_uri() {
        let mut state = sample_state();
        add_second_worksheet(&mut state);
        state.worksheets[1].part_uri = Some("xl/worksheets/sheet1.xml".to_string());

        let error = state
            .validate_for_save()
            .expect_err("duplicate worksheet part URI must fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(
            error
                .message
                .contains("duplicate worksheet part URI xl/worksheets/sheet1.xml")
        );
    }

    #[test]
    fn workbook_state_validate_for_save_allows_unbound_chart_sheet_record_for_graph_preflight() {
        let mut state = sample_state();
        add_second_worksheet(&mut state);
        state.worksheets[1].kind = SheetKind::ChartSheet;
        state.worksheets[1].relationship_id = None;
        state.worksheets[1].part_uri = None;

        state
            .validate_for_save()
            .expect("XLSX graph layer validates the unbound chart-sheet record");
    }

    #[test]
    fn workbook_state_validate_for_save_rejects_unbound_ordinary_worksheet() {
        let mut state = sample_state();
        state.worksheets[0].relationship_id = None;
        state.worksheets[0].part_uri = None;

        let error = state
            .validate_for_save()
            .expect_err("ordinary worksheet requires a package binding");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("only an unbound chart-sheet record"));
    }

    #[test]
    fn workbook_state_validate_for_save_rejects_incomplete_worksheet_binding() {
        let mut state = sample_state();
        state.worksheets[0].part_uri = None;

        let error = state
            .validate_for_save()
            .expect_err("partial relationship binding must fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("relationship id and part URI"));
    }

    #[test]
    fn workbook_state_validate_for_save_rejects_missing_worksheet_data() {
        let mut state = sample_state();
        state.worksheet_data.remove(&SheetId(3));

        let error = state
            .validate_for_save()
            .expect_err("missing worksheet data must fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(
            error
                .message
                .contains("worksheet Sheet1 (3) has no worksheet data")
        );
    }

    #[test]
    fn workbook_state_validate_for_save_rejects_orphan_worksheet_data() {
        let mut state = sample_state();
        state
            .worksheet_data
            .insert(SheetId(404), WorksheetData::default());

        let error = state
            .validate_for_save()
            .expect_err("orphan worksheet data should fail validation");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("unknown worksheet 404"));
    }

    #[test]
    fn workbook_state_validate_for_save_rejects_dangling_defined_name_scope() {
        let mut state = sample_state();
        state
            .add_defined_name(
                NameScope::Worksheet(SheetId(99)),
                "LocalName",
                formula_source("Sheet1!$A$1"),
                NameValidationMode::StrictExcel,
            )
            .expect("public API currently permits a dangling scope");

        let error = state
            .validate_for_save()
            .expect_err("dangling defined-name scope must fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("defined name LocalName"));
        assert!(error.message.contains("unknown worksheet 99"));
    }

    #[test]
    fn workbook_state_validate_for_save_rejects_phantom_spill_owner() {
        let mut state = sample_state();
        state
            .worksheet_data
            .get_mut(&SheetId(3))
            .expect("worksheet data")
            .spill_owners
            .insert((2, 2), (9, 9));

        let error = state
            .validate_for_save()
            .expect_err("spill child with no owner range must fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("spill child R2C2"));
        assert!(error.message.contains("unknown anchor R9C9"));
    }

    #[test]
    fn workbook_state_validate_for_save_rejects_formula_spill_child() {
        let mut state = sample_state();
        seed_two_by_two_spill(&mut state);
        state
            .worksheet_data
            .get_mut(&SheetId(3))
            .expect("worksheet data")
            .cells
            .get_mut(&(3, 4))
            .expect("spill child")
            .formula = Some(formula_source("1+1"));

        let error = state
            .validate_for_save()
            .expect_err("spill child formula must fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("spill child R3C4"));
        assert!(error.message.contains("formula"));
    }

    #[test]
    fn workbook_state_tracks_chart_models_drawings_and_chart_sheet_bindings() {
        let mut state = sample_state();
        let workbook_id = state.model.id;
        let sheet_id = state.worksheets[0].id;
        let chart_id = ChartId(11);
        let drawing_id = DrawingId(12);

        state
            .charts_mut()
            .insert(chart_id, chart_model(chart_id, workbook_id, Vec::new()));
        state.drawings_mut().insert(
            drawing_id,
            DrawingModel {
                id: drawing_id,
                workbook_id,
                host_sheet_id: sheet_id,
                objects: vec![DrawingObjectModel::ChartFrame(ChartObjectModel {
                    id: ChartObjectId(21),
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
                    non_visual_id: Some(2),
                    non_visual_attrs: BTreeMap::new(),
                    non_visual_child_xml: None,
                    non_visual_frame_properties_xml: None,
                    client_data_attrs: BTreeMap::new(),
                    client_data_xml: None,
                    anchor_extension_xmls: Vec::new(),
                    workbook_id,
                    host_sheet_id: sheet_id,
                    chart_id,
                    name: "Chart 1".to_string(),
                    anchor: None,
                    placement: ObjectPlacement::Unknown,
                    z_order: Some(0),
                    raw_binding: Some("xl/drawings/drawing1.xml#rIdChart1".to_string()),
                    dirty: false,
                })],
                raw_part_uri: Some("xl/drawings/drawing1.xml".to_string()),
                dirty: false,
            },
        );
        state.chart_sheets_mut().insert(
            sheet_id,
            ChartSheetBinding {
                sheet_id,
                chart_id,
                drawing_id: Some(drawing_id),
                raw_part_uri: Some("xl/chartsheets/sheet1.xml".to_string()),
            },
        );

        assert_eq!(
            state.charts().get(&chart_id).expect("chart").chart_type,
            ChartType::Bar
        );
        assert_eq!(
            state
                .drawings()
                .get(&drawing_id)
                .expect("drawing")
                .objects
                .len(),
            1
        );
        assert_eq!(
            state.chart_sheet(sheet_id).expect("chart sheet").chart_id,
            chart_id
        );
    }

    #[test]
    fn workbook_state_defined_name_workbook_scope_lookup_is_case_insensitive() {
        let mut state = sample_state();
        state
            .add_defined_name(
                NameScope::Workbook,
                "Total",
                formula_source("Sheet1!$A$1"),
                NameValidationMode::StrictExcel,
            )
            .expect("add workbook name");

        let found = state
            .lookup_name(Some(SheetId(3)), "total")
            .expect("lookup workbook name");

        assert_eq!(found.display_name, "Total");
        assert_eq!(found.refers_to.text, "Sheet1!$A$1");
    }

    #[test]
    fn workbook_state_defined_name_sheet_scope_shadows_workbook_scope() {
        let mut state = sample_state();
        state
            .add_defined_name(
                NameScope::Workbook,
                "Total",
                formula_source("Sheet1!$A$1"),
                NameValidationMode::StrictExcel,
            )
            .expect("add workbook name");
        state
            .add_defined_name(
                NameScope::Worksheet(SheetId(3)),
                "total",
                formula_source("Sheet1!$B$1"),
                NameValidationMode::StrictExcel,
            )
            .expect("add sheet name");

        let found = state
            .lookup_name(Some(SheetId(3)), "TOTAL")
            .expect("lookup shadowing name");

        assert_eq!(found.scope, NameScope::Worksheet(SheetId(3)));
        assert_eq!(found.refers_to.text, "Sheet1!$B$1");
    }

    #[test]
    fn workbook_state_defined_name_duplicate_same_scope_is_rejected() {
        let mut state = sample_state();
        state
            .add_defined_name(
                NameScope::Workbook,
                "Total",
                formula_source("Sheet1!$A$1"),
                NameValidationMode::StrictExcel,
            )
            .expect("add workbook name");

        let error = state
            .add_defined_name(
                NameScope::Workbook,
                "total",
                formula_source("Sheet1!$B$1"),
                NameValidationMode::StrictExcel,
            )
            .expect_err("duplicate should fail");

        assert_eq!(error.code, OmErrorCode::InvalidArgument);
    }

    #[test]
    fn workbook_state_defined_name_allows_same_name_on_different_sheets() {
        let mut state = sample_state();
        state
            .add_defined_name(
                NameScope::Worksheet(SheetId(3)),
                "Total",
                formula_source("Sheet1!$A$1"),
                NameValidationMode::StrictExcel,
            )
            .expect("add sheet name");
        state
            .add_defined_name(
                NameScope::Worksheet(SheetId(4)),
                "total",
                formula_source("Sheet2!$A$1"),
                NameValidationMode::StrictExcel,
            )
            .expect("add same name on another sheet");

        assert_eq!(state.defined_names().len(), 2);
    }

    #[test]
    fn workbook_state_defined_name_remove_clears_lookup() {
        let mut state = sample_state();
        state
            .add_defined_name(
                NameScope::Workbook,
                "Total",
                formula_source("Sheet1!$A$1"),
                NameValidationMode::StrictExcel,
            )
            .expect("add workbook name");

        let removed = state
            .remove_defined_name(NameScope::Workbook, "total")
            .expect("remove name");

        assert_eq!(removed.display_name, "Total");
        assert!(state.lookup_name(None, "Total").is_none());
    }

    #[test]
    fn get_range_values_reads_sparse_cells_as_empty() {
        let state = sample_state();
        let values = state
            .get_range_values(&RangeRef::single_rect(
                WorkbookId(7),
                SheetId(3),
                Rect {
                    row_first: 1,
                    row_last: 2,
                    col_first: 1,
                    col_last: 2,
                },
            ))
            .expect("range values");

        assert_eq!(values.rows, 2);
        assert_eq!(values.cols, 2);
        assert_eq!(values.get(0, 0), Some(&OmValue::Number(42.0)));
        assert_eq!(values.get(0, 1), Some(&OmValue::Empty));
        assert_eq!(values.get(1, 0), Some(&OmValue::Empty));
        assert_eq!(values.get(1, 1), Some(&OmValue::Text("hello".to_string())));
    }

    #[test]
    fn set_range_values_updates_cells_in_row_major_order() {
        let mut state = sample_state();
        state
            .set_range_values(
                &RangeRef::single_rect(
                    WorkbookId(7),
                    SheetId(3),
                    Rect {
                        row_first: 1,
                        row_last: 2,
                        col_first: 1,
                        col_last: 2,
                    },
                ),
                &OmArray::new(
                    2,
                    2,
                    vec![
                        OmValue::Number(1.0),
                        OmValue::Text("two".to_string()),
                        OmValue::Bool(true),
                        OmValue::Empty,
                    ],
                )
                .expect("array"),
            )
            .expect("set range values");

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        assert!(worksheet.dirty);
        assert_eq!(
            worksheet.dirty_cells,
            BTreeSet::from([(1, 1), (1, 2), (2, 1), (2, 2)])
        );
        assert_eq!(
            worksheet.cells.get(&(1, 1)).expect("A1").value,
            CellValue::Number(1.0)
        );
        assert_eq!(
            worksheet.cells.get(&(1, 2)).expect("B1").value,
            CellValue::Text("two".to_string())
        );
        assert_eq!(
            worksheet.cells.get(&(2, 1)).expect("A2").value,
            CellValue::Bool(true)
        );
        assert_eq!(
            worksheet.cells.get(&(2, 2)).expect("B2").style_id,
            Some(StyleId(9))
        );
        assert_eq!(
            worksheet.cells.get(&(2, 2)).expect("B2").value,
            CellValue::Blank
        );
    }

    #[test]
    fn set_range_values_rejects_mismatched_dimensions() {
        let mut state = sample_state();
        let result = state.set_range_values(
            &RangeRef::single_rect(
                WorkbookId(7),
                SheetId(3),
                Rect {
                    row_first: 1,
                    row_last: 2,
                    col_first: 1,
                    col_last: 2,
                },
            ),
            &OmArray::scalar(OmValue::Number(1.0)),
        );

        assert!(result.is_err());
    }

    #[test]
    fn set_range_values_scalar_broadcasts_to_multi_area_ranges() {
        let mut state = sample_state();
        state
            .set_range_values(
                &RangeRef {
                    workbook_id: WorkbookId(7),
                    scope: SheetScope::Single(SheetId(3)),
                    areas: vec![Rect::single_cell(1, 1), Rect::single_cell(2, 2)],
                },
                &OmArray::scalar(OmValue::Number(9.0)),
            )
            .expect("broadcast scalar");

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        assert!(worksheet.dirty);
        assert_eq!(worksheet.dirty_cells, BTreeSet::from([(1, 1), (2, 2)]));
        assert_eq!(
            worksheet.cells.get(&(1, 1)).expect("A1").value,
            CellValue::Number(9.0)
        );
        assert_eq!(
            worksheet.cells.get(&(2, 2)).expect("B2").value,
            CellValue::Number(9.0)
        );
        assert_eq!(
            worksheet.cells.get(&(2, 2)).expect("B2").style_id,
            Some(StyleId(9))
        );
    }

    #[test]
    fn set_range_values_rejects_array_assignment_to_multi_area_ranges() {
        let mut state = sample_state();
        let error = state
            .set_range_values(
                &RangeRef {
                    workbook_id: WorkbookId(7),
                    scope: SheetScope::Single(SheetId(3)),
                    areas: vec![Rect::single_cell(1, 1), Rect::single_cell(2, 2)],
                },
                &OmArray::new(1, 2, vec![OmValue::Number(1.0), OmValue::Number(2.0)])
                    .expect("array"),
            )
            .expect_err("multi-area array assignment should fail");

        assert_eq!(error.code, OmErrorCode::Unsupported);
        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        assert!(!worksheet.dirty);
        assert!(worksheet.dirty_cells.is_empty());
    }

    #[test]
    fn blank_write_removes_unstyled_cells() {
        let mut state = sample_state();
        state
            .set_range_values(
                &RangeRef::single_cell(WorkbookId(7), SheetId(3), 1, 1),
                &OmArray::scalar(OmValue::Empty),
            )
            .expect("clear cell");

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        assert!(!worksheet.cells.contains_key(&(1, 1)));
        assert!(worksheet.dirty_cells.contains(&(1, 1)));
    }

    #[test]
    fn get_range_values_rejects_foreign_workbook_id() {
        let state = sample_state();
        let result =
            state.get_range_values(&RangeRef::single_cell(WorkbookId(999), SheetId(3), 1, 1));

        assert!(result.is_err());
    }

    #[test]
    fn get_range_formulas_returns_formula_text_and_constant_values() {
        let mut state = sample_state();
        let worksheet = state
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data");
        worksheet.cells.get_mut(&(1, 1)).expect("A1").formula = Some(FormulaSource {
            text: "SUM(B1:B2)".to_string(),
            is_r1c1: false,
        });

        let formulas = state
            .get_range_formulas(&RangeRef::single_rect(
                WorkbookId(7),
                SheetId(3),
                Rect {
                    row_first: 1,
                    row_last: 2,
                    col_first: 1,
                    col_last: 2,
                },
            ))
            .expect("range formulas");

        assert_eq!(
            formulas,
            OmArray::new(
                2,
                2,
                vec![
                    OmValue::Text("=SUM(B1:B2)".to_string()),
                    OmValue::Empty,
                    OmValue::Empty,
                    OmValue::Text("hello".to_string()),
                ],
            )
            .expect("array"),
        );
    }

    #[test]
    fn set_range_values_rejects_foreign_workbook_id() {
        let mut state = sample_state();
        let result = state.set_range_values(
            &RangeRef::single_cell(WorkbookId(999), SheetId(3), 1, 1),
            &OmArray::scalar(OmValue::Number(1.0)),
        );

        assert!(result.is_err());
    }

    #[test]
    fn get_range_values_rejects_zero_based_coordinates() {
        let state = sample_state();
        let result = state.get_range_values(&RangeRef::single_rect(
            WorkbookId(7),
            SheetId(3),
            Rect {
                row_first: 0,
                row_last: 1,
                col_first: 1,
                col_last: 1,
            },
        ));

        assert!(result.is_err());
    }

    #[test]
    fn set_range_values_rejects_unordered_rect_bounds() {
        let mut state = sample_state();
        let result = state.set_range_values(
            &RangeRef::single_rect(
                WorkbookId(7),
                SheetId(3),
                Rect {
                    row_first: 3,
                    row_last: 2,
                    col_first: 1,
                    col_last: 1,
                },
            ),
            &OmArray::scalar(OmValue::Number(1.0)),
        );

        assert!(result.is_err());
    }

    #[test]
    fn set_range_values_clears_formula_even_when_value_is_unchanged() {
        let mut state = sample_state();
        let worksheet = state
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data");
        worksheet.cells.get_mut(&(1, 1)).expect("A1").formula = Some(FormulaSource {
            text: "SUM(B1:B2)".to_string(),
            is_r1c1: false,
        });

        state
            .set_range_values(
                &RangeRef::single_cell(WorkbookId(7), SheetId(3), 1, 1),
                &OmArray::scalar(OmValue::Number(42.0)),
            )
            .expect("overwrite formula");

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        let cell = worksheet.cells.get(&(1, 1)).expect("A1");
        assert_eq!(cell.value, CellValue::Number(42.0));
        assert!(cell.formula.is_none());
        assert!(worksheet.dirty);
        assert!(worksheet.dirty_cells.contains(&(1, 1)));
    }

    #[test]
    fn set_range_values_keeps_clean_when_existing_cell_state_is_unchanged() {
        let mut state = sample_state();
        state
            .set_range_values(
                &RangeRef::single_cell(WorkbookId(7), SheetId(3), 2, 2),
                &OmArray::scalar(OmValue::Text("hello".to_string())),
            )
            .expect("rewrite same value");

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        assert!(!worksheet.dirty);
        assert!(worksheet.dirty_cells.is_empty());
    }

    #[test]
    fn insert_cell_marks_worksheet_dirty_and_tracks_coordinate() {
        let mut state = sample_state();
        state
            .insert_cell(
                SheetId(3),
                3,
                1,
                CellData {
                    value: CellValue::Number(9.0),
                    formula: None,
                    style_id: None,
                },
            )
            .expect("valid test cell coordinate");

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        assert!(worksheet.dirty);
        assert!(worksheet.dirty_cells.contains(&(3, 1)));
        assert_eq!(
            worksheet.cells.get(&(3, 1)).expect("A3").value,
            CellValue::Number(9.0)
        );
    }

    #[test]
    fn insert_cell_rejects_unknown_sheet_without_creating_worksheet_data() {
        let mut state = sample_state();
        let original = state.clone();

        let error = state
            .insert_cell(
                SheetId(404),
                1,
                1,
                CellData {
                    value: CellValue::Number(9.0),
                    formula: None,
                    style_id: None,
                },
            )
            .expect_err("unknown sheet insertion should fail");

        assert_eq!(error.code, OmErrorCode::NotFound);
        assert_eq!(state, original);
    }

    #[test]
    fn set_worksheet_source_xml_rejects_unknown_sheet_without_creating_worksheet_data() {
        let mut state = sample_state();
        let original = state.clone();

        let error = state
            .set_worksheet_source_xml(SheetId(404), b"<worksheet/>".to_vec())
            .expect_err("unknown sheet source update should fail");

        assert_eq!(error.code, OmErrorCode::NotFound);
        assert_eq!(state, original);
    }

    #[test]
    fn set_worksheet_source_xml_updates_existing_worksheet_data() {
        let mut state = sample_state();
        let source_xml = b"<worksheet><sheetData/></worksheet>".to_vec();

        state
            .set_worksheet_source_xml(SheetId(3), source_xml.clone())
            .expect("existing worksheet source update should succeed");

        assert_eq!(
            state
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet data")
                .source_xml,
            source_xml
        );
    }

    #[test]
    fn range_operations_reject_coordinates_outside_the_excel_grid() {
        let state = sample_state();

        for range in [
            RangeRef::single_cell(WorkbookId(7), SheetId(3), 1_048_577, 1),
            RangeRef::single_cell(WorkbookId(7), SheetId(3), 1, 16_385),
        ] {
            let error = state
                .get_range_values(&range)
                .expect_err("out-of-grid range should be rejected before iteration");

            assert_eq!(error.code, OmErrorCode::InvalidArgument);
        }
    }

    #[test]
    fn insert_cell_rejects_coordinates_outside_the_excel_grid_without_mutation() {
        let mut state = sample_state();

        let error = state
            .insert_cell(
                SheetId(3),
                1_048_577,
                1,
                CellData {
                    value: CellValue::Number(9.0),
                    formula: None,
                    style_id: None,
                },
            )
            .expect_err("out-of-grid cell insertion should fail");

        assert_eq!(error.code, OmErrorCode::InvalidArgument);
        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        assert!(!worksheet.cells.contains_key(&(1_048_577, 1)));
        assert!(!worksheet.dirty_cells.contains(&(1_048_577, 1)));
    }

    #[test]
    fn clear_owned_spill_rejects_an_out_of_grid_anchor_without_mutation() {
        let mut state = sample_state();
        let worksheet = state
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data");

        let error = worksheet
            .clear_owned_spill((1, 16_385))
            .expect_err("out-of-grid spill anchor should fail");

        assert_eq!(error.code, OmErrorCode::InvalidArgument);
        assert!(!worksheet.dirty);
        assert!(worksheet.dirty_cells.is_empty());
    }

    #[test]
    fn assign_workbook_id_updates_model_and_worksheet_ownership() {
        let mut state = sample_state();
        let sheet_id = state.worksheets[0].id;
        let chart_id = ChartId(11);
        let drawing_id = DrawingId(12);
        state.charts.insert(
            chart_id,
            ChartModel {
                id: chart_id,
                workbook_id: state.model.id,
                chart_type: ChartType::Bar,
                style: None,
                series: vec![super::SeriesModel {
                    name: Some(ChartSourceExpr {
                        raw: formula_source("Sheet1!$A$1"),
                        resolved: Some(ReferenceTarget::Range(
                            RangeSet::single_rect(
                                state.model.id,
                                sheet_id,
                                Rect::single_cell(1, 1),
                            )
                            .expect("name range set"),
                        )),
                        full_reference: None,
                        cache: None,
                        dirty: false,
                    }),
                    x_values: Some(ChartSourceExpr {
                        raw: formula_source("Sheet1!$A$2:$A$3"),
                        resolved: Some(ReferenceTarget::Range(
                            RangeSet::single_rect(
                                state.model.id,
                                sheet_id,
                                Rect {
                                    row_first: 2,
                                    row_last: 3,
                                    col_first: 1,
                                    col_last: 1,
                                },
                            )
                            .expect("x values range set"),
                        )),
                        full_reference: Some(super::ChartSourceReference {
                            raw: formula_source("Sheet1!$A$1:$A$3"),
                            resolved: Some(ReferenceTarget::Range(
                                RangeSet::single_rect(
                                    state.model.id,
                                    sheet_id,
                                    Rect {
                                        row_first: 1,
                                        row_last: 3,
                                        col_first: 1,
                                        col_last: 1,
                                    },
                                )
                                .expect("full x values range set"),
                            )),
                        }),
                        cache: None,
                        dirty: false,
                    }),
                    values: Some(ChartSourceExpr {
                        raw: formula_source("Sheet1!$A$1"),
                        resolved: Some(ReferenceTarget::Range(
                            RangeSet::single_rect(
                                state.model.id,
                                sheet_id,
                                Rect::single_cell(1, 1),
                            )
                            .expect("range set"),
                        )),
                        full_reference: None,
                        cache: None,
                        dirty: false,
                    }),
                    bubble_size: Some(ChartSourceExpr {
                        raw: formula_source("Sheet1!$B$2:$B$3"),
                        resolved: Some(ReferenceTarget::Range(
                            RangeSet::single_rect(
                                state.model.id,
                                sheet_id,
                                Rect {
                                    row_first: 2,
                                    row_last: 3,
                                    col_first: 2,
                                    col_last: 2,
                                },
                            )
                            .expect("bubble size range set"),
                        )),
                        full_reference: None,
                        cache: None,
                        dirty: false,
                    }),
                    bar_shape: None,
                    smooth: None,
                    marker_style: None,
                    marker_size: None,
                    invert_if_negative: None,
                    points: BTreeMap::new(),
                    data_labels: None,
                    point_data_labels: BTreeMap::new(),
                    raw_index: None,
                    order: Some(0),
                    axis_group: super::ChartAxisGroup::Primary,
                    is_filtered: false,
                    filter_dirty: false,
                }],
                title: None,
                legend: None,
                axes: Vec::new(),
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
                raw_part_uri: Some("xl/charts/chart1.xml".to_string()),
                series_topology_dirty: false,
                content_dirty: false,
                dirty: false,
            },
        );
        state.drawings.insert(
            drawing_id,
            DrawingModel {
                id: drawing_id,
                workbook_id: state.model.id,
                host_sheet_id: sheet_id,
                objects: vec![DrawingObjectModel::ChartFrame(ChartObjectModel {
                    id: ChartObjectId(21),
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
                    non_visual_id: Some(2),
                    non_visual_attrs: BTreeMap::new(),
                    non_visual_child_xml: None,
                    non_visual_frame_properties_xml: None,
                    client_data_attrs: BTreeMap::new(),
                    client_data_xml: None,
                    anchor_extension_xmls: Vec::new(),
                    workbook_id: state.model.id,
                    host_sheet_id: sheet_id,
                    chart_id,
                    name: "Chart 1".to_string(),
                    anchor: None,
                    placement: ObjectPlacement::Unknown,
                    z_order: Some(0),
                    raw_binding: None,
                    dirty: false,
                })],
                raw_part_uri: Some("xl/drawings/drawing1.xml".to_string()),
                dirty: false,
            },
        );

        state
            .assign_workbook_id(WorkbookId(99))
            .expect("valid workbook references should rebind");

        assert_eq!(state.model.id, WorkbookId(99));
        assert_eq!(state.worksheets[0].workbook_id, WorkbookId(99));
        let chart = state.charts.get(&chart_id).expect("chart");
        assert_eq!(chart.workbook_id, WorkbookId(99));
        for source in [
            chart.series[0].name.as_ref().expect("name"),
            chart.series[0].x_values.as_ref().expect("x values"),
            chart.series[0].values.as_ref().expect("values"),
            chart.series[0].bubble_size.as_ref().expect("bubble size"),
        ] {
            let Some(ReferenceTarget::Range(range)) = source.resolved.as_ref() else {
                panic!("expected range source");
            };
            assert_eq!(range.workbook_id(), WorkbookId(99));
        }
        let Some(ReferenceTarget::Range(full_range)) = chart.series[0]
            .x_values
            .as_ref()
            .and_then(|source| source.full_reference.as_ref())
            .and_then(|reference| reference.resolved.as_ref())
        else {
            panic!("expected full x values range source");
        };
        assert_eq!(full_range.workbook_id(), WorkbookId(99));
        let drawing = state.drawings.get(&drawing_id).expect("drawing");
        assert_eq!(drawing.workbook_id, WorkbookId(99));
        let DrawingObjectModel::ChartFrame(chart_object) = &drawing.objects[0] else {
            panic!("expected chart object");
        };
        assert_eq!(chart_object.workbook_id, WorkbookId(99));
    }

    #[test]
    fn assign_workbook_id_does_not_partially_update_malformed_chart_references() {
        let mut state = sample_state();
        let chart_id = ChartId(11);
        let series = series_model_with_values(ChartSourceExpr {
            raw: formula_source("Sheet1!$A$1"),
            resolved: Some(ReferenceTarget::Range(malformed_empty_range_set())),
            full_reference: None,
            cache: None,
            dirty: false,
        });
        state.charts.insert(
            chart_id,
            chart_model(chart_id, state.model.id, vec![series]),
        );
        let original = state.clone();

        let error = state
            .assign_workbook_id(WorkbookId(99))
            .expect_err("malformed chart source should reject workbook-id reassignment");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("chart 11 series 1 values range"));
        assert_eq!(state, original);
    }

    #[test]
    fn assign_workbook_id_rejects_malformed_full_reference_atomically() {
        let mut state = sample_state();
        let chart_id = ChartId(11);
        let series = series_model_with_values(ChartSourceExpr {
            raw: formula_source("Sheet1!$A$1"),
            resolved: None,
            full_reference: Some(super::ChartSourceReference {
                raw: formula_source("Sheet1!$A$1"),
                resolved: Some(ReferenceTarget::Range(malformed_empty_range_set())),
            }),
            cache: None,
            dirty: false,
        });
        state.charts.insert(
            chart_id,
            chart_model(chart_id, state.model.id, vec![series]),
        );
        let original = state.clone();

        let error = state
            .assign_workbook_id(WorkbookId(99))
            .expect_err("malformed full reference should reject workbook-id reassignment");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(
            error
                .message
                .contains("chart 11 series 1 values full range")
        );
        assert_eq!(state, original);
    }

    #[test]
    fn worksheet_data_lookup_returns_not_found_for_unknown_sheet() {
        let state = sample_state();

        let error = state
            .worksheet_data_for_sheet(SheetId(999))
            .expect_err("unknown worksheet data should fail");

        assert_eq!(error.code, OmErrorCode::NotFound);
        assert!(error.message.contains("999"));
    }

    #[test]
    fn worksheet_data_mutation_rejects_preexisting_orphan_entry() {
        let mut state = sample_state();
        state
            .worksheet_data
            .insert(SheetId(404), WorksheetData::default());

        let error = state
            .worksheet_data_for_sheet_mut(SheetId(404))
            .expect_err("orphan worksheet data must not be mutable through the command accessor");

        assert_eq!(error.code, OmErrorCode::NotFound);
        assert!(error.message.contains("unknown worksheet 404"));
    }

    #[test]
    fn worksheet_data_replacement_rejects_unknown_owner_atomically() {
        let mut state = sample_state();
        let original = state.clone();

        let error = state
            .replace_worksheet_data_for_sheet(SheetId(404), WorksheetData::default())
            .expect_err("unknown worksheet data owner should be rejected");

        assert_eq!(error.code, OmErrorCode::NotFound);
        assert!(error.message.contains("unknown worksheet 404"));
        assert_eq!(state, original);
    }

    #[test]
    fn worksheet_and_data_insert_remove_commands_keep_owner_keys_together() {
        let mut state = sample_state();
        let mut original = state.clone();
        // The sheet that was in front keeps its place there.
        original.window.active_sheet = Some(SheetId(3));
        let worksheet = WorksheetModel {
            id: SheetId(4),
            workbook_id: state.model.id,
            name: "Sheet2".to_string(),
            kind: office_common::SheetKind::Worksheet,
            visibility: office_common::SheetVisibility::Visible,
            relationship_id: Some("rId2".to_string()),
            part_uri: Some("xl/worksheets/sheet2.xml".to_string()),
        };
        let worksheet_data = WorksheetData {
            source_xml: b"<worksheet/>".to_vec().into(),
            ..WorksheetData::default()
        };

        state
            .insert_worksheet_with_data(1, worksheet.clone(), worksheet_data.clone())
            .expect("valid worksheet and data should be inserted together");
        assert_eq!(state.worksheets[1], worksheet);
        assert_eq!(
            state
                .worksheet_data_for_sheet(SheetId(4))
                .expect("inserted worksheet data"),
            &worksheet_data
        );

        let (index, removed_worksheet, removed_data) = state
            .remove_worksheet_with_data(SheetId(4))
            .expect("worksheet and data should be removed together");
        assert_eq!(index, 1);
        assert_eq!(removed_worksheet, worksheet);
        assert_eq!(removed_data, worksheet_data);
        // What refers to the worksheet in other parts of the package is changed when it is saved.
        assert!(matches!(
            state.reference_changes.pop(),
            Some(crate::ReferenceChange::Removed { name, .. }) if name == "Sheet2"
        ));
        assert_eq!(state, original);
    }

    #[test]
    fn worksheet_and_data_insert_rolls_back_invalid_owner_metadata() {
        let mut state = sample_state();
        let original = state.clone();
        let worksheet = WorksheetModel {
            id: SheetId(4),
            workbook_id: state.model.id,
            name: state.worksheets[0].name.clone(),
            kind: office_common::SheetKind::Worksheet,
            visibility: office_common::SheetVisibility::Visible,
            relationship_id: Some("rId2".to_string()),
            part_uri: Some("xl/worksheets/sheet2.xml".to_string()),
        };

        let error = state
            .insert_worksheet_with_data(1, worksheet, WorksheetData::default())
            .expect_err("duplicate worksheet name should reject the paired insertion");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("duplicate worksheet name"));
        assert_eq!(state, original);
    }

    #[test]
    fn worksheet_metadata_commands_validate_before_mutation() {
        let mut state = sample_state();
        add_second_worksheet(&mut state);

        assert!(
            state
                .rename_worksheet(SheetId(4), "Renamed")
                .expect("rename second worksheet")
        );
        assert!(
            !state
                .rename_worksheet(SheetId(4), "Renamed")
                .expect("same worksheet name should be a no-op")
        );
        assert_eq!(state.worksheets[1].name, "Renamed");

        let renamed = state.clone();
        let error = state
            .rename_worksheet(SheetId(4), "sHeEt1")
            .expect_err("case-insensitive duplicate name should be rejected");
        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert_eq!(state, renamed);

        let error = state
            .rename_worksheet(SheetId(404), "Missing")
            .expect_err("unknown worksheet rename should be rejected");
        assert_eq!(error.code, OmErrorCode::NotFound);
        assert_eq!(state, renamed);

        assert!(
            state
                .set_worksheet_visibility(SheetId(4), SheetVisibility::Hidden)
                .expect("hide second worksheet")
        );
        assert!(
            !state
                .set_worksheet_visibility(SheetId(4), SheetVisibility::Hidden)
                .expect("same visibility should be a no-op")
        );

        let hidden = state.clone();
        let error = state
            .set_worksheet_visibility(SheetId(404), SheetVisibility::VeryHidden)
            .expect_err("unknown worksheet visibility should be rejected");
        assert_eq!(error.code, OmErrorCode::NotFound);
        assert_eq!(state, hidden);
    }

    #[test]
    fn chart_sheet_package_binding_command_updates_owner_atomically() {
        let mut state = sample_state();
        state
            .insert_worksheet_with_data(
                1,
                WorksheetModel {
                    id: SheetId(4),
                    workbook_id: state.model.id,
                    name: "Chart1".to_string(),
                    kind: SheetKind::ChartSheet,
                    visibility: SheetVisibility::Visible,
                    relationship_id: None,
                    part_uri: None,
                },
                WorksheetData::default(),
            )
            .expect("insert unbound chart sheet");
        state.chart_sheets.insert(
            SheetId(4),
            ChartSheetBinding {
                sheet_id: SheetId(4),
                chart_id: ChartId(1),
                drawing_id: Some(DrawingId(1)),
                raw_part_uri: None,
            },
        );

        let original = state.clone();
        let error = state
            .bind_chart_sheet_package(SheetId(4), "rId1", "xl/chartsheets/sheet1.xml")
            .expect_err("duplicate relationship id should be rejected");
        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert_eq!(state, original);

        let mut partial = original.clone();
        partial.worksheets[1].relationship_id = Some("rId2".to_string());
        let partial_original = partial.clone();
        let error = partial
            .bind_chart_sheet_package(SheetId(4), "rId2", "xl/chartsheets/sheet1.xml")
            .expect_err("partial chart sheet package identity should be rejected");
        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert_eq!(partial, partial_original);

        assert!(
            state
                .bind_chart_sheet_package(SheetId(4), "rId2", "xl/chartsheets/sheet1.xml",)
                .expect("bind chart sheet package identity")
        );
        assert!(
            !state
                .bind_chart_sheet_package(SheetId(4), "rId2", "xl/chartsheets/sheet1.xml",)
                .expect("same chart sheet package identity should be a no-op")
        );
        assert_eq!(state.worksheets[1].relationship_id.as_deref(), Some("rId2"));
        assert_eq!(
            state.worksheets[1].part_uri.as_deref(),
            Some("xl/chartsheets/sheet1.xml")
        );
        assert_eq!(
            state.chart_sheets[&SheetId(4)].raw_part_uri.as_deref(),
            Some("xl/chartsheets/sheet1.xml")
        );

        let bound = state.clone();
        let error = state
            .bind_chart_sheet_package(SheetId(4), "rId3", "xl/chartsheets/sheet2.xml")
            .expect_err("a bound chart sheet should not be retargeted");
        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert_eq!(state, bound);
    }

    #[test]
    fn worksheet_reorder_command_requires_exact_identity_permutation() {
        let mut state = sample_state();
        add_second_worksheet(&mut state);
        let original_data = state.worksheet_data.clone();

        assert!(
            state
                .reorder_worksheets(&[SheetId(4), SheetId(3)])
                .expect("reverse worksheet order")
        );
        assert!(
            !state
                .reorder_worksheets(&[SheetId(4), SheetId(3)])
                .expect("same worksheet order should be a no-op")
        );
        assert_eq!(
            state
                .worksheets
                .iter()
                .map(|worksheet| worksheet.id)
                .collect::<Vec<_>>(),
            vec![SheetId(4), SheetId(3)]
        );
        assert_eq!(state.worksheet_data, original_data);

        let reordered = state.clone();
        for invalid_order in [
            vec![SheetId(4)],
            vec![SheetId(4), SheetId(4)],
            vec![SheetId(4), SheetId(404)],
        ] {
            let error = state
                .reorder_worksheets(invalid_order.as_slice())
                .expect_err("invalid worksheet order should be rejected");
            assert_eq!(error.code, OmErrorCode::InvalidState);
            assert_eq!(state, reordered);
        }
    }

    #[test]
    fn workbook_state_constructor_rejects_orphan_worksheet_data() {
        let mut state = sample_state();
        state
            .worksheet_data
            .insert(SheetId(404), WorksheetData::default());

        let error = WorkbookState::try_new(WorkbookStateParts {
            model: state.model,
            worksheets: state.worksheets,
            worksheet_data: state.worksheet_data,
            defined_names: state.defined_names,
            charts: state.charts,
            drawings: state.drawings,
            chart_sheets: state.chart_sheets,
            opaque_parts: state.opaque_parts,
        })
        .expect_err("validated construction should reject orphan worksheet data");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(
            error
                .message
                .contains("worksheet data references unknown worksheet 404")
        );
    }

    #[test]
    fn workbook_model_metadata_commands_only_change_requested_fields() {
        let mut state = sample_state();
        let workbook_id = state.model.id;

        assert!(state.set_display_name("Renamed"));
        assert!(!state.set_display_name("Renamed"));
        assert!(state.set_date1904(true));
        assert!(!state.set_date1904(true));
        assert!(state.set_is_addin(true));
        assert!(!state.set_is_addin(true));
        assert!(state.set_format(FileFormat::Xltx));
        assert!(!state.set_format(FileFormat::Xltx));

        assert_eq!(state.model().id, workbook_id);
        assert_eq!(state.model().display_name, "Renamed");
        assert!(state.model().date1904);
        assert!(state.model().is_addin);
        assert_eq!(state.model().format, FileFormat::Xltx);
    }

    #[test]
    fn workbook_state_parts_round_trip_preserves_private_collections() {
        let state = sample_state();

        assert_eq!(state.worksheets().len(), 1);
        assert_eq!(state.worksheets()[0].id, SheetId(3));
        let rebuilt = WorkbookState::try_new(state.clone().into_parts())
            .expect("validated state parts should reconstruct the same workbook");

        assert_eq!(rebuilt, state);
    }

    #[test]
    fn get_range_values_rejects_unknown_sheet_id_with_not_found() {
        let state = sample_state();
        let error = state
            .get_range_values(&RangeRef::single_cell(WorkbookId(7), SheetId(999), 1, 1))
            .expect_err("unknown sheet should fail");

        assert_eq!(error.code, OmErrorCode::NotFound);
        assert!(error.message.contains("999"));
    }

    #[test]
    fn set_range_values_rejects_3d_ranges_with_unsupported_code() {
        let mut state = sample_state();
        let error = state
            .set_range_values(
                &RangeRef {
                    workbook_id: WorkbookId(7),
                    scope: SheetScope::Multi3D {
                        start: SheetId(3),
                        end: SheetId(4),
                    },
                    areas: vec![Rect::single_cell(1, 1)],
                },
                &OmArray::scalar(OmValue::Number(1.0)),
            )
            .expect_err("3D ranges should fail");

        assert_eq!(error.code, OmErrorCode::Unsupported);
    }

    #[test]
    fn set_range_values_rejects_object_values_with_type_mismatch_and_keeps_clean_state() {
        let mut state = sample_state();
        let error = state
            .set_range_values(
                &RangeRef::single_cell(WorkbookId(7), SheetId(3), 1, 1),
                &OmArray::scalar(OmValue::Object(ObjectHandle(5))),
            )
            .expect_err("object values should fail");

        assert_eq!(error.code, OmErrorCode::TypeMismatch);
        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        assert!(!worksheet.dirty);
        assert!(worksheet.dirty_cells.is_empty());
        assert_eq!(
            worksheet.cells.get(&(1, 1)).expect("A1").value,
            CellValue::Number(42.0)
        );
    }

    #[test]
    fn set_range_formulas_updates_formula_cells_and_plain_text_constants() {
        let mut state = sample_state();
        state
            .set_range_formulas(
                &RangeRef::single_rect(
                    WorkbookId(7),
                    SheetId(3),
                    Rect {
                        row_first: 1,
                        row_last: 1,
                        col_first: 1,
                        col_last: 2,
                    },
                ),
                &OmArray::new(
                    1,
                    2,
                    vec![
                        OmValue::Text("=SUM(B1:B2)".to_string()),
                        OmValue::Text("literal".to_string()),
                    ],
                )
                .expect("array"),
            )
            .expect("set formulas");

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        assert!(worksheet.dirty);
        assert_eq!(worksheet.dirty_cells, BTreeSet::from([(1, 1), (1, 2)]));
        let a1 = worksheet.cells.get(&(1, 1)).expect("A1");
        assert_eq!(a1.value, CellValue::Blank);
        assert_eq!(
            a1.formula,
            Some(FormulaSource {
                text: "SUM(B1:B2)".to_string(),
                is_r1c1: false,
            })
        );
        let b1 = worksheet.cells.get(&(1, 2)).expect("B1");
        assert_eq!(b1.value, CellValue::Text("literal".to_string()));
        assert!(b1.formula.is_none());
    }

    #[test]
    fn one_formula_for_several_areas_is_relative_to_the_first_cell() {
        let mut state = sample_state();
        state
            .set_range_formulas(
                &RangeRef {
                    workbook_id: WorkbookId(7),
                    scope: SheetScope::Single(SheetId(3)),
                    areas: vec![Rect::single_cell(1, 1), Rect::single_cell(3, 3)],
                },
                &OmArray::scalar(OmValue::Text("=SUM(B1:B2)".to_string())),
            )
            .expect("broadcast formula");

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        assert!(worksheet.dirty);
        assert_eq!(worksheet.dirty_cells, BTreeSet::from([(1, 1), (3, 3)]));
        for (key, formula) in [((1, 1), "SUM(B1:B2)"), ((3, 3), "SUM(D3:D4)")] {
            let cell = worksheet.cells.get(&key).expect("formula cell");
            assert_eq!(cell.value, CellValue::Blank);
            assert_eq!(
                cell.formula,
                Some(FormulaSource {
                    text: formula.to_string(),
                    is_r1c1: false,
                })
            );
        }
    }

    #[test]
    fn set_range_values_rejects_spill_child_edits_atomically() {
        let mut state = sample_state();
        seed_two_by_two_spill(&mut state);
        let before = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data")
            .clone();

        let error = state
            .set_range_values(
                &RangeRef {
                    workbook_id: WorkbookId(7),
                    scope: SheetScope::Single(SheetId(3)),
                    areas: vec![Rect::single_cell(5, 1), Rect::single_cell(4, 4)],
                },
                &OmArray::scalar(OmValue::Number(99.0)),
            )
            .expect_err("spill child value edit should fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("R4C4"));
        assert!(error.message.contains("R3C3"));
        assert_eq!(
            state
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet data"),
            &before
        );
    }

    #[test]
    fn set_range_formulas_rejects_unchanged_spill_child_edits_atomically() {
        let mut state = sample_state();
        seed_two_by_two_spill(&mut state);
        let before = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data")
            .clone();

        let error = state
            .set_range_formulas(
                &RangeRef {
                    workbook_id: WorkbookId(7),
                    scope: SheetScope::Single(SheetId(3)),
                    areas: vec![Rect::single_cell(5, 2), Rect::single_cell(4, 4)],
                },
                &OmArray::scalar(OmValue::Number(4.0)),
            )
            .expect_err("spill child formula edit should fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert_eq!(
            state
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet data"),
            &before
        );
    }

    #[test]
    fn clear_range_contents_rejects_spill_child_edits_atomically() {
        let mut state = sample_state();
        seed_two_by_two_spill(&mut state);
        let before = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data")
            .clone();

        let error = state
            .clear_range_contents(&RangeRef {
                workbook_id: WorkbookId(7),
                scope: SheetScope::Single(SheetId(3)),
                areas: vec![Rect::single_cell(1, 1), Rect::single_cell(4, 4)],
            })
            .expect_err("spill child clear should fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert_eq!(
            state
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet data"),
            &before
        );
    }

    #[test]
    fn clear_range_rejects_spill_child_edits_atomically() {
        let mut state = sample_state();
        seed_two_by_two_spill(&mut state);
        let before = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data")
            .clone();

        let error = state
            .clear_range_with_change(&RangeRef {
                workbook_id: WorkbookId(7),
                scope: SheetScope::Single(SheetId(3)),
                areas: vec![Rect::single_cell(1, 1), Rect::single_cell(4, 4)],
            })
            .expect_err("spill child clear should fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("R4C4"));
        assert!(error.message.contains("R3C3"));
        assert_eq!(
            state
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet data"),
            &before
        );
    }

    #[test]
    fn replace_cells_rejects_spill_child_updates_atomically() {
        let mut state = sample_state();
        seed_two_by_two_spill(&mut state);
        let before = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data")
            .clone();

        let error = state
            .replace_cells_with_change(
                SheetId(3),
                BTreeMap::from([
                    (
                        (1, 1),
                        Some(CellData {
                            value: CellValue::Text("changed".to_string()),
                            formula: None,
                            style_id: None,
                        }),
                    ),
                    ((4, 4), None),
                ]),
            )
            .expect_err("spill child replacement should fail");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("R4C4"));
        assert!(error.message.contains("R3C3"));
        assert_eq!(
            state
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet data"),
            &before
        );
    }

    #[test]
    fn replace_cells_clears_owned_spill_and_preserves_dynamic_formula_kind() {
        let mut state = sample_state();
        seed_two_by_two_spill(&mut state);
        let replacement = CellData {
            value: CellValue::Blank,
            formula: Some(FormulaSource {
                text: "SEQUENCE(1,3)".to_string(),
                is_r1c1: false,
            }),
            style_id: None,
        };

        assert!(
            state
                .replace_cells_with_change(
                    SheetId(3),
                    BTreeMap::from([((3, 3), Some(replacement.clone()))]),
                )
                .expect("replace dynamic spill anchor")
        );

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data after replacement");
        assert_eq!(worksheet.cells.get(&(3, 3)), Some(&replacement));
        assert!(worksheet.dynamic_array_formulas.contains(&(3, 3)));
        assert!(!worksheet.spill_ranges.contains_key(&(3, 3)));
        assert!(worksheet.spill_owners.is_empty());
        assert!(!worksheet.cells.contains_key(&(3, 4)));
        assert!(!worksheet.cells.contains_key(&(4, 3)));
        let styled_child = worksheet
            .cells
            .get(&(4, 4))
            .expect("styled child should remain as a blank shell");
        assert_eq!(styled_child.value, CellValue::Blank);
        assert!(styled_child.formula.is_none());
        assert_eq!(styled_child.style_id, Some(StyleId(17)));
        for key in [(3, 3), (3, 4), (4, 3), (4, 4)] {
            assert!(worksheet.dirty_cells.contains(&key), "{key:?}");
        }
        state.validate_for_save().expect("valid replacement state");
    }

    #[test]
    fn rearrange_cells_rejects_spill_topology_updates_atomically() {
        for protected_key in [(3, 3), (4, 4)] {
            let mut state = sample_state();
            seed_two_by_two_spill(&mut state);
            let before = state
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet data")
                .clone();

            let error = state
                .rearrange_cells_with_change(
                    SheetId(3),
                    BTreeMap::from([
                        (
                            (1, 1),
                            Some(CellData {
                                value: CellValue::Text("changed".to_string()),
                                formula: None,
                                style_id: None,
                            }),
                        ),
                        (protected_key, None),
                    ]),
                )
                .expect_err("spill topology rearrangement should fail");

            assert_eq!(error.code, OmErrorCode::InvalidState, "{protected_key:?}");
            assert!(
                error
                    .message
                    .contains(&format!("R{}C{}", protected_key.0, protected_key.1)),
                "{protected_key:?}: {error:?}",
            );
            assert_eq!(
                state
                    .worksheet_data_for_sheet(SheetId(3))
                    .expect("worksheet data"),
                &before,
                "{protected_key:?}",
            );
        }
    }

    #[test]
    fn rearrange_cells_applies_plain_batch_and_tracks_dirty_cells() {
        let mut state = sample_state();
        let moved = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data")
            .cells
            .get(&(1, 1))
            .expect("source cell")
            .clone();

        assert!(
            state
                .rearrange_cells_with_change(
                    SheetId(3),
                    BTreeMap::from([((1, 1), None), ((1, 2), Some(moved.clone()))]),
                )
                .expect("rearrange plain cells")
        );

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data after rearrangement");
        assert!(!worksheet.cells.contains_key(&(1, 1)));
        assert_eq!(worksheet.cells.get(&(1, 2)), Some(&moved));
        assert!(worksheet.dirty);
        assert!(worksheet.dirty_cells.contains(&(1, 1)));
        assert!(worksheet.dirty_cells.contains(&(1, 2)));
        state.validate_for_save().expect("valid rearranged state");
    }

    #[test]
    fn shift_cells_rejects_late_overflow_atomically() {
        let mut state = sample_state();
        state
            .insert_cell(
                SheetId(3),
                2,
                4,
                CellData {
                    value: CellValue::Number(11.0),
                    formula: None,
                    style_id: None,
                },
            )
            .expect("seed safe shift lane");
        state
            .insert_cell(
                SheetId(3),
                ExcelLimits::MAX_ROW_INDEX,
                5,
                CellData {
                    value: CellValue::Number(22.0),
                    formula: None,
                    style_id: None,
                },
            )
            .expect("seed overflowing shift lane");
        let before = state.clone();

        let error = state
            .shift_cells_with_change(
                SheetId(3),
                Rect {
                    row_first: 1,
                    row_last: 1,
                    col_first: 4,
                    col_last: 5,
                },
                CellShiftDirection::Down,
            )
            .expect_err("late row overflow should reject the whole shift");

        assert_eq!(error.code, OmErrorCode::InvalidArgument);
        assert!(error.message.contains("rows"), "{error:?}");
        assert_eq!(state, before);
    }

    #[test]
    fn shift_cells_rejects_unmaterialized_spill_intersection() {
        let mut state = sample_state();
        seed_two_by_two_spill(&mut state);
        {
            let worksheet = state
                .worksheet_data_for_sheet_mut(SheetId(3))
                .expect("worksheet data");
            for key in [(3, 4), (4, 4)] {
                worksheet.cells.remove(&key);
                worksheet.spill_owners.remove(&key);
            }
            worksheet.cells.insert(
                (10, 4),
                CellData {
                    value: CellValue::Number(17.0),
                    formula: None,
                    style_id: None,
                },
            );
        }
        let before = state.clone();

        let error = state
            .shift_cells_with_change(
                SheetId(3),
                Rect::single_cell(3, 4),
                CellShiftDirection::Down,
            )
            .expect_err("geometric spill intersection should reject the whole shift");

        assert_eq!(error.code, OmErrorCode::InvalidState);
        assert!(error.message.contains("R3C4"), "{error:?}");
        assert!(error.message.contains("R3C3"), "{error:?}");
        assert_eq!(state, before);
    }

    #[test]
    fn fill_cells_rejects_spill_sources_atomically() {
        for source_key in [(3, 3), (4, 4)] {
            let mut state = sample_state();
            seed_two_by_two_spill(&mut state);
            let before = state
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet data")
                .clone();

            let error = state
                .fill_cells_with_change(
                    SheetId(3),
                    BTreeSet::from([source_key]),
                    BTreeMap::from([(
                        (1, 1),
                        Some(CellData {
                            value: CellValue::Text("changed".to_string()),
                            formula: None,
                            style_id: None,
                        }),
                    )]),
                )
                .expect_err("spill source should reject the whole fill");

            assert_eq!(error.code, OmErrorCode::InvalidState, "{source_key:?}");
            assert!(
                error
                    .message
                    .contains(&format!("R{}C{}", source_key.0, source_key.1)),
                "{source_key:?}: {error:?}",
            );
            assert_eq!(
                state
                    .worksheet_data_for_sheet(SheetId(3))
                    .expect("worksheet data"),
                &before,
                "{source_key:?}",
            );
        }
    }

    #[test]
    fn fill_cells_preflights_unchanged_spill_destinations_before_updates() {
        for destination_key in [(3, 3), (4, 4)] {
            let mut state = sample_state();
            seed_two_by_two_spill(&mut state);
            let before = state
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet data")
                .clone();
            let unchanged_spill_cell = before
                .cells
                .get(&destination_key)
                .expect("materialized spill cell")
                .clone();

            let error = state
                .fill_cells_with_change(
                    SheetId(3),
                    BTreeSet::from([(1, 1)]),
                    BTreeMap::from([
                        (
                            (1, 2),
                            Some(CellData {
                                value: CellValue::Text("changed".to_string()),
                                formula: None,
                                style_id: None,
                            }),
                        ),
                        (destination_key, Some(unchanged_spill_cell)),
                    ]),
                )
                .expect_err("spill destination should reject the whole fill");

            assert_eq!(error.code, OmErrorCode::InvalidState, "{destination_key:?}");
            assert!(
                error
                    .message
                    .contains(&format!("R{}C{}", destination_key.0, destination_key.1)),
                "{destination_key:?}: {error:?}",
            );
            assert_eq!(
                state
                    .worksheet_data_for_sheet(SheetId(3))
                    .expect("worksheet data"),
                &before,
                "{destination_key:?}",
            );
        }
    }

    #[test]
    fn fill_cells_applies_plain_batch_and_tracks_dirty_cells() {
        let mut state = sample_state();
        let source = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data")
            .cells
            .get(&(1, 1))
            .expect("source cell")
            .clone();

        assert!(
            state
                .fill_cells_with_change(
                    SheetId(3),
                    BTreeSet::from([(1, 1)]),
                    BTreeMap::from([((1, 2), Some(source.clone()))]),
                )
                .expect("fill plain cell")
        );

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data after fill");
        assert_eq!(worksheet.cells.get(&(1, 1)), Some(&source));
        assert_eq!(worksheet.cells.get(&(1, 2)), Some(&source));
        assert!(worksheet.dirty);
        assert!(worksheet.dirty_cells.contains(&(1, 2)));
        state.validate_for_save().expect("valid filled state");
    }

    #[test]
    fn copy_source_validation_rejects_spill_anchor_and_child() {
        for source_key in [(3, 3), (4, 4)] {
            let mut state = sample_state();
            seed_two_by_two_spill(&mut state);
            let before = state
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet data")
                .clone();

            let error = state
                .validate_copy_source_cells(SheetId(3), &BTreeSet::from([source_key]))
                .expect_err("spill source should be rejected");

            assert_eq!(error.code, OmErrorCode::InvalidState, "{source_key:?}");
            assert!(
                error
                    .message
                    .contains(&format!("R{}C{}", source_key.0, source_key.1)),
                "{source_key:?}: {error:?}",
            );
            assert_eq!(
                state
                    .worksheet_data_for_sheet(SheetId(3))
                    .expect("worksheet data"),
                &before,
                "{source_key:?}",
            );
        }
    }

    #[test]
    fn copy_cells_preflights_unchanged_spill_destinations_before_updates() {
        for destination_key in [(3, 3), (4, 4)] {
            let mut state = sample_state();
            seed_two_by_two_spill(&mut state);
            let before = state
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet data")
                .clone();
            let unchanged_spill_cell = before
                .cells
                .get(&destination_key)
                .expect("materialized spill cell")
                .clone();

            let error = state
                .copy_cells_with_change(
                    SheetId(3),
                    BTreeMap::from([
                        (
                            (1, 2),
                            Some(CellData {
                                value: CellValue::Text("changed".to_string()),
                                formula: None,
                                style_id: None,
                            }),
                        ),
                        (destination_key, Some(unchanged_spill_cell)),
                    ]),
                )
                .expect_err("spill destination should reject the whole copy");

            assert_eq!(error.code, OmErrorCode::InvalidState, "{destination_key:?}");
            assert!(
                error
                    .message
                    .contains(&format!("R{}C{}", destination_key.0, destination_key.1)),
                "{destination_key:?}: {error:?}",
            );
            assert_eq!(
                state
                    .worksheet_data_for_sheet(SheetId(3))
                    .expect("worksheet data"),
                &before,
                "{destination_key:?}",
            );
        }
    }

    #[test]
    fn copy_cells_applies_plain_batch_and_tracks_dirty_cells() {
        let mut state = sample_state();
        let source = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data")
            .cells
            .get(&(1, 1))
            .expect("source cell")
            .clone();
        state
            .validate_copy_source_cells(SheetId(3), &BTreeSet::from([(1, 1)]))
            .expect("plain source should be copyable");

        assert!(
            state
                .copy_cells_with_change(
                    SheetId(3),
                    BTreeMap::from([((1, 2), Some(source.clone()))]),
                )
                .expect("copy plain cell")
        );

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data after copy");
        assert_eq!(worksheet.cells.get(&(1, 1)), Some(&source));
        assert_eq!(worksheet.cells.get(&(1, 2)), Some(&source));
        assert!(worksheet.dirty);
        assert!(worksheet.dirty_cells.contains(&(1, 2)));
        state.validate_for_save().expect("valid copied state");
    }

    #[test]
    fn cut_source_validation_rejects_spill_anchor_and_child() {
        for source_key in [(3, 3), (4, 4)] {
            let mut state = sample_state();
            seed_two_by_two_spill(&mut state);
            let before = state
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet data")
                .clone();

            let error = state
                .validate_cut_source_cells(SheetId(3), &BTreeSet::from([source_key]))
                .expect_err("spill source should be rejected");

            assert_eq!(error.code, OmErrorCode::InvalidState, "{source_key:?}");
            assert!(
                error
                    .message
                    .contains(&format!("R{}C{}", source_key.0, source_key.1)),
                "{source_key:?}: {error:?}",
            );
            assert_eq!(
                state
                    .worksheet_data_for_sheet(SheetId(3))
                    .expect("worksheet data"),
                &before,
                "{source_key:?}",
            );
        }
    }

    #[test]
    fn cut_cells_preflights_unchanged_spill_cells_before_updates() {
        for protected_key in [(3, 3), (4, 4)] {
            let mut state = sample_state();
            seed_two_by_two_spill(&mut state);
            let before = state
                .worksheet_data_for_sheet(SheetId(3))
                .expect("worksheet data")
                .clone();
            let unchanged_spill_cell = before
                .cells
                .get(&protected_key)
                .expect("materialized spill cell")
                .clone();

            let error = state
                .cut_cells_with_change(
                    SheetId(3),
                    BTreeMap::from([
                        (
                            (1, 2),
                            Some(CellData {
                                value: CellValue::Text("changed".to_string()),
                                formula: None,
                                style_id: None,
                            }),
                        ),
                        (protected_key, Some(unchanged_spill_cell)),
                    ]),
                )
                .expect_err("spill cell should reject the whole cut");

            assert_eq!(error.code, OmErrorCode::InvalidState, "{protected_key:?}");
            assert!(
                error
                    .message
                    .contains(&format!("R{}C{}", protected_key.0, protected_key.1)),
                "{protected_key:?}: {error:?}",
            );
            assert_eq!(
                state
                    .worksheet_data_for_sheet(SheetId(3))
                    .expect("worksheet data"),
                &before,
                "{protected_key:?}",
            );
        }
    }

    #[test]
    fn cut_cells_applies_plain_batch_and_tracks_dirty_cells() {
        let mut state = sample_state();
        let source = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data")
            .cells
            .get(&(1, 1))
            .expect("source cell")
            .clone();
        state
            .validate_cut_source_cells(SheetId(3), &BTreeSet::from([(1, 1)]))
            .expect("plain source should be movable");

        assert!(
            state
                .cut_cells_with_change(
                    SheetId(3),
                    BTreeMap::from([((1, 1), None), ((1, 2), Some(source.clone()))]),
                )
                .expect("cut plain cell")
        );

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data after cut");
        assert_eq!(worksheet.cells.get(&(1, 1)), None);
        assert_eq!(worksheet.cells.get(&(1, 2)), Some(&source));
        assert!(worksheet.dirty);
        assert!(worksheet.dirty_cells.contains(&(1, 1)));
        assert!(worksheet.dirty_cells.contains(&(1, 2)));
        state.validate_for_save().expect("valid cut state");
    }

    #[test]
    fn clear_range_formats_preserves_blank_spill_child_cell() {
        let mut state = sample_state();
        seed_two_by_two_spill(&mut state);
        state
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data")
            .cells
            .get_mut(&(4, 4))
            .expect("styled spill child")
            .value = CellValue::Blank;

        assert!(
            state
                .clear_range_formats_with_change(&RangeRef::single_cell(
                    WorkbookId(7),
                    SheetId(3),
                    4,
                    4,
                ))
                .expect("clear spill-child format")
        );

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data after clear");
        let child = worksheet
            .cells
            .get(&(4, 4))
            .expect("blank spill child cell remains materialized");
        assert_eq!(child.value, CellValue::Blank);
        assert!(child.formula.is_none());
        assert!(child.style_id.is_none());
        assert_eq!(worksheet.spill_owners.get(&(4, 4)), Some(&(3, 3)));
        assert!(worksheet.dirty);
        assert!(worksheet.dirty_cells.contains(&(4, 4)));
        state.validate_for_save().expect("valid spill topology");
    }

    #[test]
    fn setting_spill_anchor_value_clears_owned_extent() {
        let mut state = sample_state();
        seed_two_by_two_spill(&mut state);

        state
            .set_range_values(
                &RangeRef::single_cell(WorkbookId(7), SheetId(3), 3, 3),
                &OmArray::scalar(OmValue::Number(99.0)),
            )
            .expect("overwrite spill anchor");

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        let anchor = worksheet.cells.get(&(3, 3)).expect("anchor");
        assert_eq!(anchor.value, CellValue::Number(99.0));
        assert!(anchor.formula.is_none());
        assert!(!worksheet.cells.contains_key(&(3, 4)));
        assert!(!worksheet.cells.contains_key(&(4, 3)));
        let styled_child = worksheet.cells.get(&(4, 4)).expect("styled child shell");
        assert_eq!(styled_child.value, CellValue::Blank);
        assert_eq!(styled_child.style_id, Some(StyleId(17)));
        assert!(worksheet.dynamic_array_formulas.is_empty());
        assert!(worksheet.spill_ranges.is_empty());
        assert!(worksheet.spill_owners.is_empty());
    }

    #[test]
    fn clearing_spill_anchor_clears_owned_extent() {
        let mut state = sample_state();
        seed_two_by_two_spill(&mut state);

        state
            .clear_range_contents(&RangeRef::single_cell(WorkbookId(7), SheetId(3), 3, 3))
            .expect("clear spill anchor");

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        assert!(!worksheet.cells.contains_key(&(3, 3)));
        assert!(!worksheet.cells.contains_key(&(3, 4)));
        assert!(!worksheet.cells.contains_key(&(4, 3)));
        let styled_child = worksheet.cells.get(&(4, 4)).expect("styled child shell");
        assert_eq!(styled_child.value, CellValue::Blank);
        assert_eq!(styled_child.style_id, Some(StyleId(17)));
        assert!(worksheet.dynamic_array_formulas.is_empty());
        assert!(worksheet.spill_ranges.is_empty());
        assert!(worksheet.spill_owners.is_empty());
    }

    #[test]
    fn blank_write_preserves_styled_cell_shell() {
        let mut state = sample_state();
        state
            .set_range_values(
                &RangeRef::single_cell(WorkbookId(7), SheetId(3), 2, 2),
                &OmArray::scalar(OmValue::Empty),
            )
            .expect("clear styled cell");

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        let cell = worksheet.cells.get(&(2, 2)).expect("B2");
        assert_eq!(cell.value, CellValue::Blank);
        assert_eq!(cell.style_id, Some(StyleId(9)));
        assert!(worksheet.dirty);
        assert!(worksheet.dirty_cells.contains(&(2, 2)));
    }

    #[test]
    fn clear_range_contents_removes_unstyled_cells_and_preserves_styled_shells() {
        let mut state = sample_state();
        let worksheet = state
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data");
        worksheet.cells.insert(
            (1, 2),
            CellData {
                value: CellValue::Blank,
                formula: Some(FormulaSource {
                    text: "SUM(A1:A2)".to_string(),
                    is_r1c1: false,
                }),
                style_id: None,
            },
        );

        state
            .clear_range_contents(&RangeRef::single_rect(
                WorkbookId(7),
                SheetId(3),
                Rect {
                    row_first: 1,
                    row_last: 2,
                    col_first: 1,
                    col_last: 2,
                },
            ))
            .expect("clear contents");

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        assert!(worksheet.dirty);
        assert_eq!(
            worksheet.dirty_cells,
            BTreeSet::from([(1, 1), (1, 2), (2, 2)])
        );
        assert!(!worksheet.cells.contains_key(&(1, 1)));
        assert!(!worksheet.cells.contains_key(&(1, 2)));
        let styled_cell = worksheet.cells.get(&(2, 2)).expect("B2");
        assert_eq!(styled_cell.value, CellValue::Blank);
        assert!(styled_cell.formula.is_none());
        assert_eq!(styled_cell.style_id, Some(StyleId(9)));
    }

    #[test]
    fn clear_range_contents_clears_each_multi_area_rect() {
        let mut state = sample_state();
        let worksheet = state
            .worksheet_data_for_sheet_mut(SheetId(3))
            .expect("worksheet data");
        worksheet.cells.insert(
            (4, 4),
            CellData {
                value: CellValue::Text("keep".to_string()),
                formula: None,
                style_id: None,
            },
        );
        worksheet.cells.insert(
            (3, 3),
            CellData {
                value: CellValue::Blank,
                formula: Some(FormulaSource {
                    text: "A1+B2".to_string(),
                    is_r1c1: false,
                }),
                style_id: None,
            },
        );

        state
            .clear_range_contents(&RangeRef {
                workbook_id: WorkbookId(7),
                scope: SheetScope::Single(SheetId(3)),
                areas: vec![Rect::single_cell(1, 1), Rect::single_cell(3, 3)],
            })
            .expect("clear multi-area contents");

        let worksheet = state
            .worksheet_data_for_sheet(SheetId(3))
            .expect("worksheet data");
        assert!(worksheet.dirty);
        assert_eq!(worksheet.dirty_cells, BTreeSet::from([(1, 1), (3, 3)]));
        assert!(!worksheet.cells.contains_key(&(1, 1)));
        assert!(!worksheet.cells.contains_key(&(3, 3)));
        assert_eq!(
            worksheet.cells.get(&(2, 2)).expect("B2").value,
            CellValue::Text("hello".to_string())
        );
        assert_eq!(
            worksheet.cells.get(&(4, 4)).expect("D4").value,
            CellValue::Text("keep".to_string())
        );
    }
}
