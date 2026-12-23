//! What a window shows of a workbook and its sheets: the active sheet, the selection, the panes, and
//! the parts of the grid that are visible.
//!
//! Everything here is a place in the window and not content, so it stays where it is when rows and
//! columns come and go, and changing it calculates nothing again.

use crate::{WorkbookState, WorksheetData, WorksheetModel};
use office_common::{ExcelLimits, OmResult, Rect, SheetId, SheetVisibility};

/// What the row of column letters takes of a window, in twentieths of a point.
const COLUMN_HEADINGS: f64 = 300.0;
/// What the column of row numbers takes of a window, in twentieths of a point.
const ROW_HEADINGS: f64 = 390.0;
/// A point has twenty of these.
const POINT: f64 = 20.0;
/// What a pixel takes on a screen with 96 dots per inch, in twentieths of a point.
const PIXEL: f64 = 15.0;
const DEFAULT_ROW_POINTS: f64 = 15.0;
const DEFAULT_COLUMN_PIXELS: f64 = 64.0;
/// The widest digit of the default font, in pixels.
const DIGIT_PIXELS: f64 = 7.0;
/// The space around the characters of a column, in pixels.
const DIGIT_PADDING: f64 = 5.0;

/// How a window shows a sheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum ViewKind {
    #[default]
    Normal,
    PageBreakPreview,
    PageLayout,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum PanePosition {
    #[default]
    TopLeft,
    TopRight,
    BottomLeft,
    BottomRight,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PaneState {
    /// The panes scroll on their own.
    Split,
    /// The panes above and to the left stay in place. They become one again when that ends.
    Frozen,
    /// The panes were split before they were frozen, and are again when that ends.
    FrozenSplit,
}

impl PaneState {
    pub fn is_frozen(self) -> bool {
        self != Self::Split
    }
}

/// Where a window comes apart.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Pane {
    /// The columns to the left of the split and the rows above it where these are frozen, else the
    /// distance from the edge of the window in twentieths of a point, headings included. Zero is
    /// for no split.
    pub across: f64,
    pub down: f64,
    /// The first cell of the pane at the bottom right.
    pub top_left: (u32, u32),
    /// The pane that has the active cell.
    pub active: PanePosition,
    pub state: PaneState,
}

/// What is selected in a pane.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PaneSelection {
    pub pane: PanePosition,
    pub cell: (u32, u32),
    /// The place among the areas of the one with the active cell, counted from zero.
    pub cell_area: u32,
    pub areas: Vec<Rect>,
}

impl PaneSelection {
    pub fn of_cell(pane: PanePosition, cell: (u32, u32)) -> Self {
        Self {
            pane,
            cell,
            cell_area: 0,
            areas: vec![Rect::single_cell(cell.0, cell.1)],
        }
    }
}

/// What a window shows of one sheet.
#[derive(Debug, Clone, PartialEq)]
pub struct SheetView {
    /// Whether the tab of the sheet is selected. The active sheet is, others may be with it.
    pub is_selected: bool,
    pub kind: ViewKind,
    pub shows_gridlines: bool,
    pub shows_headings: bool,
    pub shows_zeros: bool,
    pub shows_formulas: bool,
    pub shows_outline: bool,
    pub is_right_to_left: bool,
    /// In percent, for the way that the sheet is shown now.
    pub zoom: u32,
    /// What the zoom is when the sheet is shown another way.
    pub normal_zoom: Option<u32>,
    pub preview_zoom: Option<u32>,
    pub layout_zoom: Option<u32>,
    /// The first cell that the window shows, of the pane at the top left where it is split.
    pub top_left: (u32, u32),
    pub pane: Option<Pane>,
    pub selections: Vec<PaneSelection>,
}

impl Default for SheetView {
    fn default() -> Self {
        Self {
            is_selected: false,
            kind: ViewKind::Normal,
            shows_gridlines: true,
            shows_headings: true,
            shows_zeros: true,
            shows_formulas: false,
            shows_outline: true,
            is_right_to_left: false,
            zoom: 100,
            normal_zoom: None,
            preview_zoom: None,
            layout_zoom: None,
            top_left: (1, 1),
            pane: None,
            selections: Vec::new(),
        }
    }
}

impl SheetView {
    pub fn is_frozen(&self) -> bool {
        self.pane.is_some_and(|pane| pane.state.is_frozen())
    }

    fn active_pane(&self) -> PanePosition {
        self.pane.map_or(PanePosition::TopLeft, |pane| pane.active)
    }

    /// The active cell and the selected areas.
    pub fn selection(&self) -> ((u32, u32), Vec<Rect>) {
        let active = self.active_pane();
        let selection = self
            .selections
            .iter()
            .find(|selection| selection.pane == active);
        match selection {
            Some(selection) => (selection.cell, selection.areas.clone()),
            None => ((1, 1), vec![Rect::single_cell(1, 1)]),
        }
    }

    /// Selects areas in the active pane. The active cell is the first one of the first area.
    pub fn select(&mut self, areas: Vec<Rect>) {
        let Some(first) = areas.first() else {
            return;
        };
        let pane = self.active_pane();
        let new = PaneSelection {
            pane,
            cell: (first.row_first, first.col_first),
            cell_area: 0,
            areas,
        };
        match self
            .selections
            .iter_mut()
            .find(|selection| selection.pane == pane)
        {
            Some(selection) => *selection = new,
            // A pane without a selection has A1 selected.
            None if new == PaneSelection::of_cell(pane, (1, 1)) => {}
            None => self.selections.push(new),
        }
    }

    /// The zoom that the sheet has when it is shown another way.
    fn stored_zoom(&mut self, kind: ViewKind) -> &mut Option<u32> {
        match kind {
            ViewKind::Normal => &mut self.normal_zoom,
            ViewKind::PageBreakPreview => &mut self.preview_zoom,
            ViewKind::PageLayout => &mut self.layout_zoom,
        }
    }

    pub fn set_zoom(&mut self, zoom: u32) {
        if self.zoom == zoom {
            return;
        }
        self.zoom = zoom;
        *self.stored_zoom(self.kind) = Some(zoom);
    }

    /// Shows the sheet another way, with the zoom that it had there last.
    pub fn show_as(&mut self, kind: ViewKind) {
        if self.kind == kind {
            return;
        }
        *self.stored_zoom(self.kind) = Some(self.zoom);
        self.kind = kind;
        let fresh = if kind == ViewKind::PageBreakPreview {
            60
        } else {
            100
        };
        self.zoom = self
            .stored_zoom(kind)
            .filter(|zoom| *zoom > 0)
            .unwrap_or(fresh);
    }

    /// The row and the column that the window is scrolled to. Frozen rows and columns do not count.
    pub fn scroll_position(&self) -> (u32, u32) {
        match self.pane {
            Some(pane) if pane.state.is_frozen() => pane.top_left,
            _ => self.top_left,
        }
    }

    /// Scrolls to a row or a column, but not into what is frozen.
    pub fn scroll_to(&mut self, row: Option<u32>, column: Option<u32>) {
        let is_frozen = self.is_frozen();
        let place = |target: Option<u32>, split: f64, edge: &mut u32, first: &mut u32| {
            let Some(target) = target else {
                return;
            };
            if split == 0.0 {
                // Both panes scroll along this axis.
                (*edge, *first) = (target, target);
            } else if is_frozen {
                *first = target.max(edge.saturating_add(split as u32));
            } else {
                *edge = target;
            }
        };
        let (top, left) = (&mut self.top_left.0, &mut self.top_left.1);
        let mut whole = (1, 1);
        let (down, across, first) = match &mut self.pane {
            Some(pane) => (pane.down, pane.across, &mut pane.top_left),
            None => (0.0, 0.0, &mut whole),
        };
        place(row, down, top, &mut first.0);
        place(column, across, left, &mut first.1);
    }

    /// Splits the window another way. The active pane keeps the selection, and the others keep theirs
    /// or select their first cell.
    fn set_pane(&mut self, pane: Option<Pane>) {
        let old_active = self.active_pane();
        let (cell, areas) = self.selection();
        let old = std::mem::take(&mut self.selections);
        self.pane = pane;
        let active = self.active_pane();
        let current = PaneSelection {
            pane: active,
            cell,
            cell_area: old
                .iter()
                .find(|selection| selection.pane == old_active)
                .map_or(0, |selection| selection.cell_area),
            areas,
        };
        if active == PanePosition::TopLeft && current != PaneSelection::of_cell(active, (1, 1)) {
            self.selections.push(current.clone());
        }
        let Some(pane) = pane else {
            return;
        };
        let (top, left) = self.top_left;
        let (bottom, right) = pane.top_left;
        let panes = match (pane.across > 0.0, pane.down > 0.0) {
            (true, true) => vec![
                (PanePosition::TopRight, (top, right)),
                (PanePosition::BottomLeft, (bottom, left)),
                (PanePosition::BottomRight, (bottom, right)),
            ],
            (true, false) => vec![(PanePosition::TopRight, (top, right))],
            _ => vec![(PanePosition::BottomLeft, (bottom, left))],
        };
        for (position, first) in panes {
            let kept = old.iter().find(|selection| selection.pane == position);
            self.selections.push(match kept {
                _ if position == active => current.clone(),
                Some(kept) => kept.clone(),
                None => PaneSelection::of_cell(position, first),
            });
        }
    }
}

/// What a window shows of a workbook.
#[derive(Debug, Clone, PartialEq)]
pub struct WorkbookWindow {
    /// The sheet in front, or nothing where the file names none that there is.
    pub active_sheet: Option<SheetId>,
    /// The first sheet whose tab shows.
    pub first_sheet: Option<SheetId>,
    /// The part of the window that the tabs take, in thousandths.
    pub tab_ratio: u32,
    pub shows_tabs: bool,
    pub shows_horizontal_scroll_bar: bool,
    pub shows_vertical_scroll_bar: bool,
}

impl Default for WorkbookWindow {
    fn default() -> Self {
        Self {
            active_sheet: None,
            first_sheet: None,
            tab_ratio: 600,
            shows_tabs: true,
            shows_horizontal_scroll_bar: true,
            shows_vertical_scroll_bar: true,
        }
    }
}

/// The line, counted from `first`, before which the sizes add up to what is nearest to a distance.
fn nearest_edge(first: u32, last: u32, distance: f64, size: impl Fn(u32) -> f64) -> u32 {
    let mut edge = 0.0;
    for line in first..=last {
        let next = edge + size(line);
        if next >= distance {
            return if next - distance < distance - edge {
                line + 1
            } else {
                line
            };
        }
        edge = next;
    }
    last
}

impl WorksheetData {
    pub fn view(&self) -> &SheetView {
        &self.structural_owners.view
    }

    /// Changes what the window shows of the sheet.
    pub fn change_view(&mut self, change: impl FnOnce(&mut SheetView)) -> bool {
        let mut view = self.structural_owners.view.clone();
        change(&mut view);
        if view == self.structural_owners.view {
            return false;
        }
        self.structural_owners.view = view;
        self.layout_changes.view = true;
        true
    }

    /// What rows take on the screen, in points.
    pub fn row_points(&self, row: u32) -> f64 {
        let layout = self.row_layout(row);
        if layout.hidden {
            0.0
        } else {
            layout.height.unwrap_or(DEFAULT_ROW_POINTS)
        }
    }

    /// What columns take on the screen, in points.
    pub fn column_points(&self, column: u32) -> f64 {
        let layout = self.column_layout(column);
        if layout.hidden {
            return 0.0;
        }
        let characters = self.structural_owners.sheet_format.base_column_characters;
        let pixels = match (layout.width, characters) {
            (Some(width), _) => (width * DIGIT_PIXELS).round(),
            // Widths that follow from the characters come in steps of eight pixels.
            (None, Some(characters)) => {
                ((characters * DIGIT_PIXELS + DIGIT_PADDING) / 8.0).ceil() * 8.0
            }
            (None, None) => DEFAULT_COLUMN_PIXELS,
        };
        pixels * PIXEL / POINT
    }

    /// The rows above the split of the window and the columns to its left.
    pub fn split(&self) -> (u32, u32) {
        let view = self.view();
        let Some(pane) = view.pane else {
            return (0, 0);
        };
        if pane.state.is_frozen() {
            return (pane.down as u32, pane.across as u32);
        }
        let headings = f64::from(u8::from(view.shows_headings));
        let count =
            |distance: f64, heading: f64, first: u32, last: u32, points: &dyn Fn(u32) -> f64| {
                if distance == 0.0 {
                    return 0;
                }
                let distance = distance - heading * headings;
                nearest_edge(first, last, distance, |line| points(line) * POINT) - first
            };
        let (top, left) = view.top_left;
        (
            count(
                pane.down,
                COLUMN_HEADINGS,
                top,
                ExcelLimits::MAX_ROW_INDEX,
                &|row| self.row_points(row),
            ),
            count(
                pane.across,
                ROW_HEADINGS,
                left,
                ExcelLimits::MAX_COLUMN_INDEX,
                &|column| self.column_points(column),
            ),
        )
    }

    /// Puts the split after a number of rows and columns. Panes that are frozen stay so.
    pub fn set_split(&mut self, rows: u32, columns: u32) -> bool {
        // A split inside of a row or a column stays there.
        if (rows, columns) == self.split() {
            return false;
        }
        let state = self.view().pane.map_or(PaneState::Split, |pane| pane.state);
        self.set_panes(rows, columns, state)
    }

    /// Freezes the rows and columns before a split, or lets go of them.
    pub fn freeze(&mut self, is_frozen: bool) -> bool {
        let Some(pane) = self.view().pane else {
            return false;
        };
        let (rows, columns) = self.split();
        match (pane.state, is_frozen) {
            (PaneState::Split, true) => self.set_panes(rows, columns, PaneState::FrozenSplit),
            (PaneState::FrozenSplit, false) => self.set_panes(rows, columns, PaneState::Split),
            (PaneState::Frozen, false) => self.set_panes(0, 0, PaneState::Split),
            _ => false,
        }
    }

    pub fn set_panes(&mut self, rows: u32, columns: u32, state: PaneState) -> bool {
        if (rows, columns) == (0, 0) && self.view().pane.is_none() {
            return false;
        }
        let (top, left) = self.view().top_left;
        let headings = f64::from(u8::from(self.view().shows_headings));
        let distance = |count: u32, heading: f64, size: &dyn Fn(u32) -> f64| {
            if state.is_frozen() || count == 0 {
                f64::from(count)
            } else {
                heading * headings + (0..count).map(size).sum::<f64>() * POINT
            }
        };
        let down = distance(rows, COLUMN_HEADINGS, &|row| self.row_points(top + row));
        let across = distance(columns, ROW_HEADINGS, &|column| {
            self.column_points(left + column)
        });
        self.change_view(|view| {
            if rows == 0 && columns == 0 {
                view.set_pane(None);
                return;
            }
            // Panes that were there keep what they are scrolled to.
            let old = view.pane;
            let scrolled = old.map_or((1, 1), |pane| pane.top_left);
            let first = |edge: u32, count: u32, scrolled: u32, last: u32| {
                if count > 0 {
                    edge.saturating_add(count).min(last).max(scrolled)
                } else {
                    edge
                }
            };
            view.set_pane(Some(Pane {
                across,
                down,
                top_left: (
                    first(top, rows, scrolled.0, ExcelLimits::MAX_ROW_INDEX),
                    first(left, columns, scrolled.1, ExcelLimits::MAX_COLUMN_INDEX),
                ),
                active: match (state.is_frozen(), rows > 0, columns > 0) {
                    (false, ..) => old
                        .filter(|old| (old.down > 0.0, old.across > 0.0) == (rows > 0, columns > 0))
                        .map_or(PanePosition::TopLeft, |old| old.active),
                    (true, true, true) => PanePosition::BottomRight,
                    (true, true, false) => PanePosition::BottomLeft,
                    _ => PanePosition::TopRight,
                },
                state,
            }));
        })
    }
}

impl WorkbookState {
    /// The sheet in front: the one that the workbook names, or the first that is visible.
    pub fn active_sheet(&self) -> Option<SheetId> {
        let is_visible = |id: &SheetId| {
            self.worksheets()
                .iter()
                .any(|sheet| sheet.id == *id && sheet.visibility == SheetVisibility::Visible)
        };
        self.window.active_sheet.filter(is_visible).or_else(|| {
            self.worksheets()
                .iter()
                .find(|sheet| sheet.visibility == SheetVisibility::Visible)
                .map(|sheet| sheet.id)
        })
    }

    /// The sheets that are selected together, in the order of the workbook. The one in front is.
    pub fn selected_sheets(&self) -> Vec<SheetId> {
        let active = self.active_sheet();
        let is_selected = |id: &SheetId| {
            let data = self.worksheet_data().get(id);
            Some(*id) == active || data.is_some_and(|data| data.view().is_selected)
        };
        let sheets = self.worksheets().iter();
        let sheets = sheets.filter(|sheet| sheet.visibility == SheetVisibility::Visible);
        sheets.map(|sheet| sheet.id).filter(is_selected).collect()
    }

    /// Selects sheets together. The first comes to the front, or where they join those that are
    /// selected, the one that is there stays.
    pub fn select_sheets(&mut self, sheets: &[SheetId], replaces: bool) -> OmResult<()> {
        let mut selected = sheets.to_vec();
        let mut front = sheets.first().copied();
        if !replaces {
            selected.extend(self.selected_sheets());
            front = self.active_sheet().or(front);
        }
        let stays_in_front = front == self.active_sheet();
        if !stays_in_front {
            self.window.active_sheet = front;
        }
        for id in self.worksheet_data().keys().copied().collect::<Vec<_>>() {
            let is_selected = selected.contains(&id);
            // A file need not say that the only sheet which is selected is.
            if is_selected == self.worksheet_data_for_sheet(id)?.view().is_selected
                || (is_selected && stays_in_front && selected.len() == 1)
            {
                continue;
            }
            self.worksheet_data_for_sheet_mut(id)?
                .change_view(|view| view.is_selected = is_selected);
        }
        Ok(())
    }

    /// Brings a sheet to the front. Other sheets that were selected with the last one still are if
    /// this one was too.
    pub fn activate_sheet(&mut self, sheet_id: SheetId) -> OmResult<bool> {
        self.worksheet_data_for_sheet(sheet_id)?;
        let is_active = match self.window.active_sheet {
            Some(active) => active == sheet_id,
            // A file that names no active sheet needs none for its first one.
            None => {
                self.active_sheet() == Some(sheet_id)
                    && self
                        .worksheet_data()
                        .iter()
                        .all(|(id, sheet)| *id == sheet_id || !sheet.view().is_selected)
            }
        };
        if is_active {
            return Ok(false);
        }
        self.window.active_sheet = Some(sheet_id);
        if self.worksheet_data_for_sheet(sheet_id)?.view().is_selected {
            return Ok(true);
        }
        for id in self.worksheet_data().keys().copied().collect::<Vec<_>>() {
            self.worksheet_data_for_sheet_mut(id)?
                .change_view(|view| view.is_selected = id == sheet_id);
        }
        Ok(true)
    }

    /// Keeps the sheet in front that is, before others come to other places. A workbook that names
    /// none has its first one there.
    pub(crate) fn name_active_sheet(&mut self) {
        self.window.active_sheet = self.active_sheet();
    }

    /// Brings another sheet to the front where the one that was is deleted or hidden: the next one
    /// that is visible, or the last where none comes after it. `place` is where the sheet was.
    pub(crate) fn leave_sheet(&mut self, sheet_id: SheetId, place: usize) -> OmResult<()> {
        if self.window.first_sheet == Some(sheet_id) {
            self.window.first_sheet = None;
        }
        if self.window.active_sheet != Some(sheet_id) {
            return Ok(());
        }
        let is_visible = |sheet: &&WorksheetModel| {
            sheet.id != sheet_id && sheet.visibility == SheetVisibility::Visible
        };
        let sheets = self.worksheets();
        let next = sheets[place.min(sheets.len())..]
            .iter()
            .find(is_visible)
            .or_else(|| sheets.iter().rfind(is_visible))
            .map(|sheet| sheet.id);
        match next {
            Some(next) => self.activate_sheet(next).map(drop),
            None => Ok(()),
        }
    }
}
