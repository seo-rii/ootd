//! The lines around and between the cells of a range.
//!
//! Two cells share the line between them, and a file may state it in either of them. Reading
//! takes the first that states one. Writing states a line inside the range in both cells, and a
//! line at the edge of the range in the range alone.

use super::super::super::{EXCEL_MAX_COLUMN_INDEX, EXCEL_MAX_ROW_INDEX, ExcelRuntime};
use super::{Areas, RuntimeWorkbook, values};
use excel_model::WorksheetData;
use excel_xlsx::{BorderLine, CellBorders, CellFormat, StyleRequest};
use office_common::{OmError, OmResult, Rect, SheetId, StyleId, WorkbookHandle};
use std::collections::BTreeMap;

/// The most pairs of cells that are compared one by one.
const MAX_COMPARED_CELLS: u64 = 1 << 21;

/// `XlBordersIndex`, and the older constants for the sides of each cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum BorderPlace {
    Left,
    Right,
    Top,
    Bottom,
    DiagonalDown,
    DiagonalUp,
    EdgeLeft,
    EdgeTop,
    EdgeBottom,
    EdgeRight,
    InsideVertical,
    InsideHorizontal,
}

impl BorderPlace {
    pub(super) fn from_index(index: i32) -> Option<Self> {
        Some(match index {
            1 | -4131 => Self::Left,
            2 | -4152 => Self::Right,
            3 | -4160 => Self::Top,
            4 | -4107 => Self::Bottom,
            5 => Self::DiagonalDown,
            6 => Self::DiagonalUp,
            7 => Self::EdgeLeft,
            8 => Self::EdgeTop,
            9 => Self::EdgeBottom,
            10 => Self::EdgeRight,
            11 => Self::InsideVertical,
            12 => Self::InsideHorizontal,
            _ => return None,
        })
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Side {
    Left,
    Right,
    Top,
    Bottom,
    DiagonalDown,
    DiagonalUp,
}

fn line(borders: &CellBorders, side: Side) -> Option<&BorderLine> {
    match side {
        Side::Left => borders.left.as_ref(),
        Side::Right => borders.right.as_ref(),
        Side::Top => borders.top.as_ref(),
        Side::Bottom => borders.bottom.as_ref(),
        Side::DiagonalDown => borders.diagonal.as_ref().filter(|_| borders.diagonal_down),
        Side::DiagonalUp => borders.diagonal.as_ref().filter(|_| borders.diagonal_up),
    }
}

fn set_line(borders: &mut CellBorders, side: Side, line: Option<BorderLine>) {
    match side {
        Side::Left => borders.left = line,
        Side::Right => borders.right = line,
        Side::Top => borders.top = line,
        Side::Bottom => borders.bottom = line,
        Side::DiagonalDown | Side::DiagonalUp => {
            let flag = if side == Side::DiagonalDown {
                &mut borders.diagonal_down
            } else {
                &mut borders.diagonal_up
            };
            *flag = line.is_some();
            // The two diagonals of a cell are one line in the file.
            if line.is_some() || !(borders.diagonal_down || borders.diagonal_up) {
                borders.diagonal = line;
            }
        }
    }
}

/// Cells with one of their sides, and the same lines as sides of the cells beyond them.
#[derive(Debug, Clone, Copy)]
struct Strip {
    rect: Rect,
    side: Side,
    beyond: Option<(Rect, Side)>,
    is_inside: bool,
}

fn moved(rect: Rect, rows: i64, columns: i64) -> Option<Rect> {
    let move_by = |value: u32, by: i64, last: u32| {
        u32::try_from(i64::from(value) + by)
            .ok()
            .filter(|value| (1..=last).contains(value))
    };
    Some(Rect {
        row_first: move_by(rect.row_first, rows, EXCEL_MAX_ROW_INDEX)?,
        row_last: move_by(rect.row_last, rows, EXCEL_MAX_ROW_INDEX)?,
        col_first: move_by(rect.col_first, columns, EXCEL_MAX_COLUMN_INDEX)?,
        col_last: move_by(rect.col_last, columns, EXCEL_MAX_COLUMN_INDEX)?,
    })
}

/// The lines of an area at a place, or all but the diagonals.
fn strips(rect: Rect, place: Option<BorderPlace>) -> Vec<Strip> {
    use BorderPlace as Place;
    let places: &[Place] = match place {
        None => &[
            Place::EdgeLeft,
            Place::EdgeTop,
            Place::EdgeBottom,
            Place::EdgeRight,
            Place::InsideVertical,
            Place::InsideHorizontal,
        ],
        Some(Place::Left) => &[Place::EdgeLeft, Place::InsideVertical],
        Some(Place::Right) => &[Place::EdgeRight, Place::InsideVertical],
        Some(Place::Top) => &[Place::EdgeTop, Place::InsideHorizontal],
        Some(Place::Bottom) => &[Place::EdgeBottom, Place::InsideHorizontal],
        Some(ref place) => std::slice::from_ref(place),
    };
    let edge = |rect, side, (rows, columns), beyond| Strip {
        rect,
        side,
        beyond: moved(rect, rows, columns).map(|rect| (rect, beyond)),
        is_inside: false,
    };
    let mut strips = Vec::new();
    for place in places {
        strips.push(match place {
            Place::DiagonalDown | Place::DiagonalUp => Strip {
                rect,
                side: if *place == Place::DiagonalDown {
                    Side::DiagonalDown
                } else {
                    Side::DiagonalUp
                },
                beyond: None,
                is_inside: false,
            },
            Place::EdgeLeft | Place::Left => {
                let col_last = rect.col_first;
                edge(Rect { col_last, ..rect }, Side::Left, (0, -1), Side::Right)
            }
            Place::EdgeRight | Place::Right => {
                let col_first = rect.col_last;
                edge(Rect { col_first, ..rect }, Side::Right, (0, 1), Side::Left)
            }
            Place::EdgeTop | Place::Top => {
                let row_last = rect.row_first;
                edge(Rect { row_last, ..rect }, Side::Top, (-1, 0), Side::Bottom)
            }
            Place::EdgeBottom | Place::Bottom => {
                let row_first = rect.row_last;
                edge(Rect { row_first, ..rect }, Side::Bottom, (1, 0), Side::Top)
            }
            Place::InsideVertical if rect.width() > 1 => {
                let col_last = rect.col_last - 1;
                let inner = Rect { col_last, ..rect };
                Strip {
                    is_inside: true,
                    ..edge(inner, Side::Right, (0, 1), Side::Left)
                }
            }
            Place::InsideHorizontal if rect.height() > 1 => {
                let row_last = rect.row_last - 1;
                let inner = Rect { row_last, ..rect };
                Strip {
                    is_inside: true,
                    ..edge(inner, Side::Bottom, (1, 0), Side::Top)
                }
            }
            // One cell has nothing between its cells.
            Place::InsideVertical | Place::InsideHorizontal => continue,
        });
    }
    strips
}

/// The lines that each style states on one side.
struct Lines<'a> {
    runtime: &'a RuntimeWorkbook,
    side: Side,
    known: BTreeMap<StyleId, Option<BorderLine>>,
}

impl<'a> Lines<'a> {
    fn new(
        runtime: &'a RuntimeWorkbook,
        worksheet: &WorksheetData,
        rect: Rect,
        side: Side,
    ) -> Self {
        let mut lines = Self {
            runtime,
            side,
            known: BTreeMap::new(),
        };
        for style in worksheet.styles_in(rect) {
            lines.of(style);
        }
        lines
    }

    fn of(&mut self, style: StyleId) -> Option<&BorderLine> {
        self.known
            .entry(style)
            .or_insert_with(|| {
                let format = self.runtime.loaded.cell_format(style);
                line(&format.borders, self.side).cloned()
            })
            .as_ref()
    }

    fn has_line(&self) -> bool {
        self.known.values().any(Option::is_some)
    }

    fn has_gap(&self) -> bool {
        self.known.values().any(Option::is_none)
    }

    fn all(self) -> Vec<Option<BorderLine>> {
        self.known.into_values().collect()
    }
}

/// Calls `see` with what each cell of a rectangle and the cell beyond it state.
fn compare(
    worksheet: &WorksheetData,
    (rect, lines): (Rect, &mut Lines<'_>),
    (beyond, beyond_lines): (Rect, &mut Lines<'_>),
    mut see: impl FnMut((u32, u32), Option<&BorderLine>, Option<&BorderLine>),
) -> OmResult<()> {
    if rect.checked_cell_count()? > MAX_COMPARED_CELLS {
        return Err(OmError::unsupported(
            "only some of the cells of this large range state the lines between them",
        ));
    }
    for row in rect.row_first..=rect.row_last {
        for col in rect.col_first..=rect.col_last {
            let other = (
                row - rect.row_first + beyond.row_first,
                col - rect.col_first + beyond.col_first,
            );
            see(
                (row, col),
                lines.of(worksheet.effective_style((row, col))),
                beyond_lines.of(worksheet.effective_style(other)),
            );
        }
    }
    Ok(())
}

impl RuntimeWorkbook {
    /// The different lines of some areas at a place.
    pub(super) fn lines_in(
        &self,
        areas: &Areas,
        place: Option<BorderPlace>,
    ) -> OmResult<Vec<Option<BorderLine>>> {
        let mut found = Vec::new();
        for (sheet_id, rect) in areas {
            let worksheet = self.worksheet(*sheet_id)?;
            for strip in strips(*rect, place) {
                let mut lines = Lines::new(self, worksheet, strip.rect, strip.side);
                let beyond = strip
                    .beyond
                    .map(|(rect, side)| (rect, Lines::new(self, worksheet, rect, side)))
                    .filter(|(_, beyond)| lines.has_gap() && beyond.has_line());
                let mut add = |line: Option<&BorderLine>| {
                    if !found.iter().any(|known: &Option<_>| known.as_ref() == line) {
                        found.push(line.cloned());
                    }
                };
                match beyond {
                    None => lines.all().iter().for_each(|line| add(line.as_ref())),
                    Some((_, beyond)) if !lines.has_line() => {
                        beyond.all().iter().for_each(|line| add(line.as_ref()));
                    }
                    Some((rect, mut beyond)) => compare(
                        worksheet,
                        (strip.rect, &mut lines),
                        (rect, &mut beyond),
                        |_, own, other| add(own.or(other)),
                    )?,
                }
            }
        }
        // A place between cells that one cell does not have.
        if found.is_empty() {
            found.push(None);
        }
        Ok(found)
    }

    /// The runs of cells that leave a line to the cells beyond them, each with that line.
    fn lines_beyond(
        &self,
        sheet_id: SheetId,
        (rect, side): (Rect, Side),
        (beyond, beyond_side): (Rect, Side),
    ) -> OmResult<Vec<(Rect, BorderLine)>> {
        let worksheet = self.worksheet(sheet_id)?;
        let mut lines = Lines::new(self, worksheet, rect, side);
        let mut beyond_lines = Lines::new(self, worksheet, beyond, beyond_side);
        let mut runs = Vec::<(Rect, BorderLine)>::new();
        if !lines.has_gap() || !beyond_lines.has_line() {
            return Ok(runs);
        }
        compare(
            worksheet,
            (rect, &mut lines),
            (beyond, &mut beyond_lines),
            |(row, col), own, other| {
                let (None, Some(line)) = (own, other) else {
                    return;
                };
                if let Some((run, known)) = runs.last_mut()
                    && known == line
                {
                    if run.row_last == row && run.col_last + 1 == col && run.height() == 1 {
                        run.col_last = col;
                        return;
                    }
                    if run.col_first == col && run.width() == 1 && run.row_last + 1 == row {
                        run.row_last = row;
                        return;
                    }
                }
                runs.push((Rect::single_cell(row, col), line.clone()));
            },
        )?;
        Ok(runs)
    }
}

type SideChange<'a> = &'a dyn Fn(Option<&BorderLine>) -> Option<BorderLine>;

/// Parts of a sheet, each with the changes of its cells' sides.
type SideChanges<'a> = Vec<(Rect, Vec<(Side, SideChange<'a>)>)>;

/// A side of the cells of a rectangle, and whether its line changes or goes.
#[derive(Debug, Clone, Copy)]
struct SideEdit {
    rect: Rect,
    side: Side,
    clears: bool,
}

fn has_whole_rows(rect: Rect) -> bool {
    rect.col_first == 1 && rect.col_last == EXCEL_MAX_COLUMN_INDEX
}

fn has_whole_columns(rect: Rect) -> bool {
    rect.row_first == 1 && rect.row_last == EXCEL_MAX_ROW_INDEX
}

/// What a change of some lines of an area does to which cells.
fn side_edits(area: Rect, strips: &[Strip]) -> Vec<SideEdit> {
    let mut edits = Vec::new();
    for strip in strips {
        // Whole rows and columns keep one format. That also draws the line at the end of the
        // sheet, where it cannot be seen.
        let is_whole = strip.is_inside
            && if strip.side == Side::Right {
                has_whole_rows(area)
            } else {
                has_whole_columns(area)
            };
        let extended = |rect| if is_whole { area } else { rect };
        edits.push(SideEdit {
            rect: extended(strip.rect),
            side: strip.side,
            clears: false,
        });
        edits.extend(strip.beyond.map(|(rect, side)| SideEdit {
            rect: extended(rect),
            side,
            clears: !strip.is_inside,
        }));
    }
    edits
}

/// Splits overlapping rectangles into as few parts as their edges allow whose cells all have the
/// same edits.
fn split(edits: &[SideEdit]) -> Vec<(Rect, Vec<(Side, bool)>)> {
    let bounds = |ends: fn(&Rect) -> (u32, u32)| {
        let mut bounds = edits
            .iter()
            .flat_map(|edit| {
                let (first, last) = ends(&edit.rect);
                [first, last + 1]
            })
            .collect::<Vec<_>>();
        bounds.sort_unstable();
        bounds.dedup();
        bounds
    };
    let sides_of = |row: u32, column: u32| {
        [
            Side::Left,
            Side::Right,
            Side::Top,
            Side::Bottom,
            Side::DiagonalDown,
            Side::DiagonalUp,
        ]
        .into_iter()
        .filter_map(|side| {
            edits
                .iter()
                .find(|edit| {
                    edit.side == side
                        && (edit.rect.row_first..=edit.rect.row_last).contains(&row)
                        && (edit.rect.col_first..=edit.rect.col_last).contains(&column)
                })
                .map(|edit| (side, edit.clears))
        })
        .collect::<Vec<_>>()
    };
    let mut rows = bounds(|rect| (rect.row_first, rect.row_last));
    let mut columns = bounds(|rect| (rect.col_first, rect.col_last));
    // A bound that nothing changes at is none.
    let (known_rows, known_columns) = (rows.clone(), columns.clone());
    let mut previous = None;
    rows.retain(|row| {
        let sides = known_columns
            .iter()
            .map(|column| sides_of(*row, *column))
            .collect::<Vec<_>>();
        let differs = previous.as_ref() != Some(&sides);
        previous = Some(sides);
        differs
    });
    let mut previous = None;
    columns.retain(|column| {
        let sides = known_rows
            .iter()
            .map(|row| sides_of(*row, *column))
            .collect::<Vec<_>>();
        let differs = previous.as_ref() != Some(&sides);
        previous = Some(sides);
        differs
    });
    let mut parts = Vec::new();
    for rows in rows.windows(2) {
        for columns in columns.windows(2) {
            let sides = sides_of(rows[0], columns[0]);
            if !sides.is_empty() {
                let part = Rect {
                    row_first: rows[0],
                    row_last: rows[1] - 1,
                    col_first: columns[0],
                    col_last: columns[1] - 1,
                };
                parts.push((part, sides));
            }
        }
    }
    parts
}

impl ExcelRuntime {
    /// Changes the lines of some areas at a place. `keeps_line` says that the new line depends on
    /// the one that is there, which the cell beyond may be the one to state.
    pub(super) fn change_borders(
        &mut self,
        workbook: WorkbookHandle,
        areas: &Areas,
        place: Option<BorderPlace>,
        change: SideChange<'_>,
        keeps_line: bool,
    ) -> OmResult<()> {
        let mut changed = false;
        for (sheet_id, rect) in areas {
            let strips = strips(*rect, place);
            if keeps_line {
                changed |= self.take_lines_beyond(workbook, *sheet_id, &strips)?;
            }
            let parts = split(&side_edits(*rect, &strips))
                .into_iter()
                .map(|(part, sides)| {
                    let change_of = |clears| {
                        if clears {
                            &|_: Option<&_>| None
                        } else {
                            change
                        }
                    };
                    let changes = sides
                        .into_iter()
                        .map(|(side, clears)| (side, change_of(clears)))
                        .collect();
                    (part, changes)
                })
                .collect();
            changed |= self.change_sides(workbook, *sheet_id, &parts)?;
        }
        self.finish_format_change(workbook, changed)
    }

    /// Lets cells state the lines that so far only the cells beyond them state.
    fn take_lines_beyond(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        strips: &[Strip],
    ) -> OmResult<bool> {
        let mut changed = false;
        for strip in strips {
            let Some(beyond) = strip.beyond else {
                continue;
            };
            let own = (strip.rect, strip.side);
            let pairs = [(own, beyond), (beyond, own)];
            // A cell outside the range is about to lose the line.
            for (cells, beyond) in &pairs[..if strip.is_inside { 2 } else { 1 }] {
                let runs = self
                    .editable_workbook(workbook)?
                    .lines_beyond(sheet_id, *cells, *beyond)?;
                let takes = runs
                    .into_iter()
                    .map(|(rect, line)| (rect, move |_: Option<&BorderLine>| Some(line.clone())))
                    .collect::<Vec<_>>();
                let changes = takes
                    .iter()
                    .map(|(rect, take)| (*rect, vec![(cells.1, take as SideChange<'_>)]))
                    .collect();
                changed |= self.change_sides(workbook, sheet_id, &changes)?;
            }
        }
        Ok(changed)
    }

    fn change_sides(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        parts: &SideChanges<'_>,
    ) -> OmResult<bool> {
        let runtime = self.editable_workbook(workbook)?;
        let worksheet = runtime.worksheet(sheet_id)?;
        let mut requests = Vec::new();
        for (rect, changes) in parts {
            worksheet.ensure_restyle_fits(*rect)?;
            let change: values::ChangeRef<'_> = Box::new(move |format: &mut CellFormat| {
                for (side, change) in changes {
                    let new = change(line(&format.borders, *side));
                    set_line(&mut format.borders, *side, new);
                }
            });
            requests.push((*rect, worksheet.styles_in(*rect), change));
        }
        let style_requests = requests
            .iter()
            .map(|(_, styles, change)| StyleRequest {
                styles: styles.clone(),
                change: &**change,
            })
            .collect::<Vec<_>>();
        if style_requests.is_empty() {
            return Ok(false);
        }
        let new_styles = runtime.loaded.derive_styles(&style_requests)?;
        let worksheet = runtime
            .loaded
            .state
            .worksheet_data_for_sheet_mut(sheet_id)?;
        let mut changed = false;
        for ((rect, _, _), new_styles) in requests.iter().zip(&new_styles) {
            changed |= worksheet.restyle(*rect, new_styles)?;
        }
        Ok(changed)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn parts(rect: Rect, place: Option<BorderPlace>) -> Vec<(Rect, usize)> {
        split(&side_edits(rect, &strips(rect, place)))
            .into_iter()
            .map(|(part, sides)| (part, sides.len()))
            .collect()
    }

    fn rect(row_first: u32, row_last: u32, col_first: u32, col_last: u32) -> Rect {
        Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        }
    }

    #[test]
    fn a_grid_is_one_part_and_the_cells_around_it() {
        assert_eq!(
            parts(rect(2, 4, 2, 3), None),
            [
                (rect(1, 1, 2, 3), 1),
                (rect(2, 4, 1, 1), 1),
                (rect(2, 4, 2, 3), 4),
                (rect(2, 4, 4, 4), 1),
                (rect(5, 5, 2, 3), 1),
            ]
        );
    }

    #[test]
    fn whole_columns_and_sheets_stay_whole() {
        let sheet = rect(1, EXCEL_MAX_ROW_INDEX, 1, EXCEL_MAX_COLUMN_INDEX);
        assert_eq!(parts(sheet, None), [(sheet, 4)]);
        let columns = rect(1, EXCEL_MAX_ROW_INDEX, 1, 3);
        let place = Some(BorderPlace::InsideHorizontal);
        assert_eq!(parts(columns, place), [(columns, 2)]);
        let next = rect(1, EXCEL_MAX_ROW_INDEX, 4, 4);
        assert_eq!(parts(columns, None), [(columns, 4), (next, 1)]);
    }
}
