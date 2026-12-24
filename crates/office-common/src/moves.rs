//! Rewriting formulas when a worksheet gets another name, when cells are cut and pasted, and when
//! a formula is pasted with rows and columns turned over.

use crate::reference::is_cell_address;
use crate::retarget::{Endpoint, Item, Qualifier, Reference, rewrite_references};
use crate::{ExcelLimits, Rect};
use std::borrow::Cow;
use std::convert::Infallible;

const REF_ERROR: &str = "#REF!";

/// Whether a sheet name stands in quotes before a reference. A name that reads as a number or a
/// cell address needs them too: `'2024'!A1`, `'Q1'!A1`, `'R1C1'!A1`.
pub fn sheet_name_needs_quotes(name: &str) -> bool {
    let reads_as_address = || {
        let is_number = |text: &str| text.bytes().all(|ch| ch.is_ascii_digit());
        let upper = name.to_ascii_uppercase();
        let (row, column) = upper.split_once('C').unwrap_or((&upper, ""));
        is_cell_address(name)
            || (row.is_empty() || row.strip_prefix('R').is_some_and(is_number)) && is_number(column)
    };
    !name.starts_with(|ch: char| ch.is_alphabetic() || ch == '_')
        || !name
            .chars()
            .all(|ch| ch.is_alphanumeric() || matches!(ch, '_' | '.'))
        || reads_as_address()
}

/// A sheet name as it stands before a reference: `Sheet1!` or `'My Sheet'!`.
pub fn sheet_qualifier_text(name: &str) -> String {
    if sheet_name_needs_quotes(name) {
        format!("'{}'!", name.replace('\'', "''"))
    } else {
        format!("{name}!")
    }
}

pub(crate) fn is_same_sheet(left: &str, right: &str) -> bool {
    left == right || left.to_lowercase() == right.to_lowercase()
}

/// Rewrites a formula for a worksheet that got another name. References to other workbooks and
/// names in text stay.
pub fn rename_sheet_in_formula<'f>(formula: &'f str, old: &str, new: &str) -> Cow<'f, str> {
    if !formula.contains('!') {
        return Cow::Borrowed(formula);
    }
    let renamed = |name: &str| {
        if is_same_sheet(name, old) {
            new.to_string()
        } else {
            name.to_string()
        }
    };
    changed(
        formula,
        rewrite_references::<Infallible>(formula, |found| {
            let qualifier = match &found.qualifier {
                Some(Qualifier::Sheet(name)) if !found.is_external && is_same_sheet(name, old) => {
                    sheet_qualifier_text(new)
                }
                Some(Qualifier::Span(first, last))
                    if !found.is_external
                        && [first, last].iter().any(|n| is_same_sheet(n, old)) =>
                {
                    span_qualifier_text(&renamed(first), &renamed(last))
                }
                _ => return Ok(None),
            };
            Ok(Some(format!("{qualifier}{}", found.item_text)))
        }),
    )
}

/// The rewritten formula, or the old one where nothing changed.
fn changed(formula: &str, result: Result<String, Infallible>) -> Cow<'_, str> {
    match result {
        Ok(text) if text != formula => Cow::Owned(text),
        _ => Cow::Borrowed(formula),
    }
}

/// Puts the name of a worksheet before those of its own names that a formula has without it, as
/// one on another worksheet has to.
pub fn qualify_names_in_formula<'f>(
    formula: &'f str,
    sheet: &str,
    is_own_name: &dyn Fn(&str) -> bool,
) -> Cow<'f, str> {
    changed(
        formula,
        rewrite_references::<Infallible>(formula, |found| {
            let is_bare = found.qualifier.is_none() && !found.is_external;
            Ok(match found.item {
                Item::Name(name) if is_bare && is_own_name(name) => {
                    Some(format!("{}{name}", sheet_qualifier_text(sheet)))
                }
                _ => None,
            })
        }),
    )
}

/// The first and the last sheet of a 3D reference as they stand before it. One that is both is
/// a sheet like any other.
pub(crate) fn span_qualifier_text(first: &str, last: &str) -> String {
    if is_same_sheet(first, last) {
        sheet_qualifier_text(first)
    } else if sheet_name_needs_quotes(first) || sheet_name_needs_quotes(last) {
        format!("'{}'!", format!("{first}:{last}").replace('\'', "''"))
    } else {
        format!("{first}:{last}!")
    }
}

/// Rewrites a formula for a worksheet that goes out of its workbook. References to it become
/// `#REF!`. A 3D reference that starts or ends at it starts or ends at its neighbour from then
/// on. `sheets` are the worksheets in their order, with the one that goes.
pub fn remove_sheet_from_formula<'f>(
    formula: &'f str,
    name: &str,
    sheets: &[String],
) -> Cow<'f, str> {
    if !formula.contains('!') {
        return Cow::Borrowed(formula);
    }
    let place = |name: &str| sheets.iter().position(|sheet| is_same_sheet(sheet, name));
    changed(
        formula,
        rewrite_references::<Infallible>(formula, |found| {
            if found.is_external {
                return Ok(None);
            }
            match &found.qualifier {
                Some(Qualifier::Sheet(sheet)) if is_same_sheet(sheet, name) => {}
                Some(Qualifier::Span(first, last)) => {
                    let ends = [first, last].map(|end| is_same_sheet(end, name));
                    if ends == [false, false] {
                        return Ok(None);
                    }
                    if ends != [true, true]
                        && let (Some(from), Some(to)) = (place(first), place(last))
                    {
                        let next = |from: usize, to: usize| {
                            &sheets[if from < to { from + 1 } else { from - 1 }]
                        };
                        let qualifier = match ends {
                            [true, _] => span_qualifier_text(next(from, to), last),
                            _ => span_qualifier_text(first, next(to, from)),
                        };
                        return Ok(Some(format!("{qualifier}{}", found.item_text)));
                    }
                }
                _ => return Ok(None),
            }
            // An error stands behind the sheet of a reference whose cells are gone.
            let is_error = found.item_text.is_empty();
            Ok(Some(if is_error { "" } else { REF_ERROR }.to_string()))
        }),
    )
}

/// Rewrites a formula of a worksheet that is copied. References to one of the sheets that are
/// copied mean its copy then. 3D references keep the sheets that they have.
pub fn copy_sheets_in_formula<'f>(formula: &'f str, copies: &[(String, String)]) -> Cow<'f, str> {
    if !formula.contains('!') {
        return Cow::Borrowed(formula);
    }
    changed(
        formula,
        rewrite_references::<Infallible>(formula, |found| {
            let Some(Qualifier::Sheet(name)) = &found.qualifier else {
                return Ok(None);
            };
            let copy = copies
                .iter()
                .find(|(source, _)| !found.is_external && is_same_sheet(source, name));
            Ok(copy.map(|(_, copy)| format!("{}{}", sheet_qualifier_text(copy), found.item_text)))
        }),
    )
}

/// Cells that are cut and pasted elsewhere, on their worksheet or on another one.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CellMove {
    pub source: Rect,
    pub target: Rect,
    pub is_one_sheet: bool,
}

/// One of the worksheets of a [`CellMove`], which are the same one when `is_one_sheet`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum MoveSide {
    Source,
    Target,
}

/// What a cut makes of a range that something refers to.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum MovedRange {
    Unchanged,
    /// The range is somewhere else on its worksheet.
    Resized(Rect),
    /// The cells went to the target, on its worksheet.
    Moved(Rect),
    /// Other cells came in the place of all of the range.
    Gone,
}

fn encloses(outer: &Rect, inner: &Rect) -> bool {
    encloses_span(span(outer, true), span(inner, true))
        && encloses_span(span(outer, false), span(inner, false))
}

fn encloses_span(outer: (u32, u32), inner: (u32, u32)) -> bool {
    outer.0 <= inner.0 && inner.1 <= outer.1
}

fn span(rect: &Rect, is_rows: bool) -> (u32, u32) {
    if is_rows {
        (rect.row_first, rect.row_last)
    } else {
        (rect.col_first, rect.col_last)
    }
}

/// What is left of a span when cells come over one of its ends.
fn without_covered_end(range: (u32, u32), target: (u32, u32)) -> (u32, u32) {
    if target.0 < range.0 && range.0 <= target.1 {
        (target.1 + 1, range.1)
    } else if target.0 <= range.1 && range.1 < target.1 {
        (range.0, target.0 - 1)
    } else {
        range
    }
}

/// What becomes of a span of rows or columns when some of them are pasted further along it. The
/// end of a range that is cut takes the range along, unless it goes past the other end. Where it
/// lands on or over the other end, the range starts or ends with the cells that stayed. Apache POI
/// has the table of cases that were tried in Excel 2007.
fn span_after_move(range: (u32, u32), source: (u32, u32), target: (u32, u32)) -> (u32, u32) {
    let goes_forward = target.0 > source.0;
    let distance = target.0.abs_diff(source.0);
    if source.0 <= range.0 && range.0 <= source.1 {
        let after_source = source.1 + 1;
        if !goes_forward {
            (range.0 - distance, range.1)
        } else if target.0 > range.1 {
            range
        } else if target.1 < range.1 || target.0 <= after_source {
            (range.0 + distance, range.1.max(target.1))
        } else {
            (after_source, range.1.max(target.1))
        }
    } else if source.0 <= range.1 && range.1 <= source.1 {
        let before_source = source.0 - 1;
        if goes_forward {
            (range.0, range.1 + distance)
        } else if target.1 < range.0 {
            range
        } else if target.0 > range.0 || target.1 >= before_source {
            (range.0.min(target.0), range.1 - distance)
        } else {
            (range.0.min(target.0), before_source)
        }
    } else {
        without_covered_end(range, target)
    }
}

impl CellMove {
    /// How many rows and columns the cells go down and to the right.
    pub fn distance(&self) -> (i64, i64) {
        let distance = |from: u32, to: u32| i64::from(to) - i64::from(from);
        (
            distance(self.source.row_first, self.target.row_first),
            distance(self.source.col_first, self.target.col_first),
        )
    }

    /// What becomes of a range on one of the two worksheets.
    pub fn range(&self, side: MoveSide, range: Rect) -> MovedRange {
        let on_source = self.is_one_sheet || side == MoveSide::Source;
        let on_target = self.is_one_sheet || side == MoveSide::Target;
        if on_source && encloses(&self.source, &range) {
            let (rows, columns) = self.distance();
            let moved = |value: u32, distance: i64| (i64::from(value) + distance) as u32;
            return MovedRange::Moved(Rect {
                row_first: moved(range.row_first, rows),
                row_last: moved(range.row_last, rows),
                col_first: moved(range.col_first, columns),
                col_last: moved(range.col_last, columns),
            });
        }
        if on_target && encloses(&self.target, &range) {
            return MovedRange::Gone;
        }
        if !on_target {
            return MovedRange::Unchanged;
        }
        let new_span = |is_rows: bool| {
            let (old, source, target) = (
                span(&range, is_rows),
                span(&self.source, is_rows),
                span(&self.target, is_rows),
            );
            let covers =
                |cells: &Rect| encloses_span(span(cells, !is_rows), span(&range, !is_rows));
            // The cells stay in their columns, or in their rows.
            let goes_along = span(&self.source, !is_rows) == span(&self.target, !is_rows);
            if self.is_one_sheet && goes_along && covers(&self.source) {
                span_after_move(old, source, target)
            } else if covers(&self.target) {
                without_covered_end(old, target)
            } else {
                old
            }
        };
        let ((row_first, row_last), (col_first, col_last)) = (new_span(true), new_span(false));
        let resized = Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        };
        if resized == range {
            MovedRange::Unchanged
        } else {
            MovedRange::Resized(resized)
        }
    }
}

/// Who reads the references of a formula.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FormulaReader {
    Cell,
    /// The cell that the relative references are written for, and this many more rows and columns
    /// after it, for which they move along. Those references follow the cells only when the ones
    /// of every reader do.
    Cells {
        rows: u32,
        columns: u32,
    },
    /// Any cell, as for a defined name or a rule that goes along. The relative references stay.
    Anyone,
}

/// A cut as one formula sees it.
#[derive(Clone, Copy)]
pub struct FormulaMove<'a> {
    pub cells: CellMove,
    pub source_name: &'a str,
    pub target_name: &'a str,
    /// The worksheet whose cells the references without a sheet name are, if it is one of the two.
    pub home: Option<MoveSide>,
    /// Whether the formula is in one of the cells that are cut.
    pub goes_along: bool,
    pub reader: FormulaReader,
    /// Whether a name without a sheet name is one of the source worksheet alone.
    pub is_local_name: &'a dyn Fn(&str) -> bool,
}

impl FormulaMove<'_> {
    /// Rewrites a formula so that it reads the cells it read before the cut, wherever they are.
    /// A 3D reference stays, because it reads the same cells of several worksheets.
    pub fn rewrite<'f>(&self, formula: &'f str) -> Cow<'f, str> {
        // What stays behind needs the name of its sheet in a formula that goes to another one.
        let leaves = self.goes_along && !self.cells.is_one_sheet;
        let result = rewrite_references::<Infallible>(formula, |found| {
            if found.is_external {
                return Ok(None);
            }
            let side = match &found.qualifier {
                None => self.home,
                Some(Qualifier::Sheet(name)) if is_same_sheet(name, self.source_name) => {
                    Some(MoveSide::Source)
                }
                Some(Qualifier::Sheet(name)) if is_same_sheet(name, self.target_name) => {
                    Some(MoveSide::Target)
                }
                Some(_) => None,
            };
            let is_bare = found.qualifier.is_none();
            let reference = match found.item {
                Item::Reference(reference) => reference,
                Item::Name(name) => {
                    return Ok((leaves && is_bare && (self.is_local_name)(name))
                        .then(|| format!("{}{name}", sheet_qualifier_text(self.source_name))));
                }
            };
            // The relative references of a rule or a name are as far from their reader as before.
            if self.reader == FormulaReader::Anyone && reference.has_relative() {
                return Ok(None);
            }
            let moved = side.map_or(MovedRange::Unchanged, |side| {
                self.moved_reference(side, &reference)
            });
            let stays_at = || {
                if leaves && is_bare {
                    Cow::Owned(sheet_qualifier_text(self.source_name))
                } else {
                    Cow::Borrowed(found.qualifier_text)
                }
            };
            let moves_to = || {
                if self.cells.is_one_sheet || leaves && is_bare {
                    Cow::Borrowed(found.qualifier_text)
                } else {
                    Cow::Owned(sheet_qualifier_text(self.target_name))
                }
            };
            Ok(match moved {
                MovedRange::Unchanged => {
                    (leaves && is_bare).then(|| format!("{}{}", stays_at(), found.item_text))
                }
                MovedRange::Resized(range) => Some(format!(
                    "{}{}",
                    stays_at(),
                    reference.with_rect(range).render()
                )),
                MovedRange::Moved(range) => Some(format!(
                    "{}{}",
                    moves_to(),
                    reference.with_rect(range).render()
                )),
                MovedRange::Gone => Some(format!("{}{REF_ERROR}", found.qualifier_text)),
            })
        });
        match result {
            Ok(text) if text != formula => Cow::Owned(text),
            _ => Cow::Borrowed(formula),
        }
    }

    fn moved_reference(&self, side: MoveSide, reference: &Reference) -> MovedRange {
        let range = reference.rect();
        let (rows, columns) = match self.reader {
            FormulaReader::Cell | FormulaReader::Anyone => (0, 0),
            FormulaReader::Cells { rows, columns } => (rows, columns),
        };
        let read = Rect {
            row_last: reference.last_row_after(rows),
            col_last: reference.last_column_after(columns),
            ..range
        };
        if read == range {
            return self.cells.range(side, range);
        }
        if ExcelLimits::validate_rect(read).is_err() {
            return MovedRange::Unchanged;
        }
        match self.cells.range(side, read) {
            MovedRange::Moved(moved) => MovedRange::Moved(Rect {
                row_last: moved.row_first + (range.row_last - range.row_first),
                col_last: moved.col_first + (range.col_last - range.col_first),
                ..moved
            }),
            MovedRange::Gone => MovedRange::Gone,
            MovedRange::Resized(_) | MovedRange::Unchanged => MovedRange::Unchanged,
        }
    }
}

/// Moves the references of a formula that is pasted with rows and columns turned over. A relative
/// reference turns over with them: the cell two to the left becomes the one two above. One that is
/// absolute in part moves as in any copy. What leaves the grid becomes `#REF!`.
pub fn transpose_formula_references(formula: &str, from: (u32, u32), to: (u32, u32)) -> String {
    let result = rewrite_references::<Infallible>(formula, |found| {
        let Item::Reference(reference) = found.item else {
            return Ok(None);
        };
        let turned = reference.transposed(from, to);
        Ok(Some(match turned {
            Some(reference) => format!("{}{}", found.qualifier_text, reference.render()),
            None => format!("{}{REF_ERROR}", found.qualifier_text),
        }))
    });
    result.unwrap_or_else(|never| match never {})
}

impl Reference {
    fn endpoints(&self) -> [Endpoint; 4] {
        let edge = |value: u32| Endpoint {
            value,
            absolute: true,
        };
        // The first row, the last row, the first column, and the last column as written.
        match *self {
            Reference::Cells { first, last } => {
                let last = last.unwrap_or(first);
                [first.1, last.1, first.0, last.0]
            }
            Reference::Rows(first, last) => {
                [first, last, edge(1), edge(ExcelLimits::MAX_COLUMN_INDEX)]
            }
            Reference::Columns(first, last) => {
                [edge(1), edge(ExcelLimits::MAX_ROW_INDEX), first, last]
            }
        }
    }

    fn rect(&self) -> Rect {
        let [row, other_row, column, other_column] = self.endpoints().map(|end| end.value);
        Rect {
            row_first: row.min(other_row),
            row_last: row.max(other_row),
            col_first: column.min(other_column),
            col_last: column.max(other_column),
        }
    }

    fn has_relative(&self) -> bool {
        self.endpoints().iter().any(|end| !end.absolute)
    }

    fn last_row_after(&self, rows: u32) -> u32 {
        let [first, last, ..] = self.endpoints();
        last_after(first, last, rows)
    }

    fn last_column_after(&self, columns: u32) -> u32 {
        let [.., first, last] = self.endpoints();
        last_after(first, last, columns)
    }

    /// The same reference with other cells.
    fn with_rect(&self, rect: Rect) -> Self {
        // An end that is written before the start stays so.
        let place = |a: Endpoint, b: Endpoint, (low, high): (u32, u32)| {
            let (first, last) = if a.value <= b.value {
                (low, high)
            } else {
                (high, low)
            };
            (
                Endpoint { value: first, ..a },
                Endpoint { value: last, ..b },
            )
        };
        let [row, other_row, column, other_column] = self.endpoints();
        let (row, other_row) = place(row, other_row, span(&rect, true));
        let (column, other_column) = place(column, other_column, span(&rect, false));
        match self {
            Reference::Cells { last: None, .. } => Reference::Cells {
                first: (column, row),
                last: None,
            },
            Reference::Cells { .. } => Reference::Cells {
                first: (column, row),
                last: Some((other_column, other_row)),
            },
            Reference::Rows(..) => Reference::Rows(row, other_row),
            Reference::Columns(..) => Reference::Columns(column, other_column),
        }
    }

    fn transposed(&self, from: (u32, u32), to: (u32, u32)) -> Option<Self> {
        let offset = |from: u32, to: u32| i64::from(to) - i64::from(from);
        let placed = |value: i64, max: u32| {
            u32::try_from(value)
                .ok()
                .filter(|value| (1..=max).contains(value))
        };
        let row = |value: i64| placed(value, ExcelLimits::MAX_ROW_INDEX);
        let column = |value: i64| placed(value, ExcelLimits::MAX_COLUMN_INDEX);
        let is_relative = matches!(self, Reference::Cells { .. })
            && self.endpoints().iter().all(|end| !end.absolute);
        if is_relative && let Reference::Cells { first, last } = *self {
            let relative = |value: u32| Endpoint {
                value,
                absolute: false,
            };
            let turned = |cell: (Endpoint, Endpoint)| {
                let new_row = row(i64::from(to.0) + offset(from.1, cell.0.value))?;
                let new_column = column(i64::from(to.1) + offset(from.0, cell.1.value))?;
                Some((relative(new_column), relative(new_row)))
            };
            return Some(Reference::Cells {
                first: turned(first)?,
                last: last.map(turned).map_or(Some(None), |last| last.map(Some))?,
            });
        }
        let moved_row = |end: Endpoint| {
            let distance = if end.absolute {
                0
            } else {
                offset(from.0, to.0)
            };
            Some(Endpoint {
                value: row(i64::from(end.value) + distance)?,
                ..end
            })
        };
        let moved_column = |end: Endpoint| {
            let distance = if end.absolute {
                0
            } else {
                offset(from.1, to.1)
            };
            Some(Endpoint {
                value: column(i64::from(end.value) + distance)?,
                ..end
            })
        };
        let moved_cell =
            |cell: (Endpoint, Endpoint)| Some((moved_column(cell.0)?, moved_row(cell.1)?));
        Some(match *self {
            Reference::Cells { first, last } => Reference::Cells {
                first: moved_cell(first)?,
                last: last
                    .map(moved_cell)
                    .map_or(Some(None), |last| last.map(Some))?,
            },
            Reference::Rows(first, last) => Reference::Rows(moved_row(first)?, moved_row(last)?),
            Reference::Columns(first, last) => {
                Reference::Columns(moved_column(first)?, moved_column(last)?)
            }
        })
    }
}

/// The last row or column that a range reaches for a reader this many cells further.
fn last_after(first: Endpoint, last: Endpoint, further: u32) -> u32 {
    let reach = |end: Endpoint| {
        let further = if end.absolute { 0 } else { further };
        end.value.saturating_add(further)
    };
    reach(first).max(reach(last))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn rect(row_first: u32, row_last: u32, col_first: u32, col_last: u32) -> Rect {
        Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        }
    }

    fn moved(source: Rect, (row, col): (u32, u32), is_one_sheet: bool) -> CellMove {
        CellMove {
            source,
            target: rect(
                row,
                row + source.height() - 1,
                col,
                col + source.width() - 1,
            ),
            is_one_sheet,
        }
    }

    #[test]
    fn references_to_a_sheet_that_is_gone_become_errors() {
        let sheets = ["First", "Second", "My Sheet", "Last"].map(str::to_string);
        for (formula, name, expected) in [
            ("Second!A1+First!A1", "Second", "#REF!+First!A1"),
            ("SUM(second!$A$1:B2)*2", "Second", "SUM(#REF!)*2"),
            ("SUM('My Sheet'!A:A)", "My Sheet", "SUM(#REF!)"),
            ("Second!A1:Second!B2", "Second", "#REF!:#REF!"),
            ("Second!Total+Second!#REF!", "Second", "#REF!+#REF!"),
            ("\"Second!A1\"&A1", "Second", "\"Second!A1\"&A1"),
            ("[1]Second!A1", "Second", "[1]Second!A1"),
            ("SUM(First:Last!A1)", "Second", "SUM(First:Last!A1)"),
            ("SUM(First:Last!A1)", "First", "SUM(Second:Last!A1)"),
            ("SUM(First:Last!A1)", "Last", "SUM('First:My Sheet'!A1)"),
            ("SUM(Last:First!A1)", "Last", "SUM('My Sheet:First'!A1)"),
            ("SUM(First:Second!A1)", "Second", "SUM(First!A1)"),
            ("SUM(Second:Second!A1)", "Second", "SUM(#REF!)"),
            // An end that is no sheet leaves nothing to go by.
            ("SUM(First:Gone!A1)", "First", "SUM(#REF!)"),
        ] {
            let rewritten = remove_sheet_from_formula(formula, name, &sheets);
            assert_eq!(rewritten, expected, "{formula} without {name}");
        }
    }

    #[test]
    fn a_copied_sheet_means_itself() {
        let copies = [("Data", "Data (2)"), ("It's", "It's (2)")]
            .map(|(source, copy)| (source.to_string(), copy.to_string()));
        for (formula, expected) in [
            ("data!A1+A1+Other!A1", "'Data (2)'!A1+A1+Other!A1"),
            (
                "'It''s'!Rate*Data!#REF!",
                "'It''s (2)'!Rate*'Data (2)'!#REF!",
            ),
            ("SUM(Data:Other!A1)", "SUM(Data:Other!A1)"),
            ("[1]Data!A1&\"Data!A1\"", "[1]Data!A1&\"Data!A1\""),
        ] {
            assert_eq!(copy_sheets_in_formula(formula, &copies), expected);
        }
    }

    #[test]
    fn sheet_names_have_the_signs_of_every_script() {
        for (formula, old, expected) in [
            ("シート・1!A1+B1", "シート・1", "New!A1+B1"),
            ("SUM(हिन्दी!A1:B2)", "हिन्दी", "SUM(New!A1:B2)"),
            // Another name that ends the same.
            ("シート・1!A1", "1", "シート・1!A1"),
        ] {
            assert_eq!(rename_sheet_in_formula(formula, old, "New"), expected);
        }
        assert_eq!(
            rename_sheet_in_formula("Old!A1", "Old", "シート・1"),
            "'シート・1'!A1"
        );
    }

    #[test]
    fn a_renamed_sheet_is_renamed_in_references_and_names() {
        let renamed =
            |formula: &str, new: &str| rename_sheet_in_formula(formula, "Old", new).into_owned();
        for (formula, expected) in [
            ("Old!A1+old!$B$2", "New!A1+New!$B$2"),
            ("SUM('Old'!A:A,Other!A1)", "SUM(New!A:A,Other!A1)"),
            ("Old!Total*Total", "New!Total*Total"),
            ("SUM(Old:Last!A1)", "SUM(New:Last!A1)"),
            ("SUM('First One:Old'!A1)", "SUM('First One:New'!A1)"),
            ("Old!#REF!", "New!#REF!"),
            ("Old!A1#", "New!A1#"),
            // Text, other workbooks, tables, and longer names are something else.
            ("INDIRECT(\"Old!A1\")", "INDIRECT(\"Old!A1\")"),
            ("[1]Old!A1+Old!A1", "[1]Old!A1+New!A1"),
            ("'[1]Old'!A1", "'[1]Old'!A1"),
            ("'C:\\[Book.xlsx]Old'!A1", "'C:\\[Book.xlsx]Old'!A1"),
            ("[1]!Name+Old!A1", "[1]!Name+New!A1"),
            (
                "Old[Old]+Older!A1+VeryOld!A1",
                "Old[Old]+Older!A1+VeryOld!A1",
            ),
        ] {
            assert_eq!(renamed(formula, "New"), expected, "{formula}");
        }
        assert_eq!(renamed("Old!A1", "It's new"), "'It''s new'!A1");
        assert_eq!(renamed("Old:Last!A1", "Q1"), "'Q1:Last'!A1");
        assert_eq!(renamed("Old!A1", "매출"), "매출!A1");
        // An error value is no sheet of that name.
        assert_eq!(
            rename_sheet_in_formula("#REF!+REF!A1+#DIV/0!", "REF", "New"),
            "#REF!+New!A1+#DIV/0!"
        );
    }

    #[test]
    fn sheet_names_that_read_as_something_else_are_quoted() {
        for name in ["Sheet1", "_x", "a.b", "매출", "R1D1", "RC1x", "XFE1", "CR"] {
            assert!(!sheet_name_needs_quotes(name), "{name}");
        }
        for name in [
            "", "2024", "Q1", "a1", "R1C1", "R", "C", "rc", "My Sheet", "A-B", ".a", "a?",
        ] {
            assert!(sheet_name_needs_quotes(name), "{name}");
        }
    }

    /// The first and the last cell that move, how far they go, and what becomes of a range from
    /// 10 to 20. Apache POI tried these in Excel 2007.
    const MOVES_AROUND_10_TO_20: [(u32, u32, i64, (u32, u32)); 27] = [
        (9, 21, 20, (30, 40)),
        (10, 21, 20, (30, 40)),
        (9, 20, 20, (30, 40)),
        (8, 11, -3, (7, 20)),
        (8, 11, 3, (13, 20)),
        (8, 11, 7, (17, 20)),
        (8, 11, 8, (18, 20)),
        (8, 11, 9, (12, 20)),
        (8, 11, 10, (12, 21)),
        (8, 11, 12, (12, 23)),
        (8, 11, 13, (10, 20)),
        (12, 16, 3, (10, 20)),
        (11, 19, 20, (10, 20)),
        (16, 17, -6, (10, 20)),
        (16, 17, -7, (11, 20)),
        (12, 16, 4, (10, 20)),
        (12, 16, 6, (10, 17)),
        (18, 22, -1, (10, 19)),
        (18, 22, -7, (10, 13)),
        (18, 22, -8, (10, 17)),
        (18, 22, -9, (9, 17)),
        (18, 22, -15, (10, 20)),
        (15, 19, -7, (13, 20)),
        (19, 23, -12, (7, 18)),
        (18, 22, 5, (10, 25)),
        (1, 4, 1, (10, 20)),
        (25, 30, -6, (10, 18)),
    ];

    #[test]
    fn a_range_follows_the_part_of_it_that_moves_as_in_excel() {
        for (first, last, distance, expected) in MOVES_AROUND_10_TO_20 {
            let to = (i64::from(first) + distance) as u32;
            let result = |found: MovedRange| match found {
                MovedRange::Unchanged => rect(10, 20, 3, 3),
                MovedRange::Resized(range) | MovedRange::Moved(range) => range,
                MovedRange::Gone => panic!("gone"),
            };
            let rows = moved(rect(first, last, 2, 5), (to, 2), true);
            let range = result(rows.range(MoveSide::Source, rect(10, 20, 3, 3)));
            assert_eq!(
                range,
                rect(expected.0, expected.1, 3, 3),
                "{first}..{last} by {distance}"
            );
            let columns = moved(rect(2, 5, first, last), (2, to), true);
            let range = match columns.range(MoveSide::Source, rect(3, 3, 10, 20)) {
                MovedRange::Unchanged => rect(3, 3, 10, 20),
                found => result(found),
            };
            assert_eq!(
                range,
                rect(3, 3, expected.0, expected.1),
                "{first}..{last} by {distance}"
            );
        }
        // Cells that come over all of a range take its place.
        let over = moved(rect(7, 17, 1, 1), (17, 1), true);
        assert_eq!(
            over.range(MoveSide::Source, rect(20, 25, 1, 1)),
            MovedRange::Gone
        );
        // A cut that covers only a part of the width moves no end.
        let part = moved(rect(20, 20, 1, 1), (30, 1), true);
        assert_eq!(
            part.range(MoveSide::Source, rect(10, 20, 1, 2)),
            MovedRange::Unchanged
        );
        // Neither does one that goes to the side.
        let aside = moved(rect(20, 20, 1, 1), (21, 2), true);
        assert_eq!(
            aside.range(MoveSide::Source, rect(10, 20, 1, 1)),
            MovedRange::Unchanged
        );
    }

    fn change<'a>(cells: CellMove, home: MoveSide, goes_along: bool) -> FormulaMove<'a> {
        FormulaMove {
            cells,
            source_name: "Data",
            target_name: if cells.is_one_sheet {
                "Data"
            } else {
                "My Sheet"
            },
            home: Some(home),
            goes_along,
            reader: FormulaReader::Cell,
            is_local_name: &|name| name == "Local",
        }
    }

    #[test]
    fn formulas_follow_cells_that_move_on_their_worksheet() {
        // B2:C3 goes to E5:F6.
        let cells = moved(rect(2, 3, 2, 3), (5, 5), true);
        let rewritten = |formula: &str| {
            let outside = change(cells, MoveSide::Source, false)
                .rewrite(formula)
                .into_owned();
            let inside = change(cells, MoveSide::Source, true)
                .rewrite(formula)
                .into_owned();
            assert_eq!(outside, inside, "{formula}");
            outside
        };
        for (formula, expected) in [
            ("B2+$C$3+B$2+D4", "E5+$F$6+E$5+D4"),
            ("SUM(C3:B2)", "SUM(F6:E5)"),
            ("SUM(B2:D2)", "SUM(B2:D2)"),
            ("Data!B2+Other!B2", "Data!E5+Other!B2"),
            ("E5+SUM(E5:F6)", "#REF!+SUM(#REF!)"),
            ("Data!E5", "Data!#REF!"),
            ("SUM(E:E)+SUM(2:3)", "SUM(E:E)+SUM(2:3)"),
            ("SUM(Data:Last!B2)", "SUM(Data:Last!B2)"),
            ("[1]Data!B2&\"B2\"", "[1]Data!B2&\"B2\""),
            ("Local+B2#", "Local+E5#"),
        ] {
            assert_eq!(rewritten(formula), expected, "{formula}");
        }
        let columns = moved(rect(1, ExcelLimits::MAX_ROW_INDEX, 2, 2), (1, 4), true);
        assert_eq!(
            change(columns, MoveSide::Source, false).rewrite("SUM(B:B)+B7+SUM(A:B)"),
            "SUM(D:D)+D7+SUM(A:D)"
        );
    }

    #[test]
    fn formulas_follow_cells_that_move_to_another_worksheet() {
        // B2:C3 goes to E5:F6 of the other worksheet.
        let cells = moved(rect(2, 3, 2, 3), (5, 5), false);
        let rewritten = |formula: &'static str, home: MoveSide, goes_along: bool| {
            change(cells, home, goes_along).rewrite(formula)
        };
        assert_eq!(
            rewritten("B2+E5+Data!B2+'My Sheet'!E5", MoveSide::Source, false),
            "'My Sheet'!E5+E5+'My Sheet'!E5+'My Sheet'!#REF!"
        );
        assert_eq!(
            rewritten(
                "B2+E5+Data!B2+'My Sheet'!A1+Local+Total",
                MoveSide::Source,
                true
            ),
            "E5+Data!E5+'My Sheet'!E5+'My Sheet'!A1+Data!Local+Total"
        );
        assert_eq!(
            rewritten("B2+E5+Data!B2+SUM(E4:E5)", MoveSide::Target, false),
            "B2+#REF!+'My Sheet'!E5+SUM(E4:E4)"
        );
        // Only the end of a range that all of the width covers is cut off.
        assert_eq!(
            rewritten("SUM(E1:F5)", MoveSide::Target, false),
            "SUM(E1:F4)"
        );
    }

    #[test]
    fn a_rule_follows_cells_only_as_a_whole() {
        let cells = moved(rect(1, 10, 2, 2), (1, 4), true);
        let rewritten = |formula: &'static str, reader: FormulaReader| {
            FormulaMove {
                reader,
                ..change(cells, MoveSide::Source, false)
            }
            .rewrite(formula)
        };
        let ten_rows = FormulaReader::Cells {
            rows: 9,
            columns: 0,
        };
        assert_eq!(rewritten("B1>$B$1", ten_rows), "D1>$D$1");
        assert_eq!(rewritten("B2>B$2", ten_rows), "B2>D$2");
        assert_eq!(rewritten("B1:B2", ten_rows), "B1:B2");
        assert_eq!(rewritten("D1>1", ten_rows), "#REF!>1");
        assert_eq!(rewritten("$B$1+B1", FormulaReader::Anyone), "$D$1+B1");
    }

    #[test]
    fn relative_references_turn_over_with_a_transposed_paste() {
        let turned = |formula: &str| transpose_formula_references(formula, (1, 3), (5, 5));
        assert_eq!(turned("A1+B1"), "E3+E4");
        assert_eq!(turned("SUM(A1:B1)"), "SUM(E3:E4)");
        assert_eq!(turned("SUM(C2:D4)"), "SUM(F5:H6)");
        assert_eq!(turned("Other!A1&\"A1\""), "Other!E3&\"A1\"");
        assert_eq!(turned("$A$1+Rate"), "$A$1+Rate");
        assert_eq!(turned("$A1+A$1"), "$A5+C$1");
        assert_eq!(transpose_formula_references("A5", (5, 6), (1, 1)), "#REF!");
    }
}
