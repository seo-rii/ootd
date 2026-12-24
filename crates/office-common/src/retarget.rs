//! Rewriting A1 references when whole rows or columns are inserted or deleted.

use crate::{ExcelLimits, is_formula_name_char, is_formula_name_start, push_column, push_row};

/// The axis a structural edit inserts or deletes along.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum StructuralAxis {
    Rows,
    Columns,
}

/// Rows or columns inserted before `first`, or deleted from `first` onward. `band` limits the
/// shift to a strip of the other axis (the columns of a shifted-down range, or the rows of a
/// shifted-right range); `None` shifts whole rows or columns. Inside a band, only references and
/// ranges that lie entirely within the band move, as Excel shifts cells.
///
/// Two more fields describe how a table takes in new rows or columns. `until` is the last row or
/// column that an insertion touches: the cells before it move into the `count` empty ones that end
/// there, and what comes after stays. `grows_from` is the first data row or column of a table that
/// the insertion adds to at its end: a range from there to just before `first` grows by `count`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct StructuralShift {
    pub axis: StructuralAxis,
    pub first: u32,
    pub count: u32,
    pub insert: bool,
    pub band: Option<(u32, u32)>,
    pub until: Option<u32>,
    pub grows_from: Option<u32>,
}

/// How cells move, for the references to them.
pub trait ReferenceShift {
    /// The axis that the cells move along.
    fn axis(&self) -> StructuralAxis;

    /// The columns whose cells move up or down, or the rows whose cells move sideways, unless all
    /// do.
    fn band(&self) -> Option<(u32, u32)>;

    /// Where the rows or columns of a reference in the band are afterwards, or `None` when it
    /// loses them all.
    fn span(&self, first: u32, last: u32, is_range: bool) -> Option<(u32, u32)>;

    /// Where a cell is afterwards, or `None` when it is deleted or pushed off the grid.
    fn cell(&self, key: (u32, u32)) -> Option<(u32, u32)>;
}

impl<S: ReferenceShift> ReferenceShift for &S {
    fn axis(&self) -> StructuralAxis {
        S::axis(self)
    }

    fn band(&self) -> Option<(u32, u32)> {
        S::band(self)
    }

    fn span(&self, first: u32, last: u32, is_range: bool) -> Option<(u32, u32)> {
        S::span(self, first, last, is_range)
    }

    fn cell(&self, key: (u32, u32)) -> Option<(u32, u32)> {
        S::cell(self, key)
    }
}

impl ReferenceShift for StructuralShift {
    fn axis(&self) -> StructuralAxis {
        self.axis
    }

    fn band(&self) -> Option<(u32, u32)> {
        self.band
    }

    fn span(&self, first: u32, last: u32, is_range: bool) -> Option<(u32, u32)> {
        retarget_span(first, last, *self, self.axis_max(), is_range)
    }

    fn cell(&self, key: (u32, u32)) -> Option<(u32, u32)> {
        self.shift_cell(key)
    }
}

/// Rows, or their cells in some columns, that are deleted together. It is what the shifts that
/// delete them one after the other, from the last to the first, come to.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DeletedRows {
    band: Option<(u32, u32)>,
    /// The first and last of the rows that follow each other, in order, and how many rows are
    /// deleted before them.
    spans: Vec<(u32, u32, u32)>,
}

impl DeletedRows {
    /// The spans come in order and do not overlap.
    pub fn new(band: Option<(u32, u32)>, spans: impl IntoIterator<Item = (u32, u32)>) -> Self {
        let mut before = 0;
        let spans = spans.into_iter().map(|(first, last)| {
            let span = (first, last, before);
            before += last - first + 1;
            span
        });
        Self {
            band,
            spans: spans.collect(),
        }
    }

    /// The first row from which on cells move.
    pub fn first(&self) -> Option<u32> {
        self.spans.first().map(|span| span.0)
    }

    /// How many rows are deleted before a row, and whether it is deleted itself.
    fn before(&self, row: u32) -> (u32, bool) {
        let index = self.spans.partition_point(|span| span.0 <= row);
        match index.checked_sub(1).map(|index| self.spans[index]) {
            None => (0, false),
            Some((first, last, before)) if row <= last => (before + row - first, true),
            Some((first, last, before)) => (before + last - first + 1, false),
        }
    }

    pub fn row(&self, row: u32) -> Option<u32> {
        let (before, is_deleted) = self.before(row);
        (!is_deleted).then_some(row - before)
    }
}

impl ReferenceShift for DeletedRows {
    fn axis(&self) -> StructuralAxis {
        StructuralAxis::Rows
    }

    fn band(&self) -> Option<(u32, u32)> {
        self.band
    }

    fn span(&self, first: u32, last: u32, _is_range: bool) -> Option<(u32, u32)> {
        let (low, high) = (first.min(last), first.max(last));
        // What follows deleted rows takes their place.
        let new_low = low - self.before(low).0;
        let (before, is_deleted) = self.before(high);
        let new_high = high.checked_sub(before + u32::from(is_deleted))?;
        (new_low <= new_high).then_some((new_low, new_high))
    }

    fn cell(&self, (row, col): (u32, u32)) -> Option<(u32, u32)> {
        let is_outside = self
            .band
            .is_some_and(|(first, last)| !(first..=last).contains(&col));
        if is_outside {
            return Some((row, col));
        }
        self.row(row).map(|row| (row, col))
    }
}

/// Why a formula's references cannot be retargeted automatically.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum RetargetBlocker {
    /// A sheet qualifier that does not name a worksheet of the workbook.
    UnknownSheet(String),
    /// A reference of a defined name whose absolute part would move, while its other part depends
    /// on the cell that uses the name.
    RelativeReference,
}

/// How a reference's sheet relates to the edited sheet.
pub enum SheetMatch {
    Edited,
    Other,
    Unknown,
}

/// Rewrites every A1 reference to the edited sheet in `formula`.
///
/// `sheet_of(None)` classifies an unqualified reference and `sheet_of(Some(name))` a reference
/// qualified with an (unescaped) sheet name. External-workbook references (`[1]Sheet1!A1`),
/// string literals, and structured references are left unchanged. So are 3D references, as in Excel,
/// for the other worksheets of the span do not change. On an insert, endpoints at or
/// after `first` move by `count`; a range end pushed past the grid stays at the last row or column
/// and any other endpoint pushed past it becomes `#REF!`. On a delete, endpoints after the
/// deleted span move back by `count`, ranges that lose only part of their span shrink, and
/// references entirely inside the span become `#REF!`.
///
/// `in_name` is for the formula of a defined name. What is relative there is a distance from the cell
/// that uses the name, and stays.
pub fn retarget_formula_references(
    formula: &str,
    shift: impl ReferenceShift,
    in_name: bool,
    sheet_of: impl Fn(Option<&str>) -> SheetMatch,
) -> Result<String, RetargetBlocker> {
    rewrite_references(formula, |found| {
        let Item::Reference(reference) = found.item else {
            return Ok(None);
        };
        if found.is_external {
            return Ok(None);
        }
        let sheet = match &found.qualifier {
            Some(Qualifier::Span(first, last)) if first != last => return Ok(None),
            Some(Qualifier::Sheet(name) | Qualifier::Span(name, _)) => sheet_of(Some(name)),
            None => sheet_of(None),
        };
        match sheet {
            SheetMatch::Edited => {}
            SheetMatch::Other => return Ok(None),
            SheetMatch::Unknown => {
                return Err(RetargetBlocker::UnknownSheet(match found.qualifier {
                    Some(Qualifier::Sheet(name) | Qualifier::Span(name, _)) => name,
                    None => String::new(),
                }));
            }
        }
        let retargeted = if in_name {
            reference.retarget_in_name(&shift)?
        } else {
            reference.retarget(&shift)
        };
        let qualifier_text = found.qualifier_text;
        Ok(match retargeted {
            Retargeted::Unchanged => None,
            Retargeted::Moved(moved) => Some(format!("{qualifier_text}{}", moved.render())),
            // Excel keeps the sheet qualifier of a deleted reference: `Sheet1!#REF!`.
            Retargeted::Deleted => Some(format!("{qualifier_text}#REF!")),
        })
    })
}

/// What a formula names at one place.
pub(crate) enum Item<'f> {
    Reference(Reference),
    /// A defined name, which is empty where a sheet name stands before `#REF!`.
    Name(&'f str),
}

/// A reference or a name in a formula, with the sheet that it states.
pub(crate) struct Found<'f> {
    pub(crate) qualifier: Option<Qualifier>,
    /// The sheet as written, with its `!`.
    pub(crate) qualifier_text: &'f str,
    pub(crate) item: Item<'f>,
    /// The reference or the name as written.
    pub(crate) item_text: &'f str,
    /// Whether it is in the workbook of an index before it, as in `[1]Sheet1!A1`.
    pub(crate) is_external: bool,
}

/// Replaces references and names, each where `edit` returns a new text for it. Text, structured
/// references, function names, and error values stay.
pub(crate) fn rewrite_references<E>(
    formula: &str,
    mut edit: impl FnMut(Found<'_>) -> Result<Option<String>, E>,
) -> Result<String, E> {
    let bytes = formula.as_bytes();
    let mut output = String::with_capacity(formula.len());
    let mut index = 0usize;
    // Where the reference of an external workbook starts.
    let mut external_at = None;
    let name_end = |start: usize| {
        formula[start..]
            .char_indices()
            .find(|(_, ch)| !is_formula_name_char(*ch))
            .map_or(formula.len(), |(offset, _)| start + offset)
    };
    while index < bytes.len() {
        let kept_until = match bytes[index] {
            b'"' => Some(quoted_end(formula, index, b'"')),
            b'[' => {
                let mut end = bracket_end(formula, index);
                // A bracket at a token boundary is an external-workbook index; one after an
                // identifier is a structured reference.
                if previous_is_boundary(formula, index) {
                    // A name of the workbook itself: `[1]!Total`.
                    end += usize::from(bytes.get(end) == Some(&b'!'));
                    external_at = Some(end);
                }
                Some(end)
            }
            b'#' => error_end(formula, index),
            _ if !previous_is_boundary(formula, index) => {
                Some(index + next_char(formula, index).len_utf8())
            }
            _ => None,
        };
        if let Some(end) = kept_until {
            output.push_str(&formula[index..end]);
            index = end;
            continue;
        }

        let token_start = index;
        let (qualifier, item_start) = match sheet_qualifier(formula, index) {
            Some((qualifier, after)) => (Some(qualifier), after),
            None => (None, index),
        };
        let (item, end) = match parse_reference(formula, item_start) {
            Some((reference, end)) => (Item::Reference(reference), end),
            None => {
                let end = name_end(item_start);
                let is_name = qualifier.is_some()
                    || is_formula_name_start(next_char(formula, item_start))
                        && !matches!(bytes.get(end), Some(b'(' | b'['));
                if !is_name {
                    let end = end.max(index + next_char(formula, index).len_utf8());
                    output.push_str(&formula[index..end]);
                    index = end;
                    continue;
                }
                (Item::Name(&formula[item_start..end]), end)
            }
        };
        let replacement = edit(Found {
            qualifier,
            qualifier_text: &formula[token_start..item_start],
            item,
            item_text: &formula[item_start..end],
            is_external: external_at == Some(token_start),
        })?;
        output.push_str(replacement.as_deref().unwrap_or(&formula[token_start..end]));
        index = end;
    }
    Ok(output)
}

/// The end of an error value at `start`. What follows `#REF!` belongs to it, as in `#REF!A1`.
fn error_end(formula: &str, start: usize) -> Option<usize> {
    let rest = &formula.as_bytes()[start..];
    let length = [
        "#REF!", "#DIV/0!", "#VALUE!", "#NULL!", "#NUM!", "#NAME?", "#N/A",
    ]
    .iter()
    .find(|error| {
        rest.get(..error.len())
            .is_some_and(|text| text.eq_ignore_ascii_case(error.as_bytes()))
    })?
    .len();
    let is_reference =
        |byte: &&u8| byte.is_ascii_alphanumeric() || matches!(byte, b'$' | b':' | b'_' | b'.');
    let more = if length == "#REF!".len() {
        rest[length..].iter().take_while(is_reference).count()
    } else {
        0
    };
    Some(start + length + more)
}

/// Rewrites the unqualified references of a formula that lives on the edited sheet, such as a
/// validation or conditional-format rule, leaving sheet-qualified references alone.
pub fn retarget_unqualified_references(formula: &str, shift: StructuralShift) -> String {
    retarget_formula_references(formula, shift, false, |qualifier| match qualifier {
        None => SheetMatch::Edited,
        Some(_) => SheetMatch::Other,
    })
    .unwrap_or_else(|_| formula.to_string())
}

/// The names Excel gives `count` table columns inserted into a table whose columns are named
/// `existing`: `ColumnN` with the smallest numbers not already taken, compared case-insensitively.
pub fn new_table_column_names(existing: &[String], count: u32) -> Vec<String> {
    let mut taken = existing
        .iter()
        .map(|name| name.to_lowercase())
        .collect::<std::collections::BTreeSet<_>>();
    let mut names = Vec::new();
    let mut number = 1u32;
    while names.len() < count as usize {
        let name = format!("Column{number}");
        if taken.insert(name.to_lowercase()) {
            names.push(name);
        }
        number += 1;
    }
    names
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum Qualifier {
    Sheet(String),
    /// The first and the last sheet of a 3D reference: `Sheet1:Sheet3!`.
    Span(String, String),
}

fn next_char(formula: &str, index: usize) -> char {
    formula[index..]
        .chars()
        .next()
        .expect("index is a char boundary")
}

fn previous_is_boundary(formula: &str, index: usize) -> bool {
    formula[..index]
        .chars()
        .next_back()
        .is_none_or(|ch| !(is_formula_name_char(ch) || ch == '$'))
}

fn quoted_end(formula: &str, start: usize, quote: u8) -> usize {
    let bytes = formula.as_bytes();
    let mut index = start + 1;
    while index < bytes.len() {
        if bytes[index] == quote {
            if bytes.get(index + 1) == Some(&quote) {
                index += 2;
                continue;
            }
            return index + 1;
        }
        index += 1;
    }
    bytes.len()
}

fn bracket_end(formula: &str, start: usize) -> usize {
    let bytes = formula.as_bytes();
    let mut depth = 0usize;
    for (index, byte) in bytes.iter().enumerate().skip(start) {
        match byte {
            b'[' => depth += 1,
            b']' => {
                depth -= 1;
                if depth == 0 {
                    return index + 1;
                }
            }
            _ => {}
        }
    }
    bytes.len()
}

/// A `'Sheet Name'!` or `Sheet1!` qualifier starting at `start`, with the index after `!`.
fn sheet_qualifier(formula: &str, start: usize) -> Option<(Qualifier, usize)> {
    let bytes = formula.as_bytes();
    let (raw, after_name) = if bytes[start] == b'\'' {
        let end = quoted_end(formula, start, b'\'');
        if end > bytes.len() || end <= start + 1 {
            return None;
        }
        (formula[start + 1..end - 1].replace("''", "'"), end)
    } else {
        let end = formula[start..]
            .char_indices()
            .find(|(_, ch)| !(is_formula_name_char(*ch) || *ch == ':'))
            .map_or(formula.len(), |(offset, _)| start + offset);
        if end == start {
            return None;
        }
        (formula[start..end].to_string(), end)
    };
    if bytes.get(after_name) != Some(&b'!') {
        return None;
    }
    // The path of an external workbook has a colon too: `'C:\[Book1.xlsx]Sheet1'!`.
    let qualifier = match raw.rsplit_once(':') {
        Some((first, last)) if !raw.contains('[') => {
            Qualifier::Span(first.to_string(), last.to_string())
        }
        _ => Qualifier::Sheet(raw),
    };
    Some((qualifier, after_name + 1))
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct Endpoint {
    pub(crate) value: u32,
    pub(crate) absolute: bool,
}

#[derive(Debug, Clone, Copy)]
pub(crate) enum Reference {
    Cells {
        first: (Endpoint, Endpoint),
        last: Option<(Endpoint, Endpoint)>,
    },
    Rows(Endpoint, Endpoint),
    Columns(Endpoint, Endpoint),
}

enum Retargeted {
    Unchanged,
    Moved(Reference),
    Deleted,
}

fn parse_column(formula: &str, start: usize) -> Option<(Endpoint, usize)> {
    let bytes = formula.as_bytes();
    let mut index = start;
    let absolute = bytes.get(index) == Some(&b'$');
    if absolute {
        index += 1;
    }
    let letters = index;
    while index < bytes.len() && bytes[index].is_ascii_alphabetic() && index - letters < 3 {
        index += 1;
    }
    if index == letters || bytes.get(index).is_some_and(u8::is_ascii_alphabetic) {
        return None;
    }
    let mut value = 0u32;
    for byte in &bytes[letters..index] {
        value = value * 26 + u32::from(byte.to_ascii_uppercase() - b'A' + 1);
    }
    (value <= ExcelLimits::MAX_COLUMN_INDEX).then_some((Endpoint { value, absolute }, index))
}

fn parse_row(formula: &str, start: usize) -> Option<(Endpoint, usize)> {
    let bytes = formula.as_bytes();
    let mut index = start;
    let absolute = bytes.get(index) == Some(&b'$');
    if absolute {
        index += 1;
    }
    let digits = index;
    while index < bytes.len() && bytes[index].is_ascii_digit() {
        index += 1;
    }
    if index == digits {
        return None;
    }
    let value = formula[digits..index].parse::<u32>().ok()?;
    (1..=ExcelLimits::MAX_ROW_INDEX)
        .contains(&value)
        .then_some((Endpoint { value, absolute }, index))
}

fn parse_cell(formula: &str, start: usize) -> Option<((Endpoint, Endpoint), usize)> {
    let (column, after_column) = parse_column(formula, start)?;
    let (row, after_row) = parse_row(formula, after_column)?;
    Some(((column, row), after_row))
}

fn reference_ends_here(formula: &str, index: usize) -> bool {
    formula[index..]
        .chars()
        .next()
        .is_none_or(|ch| !(is_formula_name_char(ch) || matches!(ch, '(' | '!' | '$')))
}

fn parse_reference(formula: &str, start: usize) -> Option<(Reference, usize)> {
    let bytes = formula.as_bytes();
    if let Some((first, after_first)) = parse_cell(formula, start) {
        if bytes.get(after_first) == Some(&b':')
            && let Some((last, after_last)) = parse_cell(formula, after_first + 1)
            && reference_ends_here(formula, after_last)
        {
            return Some((
                Reference::Cells {
                    first,
                    last: Some(last),
                },
                after_last,
            ));
        }
        if reference_ends_here(formula, after_first) {
            return Some((Reference::Cells { first, last: None }, after_first));
        }
        return None;
    }
    if let Some((first, after_first)) = parse_column(formula, start)
        && bytes.get(after_first) == Some(&b':')
        && let Some((last, after_last)) = parse_column(formula, after_first + 1)
        && reference_ends_here(formula, after_last)
    {
        return Some((Reference::Columns(first, last), after_last));
    }
    if let Some((first, after_first)) = parse_row(formula, start)
        && bytes.get(after_first) == Some(&b':')
        && let Some((last, after_last)) = parse_row(formula, after_first + 1)
        && reference_ends_here(formula, after_last)
    {
        return Some((Reference::Rows(first, last), after_last));
    }
    None
}

/// Moves a `first..=last` span on the edited axis.
fn retarget_span(
    first: u32,
    last: u32,
    shift: StructuralShift,
    max: u32,
    is_range: bool,
) -> Option<(u32, u32)> {
    let (low, high) = (first.min(last), first.max(last));
    if shift.insert {
        if is_range && shift.grows(low, high) {
            return Some((low, high.saturating_add(shift.count).min(max)));
        }
        let new_low = shift.shift_index(low)?;
        let new_high = match shift.shift_index(high) {
            Some(value) => value,
            None if is_range => max,
            None => return None,
        };
        // An end that stays can be before a start that moved.
        return Some((new_low, new_high.max(new_low)));
    }
    let deleted_last = shift.first + shift.count - 1;
    if low >= shift.first && high <= deleted_last {
        return None;
    }
    let new_low = if low < shift.first {
        low
    } else if low <= deleted_last {
        shift.first
    } else {
        low - shift.count
    };
    let new_high = if high < shift.first {
        high
    } else if high <= deleted_last {
        shift.first - 1
    } else {
        high - shift.count
    };
    Some((new_low, new_high))
}

impl Reference {
    /// The first and the last row or column, unless the reference spans the whole axis.
    fn ends_on(&self, axis: StructuralAxis) -> Option<(Endpoint, Endpoint)> {
        match (*self, axis) {
            (Reference::Cells { first, last }, StructuralAxis::Rows) => {
                Some((first.1, last.unwrap_or(first).1))
            }
            (Reference::Cells { first, last }, StructuralAxis::Columns) => {
                Some((first.0, last.unwrap_or(first).0))
            }
            (Reference::Rows(first, last), StructuralAxis::Rows)
            | (Reference::Columns(first, last), StructuralAxis::Columns) => Some((first, last)),
            _ => None,
        }
    }

    /// The retargeted reference of a defined name.
    fn retarget_in_name(&self, shift: &impl ReferenceShift) -> Result<Retargeted, RetargetBlocker> {
        let is_absolute = |axis| {
            self.ends_on(axis)
                .is_none_or(|(first, last)| first.absolute && last.absolute)
        };
        let (axis, other_axis) = match shift.axis() {
            StructuralAxis::Rows => (StructuralAxis::Rows, StructuralAxis::Columns),
            StructuralAxis::Columns => (StructuralAxis::Columns, StructuralAxis::Rows),
        };
        // Only the band of a shift asks for the place on the other axis.
        if is_absolute(axis) && (shift.band().is_none() || is_absolute(other_axis)) {
            return Ok(self.retarget(shift));
        }
        let stays = |end: Endpoint| {
            !end.absolute || shift.span(end.value, end.value, true) == Some((end.value, end.value))
        };
        // Cells that shift do not move whole rows or columns.
        let is_whole = shift.band().is_some() && !matches!(self, Reference::Cells { .. });
        match self.ends_on(axis) {
            Some((first, last)) if !is_whole && !(stays(first) && stays(last)) => {
                Err(RetargetBlocker::RelativeReference)
            }
            _ => Ok(Retargeted::Unchanged),
        }
    }

    fn retarget(&self, shift: &impl ReferenceShift) -> Retargeted {
        let (axis, band) = (shift.axis(), shift.band());
        let pick = |cell: &(Endpoint, Endpoint)| match axis {
            StructuralAxis::Rows => cell.1,
            StructuralAxis::Columns => cell.0,
        };
        let cross = |cell: &(Endpoint, Endpoint)| match axis {
            StructuralAxis::Rows => cell.0.value,
            StructuralAxis::Columns => cell.1.value,
        };
        let (first, last, is_range) = match self {
            Reference::Cells { first, last } => {
                let (a, b) = (cross(first), last.as_ref().map_or(cross(first), cross));
                let is_inside =
                    band.is_none_or(|(first, last)| first <= a.min(b) && a.max(b) <= last);
                if !is_inside {
                    return Retargeted::Unchanged;
                }
                (
                    pick(first),
                    last.as_ref().map_or(pick(first), pick),
                    last.is_some(),
                )
            }
            // Whole-row and whole-column references span the other axis entirely.
            Reference::Rows(first, last) if axis == StructuralAxis::Rows && band.is_none() => {
                (*first, *last, true)
            }
            Reference::Columns(first, last)
                if axis == StructuralAxis::Columns && band.is_none() =>
            {
                (*first, *last, true)
            }
            _ => return Retargeted::Unchanged,
        };
        let Some((low, high)) = shift.span(first.value, last.value, is_range) else {
            return Retargeted::Deleted;
        };
        let (new_first, new_last) = if first.value <= last.value {
            (low, high)
        } else {
            (high, low)
        };
        if new_first == first.value && new_last == last.value {
            return Retargeted::Unchanged;
        }
        let with = |endpoint: Endpoint, value: u32| Endpoint { value, ..endpoint };
        let place = |cell: (Endpoint, Endpoint), value: u32| match axis {
            StructuralAxis::Rows => (cell.0, with(cell.1, value)),
            StructuralAxis::Columns => (with(cell.0, value), cell.1),
        };
        Retargeted::Moved(match *self {
            Reference::Cells {
                first: cell,
                last: None,
            } => Reference::Cells {
                first: place(cell, new_first),
                last: None,
            },
            Reference::Cells {
                first: cell,
                last: Some(last_cell),
            } => Reference::Cells {
                first: place(cell, new_first),
                last: Some(place(last_cell, new_last)),
            },
            Reference::Rows(a, b) => Reference::Rows(with(a, new_first), with(b, new_last)),
            Reference::Columns(a, b) => Reference::Columns(with(a, new_first), with(b, new_last)),
        })
    }

    pub(crate) fn render(&self) -> String {
        let mut text = String::with_capacity(12);
        let push = |text: &mut String, ends: [Option<Endpoint>; 2]| {
            let [column, row] = ends;
            if let Some(Endpoint { value, absolute }) = column {
                push_column(text, value, absolute);
            }
            if let Some(Endpoint { value, absolute }) = row {
                push_row(text, value, absolute);
            }
        };
        let (first, last) = match *self {
            Reference::Cells { first, last } => {
                let ends = |cell: (Endpoint, Endpoint)| [Some(cell.0), Some(cell.1)];
                (ends(first), last.map(ends))
            }
            Reference::Rows(first, last) => ([None, Some(first)], Some([None, Some(last)])),
            Reference::Columns(first, last) => ([Some(first), None], Some([Some(last), None])),
        };
        push(&mut text, first);
        if let Some(last) = last {
            text.push(':');
            push(&mut text, last);
        }
        text
    }
}

impl StructuralShift {
    /// Whether the shift moves whole rows or columns rather than a band of cells.
    pub fn is_whole(self) -> bool {
        self.band.is_none()
    }

    /// Whether a span of the other axis lies inside the shifted band.
    pub fn band_contains(self, first: u32, last: u32) -> bool {
        self.band
            .is_none_or(|(band_first, band_last)| band_first <= first && last <= band_last)
    }

    /// Whether the shift can move the index: it is not before the shifted cells nor after the
    /// last one that the shift touches.
    fn can_move(self, index: u32) -> bool {
        index >= self.first
            && self
                .until
                .is_none_or(|until| index.saturating_add(self.count) <= until)
    }

    /// Whether a span is all of the data that the insertion adds to at its end.
    fn grows(self, low: u32, high: u32) -> bool {
        self.insert && self.grows_from == Some(low) && high.checked_add(1) == Some(self.first)
    }

    /// A rectangle's span on this shift's axis.
    fn along_span(self, rect: crate::Rect) -> (u32, u32) {
        match self.axis {
            StructuralAxis::Rows => (rect.row_first, rect.row_last),
            StructuralAxis::Columns => (rect.col_first, rect.col_last),
        }
    }

    /// Whether a rectangle has cells from `first` onward, up to the last one that the shift
    /// touches.
    fn overlaps_along(self, rect: crate::Rect) -> bool {
        let (first, last) = self.along_span(rect);
        last >= self.first && self.until.is_none_or(|until| first <= until)
    }

    /// A rectangle's span on the other axis.
    fn cross_span(self, rect: crate::Rect) -> (u32, u32) {
        match self.axis {
            StructuralAxis::Rows => (rect.col_first, rect.col_last),
            StructuralAxis::Columns => (rect.row_first, rect.row_last),
        }
    }

    /// Whether the shifted cells (the band from `first` onward along the axis) include part of the
    /// rectangle.
    pub fn reaches(self, rect: crate::Rect) -> bool {
        let (cross_first, cross_last) = self.cross_span(rect);
        self.overlaps_along(rect)
            && self.band.is_none_or(|(band_first, band_last)| {
                cross_first <= band_last && band_first <= cross_last
            })
    }

    /// Whether a banded shift cuts through a rectangle: the rectangle reaches the shifted cells
    /// but extends past the band, so part of it would move and part would not.
    pub fn cuts(self, rect: crate::Rect) -> bool {
        let Some((band_first, band_last)) = self.band else {
            return false;
        };
        let (cross_first, cross_last) = self.cross_span(rect);
        cross_first <= band_last
            && band_first <= cross_last
            && !(band_first <= cross_first && cross_last <= band_last)
            && self.overlaps_along(rect)
    }

    /// The last row or column index on this shift's axis.
    pub fn axis_max(self) -> u32 {
        match self.axis {
            StructuralAxis::Rows => ExcelLimits::MAX_ROW_INDEX,
            StructuralAxis::Columns => ExcelLimits::MAX_COLUMN_INDEX,
        }
    }

    /// Where a row or column index lands, or `None` when it is deleted or pushed off the grid.
    pub fn shift_index(self, value: u32) -> Option<u32> {
        if value < self.first {
            Some(value)
        } else if self.insert {
            if !self.can_move(value) {
                return Some(value);
            }
            value
                .checked_add(self.count)
                .filter(|moved| *moved <= self.axis_max())
        } else if value < self.first + self.count {
            None
        } else {
            Some(value - self.count)
        }
    }

    /// Where a cell lands, or `None` when its row or column is deleted or pushed off the grid.
    pub fn shift_cell(self, (row, col): (u32, u32)) -> Option<(u32, u32)> {
        let cross = match self.axis {
            StructuralAxis::Rows => col,
            StructuralAxis::Columns => row,
        };
        if !self.band_contains(cross, cross) {
            return Some((row, col));
        }
        match self.axis {
            StructuralAxis::Rows => self.shift_index(row).map(|row| (row, col)),
            StructuralAxis::Columns => self.shift_index(col).map(|col| (row, col)),
        }
    }

    /// Moves a rectangle as Excel moves a range: inserted spans expand it, deleted spans shrink
    /// it, and `None` means the whole rectangle was deleted.
    pub fn shift_rect(self, rect: crate::Rect) -> Option<crate::Rect> {
        let is_cell = rect.row_first == rect.row_last && rect.col_first == rect.col_last;
        let shift = Self {
            grows_from: self.grows_from.filter(|_| !is_cell),
            ..self
        };
        shift.shift_rule_rect(rect)
    }

    /// `shift_rect` for the cells of a validation or conditional format. One that is on the only
    /// data row of a table is on its new rows too, although it is a single cell.
    pub fn shift_rule_rect(self, rect: crate::Rect) -> Option<crate::Rect> {
        let (cross_first, cross_last) = self.cross_span(rect);
        if !self.band_contains(cross_first, cross_last) {
            return Some(rect);
        }
        let max = self.axis_max();
        match self.axis {
            StructuralAxis::Rows => retarget_span(rect.row_first, rect.row_last, self, max, true)
                .map(|(row_first, row_last)| crate::Rect {
                    row_first,
                    row_last,
                    ..rect
                }),
            StructuralAxis::Columns => {
                retarget_span(rect.col_first, rect.col_last, self, max, true).map(
                    |(col_first, col_last)| crate::Rect {
                        col_first,
                        col_last,
                        ..rect
                    },
                )
            }
        }
    }

    /// Moves a rectangle that a banded shift may cut, as Excel splits a multi-area range: the
    /// parts outside the band stay and the part inside it moves. An uncut rectangle moves as
    /// `shift_rect`; an empty result means the whole rectangle was deleted.
    pub fn shift_rect_split(self, rect: crate::Rect) -> Vec<crate::Rect> {
        self.split_rect(rect, Self::shift_rect)
    }

    /// `shift_rect_split` for the cells of a validation or conditional format.
    pub fn shift_rule_rect_split(self, rect: crate::Rect) -> Vec<crate::Rect> {
        self.split_rect(rect, Self::shift_rule_rect)
    }

    fn split_rect(
        self,
        rect: crate::Rect,
        shift_rect: impl Fn(Self, crate::Rect) -> Option<crate::Rect>,
    ) -> Vec<crate::Rect> {
        self.parts(rect)
            .into_iter()
            .filter_map(|part| shift_rect(self, part))
            .collect()
    }

    /// The parts of a rectangle that move as a whole or stay as a whole: the rectangle itself
    /// unless a banded shift cuts it.
    pub fn parts(self, rect: crate::Rect) -> Vec<crate::Rect> {
        let Some((band_first, band_last)) = self.band.filter(|_| self.cuts(rect)) else {
            return vec![rect];
        };
        let (cross_first, cross_last) = self.cross_span(rect);
        [
            (cross_first, band_first - 1),
            (cross_first.max(band_first), cross_last.min(band_last)),
            (band_last + 1, cross_last),
        ]
        .into_iter()
        .filter(|(first, last)| first <= last)
        .map(|(first, last)| match self.axis {
            StructuralAxis::Rows => crate::Rect {
                col_first: first,
                col_last: last,
                ..rect
            },
            StructuralAxis::Columns => crate::Rect {
                row_first: first,
                row_last: last,
                ..rect
            },
        })
        .collect()
    }

    /// Whether a deletion removes part, but not all, of the rectangle's span on this axis.
    pub fn partially_deletes(self, rect: crate::Rect) -> bool {
        let (cross_first, cross_last) = self.cross_span(rect);
        if self.insert || !self.band_contains(cross_first, cross_last) {
            return false;
        }
        let (low, high) = match self.axis {
            StructuralAxis::Rows => (rect.row_first, rect.row_last),
            StructuralAxis::Columns => (rect.col_first, rect.col_last),
        };
        let last = self.first + self.count - 1;
        let overlaps = low <= last && self.first <= high;
        let contained = low >= self.first && high <= last;
        overlaps && !contained
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn rows(first: u32, count: u32, insert: bool) -> StructuralShift {
        StructuralShift {
            axis: StructuralAxis::Rows,
            first,
            count,
            insert,
            band: None,
            until: None,
            grows_from: None,
        }
    }

    #[test]
    fn banded_shifts_move_only_references_inside_the_band() {
        let banded = StructuralShift {
            band: Some((2, 3)),
            until: None,
            grows_from: None,
            ..rows(5, 2, true)
        };
        for (before, after) in [
            ("B5+C9", "B7+C11"),
            ("A5+D9", "A5+D9"),
            ("SUM(B4:C6)", "SUM(B4:C8)"),
            ("SUM(A4:C6)", "SUM(A4:C6)"),
            ("SUM(5:6)+SUM(B:B)", "SUM(5:6)+SUM(B:B)"),
        ] {
            assert_eq!(retarget(before, banded), after, "{before}");
        }
        let rect = |row_first, row_last, col_first, col_last| crate::Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        };
        assert_eq!(banded.shift_rect(rect(5, 6, 1, 3)), Some(rect(5, 6, 1, 3)));
        assert_eq!(banded.shift_rect(rect(5, 6, 2, 3)), Some(rect(7, 8, 2, 3)));
        assert!(banded.cuts(rect(5, 6, 1, 3)));
        assert!(!banded.cuts(rect(1, 4, 1, 3)), "above the shifted cells");
        assert!(!banded.cuts(rect(5, 6, 4, 6)), "outside the band");
        assert_eq!(
            banded.shift_rect_split(rect(1, 6, 1, 4)),
            vec![rect(1, 6, 1, 1), rect(1, 8, 2, 3), rect(1, 6, 4, 4)],
        );
        assert_eq!(
            banded.shift_rect_split(rect(5, 6, 2, 3)),
            vec![rect(7, 8, 2, 3)]
        );
        assert_eq!(banded.shift_cell((5, 1)), Some((5, 1)));
        assert_eq!(banded.shift_cell((5, 2)), Some((7, 2)));
    }

    #[test]
    fn a_table_that_grows_takes_its_ranges_along() {
        // A row for a table with data in B3:C5 and a totals row, above an empty row and a note.
        let into_empty_row = StructuralShift {
            band: Some((2, 3)),
            until: Some(7),
            grows_from: Some(3),
            ..rows(6, 1, true)
        };
        for (before, after) in [
            ("SUM(B3:B5)", "SUM(B3:B6)"),
            ("SUM($C$3:$C$5)", "SUM($C$3:$C$6)"),
            ("SUM(B2:B5)", "SUM(B2:B5)"),
            ("SUM(B4:B5)", "SUM(B4:B5)"),
            ("SUM(A3:B5)", "SUM(A3:B5)"),
            ("B5+B6+B7+B8", "B5+B7+B7+B8"),
            ("SUM(B1:B9)", "SUM(B1:B9)"),
        ] {
            assert_eq!(retarget(before, into_empty_row), after, "{before}");
        }
        let rect = |row_first, row_last, col_first, col_last| crate::Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        };
        assert!(into_empty_row.reaches(rect(7, 9, 2, 2)));
        assert!(!into_empty_row.reaches(rect(8, 9, 2, 2)));
        assert_eq!(into_empty_row.shift_cell((8, 2)), Some((8, 2)));
        let one_row = StructuralShift {
            grows_from: Some(5),
            ..into_empty_row
        };
        let cell = rect(5, 5, 2, 2);
        assert_eq!(one_row.shift_rect(cell), Some(cell), "a cell is a cell");
        assert_eq!(one_row.shift_rule_rect(cell), Some(rect(5, 6, 2, 2)));
        assert_eq!(retarget("B5", one_row), "B5");
        assert_eq!(
            one_row.shift_rule_rect_split(rect(5, 5, 1, 4)),
            vec![rect(5, 5, 1, 4)],
            "a rule that reaches past the table keeps its cells"
        );
    }

    fn on_data(qualifier: Option<&str>) -> SheetMatch {
        match qualifier {
            None => SheetMatch::Edited,
            Some(name) if name.eq_ignore_ascii_case("Data") => SheetMatch::Edited,
            Some("Other" | "Q1") => SheetMatch::Other,
            Some(_) => SheetMatch::Unknown,
        }
    }

    #[test]
    fn rows_deleted_together_are_those_deleted_one_after_the_other() {
        for band in [None, Some((2, 4))] {
            for spans in [
                vec![(2, 2), (4, 5), (9, 12)],
                vec![(1, 3)],
                vec![(1, 1), (3, 3), (5, 5), (7, 7), (8, 8)],
            ] {
                let together = DeletedRows::new(band, spans.iter().copied());
                let one_by_one = spans.iter().rev().map(|(first, last)| StructuralShift {
                    band,
                    ..rows(*first, last - first + 1, false)
                });
                let one_by_one = one_by_one.collect::<Vec<_>>();
                for low in 1..15 {
                    for col in [2, 5] {
                        let cell = one_by_one
                            .iter()
                            .try_fold((low, col), |cell, shift| shift.shift_cell(cell));
                        assert_eq!(together.cell((low, col)), cell, "{spans:?} {low}");
                    }
                    for high in low..15 {
                        let span = one_by_one
                            .iter()
                            .try_fold((low, high), |(low, high), shift| {
                                ReferenceShift::span(shift, low, high, true)
                            });
                        assert_eq!(
                            together.span(low, high, true),
                            span,
                            "{spans:?} {low}:{high}"
                        );
                        let formula = format!("B{low}:$C${high}+E{low}+{low}:{high}+D{high}");
                        let expected = one_by_one
                            .iter()
                            .fold(formula.clone(), |text, shift| retarget(&text, *shift));
                        let result =
                            retarget_formula_references(&formula, together.clone(), false, on_data);
                        assert_eq!(result, Ok(expected), "{formula} {spans:?}");
                    }
                }
            }
        }
    }

    fn retarget(formula: &str, shift: StructuralShift) -> String {
        retarget_formula_references(formula, shift, false, on_data).expect(formula)
    }

    #[test]
    fn row_inserts_move_and_expand_references() {
        let insert = rows(5, 2, true);
        for (before, after) in [
            ("A4+A5", "A4+A7"),
            ("SUM($B$3:$B$9)", "SUM($B$3:$B$11)"),
            ("SUM(B5:B9)", "SUM(B7:B11)"),
            ("Data!C10*'data'!C1", "Data!C12*'data'!C1"),
            ("Other!A9+'Q1'!A9", "Other!A9+'Q1'!A9"),
            ("SUM(5:6)+SUM(A:A)", "SUM(7:8)+SUM(A:A)"),
            ("\"A9\"&LOG10(A9)", "\"A9\"&LOG10(A11)"),
            ("[1]Data!A9+Table1[A9]", "[1]Data!A9+Table1[A9]"),
            ("SUM(A1:A1048576)", "SUM(A1:A1048576)"),
            ("A1048575", "#REF!"),
            ("Data!Total+A9", "Data!Total+A11"),
        ] {
            assert_eq!(retarget(before, insert), after, "{before}");
        }
    }

    #[test]
    fn row_deletes_shrink_and_invalidate_references() {
        let delete = rows(5, 3, false);
        for (before, after) in [
            ("A4+A8", "A4+A5"),
            ("A6", "#REF!"),
            ("SUM(A5:A7)", "SUM(#REF!)"),
            ("Data!A6+'Data'!A5:A7", "Data!#REF!+'Data'!#REF!"),
            ("SUM(A3:A10)", "SUM(A3:A7)"),
            ("SUM(A6:A10)", "SUM(A5:A7)"),
            ("SUM(A2:A6)", "SUM(A2:A4)"),
            ("SUM(9:12)", "SUM(6:9)"),
        ] {
            assert_eq!(retarget(before, delete), after, "{before}");
        }
    }

    #[test]
    fn column_shifts_move_column_endpoints_only() {
        let insert = StructuralShift {
            axis: StructuralAxis::Columns,
            first: 2,
            count: 1,
            insert: true,
            band: None,
            until: None,
            grows_from: None,
        };
        assert_eq!(
            retarget("A1+B1+SUM(B:C)+SUM(1:2)", insert),
            "A1+C1+SUM(C:D)+SUM(1:2)"
        );
        assert_eq!(retarget("$XFD$1", insert), "#REF!");
    }

    #[test]
    fn rects_and_cells_shift_with_the_edit() {
        use crate::Rect;
        let rect = |row_first, row_last| Rect {
            row_first,
            row_last,
            col_first: 2,
            col_last: 3,
        };
        assert_eq!(rows(5, 2, true).shift_rect(rect(3, 6)), Some(rect(3, 8)));
        assert_eq!(rows(5, 2, true).shift_rect(rect(5, 5)), Some(rect(7, 7)));
        assert_eq!(rows(5, 2, false).shift_rect(rect(5, 6)), None);
        assert_eq!(rows(5, 2, false).shift_rect(rect(4, 9)), Some(rect(4, 7)));
        assert!(rows(5, 2, false).partially_deletes(rect(4, 5)));
        assert!(!rows(5, 2, false).partially_deletes(rect(5, 6)));
        assert_eq!(rows(5, 2, false).shift_cell((6, 1)), None);
        assert_eq!(rows(5, 2, false).shift_cell((9, 1)), Some((7, 1)));
        assert_eq!(rows(5, 2, true).shift_cell((1_048_576, 1)), None);
    }

    #[test]
    fn new_table_columns_take_unused_names() {
        let existing = [
            "Left".to_string(),
            "column1".to_string(),
            "Column3".to_string(),
        ];
        assert_eq!(
            new_table_column_names(&existing, 3),
            ["Column2", "Column4", "Column5"]
        );
    }

    #[test]
    fn blocked_formulas_are_reported() {
        assert_eq!(
            retarget_formula_references("Missing!A9", rows(5, 1, true), false, on_data),
            Err(RetargetBlocker::UnknownSheet("Missing".to_string()))
        );
    }

    #[test]
    fn three_dimensional_references_stay() {
        // The other worksheets of the span do not change.
        for formula in ["SUM(Data:Other!A9)", "SUM('Data:Q1 Data'!$A$5:$B$9)"] {
            assert_eq!(retarget(formula, rows(5, 1, true)), formula);
            assert_eq!(retarget(formula, rows(9, 1, false)), formula);
        }
        assert_eq!(
            retarget("SUM(Data:Data!A9)+Data!A9", rows(5, 1, true)),
            "SUM(Data:Data!A10)+Data!A10"
        );
    }

    #[test]
    fn relative_parts_of_names_stay() {
        let in_name = |formula, shift: StructuralShift| {
            retarget_formula_references(formula, shift, true, on_data)
        };
        let columns = StructuralShift {
            axis: StructuralAxis::Columns,
            ..rows(5, 1, true)
        };
        let band = StructuralShift {
            band: Some((1, 3)),
            ..rows(5, 1, true)
        };
        for (before, shift, after) in [
            ("Data!$A$9+Data!A1", rows(5, 1, true), "Data!$A$10+Data!A1"),
            (
                "Data!A9+Data!A1048576",
                rows(5, 1, true),
                "Data!A9+Data!A1048576",
            ),
            ("Data!A9:B12", rows(9, 9, false), "Data!A9:B12"),
            ("Data!$H9+Data!H$9", rows(5, 1, true), "Data!$H9+Data!H$10"),
            ("Data!$H9+Data!H$9", columns, "Data!$I9+Data!H$9"),
            (
                "SUM(Data!8:9)+SUM(Data!$8:$9)",
                rows(5, 1, true),
                "SUM(Data!8:9)+SUM(Data!$9:$10)",
            ),
            ("SUM(Data!A$1:A9)", rows(5, 1, true), "SUM(Data!A$1:A9)"),
            ("Data!$A$9+Data!A$1", band, "Data!$A$10+Data!A$1"),
            ("SUM(Data!8:$9)", band, "SUM(Data!8:$9)"),
        ] {
            assert_eq!(in_name(before, shift).as_deref(), Ok(after), "{before}");
        }
        // The cell that uses the name decides whether these are in the way.
        for (formula, shift) in [
            ("SUM(Data!A$9:A12)", rows(5, 1, true)),
            ("SUM(Data!A$5:A12)", rows(5, 1, false)),
            ("Data!A$9", band),
        ] {
            assert_eq!(
                in_name(formula, shift),
                Err(RetargetBlocker::RelativeReference),
                "{formula}"
            );
        }
    }
}
