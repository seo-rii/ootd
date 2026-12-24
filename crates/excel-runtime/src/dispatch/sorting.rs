//! `Range.Sort` and the `Sort` objects of worksheets, filters, and tables.
//!
//! Only visible rows change places, and their cells take their formats along. A relative reference
//! follows the row that its formula goes to, unless it names a worksheet: Excel leaves those as
//! they are, the formula's own worksheet included.

use super::super::calc::{TextKey, move_formula_references};
use super::super::{
    ExcelRuntime, RuntimeObjectKind, XL_CREATOR_CODE, XL_GUESS, XL_NO, XL_PINYIN,
    XL_SORT_ASCENDING, XL_SORT_COLUMNS, XL_SORT_DESCENDING, XL_SORT_LABELS, XL_SORT_NORMAL,
    XL_SORT_ROWS, XL_SORT_TEXT_AS_NUMBERS, XL_SORT_VALUES, XL_STROKE, XL_YES,
    coerce_optional_bool_arg, om_value_is_omitted, parse_rect_a1,
};
use super::arguments::{
    Place, argument, at_most, bool_arg, integer_arg, no_arguments, number, position, refused,
};
use super::looks::LookPart;
use excel_model::{
    ArrayFormula, ArrayKind, CellData, DEFAULT_STYLE, IconChoice, SortBy, SortDraft, SortHeader,
    SortKey, SortPlace, SortState, WorksheetData,
};
use office_common::{
    CellValue, OmError, OmErrorCode, OmResult, OmValue, Rect, SheetId, WorkbookHandle,
};
use std::cmp::Ordering;
use std::collections::{BTreeMap, BTreeSet};

/// `XlSortOn`.
const SORT_ON_VALUES: i32 = 0;
const SORT_ON_CELL_COLOR: i32 = 1;
const SORT_ON_FONT_COLOR: i32 = 2;
const SORT_ON_ICON: i32 = 3;
const SORT_ON: [i32; 4] = [
    SORT_ON_VALUES,
    SORT_ON_CELL_COLOR,
    SORT_ON_FONT_COLOR,
    SORT_ON_ICON,
];

/// A new key by what `SortOn` says. A color or an icon is set later.
fn sort_by(sort_on: i32) -> SortBy {
    match sort_on {
        SORT_ON_CELL_COLOR => SortBy::CellColor(None),
        SORT_ON_FONT_COLOR => SortBy::FontColor(None),
        SORT_ON_ICON => SortBy::Icon(IconChoice::NONE),
        _ => SortBy::Value,
    }
}

fn sort_on(by: &SortBy) -> i32 {
    match by {
        SortBy::Value => SORT_ON_VALUES,
        SortBy::CellColor(_) => SORT_ON_CELL_COLOR,
        SortBy::FontColor(_) => SORT_ON_FONT_COLOR,
        SortBy::Icon(_) => SORT_ON_ICON,
    }
}

/// What an object stands for among the sort orders of a worksheet. A field is the one that has
/// this place now, counted from zero.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum SortPart {
    Sort(SortPlace),
    Fields(SortPlace),
    Field(SortPlace, usize),
}

impl SortPart {
    fn name(self) -> &'static str {
        match self {
            Self::Sort(_) => "Sort",
            Self::Fields(_) => "SortFields",
            Self::Field(..) => "SortField",
        }
    }

    fn place(self) -> SortPlace {
        match self {
            Self::Sort(place) | Self::Fields(place) | Self::Field(place, _) => place,
        }
    }
}

/// A value of a sort key, in the order that ascending keys have. Blank cells come last in either
/// order, so they are none of these.
#[derive(Debug, Clone, PartialEq, PartialOrd)]
enum KeyValue {
    /// A place in a custom list, or whether a cell lacks the color or the icon of the key.
    Listed(usize),
    Number(f64),
    Text(TextKey),
    Bool(bool),
    /// All errors are equal.
    Error,
}

/// Sorts the rows, or the columns, of some cells.
struct Sorter<'a> {
    worksheet: &'a WorksheetData,
    draft: &'a SortDraft,
    /// The lines with the color or the icon of each key that is about one, by the key's place.
    with_looks: BTreeMap<usize, BTreeSet<u32>>,
}

impl Sorter<'_> {
    fn cell(&self, line: u32, across: u32) -> (u32, u32) {
        if self.draft.sorts_columns {
            (across, line)
        } else {
            (line, across)
        }
    }

    fn key_value(&self, index: usize, key: &SortKey, line: u32) -> Option<KeyValue> {
        if let Some(lines) = self.with_looks.get(&index) {
            return Some(KeyValue::Listed(usize::from(!lines.contains(&line))));
        }
        let range = key.condition.range;
        let across = if self.draft.sorts_columns {
            range.row_first
        } else {
            range.col_first
        };
        let value = &self.worksheet.cells.get(&self.cell(line, across))?.value;
        let text = value.as_text();
        if let Some(list) = &key.condition.custom_list {
            let shown = match value {
                CellValue::Number(number) => number.to_string(),
                _ => text.unwrap_or_default().trim().to_lowercase(),
            };
            let place = list
                .split(',')
                .position(|item| item.trim().to_lowercase() == shown);
            if let Some(place) = place {
                return Some(KeyValue::Listed(place));
            }
        }
        if let Some(text) = text {
            if key.text_as_numbers
                && let Ok(number) = text.trim().parse::<f64>()
            {
                return Some(KeyValue::Number(number));
            }
            return Some(KeyValue::Text(TextKey::new(
                text,
                self.draft.case_sensitive,
            )));
        }
        match value {
            CellValue::Number(number) => Some(KeyValue::Number(*number)),
            CellValue::Bool(value) => Some(KeyValue::Bool(*value)),
            CellValue::Error(_) => Some(KeyValue::Error),
            _ => None,
        }
    }

    /// The visible lines of some cells in their old and their new order.
    fn order(&self, first: u32, last: u32) -> (Vec<u32>, Vec<u32>) {
        let is_hidden = |line: &u32| {
            if self.draft.sorts_columns {
                self.worksheet.column_layout(*line).hidden
            } else {
                self.worksheet.row_layout(*line).hidden
            }
        };
        let lines = (first..=last)
            .filter(|line| !is_hidden(line))
            .collect::<Vec<_>>();
        let mut sorted = lines
            .iter()
            .map(|line| {
                let values = self
                    .draft
                    .keys
                    .iter()
                    .enumerate()
                    .map(|(index, key)| self.key_value(index, key, *line))
                    .collect::<Vec<_>>();
                (values, *line)
            })
            .collect::<Vec<_>>();
        sorted.sort_by(|(left, _), (right, _)| {
            self.draft
                .keys
                .iter()
                .zip(left.iter().zip(right))
                .map(|(key, values)| match values {
                    (None, None) => Ordering::Equal,
                    (None, Some(_)) => Ordering::Greater,
                    (Some(_), None) => Ordering::Less,
                    (Some(left), Some(right)) => {
                        let ordering = left.partial_cmp(right).unwrap_or(Ordering::Equal);
                        if key.condition.descending {
                            ordering.reverse()
                        } else {
                            ordering
                        }
                    }
                })
                .find(|ordering| ordering.is_ne())
                .unwrap_or(Ordering::Equal)
        });
        (lines, sorted.into_iter().map(|(_, line)| line).collect())
    }

    /// The cells that change when these lines take the places of the others.
    fn moved_cells(
        &self,
        places: &[u32],
        sources: &[u32],
        (first, last): (u32, u32),
    ) -> BTreeMap<(u32, u32), Option<CellData>> {
        let worksheet = self.worksheet;
        let mut moved = BTreeMap::new();
        for (&place, &source) in places.iter().zip(sources).filter(|(to, from)| to != from) {
            for across in first..=last {
                let (from, to) = (self.cell(source, across), self.cell(place, across));
                let mut cell = worksheet.cells.get(&from).cloned();
                if let Some(formula) = cell.as_mut().and_then(|cell| cell.formula.as_mut())
                    && !formula.is_r1c1
                {
                    formula.text = move_formula_references(
                        &formula.text,
                        i64::from(to.0) - i64::from(from.0),
                        i64::from(to.1) - i64::from(from.1),
                    );
                }
                // A cell that is not stored looks as its row or column says, wherever it goes.
                let style = worksheet.effective_style(from);
                if cell.is_none() && worksheet.inherited_style(to).unwrap_or(DEFAULT_STYLE) != style
                {
                    cell = Some(CellData {
                        value: CellValue::Blank,
                        formula: None,
                        style_id: Some(style),
                    });
                }
                if worksheet.cells.get(&to) != cell.as_ref() {
                    moved.insert(to, cell);
                }
            }
        }
        moved
    }

    /// The array formulas of single cells where these lines take the places of the others. Their
    /// cells are written anew also where the text of the formula is the same.
    fn moved_arrays(
        &self,
        places: &[u32],
        sources: &[u32],
        data: Rect,
        moved: &mut BTreeMap<(u32, u32), Option<CellData>>,
    ) -> OmResult<Vec<ArrayFormula>> {
        let worksheet = self.worksheet;
        let lines = sources.iter().zip(places).filter(|(from, to)| from != to);
        let targets = lines
            .map(|(from, to)| (*from, *to))
            .collect::<BTreeMap<_, _>>();
        let single = worksheet.single_cell_arrays(|range| {
            let (first, last) = self.lines(range);
            range.overlaps(&data) && targets.range(first..=last).next().is_some()
        })?;
        let mut arrays = Vec::with_capacity(single.len());
        for (from, kind) in single {
            let (line, across) = if self.draft.sorts_columns {
                (from.1, from.0)
            } else {
                from
            };
            let Some(&place) = targets.get(&line) else {
                continue;
            };
            let to = self.cell(place, across);
            for key in [from, to] {
                let cell = || worksheet.cells.get(&key).cloned();
                moved.entry(key).or_insert_with(cell);
            }
            arrays.push(ArrayFormula {
                anchor: to,
                kind: match kind {
                    ArrayKind::Fixed(_) => ArrayKind::Fixed(Rect::single_cell(to.0, to.1)),
                    ArrayKind::Dynamic(_) => ArrayKind::Dynamic(None),
                },
            });
        }
        Ok(arrays)
    }

    /// Whether the first line has headers, as far as the cells tell: it has text, and what comes
    /// after it has values of other kinds.
    fn has_headers(&self, rect: Rect) -> bool {
        let (first, last) = self.lines(rect);
        let (across_first, across_last) = self.across(rect);
        let value = |line: u32, across: u32| {
            let cell = self.worksheet.cells.get(&self.cell(line, across));
            cell.map(|cell| &cell.value)
        };
        first < last
            && (across_first..=across_last).any(|across| {
                value(first, across)
                    .and_then(CellValue::as_text)
                    .is_some_and(|text| !text.trim().is_empty())
            })
            && (first + 1..=last).any(|line| {
                (across_first..=across_last).any(|across| {
                    matches!(
                        value(line, across),
                        Some(CellValue::Number(_) | CellValue::Bool(_) | CellValue::Error(_))
                    )
                })
            })
    }

    fn lines(&self, rect: Rect) -> (u32, u32) {
        if self.draft.sorts_columns {
            (rect.col_first, rect.col_last)
        } else {
            (rect.row_first, rect.row_last)
        }
    }

    fn across(&self, rect: Rect) -> (u32, u32) {
        if self.draft.sorts_columns {
            (rect.row_first, rect.row_last)
        } else {
            (rect.col_first, rect.col_last)
        }
    }
}

/// The part of some cells that has rows, or columns, to sort.
fn without_headers(rect: Rect, draft: &SortDraft, has_headers: bool) -> Rect {
    let skipped = u32::from(has_headers);
    if draft.sorts_columns {
        Rect {
            col_first: rect.col_first + skipped,
            ..rect
        }
    } else {
        Rect {
            row_first: rect.row_first + skipped,
            ..rect
        }
    }
}

impl ExcelRuntime {
    /// Sorts cells as a draft says, and returns the part of them that could move.
    fn sort_cells(
        &mut self,
        place: Place,
        rect: Rect,
        draft: &SortDraft,
        label: &str,
    ) -> OmResult<Option<Rect>> {
        self.editable_workbook(place.workbook)?;
        let runtime = self.runtime_workbook(place.workbook)?;
        let worksheet = runtime.worksheet(place.sheet_id)?;
        let mut sorter = Sorter {
            worksheet,
            draft,
            with_looks: BTreeMap::new(),
        };
        for (index, key) in draft.keys.iter().enumerate() {
            // Only the column of a key counts, or its row when columns are sorted.
            let (first, last) = sorter.across(rect);
            let across = sorter.across(key.condition.range);
            if across.1 < first || across.0 > last {
                return Err(OmError::invalid_argument(format!(
                    "{label} Key{} must intersect the sorted range",
                    index + 1
                )));
            }
        }
        let last_cell = worksheet
            .cells
            .last_key_value()
            .map_or(rect.row_first, |((row, _), _)| (*row).max(rect.row_first));
        let rect = Rect {
            row_last: rect.row_last.min(last_cell),
            ..rect
        };
        let has_headers = match draft.header {
            SortHeader::Yes => true,
            SortHeader::No => false,
            SortHeader::Guess => sorter.has_headers(rect),
        };
        let data = without_headers(rect, draft, has_headers);
        let (first, last) = sorter.lines(data);
        if first >= last {
            return Ok(None);
        }
        for (index, key) in draft.keys.iter().enumerate() {
            if let Some(look) = self.look_of_order(place.workbook, &key.condition.by)? {
                let (across, _) = sorter.across(key.condition.range);
                let (row_first, col_first) = sorter.cell(first, across);
                let (row_last, col_last) = sorter.cell(last, across);
                let cells = Rect {
                    row_first,
                    row_last,
                    col_first,
                    col_last,
                };
                let lines = self.lines_with_look(place, cells, draft.sorts_columns, look)?;
                sorter.with_looks.insert(index, lines);
            }
        }
        let (places, sources) = sorter.order(first, last);
        let mut moved = sorter.moved_cells(&places, &sources, sorter.across(data));
        if moved.is_empty() {
            return Ok(Some(data));
        }
        let arrays = sorter.moved_arrays(&places, &sources, data, &mut moved)?;
        let sources = places.into_iter().zip(sources).collect::<BTreeMap<_, _>>();
        self.ensure_cells_can_be_sorted(place, data, draft.sorts_columns, &sources, label)?;
        let state = &mut self.runtime_workbook_mut(place.workbook)?.loaded.state;
        let mut changed = state.rearrange_cells_with_change(place.sheet_id, moved, arrays)?;
        // Links and notes go where their cells go.
        let targets = sources
            .iter()
            .filter(|(line, source)| line != source)
            .map(|(line, source)| (*source, *line))
            .collect::<BTreeMap<_, _>>();
        let new_cell = |(row, col): (u32, u32)| {
            if !data.contains(row, col) {
                None
            } else if draft.sorts_columns {
                Some((row, *targets.get(&col)?))
            } else {
                Some((*targets.get(&row)?, col))
            }
        };
        let worksheet = state.worksheet_data_for_sheet_mut(place.sheet_id)?;
        changed |= worksheet.move_notes(new_cell);
        changed |= worksheet.move_hyperlinks(|range| {
            let (row, col) = new_cell((range.row_first, range.col_first))?;
            Some(Rect {
                row_first: row,
                row_last: row + range.height() - 1,
                col_first: col,
                col_last: col + range.width() - 1,
            })
        });
        if changed {
            self.runtime_workbook_mut(place.workbook)?
                .mark_cells_moved();
        }
        self.finish_edit(place.workbook, changed)?;
        Ok(Some(data))
    }

    /// Refuses to sort cells that have something that would not move along. `sources` has the line
    /// that each line gets its cells from.
    fn ensure_cells_can_be_sorted(
        &self,
        place: Place,
        data: Rect,
        sorts_columns: bool,
        sources: &BTreeMap<u32, u32>,
        label: &str,
    ) -> OmResult<()> {
        let runtime = self.runtime_workbook(place.workbook)?;
        let worksheet = runtime.worksheet(place.sheet_id)?;
        let refuse = |what: &str| {
            Err(OmError::unsupported(format!(
                "{label} of cells with {what} is not supported"
            )))
        };
        let lines = |range: Rect| {
            if sorts_columns {
                (range.col_first, range.col_last)
            } else {
                (range.row_first, range.row_last)
            }
        };
        let is_moved = |range: Rect| {
            let (first, last) = lines(range);
            range.overlaps(&data)
                && sources
                    .range(first..=last)
                    .any(|(line, source)| line != source)
        };
        // Merged cells may stay when each line gets the cells of one that is merged alike.
        let owners = &worksheet.structural_owners;
        let mut merged = BTreeMap::<u32, BTreeSet<(u32, u32)>>::new();
        for range in owners
            .merged_ranges
            .iter()
            .filter(|range| is_moved(**range))
        {
            let (first, last) = lines(*range);
            if first != last {
                return refuse("merged cells");
            }
            merged.entry(first).or_default().insert(if sorts_columns {
                (range.row_first, range.row_last)
            } else {
                (range.col_first, range.col_last)
            });
        }
        if !merged.is_empty()
            && sources
                .iter()
                .any(|(line, source)| line != source && merged.get(line) != merged.get(source))
        {
            return refuse("merged cells of different sizes");
        }
        // A link goes along when all of it is on one line of the cells that are sorted.
        let is_apart = |range: Rect| {
            let (first, last) = lines(range);
            first != last
                || !data.contains(range.row_first, range.col_first)
                || !data.contains(range.row_last, range.col_last)
        };
        let mut links = worksheet.hyperlinks().iter();
        if links.any(|link| is_moved(link.range) && is_apart(link.range)) {
            return refuse("a link over several rows, columns, or cells that are not sorted");
        }
        Ok(())
    }

    /// The cells that `Range.Sort` sorts for a range, and whether they are known to be data only.
    fn sorted_range(&self, place: Place, rect: Rect) -> OmResult<(Rect, bool)> {
        let is_single = rect.width() == 1 && rect.height() == 1;
        let worksheet = self
            .runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?;
        if let Some(table) = worksheet.table_over(rect) {
            let inside = |rect: Rect| {
                table.range.contains(rect.row_first, rect.col_first)
                    && table.range.contains(rect.row_last, rect.col_last)
            };
            let rect = if is_single { table.range } else { rect };
            if !inside(rect) {
                return Err(OmError::unsupported(
                    "Range.Sort of a table together with cells around it is not supported",
                ));
            }
            let Some((first, last)) = table.data_rows() else {
                return Ok((rect, false));
            };
            let row_last = rect.row_last.min(last);
            return Ok(if rect.row_first < first {
                let data = Rect {
                    row_first: first.min(row_last),
                    row_last,
                    ..rect
                };
                (data, true)
            } else {
                (Rect { row_last, ..rect }, true)
            });
        }
        if is_single {
            let region = self.current_region_rect(place.workbook, place.sheet_id, rect)?;
            return Ok((region, false));
        }
        Ok((rect, false))
    }

    /// `Range.Sort(Key1, Order1, Key2, Type, Order2, Key3, Order3, Header, OrderCustom, MatchCase,
    /// Orientation, SortMethod, DataOption1, DataOption2, DataOption3)`.
    pub(crate) fn sort_range(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        rect: Rect,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        const LABEL: &str = "Range.Sort";
        at_most(LABEL, args, 15)?;
        let place = Place { workbook, sheet_id };
        let choice = |index: usize, default: i32, name: &str, supported: &[i32]| {
            Self::coerce_range_find_enum(
                args.get(index),
                default,
                &format!("{LABEL} {name}"),
                supported,
            )
        };
        choice(3, XL_SORT_VALUES, "Type", &[XL_SORT_VALUES, XL_SORT_LABELS])?;
        let header = choice(7, XL_NO, "Header", &[XL_YES, XL_NO, XL_GUESS])?;
        if let Some(list) = argument(args, 8)
            && integer_arg(list, "Range.Sort OrderCustom")? != 1
        {
            return Err(OmError::unsupported(
                "Range.Sort OrderCustom custom list offsets other than 1 are not implemented",
            ));
        }
        let case_sensitive = args
            .get(9)
            .map(|value| coerce_optional_bool_arg(value, false, "Range.Sort MatchCase"))
            .transpose()?
            .unwrap_or(false);
        // `xlSortColumns` sorts by the values of columns, from top to bottom, so rows move.
        let orientation = choice(
            10,
            XL_SORT_COLUMNS,
            "Orientation",
            &[XL_SORT_COLUMNS, XL_SORT_ROWS],
        )?;
        let method = choice(11, XL_PINYIN, "SortMethod", &[XL_PINYIN, XL_STROKE])?;
        let sorts_columns = orientation == XL_SORT_ROWS;

        // The places of each key, its order, and its data option among the arguments.
        let mut keys = Vec::new();
        for (name, [key, order, option]) in
            [("1", [0, 1, 12]), ("2", [2, 4, 13]), ("3", [5, 6, 14])]
        {
            let range = argument(args, key)
                .map(|value| self.sort_key_range(place, value, &format!("{LABEL} Key{name}")))
                .transpose()?;
            if range.is_none() && name != "1" {
                for (index, member) in [(order, "Order"), (option, "DataOption")] {
                    if argument(args, index).is_some() {
                        return Err(refused(
                            &format!("{LABEL} {member}{name}"),
                            &format!("requires Key{name}"),
                        ));
                    }
                }
                continue;
            }
            let descending = choice(
                order,
                XL_SORT_ASCENDING,
                &format!("Order{name}"),
                &[XL_SORT_ASCENDING, XL_SORT_DESCENDING],
            )? == XL_SORT_DESCENDING;
            let text_as_numbers = choice(
                option,
                XL_SORT_NORMAL,
                &format!("DataOption{name}"),
                &[XL_SORT_NORMAL, XL_SORT_TEXT_AS_NUMBERS],
            )? == XL_SORT_TEXT_AS_NUMBERS;
            keys.push((range, descending, text_as_numbers));
        }
        let (rect, is_data) = self.sorted_range(place, rect)?;
        let draft = SortDraft {
            range: Some(rect),
            keys: keys
                .into_iter()
                .map(|(range, descending, text_as_numbers)| SortKey {
                    text_as_numbers,
                    // Without a key, the first column or row is it.
                    ..SortKey::new(range.unwrap_or(rect), descending)
                })
                .collect(),
            header: match header {
                _ if is_data && !sorts_columns => SortHeader::No,
                XL_YES => SortHeader::Yes,
                XL_GUESS => SortHeader::Guess,
                _ => SortHeader::No,
            },
            case_sensitive,
            sorts_columns,
            by_stroke: method == XL_STROKE,
        };
        self.sort_cells(place, rect, &draft, LABEL)?;
        Ok(OmValue::Empty)
    }

    /// The range of a key, which is a `Range` or the text of a reference.
    fn sort_key_range(&self, place: Place, value: &OmValue, label: &str) -> OmResult<Rect> {
        match value {
            OmValue::Object(handle) => {
                let RuntimeObjectKind::Range {
                    workbook, range, ..
                } = self.runtime_object(*handle)?
                else {
                    return Err(OmError::type_mismatch(format!(
                        "{label} expects a Range object or A1 reference"
                    )));
                };
                let (sheet_id, rect) = Self::range_set_single_area(&range)?;
                if (workbook, sheet_id) != (place.workbook, place.sheet_id) {
                    return Err(refused(label, "must belong to the sorted worksheet"));
                }
                Ok(rect)
            }
            OmValue::Text(reference) => parse_rect_a1(reference)
                .map_err(|_| refused(label, "text must be an A1 range reference")),
            _ => Err(OmError::type_mismatch(format!(
                "{label} expects a Range object or A1 reference"
            ))),
        }
    }

    pub(super) fn sort_object(&mut self, place: Place, part: SortPart) -> OmValue {
        OmValue::Object(self.register_object(RuntimeObjectKind::Sort {
            workbook: place.workbook,
            sheet_id: place.sheet_id,
            part,
        }))
    }

    /// The order that is being put together, which starts as the one that was applied last.
    fn sort_draft(&self, place: Place, sorted: SortPlace) -> OmResult<SortDraft> {
        let worksheet = self
            .runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?;
        let owners = &worksheet.structural_owners;
        // A table or a filter that is gone has no order any more.
        let applied = match sorted {
            SortPlace::Worksheet => owners.sort_state.as_ref(),
            SortPlace::Filter => owners
                .auto_filter
                .as_ref()
                .ok_or_else(|| {
                    OmError::new(
                        OmErrorCode::NotFound,
                        "the worksheet has no filter any more",
                    )
                })?
                .sort_state
                .as_ref(),
            SortPlace::Table(table) => self
                .runtime_workbook(place.workbook)?
                .loaded
                .state
                .table(place.sheet_id, table)?
                .sort_state
                .as_ref(),
        };
        Ok(owners
            .sort_drafts
            .get(&sorted)
            .cloned()
            .or_else(|| applied.map(SortDraft::of))
            .unwrap_or_default())
    }

    /// A field that is being put together.
    pub(super) fn sort_key(
        &self,
        place: Place,
        sorted: SortPlace,
        index: usize,
    ) -> OmResult<SortKey> {
        let mut keys = self.sort_draft(place, sorted)?.keys;
        if index >= keys.len() {
            return Err(field_is_gone());
        }
        Ok(keys.swap_remove(index))
    }

    fn change_sort_draft<T>(
        &mut self,
        place: Place,
        sorted: SortPlace,
        change: impl FnOnce(&mut SortDraft) -> OmResult<T>,
    ) -> OmResult<T> {
        let mut draft = self.sort_draft(place, sorted)?;
        let result = change(&mut draft)?;
        self.editable_workbook(place.workbook)?
            .loaded
            .state
            .worksheet_data_for_sheet_mut(place.sheet_id)?
            .structural_owners
            .sort_drafts
            .insert(sorted, draft);
        Ok(result)
    }

    /// The cells that `Sort.Apply` sorts, and whether they are data only.
    fn sort_target(
        &self,
        place: Place,
        sorted: SortPlace,
        draft: &SortDraft,
    ) -> OmResult<Option<(Rect, bool)>> {
        let worksheet = self
            .runtime_workbook(place.workbook)?
            .worksheet(place.sheet_id)?;
        match sorted {
            SortPlace::Worksheet => {
                let range = draft.range.ok_or_else(|| {
                    OmError::invalid_state("Sort.Apply needs a range, which Sort.SetRange gives")
                })?;
                if worksheet.table_over(range).is_some() {
                    return self.sorted_range(place, range).map(Some);
                }
                Ok(Some((range, false)))
            }
            SortPlace::Filter => {
                let range = worksheet.auto_filter().map(|filter| filter.range);
                Ok(range.filter(|range| range.height() > 1).map(|range| {
                    let data = Rect {
                        row_first: range.row_first + 1,
                        ..range
                    };
                    (data, true)
                }))
            }
            SortPlace::Table(table) => Ok(self
                .runtime_workbook(place.workbook)?
                .loaded
                .state
                .table(place.sheet_id, table)?
                .data_range()
                .map(|range| (range, true))),
        }
    }

    fn apply_sort(&mut self, place: Place, sorted: SortPlace) -> OmResult<()> {
        let mut draft = self.sort_draft(place, sorted)?;
        if draft.keys.is_empty() {
            return Err(OmError::invalid_state(
                "Sort.Apply needs a key, which SortFields.Add gives",
            ));
        }
        let Some((rect, is_data)) = self.sort_target(place, sorted, &draft)? else {
            return Ok(());
        };
        if is_data {
            draft.header = SortHeader::No;
            draft.sorts_columns = false;
        }
        let Some(range) = self.sort_cells(place, rect, &draft, "Sort.Apply")? else {
            return Ok(());
        };
        let applied = SortState {
            range,
            conditions: draft.keys.into_iter().map(|key| key.condition).collect(),
            case_sensitive: draft.case_sensitive,
            sorts_columns: draft.sorts_columns,
            by_stroke: draft.by_stroke,
        };
        let state = &mut self.runtime_workbook_mut(place.workbook)?.loaded.state;
        match sorted {
            SortPlace::Table(table) => {
                state.table_mut(place.sheet_id, table)?.sort_state = Some(applied);
            }
            SortPlace::Worksheet => state
                .worksheet_data_for_sheet_mut(place.sheet_id)?
                .set_sort_state(Some(applied)),
            SortPlace::Filter => {
                let worksheet = state.worksheet_data_for_sheet_mut(place.sheet_id)?;
                if let Some(mut filter) = worksheet.auto_filter().cloned() {
                    filter.sort_state = Some(applied);
                    worksheet.set_auto_filter(Some(filter));
                }
            }
        }
        self.finish_edit(place.workbook, true)
    }

    pub(crate) fn dispatch_get_sort(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        part: SortPart,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let place = Place { workbook, sheet_id };
        let label = format!("{}.{member}", part.name());
        let sorted = part.place();
        let draft = self.sort_draft(place, sorted)?;
        let is_item = matches!(part, SortPart::Fields(_)) && matches!(member, "Item" | "_Default");
        let is_indexed = matches!(part, SortPart::Sort(_)) && member == "SortFields";
        if is_item || (is_indexed && !args.is_empty()) {
            let [index] = args else {
                return Err(OmError::invalid_argument(
                    "SortFields.Item takes one Index argument",
                ));
            };
            let index = position(index, "SortFields.Item Index", draft.keys.len())?;
            return Ok(self.sort_object(place, SortPart::Field(sorted, index)));
        }
        no_arguments(&label, args)?;
        match member {
            "Application" => return Ok(OmValue::Object(self.root_application())),
            "Creator" => return Ok(number(XL_CREATOR_CODE)),
            _ => {}
        }
        let unknown = || OmError::unsupported(format!("{label} is not implemented"));
        match part {
            SortPart::Sort(_) => match member {
                "SortFields" => Ok(self.sort_object(place, SortPart::Fields(sorted))),
                "Rng" => {
                    let target = match (sorted, draft.range) {
                        (SortPlace::Worksheet, range) => range,
                        _ => self
                            .sort_target(place, sorted, &draft)?
                            .map(|(range, _)| range),
                    };
                    Ok(target.map_or(OmValue::Empty, |rect| {
                        OmValue::Object(self.register_range_handle(workbook, sheet_id, rect).0)
                    }))
                }
                "Header" => Ok(number(match draft.header {
                    SortHeader::Guess => XL_GUESS,
                    SortHeader::Yes => XL_YES,
                    SortHeader::No => XL_NO,
                })),
                "MatchCase" => Ok(OmValue::Bool(draft.case_sensitive)),
                "Orientation" => Ok(number(if draft.sorts_columns {
                    XL_SORT_ROWS
                } else {
                    XL_SORT_COLUMNS
                })),
                "SortMethod" => Ok(number(if draft.by_stroke {
                    XL_STROKE
                } else {
                    XL_PINYIN
                })),
                "Parent" => match sorted {
                    SortPlace::Table(table) => Ok(self.table_object_of(place, table)),
                    _ => Ok(OmValue::Object(
                        self.register_worksheet_handle(workbook, sheet_id).0,
                    )),
                },
                _ => Err(unknown()),
            },
            SortPart::Fields(_) => match member {
                "Count" => Ok(number(draft.keys.len() as u32)),
                "Parent" => Ok(self.sort_object(place, SortPart::Sort(sorted))),
                _ => Err(unknown()),
            },
            SortPart::Field(_, index) => {
                let key = draft.keys.get(index).ok_or_else(field_is_gone)?;
                match member {
                    "Key" => {
                        let rect = key.condition.range;
                        Ok(OmValue::Object(
                            self.register_range_handle(workbook, sheet_id, rect).0,
                        ))
                    }
                    "Order" => Ok(number(if key.condition.descending {
                        XL_SORT_DESCENDING
                    } else {
                        XL_SORT_ASCENDING
                    })),
                    "SortOn" => Ok(number(sort_on(&key.condition.by))),
                    "SortOnValue" => {
                        let part = match key.condition.by {
                            SortBy::Value => {
                                return Err(OmError::invalid_state(format!(
                                    "{label} needs a field about a color or an icon"
                                )));
                            }
                            SortBy::Icon(icon) => LookPart::Icon(icon),
                            _ => LookPart::SortColor(sheet_id, sorted, index),
                        };
                        Ok(self.look_object(workbook, part))
                    }
                    "DataOption" => Ok(number(if key.text_as_numbers {
                        XL_SORT_TEXT_AS_NUMBERS
                    } else {
                        XL_SORT_NORMAL
                    })),
                    "CustomOrder" => Ok(OmValue::Text(
                        key.condition.custom_list.clone().unwrap_or_default(),
                    )),
                    "Priority" => Ok(number(index as u32 + 1)),
                    "Parent" => Ok(self.sort_object(place, SortPart::Fields(sorted))),
                    _ => Err(unknown()),
                }
            }
        }
    }

    pub(crate) fn dispatch_set_sort(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        part: SortPart,
        member: &str,
        value: &OmValue,
        args: &[OmValue],
    ) -> OmResult<()> {
        let place = Place { workbook, sheet_id };
        let label = format!("{}.{member}", part.name());
        no_arguments(&label, args)?;
        let choice = |supported: &[i32]| {
            Self::coerce_range_find_enum(Some(value), supported[0], &label, supported)
        };
        let sorted = part.place();
        match (part, member) {
            (SortPart::Sort(_), "Header") => {
                let header = match choice(&[XL_NO, XL_YES, XL_GUESS])? {
                    XL_YES => SortHeader::Yes,
                    XL_GUESS => SortHeader::Guess,
                    _ => SortHeader::No,
                };
                self.change_sort_draft(place, sorted, |draft| {
                    draft.header = header;
                    Ok(())
                })
            }
            (SortPart::Sort(_), "MatchCase") => {
                let case_sensitive = bool_arg(value, &label)?;
                self.change_sort_draft(place, sorted, |draft| {
                    draft.case_sensitive = case_sensitive;
                    Ok(())
                })
            }
            (SortPart::Sort(_), "Orientation") => {
                let sorts_columns = choice(&[XL_SORT_COLUMNS, XL_SORT_ROWS])? == XL_SORT_ROWS;
                self.change_sort_draft(place, sorted, |draft| {
                    draft.sorts_columns = sorts_columns;
                    Ok(())
                })
            }
            (SortPart::Sort(_), "SortMethod") => {
                let by_stroke = choice(&[XL_PINYIN, XL_STROKE])? == XL_STROKE;
                self.change_sort_draft(place, sorted, |draft| {
                    draft.by_stroke = by_stroke;
                    Ok(())
                })
            }
            (SortPart::Field(_, index), "Order") => {
                let descending =
                    choice(&[XL_SORT_ASCENDING, XL_SORT_DESCENDING])? == XL_SORT_DESCENDING;
                self.change_sort_field(place, sorted, index, |key| {
                    key.condition.descending = descending;
                })
            }
            (SortPart::Field(_, index), "SortOn") => {
                let new = choice(&SORT_ON)?;
                self.change_sort_field(place, sorted, index, |key| {
                    if sort_on(&key.condition.by) != new {
                        key.condition.by = sort_by(new);
                    }
                })
            }
            (SortPart::Field(_, index), "DataOption") => {
                let as_numbers =
                    choice(&[XL_SORT_NORMAL, XL_SORT_TEXT_AS_NUMBERS])? == XL_SORT_TEXT_AS_NUMBERS;
                self.change_sort_field(place, sorted, index, |key| {
                    key.text_as_numbers = as_numbers;
                })
            }
            (SortPart::Field(_, index), "CustomOrder") => {
                let list = custom_list(value, &label)?;
                self.change_sort_field(place, sorted, index, |key| {
                    key.condition.custom_list = list;
                })
            }
            _ => Err(OmError::unsupported(format!("{label} is not writable"))),
        }
    }

    pub(super) fn change_sort_field(
        &mut self,
        place: Place,
        sorted: SortPlace,
        index: usize,
        change: impl FnOnce(&mut SortKey),
    ) -> OmResult<()> {
        self.change_sort_draft(place, sorted, |draft| {
            change(draft.keys.get_mut(index).ok_or_else(field_is_gone)?);
            Ok(())
        })
    }

    pub(crate) fn dispatch_invoke_sort(
        &mut self,
        workbook: WorkbookHandle,
        sheet_id: SheetId,
        part: SortPart,
        member: &str,
        args: &[OmValue],
    ) -> OmResult<OmValue> {
        let place = Place { workbook, sheet_id };
        let label = format!("{}.{member}", part.name());
        let sorted = part.place();
        match (part, member) {
            (SortPart::Sort(_), "Apply") => {
                no_arguments(&label, args)?;
                self.apply_sort(place, sorted)?;
            }
            (SortPart::Sort(_), "SetRange") => {
                let [range] = args else {
                    return Err(OmError::invalid_argument(
                        "Sort.SetRange takes one Rng argument",
                    ));
                };
                let range = self.sort_key_range(place, range, &label)?;
                self.change_sort_draft(place, sorted, |draft| {
                    draft.range = Some(range);
                    Ok(())
                })?;
            }
            (SortPart::Fields(_), "Clear") => {
                no_arguments(&label, args)?;
                self.change_sort_draft(place, sorted, |draft| {
                    draft.keys.clear();
                    Ok(())
                })?;
            }
            (SortPart::Fields(_), "Add" | "Add2") => {
                at_most(&label, args, if member == "Add" { 5 } else { 6 })?;
                let choice = |index: usize, name: &str, supported: &[i32]| {
                    Self::coerce_range_find_enum(
                        args.get(index),
                        supported[0],
                        &format!("{label} {name}"),
                        supported,
                    )
                };
                let range = args
                    .first()
                    .filter(|key| !om_value_is_omitted(key))
                    .ok_or_else(|| refused(&label, "needs a Key"))?;
                let range = self.sort_key_range(place, range, &format!("{label} Key"))?;
                let sort_on = choice(1, "SortOn", &SORT_ON)?;
                let order = choice(2, "Order", &[XL_SORT_ASCENDING, XL_SORT_DESCENDING])?;
                let option = choice(4, "DataOption", &[XL_SORT_NORMAL, XL_SORT_TEXT_AS_NUMBERS])?;
                if argument(args, 5).is_some() {
                    return Err(OmError::unsupported(format!(
                        "{label} SubField is not supported"
                    )));
                }
                let mut key = SortKey::new(range, order == XL_SORT_DESCENDING);
                key.text_as_numbers = option == XL_SORT_TEXT_AS_NUMBERS;
                key.condition.by = sort_by(sort_on);
                key.condition.custom_list = argument(args, 3)
                    .map(|list| custom_list(list, &format!("{label} CustomOrder")))
                    .transpose()?
                    .flatten();
                let index = self.change_sort_draft(place, sorted, |draft| {
                    draft.keys.push(key);
                    Ok(draft.keys.len() - 1)
                })?;
                return Ok(self.sort_object(place, SortPart::Field(sorted, index)));
            }
            (SortPart::Field(_, index), "Delete") => {
                no_arguments(&label, args)?;
                self.change_sort_draft(place, sorted, |draft| {
                    if index >= draft.keys.len() {
                        return Err(field_is_gone());
                    }
                    draft.keys.remove(index);
                    Ok(())
                })?;
            }
            (SortPart::Field(_, index), "SetIcon") => {
                let [icon] = args else {
                    return Err(OmError::invalid_argument(
                        "SortField.SetIcon takes one Icon argument",
                    ));
                };
                let icon = self.icon_arg(icon, &label)?;
                self.change_sort_field(place, sorted, index, |key| {
                    key.condition.by = SortBy::Icon(icon);
                })?;
            }
            (SortPart::Field(_, index), "ModifyKey") => {
                let [range] = args else {
                    return Err(OmError::invalid_argument(
                        "SortField.ModifyKey takes one Key argument",
                    ));
                };
                let range = self.sort_key_range(place, range, &label)?;
                self.change_sort_field(place, sorted, index, |key| {
                    key.condition.range = range;
                })?;
            }
            _ => return self.dispatch_get_sort(workbook, sheet_id, part, member, args),
        }
        Ok(OmValue::Empty)
    }
}

fn field_is_gone() -> OmError {
    OmError::new(
        OmErrorCode::NotFound,
        "the sort field does not exist any more",
    )
}

/// The values of a custom order, which is text with commas between them.
fn custom_list(value: &OmValue, label: &str) -> OmResult<Option<String>> {
    match value {
        OmValue::Text(list) => Ok((!list.is_empty()).then(|| list.clone())),
        OmValue::Number(_) => Err(OmError::unsupported(format!(
            "{label} takes the values of a list, not the number of a list of the application"
        ))),
        _ => Err(OmError::type_mismatch(format!("{label} must be text"))),
    }
}
