//! Renaming worksheets and cutting cells that formulas read, which must not change any result.

use std::collections::BTreeSet;
use std::time::{Duration, UNIX_EPOCH};

use excel_runtime::{ExcelRuntime, RuntimeClock, RuntimeEnvironment};
use office_common::{
    CellError, CellValue, ObjectHandle, OmErrorCode, OmResult, OmValue, Rect, SheetId, SheetKind,
    WorkbookHandle,
};

use super::{
    Cells, Failure, Probe, a1, cells, describe, failed, first_difference, open, reopen, save,
    saved_at, values_match,
};

type Key = (usize, u32, u32);

const MAX_RENAMED: usize = 12;
const MAX_CUTS: usize = 3;
const LAST_ROW: u32 = 1_048_576;
const LAST_COLUMN: u32 = 16_384;

/// Functions whose results depend on where cells are, and not only on what they hold.
const PLACE_FUNCTIONS: [&str; 14] = [
    "ROW",
    "COLUMN",
    "CELL",
    "INDIRECT",
    "OFFSET",
    "ADDRESS",
    "SHEET",
    "SHEETS",
    "FORMULATEXT",
    "GETPIVOTDATA",
    "SUBTOTAL",
    "AGGREGATE",
    "INFO",
    "HYPERLINK",
];

/// What the formulas of a workbook refer to, on whichever worksheet.
#[derive(Default)]
struct Reading {
    areas: Vec<Rect>,
    /// Whether results may change with the place of cells, or cannot be told apart from it.
    depends_on_place: bool,
}

/// One side of a reference as spans of rows and columns.
pub(super) fn side_of(word: &str) -> Option<Rect> {
    let plain = word.replace('$', "").to_ascii_uppercase();
    let letters = plain.bytes().take_while(u8::is_ascii_uppercase).count();
    let (column, row) = plain.split_at(letters);
    let column = match column.len() {
        0 => None,
        1..=3 => Some(column.bytes().fold(0, |number, letter| {
            number * 26 + u32::from(letter - b'A') + 1
        })),
        _ => return None,
    };
    let row = match row {
        "" => None,
        row => Some(row.parse::<u32>().ok()?),
    };
    if column.is_some_and(|column| column > LAST_COLUMN)
        || row.is_some_and(|row| row == 0 || row > LAST_ROW)
        || (column, row) == (None, None)
    {
        return None;
    }
    Some(Rect {
        row_first: row.unwrap_or(1),
        row_last: row.unwrap_or(LAST_ROW),
        col_first: column.unwrap_or(1),
        col_last: column.unwrap_or(LAST_COLUMN),
    })
}

impl Reading {
    /// Notes the references of a formula. This reader is not the one of the runtime, so that the
    /// sweep finds what that one misses.
    fn read(&mut self, formula: &str) {
        let mut words = Vec::new();
        let mut rest = formula;
        while let Some(first) = rest.chars().next() {
            let is_word = |ch: char| ch.is_alphanumeric() || "$_.\\?".contains(ch);
            let end = match first {
                '"' | '\'' => rest[1..].find(first).map_or(rest.len(), |end| end + 2),
                '[' => rest.find(']').map_or(rest.len(), |end| end + 1),
                first if is_word(first) => rest.find(|ch| !is_word(ch)).unwrap_or(rest.len()),
                first => first.len_utf8(),
            };
            words.push(&rest[..end]);
            rest = &rest[end..];
        }
        let mut index = 0;
        while let Some(&word) = words.get(index) {
            let next = |offset: usize| words.get(index + offset).copied().unwrap_or("");
            if next(1) == "(" && PLACE_FUNCTIONS.contains(&word.to_ascii_uppercase().as_str()) {
                self.depends_on_place = true;
            }
            // Where one value is due, a column of a table gives the cell in the row of the formula.
            if word.starts_with('[') && next(2) != "!" {
                let has_name =
                    index > 0 && words[index - 1].starts_with(|ch: char| ch.is_alphanumeric());
                let before = index.checked_sub(1 + usize::from(has_name));
                let before = before.map_or("", |before| words[before]);
                self.depends_on_place |= !matches!(before, "(" | ",");
            }
            // A reference to several worksheets reads the same cells of each, and stays.
            if (word.starts_with('\'') && word.contains(':')) || (next(1) == ":" && next(3) == "!")
            {
                self.depends_on_place = true;
            }
            let is_name = matches!(next(1), "(" | "!") || word.starts_with(['"', '\'', '[']);
            let side = side_of(word).filter(|_| !is_name);
            if next(1) == ":" {
                match (side, side_of(next(2)), next(3)) {
                    (Some(left), Some(right), after) if after != "(" => {
                        self.areas.push(left.bounding(&right));
                        index += 3;
                        continue;
                    }
                    // Another range operator, such as `A1:INDEX(…)`.
                    _ => self.depends_on_place = true,
                }
            }
            if let Some(cell) = side.filter(|side| side.row_first == side.row_last)
                && cell.col_first == cell.col_last
            {
                self.areas.push(cell);
            }
            index += 1;
        }
    }
}

/// Whether a formula refers to a cell by a reference that is not absolute.
fn has_relative_cell(formula: &str) -> bool {
    formula
        .split(|ch: char| !ch.is_alphanumeric() && !"$_.".contains(ch))
        .filter(|word| side_of(word).is_some_and(|side| (side.height(), side.width()) == (1, 1)))
        .any(|word| word.matches('$').count() < 2)
}

fn object(value: OmValue) -> Result<ObjectHandle, Failure> {
    match value {
        OmValue::Object(object) => Ok(object),
        other => Err(failed(format!("expected an object, found {other:?}"))),
    }
}

pub(super) fn worksheet(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    index: usize,
) -> Result<ObjectHandle, Failure> {
    let position = OmValue::Number((index + 1) as f64);
    object(runtime.dispatch_get(workbook.0, "Sheets", &[position])?)
}

pub(super) fn calculated(
    runtime: &mut ExcelRuntime,
    workbook: WorkbookHandle,
    seed: u64,
) -> OmResult<Cells> {
    let saved_at = saved_at(runtime, workbook)?.unwrap_or(1_500_000_000);
    runtime.set_environment(RuntimeEnvironment {
        clock: RuntimeClock::Fixed(
            UNIX_EPOCH + Duration::from_secs(saved_at + (seed - 1) * 40 * 86_400),
        ),
        random_seed: Some(seed),
        ..RuntimeEnvironment::default()
    });
    runtime.calculate_workbook_with_report(workbook)?;
    cells(runtime, workbook)
}

/// The cells to cut from a worksheet: those that one of its formulas reads, and all that belongs
/// together with them, so that no formula reads only a part of them.
fn block_to_cut(
    runtime: &ExcelRuntime,
    workbook: WorkbookHandle,
    sheet: SheetId,
    reading: &Reading,
) -> OmResult<Option<Rect>> {
    let data = runtime
        .workbook_state(workbook)?
        .worksheet_data_for_sheet(sheet)?;
    let mut own = Reading::default();
    for formula in data.cells.values().filter_map(|cell| cell.formula.as_ref()) {
        if !formula.text.contains('!') {
            own.read(&formula.text);
        }
        if own.areas.len() > 1_000 {
            break;
        }
    }
    let owners = &data.structural_owners;
    let together = reading
        .areas
        .iter()
        .chain(&owners.merged_ranges)
        .chain(data.spill_ranges.values())
        .copied()
        .chain(owners.tables.iter().map(|table| table.range))
        .collect::<Vec<_>>();
    let has_content = |area: &Rect| {
        area.row_last < LAST_ROW
            && area.col_last < LAST_COLUMN
            && data
                .cells
                .range((area.row_first, 0)..=(area.row_last, u32::MAX))
                .any(|(&(row, column), _)| area.contains(row, column))
    };
    let Some(mut block) = own.areas.iter().find(|area| has_content(area)).copied() else {
        return Ok(None);
    };
    loop {
        let grown = together
            .iter()
            .filter(|area| area.overlaps(&block))
            .fold(block, |block, area| block.bounding(&area));
        if grown == block {
            break;
        }
        block = grown;
        if u64::from(block.height()) * u64::from(block.width()) > 200_000 {
            return Ok(None);
        }
    }
    Ok(Some(block))
}

/// Renames the worksheets and moves some cells that formulas read. The formulas must give what
/// they gave before.
pub(super) fn move_references(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let before = calculated(&mut runtime, workbook, 1)?;
    let state = runtime.workbook_state(workbook)?;
    // A formula whose results have no room may find it where it is moved to.
    let is_blocked = |value: &CellValue| matches!(value, CellValue::Error(CellError::Spill));
    let has_blocked = before.values().any(|(value, _)| is_blocked(value));
    // The cells of arrays, which have results without having formulas.
    let mut arrays = BTreeSet::new();
    for (index, sheet) in state.worksheets().iter().enumerate() {
        if sheet.kind == SheetKind::Worksheet {
            let data = state.worksheet_data_for_sheet(sheet.id)?;
            arrays.extend(data.cells.keys().filter_map(|&(row, column)| {
                let is_owned = data
                    .formula_groups
                    .iter()
                    .any(|(&anchor, group)| group.owns(anchor, (row, column)));
                let has_spilled = data
                    .spill_ranges
                    .values()
                    .any(|range| range.contains(row, column));
                (is_owned || has_spilled).then_some((index, row, column))
            }));
        }
    }
    let (mut runtime, workbook) = open(bytes)?;
    let sheets = runtime
        .workbook_state(workbook)?
        .worksheets()
        .iter()
        .enumerate()
        .filter(|(_, sheet)| sheet.kind == SheetKind::Worksheet)
        .map(|(index, sheet)| (index, sheet.id))
        .collect::<Vec<_>>();
    let mut probe = Probe::default();
    for &(index, _) in sheets.iter().take(MAX_RENAMED) {
        let sheet = worksheet(&mut runtime, workbook, index)?;
        let name = OmValue::Text(format!("It's no. {}!", index + 1));
        runtime.dispatch_set(sheet, "Name", name, &[])?;
    }

    let mut cuts = Vec::<(usize, Rect, usize, Rect)>::new();
    let mut depends_on_place = has_blocked;
    for (position, &(index, id)) in sheets.iter().enumerate() {
        if cuts.len() == MAX_CUTS {
            break;
        }
        let mut reading = Reading::default();
        let mut last_row = 0;
        let state = runtime.workbook_state(workbook)?;
        for (_, id) in &sheets {
            let data = state.worksheet_data_for_sheet(*id)?;
            last_row = last_row.max(data.cells.keys().map(|key| key.0).max().unwrap_or(0));
            for formula in data.cells.values().filter_map(|cell| cell.formula.as_ref()) {
                reading.read(&formula.text);
            }
        }
        for name in state.defined_names.iter() {
            let text = &name.refers_to.text;
            reading.read(text);
            // A relative name goes on reading cells that are as far away as before.
            reading.depends_on_place |= has_relative_cell(text);
        }
        depends_on_place |= reading.depends_on_place;
        reading.areas.sort_unstable_by_key(|area| {
            (area.row_first, area.col_first, area.row_last, area.col_last)
        });
        reading.areas.dedup();
        let Some(block) = block_to_cut(&runtime, workbook, id, &reading)? else {
            continue;
        };
        let bounded = reading.areas.iter().map(|area| area.row_last);
        let last_row = bounded
            .filter(|row| *row < LAST_ROW)
            .max()
            .unwrap_or(0)
            .max(last_row);
        let target = Rect {
            row_first: last_row + 3,
            row_last: last_row + 2 + block.height(),
            col_first: block.col_first + 1,
            col_last: block.col_last + 1,
        };
        if target.row_last > LAST_ROW || target.col_last > LAST_COLUMN {
            continue;
        }
        // Every other cut goes to the next worksheet.
        let (target_index, _) = sheets[(position + cuts.len() % 2) % sheets.len()];
        let source = worksheet(&mut runtime, workbook, index)?;
        let destination = worksheet(&mut runtime, workbook, target_index)?;
        let (first, last) = (
            a1(block.row_first, block.col_first),
            a1(block.row_last, block.col_last),
        );
        let address = OmValue::Text(format!("{first}:{last}"));
        let source = object(runtime.dispatch_invoke(source, "Range", &[address])?)?;
        let address = OmValue::Text(a1(target.row_first, target.col_first));
        let destination = object(runtime.dispatch_invoke(destination, "Range", &[address])?)?;
        match runtime.dispatch_invoke(source, "Cut", &[OmValue::Object(destination)]) {
            Ok(_) => cuts.push((index, block, target_index, target)),
            // Pivot tables and arrays go with their cells only as a whole, if at all.
            Err(error)
                if matches!(
                    error.code,
                    OmErrorCode::Unsupported | OmErrorCode::InvalidState
                ) =>
            {
                probe.refusals.push(error.message);
            }
            Err(error) => return Err(error.into()),
        }
    }

    let place = |key: Key| {
        cuts.iter().fold(key, |(sheet, row, column), cut| {
            let (from, block, to, target) = cut;
            if sheet == *from && block.contains(row, column) {
                (
                    *to,
                    row - block.row_first + target.row_first,
                    column - block.col_first + target.col_first,
                )
            } else {
                (sheet, row, column)
            }
        })
    };
    let after = calculated(&mut runtime, workbook, 1)?;
    let output = save(&runtime, workbook)?;
    let (reopened, reopened_workbook) = reopen(&output, &runtime, workbook)?;
    if let Some(difference) = first_difference(&after, &cells(&reopened, reopened_workbook)?) {
        return Err(failed(format!("cells changed: {difference}")));
    }
    if after.len() != before.len() && !(has_blocked && after.len() > before.len()) {
        return Err(failed(format!(
            "expected {} cells, found {}",
            before.len(),
            after.len()
        )));
    }
    let blank = (CellValue::Blank, None);
    let differences = before
        .iter()
        .filter_map(|(&key, (old, formula))| {
            let (new, new_formula) = after.get(&place(key)).unwrap_or(&blank);
            let has_lost = |formula: &Option<String>| {
                formula
                    .as_ref()
                    .map_or(0, |text| text.matches("#REF!").count())
            };
            let is_result = || formula.is_some() || arrays.contains(&key);
            let is_same = values_match(old, new) || (depends_on_place && is_result());
            (!is_same || has_lost(new_formula) > has_lost(formula)).then_some((key, old, new))
        })
        .collect::<Vec<_>>();
    if !differences.is_empty() {
        // Random numbers and the time are not the same for cells in another order.
        let (mut runtime, workbook) = open(bytes)?;
        let later = calculated(&mut runtime, workbook, 2)?;
        let real = differences
            .iter()
            .find(|(key, old, _)| later.get(key).is_some_and(|cell| cell.0 == **old));
        if let Some((key, old, new)) = real {
            let text = |cells: &Cells, key: &Key| {
                let formula = cells.get(key).and_then(|cell| cell.1.clone());
                formula.unwrap_or_default()
            };
            return Err(failed(format!(
                "{}!{} ={} gave {} and gives {} as ={} after the cuts {:?}",
                key.0 + 1,
                a1(key.1, key.2),
                text(&before, key),
                describe(old),
                describe(new),
                text(&after, &place(*key)),
                cuts.iter()
                    .map(|(from, block, to, target)| format!(
                        "{}!{}:{} to {}!{}",
                        from + 1,
                        a1(block.row_first, block.col_first),
                        a1(block.row_last, block.col_last),
                        to + 1,
                        a1(target.row_first, target.col_first)
                    ))
                    .collect::<Vec<_>>()
            )));
        }
    }
    probe.output = Some(output);
    Ok(probe)
}

#[cfg(test)]
mod tests {
    use super::{Reading, side_of};
    use office_common::Rect;

    #[test]
    fn relative_names_are_told_apart() {
        for (formula, expected) in [
            ("Sheet1!$A$1:$B$3", false),
            ("Sheet1!$A:$B", false),
            ("Sheet1!$1:$2", false),
            ("Sheet1!A1", true),
            ("Sheet1!$A1", true),
            ("Sheet1!A$1", true),
            ("0.5+7", false),
        ] {
            assert_eq!(super::has_relative_cell(formula), expected, "{formula}");
        }
    }

    #[test]
    fn formulas_are_read_for_their_areas() {
        let mut reading = Reading::default();
        reading.read(r#"SUM($A$1:B3,'My A1'!C4)+LOG10(D5)&"E6"+SUM(Table1[F7],1)+3:4+[1]Data!G8"#);
        let area = |row_first, col_first, row_last, col_last| Rect {
            row_first,
            row_last,
            col_first,
            col_last,
        };
        assert_eq!(
            reading.areas,
            [
                area(1, 1, 3, 2),
                area(4, 3, 4, 3),
                area(5, 4, 5, 4),
                area(3, 1, 4, 16_384),
                area(8, 7, 8, 7)
            ]
        );
        assert!(!reading.depends_on_place);
        for formula in [
            "ROW()",
            "Sheet1:Sheet3!A1",
            "'a:b'!A1",
            "A1:INDEX(B:B,3)",
            "A1*Table1[Price]",
            "[Price]",
        ] {
            let mut reading = Reading::default();
            reading.read(formula);
            assert!(reading.depends_on_place, "{formula}");
        }
        assert!(side_of("ABCD1").is_none());
        assert!(side_of("XFE1").is_none());
    }
}
