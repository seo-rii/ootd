//! The `recalculate` stage: after changes, `Application.Calculate` has to give what
//! `Application.CalculateFull` gives.

use super::*;

/// How many times cells are changed and the workbook is calculated.
const ROUNDS: usize = 4;
/// How many cells change each time.
const CHANGES: usize = 10;

/// Cells all over the workbook, with a new value for each of them.
fn changes(cells: &Cells) -> Vec<((usize, u32, u32), OmValue)> {
    let is_wanted = |formula: bool| {
        let cells = cells.iter();
        let cells = cells.filter(move |(_, (_, text))| text.is_some() == formula);
        cells.collect::<Vec<_>>()
    };
    let (values, formulas) = (is_wanted(false), is_wanted(true));
    let count = ROUNDS * CHANGES;
    (0..count)
        .filter_map(|index| {
            // One formula of ten cells becomes a value.
            let from = if index % CHANGES == 3 {
                &formulas
            } else {
                &values
            };
            let (key, (value, _)) = from.get(index * from.len() / count)?;
            let value = match (value, index % CHANGES) {
                (CellValue::Number(number), 0..8) => OmValue::Number(number + 1.0),
                (CellValue::Number(_), 8) => OmValue::Empty,
                (CellValue::Number(_), _) => OmValue::Text("changed".to_string()),
                (CellValue::Bool(value), _) => OmValue::Bool(!value),
                (_, 0..5) => OmValue::Text("changed".to_string()),
                _ => OmValue::Number(3.0),
            };
            Some((**key, value))
        })
        .collect()
}

pub(super) fn recalculate(bytes: &[u8]) -> Result<Probe, Failure> {
    let (mut runtime, workbook) = open(bytes)?;
    let saved_at = saved_at(&runtime, workbook)?.unwrap_or(1_500_000_000);
    runtime.set_environment(RuntimeEnvironment {
        clock: RuntimeClock::Fixed(UNIX_EPOCH + Duration::from_secs(saved_at)),
        random_seed: Some(SEEDS[0]),
        ..RuntimeEnvironment::default()
    });
    let application = runtime.root_application();
    runtime.dispatch_invoke(application, "Calculate", &[])?;
    let workbook_id = runtime.workbook_state(workbook)?.model().id;
    let sheets = runtime.worksheets(workbook)?.iter();
    let sheets = sheets.map(|sheet| sheet.id).collect::<Vec<_>>();
    let changes = changes(&cells(&runtime, workbook)?);
    let mut changed = 0;
    for round in changes.chunks(CHANGES) {
        for ((sheet, row, column), value) in round {
            // Headers of tables and cells of arrays may refuse a value.
            let written = runtime.set_range_values(SetRangeValuesSpec {
                workbook,
                range: RangeRef::single_cell(workbook_id, sheets[*sheet], *row, *column),
                values: OmArray::new(1, 1, vec![value.clone()])?,
            });
            changed += usize::from(written.is_ok());
        }
        runtime.dispatch_invoke(application, "Calculate", &[])?;
    }
    if changed == 0 {
        return Ok(Probe::default());
    }
    let calculated = cells(&runtime, workbook)?;
    runtime.dispatch_invoke(application, "CalculateFull", &[])?;
    let expected = cells(&runtime, workbook)?;
    // Random numbers and circles that are calculated again and again never stay the same.
    runtime.dispatch_invoke(application, "CalculateFull", &[])?;
    let again = cells(&runtime, workbook)?;
    let is_same = |key: &&(usize, u32, u32)| {
        let is_steady = expected.get(*key) == again.get(*key);
        !is_steady || expected.get(*key) == calculated.get(*key)
    };
    let mut keys = expected.keys().chain(calculated.keys());
    if let Some(key) = keys.find(|key| !is_same(key)) {
        let shown = |cells: &Cells| cells.get(key).map(|(value, _)| describe(value));
        let formula = expected.get(key).and_then(|(_, formula)| formula.clone());
        return Err(failed(format!(
            "{}!{} {}: {:?} instead of {:?}",
            key.0 + 1,
            a1(key.1, key.2),
            formula.unwrap_or_default(),
            shown(&calculated),
            shown(&expected),
        )));
    }
    Ok(Probe {
        output: Some(save(&runtime, workbook)?),
        ..Probe::default()
    })
}
