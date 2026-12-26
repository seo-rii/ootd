//! Compare one-cell edits in independent full and incremental workbooks.
use excel_runtime::ExcelRuntime;
use office_common::{
    GetRangeValuesSpec, OmArray, OmValue, RangeRef, Rect, SetRangeValuesSpec, WorkbookHandle,
};
use std::{env, error::Error, time::Instant};

struct Measurement {
    recalculated: usize,
    reused: usize,
    runs: usize,
    full_ms: f64,
    incremental_ms: f64,
}

fn median(values: &mut [f64]) -> f64 {
    values.sort_by(f64::total_cmp);
    (values[values.len() / 2] + values[(values.len() - 1) / 2]) / 2.
}

fn measure(rows: u32, runs: usize) -> Result<Measurement, Box<dyn Error>> {
    if !(1..=100_000).contains(&rows) || !(1..=100).contains(&runs) {
        return Err("expected 1..100000 rows and 1..100 samples".into());
    }
    let mut runtime = ExcelRuntime::new();
    let full = runtime.create_workbook()?;
    let incremental = runtime.create_workbook()?;
    let range = |rt: &ExcelRuntime, workbook: WorkbookHandle, first, last, col| {
        RangeRef::single_rect(
            rt.workbook_model(workbook).unwrap().id,
            rt.worksheets(workbook).unwrap()[0].id,
            Rect {
                row_first: first,
                row_last: last,
                col_first: col,
                col_last: col,
            },
        )
    };
    for workbook in [full, incremental] {
        runtime.set_range_values(SetRangeValuesSpec {
            workbook,
            range: range(&runtime, workbook, 1, rows, 1),
            values: OmArray::new(rows as usize, 1, vec![OmValue::Number(1.); rows as usize])?,
        })?;
        runtime.set_range_formulas(SetRangeValuesSpec {
            workbook,
            range: range(&runtime, workbook, 1, rows, 2),
            values: OmArray::new(
                rows as usize,
                1,
                (1..=rows)
                    .map(|i| OmValue::Text(format!("=A{i}*2+1")))
                    .collect(),
            )?,
        })?;
    }
    let baseline = runtime.calculate_workbook_with_report(full)?;
    let warm = runtime.calculate_workbook_incremental(incremental)?;
    assert!(baseline.is_complete() && baseline.errors.is_empty());
    assert_eq!(baseline, warm.report);
    assert_eq!(warm.recalculated, rows as usize);
    let mut full_times = Vec::new();
    let mut partial_times = Vec::new();
    let mut counts = (0, 0);
    let row = 1 + rows / 2;
    for sample in 0..runs {
        let input = 2. + sample as f64;
        for workbook in [full, incremental] {
            runtime.set_range_values(SetRangeValuesSpec {
                workbook,
                range: range(&runtime, workbook, row, row, 1),
                values: OmArray::scalar(OmValue::Number(input)),
            })?;
        }
        // Alternate which method sees the warmer CPU.
        let mut reports = Vec::new();
        for mode in [sample % 2 == 0, sample % 2 != 0] {
            let start = Instant::now();
            if mode {
                let report = runtime.calculate_workbook_with_report(full)?;
                full_times.push(start.elapsed().as_secs_f64() * 1000.);
                reports.push(report);
            } else {
                let pass = runtime.calculate_workbook_incremental(incremental)?;
                partial_times.push(start.elapsed().as_secs_f64() * 1000.);
                counts = (pass.recalculated, pass.reused);
                reports.push(pass.report);
            }
        }
        assert_eq!(counts, (1, rows as usize - 1));
        assert_eq!(reports[0], reports[1]);
        let outputs = [full, incremental].map(|workbook| {
            runtime
                .get_range_values(GetRangeValuesSpec {
                    workbook,
                    range: range(&runtime, workbook, 1, rows, 2),
                })
                .unwrap()
        });
        assert_eq!(outputs[0], outputs[1]);
        assert_eq!(
            outputs[0].values[row as usize - 1],
            OmValue::Number(input * 2. + 1.)
        );
    }
    Ok(Measurement {
        recalculated: counts.0,
        reused: counts.1,
        runs,
        full_ms: median(&mut full_times),
        incremental_ms: median(&mut partial_times),
    })
}

fn main() -> Result<(), Box<dyn Error>> {
    let rows = env::args()
        .nth(1)
        .unwrap_or_else(|| "1000".into())
        .parse()?;
    let runs = env::args().nth(2).unwrap_or_else(|| "5".into()).parse()?;
    let m = measure(rows, runs)?;
    println!(
        "rows={rows} runs={} recalculated={} reused={} full_ms={:.3} incremental_ms={:.3}",
        m.runs, m.recalculated, m.reused, m.full_ms, m.incremental_ms
    );
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn editing_one_row_only_recomputes_its_dependent() {
        let case = measure(100, 3).unwrap();
        assert_eq!(case.reused, 99);
        assert_eq!(case.recalculated, 1);
        assert_eq!(case.runs, 3);
    }

    #[test]
    fn measurement_refuses_empty_or_unbounded_inputs() {
        for (rows, runs) in [(0, 1), (1, 0), (100_001, 1), (1, 101)] {
            assert!(measure(rows, runs).is_err());
        }
    }
}
