//! Run one isolated measurement on a fixture from scripts/workbook_bench.py.
use excel_runtime::ExcelRuntime;
use office_common::{
    ExcelProfile, FileFormat, GetRangeValuesSpec, OmArray, OmValue, OpenWorkbookSpec, RangeRef,
    SaveWorkbookSpec, SetRangeValuesSpec, WorkbookHandle,
};
use std::{env, error::Error, fs, time::Instant};

fn open(bytes: Vec<u8>) -> OpenWorkbookSpec {
    OpenWorkbookSpec {
        bytes,
        profile: ExcelProfile::Excel365,
        format_hint: Some(FileFormat::Xlsx),
        read_only: false,
    }
}

fn cell(runtime: &ExcelRuntime, workbook: WorkbookHandle, row: u32, col: u32) -> RangeRef {
    RangeRef::single_cell(
        runtime.workbook_model(workbook).unwrap().id,
        runtime.worksheets(workbook).unwrap()[0].id,
        row,
        col,
    )
}

fn elapsed(start: Instant) -> f64 {
    start.elapsed().as_secs_f64() * 1000.
}

fn main() -> Result<(), Box<dyn Error>> {
    let mut args = env::args_os().skip(1);
    let input = fs::read(args.next().ok_or("expected fixture path")?)?;
    let row: u32 = args
        .next()
        .ok_or("expected last row")?
        .to_string_lossy()
        .parse()?;
    let count: u32 = args
        .next()
        .ok_or("expected data rows")?
        .to_string_lossy()
        .parse()?;
    let mut rt = ExcelRuntime::new();
    let save = SaveWorkbookSpec {
        profile: ExcelProfile::Excel365,
        format: FileFormat::Xlsx,
        lossless: true,
    };
    let start = Instant::now();
    let book = rt.open_workbook(open(input))?;
    let load = elapsed(start);
    let start = Instant::now();
    let clean = rt.save_workbook(book, save.clone())?;
    let clean_ms = elapsed(start);
    assert!(!clean.is_empty());
    drop(clean);
    let start = Instant::now();
    rt.set_range_values(SetRangeValuesSpec {
        workbook: book,
        range: cell(&rt, book, 1, 1),
        values: OmArray::scalar(OmValue::Number(-1.0)),
    })?;
    let edit = elapsed(start);
    let start = Instant::now();
    let report = rt.calculate_workbook_with_report(book)?;
    let calc = elapsed(start);
    assert!(report.is_complete() && report.errors.is_empty());
    let start = Instant::now();
    let mut saved = Vec::new();
    rt.save_workbook_to_writer(book, save, &mut saved)?;
    let dirty = elapsed(start);
    rt.close_workbook(book)?;
    let start = Instant::now();
    let book = rt.open_workbook(open(saved))?;
    let reopen = elapsed(start);
    for (r, c, expected) in [(1, 1, -1.), (row, 11, f64::from(count - 1))] {
        let value = rt.get_range_values(GetRangeValuesSpec {
            workbook: book,
            range: cell(&rt, book, r, c),
        })?;
        assert_eq!(value, OmArray::scalar(OmValue::Number(expected)));
    }
    rt.close_workbook(book)?;
    println!(
        "open_ms={load} clean_save_ms={clean_ms} edit_ms={edit} calculate_ms={calc} dirty_save_ms={dirty} reopen_ms={reopen}"
    );
    // VmHWM is the per-process high-water mark in KiB, including save validation.
    if let Ok(status) = fs::read_to_string("/proc/self/status")
        && let Some(peak) = status.lines().find_map(|l| l.strip_prefix("VmHWM:"))
        && let Some(kib) = peak.split_whitespace().next()
    {
        println!("peak_kib={kib}");
    }
    Ok(())
}
