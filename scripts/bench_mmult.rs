//! Small, standalone timing probe for the runtime's MMULT kernel.
//!
//! From the repository root, with OUT set to a scratch directory on disk:
//!
//!     rustc --edition 2024 -O scripts/bench_mmult.rs -o "$OUT/mmult"
//!     taskset -c 0 "$OUT/mmult" "$OUT/one.bin"
//!     taskset -c 0,1 "$OUT/mmult" "$OUT/two.bin"
//!     taskset -c 0-3 "$OUT/mmult" "$OUT/four.bin"
//!     cmp "$OUT/one.bin" "$OUT/two.bin" && cmp "$OUT/one.bin" "$OUT/four.bin"
//!
//! Choose allowed CPUs on separate cores. For a second build, add
//! `-C no-vectorize-loops` and repeat with separate paths. Compare the raw
//! little-endian output bits across builds too. Parallelism reported by Rust
//! limits the requested workers. A failed spawn can fall back to the caller.
//!
//! By default the output uses a minimal value enum. To measure the actual
//! layout, also pass `--cfg use_office_common --extern office_common=PATH`
//! and `-L dependency=DIR` pointing to a compatible rlib and its directory.

use std::hint::black_box;
use std::time::Instant;

#[cfg(use_office_common)]
use office_common::{CellError, CellValue};

#[cfg(not(use_office_common))]
#[derive(Clone)]
enum CellError {
    Num,
}

#[cfg(not(use_office_common))]
#[derive(Clone)]
enum CellValue {
    Blank,
    Number(f64),
    Error(CellError),
}

#[path = "../crates/excel-runtime/src/calc/parser_math/mmult.rs"]
mod mmult;

// Enough work for four workers with the current threshold, plus a partial
// column block. All launches use exactly the same two finite matrices.
const SIDE: usize = 208;
const SAMPLES: usize = 5;

fn matrix(seed: usize) -> Vec<Vec<f64>> {
    (0..SIDE)
        .map(|r| {
            (0..SIDE)
                .map(|c| {
                    let n = (r * 147 + c * 29 + r * c * 7 + seed) % 251;
                    (n as f64 - 125.0) / 37.0
                })
                .collect()
        })
        .collect()
}

fn bits(values: &[CellValue]) -> Vec<u8> {
    values
        .iter()
        .flat_map(|cell| match cell {
            CellValue::Number(value) => value.to_le_bytes(),
            _ => panic!("expected a finite numeric result"),
        })
        .collect()
}

fn main() -> std::io::Result<()> {
    let path = std::env::args_os()
        .nth(1)
        .expect("provide an output file path");
    let left = matrix(13);
    let right = matrix(47);
    let mut output = vec![CellValue::Blank; SIDE * SIDE];
    let reads = mmult::multiply(&left, &right, &mut output);
    let reference = bits(&output);
    let mut samples = [0; SAMPLES];
    for sample in &mut samples {
        // Time the product including worker scheduling. Input construction,
        // output allocation, verification, and file I/O are outside the timer.
        output.fill(CellValue::Blank);
        let start = Instant::now();
        let observed = mmult::multiply(black_box(&left), black_box(&right), black_box(&mut output));
        *sample = start.elapsed().as_nanos();
        assert_eq!(observed, reads);
        assert!(
            bits(&output) == reference,
            "result bits changed between runs"
        );
    }
    samples.sort_unstable();
    std::fs::write(path, reference)?;
    println!(
        "side={SIDE} available={} cell_bytes={} reads={reads} median_ns={} samples_ns={samples:?}",
        std::thread::available_parallelism()?,
        std::mem::size_of::<CellValue>(),
        samples[SAMPLES / 2]
    );
    Ok(())
}
