//! MMULT on validated numeric matrices. Workers only see immutable inputs and
//! their own output rows. Formula evaluation stays on the calling thread.

use super::{CellError, CellValue};

#[cfg(not(target_family = "wasm"))]
const MAX_WORKERS: usize = 4; // Includes the caller.

#[cfg(not(target_family = "wasm"))]
fn worker_count(
    rows: usize,
    inner: usize,
    cols: usize,
    available: impl FnOnce() -> usize,
) -> usize {
    // Avoid even querying the host for small products. Saturate on 32-bit
    // targets where a valid product's operation count can exceed usize.
    const MIN_PRODUCTS_PER_WORKER: usize = 1 << 21;
    let work = rows.saturating_mul(inner).saturating_mul(cols);
    let limit = rows.min(MAX_WORKERS).min(work / MIN_PRODUCTS_PER_WORKER);
    if limit < 2 {
        1
    } else {
        available().clamp(1, limit)
    }
}

pub(super) fn multiply(left: &[Vec<f64>], right: &[Vec<f64>], output: &mut [CellValue]) -> usize {
    #[cfg(not(target_family = "wasm"))]
    {
        let cols = right[0].len();
        let workers = worker_count(left.len(), right.len(), cols, || {
            std::thread::available_parallelism().map_or(1, |n| n.get())
        });
        if workers > 1 {
            return distribute(left, output, cols, workers, |rows, dest| {
                multiply_rows(rows, right, dest)
            });
        }
    }
    multiply_rows(left, right, output)
}

#[cfg(not(target_family = "wasm"))]
fn distribute(
    left: &[Vec<f64>],
    output: &mut [CellValue],
    cols: usize,
    workers: usize,
    run: impl Fn(&[Vec<f64>], &mut [CellValue]) -> usize + Sync,
) -> usize {
    let rows_per_job = left.len().div_ceil(workers);
    let cells_per_job = rows_per_job * cols;
    let (own_rows, rows) = left.split_at(rows_per_job);
    let (own_output, rest) = output.split_at_mut(cells_per_job);
    let mut results = [None; MAX_WORKERS - 1];
    let mut reads = std::thread::scope(|scope| {
        let jobs = rows
            .chunks(rows_per_job)
            .zip(rest.chunks_mut(cells_per_job));
        for ((part, dest), result) in jobs.zip(&mut results) {
            let run = &run;
            // Scope exit joins every successful spawn. A failed spawn leaves
            // its slot empty until we can borrow that same output slice again.
            let _ = std::thread::Builder::new().spawn_scoped(scope, move || {
                *result = Some(run(part, dest));
            });
        }
        run(own_rows, own_output)
    });
    let jobs = rows
        .chunks(rows_per_job)
        .zip(rest.chunks_mut(cells_per_job));
    for ((part, dest), result) in jobs.zip(results) {
        reads += result.unwrap_or_else(|| run(part, dest));
    }
    reads
}

/// Traverse contiguous columns in bounded blocks without changing the
/// accumulation order within a dot product. Return the left coefficient
/// reads so that tests can catch a return to strided column traversal.
fn multiply_rows(left: &[Vec<f64>], right: &[Vec<f64>], output: &mut [CellValue]) -> usize {
    const BLOCK: usize = 128;
    let cols = right[0].len();
    let mut reads = 0;
    for (row, dest) in left.iter().zip(output.chunks_exact_mut(cols)) {
        for (block, cells) in dest.chunks_mut(BLOCK).enumerate() {
            let start = block * BLOCK;
            let mut partial = [-0.0_f64; BLOCK];
            let sums = &mut partial[..cells.len()];
            for (&x, y) in row.iter().zip(right) {
                reads += 1;
                for (sum, &factor) in sums.iter_mut().zip(&y[start..start + cells.len()]) {
                    *sum += x * factor;
                }
            }
            for (cell, &dot) in cells.iter_mut().zip(sums.iter()) {
                *cell = if dot.is_finite() {
                    CellValue::Number(dot)
                } else {
                    CellValue::Error(CellError::Num)
                };
            }
        }
    }
    reads
}

#[cfg(all(test, not(target_family = "wasm")))]
mod tests {
    use super::*;

    #[test]
    fn small_products_stay_local_and_large_products_respect_both_caps() {
        let no_probe = || panic!("small products should not query the host");
        assert_eq!(worker_count(8, 8, 8, no_probe), 1);
        assert_eq!(worker_count(1, 4096, 4096, no_probe), 1);
        assert_eq!(worker_count(128, 128, 255, no_probe), 1);
        assert_eq!(worker_count(128, 128, 256, || 8), 2);
        assert_eq!(worker_count(1024, 1024, 1024, || 1), 1);
        assert_eq!(worker_count(1024, 1024, 1024, || 3), 3);
        assert_eq!(worker_count(1024, 1024, 1024, || 128), 4);
        assert_eq!(worker_count(2, 2048, 2048, || 128), 2);
    }

    #[test]
    fn parallel_rows_match_serial_bits_errors_and_block_reads() {
        use std::sync::atomic::{AtomicUsize, Ordering};
        // Uneven row chunks and a final partial column block. Cancellation
        // distinguishes the original addition order from tree reductions.
        let left = vec![
            vec![1e16, 1.0, -1e16, 1.0],
            vec![2.5, 1.5, 0.0, 8.0],
            vec![f64::MAX, 0.0, 0.0, 0.0],
            vec![-0.0; 4],
            vec![1.0, 0.0, 0.0, 0.0],
        ];
        let mut right = vec![vec![1.0; 129]; 4];
        right[0][128] = 2.0;
        let mut expected = vec![CellValue::Blank; 5 * 129];
        let reads = multiply(&left, &right, &mut expected);
        assert_eq!(reads, 40);
        assert_eq!(expected[0], CellValue::Number(1.0));
        assert_eq!(expected[3 * 129 - 1], CellValue::Error(CellError::Num));
        let mut actual = vec![CellValue::Blank; expected.len()];
        let caller = std::thread::current().id();
        let spawned = AtomicUsize::new(0);
        let parallel_reads = distribute(&left, &mut actual, 129, 3, |rows, out| {
            if std::thread::current().id() != caller {
                spawned.fetch_add(1, Ordering::Relaxed);
            }
            multiply_rows(rows, &right, out)
        });
        assert_eq!(spawned.into_inner(), 2);
        assert_eq!(parallel_reads, reads);
        for (result, reference) in actual.iter().zip(&expected) {
            match (result, reference) {
                (CellValue::Number(x), CellValue::Number(y)) => {
                    assert_eq!(x.to_bits(), y.to_bits())
                }
                _ => assert_eq!(result, reference),
            }
        }
    }
}
