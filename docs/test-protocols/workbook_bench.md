# Workbook performance protocol

Build the optimized probe, then pass its executable path to the driver. Cargo prints the
target directory in its metadata if the workspace overrides it.

```sh
cargo build --release --locked -p excel-runtime --example workbook_profile
python3 scripts/workbook_bench.py target/release/examples/workbook_profile --runs 5 > before.json
# Rebuild after changing the implementation.
python3 scripts/workbook_bench.py target/release/examples/workbook_profile --runs 5 --baseline before.json
```

The standard-library driver writes an uncompressed deterministic XLSX in a temporary directory
under the working directory, then removes it on exit. Each run starts a fresh process. Ten numeric
columns use contiguous rows or a stride up to 1,000 in the sparse case. Every case adds one
COUNTIF over column A of the first sheet, edits A1 there, recalculates, saves and checks the two cached results after reopen.
Input generation, disk read and runtime initialization are outside the elapsed times.

- `open_ms` measures in-memory load. `clean_save_ms` serializes without updating the baseline.
- `edit_ms` measures setting one cell. `calculate_ms` includes dependency discovery and writeback.
- `dirty_save_ms` includes the validated save to a writer and the new edit baseline.
- `reopen_ms` measures a fresh open after closing the edited workbook.
- Linux `peak_kib` is the process high-water RSS including all phases.

Default cases have 10,000 and 100,000 numeric cells. Use `--shape dense --cells 1000000`
for the large workload on a host with ample memory. `--runs 1 --cells 1000` is a smoke test.
Use the same compiler, profile, machine, case set and run count for comparisons. The driver
reports medians and exits unsuccessfully for a missing metric, a failed result check or a
regression larger than `--tolerance` percent (default 10). Repeat suspicious cases in isolation,
especially sub-millisecond samples. The thresholds are local comparison settings. A noisy
shared host is unsuitable for setting release limits.

Cases above 500,000 numeric cells use a second sheet to stay below the XML event budget
per part. Each sheet holds up to 50,000 rows of ten values. For a one-million-cell
document the formula covers 50,000 inputs on the first sheet. The extra sheet contributes
to load, serialization, memory and reopen. The default XML limits stay in force.

```sh
python3 scripts/workbook_bench.py target/release/examples/workbook_profile --shape dense --cells 1000000 --runs 1
```

Record image-heavy, highly compressed and real-world multi-sheet cases separately. Performance data cannot establish
desktop Excel compatibility.

## Comparing two executables

Build the probe in both source trees using separate Cargo targets. Use the same example
source if the older revision predates the driver. Keep both binaries available.

```sh
python3 scripts/workbook_bench.py "$NEW" --reference-binary "$OLD" --cells 100000 --runs 3 --cpu
```

This starts the reference first and alternates the order for subsequent samples of each
case. Both binaries read the same input. The JSON `cases` field contains current medians
and `reference.cases` contains the matching reference medians. The driver writes the
measurements before returning a nonzero status on a regression. An existing `--baseline`
file must have the same run count, cases and metrics. Each probe must emit all six timing
phases exactly once and every measurement must be finite and nonnegative.

On Unix, `--cpu` uses the difference in child user and system time for the whole process
in milliseconds, including startup, file read and result verification. Wall times for
individual phases exclude those costs. See [Linux measurements](linux_measurements.md).
