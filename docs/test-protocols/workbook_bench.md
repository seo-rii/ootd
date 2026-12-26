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
COUNTIF over column A, edits A1, recalculates, saves and checks the two cached results after reopen.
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

The supported workloads exercise a single plain worksheet. Record image-heavy, highly
compressed and multi-sheet corpus results separately. Performance data cannot establish
desktop Excel compatibility.
