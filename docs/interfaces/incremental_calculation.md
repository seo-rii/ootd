# Incremental workbook calculation

`ExcelRuntime::calculate_workbook_incremental(workbook)` returns an
`IncrementalCalculationReport`. Its `report` uses the same addresses, outcome categories and
ordering as `calculate_workbook_with_report`. The `recalculated` and `reused` counts partition
the formula cells in that report. Each formula counts once even in an iterative workbook.

The first call calculates the whole workbook. A complete scalar pass can retain a reverse
dependency index on the open workbook for the next call. Changes to input values, including
adding or clearing a cell in a referenced range, invalidate all reachable dependents. Rectangles
stay compact even when they include many empty cells. The evaluator reuses successful clean
results in its ordinary calculation context. Cache writeback, dirty flags and the calculation
snapshot used by save follow the full calculation path.

The index belongs to the runtime session. Saving does not serialize it into the workbook.
Closing and reopening a workbook starts a cold calculation. Full, sheet and range calculation
APIs remain available with their existing behavior.

## Conservative boundaries

Changes to formula text or location, cached formula output, worksheet layout, locale or date
system require a fresh pass. Iteration, spill and grouped formulas, defined names, external
references, volatile functions, unresolved results and errors prevent reuse. The index checks
the current model against the last successful pass, including blank-to-value and value-to-blank
transitions, independently of the serialization dirty flags that a save can clear.

This is an evaluation optimization. Detecting edits, producing the complete address-level
report and maintaining the save snapshot still require work proportional to the workbook's
materialized cells. No desktop Excel verification is claimed.

## Measure one edit

```sh
cargo run --locked --release -p excel-runtime --example recalculation_profile -- 1000 5
cargo run --locked --release -p excel-runtime --example recalculation_profile -- 10000 5
```

The arguments select 1–100,000 formula rows and 1–100 samples. Two independent
workbooks start with one input and one formula per row. After a warm pass, each sample
edits a single input and alternates which calculation runs first. The example reports
median calculation time, checks identical reports and every output, and requires exactly
one recalculated formula. Setup, editing and validation are outside the timed section.
Complex dependency graphs and unsupported inputs need separate measurements.
