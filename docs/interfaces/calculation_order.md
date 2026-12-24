# Calculation Order And Memoization

Status: synthetic contract (`OOTD-050`). Desktop Excel evidence has not been captured for any row
below.

A calculation cycle is one `CalcContext` (see `docs/interfaces/runtime_environment.md`). Within a
cycle the runtime evaluates every formula cell at most once and orders evaluation by what formulas
read, so deep or cyclic workbooks cannot exhaust the native stack. The next cycle evaluates only
the formulas that a change concerns.

## Memoization

- Every formula cell result, whether a value or an error, is memoized in the context under
  `(sheet, row, column)`.
- Every reference to a cell observes the memoized result, so a volatile cell such as
  `=RAND()` has one value per cycle for all of its dependents. Shared precedents are evaluated
  once, so doubling chains grow linearly rather than exponentially.
- The memo is discarded after the cycle commits new spill ranges, because formulas evaluated
  before that may have read the old spill children.

## What Comes First

A formula that reads a cell without a result calculates that cell on the way, up to eight formulas
deep. Beyond that, the formula is set aside, and what it depends on is calculated first, with an
explicit heap stack (`calc/calculation_order.rs`), so native recursion stays shallow however long
the chain is.

The lexical references of a formula (A1 and sheet-qualified areas, 3D references, and defined
names) say what comes first. String literals and tokens followed by `(` are skipped, so `LOG10(` is
a function call rather than a cell. This order is a guess: `ROWS(A1:A9)` and `OFFSET(A5,-1,0)` name
cells that they do not read, `IF` reads one of its branches, and `INDIRECT` reads cells that it does
not name. A formula that still comes across a cell without a result is set aside once more.

Dynamic arrays that depend on other arrays settle within one calculation: it repeats while the
spill ranges change, and random numbers stay the same meanwhile.

## What Is Calculated Again

`Application.Calculate` and `ExcelRuntime::calculate_workbook_with_report` calculate the formulas
that a change since the last calculation concerns; the others keep their results. The first
calculation of a workbook, `CalculateFull`, and `CalculateFullRebuild` calculate all formulas.

No edit has to report what it changed. The last calculation left a copy of the cells, which shares
its storage with the workbook, and a comparison with it finds the changed values and formulas
(`calculation_memory.rs`). Formats are no change.

What a formula depends on is what it read when it was last calculated, not what its text names
(`calc/dependencies.rs`): a branch that `IF` did not take is no reason to calculate it, and
`INDIRECT` and `OFFSET` need no special case. As long as none of the cells that it read changes, a
formula takes the same way through them to the same result. Cells below each other whose formulas
read the same cells as seen from their own share one entry, so that a formula filled down 100,000
rows takes no more room than one.

- Formulas are always calculated if their result can change while all cells stay as they are: those
  that use the clock, random numbers, hidden rows, column widths, `CELL`, or a pivot table, and
  array formulas that show `#SPILL!`.
- An array formula and the cells that show its results change as one.
- All formulas are calculated when something else that formulas read has changed: a worksheet's
  name, order, or visibility, a defined name, a table, the values of a linked workbook, the date
  system, a separator, or which cells an array fills. So they are after a calculation that found a
  cycle, with iteration, and when a change concerns more than half of the formulas.
- An insertion, a deletion, or a sort that moves most cells of a workbook drops what the last
  calculation left. All formulas would be calculated anyway, and until then the workbook would
  take twice the memory.
- `Worksheet.Calculate` and `Range.Calculate` calculate all formulas of their cells.

Excel keeps the stored values of a file until something changes. OOTD calculates all formulas the
first time, as it does not know whether the program that stored the values knew them.

In tests, every calculation of a part is compared with one of all formulas. The regressions are in
`crates/excel-runtime/src/tests/changed_formulas.rs`, and the `recalculate` stage of the
[corpus sweep](../test-protocols/real_file_corpus_sweep.md) makes the same comparison with real
files.

## Cycles

Only formulas that really read each other are circular. A formula that names a cell without reading
it, or names it in a branch that is not taken, calculates normally.

- In a cycle, every member and every dependent evaluates to `#CALC!` and appears in
  `CalculationReport::circular`. `IFERROR` and `ISERROR` do not hide it, as Excel calculates no
  formula of a cycle.
- A legacy array formula is one formula: a cell that reads any cell of it depends on all it reads.

Cycle results are deterministic for a given workbook, independent of which cell starts the
evaluation. The regressions are in `crates/excel-runtime/src/tests/calculation_order.rs` and
`crates/excel-runtime/src/tests/runtime_environment.rs` (`calculation_*`).

## Iterative Calculation

`calcPr@iterate`, `iterateCount`, and `iterateDelta` load into `WorkbookIteration`
(`ExcelRuntime::workbook_iteration`/`set_workbook_iteration`). Invalid values fail closed: a count
outside 1..=32,767, or a negative or non-finite delta, is a load `Parse` error and a setter
`InvalidArgument`. Changed settings rewrite only these three attributes, omit Excel's defaults
(off, 100, 0.001), and keep every other `calcPr` attribute.

With iteration enabled, a workbook calculation runs up to `max_iterations` passes over every
worksheet inside one `CalcContext`:
- a circular reference reads the referenced cell's value from the previous pass instead of
  failing;
- the memo is discarded between passes;
- calculation stops early once no formula result moved by more than `max_change`;
- converged or capped cycles are not reported as circular.

Without iteration, cycles still evaluate to `#CALC!`. Worksheet and range `Calculate` run a single
pass.

The regressions are in `crates/excel-runtime/src/tests/iterative_calculation.rs`.

## Remaining Boundaries

- `Application.Iteration`, `MaxIterations`, and `MaxChange` are not dispatchable members yet,
  because the pinned object-model template has no captured evidence for them. Hosts use the Rust
  API.
- Passes evaluate sheets in collection order, so the iteration count Excel needs to converge may
  differ from this runtime's.
- The memory of the last calculation is not stored in files, so the first calculation after opening
  visits every formula.
