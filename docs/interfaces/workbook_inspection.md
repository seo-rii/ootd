# Offline workbook inspection

Build the Rust example from the repository root. The Python wrapper needs only the standard
library. Pass `--binary` if Cargo puts the binary outside the default target directory.

```sh
cargo build --locked -p excel-oracle --example inspect_workbook
target/debug/examples/inspect_workbook -- local.xlsx
python3 scripts/inspect_workbooks.py --binary target/debug/examples/inspect_workbook \
    --timeout 60 --calculate --roundtrip -- local.xlsx second.xlsm
```

The process reads up to 128 MiB plus one byte to detect oversize inputs, then applies the
runtime ZIP and XML limits. It never overwrites the source, runs macros or updates links.
By default it only opens and inventories the workbook. The JSON report has schema version 1.

- Each sheet lists its internal ID, kind, stored cells, formulas and dynamic anchors.
  Cell values, formulas and link destinations are omitted. The wrapper reports local filenames
  and errors can contain diagnostic context. Treat the output as local data.
- Signed packages, active content, pivot content-type markers and external data kinds identify
  preservation concerns. Marker counts do not establish support for modifying such features.
- `--calculate` evaluates a private in-memory copy. Unresolved formulas include counts and
  up to 20 sheet/row/column addresses per category. Evaluated Excel errors are counted separately.
  An omitted calculation has a null result.
- `--roundtrip` attempts a same-format lossless memory save and reopen, after calculation when
  requested. It checks sheet order, names, types and visibility. A refusal is reported using the
  error code. This check covers the runtime's own reader, not external applications.

The Python API is `scripts.inspect_workbooks.inspect_workbook(path, binary=..., timeout=...,
calculate=True, roundtrip=True)`. Each input gets its own process and timeout. Interrupting the
batch stops the current child. Progress goes to stderr and one JSON object per file goes to
stdout. A failed process, invalid result or timeout produces an error row and a nonzero batch
exit after the remaining files are inspected. For an acceptance check also require
`calculation.complete`, `roundtrip.reopened` and `roundtrip.sheetLayoutMatches` in each report.

## Embedding options

The subprocess interface keeps Rust ownership and panic handling inside the executable. A C
library would need a separately versioned handle ABI, caller-owned error buffers, a panic
boundary and allocation/free rules. A browser build needs host-provided file IO, clocks and
randomness, a supported ZIP backend and a worker for cancellation. Neither target currently
has a validated native binding. For Python batch tools use the executable interface above.
