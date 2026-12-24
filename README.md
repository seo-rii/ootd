# OOTD

OOTD is a Rust workspace for building an Office-style application stack around an application object model rather than a file-format-only API.

The current repository focuses on the Excel slice first. The near-term goal is not a complete spreadsheet product, but a compatibility-oriented core that can:

- preserve XLSX packages with a lossless-first bias,
- normalize machine-readable Excel object model inputs,
- generate code and metadata from pinned contracts, and
- expose an Excel-compatible runtime surface for workbook, range, formula, and chart workflows.

## Status

This project is pre-1.0 and implements a broad compatibility-oriented core, but it does not yet
claim full Excel parity. See [STATUS.md](STATUS.md) for the supported, partial, preserve-only, and
unsupported surfaces, and [ROADMAP.md](ROADMAP.md) for the active M0-M5 sequence.

Implemented so far:

- pinned documentation and capture contracts for Excel object model source acquisition,
- `office-idl` loading for canonical schema-backed metadata,
- `office-codegen` paths for summary generation and capture bundle normalization,
- `office-opc` package loading with raw entry preservation,
- `excel-model` workbook, worksheet, and cell state,
- `excel-xlsx` load/save support for a focused vertical slice,
- `excel-runtime` orchestration for workbook/session and range access,
- `excel-runtime` formula evaluation for arithmetic, comparisons, logical/control helpers, aggregate/statistical helpers, criteria aggregates, lookup/reference and reference metadata helpers, date/time serial, week, and text-parse helpers, error/info helpers, focused text helpers, and `Application`/`Worksheet.Evaluate`,
- `excel-runtime` Formula2 two-dimensional spill support for the current dynamic-array function slice,
- chart and drawing mutation with lossless-first relationship graph preservation,
- inserting and deleting rows, columns, and cells with everything that refers to them,
- changing number formats, fonts, fills, borders, alignment, row heights, column widths, and merges, and copying them between workbooks,
- tables as `ListObjects`, filters that hide rows, and sorting,
- data validation and conditional formats, and what cells show with them,
- links, notes, threaded comments, page setups, print areas, and frozen panes,
- opening `.xlsb` and `.xls` workbooks, and opening and saving workbooks that a password protects,
- `corpus-sweep` in `excel-oracle`, which opens, saves, edits, and recalculates a directory of real workbooks and counts what fails,
- `office-capture` support for Windows capture bundle planning and materialization.

Not implemented yet:

- a complete Excel object model facade,
- shapes and page breaks as objects; they are preserved and move with edits, but have no typed API,
- changing the layout or the filters of pivot tables, new pivot tables, and PivotCharts that follow
  their pivot table; pivot tables are read, calculated, and refreshed from cells of the workbook,
- writing `.xls` and `.xlsb` files,
- full Excel calculation parity, and results observed in desktop Excel: the behavioral runner exists,
  but no real Excel run or Windows capture bundle is pinned yet,
- broader Office applications beyond the current Excel-first slice.

## Workspace Layout

- `crates/office-idl`: schema-backed types and JSON loaders for canonical Office IDL datasets.
- `crates/office-codegen`: code generation and capture-bundle normalization helpers.
- `crates/office-common`: shared primitives, ids, metadata, and error types.
- `crates/office-opc`: Open Packaging Conventions support with raw package entry preservation.
- `crates/office-capture`: Windows capture bundle planning, output layout, and execution artifacts.
- `crates/excel-model`: canonical workbook, worksheet, and cell state.
- `crates/excel-binary`: translation of `.xlsb` and `.xls` workbooks into packages of the XML format.
- `crates/excel-xlsx`: focused XLSX reader/writer support on top of the model and OPC layers.
- `crates/excel-runtime`: runtime orchestration and workbook/session APIs.
- `docs/`: repository documentation and spec intake notes.
- `specs/`: canonical schemas, pinned templates, and generated spec assets.
- `fixtures/`: reserved location for the tracked corpus and golden inputs introduced by M1; current synthetic workbooks are generated inside tests.
- `excel_compatibility_bundle/`: archived background bundle that informed the current layout.

## Getting Started

### Requirements

- Rust `1.88` or newer

### Common Commands

```bash
cargo test --workspace --quiet
```

Run a focused crate test pass while iterating:

```bash
cargo test -p excel-xlsx
cargo test -p office-capture
```

## Continuous Integration

GitHub Actions runs the workspace test suite on pushes to `main`, pull requests, and manual dispatches.

```bash
cargo test --workspace --locked --quiet
```

## Documentation

- [Documentation index](docs/README.md)
- [Current compatibility status](STATUS.md)
- [Active roadmap](ROADMAP.md)
- [Real-world compatibility plan](docs/real_world_compatibility_plan.md)
- [Historical Phase 1 plan](PLAN.md)
- [Excel runtime calculation surface](docs/interfaces/excel_runtime_calculation.md)
- [Spec roots](docs/spec_roots.md)
- [OM source acquisition](docs/specs/om_source_acquisition.md)
- [Windows capture runner contract](docs/specs/windows_capture_runner.md)

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for development expectations and contribution workflow.

## License

MIT. See [LICENSE](LICENSE).
