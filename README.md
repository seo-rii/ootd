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
unsupported surfaces, and [ROADMAP.md](ROADMAP.md) for the compatibility, performance and release milestones.

### Implemented capabilities

- pinned documentation and capture contracts for Excel object model source acquisition,
- `office-idl` loading for canonical schema-backed metadata,
- `office-codegen` paths for summary generation and capture bundle normalization,
- `office-opc` bounded ZIP/XML loading, indexed part lookup and raw entry preservation,
- `excel-model` workbook, worksheet, and cell state,
- `excel-xlsx` format probing, package reuse, seekable writer output and verified save preparation,
- `excel-runtime` orchestration for workbook/session and range access,
- `excel-runtime` formula evaluation for arithmetic, comparisons, logical/control helpers, aggregate/statistical helpers, criteria aggregates, lookup/reference and reference metadata helpers, date/time serial, week, and text-parse helpers, error/info helpers, focused text helpers, and `Application`/`Worksheet.Evaluate`,
- `excel-runtime` Formula2 two-dimensional spill support for the current dynamic-array function slice,
- direct cross-sheet spill ordering and optional incremental calculation for static scalar formulas,
- offline workbook inspection with Python batch processing and reproducible performance probes,
- chart and drawing mutation with lossless-first relationship graph preservation,
- `office-capture` support for Windows capture bundle planning and materialization.

### Remaining compatibility work

- a complete Excel object model facade,
- full Excel calculation parity beyond the current formula subset,
- pinned desktop Excel observations for the behavioral runner and runtime adapter,
- a fully pinned real-world Windows capture bundle checked into the repository,
- typed PivotTable, pivot cache, refresh, and PivotChart integration,
- broader Office applications beyond the current Excel-first slice.

## Workspace Layout

- `crates/office-idl`: schema-backed types and JSON loaders for canonical Office IDL datasets.
- `crates/office-codegen`: code generation and capture-bundle normalization helpers.
- `crates/office-common`: shared primitives, ids, metadata, and error types.
- `crates/office-opc`: Open Packaging Conventions support with raw package entry preservation.
- `crates/office-capture`: Windows capture bundle planning, output layout, and execution artifacts.
- `crates/excel-model`: canonical workbook, worksheet, and cell state.
- `crates/excel-xlsx`: focused XLSX reader/writer support on top of the model and OPC layers.
- `crates/excel-runtime`: runtime orchestration and workbook/session APIs.
- `crates/excel-oracle` provides the runtime adapter, behavioral case contracts and offline inspection.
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

### Offline checks

```sh
cargo build --locked -p excel-oracle --example inspect_workbook
python3 -m scripts.check_workbook_cases --binary target/debug/examples/inspect_workbook
python3 scripts/dependency_inventory.py
```

Use the executable path under your Cargo target directory. The [inspection guide](docs/interfaces/workbook_inspection.md)
also covers individual files, batch timeouts and report fields. For performance work see
[recalculation](docs/interfaces/incremental_calculation.md), the [benchmark protocol](docs/test-protocols/workbook_bench.md)
and [Linux measurements](docs/test-protocols/linux_measurements.md).

## Continuous Integration

GitHub Actions runs the workspace test suite on pushes to `main`, pull requests, and manual dispatches.

```bash
cargo test --workspace --locked --quiet
```

## Documentation

- [Documentation index](docs/README.md)
- [Current compatibility status](STATUS.md)
- [Active roadmap](ROADMAP.md)
- [Historical Phase 1 plan](PLAN.md)
- [Excel runtime calculation surface](docs/interfaces/excel_runtime_calculation.md)
- [Spec roots](docs/spec_roots.md)
- [OM source acquisition](docs/specs/om_source_acquisition.md)
- [Windows capture runner contract](docs/specs/windows_capture_runner.md)

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for development expectations and contribution workflow.

## License

MIT. See [LICENSE](LICENSE).
