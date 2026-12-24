# OOTD Documentation

This directory is the documentation entry point for `ootd`.

Start here if you want to understand the repository before jumping into crate code.
Some detailed implementation notes currently remain in Korean because they were written directly alongside development work.

## Core Entry Points

- [Repository overview](../README.md)
- [Current compatibility status](../STATUS.md)
- [Active roadmap](../ROADMAP.md)
- [Real-world compatibility plan](real_world_compatibility_plan.md): how far OOTD is from handling most Excel files, and what to build next.
- [Historical implementation plan](../PLAN.md)
- [Contributing guide](../CONTRIBUTING.md)

## Current Runtime Surfaces

- [Excel runtime calculation surface](interfaces/excel_runtime_calculation.md): current formula evaluator scope, supported functions, and known gaps.
- [Workbook dirty domains](interfaces/workbook_dirty_domains.md): prompt, semantic, serialization, calculation-cache, and package-graph state transitions.
- [Workbook.SaveAs capability contract](interfaces/workbook_save_as.md): supported defaults and fail-closed optional arguments.
- [Workbooks.Open capability contract](interfaces/workbooks_open.md): read-only behavior, offline link policy, and fail-closed optional arguments.
- [XLSX codec option contract](interfaces/xlsx_codec_options.md): supported profile/preservation modes and fail-closed alternatives.
- [Cell text and number formats](interfaces/cell_text.md): what `Range.Text` and `NumberFormat` return, and the formats rows and columns give new cells.
- [Text written into cells](interfaces/entered_text.md): the formulas, numbers, dates, and logicals that Excel makes of text which a macro writes, and the number formats that come with them.
- [Changing cell formats](interfaces/cell_formats.md): number formats, fonts, fills, borders, alignment, sizes, and merges, what a save writes for them, and what copies bring along.
- [Pivot tables](interfaces/pivot_tables.md): how pivot tables are read and calculated, their objects, and `GETPIVOTDATA`.
- [Working with tables](interfaces/tables.md): `ListObjects`, how formulas and pivot caches follow a changed table, and what a save writes.
- [Validation and conditional formats](interfaces/cell_rules.md): `Range.Validation`, `Range.FormatConditions`, and `Range.DisplayFormat`, how rules move and copy, and what a save writes.
- [Links and notes](interfaces/links_and_notes.md): `Hyperlinks`, `Comments`, and `CommentsThreaded`, where they go with their cells, and what a save writes.
- [Sparklines](interfaces/sparklines.md): what becomes of them when the cells that they are in or show are edited, copied, or cut.
- [Windows and page setup](interfaces/windows_and_page_setup.md): the active sheet, selections, frozen panes, and zoom (`Window`), and paper, margins, headers, print areas, and titles (`PageSetup`).
- [Copied worksheets](interfaces/copied_worksheets.md): what a copy brings along, what it and its tables and names are called, what refers to it, and the links that a copy or a move to another workbook leaves.
- [Filters and sorting](interfaces/filters_and_sorting.md): `AutoFilter`, `Range.Sort`, and `Sort` objects, what they select and order, and what a save writes.
- [Special cells](interfaces/special_cells.md): `Range.SpecialCells`, deleting several ranges, and the
  rows that a filter hides.
- [Worksheet cell value channel policy](interfaces/worksheet_cell_values.md): blank versus missing cells, typed value lexicals, entity resolution, and formula-cache presence.
- [Source tolerance and source defects](interfaces/source_tolerance.md): spellings and inconsistencies of real files that load without repair, and what a save may keep.
- [Unsupported execution method contract](interfaces/unsupported_execution_methods.md): refresh, spelling, fixed-format export, and print methods without configured backends.
- [Binary workbook contract](interfaces/binary_workbooks.md): how `.xlsb` and `.xls` files are opened, what is left out, and how they are saved.
- [Encrypted workbook contract](interfaces/encrypted_ooxml.md): opening with a password, saving encrypted again, and what the password members do.
- [OPC digital signature policy](interfaces/digital_signatures.md): artifact inventory, fail-closed package rewrite behavior, and removing signatures.
- [Active-content inventory and save policy](interfaces/active_content.md): VBA/XLM/ActiveX/OLE/custom UI markers, lossless preservation, and fail-closed macro conversion.
- [Behavioral Excel Oracle protocol](test-protocols/behavioral_excel_oracle.md): typed cases, run manifests, desktop Excel execution, and differential gates.
- [Real file corpus sweep](test-protocols/real_file_corpus_sweep.md): how many real workbooks open, save, edit, and recalculate, and how to read the numbers.

## Spec Intake And Contracts

- [Spec roots](spec_roots.md): source-of-truth references for XLSX, OPC, and Excel object model intake.
- [OM source acquisition](specs/om_source_acquisition.md): how Excel COM type library and PIA inputs are pinned and normalized.
- [Windows capture runner](specs/windows_capture_runner.md): capture bundle layout, output contract, and current execution boundary.
- [Differential regression reports](specs/differential_regression_reports.md): Oracle/runtime comparison report and gate summary JSON contracts.

## Repository Data Sources

- [`../specs/`](../specs/): canonical schemas, generated assets, and pinned templates used by the codebase.
- [`../specs/pinned/`](../specs/pinned/): versioned contract templates and pinned capture placeholders.
- `../fixtures/`: reserved for the tracked corpus and golden inputs introduced by M1. Current
  synthetic workbooks are generated inside crate tests, so a clean clone does not yet contain
  tracked fixture files.

## Background Material

- [`../excel_compatibility_bundle/`](../excel_compatibility_bundle/): original bundle of architecture notes and references that informed the current workspace split.

## Reserved Documentation Areas

The following directories exist for focused documentation as the project grows:

- `architecture/`
- `interfaces/`
- `test-protocols/`

When a change adds a new long-lived design boundary, prefer placing the document under one of those directories instead of growing a single catch-all note.
