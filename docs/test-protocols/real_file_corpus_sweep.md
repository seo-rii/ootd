# Real File Corpus Sweep

The behavioral Oracle (`behavioral_excel_oracle.md`) proves exact results for a few pinned cases.
The sweep answers another question: what share of the workbooks people actually have can OOTD open,
save, edit, and recalculate? It needs no desktop Excel, because a workbook already stores the value
Excel last calculated next to each formula.

```bash
cargo run --release -p excel-oracle -- corpus-sweep --root PATH --details details.jsonl > summary.json
```

`--root` names a workbook or a directory and can be repeated. `--output-dir` keeps the saved
workbooks so that another reader can open them. Every file is probed in its own process with a time
limit (`--timeout-seconds`, 60 by default), so a crash or a hang is one record and not the end of
the run. `--stage NAME` runs one stage alone after `open`, and can be repeated.

`--password TEXT` can be repeated too, and is tried on every encrypted workbook. `open` and
`saveUnchanged` work with the encrypted file itself, so the saved one is encrypted again; the other
stages work with the package inside it. An encrypted workbook that no password fits is refused.

Directories are searched for `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xlsb`, `.xls`, and `.xlt` files.
When something of a binary file is left out, the `open` stage passes and its message lists it. All
stages run with `DisplayAlerts` off, so such a workbook can be saved
([Binary workbooks](../interfaces/binary_workbooks.md)).

## Stages

| Stage | What it proves |
|---|---|
| `open` | the package and every modeled part load |
| `saveUnchanged` | saving without edits keeps every part, and the result opens with the same cells |
| `editCells` | a number written below the cells of the first worksheet and one written over its first constant survive a save and reopen, and no other cell or unrelated part changes |
| `calculate` | a full recalculation finishes; its results are counted separately |
| `recalculate` | 40 cells all over the workbook change in four steps, with a calculation of the changed formulas after each; then every cell has what a full recalculation gives |
| `insertRow`, `deleteColumn` | a structural edit is applied and saved, or refused before it changes anything |
| `formatCells` | a fill, a number format, an alignment, borders, a font, a row height, a column width, and a merge on the first worksheet read back before and after a save, and no other format, cell, merge, or unrelated part changes |
| `copyCells` | the first 60 rows and 20 columns of the first worksheet look the same after a copy into a new workbook and a save, without the rows that a filter hides; cells in the default format of the source take that of the new workbook |
| `editSharedFormulas` | the first cell, a later cell, or both of every shared formula take a number, and all other cells keep their formulas and values after a reopen |
| `editTables` | every table takes eight changes (a copy of all its cells, rows, columns, names, totals), or a workbook without tables gets one; a refused change leaves everything as it was, and tables and cells read back alike after a reopen |
| `filterAndSort` | every filter is applied again, cleared, sorted by its first column in both orders, sorted and filtered by the fill of its first cell, and given a criterion, or a workbook without filters gets one; sorting keeps all values, a refused step leaves everything as it was, and filters, orders, hidden rows, styles, and cells read back alike |
| `validateCells` | the first 40 validations of every worksheet are read, stated again without a change, replaced in one of their cells, and copied, or a workbook without validations gets one; validations and cells read back alike after a reopen |
| `formatConditionally` | the first 40 conditional formats of every worksheet are read, stated again, recolored, and copied, one of each of twelve kinds is added, and one cell loses its rules; rules, cells, and what `DisplayFormat` shows read back alike after a reopen |
| `moveReferences` | up to twelve worksheets get names that need quotes, and in up to three of them the cells that a formula reads are cut, with everything that belongs together with them, and pasted below all content, every other time on another worksheet; after a recalculation every formula gives what it gave before, and the cells read back alike |
| `annotateCells` | the first 40 links, 40 notes, and 40 threaded comments of every worksheet are read, changed, and copied, some are shown, cut, resolved, or deleted, the cells of 40 sparklines are copied and cut, and two cells get a link and a note and two others a thread with a reply, with a row inserted in between; links, notes, threads with their authors, sparklines, and cells read back alike after a reopen |
| `presentDifferently` | every setting of the pages and the window of every sheet is given the value that it has, which must leave the saved file byte for byte as it was, and then all sheets are turned, get other paper, margins, headers, a print area, and titles, and are frozen, scrolled, and zoomed; settings and cells read back alike after a reopen |
| `copyWorksheets` | the first two worksheets and a chart sheet are copied to the end; a copy has all that its source has, before and after a reopen, and its formulas give the same results; deleting the copies again leaves the names and every part as they were |
| `copyToNewWorkbook` | the first two worksheets and a chart sheet are copied to a new workbook each, after a recalculation; a copy has all that its source has, its formulas give the same results from what the links to the source remember, and every number of a link in a formula has its link |
| `moveToNewWorkbook` | the worksheet that the others name most moves to a new workbook; the others give the same results, no name loses what it refers to, and both workbooks read back alike after a reopen |
| `movePivotTables` | up to three worksheets with pivot tables, and up to three with their sources or with tables, are each copied to a new workbook, moved there, and deleted; in both workbooks every pivot table has its cache with its number, every cache is listed and finds its source or the file of it, and pivot charts have their pivot table; cells read back alike after a reopen |
| `refreshPivotTables` | every pivot table is refreshed, which changes no cells but its own, and one that cannot be refreshed changes nothing; tables, caches, and sources fit together in the saved file, the series of pivot charts are columns of their tables, cells read back alike after a reopen, and a second refresh changes none |
| `changePivotTables` | up to three pivot tables get a data field more and an item hidden, and after both are undone their cells are as before; then they get a data field that counts, another order, form, and style; no cells but theirs change, tables fit to their caches in the saved file, cells read back alike after a reopen, and the tables are laid out alike from the file |
| `makePivotTables` | a pivot table is made from the first list of each of the first two worksheets with one, on a new worksheet: a field on rows, one on columns or as a page field, and a count; its grand total is the number of records, no other cells change, tables fit to their caches in the saved file, cells read back alike after a reopen and stay so after a refresh, and once the tables are cleared no part of them is left |
| `takeShownCells` | in the used range of every worksheet, constants, formulas, and blanks add up to all cells; what the first four filters show is copied to a new workbook without the hidden rows, and deleted so that only these are left; up to 24 blocks of rows of the first worksheet, deleted in one call and one after another, leave the same file, byte for byte |
| `fitSizes` | the rows and the columns of up to eight worksheets are fitted to their cells, which changes nothing else; sizes read back alike after a reopen, and fitting again changes none; in files from Excel, the sizes are compared with those that the file says were fitted |
| `removeSignatures` | a signed workbook is not saved before its signatures are deleted; then it is, with the same cells and no other change, and can be edited |

Every stage that reopens a file also requires that all defined names refer to what they did when it
was saved, and that no `#REF!` in the saved XML was taken for a spill range.

A stage is `passed`, `refused` (a deliberate `Unsupported` boundary), `failed`, `crashed`, or
`timedOut`. The later stages run only for files that open. A stage that makes many edits passes when
some of them are refused; its message in the details lists them.

## Formula Results

Every formula with a stored value is compared after recalculation: numbers to about 15 significant
digits, everything else exactly. The categories are:

- `matched` and `mismatched`;
- `unsupported` and `external`: the runtime kept the stored value and reported the formula;
- `unstable`: the result depends on the clock or on random numbers;
- `uncached` and `circular`.

A mismatch is evidence, not proof. Some producers store placeholder zeros, some files were edited
without being recalculated, and stored values can come from an older Excel or from another program.
The details record names the producing application for that reason.

`moveReferences` compares the runtime with itself, so stored values play no part. It leaves the
results out when a formula depends on where cells are (`ROW`, `OFFSET`, `INDIRECT`, a relative name,
a column of a table where one value is due), and those of random numbers and the time.

## Checking The Saved Files

The sweep opens its own output, which cannot show that another program can, or that the codec does
not merely undo its own mistakes. With `--output-dir`,
also:

- validate every changed part against the ECMA-376 transitional schemas, and report only errors
  that the source part does not have;
- open source and saved file with another reader (openpyxl, LibreOffice) and compare the cells.
  A file that this reader could not open before proves nothing. Values that the reader recalculates
  or that depend on the clock differ without a defect;
- let the reader recalculate source and saved file of `moveReferences`: all cells have the same
  values, if in other places;
- for `annotateCells`, count in the XML that every note has one box, every box a note, and every
  link its relationship, and let another reader list the notes. The stage passed for boxes of a kind
  that the codec did not know, because it knew them neither before nor after. For threads, look in
  the XML for identifiers that come twice, authors that the workbook does not list, replies away from
  their thread, and a note with the thread's identifier and text beside each;
- for `presentDifferently`, let two other readers list the page settings and the frozen panes, which
  are the same for every worksheet;
- for `Range.Text`, compare with a reader that exports cells as shown.

## Corpus Rules

- Corpus files are untrusted third-party data. Keep them outside the repository, and never commit
  them or content copied from them. A regression test rebuilds the shape synthetically.
- Report the corpus together with its numbers. Test suites of other spreadsheet libraries are
  mostly edge cases, malformed files, and fuzzer output, so their pass rate is lower than that of
  ordinary business files.
- Compare runs over the same files with the same time limit. It counts for all stages of a file
  together, so a new stage needs a longer one.
- The sweep never replaces an Excel Oracle observation. It selects what to work on.
