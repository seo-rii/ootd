# Real-World Compatibility Plan

This document answers two questions: how far OOTD is from handling most Excel files stably, and what
to build next, in which order. The numbers come from the
[real file corpus sweep](test-protocols/real_file_corpus_sweep.md); boundaries of single features
stay in the contracts under `interfaces/`.

## What "Handling Most Files" Means

| Level | A program using OOTD can | State |
|---|---|---|
| 1. Keep | open a workbook, change cells, and save it without losing or damaging anything | reached for `.xlsx`/`.xlsm` |
| 2. Calculate | recalculate it and get the values Excel stored | reached for the functions in use |
| 3. Restructure | insert and delete rows, columns, and cells, with everything that refers to them | reached but for a few edits, listed below |
| 4. Format | read and change how cells look: number formats, fonts, fills, borders, sizes, merges | mostly reached |
| 5. Work with content | use tables, filters, validation, comments, and page setup as objects | mostly reached |
| 6. Every Excel file | `.xlsb`, `.xls`, encrypted, and signed workbooks | mostly reached: encrypted workbooks, `.xlsb`, `.xls`; signed ones can be saved without their signatures |

Levels 1 to 3 are about files; levels 4 and 5 are about programs that automate Excel.

## Measured State

Sweep of 2,212 `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, and `.xlsb` files on 2026-12-24, with all
twenty-seven stages:

| | Files |
|---|---|
| Open | 2,168 (98.0%); 2 are refused, 42 are damaged or do not open |
| Save unchanged; write cells, save, reopen; recalculate | 2,166 of them; 2 are signed |
| Insert a row | 2,118 |
| Delete a column | 2,107 |
| **Pass all twenty-seven stages** | **2,084 (94.2%), 2,050 of them with every formula right** |

The other 84 files that open stop at the inserted row, the deleted column, or a new table: most of
them because a pivot table or an array would be cut, which Excel refuses, too.
[What Still Fails](#what-still-fails) lists the others. Of 101,363 formulas, 75,501 match and 71 differ; 142 are not calculated, 3,262 read other
workbooks, 22,275 depend on the clock or on random numbers, and 111 have no stored value. The 820
`.xls` files, described below, were measured on their own.

The rest of this section tells how it got there. The numbers of each phase are those of its time.

### Before And After Each Phase

Sweep of 2,130 `.xlsx`, `.xlsm`, `.xltx`, and `.xltm` files on 2026-12-22, before phase 1 and after
it, over the same files:

| | Before | After |
|---|---|---|
| Files | 2,130 | 2,130 |
| Open | 1,828 (85.8%) | 2,085 (97.9%) |
| Save unchanged, of those that open | 1,808 | 2,083 |
| Write cells, save, reopen | 1,796 | 2,082 |
| Recalculate | 1,806 | 2,082 |
| Insert a row | 1,635 | 2,012 |
| Delete a column | 1,184 | 1,951 |
| Formulas whose result differs from the stored value | 9,106 | 74 |
| Formulas not calculated (unsupported) | 1,358 | 130 |
| **Pass every stage with every formula right** | **1,098 (51.5%)** | **1,908 (89.6%)** |

Another 64 files stop only where Excel refuses the edit too, such as cutting a pivot table or part
of an array, which makes 1,972 (92.6%). Of 97,762 formulas, 71,892 match; 22,275 depend on the
clock or on random numbers, 3,279 read other workbooks, and 111 have no stored value.

Without XlsxWriter's 1,033 small generated files, 1,097 files remain. Of those, 1,052 (95.9%) open,
up from 797 (72.7%), and 892 (81.3%) pass everything, up from 515 (46.9%).

Phase 2 added two stages, measured on 2026-12-23 over the same files. 1,893 files (88.9%) pass all
eight stages:

| Of 2,084 files | Passed | Reasons |
|---|---|---|
| Format cells, a row, a column, and a merged block | 2,082 | two signed workbooks cannot be saved |
| Copy cells with their formats into a new workbook | 2,048 | the copied range holds array formulas or data tables, which were refused then |

Phase 3 has added fourteen stages so far, measured on 2026-12-23 over the same files. 1,914 files
(89.9%) pass all twenty-two stages, and 1,891 of them with every formula right. Without the stage that
renames worksheets, which 22 Strict workbooks refuse, they are 1,921 and 1,898:

| Of 2,092 files | Passed | Reasons |
|---|---|---|
| Write numbers into shared formulas | 2,092 | |
| Change every table, or add one | 2,085 | tables that do not fit in with other content, signatures |
| Apply, clear, and set every filter, or add one, and sort its rows | 2,089 | a table inside the filtered cells, signatures |
| Read, restate, replace, and copy validations, or add one | 2,090 | signatures |
| Read, restate, recolor, copy, and delete conditional formats, and add one of each of twelve kinds | 2,090 | signatures |
| Rename worksheets, cut cells that formulas read, and get the same results | 2,068 | worksheets of Strict workbooks cannot be renamed, signatures |
| Read, change, copy, cut, and delete links and notes, add two of each, and insert a row | 2,090 | signatures |
| Read, restate, and change the page and the window of every worksheet | 2,089 | signatures, a chart sheet of a Strict workbook |
| Copy two worksheets and a chart sheet, get the same results, and delete the copies without a trace | 2,089 | signatures, a chart sheet of a Strict workbook |
| Copy the same sheets to new workbooks, with links to what stays behind, and get the same results | 2,089 | signatures, a chart sheet of a Strict workbook |
| Move the worksheet that others name most to a new workbook, and get the same results in both | 2,090 | signatures |
| Copy, move, and delete worksheets with pivot tables, their sources, or other tables | 2,092 | |
| Find cells by kind, copy and delete what a filter shows, and delete blocks of rows together | 2,090 | signatures |
| Fit rows and columns to their cells, twice with the same sizes | 2,090 | signatures |

These stages make many edits, and some of them are refused without a trace: in 671 files a change to
a table, mostly because its new column would push a chart or a picture, and in 11 files a sort, over
merged cells or arrays. The stage that deletes blocks of rows meets a refusal in 156 files, mostly because blocks of rows
would cut a table or a pivot table. Because deleted table columns now leave `#REF!` in
formulas, 1,968 files pass `deleteColumn`, and 1,924 files (90.3%) pass the stages of phase 1 with
every formula right. Two files with impossible tables, which were edited blindly before, are refused.
In 132 files, `DisplayFormat` refuses a cell that a table or pivot table may format.
The stage that renames worksheets cuts cells in 199 files; in the others it proves the new names
alone. Links or notes were in 146 files before their stage added its own. Copies and moves are refused
without a trace in 22 Strict workbooks, for pivot tables of an external data source that would go to
another workbook (16 files), and for a worksheet with slicers (1).

Phase 4 has begun with encrypted workbooks. The corpus holds seven, whose passwords the libraries'
tests give. All seven open, and what they write is encrypted again. With them, 2,092 files (98.2%)
open, 2,090 can be saved, and all 99,193 formulas are read. The stages above count them too.

Then came `.xlsb`. Of 82 such files from calamine, pandas, POI, and LibreOffice, 76 open. Five of
the others are damaged on purpose, and nobody knows the password of one. All 76 can be saved as
`.xlsx`, edited, and recalculated, and 68 pass all twenty-two stages. Of their 2,170 formulas, two
differ from what Excel stored and three call functions that do not exist. LibreOffice reads 73 of
the files and of their translations, and shows no difference in 53. In the others it does not read
names of the source, refreshes pivot tables, or gives shapes other sizes. With `.xlsb`, 2,168 of
2,212 files (98.0%) open and 2,166 can be saved.

Then came `.xls`, with 820 more files from the same sources. 738 open, and all of them can be saved
as `.xlsx`, edited, and recalculated. Of the others, 24 are from Excel 95 or before, 24 are no
workbooks but have the name of one, 33 are damaged, and nobody knows the password of one. In 583 of
the 738 nothing was left out at first, in 643 since their drawings are translated, and in 679 since
their charts are, and in 697 since their pivot tables are. Of their 100,080 formulas, 91,697 give what the file stored, 1,524 need another
workbook, and 915 change with every calculation. The evidence is in
[Binary workbooks](interfaces/binary_workbooks.md). The results that differ in test workbooks for
functions are the next row of phase 4.

**Filters and orders that the files record.** Applying the 34 active filters again, one of them by
icon, hides exactly the rows that the files hide. Of 30
recorded sort orders, 23 leave the rows as they are. In three files the rows are out of order
themselves, and four orders name a range that does not fit its table or its merged cells any more.

**Sizes that the files record.** Excel marks the columns that it fitted and the rows whose height
nobody chose. In files that name Excel as their program, 1,296 of 1,989 such rows come within two
pixels of what the file says, and 1,296 of 1,394 (93%) without two files whose heights a converter made
up. Of 2,734 columns, 1,586 (58%) come within two pixels. More cannot be expected of all of them: a
column keeps its mark when its text changes later, files from a Mac or from a screen with another
scale have other widths, and most of the rest are columns of pivot tables, whose buttons are not
counted. The built-in widths of characters were checked on such columns: most short text in Calibri
11 and Arial 10 agrees to the pixel.

**Conditional formats that the files record.** For 110 files that have some, the fills that
`DisplayFormat` gives were compared with those that LibreOffice exports. Of 5,334 cells, 1,302 of them
filled by a rule, 196 differ by more than one step of a color. LibreOffice applies rules in the order
of the file instead of by priority, applies only the first that holds, drops those of pivot tables,
mixes a pattern into one color, and rounds tints in its own way.

The median file opens in 10 ms and 99% open within 131 ms, with light optimization. In three large
files, one of them with an 18 MB worksheet, a stage of many edits needs more than the 30 seconds that
it got. Run alone with more time, one passes every stage, and the others meet a refusal.

### How To Read This

- The corpus is the test files of seven spreadsheet libraries (calamine, ClosedXML, EPPlus, Open XML
  SDK, pandas, Apache POI, XlsxWriter). They are edge cases, old bug reports, and fuzzer output, and
  half of them are small files written by XlsxWriter. Ordinary business files should do better, but
  that is an expectation and not a measurement.
- Two thirds of the formulas are in files that name Excel as the program that saved them. The rest do
  not say, or come from other programs, whose stored values can differ from Excel's.
- No result has been checked in desktop Excel. The saved files were checked against the ECMA-376
  schemas and opened with openpyxl and LibreOffice instead.

### Saved Files In Other Readers

- **Schemas.** 42,683 saved files, up to 27 from each source, have no kind of schema error that
  their source lacks, except `xml:space="preserve"` on text, which Excel writes too.
- **openpyxl** reads 2,062 of the sources, and every file saved from them except two that ran out of
  time and those of two sources whose stylesheet or worksheet is not where openpyxl looks for it.
  Cells and formulas are the same apart from recalculated values. It sees the formats that the sweep
  set, and the old ones elsewhere.
- **LibreOffice** read 976 of a sample of 1,000 sources, and every file saved from them. The text of
  956 of 961 workbooks is the same after a save without edits; the other 5 hold random numbers or
  the time. It shows the new formats in 171 of 174 workbooks that were checked for them; the other
  3 start with a chart, dialog, or macro sheet, which the check did not account for.
- **Filters in LibreOffice.** In 238 workbooks that the sweep filtered and sorted, it finds the 209
  filters over the ranges that were saved and the same 3,584 hidden rows. The exceptions, two
  workbooks with totals rows and one with a pivot table, change in the same way when LibreOffice
  converts their sources.
- **Moved references in LibreOffice.** It recalculates 182 workbooks with formulas before and after
  worksheets were renamed and cells cut, leaving out formulas that depend on the place of cells. All
  values are the same in 175. In the others it does not read references to several worksheets in
  quotes (3) or external names once a worksheet is renamed (1), which it does not read in the
  source either when that is renamed by hand, nor a trim operator (1); shows a digit more in a wider
  column (1); or refreshes a pivot table whose source lost a cell to the cut (1).
- **Links and notes.** The XML of the 2,082 workbooks that the last stage saved has a box for each
  note, about 6,650 in all, and every relationship that its links name, about 4,560. LibreOffice
  finds the same notes in the 2,080 that it opens; the sources of the other two crash it. It leaves
  out the text of hidden notes, as it does for the sources, and shows that of the visible ones.
- **Shown text.** `Range.Text` agrees with LibreOffice for 66,522 of 69,945 formatted cells; the rest
  is explained in [Cell text](interfaces/cell_text.md).

## What Still Fails

**Files that do not open (44).** About 30 are damaged on purpose: broken ZIP archives, broken XML, and
entity bombs. The others are single cases, such as a relationship without an ID
or a sheet name longer than 31 characters.

**Edits refused where Excel would edit** (6 files for the inserted row, 9 for the deleted column):

| Insert | Delete | Reason |
|---|---|---|
| 2 | 6 | tables that do not fit their columns, or that are filled from outside |
| 2 | 1 | spilled arrays |
| 1 | 1 | print titles with a relative reference |
| 1 | 1 | comments without shapes |

These fail before anything changes, so no file is damaged. The other refusals, 42 and 50 files, are
pivot tables and arrays that would be cut, and rows that would leave the worksheet, which Excel
refuses, too; two more are the signed workbooks.

**Formulas.** Most of the 71 differences are stale or placeholder values in the files, or come from
Excel in another language. The known real ones are the last digits of `CHISQ` functions. Three cells
hold what Excel 2013 made of text arguments of `MODE`; a newer Excel stored other results for the same
formulas, and those are what OOTD calculates. Of the 142 formulas that are not calculated, most call
functions of a macro, or none that exist.

**Two signed workbooks** open but cannot be saved as they are, because saving would break the
signature. They can be once a program deletes it.

**What the sweep cannot show** is the object model: a program can set values, formulas, and formats,
edit the structure, filter and sort, validate and format by condition, set up pages and windows, and
work with tables, charts, names, links, notes, and threaded comments, and make, read, refresh, and
change pivot tables, whose charts and slicers follow them.

**What the sweep did not see.** Opening its own output hides damage that the codec undoes when it
reads. LibreOffice, recalculating the moved files, showed one such case, which was as old as the
code: `Sheet1!#REF!` was saved as `ANCHORARRAY(Sheet1!)REF!`. The files that 33 of the sources had
passed other stages with contained it, mostly in defined names. That is fixed, and the sweep now
looks for it in the saved XML. In the same way, the count of notes and boxes in the saved XML
showed that boxes with round corners, which Excel for Mac has made, were taken for something else
than notes. The one file with them had passed every stage.

Comparing two ways to the same result found three more, all old. A deletion that put a row in the
place of one with the same cells kept the height and outline of the latter, and a formula in the
place of an equal one could keep the mark of a shared formula that was gone, so that the file no
longer opened. `UsedRange` began at the column of its first cell, even with others to its left.

## Plan

Size is relative: S is one work unit, M a few, L a subsystem, XL several subsystems.

### Phase 1 — Files survive (done, 2026-12)

Open, save, edit, and recalculate what real producers write; retarget everything that names cells;
calculate with arrays, structured references, criteria, and number formats as Excel does; keep a
sweep that measures it.

### Phase 2 — Format cells (done, 2026-12)

The contract is [Changing cell formats](interfaces/cell_formats.md).

| Work | Size | Done when |
|---|---|---|
| Typed style allocation: find or append a `cellXfs` entry, font, fill, border, and number format; keep unknown attributes and extensions | L | a cell's format changes, and every other cell keeps its style |
| Setters: `NumberFormat`, `Font`, `Interior`, `Borders`, alignment, `WrapText`, `Locked` for cells, rows, and columns | M | a sweep stage formats a range, and other readers show it |
| `RowHeight`, `ColumnWidth`, `Hidden`, `MergeCells`, `Merge`, `UnMerge` | M | sizes and merges survive save and later structural edits |
| Inserted rows and columns take the format of the row above or the column to the left | S | as in Excel's `Insert` without `CopyOrigin` |
| `PasteSpecial` and `Copy` between workbooks carry formats | M | styles are remapped into the other stylesheet |

### Phase 3 — Work with content (done, 2026-12)

The contracts are [Tables](interfaces/tables.md),
[Filters and sorting](interfaces/filters_and_sorting.md),
[Special cells](interfaces/special_cells.md),
[Validation and conditional formats](interfaces/cell_rules.md),
[Links and notes](interfaces/links_and_notes.md),
[Windows and page setup](interfaces/windows_and_page_setup.md), and
[Copied worksheets](interfaces/copied_worksheets.md).

| Work | Size |
|---|---|
| Writing into cells of a shared formula: only the written cell leaves it (done) | S |
| Copies onto larger or several destinations and of several areas, `xlPasteColumnWidths` (done) | S |
| `AutoFit` of columns and rows (done) | S |
| `ListObjects`: read, add, resize, and append rows; calculated columns and totals (done) | L |
| `AutoFilter` and `Sort` that hide and order rows (done) | M |
| Cells that a filter shows: `SpecialCells`, and copying or deleting without the hidden rows (done) | S |
| Sorting cells with links and notes (done) | S |
| `Validation`, `FormatConditions`, `DisplayFormat` (done) | L |
| Formulas and rules follow a renamed worksheet and cells that are cut; transposed pastes transpose relative references (done) | M |
| `Comments`, `Hyperlinks` (done) | M |
| Threaded comments as objects (`CommentsThreaded`) (done) | M |
| `PageSetup`, `FreezePanes`, print areas (done) | S |
| Worksheets are copied, moved, and deleted, one or several at once: references follow, become links to the other workbook, or become `#REF!`, and pivot tables take their caches along (done) | L |
| Renaming a sheet updates every reference that only the package holds (done) | S |
| Links and notes come along with cells that are cut or copied (done) | S |
| Sparklines come along with cells that are cut or copied (done) | S |

### Phase 4 — The other files (done, 2026-12)

| Work | Size | Files it opens |
|---|---|---|
| Agile and standard decryption with a password, and encryption again when saving (done) | M | protected business files |
| `.xlsb` reading into the same model (done) | L | 76 files next to the corpus |
| Pivot tables of `.xlsb` files (done; slicers and data of multidimensional servers are left out) | M | 3 files next to the corpus |
| `.xls` (BIFF8) reading: everything but the rows below (done) | XL | 738 files next to the corpus |
| Results that Excel stored in `.xls` test workbooks and OOTD did not get (done) | M | about 20 files next to the corpus |
| Text written with `Range.Value` is read as Excel reads it: formulas, numbers, dates, logicals (done) | M | macros of any workbook |
| Pictures, shapes, controls, and embedded objects of `.xls` files (done) | L | 84 files next to the corpus |
| Charts and chart sheets of `.xls` files (done) | L | 40 files next to the corpus |
| Pivot tables of `.xls` files (done; data of databases and filters are left out) | L | 19 files next to the corpus |
| Explicit signature removal, so that a signed workbook can be saved (done) | S | 2 files in the corpus |

### Phase 5 — Pivot tables (done, 2026-12)

| Work | Size | Files it helps |
|---|---|---|
| Read pivot tables and caches, and calculate what the tables show (done) | L | 128 files in the corpus, 354,827 of 355,395 values as stored |
| `PivotTables`, `PivotFields`, `PivotItems`, and `PivotCaches` to read, and `GETPIVOTDATA` (done) | M | the same files |
| Refresh from ranges, tables, and names, with styles, merged labels, and rules (done) | L | 130 of 176 caches; the others have their data elsewhere |
| Change fields, filters, sorting, the layout, and options (done) | L | 145 files with pivot tables, `.xlsb` and `.xls` included |
| Make new pivot tables, give them other data, and remove them (done) | M | programs that build reports; 1,034 files with lists |
| PivotCharts that follow their table (done) | M | 6 files with PivotCharts; the series that can be made anew are as Excel stored them |
| Slicers that follow their pivot table, and `SlicerCaches` (done) | M | none of the corpus files has slicers of pivot tables, so only made-up workbooks prove it |

[Pivot tables](interfaces/pivot_tables.md) tells what is done. A pivot table that OOTD cannot change
is preserved, and Excel refreshes it on open when asked to.

### Phase 6 — Size and speed (done, 2026-12)

Made-up workbooks of 16 columns, of which four hold formulas, in a release build on a
machine with four cores; memory is the peak of the whole process:

| Step | 100,000 rows, 11 MB file | 1,000,000 rows, 110 MB file |
|---|---|---|
| Open | 1.8 s, 369 MB | 20 s, 3.6 GB |
| Calculate all formulas | 1.9 s | 21 s, 3.0 GB |
| Write a cell and calculate | 0.3 s | 3.7 s |
| Insert a row at the top | 2.0 s, 830 MB | 20 s, 8.2 GB |
| Save after one written cell | 1.7 s, 318 MB | 21 s, 3.0 GB |

- Cells are kept in blocks that copies of a workbook share, so that an edit and its way back cost
  no copy of the worksheet.
- `Calculate` only calculates the formulas that a change concerns
  ([calculation order](interfaces/calculation_order.md#what-is-calculated-again)). What remains of
  the time after one written cell is the calculation of 100 formulas that read whole columns.
- A worksheet's XML may have up to 1 GiB, and a program can set less.

A structural edit still visits every cell that moves, and a save compresses with one core. Neither
is worth more work before a real workload needs it.

### Alongside every phase — evidence

- **Excel itself.** The runner for desktop Excel exists and needs a Windows machine with Excel.
  Until then, results are compared with stored values and other readers. Highest value first: do
  saved files open without repair, does the rest of a merge stay when its first cell is deleted, and
  what do number formats show where [no source tells](interfaces/cell_text.md#languages).
- **Business files.** Run the sweep over a private set of ordinary workbooks and keep only the
  counts and synthetic reproductions. This tells whether the order above is right.
- **Regression.** Run the sweep before a release and compare with the last run: no file may become
  worse without a reason.

### Long tail (done, 2026-12)

| Work | What it changed |
|---|---|
| Deleting the first row or column of a merge leaves the rest merged | 43 files |
| Strict workbooks are edited in their Transitional form and saved back as Strict | 23 files: drawings, renames, and copies |
| 3D references and names with relative references in structural edits | 6 files |
| Filters and orders by color and icon | 1 file of the corpus, 8 test files of LibreOffice |
| Cells of linked worksheets that do not exist are `#REF!`; ranges can be cut with a union | 2 files |
| `GROUPBY`, `PIVOTBY`, and `MODE.MULT` return whole tables | programs that use them |
| Names of months and days, eras, and numerals of other languages in number formats | about 15 files; [what no source shows](interfaces/cell_text.md#languages) stays as it was |

### Phase 7 — What macros use (in progress)

The files of the corpus hold 140 VBA modules with 21,573 lines, which show what programs ask Excel
for. Of the 365 names after a dot in them, the runtime did not know 182 when this phase began. Most
of those are user forms, controls, and classes of the programs themselves. The rest, and members next
to them that work on the content of a workbook, make this phase:

| Work | Size | Evidence |
|---|---|---|
| Cells copied to another workbook refer to the one they come from; tables, arrays, and data tables are copied and cut whole (done) | L | 43 files of the corpus that a copy to a new workbook was refused for |
| `Range.AutoFill` and `DataSeries` | M | 3 modules, and every recorded macro that drags the fill handle |
| Outlines, tab colors, page breaks | M | 33 worksheets of the corpus have page breaks |
| Named cell styles: `Range.Style`, `Workbook.Styles` | M | most files that Excel saved have some |
| `LinkSources`, `ChangeLink`, `BreakLink`, `RemoveDuplicates`, `TextToColumns`, precedents and dependents | M | 3 modules |
| `Shapes` and the values of form controls | L | 16 modules |

### What is left

What is known to be missing beyond phase 7, in the order that ordinary files are likely to need it:

1. Desktop Excel as the judge: open what OOTD saves, and compare what both calculate and show. This
   needs a Windows machine, and comes before everything else.
2. A sweep over ordinary business files, whose owner has to run it.
3. New slicers and timelines, and their copies; refreshing a pivot table that has a timeline.
4. Calculated fields, manual groups, and other places for pivot tables that exist.
5. Themes as objects.
6. Structural edits through spilled arrays and through tables that are filled from outside.

## Decision Rules

- Level 1 comes first: a change that risks losing file content is refused, not approximated.
- An item moves up when a real file or program needs it, not because the API list has it.
- A refusal that Excel makes too is not a gap.
