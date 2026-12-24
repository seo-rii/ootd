# Copied Worksheets

What `Worksheet.Copy`, `Chart.Copy`, the `Copy` of `Sheets`, `Worksheets`, and `Charts`, and a
`Move` to another workbook make, and what refers to it. The members and their arguments are those of
Excel. What a deleted worksheet leaves behind is in
[defined_name_evaluation.md](defined_name_evaluation.md#renamed-worksheets-and-cells-that-are-cut).

## A Copy Is All Of The Worksheet

The copy has the parts of the worksheet under names of their own: tables, drawings with charts,
shapes, and pictures, notes and threaded comments, controls, printer settings, and everything that
those refer to in turn, whether this program understands it or not. The worksheet part is the source
with its unsaved changes, so views, page setup, rules, sparklines, and unknown extensions come along.

- Equal pictures are shared and not copied again.
- Threaded comments get new identifiers, for Excel takes two with the same one for a damaged file.
- The code name stays with the source, because macros know the worksheet by it. A copy has none, and
  Excel gives it one.
- Cells that an XML map fills (`tableSingleCells`), and the map of a table's columns, stay with the
  source.
- Links from a drawing to a place (`#Data!A1`) stay what they are, like the places of
  `Worksheet.Hyperlinks`.

## Several Sheets At Once

`Sheets`, `Worksheets`, and `Charts` take an array of names and numbers and give a group:
`Sheets(Array("Plan", "Data"))`. It has the members of the whole collection: `Count`, `Item`, `Visible`,
`Copy`, `Move`, `Delete`, `Select`, and `FillAcrossSheets`.

- `Item` counts in the order of the array. Copies and moves keep the order of the workbook.
- All of it happens, or nothing: a group with every visible sheet is neither deleted nor hidden.
- A name that is not there refuses the group, and a group ends when one of its sheets is deleted.
- `FillAcrossSheets` copies cells of one of the worksheets to the same place on the others, with
  everything that `Range.Copy` takes along, or as contents or formats alone.

## Names

A copy is called like its source if that name is free, and `Data (2)`, `Data (3)`, … otherwise. The
number of a source that is itself a copy does not pile up. Long names are cut to 31 characters.

Defined names go by who has them:

| Name | In the copy |
|---|---|
| Of the worksheet, print area and titles included | the copy has it too, and it refers to the copy |
| Of the workbook, referring to the worksheet or to a table on it | the copy gets its own, which refers to the copy and goes first in its formulas |
| Of the workbook, about something else | the same one |

A copied table gets a number above all others, and its name with that number: `Sales` becomes
`Sales5`, or `TAB_12` where `TAB12` would be a cell.

## References

What is on the copy, and what the names it got say, refers to the copy where the source referred to
itself: `Data!A1` on `Data` becomes `'Data (2)'!A1`, `Sales[Total]` becomes `Sales5[Total]`. That
goes for cells, rules, tables, charts, and the references that only the package holds (controls,
linked shapes, sparklines). Everything else stays:

- Worksheets that are copied together refer to each other's copies.
- References to other worksheets are as before, and so are 3D references, which take in the copy when
  it lies between their ends.
- Nothing that is not on the copy refers to it.

## Another Workbook

Cells and rules are written in the formats of the other workbook, whose styles get what they lack,
and their texts go to its shared strings. The people whom threaded comments name are added to those
of the other workbook. Custom views stay with the source. The theme and the styles of tables do not
come along.

Without a place, `Copy` and `Move` make a new workbook that has the styles, the theme, the date
system, and the iteration settings of the source, and nothing but the copies. The first of them is
visible there even if its source is hidden.

### What The Copies Leave Behind

What a copy says about worksheets that stay in the source refers to the source through a link, as in
Excel: `Data!A1` becomes `[1]Data!A1`.

| In the source | In the copy |
|---|---|
| a cell or a name of another worksheet, `Data!A1`, `Data!Rate` | the same in the source, `[1]Data!A1`, `[1]Data!Rate` |
| a 3D reference to worksheets that are not all copied | the same in the source |
| a table that is not copied, `Sales[Total]` | the same in the source, `[1]!Sales[Total]` |
| a name of the workbook | a name of the other workbook with the same meaning, unless that has one with this name, which then counts |
| `[2]Data!A1` in a third workbook | the same, with the number that this one has in the other workbook |
| `[2]Data!A1` in the other workbook itself | its own `Data!A1`, or `#REF!` if it has no such worksheet |
| a macro of the source that a shape runs, `[0]!Report` | the same in the source, `[1]!Report` |

The other workbook has one link for each file. A link that exists is used again and learns the values
that are new; one that nothing would use is not made. A link remembers the values of the cells that
the formulas, rules, names, charts, sparklines, and controls of the copies read, as they were when
the copy was made, so that the copies calculate without the source. It does not know what only a
calculation finds, such as the cell of an `OFFSET` or an `INDIRECT`.

A link names the file by its name alone when both workbooks are in the same folder, and by its whole
path otherwise. A workbook that was never saved has only its name.

### What A Move Leaves Behind

The source keeps its results: what it said about a worksheet that moved refers to where that is now,
under the name it has there, through a link to the other workbook. That goes for names and tables
as well. Only a 3D reference loses the worksheet from between its ends. A source without other
worksheets is closed.

### Cells That Go To Another Workbook

What `Range.Copy`, `Range.Cut`, and `PasteSpecial` take to another workbook refers to the source in
the same way, in formulas, validations, and conditional formats:

- **Copies.** A relative or absolute reference to the worksheet of the cells themselves (`=A1`) stays
  one, and reads the cells there. One that names a worksheet, a table, or a name of the source
  becomes a link: `=Data!A1` arrives as `=[1]Data!A1`, and `=SUM(Sales[Total])` as
  `=SUM([1]!Sales[Total])`. A name of the workbook comes along by the rules of the table above, and
  one that belongs to the worksheet of the cells becomes `[1]Data!Rate`.
- **Cuts.** Formulas that go refer to what stays, and formulas that stay refer to what went, each
  through a link to the other workbook. `#REF!` stands for cells that were pasted over.
- A formula like `=[@Price]*2` that leaves its table gets the name of the table.
- A conditional format that refers to another worksheet or workbook is kept among the extensions of
  its worksheet with its look, for the ordinary form cannot say so.
- No link is made when nothing would use it, or when the paste is refused.

Tables whose cells all go along are [tables there](tables.md#copies-and-cuts). Pivot tables, input
cells of data tables, and cells with sparklines cannot be cut to another workbook, and copies leave
sparklines out. Copies within a workbook leave the names of a worksheet as they were written.

## Pivot Tables

A pivot table shows what its cache holds. The cache belongs to the workbook, several pivot tables can
have it in common, and it knows where its data came from. Nothing here refreshes a cache: the pivot
table and its cells come along as they are.

| Operation | The cache | Its source |
|---|---|---|
| Copy in the same workbook | is that of the copied pivot table | stays, even if the copy has the same data on it |
| Copy or move to another workbook | goes along once for all worksheets of the operation, with a number that is new there | see below |
| Move or delete the last worksheet that shows it | leaves the workbook with its records | |
| Move or delete another worksheet | stays | see below |

Each source is a range of a worksheet, a table, or a name of the workbook:

- When it went to the other workbook too, by the same operation, the cache there refers to it under
  its new name.
- When it stayed, the cache in the other workbook refers to the file of the source through a
  relationship of its own, `<worksheetSource ref="A1:B9" sheet="Data" r:id="rId2"/>`, as Excel
  writes sources in other files.
- When only the source moved, the same goes for the cache that it leaves behind.
- When it was deleted, the cache keeps its name. Excel leaves files like that, and says so when the
  pivot table is refreshed.
- A source that was in another file before is still there, wherever the workbook with the cache is.

A pivot chart names its pivot table by the worksheet, `[Book]Sheet!PivotTable1`, and that name
follows renames and copies. A pivot chart whose pivot table is not in its workbook any more becomes an
ordinary chart of the same cells.

The formats of numbers and differential formats that a pivot table names are translated into those of
the other workbook.

## Relationships That Lead Nowhere

Excel writes the target `NULL` for a picture that it does not have, in themes as well as in drawings.
Such a relationship stays as it is in copies, and does not keep a workbook from being saved. A
worksheet whose drawing names another part that is missing is refused.

## Refusals

- copies of a worksheet with slicers or timelines; and moving out or deleting a worksheet with one, or
  with a table or pivot table while the workbook has any, for a slicer may be about it;
- pivot tables of a database or another connection that would go to another workbook, for the
  connection would have to come along;
- a worksheet that refers to parts that are not in its package.

## Limits

- The styles of pivot tables, like those of tables, do not go to another workbook when it exists
  already.
- `Range.Formula` shows a link by its number, `[1]Data!A1`, and not by the name of the file.
- There are no `LinkSources`, `ChangeLink`, `UpdateLink`, or `BreakLink`. A link keeps the file that
  it was made for when that is saved under another name later, and a link by name alone is right only
  as long as both files stay together.

A refused or failed copy leaves both workbooks, all objects, and the selection as they were
([workbook_state_save_validation.md](workbook_state_save_validation.md)).

## Where This Comes From

Groups are as Microsoft documents them
([several sheets](https://learn.microsoft.com/en-us/office/vba/excel/concepts/workbooks-and-worksheets/refer-to-more-than-one-sheet),
[`FillAcrossSheets`](https://learn.microsoft.com/en-us/office/vba/api/excel.sheets.fillacrosssheets)),
and copies come in the order of the workbook as
[people observe](https://www.mrexcel.com/board/threads/copy-multiple-sheets-to-new-workbook-using-dynamic-array.1234507/).
Numbered names of worksheets and tables, and the names that a copy gets for itself, are as people
describe them for Excel:
[names that propagate](https://chandoo.org/forum/threads/why-do-named-ranges-propagate-when-i-copy-a-sheet-solved.10892/post-63697),
[table names](https://www.mrexcel.com/board/threads/is-there-any-way-to-make-table-names-local.1219379/page-2),
[digits after table names](https://mrexcel.com/board/threads/processing-four-data-tables-in-a-worksheet-excel-adds-digits-to-the-end-of-the-name-how-do-i-stop-that.1240551).
That a copied pivot table keeps its source and shares its cache is as people describe it too:
[the source remains fixed](https://techcommunity.microsoft.com/discussions/excelgeneral/pivot-table-data-source-remains-fixed-when-copying-sheets/2072932),
[changing the copy changes the original](https://learn.microsoft.com/en-us/answers/questions/4777752/pivot-table-changing-copy-changes-original).
How sources in other files and sources that are gone are written follows files of the corpus.

These follow no documentation or observation:

- that the number of a table's copy is the one that it has in the file;
- that a name which an array has twice counts once;
- which of two worksheets that are copied together goes first when both need the same name;
- that a hidden worksheet becomes visible in a new workbook;
- that a cache which goes to another workbook with its source refers to the source there, and not to
  the workbook that both came from;
- that a pivot chart without its pivot table is an ordinary chart.

That references to worksheets left behind become links, and what `[1]Data!Rate`, `[1]!Total`, and
`[1]!Sales[Total]` mean, is what Excel does
([copying a sheet to another workbook](https://learn.microsoft.com/en-us/answers/questions/5386641/how-to-copy-a-sheet-from-one-workbook-to-another-w),
[workbook links](https://support.microsoft.com/en-au/excel/create-workbook-links)). How links are
written follows the 25 workbooks of the corpus that have some. Formulas of cells become links too, as
people report for [references](https://techcommunity.microsoft.com/discussions/excelgeneral/copying-formulas-between-spreadsheets-without-referencing-the-original-spreadshe/1490110)
and for [tables](https://techcommunity.microsoft.com/discussions/excelgeneral/pasting-structured-references-results-in-link-instead-of-normal-formula/3721216).
No page says that names come along with cells, or what a name of the worksheet becomes; both follow
what copies of worksheets do.

Regressions: `crates/excel-runtime/src/tests/sheet_copies.rs`, with `linked_books.rs`,
`linked_cells.rs`, `pivot_sheets.rs`, and `sheet_groups.rs` beside it, and
the tests in `crates/excel-model/src/sheet_copies.rs`, `crates/office-common/src/links.rs`, and
`crates/excel-xlsx/src/{sheet_translation,book_links}.rs`. How real
files fare is in the [compatibility plan](../real_world_compatibility_plan.md#measured-state).
