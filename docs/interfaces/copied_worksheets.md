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

Cells and rules are written in the formats of the other workbook, whose styles get what they lack, and
their texts go to its shared strings. Custom views of the source stay there. The theme and the styles
of tables do not come along.

## Refusals

- workbooks with pivot tables, slicers, or timelines, whose caches a copy would have to share;
- Strict workbooks, whose list of worksheets cannot be changed yet;
- a worksheet that refers to parts that are not in its package.

A refused or failed copy leaves both workbooks, all objects, and the selection as they were
([workbook_state_save_validation.md](workbook_state_save_validation.md)).

## Where This Comes From

Numbered names of worksheets and tables, and the names that a copy gets for itself, are as people
describe them for Excel:
[names that propagate](https://chandoo.org/forum/threads/why-do-named-ranges-propagate-when-i-copy-a-sheet-solved.10892/post-63697),
[table names](https://www.mrexcel.com/board/threads/is-there-any-way-to-make-table-names-local.1219379/page-2),
[digits after table names](https://mrexcel.com/board/threads/processing-four-data-tables-in-a-worksheet-excel-adds-digits-to-the-end-of-the-name-how-do-i-stop-that.1240551).
These follow no documentation or observation:

- that the number of a table's copy is the one that it has in the file;
- which of two worksheets that are copied together goes first when both need the same name.

Regressions: `crates/excel-runtime/src/tests/sheet_copies.rs`, and the tests beside
`crates/excel-model/src/sheet_copies.rs` and `crates/excel-xlsx/src/sheet_translation.rs`. How real
files fare is in the [compatibility plan](../real_world_compatibility_plan.md#measured-state).
