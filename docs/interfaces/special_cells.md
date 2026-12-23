# Special Cells, and Rows That a Filter Hides

How a program finds cells by what they hold, deletes several ranges at once, and leaves alone the
rows that a [filter](filters_and_sorting.md) hides.

## `Range.SpecialCells(Type, Value)`

| `Type` | Finds |
|---|---|
| `xlCellTypeConstants`, `xlCellTypeFormulas` | cells with content that is, or is not, the result of a formula; `Value` limits them to numbers, text, logical values, errors, or a sum of these |
| `xlCellTypeBlanks` | cells without content, as far as the worksheet is used |
| `xlCellTypeVisible` | cells whose row and column are not hidden, by a filter or by hand |
| `xlCellTypeLastCell` | the last cell of the used range, wherever the range is |
| `xlCellTypeComments` | cells with a note |
| `xlCellTypeAllValidation`, `xlCellTypeAllFormatConditions` | cells with a validation, or a conditional format |
| `xlCellTypeSameValidation`, `xlCellTypeSameFormatConditions` | cells with the same ones as the first cell of the range |

- The result is one range of as many areas as needed, which can be changed, copied, or deleted like
  any other. It is an error when no cell is found.
- One cell stands for the whole used range.
- All cells that an array formula, a spill, or a data table fills count as formulas.

## Copies, fills, and deletions under a filter

- Copying cells leaves out the rows that a filter hides, and the others arrive without gaps. The same
  goes for the rows that `FillDown` and the other fills write to. Rows that were hidden by hand are
  copied and filled, and so is everything when the filter hides all rows of the range.
- Deleting cells or rows leaves the hidden rows where they are, unless the range has no other.
- A cut takes all rows along. Pasting, writing values or formats, and clearing reach hidden rows too.
- In the rows of a filter that is in use, nothing tells a row that was hidden by hand from one that
  the filter hides, neither here nor in the file.

## Deleting several ranges

`Range.Delete` takes several areas, in any order. They are deleted as if one after the other from the
last to the first, so that none moves before its turn, and all of them or none.

- Without `Shift`, cells move up, and to the left only when all areas are whole columns.
- Areas that share a cell are refused, as in Excel. `EntireRow` of blank cells in several columns can
  have such areas.
- Ranges with the same columns go in one step, however many there are, unless an array, a spill, or a
  data table is below the first of them. Of 20,000 rows, every other one goes in seconds.

The members are in `excel-runtime/src/dispatch/special_cells.rs` and `deletions.rs`, and the step for
many ranges is in `excel-model/src/row_deletions.rs`.

## Where sources disagree

Microsoft's own page on [visible cells](https://support.microsoft.com/en-us/office/copy-visible-cells-only-6e3a1f01-2884-4332-b262-8b814412847e)
says that a copy includes hidden and filtered cells. What users of Excel report is that this holds for
rows hidden by hand, and that filtered rows are left out
([example](https://trumpexcel.com/select-visible-cells/)). The contract follows them.

Not documented by Microsoft, and so assumptions:

- that `Range.Delete` in a program leaves filtered rows alone, as the command of the user interface
  does;
- that blanks are looked for in the used range only, and that the rules of the first cell are the ones
  to compare with;
- that a formula without a result counts as a number, and the results of arrays as formulas;
- that hidden rows follow their data when a deletion moves only some columns with a filtered table.

`Range.SpecialCells` of the notes leaves threaded comments out, which have no objects yet.

Regressions: `crates/excel-runtime/src/tests/special_cells.rs`, and the sweep stage `takeShownCells`.
