# Array Formulas

What `Range` says about array formulas and what happens to them when their cells are changed,
copied, moved, filled, or sorted. How files hold them is in
[worksheet_formula_groups.md](worksheet_formula_groups.md) and
[dynamic_array_metadata.md](dynamic_array_metadata.md).

There are three kinds of cells that one formula fills:

| Kind | Entered as | Its cells |
|---|---|---|
| A `Ctrl+Shift+Enter` array, `{=…}` | `Range.FormulaArray` | are one thing of a fixed size, also when it is one cell |
| A dynamic array | `Range.Formula2` | the first has the formula, the others show its results |
| A data table | not here | are one thing of a fixed size |

## Members

| Member | |
|---|---|
| `FormulaArray` | enters one formula for all cells of the range, in the A1 or the R1C1 style and with at most 255 characters. Reading gives the formula, or null when the cells are not of one array |
| `HasArray` | whether all cells are of `{=…}` arrays, or null when only some are |
| `CurrentArray` | all cells of the array that the first cell belongs to |
| `HasSpill` | whether all cells are of a formula that spills, or null when only some are |
| `SpillParent` | the cell with the formula, for each cell that it spills to |
| `SpillingToRange` | all cells that the formula of a cell spills to |

- `Formula`, `FormulaR1C1`, and `HasFormula` of every cell of an `{=…}` array are those of its first
  cell, as the formula bar of Excel has it. The cells beside a dynamic array formula have values.
- Merged cells cannot get an array formula, and a table none over several cells.
- `FormulaArray`, `HasArray`, and `CurrentArray` are refused for dynamic arrays, because no source
  says what Excel answers there.
- `FormulaArray` takes only a formula. Values are entered with `Value`.

## Changes

- **`{=…}` arrays and data tables change as a whole.** Values, formulas, `Clear`, and
  `ClearContents` are refused for a part of one, and take the place of the whole when the range has
  all of its cells: `ActiveCell.CurrentArray.ClearContents`.
- **A dynamic array goes with its first cell.** Its other cells are emptied then, also outside the
  range. `Range.Value = Range.Value` over all of them leaves the values. Excel lets a value be
  written into one of the other cells alone, and the formula shows `#SPILL!`; that is refused.
- `Replace` changes the text of an array formula of one cell, and it stays one.
- `Insert` and `Delete` move a whole array or take all of it away.
- Formats can be changed and pasted cell by cell.

## Copies

| What is copied | The copy |
|---|---|
| All cells of an `{=…}` array | is an array of its own, whose references move as in other formulas. One of a single cell goes to every cell of a larger destination |
| Some cells of one, or a transposed one over several cells | is refused. `xlPasteValues` and `xlPasteFormats` are not |
| The first cell of a dynamic array | has the formula, which spills again |
| Other cells of one, without the first | has the values |
| Results of a data table | has the values |

- With all cells of a dynamic array come its results. With only some of them the formula fills all of
  them at the next calculation, and the cells that wait for it are empty.
- Cells that are in the way of a copied formula stay, and it shows `#SPILL!` until they are gone.
- Fills are copies too: `FillDown` from an `{=…}` formula gives each cell an `{=…}` formula of its own.
- `Cut` moves whole arrays. A formula that is cut without all of its results takes them away and
  spills again where it is pasted. Cutting a part of an `{=…}` array, results without their formula, or a
  data table is refused.
- `Sort` moves array formulas of single cells with their rows. Arrays over several cells, spills, and
  data tables are not sorted.

## Evidence

- An array changes, moves, and goes as a whole, and each of its cells shows the same formula:
  [Guidelines and examples of array formulas](https://support.microsoft.com/en-us/office/guidelines-and-examples-of-array-formulas-7d94a64e-3ff3-4686-9372-ecfd5caa57c7).
- The members and the 255 characters: the pages of
  [`FormulaArray`](https://learn.microsoft.com/en-us/office/vba/api/excel.range.formulaarray),
  [`HasArray`](https://learn.microsoft.com/en-us/office/vba/api/excel.range.hasarray),
  [`CurrentArray`](https://learn.microsoft.com/en-us/office/vba/api/excel.range.currentarray),
  [`HasSpill`](https://learn.microsoft.com/en-us/office/vba/api/excel.range.hasspill), and
  [`SpillParent`](https://learn.microsoft.com/en-us/office/vba/api/excel.range.spillparent), and
  [Working with Range.FormulaArray in VBA](https://colinlegg.wordpress.com/2012/05/23/working-with-range-formulaarray-in-vba/),
  which also has the merged cells and the filled formulas.
- A data table is copied as values:
  [Copy one variable data table within same sheet](https://learn.microsoft.com/en-ca/answers/questions/5435872/copy-one-variable-data-table-within-same-sheet-wit).
- That copied results of a dynamic array are values, and that its copied first cell spills again, has
  no source of its own. It follows from the formula being in one cell. Nothing here was compared with
  desktop Excel.

The regressions are in `crates/excel-runtime/src/tests/array_formulas.rs` and
`crates/excel-model/src/arrays.rs`.
