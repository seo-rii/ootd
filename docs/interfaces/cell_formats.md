# Changing Cell Formats

How a program changes what cells look like, and what a save writes for it. What a number format
shows is the contract of [Cell text and number formats](cell_text.md). Formats that depend on a
condition, and `Range.DisplayFormat`, are in [Validation and conditional formats](cell_rules.md).

## Members

| Object | Reads and writes |
|---|---|
| `Range` | `NumberFormat`, `NumberFormatLocal`, `HorizontalAlignment`, `VerticalAlignment`, `WrapText`, `ShrinkToFit`, `IndentLevel`, `Orientation`, `ReadingOrder`, `Locked`, `FormulaHidden`, `RowHeight`, `ColumnWidth`, `Hidden`, `MergeCells`; `MergeArea` reads; `Merge` and `UnMerge` |
| `Range.Font` | `Name`, `Size`, `Bold`, `Italic`, `Underline`, `Strikethrough`, `Superscript`, `Subscript`, `FontStyle`, and the color members |
| `Range.Interior` | `Pattern`, the color members, and those of the pattern: `PatternColor`, `PatternColorIndex`, `PatternThemeColor`, `PatternTintAndShade` |
| `Range.Borders`, `Range.Borders(index)` | `LineStyle`, `Weight`, and the color members, for all lines or those at one `XlBordersIndex` |

The color members are `Color`, `ColorIndex`, `ThemeColor`, and `TintAndShade`. Every area of a range
takes a change. A member reads the value that all cells of the range have, or `Null` when they
differ.

## Which cells store a change

- A cell takes its format from itself, its row, or its column, in that order. A change of a range
  is seen in every cell of it, stored or not.
- Whole columns and rows take a change themselves, so formatting a column does not store a cell for
  each of its rows. Cells store a format only where it differs from what they would show without
  one.
- A change that would have to store more than 2,097,152 cells is refused before anything changes.
- Inserted rows and columns take the format and the size of the row above or the column to the left,
  as they do in Excel without `CopyOrigin`. Inserted cells of a band do too.

## What the stylesheet gains

- A new `cellXfs` entry is derived from the one that the cell has now: attributes, extensions, and
  members with no typed form stay. An entry like one that is already there is not repeated.
- Entries are only added. No existing style number changes its meaning, so cells that were not
  changed keep their bytes and their look.
- A workbook without a stylesheet gets one with Excel's defaults.
- A cell may name a style that the stylesheet lacks. New entries start behind such numbers, so
  these cells keep looking unformatted.
- More than 65,490 cell formats are refused, as in Excel.

## Borders

Two cells share the line between them, and a file may state it in either. Reading takes the first
that states one. Writing states a line inside the range in both cells and a line at its edge in the
range, and removes a competing line from the cell beyond.

## Sizes

- `RowHeight` is in points and rounded to pixels at 96 pixels an inch. `ColumnWidth` is in
  characters of the default font. Height 0 or width 0 hides, and `Hidden` needs whole rows or
  columns.
- Rows whose height was not chosen lose their stored height when their font, wrapping, or
  orientation changes, so that the reader fits them again.

## Merges

- `Merge` keeps the first value of the range and moves it to the first cell; `Merge(True)` merges
  each row by itself. Excel's warning about lost values has no counterpart.
- Cells of tables and arrays cannot be merged, nor can a range that cuts through another merge.
- `UnMerge` takes every merge apart that shares a cell with the range.

## Copies

`Range.Copy`, `Range.Cut`, and `PasteSpecial` bring along what the source cells show, whether it
comes from the cell, its row, or its column.

- **Another workbook.** Styles are looked up or added in the destination's stylesheet. Theme colors
  keep their place in the theme and so follow the destination's theme. Colors of a custom palette
  become plain colors. A cell in the default format takes on the destination's default format, and
  one in the default font its default font, as cells of the Normal style do in Excel.
- **Merges** inside the source come along and replace those at the destination. A destination that
  cuts through a merge is refused.
- **Whole rows and columns** bring their heights, widths, and visibility.
- **A cut** leaves cells in the default format and without merges. What refers to the cells
  [follows them](defined_name_evaluation.md#renamed-worksheets-and-cells-that-are-cut), and a
  transposed paste turns relative references over.
- **Validation and conditional formats** come along as
  [their contract](cell_rules.md#both-kinds) says.
- **`PasteSpecial`** carries what its type names: `xlPasteFormats` the format alone,
  `xlPasteAllExceptBorders` everything else, the two number-format types the number format alone,
  and `xlPasteValues` and `xlPasteFormulas` no format. Merges come with every type that carries a
  format. `SkipBlanks` leaves the destination of a blank cell as it is.
- **`FillDown`, `FillRight`, `FillUp`, `FillLeft`** carry the format of blank cells too.
- A copy is written whole or not at all, and a cut changes both workbooks or neither.

## Remaining Boundaries

- `AutoFit` needs font metrics. Column widths assume the digit width of the fonts Excel starts
  workbooks with, and that of Calibri for all others.
- `Range.Style` and the named cell styles, `BorderAround`, gradients, `Font.ThemeFont`, and
  `Range.Width`, `Height`, `Left`, and `Top` are not implemented. Fonts of single characters are
  preserved and not changed.
- Sparklines and protected or ignored ranges do not come along with cells that are copied or cut, as
  [links and notes](links_and_notes.md#where-they-go) do, and `xlPasteColumnWidths` is refused. The
  destination of a copy is one cell or as large as the source; a larger one is not filled with
  repetitions.
- Protected worksheets do not refuse a change of format.

Regressions: `crates/excel-runtime/src/tests/cell_format_changes.rs` and
`crates/excel-xlsx/src/styles/editor/tests.rs`. How real files fare is in the
[compatibility plan](../real_world_compatibility_plan.md#measured-state).
