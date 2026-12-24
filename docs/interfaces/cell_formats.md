# Changing Cell Formats

How a program changes what cells look like, and what a save writes for it. What a number format
shows is the contract of [Cell text and number formats](cell_text.md). Formats that depend on a
condition, and `Range.DisplayFormat`, are in [Validation and conditional formats](cell_rules.md).
The number formats that cells get when text is written to them are in
[Text written into cells](entered_text.md).

## Members

| Object | Reads and writes |
|---|---|
| `Range` | `NumberFormat`, `NumberFormatLocal`, `HorizontalAlignment`, `VerticalAlignment`, `WrapText`, `ShrinkToFit`, `IndentLevel`, `Orientation`, `ReadingOrder`, `Locked`, `FormulaHidden`, `RowHeight`, `ColumnWidth`, `Hidden`, `MergeCells`; `MergeArea` and `PrefixCharacter` read; `Merge`, `UnMerge`, and `AutoFit` |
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
  orientation changes, or a cell with wrapped or turned text gets another value, so that the reader
  fits them again. `RowHeight` of a row without a stored height is what `AutoFit` would give it.

### `Range.AutoFit`

A range of whole rows or whole columns is fitted, as are `Range.Rows` and `Range.Columns` to the
cells of the range alone. Any other range is refused, as in Excel.

**Columns** get the width of their widest text as it is shown, plus the space beside it.

- The button of a filter or a table header takes room of its own. Text over several columns does not
  count; text that is turned counts with the width that it then has.
- Wrapped text keeps its lines: a column gets as narrow as its widest line, but not wider.
- A column without anything in it keeps its width. A hidden column with text is shown again, and
  text in hidden rows counts.
- The file says that the width was fitted (`bestFit`), as with Excel, until a width is chosen.

**Rows** get the height of their largest font, empty cells included, or of the lines of their wrapped
text.

- Text over several cells counts as one line, and text over several rows not at all.
- A row with a format of its own can be lower than the others. Small cells alone do not make it so.
- A fitted row stores no height, so that whoever opens the file fits it. It stores one where only a
  part of its cells was asked for, where it is lower than the others, or where the worksheet states
  a height for all rows.
- Rows that a filter hides stay hidden. Other hidden rows are shown again.

**Sizes are close to those of Excel, not the same.** Excel measures text with the fonts and the screen
of its machine, and no font is read here. Built in are the widths of the characters of Calibri, Arial,
and Times New Roman; other fonts are taken for one of them, made wider or narrower, and East Asian
characters for squares. Calibri 11 and Arial 10 agree to the pixel for most short text. How close real
files come is in the [compatibility plan](../real_world_compatibility_plan.md#measured-state).

Not counted: fonts of single characters, the buttons of pivot tables, bold headers that only a table
style gives, and thick borders. After a column changes its width, a row without a stored height
follows at once, where Excel waits until something else fits it.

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
- **Formulas** that leave their workbook [refer to it through a
  link](copied_worksheets.md#cells-that-go-to-another-workbook). A table whose cells all come along
  [is a table](tables.md#copies-and-cuts) at the destination.
- **Validation and conditional formats** come along as
  [their contract](cell_rules.md#both-kinds) says.
- **`PasteSpecial`** carries what its type names: `xlPasteFormats` the format alone,
  `xlPasteAllExceptBorders` everything else, the two number-format types the number format alone,
  and `xlPasteValues` and `xlPasteFormulas` no format. Merges come with every type that carries a
  format. `SkipBlanks` leaves the destination of a blank cell as it is.
- **`FillDown`, `FillRight`, `FillUp`, `FillLeft`** carry the format of blank cells too.
- **Rows that a filter hides** are [left out](special_cells.md#copies-fills-and-deletions-under-a-filter)
  of copies and fills, but not of cuts.
- A copy is written whole or not at all, and a cut changes both workbooks or neither.

**How much is pasted.** Rows and columns are looked at on their own. A destination of one row, or
one column, gets as many as the source has. One that is a multiple of the source is filled with
repetitions of it, formats, merges, rules, links, and notes included. Where a destination fits in
neither way, the source is pasted once from the first cell on. What is cut goes to one cell or to a
range of its own size.

- **Several areas** are copied together when they make one rectangle once the rows and columns
  between them are left out, as `A1:B1,A4:B4` do. They arrive without gaps, from the top and from
  the left. Others are refused, as in Excel.
- **Several destinations** each get the one area that is copied: all of them, or none.
- **Pasting again.** What was copied stays ready for further calls of `PasteSpecial` and `Paste`
  until `CutCopyMode` is set to `False` or something is edited. What was cut is pasted once.
- **`xlPasteColumnWidths`** gives the columns of the destination the widths of those that are
  copied, and nothing else. Between workbooks whose default fonts differ, the characters stay the
  same. A hidden column has no width, and so hides its counterpart.

Not documented by Microsoft, and so assumptions: that a destination of another size gets the source
once, that formulas of several areas stay formulas, and what hidden columns do to
`xlPasteColumnWidths`. `Transpose` of widths is refused.

## Remaining Boundaries

- Column widths count in digits of the default font, whose width is
  [taken from built-in tables](#rangeautofit).
- `Range.Style` and the named cell styles, `BorderAround`, gradients, `Font.ThemeFont`, and
  `Range.Width`, `Height`, `Left`, and `Top` are not implemented. Fonts of single characters are
  preserved and not changed.
- Protected and ignored ranges do not come along with cells that are copied or cut, as
  [links and notes](links_and_notes.md#where-they-go) and
  [sparklines](sparklines.md#where-they-go) do. One copy looks at 2,097,152 cells at most, those of
  whole rows and columns that store nothing aside.
- Protected worksheets do not refuse a change of format.

Regressions: `crates/excel-runtime/src/tests/cell_format_changes.rs`,
`crates/excel-runtime/src/tests/repeated_copies.rs`,
`crates/excel-runtime/src/tests/auto_fit.rs`, and
`crates/excel-xlsx/src/styles/editor/tests.rs`. How real files fare is in the
[compatibility plan](../real_world_compatibility_plan.md#measured-state).
