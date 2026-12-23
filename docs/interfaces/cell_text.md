# Cell Text And Number Formats

`Range.Text` returns what a cell shows: its value under the number format of its style.
`Range.NumberFormat` and `NumberFormatLocal` return the format code. Setting them, and every other
format of a cell, is the contract of [Changing cell formats](cell_formats.md).

## Which format a cell has

1. The style of a stored cell. A stored cell without a style has the default format (`s="0"`), and
   so has an empty `<c r="B5"/>` in a row or column with a style.
2. For a cell that is not stored: the style of its row (`<row s customFormat="1">`), or else of its
   column (`<col style>`).

A value or formula written into a cell that is not stored takes the same row or column style, as it
does in Excel, so typing into a column that is formatted as a date shows a date and saves with that
style. Spilled cells do too. Row and column styles move with inserted and deleted rows and columns.
A style number that is not in the stylesheet formats nothing.

## What a cell shows

- Numbers go through the engine that `TEXT` uses (`calc/number_format.rs`), with the locale's
  separators. `General` shows a number in at most 11 characters: `0.333333333`, `1.23457E+11`.
- Logicals and errors show their names; text goes through the text section of the format.
- Formats 14 and 22 are the system's short date. They follow the date order of the runtime's
  locale: `1/1/2024`, `01/01/2024`, or `2024-01-01`. `NumberFormat` names both as en-US Excel does.
- A number that is no date in the calendar shows `########` under a date format.
- A format that cannot be read shows the value as `General` does.
- `Text` and `NumberFormat` of several cells that differ are `Null`.

## Remaining Boundaries

- The text is that of a column wide enough for it. `###` in a narrow column, and `General` numbers
  shortened to the width of the column, need font metrics.
- Colors in a format are read and ignored; there is no `DisplayFormat`, and conditional formats
  that change the number format are not applied.
- Month and day names are English. `[$-411]ggge` eras, `[DBNum1]` digits, and the digits of
  non-Latin locales show Western digits. The East Asian built-in formats (27–36, 50–58) show
  digits, because the file does not say which language they are in.
- A `t="d"` cell shows the date text of the file.

Regressions: `crates/excel-runtime/src/tests/cell_formats.rs` and the unit tests of
`calc/number_format.rs`. LibreOffice 24.2 can export cells as shown. In the 302 corpus workbooks
that use number formats, 66,522 of 69,945 cells with a number format show the same text there. The
rest are cells that LibreOffice changes itself (pivot tables it draws, formulas it recalculates),
logicals under a number format, which Excel shows as `TRUE`, dates in January and February 1900,
seconds it truncates, and the boundaries above.
