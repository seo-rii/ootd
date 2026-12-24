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
  locale: `1/1/2024`, `01/01/2024`, or `2024-01-01`, which is `2024/01/01` in Japanese and
  `2024/1/1` in Chinese. `NumberFormat` names both as en-US Excel does.
- A number that is no date in the calendar shows `########` under a date format.
- A format that cannot be read shows the value as `General` does.
- `Text` and `NumberFormat` of several cells that differ are `Null`.

## Languages

A format shows names and numerals in the language that it names, and otherwise in that of the Excel
that the runtime stands for, `RuntimeLocale.language`: English, Korean, Japanese, or simplified or
traditional Chinese.

- `[$-411]`, `[$-ja-JP]`, and the language after a currency (`[$¥-411]`) hold for their section. The
  two bytes before the language number are the numerals and the calendar: `[$-27000412]`.
- `mmmm` and `dddd` show the names of the tag's language, and English ones without a tag, in every
  one of the five languages. Names are known for these languages, German, French, Spanish, Italian,
  Portuguese, Dutch, Swedish, and Danish. The short forms `mmm` and `ddd`, and `AM/PM`, are known for
  fewer: Windows and Unicode name some of them differently.
- `aaa` and `aaaa` show the day in the language of an East Asian tag, or else of the runtime.
- `ggge` counts years from the eras of Japan or from the Republic of China in those two languages. In
  others `g` shows nothing, `e` is `yyyy`, and `ee` is `yy`. The first year is `1`, and `元` under
  `[$-ja-JP-x-gannen]`.
- `[DBNum1]` to `[DBNum4]` spell `General` numbers out (`一十二萬三千`) and replace the digits of
  placeholders (`一二三,四五六`). They do nothing in languages without such numerals. A date shows
  its year digit by digit and spells the other numbers: `二○一九年 十二月`.
- `[$-F800]` and `[$-F400]` are the long date and the time of the system, whatever stands after them:
  `Monday, January 21, 2019` and `1:45:00 PM` in the en-US locale. Other locales show the code that
  stands after them.
- The formats 27–36 and 50–58 are the dates and times that ISO/IEC 29500-1, 18.8.30 lists for the
  runtime's language. In English, `NumberFormat` calls them General, and they show digits.

What no source shows is not guessed. `TEXT` then keeps its stored value, and the calculation report
lists the cell. `Range.Text` shows English names, Western digits, and the Gregorian calendar. This
holds for short names that differ between sources, zeros inside Chinese and formal Korean numbers,
numbers from a trillion on, `mm` and `dd` below ten in numerals, calendars other than the Gregorian,
Japanese, Taiwanese, and Buddhist ones, and `aaa` in English.

The samples in `calc/format_language_tests.rs` come from an article that prints what Excel 2016 shows
in Japanese, Chinese, English, and German (`atmarkit.itmedia.co.jp`), one on Korean dates
(`oppadu.com`), the standard, and LibreOffice's tests for Korean numerals. Names of the other
languages are those of LibreOffice's locale data.

## Remaining Boundaries

- The text is that of a column wide enough for it. `###` in a narrow column, and `General` numbers
  shortened to the width of the column, need font metrics.
- Colors in a format are read and ignored; there is no `DisplayFormat`, and conditional formats
  that change the number format are not applied.
- Codes in the language of a European Excel (`TT.MM.JJJJ`) are not read. Files hold them only in the
  text of `TEXT`.
- A `t="d"` cell shows the date text of the file.

Regressions: `crates/excel-runtime/src/tests/cell_formats.rs` and the unit tests of
`calc/number_format.rs`. LibreOffice 24.2 can export cells as shown. In the 302 corpus workbooks
that use number formats, 66,522 of 69,945 cells with a number format show the same text there. The
rest are cells that LibreOffice changes itself (pivot tables it draws, formulas it recalculates),
logicals under a number format, which Excel shows as `TRUE`, dates in January and February 1900,
seconds it truncates, and the boundaries above.
