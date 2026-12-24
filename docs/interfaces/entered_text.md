# Text Written into Cells

What cells hold after a program writes to them with `Range.Value`, `Value2`, `Formula`, `Formula2`,
`FormulaR1C1`, `Formula2R1C1`, or the `Local` form of one of these. Excel reads text that a macro
writes as if it was typed, and so does OOTD. Files, formulas, and the Rust functions
`set_range_values`, `set_range_formulas`, and their relatives take values as they are.

## What text becomes

The first row that fits decides. Space around the text does not count, but text that stays text
keeps it.

| Text | The cell holds |
|---|---|
| empty | nothing |
| `'` before anything | the rest as text, and `Range.PrefixCharacter` is `'` |
| anything, in a cell with the number format `@` | the text |
| `=` before anything | a formula |
| anything, in the header of a table | the text |
| `TRUE`, `FALSE` in any case | a logical |
| `#N/A`, `#DIV/0!`, and the other errors | the error |
| a number, a date, or a time | the number, and a number format as below |
| anything else, such as `=` alone, `A1`, or `5 apples` | the text |

A cell without a number format takes the one that Excel gives such an entry. A cell that has one
keeps it.

| Text | Number format |
|---|---|
| `12`, `-1.5`, `+.5`, `007`, `(5)` for -5 | stays General |
| `1,234`, `1,234.5` | `#,##0`, `#,##0.00` |
| `$5`, `-$5.25` | `$#,##0_);[Red]($#,##0)`, `$#,##0.00_);[Red]($#,##0.00)` |
| `5%`, `12.5%` | `0%`, `0.00%` |
| `1e3` | `0.00E+00` |
| `1 1/2`, `0 3/16` | `# ?/?`, `# ??/??` |
| `1/31/2024`, `2024-01-31` | `m/d/yyyy` |
| `31-Jan-24`, `January 31, 2024` | `d-mmm-yy` |
| `1/31`, `31-Jan`, `Jan 31` | `d-mmm`, in the current year |
| `1/2024`, `Jan 2024`, and `1/45`, which has no such day | `mmm-yy`, the first of the month |
| `13:30`, `1:30 PM`, `1:30:15` | `h:mm`, `h:mm AM/PM`, `h:mm:ss` |
| `26:30`, `1:30.5` | `[h]:mm:ss`, `mm:ss.0` |
| `1/31/2024 13:30` | `m/d/yyyy h:mm` |

- A number keeps 15 digits. The others become zeros.
- Years of one or two digits are 2000 to 2029 and 1930 to 1999.
- A group separator needs three digits or more behind it.
- Text is read as in the United States, whatever the locale of the runtime. The `Local` members read
  digits and the order of day and month as the runtime's locale writes them. Names of months are
  English in both.

## Ranges and arrays

- One value goes into every cell. One formula is relative to the first cell of the range, in all of
  its areas.
- An array goes into every area from its first value. A single row or column repeats. Cells beyond
  any other array are `#N/A`.
- An assignment of more than 4,194,304 cells is refused before anything changes. Making a range
  empty has no limit.

## Prefixes

The `'` is kept as `quotePrefix` of the cell's format. The next value that is written without one
removes it.

## Related readers

- `Range.Replace` changes the text of the formula bar and enters the result again: `x5` without its
  `x` is the number 5. A cell with a prefix keeps it. It reads text as the runtime's locale writes
  it, as a person who types does.
- `VALUE`, `DATEVALUE`, `TIMEVALUE`, and arithmetic with text read the same numbers, dates, and
  times, in the runtime's locale. `DATEVALUE` also takes `Feb. 29th, 2024`, and `TIMEVALUE` takes
  `2:24PM`.

## Evidence and limits

- Microsoft documents that text in macros is read as in the United States, that a cell formatted as
  text keeps what is typed, and that Excel formats dates, percentages, and the like when they are
  typed. Two workbooks of Apache POI store what Excel made of such text: `63819.xls` for
  `FEB-01`, which is in the year of the calculation, and `DateTimeToNumberTestCases.xls` for dates
  and times, among them `2019/01`, which is none.
- The formats in the second table, two-digit years, and `#N/A` beyond an array are known behavior
  of Excel, but no file next to the corpus shows them.
- Not observed, and so a choice: a number that is written to a cell with the format `@` stays a
  number.
- Currency symbols but `$`, dates with names of weekdays, and names of months in other languages are
  text.
