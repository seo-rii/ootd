# Filters and Sorting

How a program filters and sorts rows, what the rows, formulas, and formats do, and what a save
writes. The filter of a table is part of [the table](tables.md).

## Members

| Object | Members |
|---|---|
| `Range` | `AutoFilter(Field, Criteria1, Operator, Criteria2, VisibleDropDown)`, `Sort(Key1, Order1, Key2, Type, Order2, Key3, Order3, Header, …, DataOption3)` |
| `Worksheet` | `AutoFilter`, `AutoFilterMode`, `FilterMode`, `ShowAllData`, `Sort` |
| `ListObject` | `AutoFilter`, `ShowAutoFilter`, `ShowAutoFilterDropDown`, `Sort` |
| `AutoFilter` | `Range`, `FilterMode`, `Filters`, `Sort`, `ApplyFilter`, `ShowAllData` |
| `Filters`, `Filter` | `Count`, `Item`; `On`, `Operator`, `Criteria1`, `Criteria2`, `Count` |
| `Sort` | `SortFields`, `SetRange`, `Rng`, `Header`, `MatchCase`, `Orientation`, `SortMethod`, `Apply` |
| `SortFields`, `SortField` | `Add`, `Add2`, `Clear`, `Count`, `Item`; `Key`, `Order`, `SortOn`, `DataOption`, `CustomOrder`, `Priority`, `SortOnValue`, `SetIcon`, `ModifyKey`, `Delete` |
| `IconSet`, `Icon` | `Item`; `Index`, `Parent` |

A change is made whole or not at all. The state is in `excel-model/src/filters.rs`, the members are
in `excel-runtime/src/dispatch/filters.rs`, `sorting.rs`, and `looks.rs`.

## Filters

- A worksheet has one filter of its own, and each table has one. `Range.AutoFilter` means the
  table's filter when the first cell of the range is in a table.
- Without arguments, `Range.AutoFilter` adds a filter or takes it away. One cell stands for the
  cells around it, and a single row for the headers of the rows below.
- Changing the criteria of one column applies those of all columns again. Rows below the last cell
  of the worksheet are never hidden.
- Leaving out `Criteria1` clears a column. When no criteria are left, all rows of the filter come
  back, including rows that were hidden by hand.
- Copies, fills, and deletions [leave out](special_cells.md#copies-fills-and-deletions-under-a-filter)
  the rows that a filter hides.
- A shift moves a filter with its cells. When the headers go, the filter goes, and its hidden rows
  come back.

| Criterion | Selects |
|---|---|
| `North`, `=5`, a list with `xlFilterValues` | cells that show this text under their number format, without regard to case |
| `N*`, `<>*th`, `>=5`, one or two of them | text by wildcards; numbers and dates by value; text by its order |
| `=`, `<>` | empty cells, cells that are not empty |
| `Criteria2` with `xlFilterValues` | pairs of a level (year 0 to second 5) and a date |
| `xlTop10Items` and the other three | the largest or smallest numbers, ties included |
| `xlFilterDynamic` | a named period around today, a month or quarter of any year, or above or below average |
| a color with `xlFilterCellColor` or `xlFilterFontColor` | cells that show this fill, or text in this color |
| an `Icon` with `xlFilterIcon` | cells in which a conditional format shows this icon |
| `xlFilterNoFill`, `xlFilterNoIcon` | cells without a fill, cells without an icon |

## Colors and icons

Filters and sort keys look at what a cell shows, so conditional formats count and cover the fill
or the font of the cell.

- A color has to be the same red, green, and blue. A color of the theme counts with its tint.
- Text without a color of its own is black. A color that only a part of a text has counts too.
- A fill with a pattern or a gradient has no single color, so it is neither found nor `xlFilterNoFill`.
- What the style of a table gives its cells does not count. No source says whether it does in Excel.
- `SortField.SortOn` tells what a key is about: `SortOnValue.Color` sets the color,
  `SortOnValue.ColorIndex = xlNone` means no fill, and `SetIcon` sets the icon. Without `SetIcon`
  the key is about cells without an icon.
- An ascending key puts the cells that it looks for at the top, a descending one at the bottom.
  The other rows keep their order. One key is needed for each color.
- The file states a color as the fill of a format in the stylesheet, also for a font color. An icon
  of the three sets that Excel 2010 added is written next to a fallback for older readers.

## Sorting

- Numbers come first, then text, `FALSE`, `TRUE`, and errors. Empty cells are last in either
  order. Rows that are equal keep their order.
- Text is ordered without regard to case unless `MatchCase` is set: symbols, digits, then letters.
  Hyphens and apostrophes count only between texts that are otherwise the same
  (`excel-runtime/src/calc/text_order.rs`).
- Hidden rows stay where they are, so a filtered range sorts only what it shows.
- Formulas and formats go with their rows. Relative references follow, except those that name a
  worksheet: Excel leaves these alone, even when they name the formula's own worksheet.
- [Links and notes](links_and_notes.md) go with their rows. Validation and conditional formats stay
  where they are.
- `xlSortColumns` (1) sorts rows from top to bottom, and is the default; `xlSortRows` (2) sorts
  columns from left to right. The constants name what the keys are in, not what moves.
- In a table, only data rows move. The headers and totals of a range that includes them stay.
- `xlGuess` takes the first row for headers when it has text and a later row has other values.
- `Range.Sort` leaves no record. `Sort.Apply` leaves the order in the file for the next reader.

## What a save writes

- An unchanged filter or order stays as the file has it, with attributes and extensions that the
  model does not know. A shift moves its references.
- A changed filter is written as `autoFilter`, together with `filterMode`, the hidden rows, and the
  hidden name `_xlnm._FilterDatabase`. The name stays when the filter goes, as in Excel.
- Columns whose criteria did not change keep their element. Bounds that the file states for
  `top10` and `dynamicFilter` become those of the last time the filter was applied.

## Refused

- filters by the automatic font color (`xlFilterAutomaticFontColor`), and by a format from a file
  whose fill has a pattern or a gradient. The latter are kept, and can be cleared;
- sorting cells with a link over several rows, or with merged cells that differ from row to row, when
  a row with one of them would move;
- sorting rows with an array formula over several cells, a spill, or a data table. Array formulas of
  single cells move with their rows;
- filtering or sorting a table together with cells around it;
- `AdvancedFilter`, and `ShowAllData` for one that a file has.

## Remaining Boundaries

- A filter does not grow when rows are written below it. A program that needs them filters again.
- Weeks start on Sunday, and lists that the application keeps (`CustomOrder` as a number,
  `OrderCustom`) are not available.
- Chinese text is ordered by its code points under either `SortMethod`.
- Filters by color and by icon of `.xls` files are not read.
- Excel remembers the arguments of the last `Range.Sort` on a worksheet; here, those that are left
  out have their defaults.
