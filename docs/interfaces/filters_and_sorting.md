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
| `SortFields`, `SortField` | `Add`, `Add2`, `Clear`, `Count`, `Item`; `Key`, `Order`, `SortOn`, `DataOption`, `CustomOrder`, `Priority`, `ModifyKey`, `Delete` |

A change is made whole or not at all. The state is in `excel-model/src/filters.rs`, the members are
in `excel-runtime/src/dispatch/filters.rs` and `sorting.rs`.

## Filters

- A worksheet has one filter of its own, and each table has one. `Range.AutoFilter` means the
  table's filter when the first cell of the range is in a table.
- Without arguments, `Range.AutoFilter` adds a filter or takes it away. One cell stands for the
  cells around it, and a single row for the headers of the rows below.
- Changing the criteria of one column applies those of all columns again. Rows below the last cell
  of the worksheet are never hidden.
- Leaving out `Criteria1` clears a column. When no criteria are left, all rows of the filter come
  back, including rows that were hidden by hand.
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

- applying filters by color or by icon, and sorting by them. They are kept, and can be cleared;
- sorting cells with a link over several rows, or with merged cells that differ from row to row, when
  a row with one of them would move;
- sorting part of an array or a spill;
- filtering or sorting a table together with cells around it;
- `AdvancedFilter`, and `ShowAllData` for one that a file has.

## Remaining Boundaries

- Copying and deleting cells includes the rows that a filter hides. Excel leaves these rows out.
  `Range.SpecialCells`, which selects visible cells, does not exist here.
- A filter does not grow when rows are written below it. A program that needs them filters again.
- Weeks start on Sunday, and lists that the application keeps (`CustomOrder` as a number,
  `OrderCustom`) are not available.
- Chinese text is ordered by its code points under either `SortMethod`.
- Excel remembers the arguments of the last `Range.Sort` on a worksheet; here, those that are left
  out have their defaults.
