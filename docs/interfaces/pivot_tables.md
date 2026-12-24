# Pivot Tables

OOTD reads the pivot tables of a workbook with their caches, calculates what they show, and gives
programs objects for them. It refreshes those whose data are in the workbook. All other parts are
kept as they are; how they go along with copied and deleted worksheets is told in
[Copied worksheets](copied_worksheets.md#pivot-tables).

## Where Things Are

- `excel_model::pivots` has the types: `PivotTable` with its fields, items, lines, and filters, and
  `PivotCache` with its fields, shared items, groups, and records.
- `LoadedXlsxWorkbook::pivot_table_parts`, `read_pivot_table`, `pivot_cache_parts`, and
  `read_pivot_cache` in `excel-xlsx` read the parts. They are read when something asks for them, and
  the runtime keeps what it has read until the bytes of the part change.
- Rows and columns that were inserted since the workbook was opened are only written into the parts
  when it is saved. `current_pivot_range` and `current_pivot_source` give the places as they are now.
- `excel-runtime/src/pivots` calculates: `records.rs` finds the records of the items,
  `totals.rs` adds them up, `cells.rs` has the value of each pair of groups, `lines.rs` makes the
  rows and columns, `shown_as.rs` has the "show values as" calculations, `filters.rs` the filters,
  and `labels.rs` the texts. For a refresh, `source.rs` reads the source, `refresh.rs` and
  `groups.rs` make the cache and the items anew, and `placing.rs` has the cells with their styles.
- `write_pivot_cache` and `write_pivot_table` in `excel-xlsx` write a changed cache and table into
  their parts. They change what differs and leave the rest, extensions included.

128 OOXML workbooks of the corpus have 237 pivot tables. 56 of the tables have no records, 15 are of
a program that writes items they do not have, and 1 has calculated items. Of the
355,395 values that the others show, 354,827 are what the file has stored. The rest are of files
that other programs have changed after Excel, except 508 cells of one table where Excel gives 0 or
`#DIV/0!` for the subtotals with a function of their own in the grand total row.

## GETPIVOTDATA

`GETPIVOTDATA(data_field, pivot_table, field, item, …)` finds the cell of the pivot table that shows
the value, and gives what the cell has. It is not calculated from the cache, as in Excel.

- The data field goes by its own name or by that of its source, without case. An empty name is
  enough for a table with one data field.
- Fields go by the names that the table shows or that the source has. Items go by their names, by
  numbers and dates, and those of date groups by their numbers, such as 3 for March.
- Where nothing is shown for the items, or no pivot table is there, the result is `#REF!`. If
  several pivot tables have the cell, the last one counts.
- The syntax of Excel 2000, with all items in one text, is not understood. Such a formula keeps the
  value that the file has, and the report of the calculation lists it. So do formulas about pivot
  tables of a data model, and all of them in a workbook that was read without some of its pivot
  tables.

## Refreshing

`PivotTable.RefreshTable`, `PivotCache.Refresh`, and `Workbook.RefreshAll` take the data from the
source again. All pivot tables of a cache are refreshed together. `RefreshTable` returns `True`, and
the three are one edit: when something does not work, nothing has changed.

What a refresh does was found in the workbooks that Excel has saved:

- The source is a range of cells, a table without its totals, or a defined name. Its first row has
  the names of the fields. A number is a date where its format shows one. Cells are read as they
  are; formulas are not calculated first.
- Fields go by their names. One that the source has no more leaves the table with everything that
  was about it, and a new one is not shown.
- Items go by their values, texts without case, and keep the spelling that they had. A new item comes
  last, or where the field sorts it. It is hidden if the field hides others and does not include new
  items. An item without data is not shown but kept, unless `MissingItemsLimit` says otherwise, and
  has its place when the data come back.
- Groups of numbers and dates whose ends are automatic get new ends. A new item of a field with
  groups made by hand is a group of its own.
- The upper left cell stays where it is. Each cell gets the style that the cell for the same item had,
  a new one that of the cells beside it, or the number format of its field. Merged labels are merged
  anew, conditional formats of the table follow their cells, and columns get the width of their new
  texts where the table says so.
- The refreshed cache has the time and `Application.UserName`.

A refresh is refused, and nothing changes,

- when the data come from elsewhere: a database, a data model, another workbook, several ranges, or a
  scenario. `RefreshAll` refuses the whole workbook then, and so it does with data connections;
- when the source is missing, a column has no name, or a field with groups has texts now;
- when the table would cover another pivot table, a table, or merged cells;
- when it would replace cells that are not empty, unless `Application.DisplayAlerts` is `False`. Excel
  asks the user there;
- for pivot tables with calculated items or with slicers.

`RefreshAll` leaves caches alone whose `EnableRefresh` is `False`, and does nothing in a workbook that
has nothing to refresh. Which of these Excel does in the same way has not been compared with Excel.

The series of a PivotChart are not made anew. They keep the cells that they had, although the table
may have more or fewer rows and columns now.

Of the 176 caches in 124 OOXML workbooks of the corpus, 46 have their data elsewhere or not at all.
Refreshing 76 of the others changes no cell, and in 50 it fills tables that a library has written
without cells. In three of the other four, another program changed the source or the table, and the
fourth is the table with 508 cells that is told of above.

## Objects

| Object | Members |
|---|---|
| `Worksheet.PivotTables` | `Count`, `Item` by number or name, `Parent` |
| `PivotTable` | `RefreshTable`, `Name`, `Parent`, `PivotCache`, `CacheIndex`, `SourceData`, `RefreshDate`, `RefreshName`, `PivotFields`, `RowFields`, `ColumnFields`, `PageFields`, `DataFields`, `VisibleFields`, `HiddenFields`, `CalculatedFields`, `DataPivotField`, `GetPivotData`, `TableRange1`, `TableRange2`, `RowRange`, `ColumnRange`, `DataBodyRange`, `DataLabelRange`, `PageRange`, and its options, such as `RowGrand`, `ColumnGrand`, `NullString`, `TableStyle2`, and `CompactLayoutRowHeader` |
| `PivotField` | `Name`, `Caption`, `SourceName`, `Orientation`, `Position`, `CurrentPage`, `PivotItems`, `VisibleItems`, `HiddenItems`, `LabelRange`, `DataRange`, `Function`, `Calculation`, `BaseField`, `BaseItem`, `NumberFormat`, `Subtotals`, `AutoSortOrder`, `AutoSortField`, `DataType`, `IsCalculated`, `Formula`, `AllItemsVisible`, and its layout, such as `LayoutForm`, `LayoutBlankLine`, and `RepeatLabels` |
| `PivotItem` | `Name`, `Caption`, `Value`, `SourceName`, `Visible`, `Position`, `ShowDetail`, `DrilledDown`, `RecordCount`, `LabelRange`, `DataRange`, `IsCalculated`, `Parent` |
| `Workbook.PivotCaches`, `PivotCache` | `Refresh`, `Count`, `Item`, `Index`, `RecordCount`, `SourceType`, `SourceData`, `RefreshDate`, `RefreshName`, `RefreshOnFileOpen`, `EnableRefresh`, `SaveData`, `MissingItemsLimit`, `OLAP`, `Parent` |
| `Range` | `PivotTable`, `PivotField`, `PivotItem` of the upper left cell |

- `PivotFields` has the fields of the source in their order. A name also finds a data field, and the
  field with the names of the data fields. That one is also in `RowFields` or `ColumnFields` when
  there are several data fields.
- Pivot tables come in the order of their relationships, which is that in which Excel writes them.
- `PivotItems` finds an item by the text that the table shows, and by a number or date in another
  format.
- A range without cells, such as `PageRange` without page fields, is an error, as in Excel.
- `SourceData` is a name, or cells in R1C1 notation. Sources outside the workbook are not given.

`LabelRange` of a row or column field is the cell with its name, and `DataRange` has the cells with
the names of its items, without those of subtotals and grand totals. `DataRange` of an item has the
values that belong to it, its subtotals included and grand totals not; that of a data field has all
of its values. Excel's documentation says no more than that these are the items in the field and the
data that the item qualifies, so the borders of these ranges are not compared with Excel.
