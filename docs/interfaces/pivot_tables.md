# Pivot Tables

OOTD reads the pivot tables of a workbook with their caches, calculates what they show, and gives
programs objects for them. The parts themselves are kept as they are; how they go along with copied
and deleted worksheets is told in [Copied worksheets](copied_worksheets.md#pivot-tables).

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
  and `labels.rs` the texts.

128 OOXML workbooks of the corpus have 237 pivot tables. 56 of the tables have no records, 15 are of
a program that writes items they do not have, and 1 has calculated items. Of the
355,395 values that the others show, 354,823 are what the file has stored. The rest are of files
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

## Objects

| Object | Members |
|---|---|
| `Worksheet.PivotTables` | `Count`, `Item` by number or name, `Parent` |
| `PivotTable` | `Name`, `Parent`, `PivotCache`, `CacheIndex`, `SourceData`, `RefreshDate`, `RefreshName`, `PivotFields`, `RowFields`, `ColumnFields`, `PageFields`, `DataFields`, `VisibleFields`, `HiddenFields`, `CalculatedFields`, `DataPivotField`, `GetPivotData`, `TableRange1`, `TableRange2`, `RowRange`, `ColumnRange`, `DataBodyRange`, `DataLabelRange`, `PageRange`, and its options, such as `RowGrand`, `ColumnGrand`, `NullString`, `TableStyle2`, and `CompactLayoutRowHeader` |
| `PivotField` | `Name`, `Caption`, `SourceName`, `Orientation`, `Position`, `CurrentPage`, `PivotItems`, `VisibleItems`, `HiddenItems`, `LabelRange`, `DataRange`, `Function`, `Calculation`, `BaseField`, `BaseItem`, `NumberFormat`, `Subtotals`, `AutoSortOrder`, `AutoSortField`, `DataType`, `IsCalculated`, `Formula`, `AllItemsVisible`, and its layout, such as `LayoutForm`, `LayoutBlankLine`, and `RepeatLabels` |
| `PivotItem` | `Name`, `Caption`, `Value`, `SourceName`, `Visible`, `Position`, `ShowDetail`, `DrilledDown`, `RecordCount`, `LabelRange`, `DataRange`, `IsCalculated`, `Parent` |
| `Workbook.PivotCaches`, `PivotCache` | `Count`, `Item`, `Index`, `RecordCount`, `SourceType`, `SourceData`, `RefreshDate`, `RefreshName`, `RefreshOnFileOpen`, `EnableRefresh`, `SaveData`, `MissingItemsLimit`, `OLAP`, `Parent` |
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
