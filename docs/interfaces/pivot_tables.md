# Pivot Tables

OOTD reads the pivot tables of a workbook with their caches, calculates what they show, and gives
programs objects for them. It refreshes those whose data are in the workbook, and programs can make
new ones and change their fields, items, filters, and options. All other parts are kept as they are;
how they go along with copied and deleted worksheets is told in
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
  `editing.rs` has what programs change, `record_filters.rs` the filters of whole records, and
  `languages.rs` the words of Excel in some languages.
- `slicer_caches.rs` in `excel-xlsx` reads and writes the state of slicers.
- `write_pivot_cache` and `write_pivot_table` in `excel-xlsx` write a changed cache and table into
  their parts. They change what differs and leave the rest, extensions included. `new_pivots.rs`
  makes the parts of new ones and takes parts away.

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
  items. If all items that were shown are gone, the others are shown. An item without data is not shown but kept, unless `MissingItemsLimit` says otherwise, and
  has its place when the data come back.
- Items that are sorted by their labels have numbers first, then texts. Those of the lists that
  Excel has built in come before the others and in their order, such as `Jan` before `Feb`, unless
  `SortUsingCustomLists` is `False`. The lists are those of an English Excel, and for tables in Korean
  also the Korean days and months. Tables in other languages have no lists.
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
- for pivot tables with calculated items or with timelines.

`RefreshAll` leaves caches alone whose `EnableRefresh` is `False`, and does nothing in a workbook that
has nothing to refresh. Which of these Excel does in the same way has not been compared with Excel.

Of the 176 caches in 124 OOXML workbooks of the corpus, 46 have their data elsewhere or not at all.
Refreshing 75 of the others changes no cell, and in 50 it fills tables that a library has written
without cells. In three of the other five, another program changed the source or the table, and the
fourth is the table with 508 cells that is told of above. The fifth has English months that an Excel in
Russian, which does not have them in its lists, has sorted by their letters.

## Changing

A change of a pivot table is one edit: its cells, their styles, and its parts are made anew, or
nothing has changed. A member that is set to what it is already changes nothing. The table is made
from the records of its cache, so a table without records, or with calculated items, can only have its
name, its style, and other things changed that its cells do not show.

- `PivotField.Orientation` takes a field to the end of another axis, or off the table with
  `xlHidden`. `xlDataField` makes a data field of it. `PivotTable.AddFields` places several fields, and
  instead of those that are there unless `AddToTable` is `True`. `AddDataField` adds a data field:
  the sum where the field has only numbers, and the count otherwise. `ClearTable` takes all fields
  off.
- `Position` moves fields, data fields, and items. `AutoSort` orders items by their labels or by a data
  field. An item that is moved makes the order one by hand, which begins with the one that is shown.
- `PivotItem.Visible` hides items, but not the last one. `CurrentPage` and `EnableMultiplePageItems`
  choose what a page field shows. `PivotFilters.Add` and `Add2` have filters by labels, dates, and
  values; `AutoShow` has the highest or lowest items. `ClearAllFilters`, `ClearLabelFilters`,
  `ClearValueFilters`, and `ClearManualFilter` take filters away.
- `RowAxisLayout`, `SubtotalLocation`, and `RepeatAllLabels` are for all fields, as the members of
  `PivotField` with such names are for one. `Subtotals` can be set with an index or as an array.
- `Function`, `Calculation`, `BaseField`, `BaseItem`, and `NumberFormat` are for data fields. A data
  field keeps its name when its function changes, as in Excel.

Cells get the styles that the same labels and values had before. A label in the compact form is on the
left and further in than those around it, captions of fields have the mark for their buttons, and values
have the number format of their data field. All of this was found in the workbooks that Excel has saved.

Where neither these workbooks nor the documentation of Excel say what happens, OOTD does this:

- A table stays at its upper left cell. It moves down only if there is no room for its page fields
  above it, and stays there when these are gone.
- A field that leaves the page fields with one page selected has only that item shown on its new axis.
  A field that leaves the rows and columns keeps its hidden items, but not its filters by labels and
  values.
- Without `AllowMultipleFilters`, a new filter of a field takes the place of its others. With it, a
  second filter of the same kind is refused.
- `ManualUpdate` can be set, but every change is made at once.
- Captions that the table did not have yet are in its language, which its word for "Values" tells.
  Korean, German, Hungarian, and Russian are known, and other tables get English captions. Workbooks
  of the corpus have some of the German, Hungarian, and Russian words, and none of the Korean ones.

A change is refused where a refresh would find no room. `AutoSort` by a line or a subtotal, filters with
an order, with member properties, or by whole days for dates with times, and other filters for the field
of a timeline are not supported. Neither are `CalculatedFields.Add` and `Range.Group`.

In 145 workbooks of the corpus, up to three pivot tables each were changed. Where a data field was
added and removed and an item hidden and shown again, the cells were the same as before; the changed
tables fitted to their caches, and were laid out alike after the workbook was saved and opened again.
LibreOffice opened all 124 changed OOXML workbooks that were given to it.

## Making

`PivotCaches.Create` gives an object for a new cache, and `PivotCache.CreatePivotTable` or
`PivotTables.Add` puts a pivot table with it into cells. The workbook does not have the cache before
that. The new table shows no fields and has 18 rows and 3 columns; the members that are told of above
put fields on it.

- `SourceData` is a `Range`, or a text with cells in R1C1 or A1 notation, a table, or a defined name.
  Whole columns can be a source too. The source follows cells that are inserted or moved, also
  between `Create` and `CreatePivotTable`.
- `TableDestination` is a `Range` or a text with a cell. An empty text, for which Excel adds a
  worksheet, is not supported.
- `Version` and `DefaultVersion` go from `xlPivotTableVersion2000` to 8, which is what Excel 365
  writes. Without them it is `xlPivotTableVersion12`, as the documentation says. Tables of versions
  before 2007 have the classic form.
- `TableName` can be left out. The name is `PivotTable` then, with the first number that no pivot
  table of the workbook has.
- There must be room for the 18 rows and 3 columns, as for a table that is refreshed.

A pivot table can also get other data.

- `ChangePivotCache` takes a cache or a pivot table. Fields that the other cache does not have leave
  the table, and items that only the old data had are gone. A new cache for cells keeps the names of
  fields and the groups of the old one.
- `CacheIndex` can be set to the number of another cache. As in Excel, this one must have all fields
  that the table shows.
- `PivotTable.SourceData` and `PivotCache.SourceData` can be set. A table that shares its cache gets
  one of its own by the first; the second is for all tables of the cache.
- The slicers of a table go along with it. If one is for other pivot tables too, the table keeps its
  cache, as in Excel.

`Range.Clear`, `ClearContents`, and `Delete` take a pivot table away when the range has all of its
cells, page fields included. The first two are refused for a part of one, as in Excel. A cache that no
pivot table shows any more leaves the workbook with its records.

Sources outside the workbook, several ranges, `PivotTableWizard`, and `PivotTable.Location` are not
supported, nor are new pivot tables in Strict workbooks. A pivot table with slicers cannot be removed,
and one with a timeline cannot get another cache either. Values can still be written into cells of a
pivot table, which Excel refuses.

What new parts look like was found in the workbooks that Excel has saved, for each version by itself.
In the corpus, 157 pivot tables have their data in the workbook, and no groups, calculated fields, or
filters by labels and values. Each was refreshed and made a second time from what the objects say about
it. 131 show the same cells. The others differ in things that this comparison did not set, such as the
language of captions, the form of the field for the data fields, or a page called `(blank)`.

The corpus sweep makes pivot tables from the first two lists of each workbook, 1,034 of the 2,168 that
open. The grand totals are the numbers of records, and nothing is left after the tables are cleared.
LibreOffice kept the new tables in all of the 120 workbooks that were given to it.

## Charts

A PivotChart shows its table again after each refresh and change of it.

- Each column of the table that is no total is a series, up to 255. Its name has the labels above the
  column with ` - ` between them, or is `Total` where the table has no column fields.
- Each row that is no total is a category, with a level of labels for each row field. The references
  of names, categories, and values cover the whole table, totals too, but the stored points do not.
- A series keeps its looks and its group, such as the line in a chart of columns, while its items stay
  in the table. A new one comes into the first group. It looks as the table and the chart say for its
  items, or else has automatic colours.
- Points with their own looks follow their items. Where every point has its own look, the looks are
  for the places, as in a pie.
- What programs have changed in the chart before stays. A renamed table takes its charts along, and
  without its table a PivotChart becomes an ordinary chart of the same cells.

Scatter, bubble, and stock charts, which Excel does not make from pivot tables, keep their series.
So do charts of a copied worksheet until the workbook has been saved. `Chart.SetSourceData` with the
cells of a pivot table makes an ordinary chart.

The rules were found in the eight PivotCharts of the corpus, in six workbooks. Two of the charts name
worksheets that their workbook does not have, and stay as they are. The series of the other six, two of
which have none, were made anew from the pivot tables. All references, points, and formats are as Excel
has stored them, but for the captions of a multidimensional server in one. They are so too when their
points and references are taken away first.

## Slicers

A slicer shows the items of a field, and what is selected there is the filter of the field in all pivot
tables that the slicer is for. OOTD keeps the two alike.

- When a program selects items, hides items of a table, or chooses a page, the other pivot tables with
  the same slicers get the same items. They are changed together, or not at all.
- A slicer also filters a field that is on no axis of its table: records with other items do not count.
  Without a slicer, the hidden items of such a field have no effect, as a workbook that Excel has saved
  shows.
- After each refresh and change, the slicer has the items of the field, new ones included, in its own
  order. An item has no data when no record is left for it under the other filters of labels, pages,
  slicers, and timelines, in any of its tables. Filters by values are not looked at. Items without data
  come last where the slicer says so.
- The slicer keeps to its pivot table when the table gets another name, other data, or fields on other
  places. A change that takes its field out of the source is refused.

A timeline filters its table by the dates of each record, also when the field is on no axis. The table can
be changed, but not the dates, and it cannot be refreshed: the list of dates of a timeline is in a pivot
cache of its own.

None of the workbooks of the corpus has slicers or timelines of pivot tables. The parts are read and
written as [MS-XLSX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/2c5dee00-eff2-4b22-92b6-0738acd4475e)
describes them. What they do is taken from there and from the documentation of Excel, and has not been
compared with a workbook that Excel has saved. New slicers, taking slicers away, their looks and places,
and slicers for tables and for multidimensional servers are not supported.

## Objects

| Object | Members |
|---|---|
| `Worksheet.PivotTables` | `Add`, `Count`, `Item` by number or name, `Parent` |
| `PivotTable` | `RefreshTable`, `Update`, `ChangePivotCache`, `AddFields`, `AddDataField`, `ClearTable`, `ClearAllFilters`, `RowAxisLayout`, `SubtotalLocation`, `RepeatAllLabels`, `ActiveFilters`, `Name`, `Parent`, `PivotCache`, `CacheIndex`, `SourceData`, `RefreshDate`, `RefreshName`, `PivotFields`, `RowFields`, `ColumnFields`, `PageFields`, `DataFields`, `VisibleFields`, `HiddenFields`, `CalculatedFields`, `DataPivotField`, `GetPivotData`, `TableRange1`, `TableRange2`, `RowRange`, `ColumnRange`, `DataBodyRange`, `DataLabelRange`, `PageRange`, and its options, such as `RowGrand`, `ColumnGrand`, `NullString`, `TableStyle2`, `ShowTableStyleRowStripes`, and `CompactLayoutRowHeader` |
| `PivotField` | `Name`, `Caption`, `SourceName`, `Orientation`, `Position`, `CurrentPage`, `EnableMultiplePageItems`, `PivotItems`, `VisibleItems`, `HiddenItems`, `PivotFilters`, `AutoSort`, `AutoShow`, `ClearAllFilters`, `LabelRange`, `DataRange`, `Function`, `Calculation`, `BaseField`, `BaseItem`, `NumberFormat`, `Subtotals`, `AutoSortOrder`, `AutoSortField`, `AutoShowType`, `AutoShowRange`, `AutoShowCount`, `AutoShowField`, `DataType`, `IsCalculated`, `Formula`, `AllItemsVisible`, and its layout, such as `LayoutForm`, `LayoutBlankLine`, and `RepeatLabels` |
| `PivotItem` | `Name`, `Caption`, `Value`, `SourceName`, `Visible`, `Position`, `ShowDetail`, `DrilledDown`, `RecordCount`, `LabelRange`, `DataRange`, `IsCalculated`, `Parent` |
| `PivotFilters`, `PivotFilter` | `Add`, `Add2`, `Count`, `Item`, `Delete`, `FilterType`, `DataField`, `Value1`, `Value2`, `Name`, `Description`, `Order`, `Active`, `PivotField` |
| `Workbook.PivotCaches`, `PivotCache` | `Create`, `Add`, `CreatePivotTable`, `Refresh`, `Count`, `Item`, `Index`, `RecordCount`, `SourceType`, `SourceData`, `RefreshDate`, `RefreshName`, `RefreshOnFileOpen`, `EnableRefresh`, `SaveData`, `MissingItemsLimit`, `OLAP`, `Parent` |
| `Workbook.SlicerCaches` | `Count`, `Item` by number or name, `Parent` |
| `SlicerCache` | `ClearManualFilter`, `ClearAllFilters`, `SlicerItems`, `VisibleSlicerItems`, `PivotTables`, `Name`, `SourceName`, `Index`, `FilterCleared`, `CrossFilterType`, `SortItems`, `SortUsingCustomLists`, `ShowAllItems`, `SlicerCacheType`, `SourceType`, `List`, `OLAP`, `RequireManualUpdate`, `Parent` |
| `SlicerItems`, `SlicerItem` | `Count`, `Item` by number or name, `Selected`, `HasData`, `Name`, `Caption`, `Value`, `SourceName`, `Parent` |
| `Range` | `PivotTable`, `PivotField`, `PivotItem` of the upper left cell |

- `RefreshOnFileOpen`, `EnableRefresh`, and `MissingItemsLimit` of a cache can be set. An object for a
  data field or a filter stays with it when others come or go.
- `Selected`, `CrossFilterType`, `SortItems`, `SortUsingCustomLists`, and `ShowAllItems` of slicers can be
  set. The last selected item stays selected, and `CrossFilterType` cannot be changed to or from the
  type that hides items. `HasData` is an error without cross filtering, as in Excel.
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
