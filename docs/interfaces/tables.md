# Working with Tables

How a program reads and changes tables (`ListObjects`), how the rest of the workbook follows, and
what a save writes for it. How formulas calculate with tables is in
[Calculation](excel_runtime_calculation.md). Its filter and its order are in
[Filters and sorting](filters_and_sorting.md).

## Members

| Object | Members |
|---|---|
| `Worksheet.ListObjects` | `Count`, `Item`, `Add(xlSrcRange, Source, , XlListObjectHasHeaders, , TableStyleName)` |
| `ListObject` | `Name`, `DisplayName`, `Comment`, `TableStyle`, `ShowHeaders`, `ShowTotals`, `ShowTableStyleFirstColumn`, `…LastColumn`, `…RowStripes`, `…ColumnStripes`, `ShowAutoFilter`, `ShowAutoFilterDropDown`; `AutoFilter`, `Sort`, `Range`, `HeaderRowRange`, `DataBodyRange`, `InsertRowRange`, `TotalsRowRange`, `SourceType`, `ListColumns`, `ListRows`, `Parent`; `Resize`, `Unlist`, `Delete` |
| `ListColumns` | `Count`, `Item`, `Add(Position)` |
| `ListColumn` | `Name`, `Index`, `TotalsCalculation`, `Range`, `DataBodyRange`, `Total`, `Delete` |
| `ListRows` | `Count`, `Item`, `Add(Position, AlwaysInsert)` |
| `ListRow` | `Index`, `Range`, `Delete` |
| `Range.ListObject` | the table that has the first cell of the range |

A change is made whole or not at all. The model's side is `excel-model/src/tables.rs`.

## Rows and columns

- `ListRows.Add` and `ListColumns.Add` move the cells below or to the right only within the
  table's own columns or rows. At the end of a table they use the empty cells there and move
  nothing, unless `AlwaysInsert` says so. A table without data takes its first row into the empty
  row that it has.
- Such a change is refused when it would cut through another table, a merge, an array, or a pivot
  table.
- References that end at the last row of a table's data grow with a row that is added there.
- A new row takes the formulas of calculated columns. So does a row that `Range.Insert` puts
  inside a table.
- New columns are called `Column1`, `Column2`, and so on, with the first number that is free.
- A table keeps its header row and one data row. Deleting its last column deletes the table.

## Cells and the table

- A header cell names its column. Text written there renames the column; a number turns into text;
  an empty or repeated name gets a number, as in Excel. A formula in a header cell is refused.
- A formula written into all data cells of a column at once makes it a calculated column. Writing
  over some of them leaves the column's formula as it is.
- A totals cell says what its column shows. `SUBTOTAL` over the column itself is one of the named
  calculations, any other formula is a custom one, and text is a label.
- `ShowTotals` moves the cells below the table down or takes an empty row. The first time, it
  writes the label `Total` and sums the last column, or counts it when it has no numbers.

## Copies And Cuts

- **Copying all cells** of a table, header and totals included, makes a table at the destination, with
  the look, the filter criteria, the calculated columns, and the totals of the first. Its name is that
  of the first table with a number (`Table2` gives `Table24`), or the same name in a workbook that has
  none like it. This goes for `Copy` with a destination and for pastes of everything
  (`xlPasteAll`, its variants without borders and with the theme of the source).
- Formulas inside the copy refer to the new table, and those beside it to the table that they
  referred to before, in another workbook [through a
  link](copied_worksheets.md#cells-that-go-to-another-workbook).
- **Plain cells** arrive when a part of the table is copied, when a filter hides rows of it, when the
  paste transposes, repeats, skips blanks, calculates, or leaves something out, when a query or an XML
  map fills the table, and when it would be over another table or a pivot table.
- **Cutting all cells** moves the table, also to another worksheet or workbook. In another workbook its
  name gets a number if there is one like it, the rows that its filter hides are shown, and so its
  filter has no criteria. What referred to the table there does so through a link.

That a copy is a table with a numbered name is what workbooks of the corpus show, whose copies stand
beside their originals, and what [macros that rename the
copy](https://www.wps.com/office-quick-solution/excel-data-problems/excel-vba-copy-and-rename-a-table-on-a-new-worksheet/)
rely on. No source says which table the formulas inside the copy mean; they follow what copies of
worksheets do. Nor does any say what happens to hidden rows of a table that is cut.

## Names

- Table names follow the rules of defined names, and neither may repeat the other.
- Renaming a table or a column rewrites each formula that names it: cells, defined names,
  calculated columns, and totals. Formulas with a removed column or table show `#REF!`.
- `Unlist` turns structured references into ordinary ones.
- Pivot caches and connections of the data model that name the table follow a new name. After
  `Unlist` a pivot cache names the cells, and once the table is in another workbook, its file.

## What a save writes

- Only the table parts that changed are written, and in them only what changed. Attributes,
  extensions, and elements that the model does not have stay where they were, as do columns,
  filters, and sort orders without a change (`excel-xlsx/src/worksheet/table.rs`).
- A new table gets a part, a relationship, a content type, and an entry in `tableParts`. A removed
  table loses all four.
- Files store `[@Price]` as `Table1[[#This Row],[Price]]`. The save translates it, and leaves
  references without `@` as they were typed. Excel 2007 stores `SUM([Price])` like this too, and
  later versions with the name of the table.
- `tableSingleCells` parts of XML maps are not tables. Their cells follow shifts.

## Refused

- adding a column to, or resizing across, a table that a query or an XML map fills, and removing
  a column or all of a table that a query fills;
- removing a table or a column that a slicer filters;
- moving a table that a query or an XML map fills, or that a slicer filters, to another workbook, and
  `Add` with a source other than a range;
- any change inside a table whose columns or rows do not fit its range, which only a damaged file
  has. Such a table can still move;
- `Resize` that changes the rows of a table with a totals row.

## Remaining Boundaries

- Tables do not grow by themselves when a cell next to them is written, and a formula in one cell
  does not fill its column. Both are features of typing into Excel, not of its object model.
- A `ListRow` object is a position: after a row above it is gone, it is the next one.
- `Unlist` leaves the look of the table style behind; Excel turns it into cell formats.
- `Unlist` writes the sheet name of new references in quotes.
- `QueryTable`, `XmlMap`, `SharePointURL`, `Refresh`, `Publish`, `AlternativeText`, and slicers
  have no members here.
