# Windows And Page Setup

What a workbook shows when it opens, and how its sheets are printed: the active sheet, the
selection, frozen panes, and zoom (`Window`), and paper, margins, headers, print areas, and titles
(`PageSetup`).

## Members

| Object | Members |
|---|---|
| `Application` | `ActiveWindow`, `Windows`, `PrintCommunication`, `InchesToPoints`, `CentimetersToPoints` |
| `Workbook` | `Windows` |
| `Worksheet`, `Chart` (chart sheets) | `PageSetup`; `Worksheet.DisplayRightToLeft` |
| `Windows` | `Count`, `Item` by number or caption |
| `Window` | `FreezePanes`, `Split`, `SplitRow`, `SplitColumn`, `ScrollRow`, `ScrollColumn`, `SmallScroll`, `Zoom`, `View`, `DisplayGridlines`, `DisplayHeadings`, `DisplayZeros`, `DisplayFormulas`, `DisplayOutline`, `DisplayRightToLeft`, `DisplayWorkbookTabs`, `DisplayHorizontalScrollBar`, `DisplayVerticalScrollBar`, `TabRatio`, `Activate`; `ActiveSheet`, `SelectedSheets`, `ActiveCell`, `RangeSelection`, `Caption`, `Index`, `WindowNumber`, `Visible` read |
| `PageSetup` | `Orientation`, `PaperSize`, `Zoom`, `FitToPagesWide`, `FitToPagesTall`, `Order`, `FirstPageNumber`, the six margins, `CenterHorizontally`, `CenterVertically`, `PrintGridlines`, `PrintHeadings`, `PrintComments`, `PrintNotes`, `PrintErrors`, `PrintQuality`, `BlackAndWhite`, `Draft`, the three headers and three footers, `OddAndEvenPagesHeaderFooter`, `DifferentFirstPageHeaderFooter`, `ScaleWithDocHeaderFooter`, `AlignMarginsHeaderFooter`, `EvenPage`, `FirstPage`, `PrintArea`, `PrintTitleRows`, `PrintTitleColumns` |
| `Page`, `HeaderFooter` | the three headers and three footers of the first or the even pages, and their `Text` |

The state is in `excel-model/src/views.rs` and `page_setup.rs`, the members are in
`excel-runtime/src/dispatch/windows.rs` and `page_setup.rs`.

## The Active Sheet And The Selection

- A workbook opens with the sheet in front that it was saved with, and every worksheet with its own
  selection. A sheet that comes to the front again has the selection that it had.
- The active cell need not be the first cell of the selection. Relative references in validations,
  conditional formats, and names start from it.
- When the active sheet is hidden or deleted, the next visible one comes to the front, or the last
  one where none follows.
- Selections, scroll positions, and splits are places in the window and not cells. They keep their
  addresses when rows, columns, or cells are inserted and deleted.
- `Sheets(Array("Plan", "Data")).Select` selects sheets together, and the first that is named comes to
  the front. `Select` with `Replace:=False` adds a sheet, and the one in front stays there.
  Activating one of them keeps the others selected, and activating any other sheet does not.
- What a program writes goes to the sheet that it names, also while several are selected.
- Activating, selecting, and scrolling do not change `Workbook.Saved`. A save writes them anyway.

## Panes

- [`FreezePanes = True`](https://learn.microsoft.com/en-us/office/vba/api/excel.window.freezepanes)
  freezes a window at its split, or else the visible rows above and the visible columns to the left
  of the active cell. Rows and columns that were scrolled out of the window are not reachable then.
- `SplitRow` and `SplitColumn` count from the first visible row and column. In frozen panes, they
  change how many are frozen; both at zero remove the panes.
- `FreezePanes = False` gives a window that was split before its split back.
  [`Split`](https://learn.microsoft.com/en-us/office/vba/api/excel.window.split) is `False` for one
  that was not, and cannot be set to `False` before `FreezePanes` is.
- [`ScrollRow` and `ScrollColumn`](https://learn.microsoft.com/en-us/office/vba/api/excel.window.scrollrow)
  leave out what is frozen.
- `Zoom` is kept for each `View`. The page layout view has no frozen panes.

There is no screen. A window is taken for as large as a full HD one, 1,920 by 1,080 points. What
depends on its size beyond that is refused: `FreezePanes` with the first visible cell active, which
in Excel cuts the window in its middle, or with the active cell outside of the window; `Split = True`
without `SplitRow` and `SplitColumn`; and `Zoom = True`.

## Pages

- `Zoom = False` makes the sheet fit `FitToPagesWide` and `FitToPagesTall`.
  [Until then](https://learn.microsoft.com/en-us/office/vba/api/excel.pagesetup.fittopageswide), they
  are stored without an effect. `False` for one of them is as many pages as it takes.
- Margins are in points in the object model and in inches in the file.
- Headers and footers take
  [Excel's codes](https://learn.microsoft.com/en-us/office/vba/excel/concepts/workbooks-and-worksheets/formatting-and-vba-codes-for-headers-and-footers)
  as they are. The three parts have
  [255 characters together](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/c167a243-45ad-4def-816e-7032fb1adf5c),
  codes included.
- `PrintNotes = True` prints them at the end of the sheet.
- Settings apply at once also while `PrintCommunication` is `False`.
- A chart sheet has no scale, print area, titles, centering, gridlines, headings, order, notes, or
  errors, and no texts for other pages.

### Print areas and titles

- They are the names `_xlnm.Print_Area` and `_xlnm.Print_Titles` of the worksheet, so they follow
  its cells and its own name. `Names` shows them as `Sheet1!Print_Area` and `Sheet1!Print_Titles`, and
  `Names.Add` with one of these makes the built-in name for the worksheet that the reference is on.
- `PrintArea` can have several areas. Titles are one block of rows and one of columns; part of a row
  or column stands for all of it.
- An empty text or `False` removes them.
- A print area can be a formula in the file, such as `OFFSET(…)`. It is evaluated when it is read. A
  formula that cannot be evaluated is an error, and one that gives an error, such as `#REF!`, is no
  area.

## What A Save Writes

- Only settings that changed are written. Everything else in the elements stays, with attributes and
  extensions that are not known, and the printer settings that a `pageSetup` leads to.
- A setting that is given the value that it has is no change, also where the file has it with more
  digits or in other words.
- A workbook without a `bookViews` element gets one when its active sheet or window needs it.
- The sheets that are selected together are marked as such.

## Refused

- Pictures in headers and footers, `PageSetup.Pages`, and page breaks as objects (`HPageBreaks`,
  `VPageBreaks`, `DisplayPageBreaks`). Existing ones are kept, and page breaks move with their rows.
- `PageSetup` of a chart on a worksheet, and of macro and dialog sheets.
- Second windows (`NewWindow`), `Panes`, `WindowState`, and the size and place of a window.
- A formula as a new `PrintArea`.

## Remaining Boundaries

These follow no documentation or observation:

- that a selection, and the number of frozen rows and columns, stay when rows or columns come in or
  go before them;
- that printing with a lost print area (`#REF!`) prints the whole sheet;
- whether `PrintQuality` gives its two values as one row;
- how large the window is that decides whether the active cell is in it;
- that a sheet which is selected with `Replace:=False` leaves the one in front where it is.

That the first sheet of an array comes to the front, and that activating one of several selected
sheets keeps the others selected, is as people describe it:
[grouping sheets](https://bettersolutions.com/excel/worksheets/vba-activate-select.htm),
[select and activate](https://www.excelcampus.com/vba/select-vs-activate-method/).

A copied worksheet has the page setup, the view, and the print area and titles of its source
([copied_worksheets.md](copied_worksheets.md)).

Regressions: `crates/excel-runtime/src/tests/windows.rs`, `sheet_groups.rs`, and `page_setup.rs`, and the tests beside
`crates/excel-xlsx/src/windows.rs`, `worksheet/views.rs`, and `worksheet/page_setup.rs`. How real
files fare is in the [compatibility plan](../real_world_compatibility_plan.md#measured-state).
