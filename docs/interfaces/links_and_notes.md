# Links And Notes

How a program reads and changes the links of cells (`Hyperlinks`) and their notes (`Comments`,
which Excel has called notes since it has threaded comments). Both belong to cells, and move, copy,
and save with them.

## Members

| Object | Members |
|---|---|
| `Range` | `Hyperlinks`, `ClearHyperlinks`; `Comment`, `AddComment`, `NoteText`, `ClearNotes`, `ClearComments` |
| `Worksheet` | `Hyperlinks`, `Comments` |
| `Hyperlinks` | `Count`, `Item`, `Add`, `Delete`, `Parent` |
| `Hyperlink` | `Address`, `SubAddress`, `ScreenTip`, `TextToDisplay`, `EmailSubject`; `Type`, `Range`, `Parent` read; `Delete` |
| `Comments` | `Count`, `Item`, `Parent` |
| `Comment` | `Text`, `Visible`; `Author`, `Parent` read; `Next`, `Previous`, `Delete` |

A change is made whole or not at all. The state is in `excel-model/src/hyperlinks.rs` and
`notes.rs`; the members are in `excel-runtime/src/dispatch/annotations/`.

## Links

- [`Add`](https://learn.microsoft.com/en-us/office/vba/api/excel.hyperlinks.add) replaces the link
  that a cell has. A `#` in the address starts the `SubAddress`, unless one is given. The display
  text goes into the first cell. Without one, an empty cell shows the address, and a cell with
  content keeps it.
- New links are underlined and in the color that the theme has for links. Excel applies its
  Hyperlink style instead; [named styles](cell_formats.md#remaining-boundaries) do not exist here.
- [`Hyperlinks.Delete`](https://learn.microsoft.com/en-us/office/vba/api/excel.hyperlinks.delete)
  clears the formats of the cells too, and
  [`ClearHyperlinks`](https://learn.microsoft.com/en-us/office/vba/api/excel.range.clearhyperlinks)
  does not. `Clear` and `ClearContents` take links away as well.
- `EmailSubject` is the subject in a `mailto:` address. Other addresses have none.
- An address has at most 2,083 characters, and a screen tip at most 255.
- The function `HYPERLINK` makes no `Hyperlink`.

## Notes

- `AddComment` needs one cell without a note, or a whole merged range. The author is
  `Application.UserName`. The new box is hidden, and Excel's usual size.
- [`Text`](https://learn.microsoft.com/en-us/office/vba/api/excel.comment.text) without `Start`
  replaces the text. With `Start`, it overwrites from there, or inserts when `Overwrite` is
  `False`. Runs that stay keep their fonts.
- [`NoteText`](https://learn.microsoft.com/en-us/office/vba/api/excel.range.notetext) reads and
  writes up to 255 characters at a time.
- `Next` and `Previous` stay on the worksheet, and are `Nothing` at its ends.
- `ClearNotes` leaves threaded comments. `ClearComments` and `Clear` take them as well.
- **Threaded comments** have no objects. A file has a note beside each, for programs that do not
  know them. `Range.Comment` is `Nothing` for it,
  [as in Excel](https://techcommunity.microsoft.com/t5/microsoft-365/excel-cell-comments-notes-in-vba/td-p/400593),
  and `Worksheet.Comments` leaves it out. The thread moves with its cell and goes with it.

## Where They Go

| | Links | Notes |
|---|---|---|
| `Copy`, `xlPasteAll` and its variants | yes | yes |
| `xlPasteComments` | | yes |
| values, formulas, formats, validation | | |
| `FillDown` and the other fills | | |
| `Cut` | move | move |
| sorting | move | move |
| inserted and deleted rows, columns, and cells | move, or go with their cells | move, or go with their cells |

- What a copy brings replaces what the destination has. A copied cell without a link or a note
  leaves the destination without one. `SkipBlanks` passes over cells that are empty; with
  `xlPasteComments` it passes over those without a note.
- A copied note keeps its author, fonts, and box. A box with a picture becomes an ordinary one.
- A link keeps its address in another workbook, even one that is relative to the file.
- A `Hyperlink` or `Comment` that a program holds follows its cell, also after a cut within the
  worksheet. After its cell is deleted, it fails.
- The place that a link leads to is text. It does not follow
  [renamed worksheets](defined_name_evaluation.md#renamed-worksheets-and-cells-that-are-cut), and
  neither does it in Excel.

## What A Save Writes

- An unchanged link or note stays as the file has it. A shift moves its cell.
- Links are `hyperlink` elements with a relationship for each address. Spaces, quotes, and other
  characters that a URI cannot have are percent-encoded; `|`, `\`, and letters outside ASCII stay, as
  in files from Excel. A relationship that no link uses any more is removed once a link has changed.
- Notes are in the comments part, and their boxes in the legacy VML drawing. Both are created when a
  worksheet has none, and removed with the last note, unless form controls or other shapes are in
  the drawing. Shapes that are not notes stay byte for byte, whatever kind they are.
- Boxes keep their kind, such as the round ones of Excel for Mac. A note that has no box in the file
  gets one when it is shown.

## Refused

- `Shape`, `Follow`, `AddToFavorites`, `CreateNewDocument`, and `Name` of a link, links of shapes,
  and `Comment.Shape`.
- `Comment.Text` with `Start` that would overwrite text and leave some of the old one after it.
  Microsoft does not document whether Excel keeps that rest.
- `xlPasteComments` after `Cut`.
- Cutting threaded comments to another worksheet, and copying only them: a copy leaves them behind.
- Sorting a link over several rows, or one that is partly outside the sorted cells.

## Remaining Boundaries

These follow no documentation or observation, because none was found:

- that fills leave links and notes where they are, that sorting moves them, and that a pasted cell
  without a note removes the one at the destination;
- whether `Worksheet.Comments` counts threaded comments.

Regressions: `crates/excel-runtime/src/tests/annotations.rs`, and the tests beside
`crates/excel-xlsx/src/vml.rs` and `crates/excel-xlsx/src/worksheet/notes.rs`. How real files fare
is in the [compatibility plan](../real_world_compatibility_plan.md#measured-state).
