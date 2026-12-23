# Links And Notes

How a program reads and changes the links of cells (`Hyperlinks`), their notes (`Comments`, which
Excel has called notes since it has threaded comments), and their threaded comments
(`CommentsThreaded`). All of them belong to cells, and move, copy, and save with them.

## Members

| Object | Members |
|---|---|
| `Range` | `Hyperlinks`, `ClearHyperlinks`; `Comment`, `AddComment`, `NoteText`, `ClearNotes`, `ClearComments`; `CommentThreaded`, `AddCommentThreaded` |
| `Worksheet` | `Hyperlinks`, `Comments`, `CommentsThreaded` |
| `Hyperlinks` | `Count`, `Item`, `Add`, `Delete`, `Parent` |
| `Hyperlink` | `Address`, `SubAddress`, `ScreenTip`, `TextToDisplay`, `EmailSubject`; `Type`, `Range`, `Parent` read; `Delete` |
| `Comments` | `Count`, `Item`, `Parent` |
| `Comment` | `Text`, `Visible`; `Author`, `Parent` read; `Next`, `Previous`, `Delete` |
| `CommentsThreaded` | `Count`, `Item`, `Parent` |
| `CommentThreaded` | `Text`, `Resolved`; `Author`, `Date`, `Replies`, `Parent` read; `AddReply`, `Next`, `Previous`, `Delete` |
| `Author` | `Name`, `UserID`, `ProviderID`, `Parent` read |

A change is made whole or not at all. The state is in `excel-model/src/hyperlinks.rs`,
`notes.rs`, and `threads.rs`; the members are in `excel-runtime/src/dispatch/annotations/`.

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

## Threaded Comments

A thread is a comment on a cell and the replies to it. A cell has either a thread or a note.

- [`AddCommentThreaded`](https://learn.microsoft.com/en-us/office/vba/api/excel.range.addcommentthreaded)
  needs a `Text`, and one cell without a note or a thread, or a whole merged range.
  `Range.CommentThreaded` is that of the first cell, or `Nothing`.
- [`AddReply`](https://learn.microsoft.com/en-us/office/vba/api/excel.commentthreaded.addreply) to a
  reply adds to the same thread. The `Parent` of a reply is the first comment, and that of the first
  comment is its cell.
- `CommentsThreaded` of a worksheet has the first comments, and `Replies` has the others in the
  order of their dates. A reply has no replies. `Next` and `Previous` stay in the collection that
  the comment is in, and are `Nothing` at its ends.
- `Delete` takes one reply, or the first comment with all replies.
- `Text` has the arguments that it has for notes.
- The author of a new comment is `Application.UserName`, without an account: the `ProviderID` is
  `None` and the `UserID` the name. Without a user name it is `Author`. The time comes from the
  [clock of the runtime](runtime_environment.md).
- `Date` is a number of days, as for cells, in the local time of the runtime. A comment without a
  date, which other programs write, gives nothing.
- `Resolved` belongs to the thread and is set on its first comment. A resolved thread
  [takes no replies](https://support.microsoft.com/en-us/Excel/insert-comments-and-notes-in-excel)
  until it is open again.

A file has a note beside each thread, for programs that do not know them. That note is no `Comment`:
`Range.Comment` is `Nothing` for it,
[as in Excel](https://techcommunity.microsoft.com/t5/microsoft-365/excel-cell-comments-notes-in-vba/td-p/400593),
`Worksheet.Comments` leaves it out, and it changes with its thread.

## Where They Go

| | Links | Notes and threads |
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
- A copied thread is one of its own, with the same authors and dates. Its authors are added to the
  people of the other workbook where that does not know them.
- A link keeps its address in another workbook, even one that is relative to the file.
- A `Hyperlink`, `Comment`, or `CommentThreaded` that a program holds follows its cell, also after a
  cut within the worksheet. After its cell is deleted, it fails.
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
- Threads are in the threaded comments part, and their authors in the `persons` part of the
  workbook. A new comment has an identifier that no other comment of the workbook has. A comment that did not
  change stays byte for byte, extensions included. One with another text loses its `mentions`, which
  tell where in the old text a name is.
- The note beside a new or changed thread tells the whole thread in the words of the English Excel.
  It has the identifier of the thread as its `xr:uid` and in its author. A thread that has no note in
  the file gets one with the next change to the notes of its worksheet.
- Comments that belong to no thread are not shown, and stay on their cell: replies to a comment that
  is not there, a second thread on a cell, and comments without an identifier.
- Boxes keep their kind, such as the round ones of Excel for Mac. A note that has no box in the file
  gets one when it is shown.

## Refused

- `Shape`, `Follow`, `AddToFavorites`, `CreateNewDocument`, and `Name` of a link, links of shapes,
  and `Comment.Shape`.
- `Comment.Text` with `Start` that would overwrite text and leave some of the old one after it.
  Microsoft does not document whether Excel keeps that rest.
- `xlPasteComments` after `Cut`.
- Cutting a note to another worksheet that tells about a thread which the file does not have. A copy
  leaves such notes behind.
- Sorting a link over several rows, or one that is partly outside the sorted cells.

## Remaining Boundaries

These follow no documentation or observation, because none was found:

- that fills leave links and notes where they are, that sorting moves them, and that a pasted cell
  without a note removes the one at the destination;
- whether `Worksheet.Comments` counts threaded comments;
- that a program can set `Resolved`. Microsoft documents only what it means, and
  [an answer](https://learn.microsoft.com/en-us/answers/questions/5147904/hide-resolved-comments)
  reads it.

Microsoft's page on
[`CommentsThreaded`](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheet.commentsthreaded)
says that it includes legacy comments.
[Descriptions of its use](https://excelribbon.tips.net/T008307_Recognizing_Notes_and_Comments_in_a_Macro.html)
have notes in `Comments` and threads in `CommentsThreaded`. The contract follows them.

Regressions: `crates/excel-runtime/src/tests/annotations.rs` and `threads.rs`, and the tests beside
`crates/excel-xlsx/src/vml.rs` and `crates/excel-model/src/threads.rs`. How real files fare is
in the [compatibility plan](../real_world_compatibility_plan.md#measured-state).
