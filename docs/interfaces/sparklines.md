# Sparklines

Status: synthetic contract, compared with public documentation. Desktop Excel evidence has not been
captured for any row below.

Sparklines are the small charts in the background of cells. They have no objects yet
(`Range.SparklineGroups`). This is what becomes of them when a program edits the cells. The state is
in `excel-model/src/sparklines.rs`, and `excel-xlsx/src/worksheet/sparklines.rs` reads and writes
it.

A sparkline is in one cell and shows a row or a column of cells. A group of them looks alike, and
can have its axes and the dates of its values in common.
[In a file](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/6b28a993-e0fd-451d-860e-35097c6baa77)
the formula that says what a sparkline shows always names its worksheet, or is a defined name.

## Where They Go

| Edit | Sparklines |
|---|---|
| Cells are inserted, deleted, or sorted | They move with inserted and deleted cells. A sort leaves them in their cells |
| `Copy`, `PasteSpecial` of everything, `FillDown` and its like | They come along, and what they show moves [as in a formula](https://www.icaew.com/technical/technology/excel-community/excel-community-articles/2022/excel-tips-and-tricks-451) |
| `Cut` | They move, and show what they did. What they show follows a cut as well |
| `ClearContents` | They stay, [as with the Delete key](https://www.ablebits.com/office-addins-blog/excel-sparklines-insert-change-use/) |
| `Clear`, `ClearFormats` | They stay |
| A worksheet is renamed, copied, or deleted | Their formulas follow, as those of cells |

- Pasting over a cell replaces its sparkline, or takes it away when the copied cell has none.
- Copies join the group that they come from. On another worksheet they are a group of their own with
  the same look, and the dates stay those of the original.
- A sparkline whose cells are deleted, or would be off the grid, stays and shows nothing.

## What A Save Writes

A worksheet whose sparklines did not change keeps them byte for byte, and so does each group and
each sparkline that did not change on others. A new group has the attributes and colors of the one
that it comes from, and an identifier (`xr2:uid`) where the other groups have one. Elements that
name no cell, or several, are no sparklines for the model. They stay in their group while it is
there.

## Refused Or Left Out

- A copy in another workbook has no sparklines: they would have to show cells of the first one.
- Cutting cells with sparklines and pasting them in another workbook is refused.

## Remaining Boundaries

Not found in documentation, and so assumptions: that `Clear` leaves sparklines, that
`xlPasteFormats` does not bring them along, that pasting over a sparkline takes it away, and which
group a copy joins.
[A report](https://www.excelforum.com/excel-general/1337498-sparklines-dont-sort-correctly.html) that
they keep the colors of their old row is the reason why a sort leaves them.

Regressions: `crates/excel-runtime/src/tests/sparklines.rs`, and the tests beside
`crates/excel-model/src/sparklines.rs` and `crates/excel-xlsx/src/worksheet/sparklines.rs`.
