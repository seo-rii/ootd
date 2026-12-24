# Defined-Name Evaluation

Status: synthetic contract (`OOTD-078`, in progress). Desktop Excel evidence has not been captured
for any row below.

## Resolution

A name in a formula resolves through `DefinedNameTable::lookup`. A name scoped to the evaluating
worksheet shadows a workbook-scoped name with the same spelling, and case is ignored. A name whose
formula refers to itself, directly or through other names, evaluates to `#CALC!`.

## Relative References

A1 name formulas are stored relative to A1, as Excel writes them. When a name is used, its
relative row and column parts move by the calling cell's offset from A1, and absolute (`$`) parts
stay fixed. A reference that leaves the grid wraps around it, so a name stored as
`Sheet1!A1048576` means "the cell one row up" and `Sheet1!XFD1` "the cell one column left" from
every caller. `Sheet1!$P$1:$P1048576` means "column P from row 1 to the row above". Without a
calling cell (`Application.Evaluate`) A1 is the caller. R1C1 name formulas already resolve at the
caller.

`Names.Add` and the `Name.RefersTo` setter read A1 text relative to the workbook's active cell
and store it relative to A1, as desktop Excel does: `=Sheet1!B1` added with B2 active is stored as
`Sheet1!A1048576`. The `RefersTo`, `RefersToR1C1`, and `RefersToRange` getters read the stored
text back at the active cell, so that name reports `=Sheet1!D4` and `=Sheet1!R[-1]C` with D5
active. With nothing in the workbook selected, A1 is the active cell.

## The `Names` Collections

`Workbook.Names` lists the names of the workbook and of all its worksheets, and `Worksheet.Names`
those of the worksheet. Hidden names are among them. They are in the order in which the workbook
has them, which may not be Excel's.

- `Name.Name` is `Rate` for a name of the workbook, and `Sheet1!Total` or `'My Data'!Total` for one of
  a worksheet. Built-in names have no `_xlnm.`: `Sheet1!Print_Area`.
- `Item` and `Add` take the same forms, and `Book1.xlsx!Rate` for a name of the workbook.
  `Workbook.Names.Add "Sheet1!Total"` gives `Sheet1` a name.
- `Workbook.Names("Total")` is the name of the active worksheet if that has one, and that of the
  workbook otherwise. One that only another worksheet has is not found without its worksheet.
- `Item` finds a name by its `RefersTo` too, compared as text with what the property gives.
- Setting `Name.Name` keeps the name on its worksheet; another worksheet before the `!` is refused.

[`Workbook.Names`](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.names) includes the
names of worksheets by its documentation. That these have their worksheet in `Name.Name`, and that
the active worksheet comes first, is as people describe it
([names by scope](https://www.pcreview.co.uk/threads/delete-named-ranges-in-vba-by-scope.4038835/),
[worksheet and workbook names](https://www.mrexcel.com/board/threads/vba-distinguish-between-worksheet-and-workbook-names.1071114/)).
Regressions are in `crates/excel-runtime/src/tests/name_collections.rs`.

## Built-in Names

Excel stores built-in names with an `_xlnm.` prefix (`_xlnm.Print_Area`) and formulas spell them
without it. A formula name that misses in a scope falls back to the prefixed built-in name in
that scope before the lookup moves on to the workbook scope, so `=ROWS(Print_Area)` and
`=SUM(Sheet1!Print_Area)` read a sheet's print area. The prefixed spelling also resolves.

## External Workbooks

`[1]Sheet1!A1` in a cell or name formula reads the first `externalReference`'s link cache: the
sheet names and cell values Excel saved in its `externalLink` part, as Excel reads them while the
link is not updated. `'[1]Sheet 1'!A1`, ranges, and the file-name form `[Book2.xlsx]Sheet1!A1`
(matched against the link target's file name, with any path before the bracket ignored) resolve
the same way, and an uncached cell is blank. When the link says that Excel could not get a sheet
(`refreshError`) and has no value of it at all, the sheet does not exist, and references to its cells
give `#REF!`, as in the two files of the corpus that have such formulas. Nothing opens the linked
file. A formula whose
external reference has no cache (a missing link, a DDE or OLE link, or an unknown sheet) keeps
its saved value and is reported as external.

`[1]!Name` reads a workbook-level name of the linked workbook: the link caches the name's formula
(`=Sheet1!$A$1`), which resolves against the book's cached sheets, and `[1]Sheet1!Name` one that
belongs to its worksheet. A formula with a name that is not a reference, or that the cache does not
hold, keeps its saved value the same way. How links come about when worksheets are copied or moved to
another workbook is in [copied_worksheets.md](copied_worksheets.md#another-workbook).

## Name Formulas

| Name formula | Use | Result |
| --- | --- | --- |
| `0.5`, `"total"` | `=P1*Rate`, `=Label&"!"` | the constant |
| `Rate*2` | `=Doubled` | the formula, evaluated in the caller's context |
| `Sheet1!$P$1:$P$3` | `=SUM(Values)`, `=ROWS(Values)`, `=INDEX(Values,2)` | the range |
| `Sheet1!$P$1,Sheet1!$P$3` | `=SUM(Corners)` | every area |
| `LAMBDA(x,x*3)` | `=Triple(4)` | the lambda, callable by name |
| `{1,2,3}` | `=SUM(Constants)` | the array constant |

## Grammar Added With This Item

- **Concatenation.** `&` joins operands into text in cell formulas and in function arguments,
  for example `=P1&" / "&P2+1` or `=LEN("ab"&Label)`. Arithmetic binds tighter than `&`. Blanks
  add nothing, numbers and booleans use their text forms, and the first error operand is the
  result.
- **Array constants.** `{1,2;3,4}` uses `,` between columns and `;` between rows. Elements are
  signed numbers, strings, `TRUE`/`FALSE`, and error literals, and every row must be the same
  width. Numeric aggregates (`SUM`, `AVERAGE`, `MAX`, and relatives) accept an array constant
  written inline or through a name. Like a reference, it contributes only its numbers. Text
  passed straight to an aggregate, such as `SUM("3")` or `SUM("x"&1)`, is coerced as `VALUE`
  coerces it, to a number or `#VALUE!`.

The regression is `crates/excel-runtime/src/tests/defined_name_semantics.rs`.

## Structural Retargeting

`Range.Insert` and `Range.Delete` of whole rows (`A2:XFD3`) or whole columns (`B1:C1048576`)
retarget every cell formula and defined name in the workbook that references the edited sheet:
- On insert, endpoints at or after the insertion point move. A range end pushed past the grid
  stays on the last row or column; any other endpoint pushed past it becomes `#REF!`.
- On delete, endpoints after the deleted span move back. A range that loses only part of its span
  shrinks, and a reference entirely inside the span becomes `#REF!`, keeping its sheet qualifier
  (`Sheet1!#REF!`) as Excel does; the evaluator reads that as a `#REF!` error.
- References to other sheets, string literals, structured references, and external-workbook
  references are unchanged. Edited cells are marked dirty at their new positions, and names are
  rewritten through the name table.
- An R1C1 formula is retargeted in A1 form at its cell's old position and written back relative
  to where the cell lands, so `R[-1]C` keeps reading the same cell as both move. An R1C1 name is
  retargeted relative to A1, where name text is anchored, and stays R1C1.

Worksheet structure moves with the cells. Each shift is recorded on the worksheet
(`WorksheetData::structural_shifts`), and the XLSX rewriter replays the recorded shifts:
- onto source-keyed rows and cells (row attributes such as `ht`, and cell attributes);
- onto `mergeCell@ref`, `dataValidation@sqref`, `conditionalFormatting@sqref`, `hyperlink@ref`,
  `autoFilter@ref`, and `col@min`/`max`.

What is selected and where the window is split or scrolled to are places in the window and not
cells, so they keep their addresses ([Windows and page setup](windows_and_page_setup.md)).

Validation and conditional-format rules move with their ranges. The save rewrites the unqualified
references in `dataValidation` `formula1`/`formula2`, `cfRule` `formula`, and their x14 `xm:f`
forms, and replays x14 `xm:sqref` range lists, so a relative rule keeps reading the same cells.
When the cell that relative references start from is deleted, they start from the next cell of the
rule. A rule that loses every range is removed, and so are the containers and extension elements it
leaves empty (`worksheet/prune.rs`). Colour-scale, data-bar, and icon-set thresholds (`cfvo@val`)
are rewritten the same way.

Comment anchors (`comment@ref` in the comments part) and legacy VML shapes (zero-based
`x:Row`/`x:Column` and the `x:Anchor` box) move too. The save writes the moved comment and VML
parts next to the rewritten worksheet. A comment on a deleted cell is removed with its box, the
last one leaving an empty `commentList`. The threaded comments of Excel 365 (`threadedComment@ref`)
move with the note beside them and are removed with it ([Links and notes](links_and_notes.md)).

Tables follow too, with their filters, sort orders, and formulas ([Tables](tables.md)):
- Rows may be inserted anywhere: a table moves, or grows when the insertion is inside its body.
  Calculated columns fill the new rows.
- Body rows may be deleted while the header row and one data row survive.
- Whole columns inserted inside a table become table columns named with the next unused
  `ColumnN`, written into their header cells with the style of the header to their left. Whole
  columns deleted inside a table remove their table columns, along with any filter or sort
  condition on them. Formulas that name such a column show `#REF!`.
- Deleting all cells of a table deletes the table.
- Column edits inside a table that a query fills are refused.
- Calculated-column and totals formulas move like the formulas of the table's cells.

Charts follow too:
- **Series sources:** the `name`, `x-values`, `values`, and `bubble-size` sources on the edited
  sheet rewrite their reference text and resolved ranges. A source whose cells are all deleted
  reads `Sheet1!#REF!` and keeps its cached values, as in Excel. The save replays the shifts onto
  every `f` and `sqref` of chart and `chartex` parts, which moves references the model does not
  hold too (custom error bars, data labels from cells, a linked title), and leaves the rest of the
  part byte-identical.
- **Chart frames:** frames hosted on the sheet move their two-cell or one-cell anchors. A
  move-only frame keeps its extent, and an edge inside a deleted span lands on the first row or
  column after it.
- **Pictures, shapes, and other drawing objects:** the save replays the recorded shifts onto
  their `from`/`to` markers in the drawing part, editing each anchor in place and leaving the rest
  of the part byte-identical. `oneCellAnchor` and `editAs="oneCell"` objects keep their size;
  `editAs="absolute"` and `absoluteAnchor` objects do not move.

References that only the package holds follow as well (`reference_shift.rs`). The save edits the
attribute or text in place and leaves the rest of its part alone:
- row and column page breaks, `protectedRange`, `ignoredError`, `sortState`, scenario input cells, and
  `cellWatch` of the worksheet;
- form-control and OLE-object anchors, their `linkedCell`/`listFillRange` and `fmla*` cells in
  the worksheet, the `ctrlProp` part, and the VML drawing;
- the cell a shape's text is linked to (`textlink`);
- the range of a consolidation (`dataRef`) and of a pivot cache's worksheet source
  (`worksheetSource@ref`), which grows when rows are inserted inside it, and the worksheet of the
  pivot table that a chart shows (`pivotSource`). What becomes of both when worksheets leave the
  workbook is in [copied_worksheets.md](copied_worksheets.md#pivot-tables);
- the cell that a query takes a parameter from (`parameter@cell` of the connections part), and the
  input cells of a what-if data table (`f@r1`, `f@r2`). An input cell that is gone keeps its address
  and gets Excel's mark for that (`del1`, `del2`).

A pivot table (`location@ref`, with the page fields above it) moves as a whole. A shift that would
resize it or cut into it is refused, as Excel refuses it.

Fixed-size (CSE) and dynamic arrays move as a whole when the shift moves all of their cells, and
go when it deletes all of them. The save names a moved fixed-size array's new range. A shift that
would move or delete only part of an array is refused, as Excel refuses it for fixed-size arrays.

The relative parts of a defined name stay, because they are a distance from the cell that uses the
name: `Sheet1!A1048576`, the cell above, is still the cell above after a row is inserted there. Its
absolute parts move, so `Sheet1!$H1` becomes `Sheet1!$I1` when a column is inserted. 3D references
(`Sheet1:Sheet3!A1`) stay too when one worksheet of the span is edited, as in Excel.

Ranges grow, shrink, or move as references do. Ranges and hyperlinks on deleted rows or columns
are removed, and `mergeCells@count` and `dataValidations@count` follow. A merge that loses its first
cell loses the value with it and stays merged, as in Excel, and one that shrinks to one cell is
removed. A selection or pane origin on deleted cells returns to A1. The model's structural
inventory moves with the shift, save checks the worksheet's hyperlink snapshot against the
replayed refs, and a successful save rebases the source XML and clears the record.

A shared-formula group that a whole-axis shift moves, or whose member formulas it rewrites, is
unshared: every member becomes an ordinary formula with its own text (the runtime expands
children from their master at open), retargets like any other formula, and is saved as a plain
`<f>`. Groups the shift neither moves nor rewrites stay shared. A child without expanded formula
text, as in codec-only use, refuses the shift.

The shift is refused atomically, as before, when it would need to rewrite any of:
- a name with a reference that is unqualified, or of which an absolute part would move while the
  other part depends on the cell that uses the name, such as `Sheet1!A$1:A1048576` when a row is
  inserted at the top. Relative print areas and print titles are refused as well when they would move;
- a validation or conditional-format formula on another sheet that would change, or a
  sheet-qualified reference in one to the edited sheet that would move.

It is also refused when it would:
- move or delete part of an array, of a data table, or of a pivot table;
- delete a table's header row or all of its data rows, or change only a part of a table;
- move a chart source in R1C1 form;
- move a sheet that hosts a drawing object whose anchor kind is not two-cell, one-cell, or
  absolute, or a chart frame with a cell-bound absolute anchor.

### Partial Corridors

`Insert`/`Delete` of a partial-width or partial-height range (`B2:C3` shifted down) is a banded
shift: it moves only the cells in the band of columns (or rows) the range spans, from the edited
row (or column) onward, as Excel shifts cells.
- A reference or range moves only when its whole span on the other axis lies inside the band;
  `A1:C9` stays when only `B:C` shift. Whole-row and whole-column references never move.
- Merged cells, validation ranges, comments, notes, and chart series sources inside the band move.
  A band that cuts through a merged range is refused.
- A conditional format, validation, or selection the band cuts through is split, as Excel splits
  it: the part inside the band moves and the parts beside it stay. Parts whose formulas mean
  something else become rules of their own. A band through part of a hyperlink or auto-filter range
  is refused, because a single range cannot hold the split.
- Row heights and column widths stay, because no whole row or column moves.
- Tables, chart frames, pictures, and shapes stay put; a band that reaches one, or a picture or
  shape whose anchor cannot be read, is refused.

The rules live in `office_common::retarget_formula_references` and `StructuralShift`. The
regressions are their unit tests, `partial_corridor_shifts_retarget_formulas_inside_the_band`,
`partial_corridor_shifts_move_worksheet_structure_inside_the_band`,
`structural_shifts_retarget_r1c1_formulas`, `structural_shifts_retarget_r1c1_formulas_and_names`,
`structural_shifts_retarget_conditional_format_and_validation_formulas`,
`whole_column_edits_inside_tables_add_and_remove_table_columns`,
`whole_row_and_column_shifts_retarget_formulas_and_names`,
`whole_row_and_column_shifts_move_worksheet_structure`,
`whole_row_shifts_move_comments_notes_and_hyperlinks`,
`whole_row_shifts_move_chart_sources_and_frames`, `whole_row_and_column_shifts_move_tables`, and
`whole_row_shifts_move_shapes_and_keep_absolute_objects`, and those of
`tests/structural_edits.rs`, with shared formulas pinned by
`whole_row_shifts_unshare_moved_shared_formulas` and
`whole_row_shifts_keep_untouched_shared_formulas_shared`.

## Renamed Worksheets And Cells That Are Cut

`Worksheet.Name` gives a worksheet another name in everything that refers to it: the formulas of
cells, whether ordinary, shared, or array ones, and in A1 or R1C1 form; validations and conditional
formats with their thresholds; the formulas of tables; defined names; the sources of charts; and
the references that only the package holds, as listed above. The new name is quoted where it has to
be. A shared formula stays shared. A 3D reference (`Sheet1:Sheet3!A1`) follows when one of its ends
is renamed. Strings and references to other workbooks stay. So does the place a hyperlink inside
the workbook goes to, as in Excel.

`Range.Cut` with a destination, and a cut that is pasted with all it has, move the cells without
changing what any formula reads:

| Reference | After the cut |
|---|---|
| All of it is cut | it is where the cells are now, with the name of the other worksheet if they went there |
| In a formula that is cut, to cells that stay | it reads the same cells, with the name of their worksheet if the formula left it |
| To a range of which one end is cut and pasted along the range | the range grows or shrinks to the new end, unless that would turn it inside out |
| To a range of which a part in the middle, or a corner, is cut | it stays |
| To cells that are all pasted over | `#REF!` |
| To a range of which cells are pasted over the end and past it | the range ends before them |
| To several worksheets | it stays |

- The two rows about ends follow the cases that Apache POI's `TestFormulaShifter` records as tried in
  Excel 2007.
- A name that belongs to the source worksheet gets the name of that worksheet in a formula that
  leaves it. A relative defined name stays as it is, for it says how far away to look.
- `_xlnm._FilterDatabase` stays, and the other built-in names do not leave their worksheet.
- A shared formula of which one cell changes becomes ordinary formulas. A table whose cells are all
  cut goes with them, and so do its formulas.
- Validations and conditional formats that stay follow like formulas, as long as the reference of
  every cell of the rule does. In rules that are cut, absolute references follow, and relative ones
  are as far away as before.
- Cutting cells of a pivot table, or a part of an array, is refused, and so is cutting the input cell
  of a data table to another worksheet, where the data table could not name it.
- **Another workbook.** Excel would refer from one workbook to the other. The cut is refused when
  something in the workbook refers to the cells, or when they refer to cells that stay. References
  in the destination to cells that are pasted over become `#REF!`.
- Excel offers no other paste after a cut. Those that this runtime allows (values alone,
  `SkipBlanks`, `Transpose`, an operation) move the content and leave the references.

A **transposed** `PasteSpecial` turns relative references over with the cells: a formula that reads
the cell two to the left reads the one two above. References with a `$`, and those to whole rows or
columns, move as in any copy. The formulas of rules follow the same rule.

A worksheet that is **deleted** leaves `#REF!` in all of that:

- `Data!A1`, `SUM(Data!A1:B2)`, `Data!Local`, and `Data!#REF!` each become `#REF!` without the name
  of the worksheet, which is how real files have them. References to its tables do too.
- A 3D reference of which it is one end ends at the next worksheet inside:
  `SUM(Jan:Dec!A1)` becomes `SUM(Feb:Dec!A1)`, and a reference to the last worksheet left is an
  ordinary one. One whose ends both stay is as before.
- The names that belong to it go, and so do the parts that only it needs (its tables, printer
  settings, pictures, controls), with their content types.
- A new worksheet that gets the name of the deleted one is another one. Nothing refers to it.

A name states its worksheet by the place (`localSheetId`). When worksheets are added, moved, or
deleted, the names are written again with the new places.

Changes are recorded in their order (`WorkbookState::reference_changes`), shifts among them, and the
save replays them onto the parts that keep their source text. The rules live in
`office_common::moves` and `excel_model::reference_changes`; the regressions are the tests of the
first, `crates/excel-runtime/src/tests/moved_references.rs`, and `sheet_copies.rs` beside it. The
sweep stage `moveReferences` renames and cuts in real files and requires every formula to give what
it gave before.

Not confirmed against Excel: what a transposed paste makes of references with one `$`, and that
relative references of a rule that is cut keep their distance.

## Remaining Boundaries

- Built-in `_xlnm.` names evaluate as ordinary names; their print and filter meaning outside
  formulas is not derived from them.
- Constant external names and 3D spans into external workbooks are not read from the link cache.
