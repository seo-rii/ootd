# Formula File Grammar

Status: synthetic contract (part of `OOTD-076`/`OOTD-077`). Desktop Excel evidence has not been
captured for any row below.

SpreadsheetML stores cell formulas in a file grammar that differs from the grammar users type.
The model (`CellData.formula`, `Range.Formula`, and evaluation) always holds the typed grammar. The
XLSX codec converts at the package boundary in `crates/excel-xlsx/src/worksheet/formula_grammar.rs`.

| Typed grammar | File grammar |
| --- | --- |
| `XLOOKUP(…)` and every other post-2007 function | `_xlfn.XLOOKUP(…)` |
| `FILTER(…)`, `SORT(…)` | `_xlfn._xlws.FILTER(…)`, `_xlfn._xlws.SORT(…)` |
| `LET(x,1,x+1)`, `LAMBDA(v,v*2)` parameters | `_xlpm.x`, `_xlpm.v` |
| `BYROW(A1:B3,SUM)`, `GROUPBY(A1:A9,B1:B9,HSTACK(SUM,MAX))` | `_xleta.SUM`, `_xleta.MAX` for the functions given by their name |
| `@A1:A10`, `@(A1:A2+1)` | `_xlfn.SINGLE(A1:A10)`, `_xlfn.SINGLE(A1:A2+1)` |
| `D1#`, `'My Sheet'!D1#` | `_xlfn.ANCHORARRAY(D1)`, `_xlfn.ANCHORARRAY('My Sheet'!D1)` |

## Rules

- `ECMA.CEILING`, `ISO.CEILING`, `NETWORKDAYS.INTL`, and `WORKDAY.INTL` are saved without a prefix,
  as Excel does. A file that has them with `_xlfn.` is still read.
- Only function names in the codec's future-function list are converted. An unknown
  `_xlfn.NAME(…)` stays byte-for-byte in both directions, so functions newer than the list
  survive a round trip.
- A function that another one gets by its name has the prefix `_xleta.` and no `_xlfn.`. Excel shows
  `#NAME?` for one without it. The prefix is written in the last argument of `BYROW`, `BYCOL`, `MAP`,
  `REDUCE`, `SCAN`, and `MAKEARRAY`, the third of `GROUPBY`, and the fourth of `PIVOTBY`, there also
  within `HSTACK` and `VSTACK`, and only for the functions that `is_function_value_name` lists. In any
  other place, and for any other function, the prefix of a file stays part of the text. A defined
  name that is called like one of these functions gets the prefix too when its cell is rewritten.
- String literals, quoted sheet names, and bracketed structured or external references are copied
  verbatim. So `"a@b#c"` and `Table1[@Col]` are never rewritten.
- `LET` names enter scope at their declaration and `LAMBDA` parameters for the whole call. Only
  identifiers inside that scope gain `_xlpm.`, so an outer name that matches a parameter
  elsewhere in the formula is left alone.
- Load converts shared-formula masters, array formulas, data-table formulas, ordinary
  formulas, and defined-name formulas alike. Untouched cells keep their source bytes on save. A rewritten cell converts its
  typed text back, so loading and re-saving file-grammar formulas reproduces them exactly.

The regressions are the unit tests in `formula_grammar.rs` and
`crates/excel-xlsx/src/tests/formula_grammar.rs`.

## Remaining Boundaries

- Data-validation formulas, conditional formats, and chart formulas still keep their file text
  without conversion.

## Runtime Semantics

Before a formula is parsed, the runtime resolves every `@reference` against the evaluating cell:
- a single-cell reference yields itself;
- a one-column reference yields the cell in the formula's row;
- a one-row reference yields the cell in the formula's column;
- any other shape, or a formula with no position (`Application.Evaluate`), becomes `#VALUE!`,
  which `IFERROR` can catch.

`@` before a non-reference operand (`@SUM(…)`) is dropped, because scalar evaluation already yields
one value. Error literals (`#N/A`, `#VALUE!`, `#REF!`, `#DIV/0!`, `#NUM!`, `#NAME?`, `#NULL!`,
`#CALC!`) evaluate to their errors. The regression is
`crates/excel-runtime/src/tests/implicit_intersection.rs`.
