# Source Tolerance And Source Defects

Workbooks written by Excel itself and by other producers carry spellings and small inconsistencies
that Excel opens without repair. Refusing them would refuse a large share of real files. This
contract lists what OOTD accepts, and how it keeps the strict guarantees of the other contracts:

- an accepted spelling has exactly one meaning, so nothing is guessed or discarded;
- the source bytes stay in the package, and a save that does not touch a part writes them back;
- an inconsistency found at load is recorded as a **source defect**. A save may keep it, and
  still refuses every inconsistency that was not in the source.

The accepted forms were selected with `excel-oracle corpus-sweep` over public corpora of real
files (`docs/test-protocols/real_file_corpus_sweep.md`). No corpus file is stored in this
repository; the regressions rebuild each form synthetically.

## Source Defects

`OpcPackage::record_source_defect(key)` stores an inconsistency under a caller-chosen key and
`has_source_defect(key)` answers whether the source had it. `inherit_source_defects` carries them
to a package that is read back from this package's own serialization.

| Defect | Save behavior |
|---|---|
| `Override` without a part, part without a content type | kept; new ones are `InvalidState` |
| internal relationship without its target part (Excel writes `NULL` theme-image targets) | kept while relationship part, ID, and target are unchanged |
| cell style without a `cellXfs` entry | kept for the style indices the source used |
| drawing objects that share a non-visual ID | kept for the drawing and ID the source used |
| stylesheet references, counts, duplicate names, or number formats that do not agree | reported by the summary; a save compares the whole summary, so it cannot add one |

## Package Spellings

- An XML part may begin with a UTF-8 byte order mark. Part bytes are held without it, because XML
  offsets do not count it, and serialization writes it back.
- ZIP entry names may use `\`, which Windows producers write for `/`.
- Custom XML data, legacy VML drawings, and document properties stay opaque when they are not
  well-formed XML. Every other XML part must be well formed. A legacy VML drawing that is not
  well formed has no summary, so row and column edits on its worksheet are `Unsupported`.
- An entity or character reference (`&gt;`, `&#65;`) is part of the text around it in every parser:
  defined names, comments, drawings, and preserved elements.
- An internal relationship target that starts with `#` is a workbook location, not a part.
- A `..` segment above the package root stays at the root, as RFC 3986 resolves it, for the
  package's own relationships. Absolute targets that escape the root are still refused.
- A relationships part is rewritten only when its relationships change, not when they would only
  be spelled differently.

## Worksheet Spellings

The strict cell parser runs first. Only when it refuses a worksheet does the codec rewrite the
following spellings into the canonical form and parse again. The package part keeps its source
bytes until a cell edit rewrites the worksheet.

- A `row` or `c` without a coordinate takes the one after its predecessor.
- An empty `s` attribute and an empty `v` element are absent.
- Whitespace around a typed value is not part of it, and `TRUE`/`FALSE` are booleans.
- An `inlineStr` cell that has only a `v` holds that text; one that has both holds its `is` item.
- A time without a date (`t="d"`) is the matching day fraction.

Coordinates that contradict each other, repeated coordinates, unknown cell types, and values that
do not match their type are still refused.

## Workbook Records

- A `sheet` record with an empty `r:id` is a module sheet kept from an Excel 95 workbook. It stays
  in the part, counts for `localSheetId`, and has no worksheet in the model.
- An international macro sheet (`xlIntlMacrosheet`) loads as a macro sheet.
- An empty `tableParts` element declares no table.
- A cell style may go without a `name`, which the schema leaves optional. Hancom Office writes its
  normal style so.
- `mc:AlternateContent` in the stylesheet stands for what is in its `Fallback`, because OOTD knows
  none of the extensions a `Choice` requires. Hancom Office wraps fonts and cell formats this way.
  The part itself keeps both.
- A Strict workbook may use the Transitional VML relationship type, because VML has no Strict form.
- A Strict workbook may have plain numbers for percentages in its drawings, as Excel 2010 and 2013
  write them, and Transitional drawings, themes, and property parts. See
  [Strict And Transitional OOXML Dialects](ooxml_dialect.md).
