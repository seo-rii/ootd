# Strict And Transitional OOXML Dialects

The dialect of a workbook is what its package says. OOTD does not infer Strict from a file extension,
and does not convert a workbook by changing only its content type.

## Detection Contract

The codec resolves three independent signals before parsing workbook state:

1. the exact package-root `officeDocument` relationship type;
2. the discovered workbook root namespace;
3. the discovered workbook part's resolved content type.

The relationship and workbook namespace must identify the same dialect. Exactly one recognized
Strict or Transitional `officeDocument` relationship may exist. Mixed, duplicate, unknown, or
missing signals fail before a workbook model is returned.

| Dialect | Workbook namespace | Relationship base |
|---|---|---|
| Transitional | `http://schemas.openxmlformats.org/spreadsheetml/2006/main` | `http://schemas.openxmlformats.org/officeDocument/2006/relationships` |
| Strict | `http://purl.oclc.org/ooxml/spreadsheetml/main` | `http://purl.oclc.org/ooxml/officeDocument/relationships` |

Transitional main content types map to `Xlsx`, `Xlsm`, `Xltx`, or `Xltm`. Strict workbooks accept
both the ECMA Strict `application/vnd.openxmlformats-officedocument.spreadsheetml.main+xml` value
and Excel's `...spreadsheetml.sheet.main+xml` value, and map them to `StrictXlsx`. Strict templates
cannot be represented by the current `FileFormat` enum, and macro-enabled content types cannot be
combined with the Strict relationship dialect; both combinations return `Unsupported`. Unknown
main content types return a parse error instead of falling back to XLSX/XLSM.

## Translation

The codec works on one dialect only. When a Strict package is opened, its parts are translated to the
Transitional form, and when it is saved they are translated back. Everything between the two, from
cells to charts and pivot tables, knows only Transitional names. `LoadedXlsxWorkbook::package` holds
the translated package; `detected_format` says `StrictXlsx`.

What is translated, in the parts whose content type is XML and in relationship parts:

- the names of namespaces and relationship types, in `xmlns`, `Type`, and `uri` attributes. The two
  dialects name them by one rule: `http://purl.oclc.org/ooxml/<family>/<rest>` is
  `http://schemas.openxmlformats.org/<family>/2006/<rest>`, apart from `extendedProperties` and
  `customProperties`, which the Transitional form writes with a hyphen;
- percentages of DrawingML and of charts, which the Strict schemas write as `75%`, and the Transitional
  ones as `75000` or `75`;
- the main content type, where the package has the one of ECMA-376.

VML, dialog sheets, and custom toolbars have no Strict form. Their names stay as they are in both
directions. Text and formulas are never touched.

A part that has not changed gets its own bytes back, so a workbook that is opened and saved is the
same. A part that has changed keeps its way of writing percentages: Excel 2010 and 2013 write plain
numbers into Strict DrawingML, later versions write `%`, and all of them write plain numbers into
charts. New parts are written as later versions of Excel write them.

## Relationship Contract

Relationship types that the codec knows must be those of the dialect of the package, and no part may
have the SpreadsheetML namespace of the other one. A package that mixes them does not open. A
Transitional theme, drawing, or property part in a Strict package is read, and keeps its names.
Unknown vendor relationship types remain opaque unless a typed owner requires them, so lossless
preservation does not turn into suffix-based type guessing.

Shared strings are resolved from the workbook relationship graph and may live at a nonstandard
part URI. The fixed `xl/sharedStrings.xml` stands in for packages that omit the relationship.

## Saving

- `Save`, `SaveAs` with the same format, and `.xlsx` paths without a format keep a Strict workbook
  Strict, with every edit that a Transitional workbook takes.
- `SaveAs` with a Transitional format, such as `xlOpenXMLWorkbook`, writes the translated package. The
  attributes `conformance` and `dateCompatibility`, which only the Strict schema knows, go away. A cell
  with an ISO date (`t="d"`) stays one, for both schemas have them.
- A Transitional workbook cannot be saved as a Strict one, and neither can `.xlsb`, `.xls`, or
  macro-enabled workbooks. That returns `Unsupported` before output.
- Worksheets copied between workbooks of both dialects take the dialect of the workbook they go to. A
  new workbook made from a worksheet is Transitional.

`supports_format` continues to report `false` for `StrictXlsx`, because it is about formats that any
workbook can be saved in.

## Verification

Synthetic tests make the same edits in a Transitional workbook and in its Strict twin, and compare
the saved packages part by part: inserted and deleted rows and columns under charts and shapes,
renamed, added, copied, and deleted worksheets, chart sheets, moved charts, and calculated cells. They
also cover unchanged bytes, both main content types, copies between the dialects, conversion, and
mixed packages.

Of the files in the [corpus sweep](../test-protocols/real_file_corpus_sweep.md), 23 are Strict, saved by
Excel 2010 to 365 and by other programs. All of them pass every stage, apart from two refusals that
Transitional workbooks have too. Their saved forms were checked for names of the other dialect, and
against the schemas after a separate translation.

The results have not been opened with desktop Excel yet.
