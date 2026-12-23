# Binary Workbook Contract

Excel writes workbooks in two binary formats: `.xlsb` since 2007, and `.xls` before. OOTD opens
`.xlsb` and saves it as `.xlsx` or `.xlsm`. It writes neither of the two. `.xls` is not read yet.

## How It Works

A `.xlsb` file is a package with the same parts and relationships as `.xlsx`. Where `.xlsx` has
elements, it has records. The crate `excel-binary` translates each such part when the workbook is
opened, and takes the others (drawings, charts, the theme, macros, pictures, custom XML) over as
they are. The result is a package of the XML format, which the codec loads like any other. So every
feature of the runtime works with these workbooks, and no other crate knows about records.

The format follows
[MS-XLSB](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/acc8aa92-1f02-4167-99f5-84f9f676b95a).
Where files from Excel and the specification disagree, the files count. That was so for the runs of
phonetic text and for the start of a conditional format, which has eight more bytes.

| Content | State |
|---|---|
| Cells, shared strings with fonts, all kinds of formulas (shared, array, dynamic array, data table) | translated |
| Formats, named styles, table styles, colors | translated |
| Rows, columns, merges, views, panes, protection, scenarios, page setup, breaks, headers | translated |
| Names, external links with what they remember, connections, query tables | translated |
| Tables, filters, orders, conditional formats, validations, sparklines, links, notes | translated |
| Chart sheets, macro sheets, dialog sheets, embedded objects, controls | translated |
| Pivot tables and their caches | left out: the cells stay as they are |
| Slicers, timelines, saved views of users, web publishing, consolidation, cube metadata, ranges that only some users may edit | left out |
| Smart tags, `x14ac` row and column hints, the calculation chain | dropped without a word: Excel no longer uses them or makes them again |

- Formulas are written from their tokens as the user typed them, with their spaces and line breaks.
  Functions of later versions keep the prefixes that `.xlsx` has too (`_xlfn.`). A name of the
  workbook that a name of the worksheet hides is written as `[0]!Name`.
- A formula that cannot be written, because it has an unknown token or names a table that is gone,
  is left out. The cell keeps its value.
- A workbook with a VBA project or a macro sheet is treated as `.xlsm`, any other as `.xlsx`. A
  sheet without a number, or with that of another, gets a new one.
- An encrypted `.xlsb` is decrypted first; see [Encrypted workbooks](encrypted_ooxml.md).

## What Is Left Out Is Said

`ExcelRuntime::left_out_when_opened` lists everything that the workbook had in its file and has no
longer: `pivot tables, whose cells stay as they are`,
`the formula of Sheet1!A1: it has the token 02`. The list is empty for `.xlsx` files and for most
`.xlsb` files.

As long as it is not empty, every save fails with `InvalidState` and names what would get lost,
unless `Application.DisplayAlerts` is `False`. Excel would ask here, and nobody can answer. After
the workbook was saved, it is a workbook of the new format, and the list is empty.

Damage is handled by what it hits:

- A workbook, sheet, style, or text part that breaks off or contradicts itself is refused with
  `Parse`. So are links between them that lead nowhere.
- A table, a note, a rule, a view, or a setting that is damaged is left out and listed.
- Reading is bounded: a count is checked against the bytes that are there before anything is
  allocated, and formulas have at most 16,384 bytes.

## The Object Model

| Member | Behavior |
|---|---|
| `Workbooks.Open` | Opens a `.xlsb` file by its content, whatever its name is |
| `Workbook.FileFormat` | `50` (`xlExcel12`) until the workbook is saved in another format |
| `Workbook.Save`, `SaveCopyAs` | Fail with `Unsupported`: the binary file is never overwritten |
| `Workbook.SaveAs`, `Close` with a file name | Write `.xlsx` or `.xlsm`. The name says which, or `FileFormat` does. `50`, a name that ends in `.xlsb`, and a name without an extension fail with `Unsupported` |

Hosts that work with bytes open these files like others. `OpenWorkbookSpec::format_hint` can be
`FileFormat::Xlsb`; `SaveWorkbookSpec::format` cannot.

## Evidence

`crates/excel-binary/tests/sample/mod.rs` puts a workbook together record by record, with formulas,
a table, a note, rules, and settings. LibreOffice opens it as `.xlsb`. The tests compare its
translation with the XML that is expected, cut it off at every byte, and set every byte to three
other values: nothing may panic. The tokens of formulas have tests of their own.

The corpus has 82 `.xlsb` files from calamine, pandas, Apache POI, and LibreOffice. 76 open; five
are damaged on purpose, and nobody knows the password of one. All 76 can be saved, edited, and
recalculated. Of 2,170 formulas, 2,165 give what Excel stored. Two do not: one intersects with a
union, and one names a worksheet of another workbook that does not exist, where Excel gives `#REF!`
and OOTD gives 0. Three call functions that do not exist. What the translation gives has no error
against the ECMA-376 schemas, and openpyxl opens it. LibreOffice reads 73 of the files and of their
translations. In 53 it shows the same cells, formats, rules, notes, shapes, names, and filters. In
the other 20 it reads the source differently: it leaves names and names of functions out, refreshes
pivot tables, looks for linked workbooks beside the file, keeps no format of cells with TRUE and
FALSE, gives shapes other sizes, and in one file finds nothing at all.
