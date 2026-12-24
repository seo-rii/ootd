# Binary Workbook Contract

Excel writes workbooks in two binary formats: `.xlsb` since 2007, and `.xls` before. OOTD opens both
and saves them as `.xlsx` or `.xlsm`. It writes neither of the two. Workbooks of Excel 95 and before,
which have other records, are refused.

## How It Works

The crate `excel-binary` translates a binary workbook into a package of the XML format when it is
opened, which the codec loads like any other. So every feature of the runtime works with these
workbooks, and no other crate knows about records.

A `.xlsb` file is a package with the same parts and relationships as `.xlsx`. Where `.xlsx` has
elements, it has records. Each such part is translated, and the others (drawings, charts, the theme,
macros, pictures, custom XML) are taken over as they are.

A `.xls` file is a compound file with one stream of records for the whole workbook. Excel 2007 made
the records of `.xlsb` from them, with wider numbers for rows and columns. The translation takes the
same way: it widens each record and puts them into the parts of a `.xlsb` package, which only exists
in memory, and that is translated as above. So both formats share the code for formulas, formats,
rules, and settings.

The formats follow
[MS-XLSB](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/acc8aa92-1f02-4167-99f5-84f9f676b95a)
and
[MS-XLS](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/cd03cb5f-ca02-4934-a391-bb674cb8aa06).
Where files from Excel and the specifications disagree, the files count. That was so for the runs of
phonetic text, for the start of a conditional format, which has eight more bytes, and for the bit
that hides the values behind data bars, which means the opposite.

| Content | `.xlsb` | `.xls` |
|---|---|---|
| Cells, shared strings with fonts, all kinds of formulas (shared, array, dynamic array, data table) | translated | translated |
| Formats, named styles, table styles, colors | translated | translated, with the colors and themes that Excel 2007 adds |
| Rows, columns, merges, views, panes, protection, scenarios, page setup, breaks, headers | translated | translated |
| Names, external links with what they remember | translated | translated |
| Conditional formats, validations, filters, links, notes | translated | translated |
| Macros, custom XML | taken over | taken over |
| Properties of the document | taken over | translated |
| Tables, sparklines, connections, query tables | translated | left out; Excel 2003 had no sparklines |
| Pictures, shapes, controls, embedded objects, pictures behind the cells and in headers | taken over | translated, see below |
| Charts, chart sheets | taken over | translated, see below |
| Pivot tables and their caches | translated, see below | translated, see below |
| Slicers, timelines, saved views of users, web publishing, consolidation, cube metadata, ranges that only some users may edit, the history of changes | left out | left out |
| Digital signatures | kept, so that the workbook is saved [once they are deleted](digital_signatures.md) | left out |
| Smart tags, `x14ac` row and column hints, the calculation chain | dropped without a word: Excel no longer uses them or makes them again | the same |

- Formulas are written from their tokens as the user typed them, with their spaces and line breaks.
  Functions of later versions keep the prefixes that `.xlsx` has too (`_xlfn.`). A name of the
  workbook that a name of the worksheet hides is written as `[0]!Name`.
- A name of an `.xls` that is a cell in the larger sheets of later versions, such as `TAX2010` or `On2`,
  gets a `_` in front, in the formulas too. Excel does the same when it converts such a workbook.
- A formula that cannot be written, because it has an unknown token or names a table that is gone,
  is left out. The cell keeps its value.
- A workbook with a VBA project or a macro sheet is treated as `.xlsm`, any other as `.xlsx`. A
  sheet without a number, or with that of another, gets a new one.
- An encrypted `.xlsb` is decrypted first; see [Encrypted workbooks](encrypted_ooxml.md). In an
  encrypted `.xls` only the records are encrypted: with RC4 as Excel 97 did it, with RC4 of the
  CryptoAPI, or with the XOR obfuscation of Excel 95. All three are read. What is saved is encrypted
  with the same password in the way of today.

Some things are particular to `.xls`:

- Whole rows and columns, which had 256 columns and 65,536 rows, are whole rows and columns again.
- Excel 2007 writes what Excel 2003 did not know into additional records, which are read too. Colors
  among them count only while a checksum says that the formats they belong to are still the same: a
  program that does not know them can have changed those.
- Excel 2003 applied only the first conditional format that fits, so rules without additional
  records get `stopIfTrue`.
- A sheet name with more than 31 characters, which some programs write, is shortened. Formulas refer
  to sheets by number, so they follow.
- Texts of the document properties are read with the code page that they name.

### Drawings of `.xls` Files

A sheet has its shapes twice: how they look, as
[MS-ODRAW](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-odraw/8560795e-7759-4745-838f-f7f2ef2f1872)
describes it for all Office programs, and what the sheet knows of them, such as macros and linked
cells. Both together become what Excel 2007 writes for them:

- Shapes, lines, connectors, groups, and pictures become DrawingML, with their fills, lines,
  shadows, texts, links, and macros. The preset forms have the handles of DrawingML; a form that
  somebody drew keeps its points. Pictures are written as they are, but for bitmaps, which get the
  head of a file, and compressed metafiles, which are unpacked.
- Controls, embedded objects, ActiveX controls, and the boxes of notes become VML, which is what
  Excel still uses for them. Their data become parts of the package.
- A control or an object in a group cannot be in one there. It is taken out and stands where it
  stood. This is listed.
- An object whose data are missing is still a picture. This is listed.
- Excel 2007 stores another description of some shapes with them, for itself. It is not read: a
  program that does not know it can have changed the shape.
- The buttons of filters, which Excel 2003 stores as shapes, are left away: Excel draws them itself.
- Listed are also handles that have no counterpart, so that a shape looks different, and shapes
  without a place on the sheet.

### Charts of `.xls` Files

A chart is a stream of records inside of that of its sheet, or the whole sheet. It becomes a
DrawingML chart, which is what Excel 2007 writes for it:

- All kinds of charts, also several in one, with their series, axes, titles, labels, legends, trend
  lines, error bars, data tables, and views of charts with a depth. The values that the chart had when
  it was saved come along, so it is the same before the workbook is calculated.
- What Excel chose itself (colors of series, markers, lines, and fills) is written out for charts
  that Excel 2003 or before saved, because later versions choose otherwise. The palette of the
  workbook counts.
- Excel 2007 and later versions add how each part looks in XML. That is taken over if one of them
  saved the workbook last, and not if an older one did, which can have changed the chart without
  knowing it.
- Series are drawn in the order of their records. The number in their format chooses the automatic
  colors, whatever the specification says about it: files from Excel and LibreOffice agree on that.
- Three or four lines that are joined from the highest to the lowest one are a stock chart, as they
  are for Excel.
- Shapes in a chart stay in it. Controls and embedded objects in a chart are left out and listed.
- A label of a point that somebody moved in a version before 2007 stands at its usual place, for the
  old format says where it is in units that only a drawn chart has.

### Pivot Tables

A pivot table shows data from a cache, which has its own copy of them. In a `.xls`, the cache stands
in a stream of its own beside the workbook, and in both formats several tables can share one.

- Tables come with their fields, items, captions, lines, subtotals, orders, formats, and styles, and
  caches with the kinds of values that their fields have, groups of numbers, dates, and items,
  calculated fields and items, and all records. They are not calculated again: the cells show what
  they showed.
- The data can come from cells or a name of this workbook or of another one, or from several ranges
  that are put together. A `.xlsb` can also name a connection.
- The data of a multidimensional server, and those that a `.xls` got from a database, are not
  translated. Such a cache is left out with its tables, whose cells stay as they are. This is
  listed, as it is for a table or a cache that is damaged.
- Of a `.xls`, two things that Excel 2007 stores with tables are left out and listed: filters by
  labels, values, or dates, and to which part of a table a conditional format belongs. The items
  that a filter hides stay hidden. That a chart belongs to a pivot table is listed too; the chart
  itself is translated.
- Which part of a table was selected is not kept.

## What Is Left Out Is Said

`ExcelRuntime::left_out_when_opened` lists everything that the workbook had in its file and has no
longer: `tables, whose cells stay as they are`,
`the formula of Sheet1!A1: it has the token 02`. The list is empty for `.xlsx` files and for most
binary ones.

As long as it is not empty, every save fails with `InvalidState` and names what would get lost,
unless `Application.DisplayAlerts` is `False`. Excel would ask here, and nobody can answer. After
the workbook was saved, it is a workbook of the new format, and the list is empty.

Damage is handled by what it hits:

- A workbook, sheet, style, or text part that breaks off or contradicts itself is refused with
  `Parse`. So are links between them that lead nowhere.
- A table, a note, a rule, a view, or a setting that is damaged is left out and listed. So is a
  single damaged record of a `.xls` file, such as one cell or one format. A stream that ends within a
  record is refused.
- Reading is bounded: a count is checked against the bytes that are there before anything is
  allocated, and formulas have at most 16,384 bytes.

## The Object Model

| Member | Behavior |
|---|---|
| `Workbooks.Open` | Opens a `.xlsb` or `.xls` file by its content, whatever its name is |
| `Workbook.FileFormat` | `50` (`xlExcel12`) or `56` (`xlExcel8`) until the workbook is saved in another format |
| `Workbook.Save`, `SaveCopyAs` | Fail with `Unsupported`: the binary file is never overwritten |
| `Workbook.SaveAs`, `Close` with a file name | Write `.xlsx` or `.xlsm`. The name says which, or `FileFormat` does. `50`, `56`, a name that ends in `.xlsb` or `.xls`, and a name without an extension fail with `Unsupported` |

Hosts that work with bytes open these files like others. `OpenWorkbookSpec::format_hint` can be
`FileFormat::Xlsb` or `FileFormat::Xls`; `SaveWorkbookSpec::format` cannot.

## Evidence

`crates/excel-binary/tests/sample/mod.rs` puts a `.xlsb` workbook together record by record, with
formulas, a table, a note, rules, and settings, and `tests/old_sample/mod.rs` does the same for
`.xls`. LibreOffice opens both. The tests compare their translation with the XML that is expected,
cut them off at many places, and change their bytes: nothing may panic. Drawings, charts, and pivot
tables (`tests/old_drawings`, `tests/old_charts`, `tests/old_pivots`, `tests/pivots`) and the tokens
of formulas have tests of their own.

**`.xlsb`.** The corpus has 82 files from calamine, pandas, Apache POI, and LibreOffice. 76 open;
five are damaged on purpose, and nobody knows the password of one. All 76 can be saved, edited, and
recalculated. Of 2,170 formulas, 2,165 give what Excel stored. Two do not: one intersects with a
union, and one names a worksheet of another workbook that does not exist, where Excel gives `#REF!`
and OOTD gives 0. Three call functions that do not exist. What the translation gives has no error
against the ECMA-376 schemas, and openpyxl opens it. LibreOffice reads 73 of the files and of their
translations. In 53 it shows the same cells, formats, rules, notes, shapes, names, and filters. In
the other 20 it reads the source differently: it leaves names and names of functions out, refreshes
pivot tables, looks for linked workbooks beside the file, keeps no format of cells with TRUE and
FALSE, gives shapes other sizes, and in one file finds nothing at all.

Three of the files have pivot tables, all of which are translated.

**`.xls`.** There are 820 files, from the same sources. 738 open, and all of them can be saved,
edited, and recalculated. Of the others, 24 are from Excel 95 or before, 24 are no workbooks but web
pages, texts, or encrypted blobs with that name, 33 are damaged, most of them on purpose, and nobody
knows the password of one. Six files are encrypted, in all three ways, and the other five open.

- Something is left out of 41 of them: in a few files what else the table above names, or something
  damaged. Shapes without a place are in three, handles without a counterpart in two, and groups with
  controls in three.
- 84 files have drawings besides notes. What is written for them are 236 pictures, 1,530 shapes and
  lines, 124 groups, 247 controls, and 125 embedded objects and ActiveX controls. The VML has no
  error against its schema either. LibreOffice finds at least as many shapes in each translation as
  in its source, but for groups and texts within charts and embedded documents, which it opens in a
  `.xls`, and for a picture in one damaged file. The pages of 23 files were compared by eye.
- 40 files have 115 charts with 314 series, and 35 of the charts are sheets of their own. LibreOffice
  drew them from the source and from the translation, and the pictures were compared by eye. They show
  the same, but for what LibreOffice reads in only one of the two formats: data tables, moved labels,
  formats that later versions added, number formats of dates and labels, and charts without a height.
- 19 files have pivot tables. Those of 18 are translated: 23 tables, whose items have the same order,
  names, and marks as in the source. The other file is damaged and lacks the data of its tables. Five
  of the files have a twin that Excel 2016 wrote in the XML format. The caches and tables are the
  same as there, but for the numbers of the caches and what Excel 2010 and later versions add.
  No stage of the sweep fails for any of the 19 files or for the three `.xlsb` files. They copy,
  move, and delete the sheets with the tables too.
- They have 100,080 formulas. 91,697 give what the file stored. 5,477 others are in four files
  whose values other programs left, are out of date, or come from functions with French arguments.
  Most of the 355 left are values that LibreOffice stored, which rounds and counts days in its own way,
  results of functions in a language or with a currency that is not known here, and random numbers.
  1,524 read other workbooks, 915 change with the time, and 52 are in circles.
- What the translation gives has no error against the schemas. 38 files of POI have a twin in the
  XML format: cells, formulas, formats, rules, names, and page setups are the same, but where the
  twins themselves differ, and but for `[0]!Name`, which is written as `Name`.
- LibreOffice read 695 of the files and of their translations. In 459 it shows the same. The other
  236 were looked through by kinds of differences: it adds names for filters, applies the format of
  a row to cells that say nothing of their own, reads the 56 colors where Excel 2007 added exact
  ones, writes names of functions in other ways, and calculates outdated values again. One of them
  was an error of the translation, and is corrected: references to other sheets in rules.
- Random damage in 40 copies of each smaller file led to an error or a workbook, and never to a
  panic.
