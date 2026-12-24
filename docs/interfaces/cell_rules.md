# Validation and Conditional Formats

How a program reads and changes the rules of cells: what may be entered (`Range.Validation`) and
what cells look like while a condition holds (`Range.FormatConditions`). Both kinds of rules have
ranges and formulas that move, copy, and save alike.

## Members

| Object | Members |
|---|---|
| `Validation` | `Add`, `Modify`, `Delete`; `Type`, `AlertStyle`, `Operator`, `Formula1`, `Formula2`, `Value`; `IgnoreBlank`, `InCellDropdown`, `ShowInput`, `ShowError`, `InputTitle`, `InputMessage`, `ErrorTitle`, `ErrorMessage`, `IMEMode` |
| `FormatConditions` | `Count`, `Item`, `Delete`, `Add`, `AddColorScale`, `AddDatabar`, `AddIconSetCondition`, `AddTop10`, `AddAboveAverage`, `AddUniqueValues` |
| every rule | `Type`, `Priority`, `StopIfTrue`, `AppliesTo`, `PTCondition`, `ScopeType`, `Delete`, `SetFirstPriority`, `SetLastPriority`, `ModifyAppliesToRange` |
| rules that format | `NumberFormat`, `Font`, `Interior`, `Borders` |
| `FormatCondition` | `Modify`, `Formula1`, `Formula2`, `Operator`, `Text`, `TextOperator`, `DateOperator` |
| `Top10`, `AboveAverage`, `UniqueValues` | `Rank`, `Percent`, `TopBottom`; `AboveBelow`, `NumStdDev`; `DupeUnique`; `CalcFor` reads |
| `ColorScale` | `ColorScaleCriteria`: `Type`, `Value`, `Index`, `FormatColor`; `Formula` |
| `Databar` | `MinPoint`, `MaxPoint`, `BarColor`, `BarFillType`, `BarBorder`, `NegativeBarFormat`, `AxisColor`, `AxisPosition`, `Direction`, `PercentMin`, `PercentMax`, `ShowValue`, `Formula` |
| `IconSetCondition` | `IconSet`, `IconCriteria`: `Type`, `Value`, `Operator`, `Icon`, `Index`; `PercentileValues`, `ReverseOrder`, `ShowIconOnly`, `Formula`; `Workbook.IconSets` |
| `Range.DisplayFormat` | reads what a cell shows with its rules: `Font`, `Interior`, `Borders`, `NumberFormat`, and the other [format members](cell_formats.md) |

A change is made whole or not at all. The state is in `excel-model/src/rules.rs`, `validations.rs`,
and `conditional_formats.rs`; the members are in `excel-runtime/src/dispatch/validation.rs`,
`conditional_formats/`, and `formats/displayed.rs`.

## Both Kinds

- **Formulas** read and write with an equals sign. As in Excel, their relative references start from
  the active cell. The file has them from the first cell of the rule, the upper left corner of the
  box around its ranges.
- **Values are those of the last calculation.** Asking whether a rule holds does not calculate the
  cells that it names.
- **Edits.** Ranges move with their cells. When the first cell of a rule goes, its formulas start
  from the next one. A band that cuts through a rule splits it, and parts whose formulas mean
  something else become rules of their own.
- **Copies** bring rules along, and replace those at the destination:

| | Validation | Conditional formats |
|---|---|---|
| `Copy`, `xlPasteAll` and its variants, `FillDown` and the other fills | yes | yes |
| `xlPasteValidation` | yes | |
| `xlPasteFormats` | | yes |
| values, formulas, comments | | |
| `Cut` | moves | moves |
| `Clear` | clears | clears |
| `ClearFormats` | | clears |
| `ClearContents`, sorting | | |

- A copied rule joins the rule it comes from when both mean the same, so that copies do not pile up.
- In another workbook, what a rule says about the first one [becomes a
  link](copied_worksheets.md#cells-that-go-to-another-workbook).
- **Names and cuts.** Formulas and thresholds follow a renamed worksheet and
  [cells that are cut](defined_name_evaluation.md#renamed-worksheets-and-cells-that-are-cut).

## Validation

- `Add` needs cells without a validation. The members read what all cells of the range have, and
  fail when the cells differ or have none.
- `Value` tells whether the first cell meets its validation, as if its value were entered now.
- Titles have at most 32 characters, messages and arguments at most 255. A longer list goes into
  cells.
- Lists separate their items with commas, whatever the system uses. `Value` compares typed items
  with regard to case, and those from cells without.
- Setting `Range.Value` does not check the validation. Excel does not check it either.

## Conditional Formats

- `Range.FormatConditions` has the rules that share a cell with the range, by priority. Its
  `Delete` takes the rules off these cells alone; `Delete` of a rule removes it from all cells.
- A new rule comes last and stops those after it. Scales, bars, and icons never stop others.
- `SetFirstPriority` and `Priority` move the other rules, so that every rule keeps its own number.
- Rules can state bold, italic, underline, strikethrough, colors, thin lines, a fill, and a number
  format. Other font members and thicker lines are refused, as in Excel.
- Thresholds of scales take only absolute references into their own worksheet.
- New rules start as Excel's do: a scale from `FF7128` to `FFEF9C`, or over `FFEB84` at the 50th
  percentile from `F8696B` to `63BE7B`; a bar in `638EC6`; three traffic lights at 0, 33, and 67
  percent; the top 10; above average; unique values.

### What a cell shows

- `DisplayFormat` puts the rules that hold over the cell's own format. The first rule that states a
  property wins; the others add what it leaves open.
- An expression holds when it is `TRUE` or a number other than 0. Text and errors do not hold. An
  empty cell compares as 0.
- Numbers compare in 15 significant digits, as with the comparison operators of formulas.
- Color scales fill between their points. Bars and icons are not part of `DisplayFormat`.
- A fill without a color keeps that of the cell.

## What A Save Writes

- An unchanged rule stays as the file has it, with attributes and extensions that the model does not
  know. A shift moves its ranges and references.
- A changed rule is written where it was: in the worksheet, among the extensions (`x14`), or in both
  for data bars, whose parts name each other.
- Rules that name another worksheet, mixed icons, and the icon sets of Excel 2010 go to the
  extensions, with their format beside them.
- Every other format of a rule is an entry in `dxfs`. Entries are only added, and one that is already
  there is used again. An entry that no rule uses any more stays. A stylesheet without any cell
  format gets the default one too, because some readers pass over it otherwise.

## Refused

- `DisplayFormat` where the style of a table or a pivot table may format the cell: these styles are
  not evaluated. A fill that the cell or a rule states is still known.
- `AboveAverage` with `NumStdDev` in `DisplayFormat`: Microsoft does not document which standard
  deviation Excel takes.
- `DisplayFormat` of more than 65,536 cells with rules.
- `ScopeType` and other members of the rules of a pivot table. The rules are kept.
- Rules on more than one worksheet at once.

## Remaining Boundaries

- Whether Excel joins copied rules as described here has not been observed.
- `Worksheet.CircleInvalid` does not exist here. [`Range.SpecialCells`](special_cells.md) finds
  validated cells and those with rules.
- An entry of the stylesheet with a pattern but no colors shows the colors of the cell behind its
  lines. This follows [MS-XLS](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/a1141f1d-f607-45ef-b8dd-4a1f2b27b4f9),
  where each part of a fill can be left open.

Regressions: `crates/excel-runtime/src/tests/validations.rs`, `conditional_formats.rs`, and the
tests beside the readers in `crates/excel-xlsx/src/worksheet`. How real files fare is in the
[compatibility plan](../real_world_compatibility_plan.md#measured-state).
