# Runtime Environment And Calculation Context

Status: synthetic contract (`OOTD-038`/`OOTD-039`/`OOTD-047`). Desktop Excel evidence has not been
captured for any row below.

Formula evaluation does not read ambient process state. The host supplies a
`RuntimeEnvironment`, and every calculation cycle evaluates against one `CalcContext` derived from
it.

## RuntimeEnvironment

`ExcelRuntime::environment()` returns the active environment and
`ExcelRuntime::set_environment(environment)` replaces it.

| Field | Meaning | Default |
| --- | --- | --- |
| `clock` | `RuntimeClock::System` reads the host clock; `RuntimeClock::Fixed(instant)` reports one instant | `System` |
| `utc_offset_minutes` | Offset added to the clock reading to obtain workbook-local time | `0` (UTC) |
| `random_seed` | Seed of the session random stream; `None` seeds once from the system clock | `None` |
| `locale` | `RuntimeLocale`: decimal separator, digit-group separator, `RuntimeDateOrder` for numeric dates, and `RuntimeLanguage` for [what number formats show](cell_text.md#languages) | en-US (`.`, `,`, month/day/year, English) |

`set_environment` restarts the session random stream from the new environment's seed, so the same
seed and the same sequence of calculations reproduce the same random values.

## CalcContext

One context is opened per calculation cycle:

- `Application.Calculate`, automatic recalculation, and `calculate_workbook_with_report` open one
  context per workbook, shared by all of its worksheets;
- `Worksheet.Calculate` and `Range.Calculate` open one context for that sheet or range;
- `Application.Evaluate`, `Worksheet.Evaluate`, and `Application.WorksheetFunction` open one
  context per expression.

The context captures:

- **Clock:** one reading of the environment clock, shifted by `utc_offset_minutes` and converted
  to a serial in the workbook date system (1900, or 1904 when `Workbook.Date1904` is true, which
  subtracts 1,462 days). `NOW()` returns that serial and `TODAY()` its floor, so every cell in one
  cycle observes the same instant. A clock reading before the Unix epoch yields `#NUM!`.
- **Entered text:** a date without a year that a macro writes to a cell, or that `DATEVALUE` reads, is
  in the year of `clock`. The `Local` members of `Range` read numbers and dates in `locale`
  ([Text written into cells](entered_text.md)).
- **Date system:** every calendar conversion (`DATE`, `DATEVALUE`, `VALUE` date text, `YEAR`/
  `MONTH`/`DAY`, `WEEKDAY`/`WEEKNUM`/`ISOWEEKNUM`, `EDATE`/`EOMONTH`, `WORKDAY`/`NETWORKDAYS` and
  their `.INTL` forms, `DATEDIF`, `YEARFRAC`, `DAYS360`, `TEXT` date formats, and the coupon and
  day-count financial functions) goes through one `DateSystem`. In the 1904 system a serial is the
  1900 serial minus 1,462 days, negative serials and dates before 1904-01-01 are `#NUM!`, and
  serial differences are unchanged.
- **Locale:** `VALUE`, `DATEVALUE`, and text-to-number coercion read digits with the locale's
  decimal and group separators and numeric dates in its date order. A four-digit leading year
  always reads year/month/day, and `.` separates date parts only when it is not the decimal
  separator. When `Application.UseSystemSeparators` is false, `Application.DecimalSeparator` and
  `ThousandsSeparator` replace the locale's separators for the cycle.
- **Random stream:** `RAND`, `RANDBETWEEN`, and `RANDARRAY` draw from the session stream held by
  the runtime. The context works on a copy and the runtime stores the advanced state when the
  cycle ends, so consecutive cycles continue one deterministic sequence. Draws made while `Find`
  inspects formula results are discarded.

## Outside Calculation

New [threaded comments](links_and_notes.md#threaded-comments) take their date from `clock`, in UTC,
and their identifiers from `clock` and `random_seed`. `CommentThreaded.Date` adds
`utc_offset_minutes`. They draw nothing from the random stream.

The regressions are in `crates/excel-runtime/src/tests/runtime_environment.rs`.

## Remaining Boundaries

- The offset is fixed; daylight-saving transitions and named time zones are the host's
  responsibility.
- The locale covers text-to-number and text-to-date coercion, the separators of formatted numbers,
  and what number formats show ([Cell text](cell_text.md#languages)). List separators in
  `FormulaLocal` and function names are not localized.
- `ISOWEEKNUM` still rejects serial 0, which is 1904-01-01 in the 1904 system.
