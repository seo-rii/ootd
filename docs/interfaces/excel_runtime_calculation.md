# Excel Runtime Calculation Surface

`excel-runtime` now includes a numeric-first calculation slice inside the main runtime crate.
This is not full Excel parity, but it is no longer accurate to describe the runtime as "load/save only".

## Entry Points

- `Application.Calculate`: recalculates the supported in-cell formulas that a change since the last
  calculation concerns ([which ones](calculation_order.md#what-is-calculated-again)).
- `Application.CalculateFull` and `CalculateFullRebuild`: recalculate all of them.
- `Application.Evaluate`: evaluates a formula expression against the active sheet context.
- `Worksheet.Evaluate`: evaluates a formula expression against the target worksheet context.
- `Range.Formula` / `Range.FormulaR1C1`: stored formulas participate in recalculation through the same evaluator.
  One formula for several cells is meant for the first of them: in the others its relative references
  move along, so `Range("B2:B9").Formula = "=A2*10"` gives each row its own. With several areas, that is
  the first cell of the first area.

## Current Formula Scope

### Core expression support

- arithmetic operators: `+`, `-`, `*`, `/`, `^`, and postfix `%`
- comparison operators: `=`, `<>`, `<`, `<=`, `>`, `>=`
- the `&` text operator
- parentheses and unary sign
- boolean literals: `TRUE`, `FALSE`
- A1 single-cell references
- sheet-qualified A1 references
- in-cell `FormulaR1C1` formulas via conversion to A1 before evaluation

### Math and scalar helpers

- `ABS`
- `INT`
- `ROUND`
- `ROUNDUP`
- `ROUNDDOWN`
- `TRUNC`
- `CEILING`
- `CEILING.MATH`
- `CEILING.PRECISE`
- `ISO.CEILING`
- `FLOOR`
- `FLOOR.MATH`
- `FLOOR.PRECISE`
- `MROUND`
- `QUOTIENT`
- `MOD`
- `SIGN`
- `EVEN`
- `ODD`
- `FACT`
- `FACTDOUBLE`
- `COMBIN`
- `COMBINA`
- `CONFIDENCE` / `CONFIDENCE.NORM`
- `PERMUT`
- `PERMUTATIONA`
- `MULTINOMIAL`
- `POWER`
- `SQRT`
- `SQRTPI`
- `ERF`
- `ERF.PRECISE`
- `ERFC`
- `ERFC.PRECISE`
- `EXP`
- `LN`
- `LOG`
- `LOG10`
- `PI`
- `SIN`
- `COS`
- `TAN`
- `SEC`
- `CSC`
- `COT`
- `ASIN`
- `ACOS`
- `ATAN`
- `ATAN2`
- `ACOT`
- `SINH`
- `COSH`
- `TANH`
- `SECH`
- `CSCH`
- `COTH`
- `ASINH`
- `ACOSH`
- `ATANH`
- `ACOTH`
- `DEGREES`
- `RADIANS`
- `RAND`
- `RANDARRAY`
- `RANDBETWEEN`
- `SEQUENCE`
- `ISEVEN`
- `ISODD`
- `GCD`
- `LCM`
- `SERIESSUM`
- `BITAND`
- `BITOR`
- `BITXOR`
- `BITLSHIFT`
- `BITRSHIFT`
- `DELTA`
- `GESTEP`
- `DECIMAL`
- `ARABIC`
- `ROMAN`
- `BESSELI`
- `BESSELJ`
- `BESSELK`
- `BESSELY`
- `BETA.DIST` / `BETADIST`
- `BETA.INV` / `BETAINV`
- `BIN2DEC`
- `BIN2HEX`
- `BIN2OCT`
- `CONVERT`
- `EUROCONVERT`
- `DEC2BIN`
- `DEC2HEX`
- `DEC2OCT`
- `HEX2BIN`
- `HEX2DEC`
- `HEX2OCT`
- `OCT2BIN`
- `OCT2DEC`
- `OCT2HEX`
- `COMPLEX`
- `IMABS`
- `IMAGINARY`
- `IMARGUMENT`
- `IMCONJUGATE`
- `IMCOS`
- `IMCOSH`
- `IMCOT`
- `IMCSC`
- `IMCSCH`
- `IMDIV`
- `IMEXP`
- `IMLN`
- `IMLOG10`
- `IMLOG2`
- `IMPOWER`
- `IMPRODUCT`
- `IMREAL`
- `IMSEC`
- `IMSECH`
- `IMSIN`
- `IMSINH`
- `IMSQRT`
- `IMSUB`
- `IMSUM`
- `IMTAN`
- `BINOM.DIST` / `BINOMDIST`
- `BINOM.DIST.RANGE`
- `BINOM.INV` / `CRITBINOM`
- `CHIDIST`
- `CHIINV`
- `CHISQ.DIST`
- `CHISQ.DIST.RT`
- `CHISQ.INV`
- `CHISQ.INV.RT`
- `CHISQ.TEST` / `CHITEST`
- `CONFIDENCE.T`
- `F.DIST`
- `F.DIST.RT` / `FDIST`
- `F.INV`
- `F.INV.RT` / `FINV`
- `F.TEST` / `FTEST`
- `FISHER`
- `FISHERINV`
- `FORECAST`
- `FORECAST.LINEAR`
- `FORECAST.ETS`
- `FORECAST.ETS.CONFINT`
- `FORECAST.ETS.SEASONALITY`
- `FORECAST.ETS.STAT`
- `GAMMA`
- `GAMMA.DIST` / `GAMMADIST`
- `GAMMA.INV` / `GAMMAINV`
- `GAMMALN`
- `GAMMALN.PRECISE`
- `EXPON.DIST` / `EXPONDIST`
- `GAUSS`
- `HYPGEOM.DIST` / `HYPGEOMDIST`
- `KURT`
- `FREQUENCY`
- `MDETERM`
- `MINVERSE`
- `MMULT`
- `MUNIT`
- `GROWTH`
- `LINEST`
- `LOGEST`
- `LOGNORM.DIST` / `LOGNORMDIST`
- `LOGNORM.INV` / `LOGINV`
- `NEGBINOM.DIST` / `NEGBINOMDIST`
- `NORM.DIST` / `NORMDIST`
- `NORM.INV` / `NORMINV`
- `NORM.S.DIST` / `NORMSDIST`
- `NORM.S.INV` / `NORMSINV`
- `PHI`
- `POISSON.DIST` / `POISSON`
- `PROB`
- `PERCENTOF`
- `SKEW`
- `SKEW.P`
- `STANDARDIZE`
- `STEYX`
- `T.DIST`
- `T.DIST.2T`
- `T.DIST.RT`
- `T.INV`
- `T.INV.2T`
- `T.TEST` / `TTEST`
- `TDIST`
- `TINV`
- `TREND`
- `WEIBULL.DIST` / `WEIBULL`
- `Z.TEST` / `ZTEST`

Roman numeral notes:

- `ROMAN` supports classic and simplified forms `0` through `4`; omitted form and `TRUE` use classic form, while `FALSE` uses simplified form.
- `ARABIC` accepts classic and simplified Roman numerals, ignores case and surrounding spaces, returns `0` for empty text, and supports a leading negative sign.
- `SERIESSUM` supports scalar or rectangular coefficient inputs and ignores non-numeric cells in coefficient ranges.
- `FISHER` and `FISHERINV` cover the Fisher transformation and its inverse for scalar numeric values.
- `ERF`, `ERF.PRECISE`, `ERFC`, and `ERFC.PRECISE` cover scalar error-function calculations. `ERF` also supports the legacy lower/upper integration form.
- `GAMMALN` and `GAMMALN.PRECISE` return the natural logarithm of the gamma function for positive scalar inputs.
- `BETA.DIST`, `CHISQ.DIST`, `EXPON.DIST`, `F.DIST`, `GAMMA.DIST`, `LOGNORM.DIST`, `NORM.DIST`, `NORM.S.DIST`, `POISSON.DIST`, `T.DIST`, and `WEIBULL.DIST` cover scalar probability and cumulative distribution calculations, with legacy function aliases mapped to the same implementations where their argument shapes match.
- `CHISQ.TEST` / `CHITEST` compare same-shaped observed and expected ranges and return the right-tailed chi-square probability.
- `F.TEST` / `FTEST`, `T.TEST` / `TTEST`, and `Z.TEST` / `ZTEST` cover variance, mean, and z-test probability calculations over numeric arguments and ranges.
- `BINOM.DIST`, `BINOM.DIST.RANGE`, `BINOM.INV`, `HYPGEOM.DIST`, and `NEGBINOM.DIST` cover scalar discrete statistical distribution calculations, including compatibility aliases where Excel exposes them.
- `KURT`, `SKEW`, `SKEW.P`, `PROB`, `PERCENTOF`, `FREQUENCY`, `MDETERM`, `MINVERSE`, `MMULT`, and `MUNIT` cover focused scalar statistical and matrix calculations over numeric arguments and ranges.
- `GAMMA`, `CONFIDENCE.NORM`, `CONFIDENCE.T`, `FORECAST` / `FORECAST.LINEAR`, `FORECAST.ETS*`, and `STEYX` cover scalar gamma, confidence interval, and forecast calculations. The ETS helpers validate Excel's argument shapes and options, sort and aggregate duplicate timeline points, complete missing timeline slots, detect or apply seasonality, and return deterministic forecast, confidence, seasonality, and statistic scalars.
- `LINEST`, `LOGEST`, `TREND`, and `GROWTH` fit one or several variables, in columns or in rows, with or without a constant (`calc/regression.rs`). They return all coefficients and statistics, or a value for each new x, as an array. A variable that the others already explain gets the coefficient 0. Every value has to be a number.
- `T.TEST` / `TTEST` keeps the fraction of the degrees of freedom of samples with unequal variances. `MODE` ignores text and logicals of ranges and arrays, and text arguments; a blank cell as an argument of its own is `#VALUE!`. Excel 2013 stored `#VALUE!` for text arguments, too, where the newer Excel of another workbook stored what is calculated here.
- `GAMMA.INV` and `CHISQ.INV` of 0, and `CHISQ.INV.RT` of 1, are 0.
- `BETA.INV`, `CHISQ.INV`, `F.INV`, `GAMMA.INV`, `LOGNORM.INV`, `NORM.INV`, `NORM.S.INV`, and `T.INV` cover scalar inverse cumulative distribution calculations and include the legacy aliases currently listed above.
- Continuous distribution helpers use iterative approximations for regularized beta/gamma and inverse CDF calculations, so they target practical worksheet compatibility rather than bit-for-bit Excel parity.
- `GAUSS`, `PHI`, and `STANDARDIZE` cover scalar standard-normal helpers.
- Complex engineering helpers parse Excel-style text values with lowercase `i` or `j` suffixes; text-returning `IM*` helpers preserve the suffix when the result includes an imaginary component.
- `BESSELI`, `BESSELJ`, `BESSELK`, and `BESSELY` support non-negative integer orders, truncating fractional order arguments to match Excel's scalar argument handling.
- `CONVERT` supports Excel's documented measurement groups, case-sensitive unit aliases, metric prefixes, binary prefixes for information units, and affine temperature conversions.
- `EUROCONVERT` supports the documented legacy euro member currency codes, fixed EU rates, currency-specific rounding, full-precision mode, and triangulation precision for member-currency-to-member-currency conversion.

### Financial helpers

- `DOLLARDE`
- `DOLLARFR`
- `FVSCHEDULE`
- `NPV`
- `XNPV`
- `IRR`
- `XIRR`
- `MIRR`
- `DISC`
- `INTRATE`
- `RECEIVED`
- `PRICEDISC`
- `YIELDDISC`
- `PRICEMAT`
- `YIELDMAT`
- `ODDFPRICE`
- `ODDFYIELD`
- `ODDLPRICE`
- `ODDLYIELD`
- `ACCRINT`
- `ACCRINTM`
- `TBILLEQ`
- `TBILLPRICE`
- `TBILLYIELD`
- `COUPDAYBS`
- `COUPDAYS`
- `COUPDAYSNC`
- `COUPNCD`
- `COUPNUM`
- `COUPPCD`
- `PRICE`
- `YIELD`
- `DURATION`
- `MDURATION`
- `FV`
- `PV`
- `PMT`
- `IPMT`
- `PPMT`
- `CUMIPMT`
- `CUMPRINC`
- `SLN`
- `SYD`
- `DB`
- `DDB`
- `AMORDEGRC`
- `AMORLINC`
- `VDB`
- `EFFECT`
- `NOMINAL`
- `RRI`
- `PDURATION`
- `NPER`
- `RATE`
- `ISPMT`

Financial notes:

- `DOLLARDE` and `DOLLARFR` truncate the denominator argument before conversion, return `#NUM!` for negative denominators, and return `#DIV/0!` when the truncated denominator is zero.
- `FVSCHEDULE` compounds the principal by each scheduled rate. Range schedules treat blank cells as zero rates and return `#VALUE!` for text or logical cells.
- `NPV` discounts ordered end-of-period cash flows and ignores what is no number in its value arguments: empty cells, logicals, text, and errors.
- `XNPV` discounts irregular cash flows over a 365-day year, truncates date serials to integers, and returns `#NUM!` for length mismatches, dates before the first date, and rates that are not above 0.
- `IRR` preserves value order, ignores text, logical, and empty cells in range inputs, and uses a 20-iteration solve with the documented `10%` default guess.
- `XIRR` solves the rate for irregular dated cash flows with the same date validation as `XNPV` and uses a 100-iteration solve with the documented `10%` default guess. Where the steps lead away from the guess, it looks for the nearest rate on both sides of it.
- These functions take ranges, unions, and computed arrays.
- `MIRR` preserves value order, includes zero cash flows as periods, and ignores text, logical, and empty cells in range inputs.
- The securities functions share one count of days (`calc/securities.rs`) with `YEARFRAC` and `DAYS360`. An empty cell is day 0, a date like any other. Values that Excel stored in test workbooks are in `tests/securities.rs`.
- `DISC`, `INTRATE`, `RECEIVED`, `PRICEDISC`, and `YIELDDISC` cover discounted securities using the same basis values as `YEARFRAC`.
- `PRICEMAT` and `YIELDMAT` cover securities that pay interest at maturity, validating issue, settlement, and maturity dates against the same basis values.
- `ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE`, and `ODDLYIELD` cover bonds whose first or last period is shorter or longer than the others, counted in the periods that a regular bond would have there.
- `ACCRINT` calculates periodic accrued interest across normal and odd first coupon periods, honoring the optional `calc_method` argument.
- `ACCRINTM` calculates interest accrued to maturity using `YEARFRAC` basis values and defaults omitted par to `1000`.
- `TBILLEQ`, `TBILLPRICE`, and `TBILLYIELD` cover Treasury bill formulas, using actual days and rejecting maturities more than 365 days after settlement.
- `COUPDAYBS`, `COUPDAYS`, `COUPDAYSNC`, `COUPNCD`, `COUPNUM`, and `COUPPCD` cover regular coupon schedules with annual, semiannual, and quarterly frequencies and basis values `0` through `4`.
- `PRICE` and `YIELD` calculate regular coupon security price and yield over the same schedule model, including one-coupon and multi-coupon pricing paths.
- `DURATION` and `MDURATION` calculate Macauley and modified duration over the same regular coupon schedules.
- `FV`, `PV`, `PMT`, `NPER`, and `RATE` support omitted future/present value and payment timing arguments with the standard `0`/`1` timing modes. `RATE` uses a 20-iteration solve with the documented `10%` default guess. `ISPMT` uses Excel's zero-based period convention.
- `IPMT` and `PPMT` split the standard `PMT` result into interest and principal portions for one-based periods in the range `1..nper`.
- `CUMIPMT` and `CUMPRINC` sum the corresponding interest or principal portions across a one-based inclusive period range.
- `SLN` and `SYD` cover straight-line and sum-of-years' digits depreciation with `#NUM!` for non-positive life or out-of-range periods.
- `DB` covers fixed-declining balance depreciation with the optional first-year month argument and Excel's three-decimal fixed rate rounding.
- `DDB` covers double-declining balance depreciation with an optional factor and caps each period so accumulated depreciation does not drop below salvage value.
- `AMORDEGRC` covers French-accounting degressive depreciation, including coefficient selection, integer depreciation rounding, and the last periods, which halve and then use up the rest.
- `AMORLINC` covers French-accounting linear depreciation, including prorated first periods and salvage-value caps.
- `VDB` covers variable declining-balance depreciation over full or partial periods, including the optional straight-line switch.
- `EFFECT` and `NOMINAL` truncate compounding periods to an integer. `RRI` and `PDURATION` cover direct logarithmic/compound-growth rate helpers.

### Logical and control helpers

- `TRUE`
- `FALSE`
- `AND`
- `OR`
- `NOT`
- `XOR`
- `IF`
- `IFS`
- `ISOMITTED`
- `LAMBDA`
- `LET`
- `SWITCH`

Logical notes:

- `AND`, `OR`, and `XOR` support scalar arguments and rectangular range arguments.
- A condition reads the text `TRUE` and `FALSE` in any case as the logicals, whether it is written in the formula or comes from a cell; any other text, numeric text included, is `#VALUE!`.
- Text and blank cells inside logical range arguments are ignored; a logical range with no numeric or boolean values returns `#VALUE!`.
- `IF`, `IFS`, `LAMBDA`, `LET`, and `SWITCH` can return scalar text when the selected branch, binding, call, or result is text. `LET` supports scalar local name bindings for the final calculation expression.
- `LAMBDA` supports scalar parameter binding, nested calls, omitted trailing arguments, `ISOMITTED` checks, and named LAMBDA calls stored through workbook or worksheet defined names.

### Aggregate and count helpers

- `SUM`
- `PRODUCT`
- `SUMSQ`
- `SUMPRODUCT`
- `AGGREGATE`
- `SUBTOTAL`
- `SUMXMY2`
- `SUMX2MY2`
- `SUMX2PY2`
- `MIN`
- `MAX`
- `MINA`
- `MAXA`
- `MEDIAN`
- `AVERAGE`
- `AVERAGEA`
- `GEOMEAN`
- `HARMEAN`
- `MODE`
- `MODE.MULT`
- `MODE.SNGL`
- `TRIMMEAN`
- `AVEDEV`
- `DEVSQ`
- `VAR`
- `VAR.P`
- `VAR.S`
- `VARP`
- `VARA`
- `VARPA`
- `STDEV`
- `STDEV.P`
- `STDEV.S`
- `STDEVP`
- `STDEVA`
- `STDEVPA`
- `CORREL`
- `PEARSON`
- `COVAR`
- `COVARIANCE.P`
- `COVARIANCE.S`
- `SLOPE`
- `INTERCEPT`
- `RSQ`
- `LARGE`
- `SMALL`
- `PERCENTILE`
- `PERCENTILE.INC`
- `PERCENTILE.EXC`
- `PERCENTRANK`
- `PERCENTRANK.INC`
- `PERCENTRANK.EXC`
- `QUARTILE`
- `QUARTILE.INC`
- `QUARTILE.EXC`
- `RANK`
- `RANK.EQ`
- `RANK.AVG`
- `COUNT`
- `COUNTA`
- `COUNTBLANK`

Aggregate notes:

- `SUMPRODUCT` supports scalar and rectangular range arguments with matching shapes; non-numeric range entries are treated as zero and error cells are propagated.
- Functions of paired values (`CORREL`, `PEARSON`, `COVAR`, `SLOPE`, `INTERCEPT`, `RSQ`, `FORECAST`, `SUMXMY2`, `PROB`, and `T.TEST` of type 1) pair by position: a position where either side is not a number drops out on both sides. Ranges of different sizes are `#N/A`.
- `COUNT` counts the numbers of ranges and arrays and the arguments that read as numbers; errors do not stop it. `COUNTA` counts errors too.
- `SUBTOTAL` supports function numbers `1` through `11`, which leave out the rows an active filter hides, and `101` through `111`, which leave out every hidden row. A filter is active when an `autoFilter` of the worksheet or of a table has a `filterColumn`. Both skip cells that hold a `SUBTOTAL` or `AGGREGATE` formula.
- `AGGREGATE` supports function numbers `1` through `19` and options `0` through `7` for nested subtotals, hidden rows, and errors. Functions `14` through `19` take arrays: `AGGREGATE(15,6,ROW(A1:A9)/(A1:A9="x"),1)`.
- An array of offsets or names makes `SUBTOTAL`, `N`, `T`, and the criteria functions calculate once per reference: `SUBTOTAL(103,OFFSET(A1,ROW(1:9),0))`, `SUMIF(INDIRECT(B1:B3&"!A:A"),"x")`.
- `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `TRUNC`, `FIXED`, and `TEXT` round the 15 decimal digits a cell shows, not the binary value: `ROUND(2.675,2)` is `2.68`. `CEILING` and `FLOOR` count multiples the same way.
- `TEXT` shows names, eras, and numerals in [the language of its format](cell_text.md#languages). Where no source says what Excel shows, the cell keeps its stored value.

### Criteria aggregate helpers

- `COUNTIF`
- `SUMIF`
- `AVERAGEIF`
- `COUNTIFS`
- `SUMIFS`
- `AVERAGEIFS`
- `MINIFS`
- `MAXIFS`

### Lookup and reference helpers

- `INDEX`
- `MATCH`
- `LOOKUP`
- `XMATCH`
- `VLOOKUP`
- `HLOOKUP`
- `XLOOKUP`
- `GETPIVOTDATA`
- `INDIRECT`
- `OFFSET`
- `TRIMRANGE`
- `ROW`
- `COLUMN`
- `ROWS`
- `COLUMNS`
- `COLS`
- `AREAS`
- `BYCOL`
- `BYROW`
- `CHOOSECOLS`
- `CHOOSEROWS`
- `DROP`
- `EXPAND`
- `FILTER`
- `GROUPBY`
- `HSTACK`
- `MAKEARRAY`
- `MAP`
- `PIVOTBY`
- `REDUCE`
- `SORT`
- `SORTBY`
- `SCAN`
- `TAKE`
- `TOCOL`
- `TOROW`
- `TRANSPOSE`
- `UNIQUE`
- `VSTACK`
- `WRAPCOLS`
- `WRAPROWS`
- `ADDRESS`
- `CELL`
- `SHEET`
- `SHEETS`
- `CHOOSE`

Lookup notes:

- Lookups search ranges and computed arrays through one index of the searched values (`calc/lookup.rs`), so a column of lookups over a long range reads it once. Text matches without case; an exact `MATCH`, `VLOOKUP`, or `HLOOKUP` of text reads `*`, `?`, and `~`; numbers, text, and logicals never equal each other; a blank lookup value is 0; and approximate matches use Excel's binary search, which passes over blanks and values of another type and stops at the last of equal values.
- `MATCH` supports exact, ascending approximate, and descending approximate match over one row or column; a wider range is `#N/A`.
- `LOOKUP` supports the vector form and the array form, which searches the first row or column (the longer side) and returns from the last.
- `XMATCH` supports exact match, wildcard match, exact-or-next-smaller, exact-or-next-larger, forward or reverse linear search, and ascending or descending binary search over one-dimensional ranges.
- `VLOOKUP` and `HLOOKUP` support exact and ascending approximate table lookup. An approximate lookup takes the last of equal keys. A last argument that is there but empty (`VLOOKUP(x,t,2,)`) is an exact lookup. A column below 1 is `#VALUE!` and one past the table `#REF!`, and that comes before the search. An index may be text that reads as a number. In an ordinary formula they use the first of several lookup values; only an array formula looks up all of them.
- `XLOOKUP` supports scalar one-dimensional lookup and return arrays, `if_not_found`, exact match, wildcard match, exact-or-next-smaller, exact-or-next-larger, forward or reverse linear search, and ascending or descending binary search.
- `INDEX`, `OFFSET`, `INDIRECT`, and `TRIMRANGE` return references: they can be an operand of `:` and of a space (intersection), and functions that take ranges take them. `INDEX` selects areas of a union, takes a row or column of 0 or left empty as all of them, counts the columns of a single row with one index, wants both positions in a table of several rows and columns, drops the fraction of an index, and takes computed arrays. `IF` and `CHOOSE` return the reference they select. A union where one value is wanted is `#VALUE!`, and an empty intersection is `#NULL!`.
- `GETPIVOTDATA` gives the value that a pivot table shows for some items, and `#REF!` where there is none ([Pivot tables](pivot_tables.md#getpivotdata)).
- `INDIRECT` supports A1 text and focused R1C1 text conversion. Text in the other style is `#REF!`. `TRIMRANGE` supports leading/trailing row and column trim modes, and so do the saved forms of `A1.:.B9`, `A1.:B9`, and `A1:.B9`. An array constant has no blank cells and stays whole.
- `ROW()` and `COLUMN()` without arguments resolve against the formula cell position during recalculation.
- `Formula2` and `Formula2Local` materialize two-dimensional spill ranges for `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `TRANSPOSE`, `SEQUENCE`, `EXPAND`, `HSTACK`, `VSTACK`, `TOCOL`, `TOROW`, `WRAPROWS`, and `WRAPCOLS`. This includes row/column filtering, row- or column-oriented sorting, multiple `SORTBY` keys, row/column uniqueness, signed selection counts, ordered repeated row/column indexes, mixed-type source values, explicit/default padding, and row- or column-major flattening.
- Spill recalculation replaces the previous extent, clears cells no longer in the result, and returns `#SPILL!` without overwriting an occupied destination cell. `Formula` retains the existing scalar compatibility behavior for these functions.
- `BYROW`, `BYCOL`, `MAP`, `SCAN`, `REDUCE`, `MAKEARRAY`, `FREQUENCY`, `MMULT`, `MINVERSE`, `MUNIT`, and `TEXTSPLIT` return whole arrays too, and all of these functions take ranges and computed arrays alike. A lambda argument can be the name of one of 62 functions (`=BYROW(A1:B3,SUM)`, `=MAKEARRAY(9,9,POWER)`). So do `LINEST`, `LOGEST`, `TREND`, `GROWTH`, `GROUPBY`, `PIVOTBY`, and `MODE.MULT`, whose numbers come in the order in which they first occur, as with `MODE`.
- `GROUPBY` and `PIVOTBY` return their whole table ([Groupings](#groupings)).
- `AREAS` returns the explicit area count for supported reference sets; `ADDRESS` supports A1/R1C1 text output with absolute/relative flags and optional sheet text.
- `CELL` supports focused metadata types such as `address`, `row`, `col`, `contents`, `type`, `format`, `filename`, `width`, `prefix`, `color`, `parentheses`, and `protect` for the upper-left cell of a reference. `width` comes from the column records. `filename` is the path the workbook was opened from; without one, a saved value stays. The formatting types keep the saved value of a cell with a style.
- `SHEET()` returns the current worksheet's 1-based workbook position; `SHEETS()` returns the workbook worksheet count and counts unique sheets in supported direct, 3D, named, and projected reference arguments.
- `IF`, `IFS`, `SWITCH`, `CHOOSE`, `IFERROR`, and `IFNA` evaluate only the arguments they return, unless the condition or index is an array.
- `INDEX`, `LOOKUP`, `VLOOKUP`, `HLOOKUP`, and `XLOOKUP` return scalar text results as `CellValue::Text`; numeric results still flow through the numeric evaluator.
- `CHOOSE` can return scalar text when the selected argument is text.

### Date and time serial helpers

- `DATE`
- `TODAY`
- `NOW`
- `YEAR`
- `MONTH`
- `DAY`
- `DAYS`
- `DATEDIF`
- `DAYS360`
- `YEARFRAC`
- `EDATE`
- `EOMONTH`
- `DATEVALUE`
- `WEEKDAY`
- `WEEKNUM`
- `ISOWEEKNUM`
- `WORKDAY`
- `WORKDAY.INTL`
- `NETWORKDAYS`
- `NETWORKDAYS.INTL`
- `TIME`
- `TIMEVALUE`
- `HOUR`
- `MINUTE`
- `SECOND`

Date/time notes:

- Date helpers use Excel's 1900 date system, including the compatibility serial `60` for `1900-02-29` and day `0` (`1900-01-00`).
- `DATE` supports month and day rollover, such as month `13` and day `0`.
- `DAYS360` supports the U.S. (NASD) and European methods. The U.S. method takes the last day of any month as the 30th for the start.
- `YEARFRAC` supports bases `0` through `4`, with basis `0`/`4` using the matching 30/360 day-count variants. Basis `1` takes the length of the year from the dates: up to a year apart, 366 days if both are in a leap year or a 29 February is between them; further apart, the mean of all their years.
- `WEEKDAY` supports return types `1`, `2`, `3`, and `11` through `17`; `WEEKNUM` supports return types `1`, `2`, `11` through `17`, and ISO return type `21`.
- `WORKDAY.INTL` and `NETWORKDAYS.INTL` support Excel weekend codes `1` through `7` and `11` through `17`, plus seven-character weekend masks.
- `TIME` produces fractional-day serial values, with hour/minute/second rollover for non-negative arguments.
- `DATEVALUE` and `TIMEVALUE` read the dates and times of [Text written into cells](entered_text.md), so a date can lack its year or its day. `DATEVALUE` also takes `2024 February 29th`, and `TIMEVALUE` takes `2:24PM`. Each ignores the part that the other reads.
- `TODAY` and `NOW` return volatile serial values from the host clock; `NOW` includes the fractional day.
- Names of months in other languages than English are not read.

Criteria notes:

- `*IFS` family currently requires criteria ranges and value ranges to have the same shape.
- A criterion is any value or expression (`">"&B1`, a cell, a name). An empty criterion cell is 0, and a criterion that is an array gives an array of results, so `SUM(COUNTIF(A1:A9,{"x","y"}))` adds both counts.
- Text criteria start with an optional operator (`=`, `<>`, `<`, `<=`, `>`, `>=`). The rest is read as a number, date, logical, or error when it spells one. A number matches equal numbers and text that reads as that number; logicals and errors match only themselves.
- `<`, `<=`, `>`, and `>=` compare values of the criterion's type only. `<>` selects every cell that `=` does not, including empty cells.
- `""` selects empty cells and empty text, `"="` only empty cells, and `"<>"` the others.
- Text compares without case and supports the `*` and `?` wildcards with `~` escaping.
- An error in a criteria range is a value that does not match; an error among the selected cells of the value range is the result.
- The nonblank values of a range are read once per calculation cycle and indexed by value (`calc/range_values.rs`), so whole-column ranges and repeated criteria stay fast.

### Database helpers

- `DAVERAGE`
- `DCOUNT`
- `DCOUNTA`
- `DGET`
- `DMAX`
- `DMIN`
- `DPRODUCT`
- `DSTDEV`
- `DSTDEVP`
- `DSUM`
- `DVAR`
- `DVARP`

Database notes:

- `D*` helpers support a rectangular database with header row, numeric field indexes or field-name text, and criteria ranges where rows are OR clauses and nonblank columns are AND criteria.
- Database criteria follow the criteria rules above, except that text without an operator selects text that begins with it (`="=text"` selects equal text).
- `DCOUNT` and `DCOUNTA` without a field, or with field 0, count the matching records.
- A criterion below a heading that is no label is a computed one: a formula about the first record, which is read again for each of the others. The label of a column stands for the record's cell in it. TRUE and numbers other than 0 select a record.
- A criterion that is empty text matches text of any kind. Empty cells of the field do not count for `DGET`, which is `#VALUE!` without a value and `#NUM!` with several.

### Error and information helpers

- `NA`
- `INFO`
- `N`
- `TYPE`
- `ERROR.TYPE`
- `IFERROR`
- `IFNA`
- `ISERROR`
- `ISERR`
- `ISNA`
- `ISBLANK`
- `ISLOGICAL`
- `ISNONTEXT`
- `ISNUMBER`
- `ISREF`
- `ISFORMULA`
- `ISTEXT`
- `FORMULATEXT`

Error notes:

- Formula references preserve stored extended Excel error values including `#NULL!`, `#GETTING_DATA`, `#SPILL!`, `#CALC!`, `#FIELD!`, `#BLOCKED!`, Python/cloud values (`#BUSY!`, `#CONNECT!`, `#PYTHON!`, `#TIMEOUT!`), and `#UNKNOWN!` instead of collapsing them to `#VALUE!`.
- `ERROR.TYPE` reports codes for the supported stored error values, including modern dynamic-array and linked-data errors; Python/cloud values without stable documented codes return `#N/A`.

Information notes:

- `INFO` supports focused workbook/runtime metadata types including `directory`, `numfile`, `origin`, `osversion`, `recalc`, `release`, and `system`.

### Text helpers

- `ARRAYTOTEXT`
- `ASC`
- `BAHTTEXT`
- `CONCAT`
- `CONCATENATE`
- `BASE`
- `CHAR`
- `CLEAN`
- `CODE`
- `DBCS`
- `DETECTLANGUAGE`
- `DOLLAR`
- `FILTERXML`
- `FIXED`
- `HYPERLINK`
- `IMAGE`
- `LEFT`
- `LEFTB`
- `RIGHT`
- `RIGHTB`
- `MID`
- `MIDB`
- `JIS`
- `PHONETIC`
- `T`
- `TEXT`
- `UNICHAR`
- `UNICODE`
- `UPPER`
- `LOWER`
- `PROPER`
- `TRIM`
- `TEXTJOIN`
- `TEXTBEFORE`
- `TEXTAFTER`
- `TEXTSPLIT`
- `TRANSLATE`
- `REGEXEXTRACT`
- `REGEXREPLACE`
- `REGEXTEST`
- `REPT`
- `REPLACE`
- `REPLACEB`
- `SUBSTITUTE`
- `LEN`
- `LENB`
- `FIND`
- `FINDB`
- `SEARCH`
- `SEARCHB`
- `EXACT`
- `VALUE`
- `VALUETOTEXT`
- `NUMBERVALUE`
- `WEBSERVICE`

Text notes:

- text-returning helpers produce `CellValue::Text` and support scalar literals, booleans, numbers, single-cell references, and nested text helpers.
- `FIND` is case-sensitive, `SEARCH` is case-insensitive, and both return 1-based character positions. The `*B` variants use focused byte-width positions, treating ASCII as width 1 and non-ASCII scalar values as width 2.
- `SEARCH`, `XLOOKUP`, and `XMATCH` support Excel-style `*` and `?` wildcards with `~` escaping in their focused scalar paths.
- `REGEXTEST`, `REGEXEXTRACT`, and `REGEXREPLACE` support scalar regex matching, extraction, and replacement using Rust regex syntax; array-spill return modes currently resolve to a scalar focused result.
- `TEXTJOIN` supports scalar values and rectangular ranges, `TEXTBEFORE` / `TEXTAFTER` support scalar delimiters, instance numbers, case-sensitivity mode, match-end mode, and scalar `if_not_found` fallbacks, and `TEXTSPLIT` returns the first scalar split token.
- `DETECTLANGUAGE` uses deterministic local script heuristics, and `TRANSLATE` uses a small local phrase table with identity fallback rather than a network translation service.
- `FILTERXML` supports a focused scalar XML text extraction path for simple element and attribute XPath selectors. `IMAGE` returns alt text when provided, otherwise the source URL, because the scalar cell model does not store image values.
- `VALUE` reads the numbers, dates, and times of [Text written into cells](entered_text.md); `NUMBERVALUE` additionally supports configurable decimal and group separators. Locale-specific formatting beyond those focused paths is not implemented.
- `FIXED` uses period decimal text and optional comma grouping; `DOLLAR` uses the invariant `$` currency symbol and Excel-style parentheses for negative values.
- `TEXT` supports a focused invariant numeric-format subset with `0` / `#` placeholders, decimal places, comma grouping, `%`, `$`, quoted literals, escapes, and positive/negative/zero sections. It also supports common invariant date/time format tokens such as `yyyy`, `yy`, `m` / `mm` / `mmm` / `mmmm`, `d` / `dd` / `ddd` / `dddd`, `h` / `hh`, `s` / `ss`, and `AM/PM`; broader locale-specific format codes still return `#VALUE!`.
- `BAHTTEXT` rounds to satang precision and returns Thai Baht/Satang text with `บาทถ้วน` or `สตางค์` suffixes.
- `HYPERLINK` returns the friendly name when supplied, otherwise the link text; it does not model worksheet hyperlink navigation metadata.
- `PHONETIC` preserves scalar text and concatenates text cells from a reference because the current object model does not store phonetic guide metadata.
- `VALUETOTEXT` and `ARRAYTOTEXT` support concise and strict formatting for scalar values and rectangular references; strict text values use Excel-style doubled quotes.
- `ASC`, `DBCS`, and `JIS` preserve text in the current non-DBCS focused path.
- `REPT` returns `#VALUE!` for outputs beyond Excel's 32,767-character cell text limit.
- General-purpose range flattening beyond the listed helpers, locale-aware formatting, and full Excel text coercion are not implemented yet.

### Web helpers

- `ENCODEURL`
- `WEBSERVICE`

Web notes:

- `ENCODEURL` percent-encodes UTF-8 bytes and leaves ASCII letters, digits, `-`, `_`, `.`, and `~` unescaped.
- `WEBSERVICE` intentionally avoids runtime network I/O and supports deterministic `data:` URL payload decoding for formulas that feed local text or XML helpers.

### External data and platform helpers

- `CALL`
- `COPILOT`
- `CUBEKPIMEMBER`
- `CUBEMEMBER`
- `CUBEMEMBERPROPERTY`
- `CUBERANKEDMEMBER`
- `CUBESET`
- `CUBESETCOUNT`
- `CUBEVALUE`
- `FIELDVALUE`
- `PY`
- `REGISTER.ID`
- `RTD`
- `STOCKHISTORY`

External data notes:

- A formula that calls one of these functions keeps the value its file was saved with, because only the provider can compute it, and the calculation report lists the cell as external. The results below are for formulas without a saved value.
- Cube member and set helpers preserve scalar captions or expressions locally so dependent formulas can continue to parse without a cube server.
- Cube value/property lookups, RTD, stock history, and Copilot return deterministic `#N/A` when no external provider is configured.
- `FIELDVALUE` parses linked data type field lookups and returns deterministic `#FIELD!` until a linked data provider is available.
- `PY` parses Python-in-Excel formulas and returns deterministic `#BLOCKED!` because this runtime does not execute Microsoft Cloud Python code.
- Legacy native add-in entry points `CALL` and `REGISTER.ID` parse their arguments but return `#VALUE!`; the runtime does not execute host-native code.

### Groupings

`GROUPBY` and `PIVOTBY` (`calc/grouping.rs`) take every argument that Microsoft's pages name
([GROUPBY](https://support.microsoft.com/en-us/office/groupby-function-5e08ae8c-6800-4b72-b623-c41773611505),
[PIVOTBY](https://support.microsoft.com/en-us/office/pivotby-function-de86516a-90ad-4ced-8522-3a25fac389cf)).
Those pages do not show every table. What they leave open follows pictures of worksheets that
exceljet.net and ablebits.com publish. It has not been checked in desktop Excel.

- **Rows.** One for each group, with all its names, and `Total` below. With two levels of totals, each
  outer group has a row with its name and its subtotal, and the last row is `Grand Total`. A negative
  depth puts totals above. A depth beyond the number of fields is `#VALUE!`.
- **Columns** of `PIVOTBY`. The values of its column fields are the first rows, above one column for
  each. Pairs of groups without values are empty texts.
- **Headers.** Without being told, the first row of the source is a header if its first value is text
  and the second a number. Headers are shown where the argument asks for them, and in a `PIVOTBY` with
  more than one level of columns. Made-up ones are `Row Field 1` and `Value 1`.
- **Functions** are names, lambdas, or names for lambdas. Several in `HSTACK` have a column each, below
  a row of their names or of the labels that `VSTACK(functions,labels)` gives. Several in `VSTACK`
  have a row each, with their names in a column of its own.
- **Shares.** `PERCENTOF` and a lambda with two parameters also get the values that `relative_to`
  selects, those of the column if it is left out. `GROUPBY` gives them all values.
- **Order.** Names ascend. A number of `sort_order` counts the row fields first and then the columns of
  values, and descends if it is negative. An order by a value keeps outer groups together unless
  `field_relationship` is 1.

These are reported as unsupported, and a cell keeps its stored value, because no evidence of their
look was found: empty cells among the names of groups, no row that passes the filter, headers above
several column fields, several functions for several columns of values, functions below each other
with totals or headers, automatic headers of a `GROUPBY` with several row fields or functions, an order
by a value within more than two row fields, and orders that mix names and values. The words `Total` and
`Grand Total` are always English.

## Current Boundaries

- Whole formulas evaluate in a typed expression grammar (`calc/parser_value.rs`) with Excel's
  operator precedence (comparisons, `&`, `+ -`, `* /`, `^`, `%`, then negation, so `=-2^2` is 4).
  Comparisons return TRUE or FALSE, compare text without case, order numbers before text before
  logicals, and treat a blank as the other operand's empty value; arithmetic coerces logicals,
  blanks, and numeric text (`="3"+1` is 4); logical functions such as `AND` and `ISNUMBER` return
  TRUE or FALSE. Function arguments parse through the same grammar: a numeric argument is the
  typed value coerced as arithmetic coerces it, a text argument is its text form, and a value
  argument keeps its type. Errors are values inside an expression: an operator returns its left
  error operand first, and a function that fails is its error, so `=ISERROR(1/0+5)` and
  `=IFERROR(SUM(1/0,2),0)` catch them. `IFERROR`/`IFNA` return either argument's type. Text
  comparison uses lowercase ordinal order rather than Excel's collation.
  Numbers compare in 15 significant digits, so `=0.1+0.2=0.3` is TRUE; subtraction does not round.
- Typed expressions carry arrays: a multi-cell range operand, an array constant, and an
  array-returning function (`SEQUENCE`, `FILTER`, `SORT`, and the other spill functions) are
  arrays, and operators apply element by element. Shapes broadcast as Excel's do: a scalar, a
  single row, or a single column stretches across the other operand, and positions past a smaller
  array's edge are `#N/A`. `IF` with an array condition selects element by element. Aggregates
  read an array's numbers as they read a range's, `SUMPRODUCT` counts non-numbers as 0, `AND`/
  `OR`/`XOR` read its logicals and numbers, and `CONCAT`/`TEXTJOIN` join its elements, so
  `=SUMPRODUCT((A1:A3>1)*B1:B3)` and `=SUM(IF(A1:A3>1,B1:B3))` work. A dynamic-array formula
  spills the array its expression computes (`=A1:A3*2`); where one value is wanted, a computed
  array shows its top-left element.
- Functions that take single values repeat over array arguments, element by element
  (`calc/parser_elements.rs`): `=SUM(LEN(A1:A3))`, `=SUMPRODUCT(1/COUNTIF(A1:A5,A1:A5))`, and
  `=MATCH({"a","b"},A1:A5,0)`. `ElementArguments` lists which arguments of a function are single
  values. An array larger than 4,194,304 cells is reported as unsupported.
- `Range.Formula` and formulas loaded without array metadata use **implicit intersection**: where one
  value is wanted, a multi-cell range is the cell in the formula's own row or column, and
  `#VALUE!` when there is none (`=A1:A3*2` in `C2` reads `A2`). A range of several rows and columns is
  the cell in the same row and column as the formula, which then stands on another worksheet. `Range.Formula2`, dynamic-array
  formulas, and legacy array formulas calculate with whole arrays, and so do defined names and the
  arguments of functions that always take arrays, such as `SUMPRODUCT`, `MMULT`, and `LOOKUP`.
- **Structured references** (`Items[Total]`, `Items[[#This Row],[Count]]`, `Items[@Count]`,
  `Items[[#Headers],[A]:[B]]`) are resolved through the workbook's table parts into ordinary
  references before a formula is parsed (`calc/structured.rs`). An unknown table is `#NAME?` and an
  unknown column is `#REF!`. [Tables](tables.md) says how the references follow a changed table.
- Defined names, table names, and unquoted sheet names take letters of every script, and compare
  without case (`is_formula_name_char` in `office-common`).
- `TEXT` renders through a number format engine (`calc/number_format.rs`): sections, conditions,
  digit placeholders, grouping and scaling, fractions, scientific notation, date and time codes,
  elapsed time, literals, and text sections. It works on the 15 significant digits Excel shows.
  Locale-specific format codes are read as their invariant meaning.
- The evaluator is otherwise numeric-first. It includes focused scalar text subsets, but broader string semantics and richer coercion rules are not implemented.
- Dynamic array support currently covers in-memory `Formula2`/`Formula2Local` spill materialization for the projection functions listed above, spill replacement, and obstruction errors. XLSX dynamic-array metadata round-trip and broader `Formula2` parity remain incomplete.
- Lookup/reference support now includes workbook and worksheet scoped names, explicit multi-area references for supported functions, and 3D reference expansion for aggregate-style formulas. External workbook references (`[1]Sheet1!A1`) read the cached values in the workbook's `externalLink` parts without opening the linked file. It is still a focused subset and does not model broader lookup/reference families yet.
- Runtime Range object support preserves explicit multi-area order for address, areas, count, assignment, calculation, find/replace, clear, fill, offset/resize, first-area row/column projections, same-sheet `Range.Select`/`Application.Goto`/`Application.Selection`, and focused chart source binding. `Worksheet.Range`, `Worksheet.Cells`, and `Application.Range` return cells without selecting them. Active-cell fallbacks and cross-sheet selection fallbacks still use first-area boundaries; `Worksheet.Range` endpoint arguments and `Range.Sort` keys require single-area ranges. Which areas `Range.Copy`, `Range.Cut`, and pastes take is in [Changing cell formats](cell_formats.md#copies); clipboard payloads retain `RangeSet` metadata for chart source binding.
- Reference operators bind as in Excel: `:` before a space (intersection), and a space before a comma (union). `2:2 C1:C3`, `(B1):B9`, and `(A1:C3 (A1,C3))` are references too.
- `#REF!$A$1` and `#REF!A1:B2`, which are cells of a deleted worksheet, are `#REF!`, also as arguments that take ranges: `COUNTIF(#REF!,1)`.
- `AND`, `OR`, and `XOR` take an argument that is left empty as FALSE, and text only when it spells a logical. No result is a negative zero.
- Numbers read exponents (`9.99E+307`). An argument that takes whole numbers drops the fraction of any other number.
- Unsupported formulas should fail predictably, but the runtime does not yet aim for 1:1 compatibility with Excel's full calculation engine.

## Test Strategy

- Calculation regressions currently live in `crates/excel-runtime/src/lib.rs` as synthetic workbook tests.
- New formula support should continue to land with targeted regression coverage and a full `cargo test --workspace --quiet` pass.
