# Spreadsheet Function Gap Report

Generated: 2026-04-17

## Scope

- Goal: compare `msheet`'s current formula surface against the mainstream Excel + Google Sheets worksheet-function surface, then turn that into a roadmap-friendly backlog.
- Near-term shaping/spill implementation direction: when Excel and Google Sheets differ, `msheet` now follows Excel semantics for this batch.
- Explicit non-goal: we do not plan to emulate Excel's legacy machine-code-page behavior for `CHAR` / `CODE`. The current JS/Unicode-oriented behavior is acceptable for now; if we expand text-encoding coverage later, prefer Unicode-first functions such as `UNICHAR` / `UNICODE` rather than ANSI/Mac code-page fidelity.
- Locale/time policy: browser / `Intl` inference is acceptable as the default source for locale-sensitive parsing and formatting, as long as users can explicitly override settings such as date order, decimal separators, thousands separators, currency symbol, and later time zone if needed. Exact parity with desktop Excel's OS-level regional customization is not a roadmap requirement.
- Current engine inventory source: [`src/engine/formula/functions.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/functions.ts:1), plus parser/evaluator support in [`src/engine/formula/evaluator.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/evaluator.ts:1).
- Official catalogs used as primary sources: [Google Sheets function list](https://support.google.com/docs/table/25273?hl=en-GB), [Excel functions by category](https://support.microsoft.com/en-us/office/excel-functions-by-category-5f91f4e9-7b42-46d2-9bd1-63f26a86c0eb).
- Excel source last-published date observed in page metadata: 2026-02-26.

## Legend

- `✅` implemented in the current function registry and covered by the existing formula evaluator/tests.
- `🟡` partially implemented: there is a close implementation, but the current behavior is still a subset of Excel/Sheets semantics or is exposed via literals rather than a first-class function.
- No marker means not currently implemented.
- Coverage markers in this report are registry-level function-status markers, not a blanket claim of full dynamic-array composition parity for every supported argument shape. Cross-cutting array-lifting gaps are called out separately below.

## Snapshot

- Current canonical function registry: 185 worksheet functions in code, spanning aggregates, conversion/parsing, date/time, information, logical, lookup/reference, math, text, and a much broader dynamic-array / spill surface.
- Normalized backlog in this report: 539 canonical worksheet functions across 13 categories.
- Current coverage across that normalized backlog: 180 full + 2 partial.
- Entirely missing worksheet-function families today: financial, database, engineering, and web/import.
- Formula-platform groundwork now includes localized function names, locale-driven argument/decimal separators, locale-aware scalar parsing, volatile evaluation timestamps, an Excel-style spill foundation, array-lifted comparison evaluation, shared opt-in array-lifting helpers, split `CellValue` vs `FormulaResult` coercion helpers, a broader dynamic-array batch, and a much broader scalar-function lifting milestone: richer formula result types, `#SPILL!`, `#CALC!` for empty dynamic-array slices, spill projection from the anchor cell, spill-child dependency stabilization, implemented `FILTER` / `SORT` / `SORTBY` / `UNIQUE` / `CHOOSECOLS` / `CHOOSEROWS` / `TAKE` / `DROP` / `SEQUENCE` / `TRANSPOSE` / `HSTACK` / `VSTACK` / `TOCOL` / `TOROW` / `WRAPROWS` / `WRAPCOLS` / `MAKEARRAY` / `BYROW` / `BYCOL` / `MAP` / `REDUCE` / `SCAN`, lifted text/info helpers, lifted logical branching helpers, lifted binary operators, and lifted unary math/date/conversion/trig helpers.

### Category Summary

| Category | Total | Full | Partial | Missing |
| --- | ---: | ---: | ---: | ---: |
| Logical | 12 | 11 | 0 | 1 |
| Lookup & Reference | 21 | 11 | 0 | 10 |
| Math & Trig | 83 | 70 | 1 | 12 |
| Statistical | 143 | 10 | 0 | 133 |
| Text | 46 | 21 | 0 | 25 |
| Date & Time | 24 | 24 | 0 | 0 |
| Financial | 55 | 0 | 0 | 55 |
| Information | 22 | 12 | 0 | 10 |
| Database | 12 | 0 | 0 | 12 |
| Engineering | 56 | 0 | 0 | 56 |
| Array / Spill / Lambda | 42 | 22 | 0 | 20 |
| Conversion / Parsing | 17 | 5 | 1 | 11 |
| Web / External / Google-specific | 17 | 0 | 0 | 17 |
| **Total** | **539** | **180** | **2** | **357** |

Note: category rows intentionally follow overlapping vendor buckets; the `Total` row reflects the normalized de-duplicated backlog used in the snapshot above.

### Current msheet Formula Surface

- Aggregates/statistical: `SUM`, `SUMIF`, `SUMIFS`, `AVERAGE`, `AVERAGEIF`, `AVERAGEIFS`, `AVG`, `MIN`, `MAX`, `COUNT`, `COUNTIF`, `COUNTIFS`, `COUNTA`, `COUNTBLANK`, `PRODUCT`, `SUBTOTAL`, `AGGREGATE`.
- Logical: `TRUE`, `FALSE`, `IF`, `IFERROR`, `IFNA`, `IFS`, `AND`, `OR`, `XOR`, `NOT`, `SWITCH`.
- Lookup/reference: `CHOOSE`, `COLUMN`, `COLUMNS`, `HLOOKUP`, `INDEX`, `MATCH`, `ROW`, `ROWS`, `VLOOKUP`, `XLOOKUP`, `XMATCH`.
- Array / spill: `BYCOL`, `BYROW`, `CHOOSECOLS`, `CHOOSEROWS`, `DROP`, `FILTER`, `HSTACK`, `MAKEARRAY`, `MAP`, `REDUCE`, `SCAN`, `SEQUENCE`, `SORT`, `SORTBY`, `TAKE`, `TOCOL`, `TOROW`, `TRANSPOSE`, `UNIQUE`, `VSTACK`, `WRAPCOLS`, `WRAPROWS`.
- Text: `ARABIC`, `CHAR`, `CODE`, `CONCATENATE`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `LEN`, `CLEAN`, `TRIM`, `EXACT`, `SUBSTITUTE`, `REPLACE`, `FIND`, `SEARCH`, `PROPER`, `REPT`, `ROMAN`, `UPPER`, `LOWER`.
- Date/time: `DATE`, `TIME`, `TODAY`, `NOW`, `YEAR`, `MONTH`, `DAY`, `HOUR`, `MINUTE`, `SECOND`, `WEEKDAY`, `DAYS`, `DAYS360`, `DATEDIF`, `EDATE`, `EOMONTH`, `EPOCHTODATE`, `WORKDAY`, `WORKDAY.INTL`, `NETWORKDAYS`, `NETWORKDAYS.INTL`, `YEARFRAC`, `WEEKNUM`, `ISOWEEKNUM`.
- Information: `ISBLANK`, `ISNUMBER`, `ISTEXT`, `ISERROR`, `ISERR`, `ISNA`, `ISLOGICAL`, `ISNONTEXT`, `ISEVEN`, `ISODD`, `NA`, `TYPE`.
- Conversion / parsing: `BASE`, `DECIMAL`, `N`, `T`, `VALUE`, `DATEVALUE`, `TIMEVALUE`.
- Math: `ABS`, `ACOS`, `ACOSH`, `ACOT`, `ACOTH`, `ASIN`, `ASINH`, `ATAN`, `ATAN2`, `ATANH`, `CEILING`, `CEILING.MATH`, `CEILING.PRECISE`, `COMBIN`, `COMBINA`, `COS`, `COSH`, `COT`, `COTH`, `CSC`, `CSCH`, `DEGREES`, `EVEN`, `EXP`, `FACT`, `FACTDOUBLE`, `FLOOR`, `FLOOR.MATH`, `FLOOR.PRECISE`, `GCD`, `INT`, `ISO.CEILING`, `LCM`, `LN`, `LOG`, `LOG10`, `MOD`, `MROUND`, `MULTINOMIAL`, `ODD`, `PI`, `POWER`, `QUOTIENT`, `RADIANS`, `RAND`, `RANDBETWEEN`, `ROUND`, `ROUNDDOWN`, `ROUNDUP`, `SEC`, `SECH`, `SERIESSUM`, `SIGN`, `SIN`, `SINH`, `SQRT`, `SQRTPI`, `SUMSQ`, `TAN`, `TANH`, `TRUNC`.
- Function-name resolution now supports canonical English names plus localized French aliases, with formulas stored internally in canonical English form.
- Formula syntax already present outside the function registry: arithmetic operators `+ - * / ^`, comparison operators `= <> > >= < <=`, string concatenation via `&`, percent postfix, ranges, cross-sheet refs, boolean literals `TRUE` / `FALSE` plus French `VRAI` / `FAUX`, and error literals including `#N/A`, `#NUM!`, `#CALC!`, and `#SPILL!`.
- Array-aware comparison lifting now lets range expressions participate in predicates such as `A1:A5="x"` and `FILTER(A1:B5,A1:A5="x")`.
- Formula separator dialect now follows the numeric decimal separator: if the decimal separator is `,`, function arguments use `;`; otherwise function arguments use `,`. Inputs are canonicalized to internal English/comma/dot-decimal form on storage.
- The engine now has an Excel-style spill platform plus a broader higher-order array batch: multi-cell formula results can project from the formula anchor, blocked targets yield `#SPILL!`, empty `TAKE` / `DROP` slices yield `#CALC!`, existing reference-return `CHOOSE` / whole-row-or-column `INDEX` flows work at the grid boundary, and computed-array `SEQUENCE` / `TRANSPOSE` / `HSTACK` / `VSTACK` / `TOCOL` / `TOROW` / `WRAPROWS` / `WRAPCOLS` / `MAKEARRAY` / `BYROW` / `BYCOL` / `MAP` / `REDUCE` / `SCAN` / `TAKE` / `DROP` / `CHOOSECOLS` / `CHOOSEROWS` / `FILTER` / `SORT` / `SORTBY` / `UNIQUE` flows now evaluate and spill end to end.
- The UI now exposes spill behavior more explicitly too: spill-child selection/edit flows still resolve to the anchor formula, and the active spill footprint is rendered with a contrasted secondary outline distinct from the active selection.

### Cross-cutting parity gap: the lifting platform is in place, but a smaller tail remains

- The current function inventory is now much closer to Excel-style dynamic-array composition for already-shipped functions.
- Today the engine is genuinely array-aware across:
  - comparison operators plus binary operators `+`, `-`, `*`, `/`, `^`, and `&`
  - explicit shaping/higher-order helpers such as `FILTER`, `SORT`, `TAKE`, `MAP`, `REDUCE`, and `SCAN`
  - selected scalar families that were migrated to the shared lifting helpers:
    - text: `SEARCH`, `FIND`, `LEN`, `LOWER`, `UPPER`, `TRIM`, `CLEAN`, `EXACT`, `LEFT`, `RIGHT`, `MID`, `SUBSTITUTE`, `REPLACE`, `PROPER`, `REPT`, `CHAR`, `CODE`, `T`, `ARABIC`, and `ROMAN`, while `CONCATENATE` / `CONCAT` stay scalar and flatten array-like inputs
    - information: `ISNUMBER`, `ISTEXT`, `ISERROR`, `ISERR`, `ISNA`, `ISBLANK`
    - logical branching: `IF`, `IFERROR`, `IFNA`, `NOT`, `IFS`, and `SWITCH`
    - unary math/date/conversion: `ABS`, `SQRT`, `SQRTPI`, `SIGN`, `EXP`, `LN`, `LOG10`, `RADIANS`, `DEGREES`, `SIN`, `COS`, `TAN`, `SINH`, `COSH`, `TANH`, `SEC`, `CSC`, `COT`, `SECH`, `CSCH`, `COTH`, `ACOS`, `ASIN`, `ATAN`, `ACOT`, `ACOSH`, `ASINH`, `ATANH`, `ACOTH`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `INT`, `TRUNC`, `YEAR`, `MONTH`, `DAY`, `VALUE`, `DATEVALUE`, and `TIMEVALUE`
- The remaining lifting gap is now narrower:
  - reducer-style logical helpers still intentionally stay conservative, especially `AND`, `OR`, and `XOR`
  - a smaller tail of scalar-only numeric helpers still does not lift, with likely next candidates including `LOG`, `MOD`, `POWER`, and `QUOTIENT`
  - advanced non-scalar broadcasting remains intentionally out of scope for v1
- Current evaluator examples for that remaining gap:
  - `LEN(A1:A3)` now spills lengths
  - `ISNUMBER(SEARCH(A5,A1:A3))` now spills the expected Boolean mask
  - `ABS(B1:B3)`, `YEAR(C1:C3)`, `SIN(A1:A4)`, `ACOS(C1:C4)`, `A1:A3+1`, and `A1:A3&"!"` now spill element-wise results
  - `FILTER(B1:C3,ISNUMBER(SEARCH(A5,A1:A3)),"No Match")` now works end to end
  - `LEFT(A1:A3,B1:B3)`, `SUBSTITUTE(A1:A3,D1:D3,E1:E3)`, `REPT(H1:H3,B1:B3)`, `CHAR(A1:A4)`, and `ROMAN(A1:A4,B1:B4)` now spill element-wise results
  - `IF(A1:A3>0,B1:B3,C1:C3)`, `IFERROR(VALUE(A1:A3),B1:B3)`, `IFNA(C1:C3,D1:D3)`, `NOT(A1:A4)`, `IFS(...)`, and `SWITCH(...)` now spill element-wise results
  - `ROUND(A1:A3,B1:B2)` still returns `#VALUE!` because mismatched non-scalar shapes are intentionally rejected
- Relevant root-cause code paths now split between the shared lifting infrastructure and the remaining non-migrated function families:
  - [`src/engine/formula/array-lifting.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/array-lifting.ts:1)
  - [`src/engine/formula/coercion.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/coercion.ts:1)
  - [`src/engine/formula/reference-value.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/reference-value.ts:1)
  - [`src/engine/formula/evaluator.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/evaluator.ts:1)
  - representative remaining scalar call sites in [`src/engine/formula/function-groups/logical.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/logical.ts:1) plus the smaller remaining text tail in [`src/engine/formula/function-groups/text.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/text.ts:1), along with any later unary helpers in [`src/engine/formula/function-groups/math.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/math.ts:1), [`src/engine/formula/function-groups/date.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/date.ts:1), and [`src/engine/formula/function-groups/conversion.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/conversion.ts:1)

## Category Inventory

The categories below are lightly normalized from the two vendor catalogs. Excel compatibility-only buckets, cube/add-in buckets, and Google's internal operator bucket are intentionally excluded from the main backlog.

### Logical (12 total; 11 full, 0 partial)

`AND` ✅, `FALSE` ✅, `IF` ✅, `IFERROR` ✅, `IFNA` ✅, `IFS` ✅, `LAMBDA`, `NOT` ✅, `OR` ✅, `SWITCH` ✅, `TRUE` ✅, `XOR` ✅

### Lookup & Reference (21 total; 11 full, 0 partial)

`ADDRESS`, `AREAS`, `CHOOSE` ✅, `COLUMN` ✅, `COLUMNS` ✅, `FORMULATEXT`, `GETPIVOTDATA`, `GROUPBY`, `HLOOKUP` ✅, `INDEX` ✅, `INDIRECT`, `LOOKUP`, `MATCH` ✅, `OFFSET`, `PIVOTBY`, `ROW` ✅, `ROWS` ✅, `RTD`, `VLOOKUP` ✅, `XLOOKUP` ✅, `XMATCH` ✅

### Math & Trig (83 total; 70 full, 1 partial)

`ABS` ✅, `ACOS` ✅, `ACOSH` ✅, `ACOT` ✅, `ACOTH` ✅, `AGGREGATE` 🟡, `ARABIC` ✅, `ASIN` ✅, `ASINH` ✅, `ATAN` ✅, `ATAN2` ✅, `ATANH` ✅, `BASE` ✅, `CEILING` ✅, `CEILING.MATH` ✅, `CEILING.MATHS` ✅, `CEILING.PRECISE` ✅, `COMBIN` ✅, `COMBINA` ✅, `COS` ✅, `COSH` ✅, `COT` ✅, `COTH` ✅, `CSC` ✅, `CSCH` ✅, `DECIMAL` ✅, `DEGREES` ✅, `ERFC`, `ERFC.PRECISE`, `EVEN` ✅, `EXP` ✅, `FACT` ✅, `FACTDOUBLE` ✅, `FLOOR` ✅, `FLOOR.MATH` ✅, `FLOOR.PRECISE` ✅, `GAMMALN`, `GAMMALN.PRECISE`, `GCD` ✅, `IMLN`, `IMPOWER`, `IMSQRT`, `INT` ✅, `ISEVEN`, `ISO.CEILING` ✅, `ISODD`, `LCM` ✅, `LN` ✅, `LOG` ✅, `LOG10` ✅, `MOD` ✅, `MROUND` ✅, `MULTINOMIAL` ✅, `MUNIT`, `ODD` ✅, `PERCENTOF`, `PI` ✅, `POWER` ✅, `PRODUCT` ✅, `QUOTIENT` ✅, `RADIANS` ✅, `RAND` ✅, `RANDARRAY`, `RANDBETWEEN` ✅, `ROMAN` ✅, `ROUND` ✅, `ROUNDDOWN` ✅, `ROUNDUP` ✅, `SEC` ✅, `SECH` ✅, `SERIESSUM` ✅, `SIGN` ✅, `SIN` ✅, `SINH` ✅, `SQRT` ✅, `SQRTPI` ✅, `SUM` ✅, `SUMIF` ✅, `SUMIFS` ✅, `SUMSQ` ✅, `TAN` ✅, `TANH` ✅, `TRUNC` ✅

### Statistical (143 total; 10 full, 0 partial)

`AVEDEV`, `AVERAGE` ✅, `AVERAGE.WEIGHTED`, `AVERAGEA`, `AVERAGEIF` ✅, `AVERAGEIFS` ✅, `BETA.DIST`, `BETA.INV`, `BETADIST`, `BETAINV`, `BINOM.DIST`, `BINOM.DIST.RANGE`, `BINOM.INV`, `BINOMDIST`, `CHIDIST`, `CHIINV`, `CHISQ.DIST`, `CHISQ.DIST.RT`, `CHISQ.INV`, `CHISQ.INV.RT`, `CHISQ.TEST`, `CHITEST`, `CONFIDENCE`, `CONFIDENCE.NORM`, `CONFIDENCE.T`, `CORREL`, `COUNT` ✅, `COUNTIF` ✅, `COUNTIFS` ✅, `COUNTA` ✅, `COVAR`, `COVARIANCE.P`, `COVARIANCE.S`, `CRITBINOM`, `DEVSQ`, `EXPON.DIST`, `EXPONDIST`, `F.DIST`, `F.DIST.RT`, `F.INV`, `F.INV.RT`, `F.TEST`, `FDIST`, `FINV`, `FISHER`, `FISHERINV`, `FORECAST`, `FORECAST.ETS`, `FORECAST.ETS.CONFINT`, `FORECAST.ETS.SEASONALITY`, `FORECAST.ETS.STAT`, `FORECAST.LINEAR`, `FTEST`, `GAMMA`, `GAMMA.DIST`, `GAMMA.INV`, `GAMMADIST`, `GAMMAINV`, `GAMMALN`, `GAMMALN.PRECISE`, `GAUSS`, `GEOMEAN`, `HARMEAN`, `HYPGEOM.DIST`, `HYPGEOMDIST`, `INTERCEPT`, `KURT`, `LARGE`, `LOGINV`, `LOGNORM.DIST`, `LOGNORM.INV`, `LOGNORMDIST`, `MARGINOFERROR`, `MAX` ✅, `MAXA`, `MAXIFS`, `MEDIAN`, `MIN` ✅, `MINA`, `MINIFS`, `MODE`, `MODE.MULT`, `MODE.SNGL`, `NEGBINOM.DIST`, `NEGBINOMDIST`, `NORM.DIST`, `NORM.INV`, `NORM.S.DIST`, `NORM.S.INV`, `NORMDIST`, `NORMINV`, `NORMSDIST`, `NORMSINV`, `PEARSON`, `PERCENTILE`, `PERCENTILE.EXC`, `PERCENTILE.INC`, `PERCENTRANK`, `PERCENTRANK.EXC`, `PERCENTRANK.INC`, `PERMUT`, `PERMUTATIONA`, `PHI`, `POISSON`, `POISSON.DIST`, `PROB`, `QUARTILE`, `QUARTILE.EXC`, `QUARTILE.INC`, `RANK`, `RANK.AVG`, `RANK.EQ`, `RSQ`, `SKEW`, `SKEW.P`, `SLOPE`, `SMALL`, `STANDARDIZE`, `STDEV`, `STDEV.P`, `STDEV.S`, `STDEVA`, `STDEVP`, `STDEVPA`, `STEYX`, `T.DIST`, `T.DIST.2T`, `T.DIST.RT`, `T.INV`, `T.INV.2T`, `T.TEST`, `TDIST`, `TINV`, `TRIMMEAN`, `TTEST`, `VAR`, `VAR.P`, `VAR.S`, `VARA`, `VARP`, `VARPA`, `WEIBULL`, `WEIBULL.DIST`, `Z.TEST`, `ZTEST`

### Text (46 total; 21 full, 0 partial)

`ARABIC` ✅, `ASC`, `BAHTTEXT`, `CHAR` ✅, `CLEAN` ✅, `CODE` ✅, `CONCAT` ✅, `CONCATENATE` ✅, `DBCS`, `EXACT` ✅, `FIND` ✅, `FINDB`, `JOIN`, `LEFT` ✅, `LEFTB`, `LEN` ✅, `LENB`, `LOWER` ✅, `MID` ✅, `MIDB`, `PHONETIC`, `PROPER` ✅, `REGEXEXTRACT`, `REGEXMATCH`, `REGEXREPLACE`, `REGEXTEST`, `REPLACE` ✅, `REPLACEB`, `REPT` ✅, `RIGHT` ✅, `RIGHTB`, `ROMAN` ✅, `SEARCH` ✅, `SEARCHB`, `SPLIT`, `SUBSTITUTE` ✅, `TEXTAFTER`, `TEXTBEFORE`, `TEXTJOIN`, `TEXTSPLIT`, `TRANSLATE`, `TRIM` ✅, `UNICHAR`, `UNICODE`, `UPPER` ✅, `VALUETOTEXT`

### Date & Time (24 total; 24 full, 0 partial)

`DATE` ✅, `DATEDIF` ✅, `DAY` ✅, `DAYS` ✅, `DAYS360` ✅, `EDATE` ✅, `EOMONTH` ✅, `EPOCHTODATE` ✅, `HOUR` ✅, `ISOWEEKNUM` ✅, `MINUTE` ✅, `MONTH` ✅, `NETWORKDAYS` ✅, `NETWORKDAYS.INTL` ✅, `NOW` ✅, `SECOND` ✅, `TIME` ✅, `TODAY` ✅, `WEEKDAY` ✅, `WEEKNUM` ✅, `WORKDAY` ✅, `WORKDAY.INTL` ✅, `YEAR` ✅, `YEARFRAC` ✅

### Financial (55 total; 0 full, 0 partial)

`ACCRINT`, `ACCRINTM`, `AMORDEGRC`, `AMORLINC`, `COUPDAYBS`, `COUPDAYS`, `COUPDAYSNC`, `COUPNCD`, `COUPNUM`, `COUPPCD`, `CUMIPMT`, `CUMPRINC`, `DB`, `DDB`, `DISC`, `DOLLARDE`, `DOLLARFR`, `DURATION`, `EFFECT`, `FV`, `FVSCHEDULE`, `INTRATE`, `IPMT`, `IRR`, `ISPMT`, `MDURATION`, `MIRR`, `NOMINAL`, `NPER`, `NPV`, `ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE`, `ODDLYIELD`, `PDURATION`, `PMT`, `PPMT`, `PRICE`, `PRICEDISC`, `PRICEMAT`, `PV`, `RATE`, `RECEIVED`, `RRI`, `SLN`, `SYD`, `TBILLEQ`, `TBILLPRICE`, `TBILLYIELD`, `VDB`, `XIRR`, `XNPV`, `YIELD`, `YIELDDISC`, `YIELDMAT`

### Information (22 total; 12 full, 0 partial)

`CELL`, `ERROR.TYPE`, `INFO`, `ISBLANK` ✅, `ISDATE`, `ISEMAIL`, `ISERR` ✅, `ISERROR` ✅, `ISEVEN` ✅, `ISFORMULA`, `ISLOGICAL` ✅, `ISNA` ✅, `ISNONTEXT` ✅, `ISNUMBER` ✅, `ISODD` ✅, `ISOMITTED`, `ISREF`, `ISTEXT` ✅, `NA` ✅, `SHEETS`, `STOCKHISTORY`, `TYPE` ✅

### Database (12 total; 0 full, 0 partial)

`DAVERAGE`, `DCOUNT`, `DCOUNTA`, `DGET`, `DMAX`, `DMIN`, `DPRODUCT`, `DSTDEV`, `DSTDEVP`, `DSUM`, `DVAR`, `DVARP`

### Engineering (56 total; 0 full, 0 partial)

`BESSELI`, `BESSELJ`, `BESSELK`, `BESSELY`, `BIN2DEC`, `BIN2HEX`, `BIN2OCT`, `BITAND`, `BITLSHIFT`, `BITOR`, `BITRSHIFT`, `BITXOR`, `COMPLEX`, `DEC2BIN`, `DEC2HEX`, `DEC2OCT`, `DELTA`, `ERF`, `ERF.PRECISE`, `ERFC`, `ERFC.PRECISE`, `GESTEP`, `HEX2BIN`, `HEX2DEC`, `HEX2OCT`, `IMABS`, `IMAGINARY`, `IMARGUMENT`, `IMCONJUGATE`, `IMCOS`, `IMCOSH`, `IMCOT`, `IMCOTH`, `IMCSC`, `IMCSCH`, `IMDIV`, `IMEXP`, `IMLN`, `IMLOG`, `IMLOG10`, `IMLOG2`, `IMPOWER`, `IMPRODUCT`, `IMREAL`, `IMSEC`, `IMSECH`, `IMSIN`, `IMSINH`, `IMSQRT`, `IMSUB`, `IMSUM`, `IMTAN`, `IMTANH`, `OCT2BIN`, `OCT2DEC`, `OCT2HEX`

### Array / Spill / Lambda (42 total; 22 full, 0 partial)

`ARRAYFORMULA`, `ARRAYTOTEXT`, `ARRAY_CONSTRAIN`, `BYCOL` ✅, `BYROW` ✅, `CHOOSECOLS` ✅, `CHOOSEROWS` ✅, `DROP` ✅, `EXPAND`, `FILTER` ✅, `FLATTEN`, `FREQUENCY`, `GROWTH`, `HSTACK` ✅, `LINEST`, `LOGEST`, `MAKEARRAY` ✅, `MAP` ✅, `MDETERM`, `MINVERSE`, `MMULT`, `RANDARRAY`, `REDUCE` ✅, `SCAN` ✅, `SEQUENCE` ✅, `SORT` ✅, `SORTBY` ✅, `SORTN`, `SUMPRODUCT`, `SUMX2MY2`, `SUMX2PY2`, `SUMXMY2`, `TAKE` ✅, `TOCOL` ✅, `TOROW` ✅, `TRANSPOSE` ✅, `TREND`, `TRIMRANGE`, `UNIQUE` ✅, `VSTACK` ✅, `WRAPCOLS` ✅, `WRAPROWS` ✅

### Conversion / Parsing (17 total; 5 full, 1 partial)

`CONVERT`, `DATEVALUE` ✅, `DOLLAR`, `FIXED`, `N` ✅, `NUMBERVALUE`, `PERCENT`, `SUBTOTAL` 🟡, `T` ✅, `TEXT`, `TIMEVALUE` ✅, `TO_DATE`, `TO_DOLLARS`, `TO_PERCENT`, `TO_PURE_NUMBER`, `TO_TEXT`, `VALUE` ✅

### Web / External / Google-specific (17 total; 0 full, 0 partial)

`AI`, `DETECTLANGUAGE`, `ENCODEURL`, `FILTERXML`, `GOOGLEFINANCE`, `GOOGLETRANSLATE`, `HYPERLINK`, `IMAGE`, `IMPORTDATA`, `IMPORTFEED`, `IMPORTHTML`, `IMPORTRANGE`, `IMPORTXML`, `ISURL`, `QUERY`, `SPARKLINE`, `WEBSERVICE`

## Recommended Catch-up Order

1. Partial-parity cleanup after the broader array batch: full hidden-row and nested semantics for `SUBTOTAL` / `AGGREGATE`.
2. Cross-cutting array-lifting follow-up for already-shipped functions: on top of the landed lifting/coercion groundwork plus the shipped text and first logical follow-up batches, prioritize the remaining logical tail and any smaller text/math/date/conversion tails toward broader Excel-style element-wise lifting.
3. Remaining array-spill backlog after `MAP` / `REDUCE` / `SCAN`: `ARRAYFORMULA`, `ARRAYTOTEXT`, `ARRAY_CONSTRAIN`, `EXPAND`, `FLATTEN`, `RANDARRAY`, and matrix-oriented helpers such as `MMULT`, `SUMPRODUCT`, and `FREQUENCY`.
4. Optional spill-platform polish after the current exposure layer: stronger spill-ownership dependency modeling plus broader UI validation around selection, clipboard, formatting, and merged-cell interactions.

## Notes on Partial Flags

- `SUBTOTAL` is flagged partial because the engine currently supports the already-implemented aggregate function codes (`1`, `2`, `3`, `4`, `5`, `6`, `9`, plus `101`/`102`/`103`/`104`/`105`/`106`/`109`) but does not yet model hidden-row or nested-subtotal semantics.
- `AGGREGATE` is flagged partial because the engine currently supports the same implemented aggregate family as `SUBTOTAL`, with basic `ignore errors` option handling, but not the full Excel function-number and option surface.
- `COUNT`, `CHOOSE`, `INDEX`, `XLOOKUP`, `TAKE`, and `DROP` are no longer flagged partial: the engine now covers the intended direct-argument counting semantics plus the reference-return or array-shaping behavior needed for the existing spill-enabled flows.

## Excluded From the Main Backlog

- Excel compatibility aliases and legacy duplicates were not used to inflate the main backlog, even though they remain relevant for import compatibility.
- Legacy Excel code-page fidelity for `CHAR` / `CODE` is intentionally excluded from the roadmap backlog; this project is not targeting ANSI/Mac charset emulation as a parity goal.
- More broadly, we are not currently targeting the smaller family of legacy compatibility-text surfaces whose value is mostly import fidelity rather than modern spreadsheet authoring: byte-count / DBCS variants such as `LEFTB`, `RIGHTB`, `MIDB`, `LENB`, `FINDB`, `SEARCHB`, `REPLACEB`, plus older East-Asian compatibility helpers such as `ASC`, `DBCS`, and `PHONETIC`.
- Legacy semantic oddities that still matter for mainstream formula compatibility (for example `DATEDIF`, old `CEILING` / `FLOOR` sign rules, or serial-date quirks) are still tracked elsewhere in the audit backlog; this exclusion is only about low-priority compatibility-only surfaces.
- We do not currently intend to support formula semantics that depend on the UI/rendering layer rather than workbook data and formula inputs: font metrics, rendered text measurement, viewport/layout state, or visual row-height / column-width effects are out of scope as parity targets. If explicit metadata functions such as `CELL(...)` are ever scoped later, they should be treated as a separate product decision rather than implied by general formula parity.
- Excel cube/add-in buckets and Google's operator pseudo-functions were excluded because they are not the right near-term target for worksheet parity.
- If we want a second-pass report focused on import compatibility, we should add a dedicated appendix for legacy aliases like `BETADIST`, `CHIDIST`, and `CONFIDENCE`.
