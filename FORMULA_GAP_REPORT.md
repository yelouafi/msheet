# Spreadsheet Function Gap Report

Generated: 2026-04-22

## Scope

- Goal: compare `msheet`'s current formula surface against the mainstream Excel + Google Sheets worksheet-function surface, then turn that into a roadmap-friendly backlog.
- This file is the canonical planning document for formula parity. The conformity audit, batch docs, and review-finding notes are supporting evidence that should feed this backlog rather than act as separate roadmaps.
- Near-term shaping/spill implementation direction: when Excel and Google Sheets differ, `msheet` now follows Excel semantics for this batch.
- Explicit non-goal: we do not plan to emulate Excel's legacy machine-code-page behavior for `CHAR` / `CODE`. The current JS/Unicode-oriented behavior is acceptable for now; if we expand text-encoding coverage later, prefer Unicode-first functions such as `UNICHAR` / `UNICODE` rather than ANSI/Mac code-page fidelity.
- Locale/time policy: browser / `Intl` inference is acceptable as the default source for locale-sensitive parsing and formatting, as long as users can explicitly override settings such as date order, decimal separators, thousands separators, currency symbol, and later time zone if needed. Exact parity with desktop Excel's OS-level regional customization is not a roadmap requirement.
- Current engine inventory source: [`packages/engine/src/engine/formula/functions.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/formula/functions.ts:1), plus parser/evaluator support in [`packages/engine/src/engine/formula/evaluator.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/formula/evaluator.ts:1).
- Supporting evidence sources: the implemented-function evidence sweep consolidated below, per-batch evidence docs in [`docs/formula-function-conformity-audit/`](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit), the row-by-row non-aligned evidence matrix in [`non-aligned-evidence-matrix.md`](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/non-aligned-evidence-matrix.md:1), the forward-looking unsupported-function evidence set in [`docs/formula-function-unsupported/`](/Users/yelouafi/cod/demos/msheet/docs/formula-function-unsupported), and audit corrections in [`audit-review-findings.md`](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/audit-review-findings.md:1).
- Previous dedicated top-level docs for array lifting, shaping/spill, and implemented-function conformity have been folded into this report. Those files should now act only as short redirect/history notes, not parallel planning documents.
- Official catalogs used as primary sources: [Google Sheets function list](https://support.google.com/docs/table/25273?hl=en-GB), [Excel functions by category](https://support.microsoft.com/en-us/office/excel-functions-by-category-5f91f4e9-7b42-46d2-9bd1-63f26a86c0eb).
- Excel source last-published date observed in page metadata: 2026-02-26.

## Legend

- `✅` implemented in the current function registry and covered by the existing formula evaluator/tests.
- `🟡` partially implemented: there is a close implementation, but the current behavior is still a subset of Excel/Sheets semantics or is exposed via literals rather than a first-class function.
- No marker means not currently implemented.
- Important: the registry-level `✅` / `🟡` markers answer "is this function present in the product surface?" They do not mean the function is perfectly Excel-aligned. Audit labels such as `Aligned`, `Mostly aligned`, and `Partially aligned` are a separate quality/parity grading axis used in the evidence tables below.
- Coverage markers in this report are registry-level function-status markers, not a blanket claim of full dynamic-array composition parity for every supported argument shape. Cross-cutting array-lifting gaps are called out separately below.

## Snapshot

- Current canonical function registry: 454 worksheet-function definitions in code, spanning aggregates/statistics, conversion/parsing, date/time, financial, information, logical, lookup/reference, math, text, engineering, database, matrix algebra, and a much broader dynamic-array / spill surface.
- Normalized backlog in this report: 539 canonical worksheet functions across 13 categories.
- Current coverage across that normalized backlog: 504 full + 2 partial.
  Here, `full` means the function is implemented as a first-class surfaced function in the registry; `partial` means it exists only as a subset implementation. This is intentionally different from the audit-status grading below.
- Entirely missing worksheet-function families today: web / external / import only. Database and financial are now fully covered in the surfaced function inventory, and the remaining largest tails sit in text, information, lookup/reference, conversion/parsing, and the Google-/host-coupled follow-ons. The statistical lane is now down to the Google-only `AVERAGE.WEIGHTED` / `MARGINOFERROR` pair.
- Current implemented-function evidence sweep now spans batches 1-39 under [`docs/formula-function-conformity-audit/`](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit), including the post-batch-18 follow-ons for `LOOKUP` / `FORMULATEXT`, financial TVM and depreciation, array reducers, `CONVERT`, complex numbers, matrix algebra, regex / `BAHTTEXT`, database functions, trend / forecast arrays, core statistical distributions, discount/treasury finance, coupon schedule/duration, iterative cashflow, and the broader advanced statistics lane.
- Recent statistical follow-ons such as `FORECAST.ETS*` (batch 30) and `CONFIDENCE.T` (batch 33) now have deterministic conformity and headless engine coverage; use the latest local or CI vitest output for exact suite totals rather than treating this report as a live test ledger.
- The batch evidence tables are now caught up through batch 39.
- Draft batch-25 depreciation work uncovered one stale VDB expectation: `VDB(2400,300,10,6,10,2,TRUE)` should stay aligned with the standard declining-balance accumulation (`329.15`), not the previously copied `392.64` note. Archived Microsoft VDB examples do not publish that `392.64` case, so future VDB parity work should treat it as a documentation mismatch unless we capture a real Excel oracle that proves otherwise.
- Formula-platform groundwork now includes localized function names, locale-driven argument/decimal separators, locale-aware scalar parsing, volatile evaluation timestamps, an Excel-style spill foundation, array-lifted comparison evaluation, shared opt-in array-lifting helpers, split `CellValue` vs `FormulaResult` coercion helpers, a broader dynamic-array batch, and a much broader scalar-function lifting milestone: richer formula result types, `#SPILL!`, `#CALC!` for empty dynamic-array slices, spill projection from the anchor cell, spill-child dependency stabilization, implemented `FILTER` / `SORT` / `SORTBY` / `UNIQUE` / `CHOOSECOLS` / `CHOOSEROWS` / `TAKE` / `DROP` / `SEQUENCE` / `TRANSPOSE` / `HSTACK` / `VSTACK` / `TOCOL` / `TOROW` / `WRAPROWS` / `WRAPCOLS` / `MAKEARRAY` / `BYROW` / `BYCOL` / `MAP` / `REDUCE` / `SCAN`, lifted text/info helpers, lifted logical branching helpers, lifted binary operators, and lifted unary math/date/conversion/trig helpers.

### Category Summary

| Category | Total | Full | Partial | Missing |
| --- | ---: | ---: | ---: | ---: |
| Logical | 12 | 12 | 0 | 0 |
| Lookup & Reference | 21 | 16 | 0 | 5 |
| Math & Trig | 90 | 89 | 1 | 0 |
| Statistical | 145 | 143 | 0 | 2 |
| Text | 46 | 33 | 0 | 13 |
| Date & Time | 24 | 24 | 0 | 0 |
| Financial | 55 | 55 | 0 | 0 |
| Information | 22 | 15 | 0 | 7 |
| Database | 12 | 12 | 0 | 0 |
| Engineering | 56 | 55 | 0 | 1 |
| Array / Spill / Lambda | 42 | 40 | 0 | 2 |
| Conversion / Parsing | 17 | 10 | 1 | 6 |
| Web / External / Google-specific | 17 | 0 | 0 | 17 |
| **Total** | **539** | **504** | **2** | **33** |

Note: category rows intentionally follow overlapping vendor buckets; the `Total` row reflects the normalized de-duplicated backlog used in the snapshot above.

### Current msheet Formula Surface

- Aggregates/statistical: `SUM`, `SUMIF`, `SUMIFS`, `AVERAGE`, `AVERAGEIF`, `AVERAGEIFS`, `AVERAGEA`, `AVG`, `AVEDEV`, `CORREL`, `COUNT`, `COUNTIF`, `COUNTIFS`, `COUNTA`, `COUNTBLANK`, `COVAR`, `COVARIANCE.P`, `COVARIANCE.S`, `DEVSQ`, `GEOMEAN`, `HARMEAN`, `INTERCEPT`, `KURT`, `LARGE`, `MAX`, `MAXA`, `MAXIFS`, `MEDIAN`, `MIN`, `MINA`, `MINIFS`, `MODE`, `MODE.SNGL`, `PEARSON`, `PERCENTILE`, `PERCENTILE.EXC`, `PERCENTILE.INC`, `PERCENTRANK`, `PERCENTRANK.EXC`, `PERCENTRANK.INC`, `PERCENTOF`, `PERMUT`, `PERMUTATIONA`, `PRODUCT`, `QUARTILE`, `QUARTILE.EXC`, `QUARTILE.INC`, `RANK`, `RANK.EQ`, `RANK.AVG`, `RSQ`, `SKEW`, `SKEW.P`, `SLOPE`, `SMALL`, `STANDARDIZE`, `STDEV`, `STDEV.P`, `STDEV.S`, `STDEVA`, `STDEVP`, `STDEVPA`, `STEYX`, `SUBTOTAL`, `SUMPRODUCT`, `TRIMMEAN`, `VAR`, `VAR.P`, `VAR.S`, `VARA`, `VARP`, `VARPA`.
- Logical: `TRUE`, `FALSE`, `IF`, `IFERROR`, `IFNA`, `IFS`, `AND`, `OR`, `XOR`, `NOT`, `SWITCH`, `LAMBDA`.
- Lookup/reference: `ADDRESS`, `CHOOSE`, `COLUMN`, `COLUMNS`, `HLOOKUP`, `INDEX`, `INDIRECT`, `MATCH`, `OFFSET`, `ROW`, `ROWS`, `VLOOKUP`, `XLOOKUP`, `XMATCH`.
- Array / spill: `ARRAYTOTEXT`, `BYCOL`, `BYROW`, `CHOOSECOLS`, `CHOOSEROWS`, `DROP`, `EXPAND`, `FILTER`, `HSTACK`, `MAKEARRAY`, `MAP`, `MUNIT`, `RANDARRAY`, `REDUCE`, `SCAN`, `SEQUENCE`, `SORT`, `SORTBY`, `TAKE`, `TOCOL`, `TOROW`, `TRANSPOSE`, `TRIMRANGE`, `UNIQUE`, `VSTACK`, `WRAPCOLS`, `WRAPROWS`.
- Text: `ARABIC`, `CHAR`, `CODE`, `CONCATENATE`, `CONCAT`, `TEXTJOIN`, `TEXTBEFORE`, `TEXTAFTER`, `TEXTSPLIT`, `LEFT`, `RIGHT`, `MID`, `LEN`, `CLEAN`, `TRIM`, `EXACT`, `SUBSTITUTE`, `REPLACE`, `FIND`, `SEARCH`, `PROPER`, `REPT`, `ROMAN`, `UNICHAR`, `UNICODE`, `UPPER`, `LOWER`, `VALUETOTEXT`.
- Date/time: `DATE`, `TIME`, `TODAY`, `NOW`, `YEAR`, `MONTH`, `DAY`, `HOUR`, `MINUTE`, `SECOND`, `WEEKDAY`, `DAYS`, `DAYS360`, `DATEDIF`, `EDATE`, `EOMONTH`, `EPOCHTODATE`, `WORKDAY`, `WORKDAY.INTL`, `NETWORKDAYS`, `NETWORKDAYS.INTL`, `YEARFRAC`, `WEEKNUM`, `ISOWEEKNUM`.
- Information: `ERROR.TYPE`, `ISBLANK`, `ISNUMBER`, `ISTEXT`, `ISERROR`, `ISERR`, `ISFORMULA`, `ISNA`, `ISLOGICAL`, `ISNONTEXT`, `ISEVEN`, `ISODD`, `ISREF`, `NA`, `TYPE`.
- Conversion / parsing: `BASE`, `DATEVALUE`, `DECIMAL`, `DOLLAR`, `FIXED`, `N`, `NUMBERVALUE`, `T`, `TEXT`, `TIMEVALUE`, `VALUE`.
- Engineering / base conversion: `BIN2DEC`, `BIN2HEX`, `BIN2OCT`, `BITAND`, `BITLSHIFT`, `BITOR`, `BITRSHIFT`, `BITXOR`, `DEC2BIN`, `DEC2HEX`, `DEC2OCT`, `DELTA`, `ERF`, `ERF.PRECISE`, `ERFC`, `ERFC.PRECISE`, `GESTEP`, `HEX2BIN`, `HEX2DEC`, `HEX2OCT`, `OCT2BIN`, `OCT2DEC`, `OCT2HEX`.
- Financial: `DOLLARDE`, `DOLLARFR`, `FV`, `FVSCHEDULE`, `NPER`, `PMT`, `PV`, `RRI`, `SLN`, `SYD`.
- Lookup/reference follow-ons since the earlier snapshot: `LOOKUP`, `FORMULATEXT`.
- Array / matrix follow-ons: `ARRAY_CONSTRAIN`, `FLATTEN`, `FREQUENCY`, `SUMX2MY2`, `SUMX2PY2`, `SUMXMY2`, `MMULT`, `MDETERM`, `MINVERSE`.
- Statistical trend / distribution follow-ons: `FORECAST`, `FORECAST.LINEAR`, `FORECAST.ETS`, `FORECAST.ETS.CONFINT`, `FORECAST.ETS.SEASONALITY`, `FORECAST.ETS.STAT`, `LINEST`, `LOGEST`, `TREND`, `GROWTH`, `BINOM.DIST`, `BINOM.DIST.RANGE`, `BINOM.INV`, `BINOMDIST`, `CRITBINOM`, `EXPON.DIST`, `EXPONDIST`, `NORM.DIST`, `NORM.INV`, `NORM.S.DIST`, `NORM.S.INV`, `NORMDIST`, `NORMINV`, `NORMSDIST`, `NORMSINV`, `GAUSS`, `PHI`, `POISSON`, `POISSON.DIST`.
- Statistical advanced follow-ons: `FISHER`, `FISHERINV`, `MODE.MULT`, `CONFIDENCE`, `CONFIDENCE.NORM`, `CONFIDENCE.T`, `Z.TEST`, `ZTEST`, `BETA.DIST`, `BETA.INV`, `BETADIST`, `BETAINV`, `GAMMA`, `GAMMA.DIST`, `GAMMA.INV`, `GAMMADIST`, `GAMMAINV`, `CHISQ.DIST`, `CHISQ.DIST.RT`, `CHISQ.INV`, `CHISQ.INV.RT`, `CHISQ.TEST`, `CHIDIST`, `CHIINV`, `CHITEST`, `F.DIST`, `F.DIST.RT`, `F.INV`, `F.INV.RT`, `F.TEST`, `FDIST`, `FINV`, `FTEST`, `T.DIST`, `T.DIST.2T`, `T.DIST.RT`, `T.INV`, `T.INV.2T`, `T.TEST`, `TDIST`, `TINV`, `TTEST`, `LOGNORM.DIST`, `LOGNORM.INV`, `LOGINV`, `LOGNORMDIST`, `HYPGEOM.DIST`, `HYPGEOMDIST`, `NEGBINOM.DIST`, `NEGBINOMDIST`, `WEIBULL.DIST`, `WEIBULL`, `PROB`.
- Modern text follow-ons: `REGEXEXTRACT`, `REGEXREPLACE`, `REGEXTEST`, `REGEXMATCH`, `BAHTTEXT`.
- Engineering follow-ons: `CONVERT`, `COMPLEX`, `IMREAL`, `IMAGINARY`, `IMABS`, `IMARGUMENT`, `IMCONJUGATE`, `IMSUM`, `IMSUB`, `IMEXP`, `IMLN`, `IMLOG10`, `IMLOG2`, `IMSQRT`, `IMPOWER`, `IMDIV`, `IMPRODUCT`, `IMSIN`, `IMCOS`, `IMTAN`, `IMCOT`, `IMCSC`, `IMSEC`, `IMSINH`, `IMCOSH`, `IMTANH`, `IMCOTH`, `IMCSCH`, `IMSECH`, `BESSELI`, `BESSELJ`, `BESSELK`, `BESSELY`.
- Financial follow-ons: `PPMT`, `IPMT`, `ISPMT`, `EFFECT`, `NOMINAL`, `PDURATION`, `NPV`, `DB`, `DDB`, `VDB`.
- Financial advanced follow-ons: `DISC`, `INTRATE`, `RECEIVED`, `PRICEDISC`, `YIELDDISC`, `TBILLEQ`, `TBILLPRICE`, `TBILLYIELD`, `RATE`, `IRR`, `MIRR`, `XNPV`, `XIRR`, `CUMIPMT`, `CUMPRINC`, `COUPDAYBS`, `COUPDAYS`, `COUPDAYSNC`, `COUPNCD`, `COUPNUM`, `COUPPCD`, `DURATION`, `MDURATION`, `ACCRINT`, `ACCRINTM`, `AMORDEGRC`, `AMORLINC`, `PRICE`, `PRICEMAT`, `YIELD`, `YIELDMAT`, `ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE`, `ODDLYIELD`.
- Database: `DAVERAGE`, `DCOUNT`, `DCOUNTA`, `DGET`, `DMAX`, `DMIN`, `DPRODUCT`, `DSTDEV`, `DSTDEVP`, `DSUM`, `DVAR`, `DVARP`.
- Math: `ABS`, `ACOS`, `ACOSH`, `ACOT`, `ACOTH`, `ASIN`, `ASINH`, `ATAN`, `ATAN2`, `ATANH`, `CEILING`, `CEILING.MATH`, `CEILING.PRECISE`, `COMBIN`, `COMBINA`, `COS`, `COSH`, `COT`, `COTH`, `CSC`, `CSCH`, `DEGREES`, `EVEN`, `EXP`, `FACT`, `FACTDOUBLE`, `FLOOR`, `FLOOR.MATH`, `FLOOR.PRECISE`, `GAMMALN`, `GAMMALN.PRECISE`, `GCD`, `INT`, `ISO.CEILING`, `LCM`, `LN`, `LOG`, `LOG10`, `MOD`, `MROUND`, `MULTINOMIAL`, `ODD`, `PI`, `POWER`, `QUOTIENT`, `RADIANS`, `RAND`, `RANDBETWEEN`, `ROUND`, `ROUNDDOWN`, `ROUNDUP`, `SEC`, `SECH`, `SERIESSUM`, `SIGN`, `SIN`, `SINH`, `SQRT`, `SQRTPI`, `SUMSQ`, `TAN`, `TANH`, `TRUNC`.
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
    - text: `SEARCH`, `FIND`, `LEN`, `LOWER`, `UPPER`, `TRIM`, `CLEAN`, `EXACT`, `LEFT`, `RIGHT`, `MID`, `SUBSTITUTE`, `REPLACE`, `PROPER`, `REPT`, `CHAR`, `CODE`, `T`, `ARABIC`, `ROMAN`, `TEXTBEFORE`, `TEXTAFTER`, `UNICHAR`, and `UNICODE`, while `CONCATENATE` / `CONCAT` / `TEXTJOIN` stay scalar and flatten or concatenate array-like inputs
    - information: `ISNUMBER`, `ISTEXT`, `ISERROR`, `ISERR`, `ISNA`, `ISBLANK`, and `ERROR.TYPE`
    - logical branching: `IF`, `IFERROR`, `IFNA`, `NOT`, `IFS`, and `SWITCH`
    - unary math/date/conversion: `ABS`, `SQRT`, `SQRTPI`, `SIGN`, `EXP`, `LN`, `LOG10`, `RADIANS`, `DEGREES`, `SIN`, `COS`, `TAN`, `SINH`, `COSH`, `TANH`, `SEC`, `CSC`, `COT`, `SECH`, `CSCH`, `COTH`, `ACOS`, `ASIN`, `ATAN`, `ACOT`, `ACOSH`, `ASINH`, `ATANH`, `ACOTH`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `INT`, `TRUNC`, `YEAR`, `MONTH`, `DAY`, `VALUE`, `DATEVALUE`, and `TIMEVALUE`
- The remaining lifting gap is now narrower:
  - reducer-style logical helpers still intentionally stay conservative, especially `AND`, `OR`, and `XOR`
  - a smaller tail of scalar-only numeric helpers still does not lift, with likely next candidates including `LOG`, `MOD`, `POWER`, and `QUOTIENT`
  - some already-array-returning or reference-returning helpers are intentionally delayed for generic lifting because promoting their selector/control args would require explicit array-of-arrays flattening rules, array-of-ranges semantics, or variable-shape broadcast policy that Excel does not document cleanly for v1. Current delayed examples include `TEXTJOIN`, `TEXTSPLIT`, `OFFSET`, `INDIRECT`, `INDEX`, `RANDARRAY`, `SEQUENCE`, `EXPAND`, `TOCOL`, `TOROW`, `WRAPROWS`, `WRAPCOLS`, `MAKEARRAY`, `TAKE`, `DROP`, `SORT`, `SORTBY`, `UNIQUE`, `MUNIT`, `TRIMRANGE`, and `XLOOKUP`.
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
  - [`packages/engine/src/engine/formula/array-lifting.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/formula/array-lifting.ts:1)
  - [`packages/engine/src/engine/formula/coercion.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/formula/coercion.ts:1)
  - [`packages/engine/src/engine/formula/reference-value.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/formula/reference-value.ts:1)
  - [`packages/engine/src/engine/formula/evaluator.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/formula/evaluator.ts:1)
  - representative remaining scalar call sites in [`packages/engine/src/engine/formula/function-groups/logical.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/formula/function-groups/logical.ts:1) plus the smaller remaining text tail in [`packages/engine/src/engine/formula/function-groups/text.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/formula/function-groups/text.ts:1), along with any later unary helpers in [`packages/engine/src/engine/formula/function-groups/math.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/formula/function-groups/math.ts:1), [`packages/engine/src/engine/formula/function-groups/date.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/formula/function-groups/date.ts:1), and [`packages/engine/src/engine/formula/function-groups/conversion.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/formula/function-groups/conversion.ts:1)

## Delivered Foundations

### Shaping / spill platform

- The engine now has a real dynamic-array result pipeline instead of scalarizing every final formula result.
- Delivered foundation pieces include:
  - richer formula result typing for scalar, reference, and computed-array outputs
  - Excel-style spill projection from the anchor cell
  - `#SPILL!` for blocked targets and `#CALC!` for empty dynamic-array slices
  - spill-child metadata plus conservative dependency stabilization
  - anchor-first edit/selection behavior so spill children resolve back to the formula cell
- Implemented shaping / spill function surface now includes `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `SEQUENCE`, `RANDARRAY`, `EXPAND`, `TRANSPOSE`, `TRIMRANGE`, `HSTACK`, `VSTACK`, `TOCOL`, `TOROW`, `WRAPROWS`, `WRAPCOLS`, `MAKEARRAY`, `BYROW`, `BYCOL`, `MAP`, `REDUCE`, and `SCAN`.
- Remaining work is no longer "build the spill engine"; it is function-level parity cleanup, tighter shape/error contracts, and selective UI validation around the already-shipped platform.

### Array lifting / scalar composition

- The engine now has shared opt-in lifting infrastructure plus a split between cell-level coercion and scalarized `FormulaResult` coercion.
- Delivered lifting coverage now includes:
  - comparison plus arithmetic/concatenation operators `+`, `-`, `*`, `/`, `^`, and `&`
  - text helpers such as `SEARCH`, `FIND`, `LEN`, `LOWER`, `UPPER`, `TRIM`, `CLEAN`, `EXACT`, `LEFT`, `RIGHT`, `MID`, `SUBSTITUTE`, `REPLACE`, `PROPER`, `REPT`, `CHAR`, `CODE`, `T`, `ARABIC`, `ROMAN`, `TEXTBEFORE`, `TEXTAFTER`, `UNICHAR`, and `UNICODE`
  - information helpers `ISNUMBER`, `ISTEXT`, `ISERROR`, `ISERR`, `ISNA`, `ISBLANK`, and `ERROR.TYPE`
  - logical branching helpers `IF`, `IFERROR`, `IFNA`, `NOT`, `IFS`, and `SWITCH`
  - unary/binary math, date, and conversion helpers including `ABS`, `SQRT`, `SQRTPI`, `SIGN`, `EXP`, `LN`, `LOG`, `LOG10`, `MOD`, `POWER`, `QUOTIENT`, `ATAN2`, trig families, significance-rounding helpers, `INT`, `TRUNC`, `YEAR`, `MONTH`, `DAY`, `VALUE`, `DATEVALUE`, and `TIMEVALUE`
- The remaining tail is now mostly policy and parity cleanup rather than missing infrastructure: reducer-style logical helpers still stay conservative, some scalar-only helpers still do not lift, and advanced broadcasting remains intentionally out of scope.

## Implemented-Function Evidence Sweep

- The implemented-function conformity sweep now spans batches `1-39` under [`docs/formula-function-conformity-audit/`](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit).
- Use the per-batch docs for function-level evidence and citations, and use [`non-aligned-evidence-matrix.md`](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/non-aligned-evidence-matrix.md:1) to track the follow-up lane for every non-`Aligned` row.
- The old branch-local status totals and 1-18 batch summary table were retired here because they kept drifting behind the live audit docs. This report now tracks product-surface coverage and current planning consequences, while the batch docs remain the source of truth for function-by-function grades.

### Recent Batch Additions

These are the post-batch-18 audit docs that materially changed the current surface and this report's backlog counts:

| Batch | Scope | Report |
| --- | --- | --- |
| 19 | Lookup and formula text | [batch-19-lookup-formula-text.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-19-lookup-formula-text.md) |
| 20 | Financial TVM follow-ons | [batch-20-financial-tvm-follow-ons.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-20-financial-tvm-follow-ons.md) |
| 21 | Array reducers and light spill | [batch-21-array-reducers.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-21-array-reducers.md) |
| 22 | Engineering `CONVERT` | [batch-22-engineering-convert.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-22-engineering-convert.md) |
| 23 | Engineering complex core | [batch-23-engineering-complex-core.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-23-engineering-complex-core.md) |
| 24 | Matrix algebra | [batch-24-matrix-algebra.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-24-matrix-algebra.md) |
| 25 | Financial depreciation | [batch-25-financial-depreciation.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-25-financial-depreciation.md) |
| 26 | Engineering complex advanced | [batch-26-engineering-complex-advanced.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-26-engineering-complex-advanced.md) |
| 27 | Engineering Bessel | [batch-27-engineering-bessel.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-27-engineering-bessel.md) |
| 28 | Text regex + `BAHTTEXT` | [batch-28-text-regex.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-28-text-regex.md) |
| 29 | Database | [batch-29-database.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-29-database.md) |
| 30 | Statistics trend / forecast arrays | [batch-30-statistics-trend.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-30-statistics-trend.md) |
| 31 | Statistics distributions core | [batch-31-statistics-distributions-core.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-31-statistics-distributions-core.md) |
| 32 | Financial discount / treasury | [batch-32-financial-discount-treasury.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-32-financial-discount-treasury.md) |
| 33 | Statistics easy wins | [batch-33-statistics-easy.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-33-statistics-easy.md) |
| 34 | Financial iterative cashflow | [batch-34-financial-iterative-cashflow.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-34-financial-iterative-cashflow.md) |
| 35 | Statistics beta / gamma | [batch-35-statistics-beta-gamma.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-35-statistics-beta-gamma.md) |
| 36 | Financial coupon schedule / duration | [batch-36-financial-coupon-schedule-duration.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-36-financial-coupon-schedule-duration.md) |
| 37 | Statistics chi / F | [batch-37-statistics-chi-f.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-37-statistics-chi-f.md) |
| 38 | Statistics T / lognorm / discrete | [batch-38-statistics-t-lognorm-discrete.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-38-statistics-t-lognorm-discrete.md) |
| 39 | Financial pricing / accrual / odd coupon | [batch-39-financial-pricing-accrual-odd-coupon.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-39-financial-pricing-accrual-odd-coupon.md) |

### Highest-Priority Implemented-Function Gaps

- `SUBTOTAL` and `AGGREGATE` row-visibility / filter-state semantics remain **under review**. Correct hidden-row, filtered-row, and nested-aggregate behavior requires evaluation-context metadata; not part of any current remediation batch.
- `AGGREGATE` function_num coverage: `7/8/10/11/13/15–19` remain unimplemented.
- Post-batch-18 landings now also include the batch-30/33 follow-ons plus the full batch-32..39 lane: `FORECAST.ETS*`, `MODE.MULT`, `FISHER*`, `CONFIDENCE*`, `Z.TEST` / `ZTEST`, `BETA*`, `GAMMA*`, chi-square / F, T / lognormal / hypergeometric / negative-binomial / Weibull, `PROB`, financial discount/treasury, iterative cashflow, coupon schedule/duration, and pricing/accrual/odd coupon.
- The remaining implemented-function parity gaps are now narrower and more semantic than structural:
  - `SUBTOTAL` / `AGGREGATE` still lack Excel's hidden-row / filtered-row / nested-aggregate visibility semantics, and `AGGREGATE` still misses function_num `7/8/10/11/13/15–19`.
  - `CHOOSE` scalar and range-endpoint forms are in scope and implemented; Excel's array-valued `index_num` broadcast form is explicitly excluded for v1 under the broader non-scalar-broadcasting non-goal.
  - `INDIRECT` still only supports A1-style references; the `FALSE` / R1C1 mode is not implemented.
  - generic array lifting for already-array-returning helpers remains intentionally delayed rather than accidentally missing. The current policy is to defer broadcast promotion for `TEXTSPLIT`, `XLOOKUP`, and the broader reference/shape family (`OFFSET`, `INDEX`, `SEQUENCE`, `TAKE`, `DROP`, `SORT`, `SORTBY`, `UNIQUE`, `EXPAND`, `TOCOL`, `TOROW`, `WRAPROWS`, `WRAPCOLS`, `MAKEARRAY`, `MUNIT`, `TRIMRANGE`, plus related selector-driven helpers) until we choose a stable flattened-result contract for nested-array and variable-shape outputs. `CHOOSE`'s array-valued selector form is excluded rather than queued in this lane.
  - `REGEXEXTRACT` / `REGEXREPLACE` / `REGEXTEST` are now shipped behind a JavaScript `RegExp` compatibility shim rather than full Excel-PCRE2 parity. The current supported / unsupported surface is documented in [batch-28-text-regex.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-28-text-regex.md).
  - `TIME` still has looser domain validation than Excel's documented `0..32767` contract.
  - `ISEVEN` / `ISODD` remain more permissive than Microsoft docs on some nonnumeric coercions.
  - `IF`, `IFERROR`, and `IFNA` still have eager-evaluation caveats in array/fallback paths even though the audited examples now pass.
  - `ARABIC` remains permissive on invalid Roman numeral forms, and `SERIESSUM` still only accepts literal-range coefficient sets.
- `XLOOKUP` omitted-leading-arg form (`=XLOOKUP(,...)`) is still rejected at parse time.
- `CODE` still uses JS UTF-16 code units for the `128..159` range; Windows-1252 glyphs differ.
- Locale/OS parser coupling for `VALUE`, `DATEVALUE`, and `TIMEVALUE` remains a known secondary gap; browser/override policy is acceptable for product direction but is not literal Excel parity.
- `POWER` overflow/invalid cases surface as `#VALUE!` instead of Excel-style numeric errors (`#NUM!`).
- Approximate lookup ordering across mixed types (numbers, text, booleans) in `MATCH`, `VLOOKUP`, `HLOOKUP` still diverges from Excel's documented sort order.

## Unsupported-Function Evidence Set

- Detailed vendor-spec evidence for currently-unimplemented functions lives in [`docs/formula-function-unsupported/`](/Users/yelouafi/cod/demos/msheet/docs/formula-function-unsupported) (see the [index](/Users/yelouafi/cod/demos/msheet/docs/formula-function-unsupported/README.md) for batch breakdown and cross-cutting findings).
- That set is now partly historical: several entries researched there have since shipped and are superseded by the conformity docs for batches 19-39. The README and the affected unsupported docs now call this out explicitly instead of pretending those functions are still open gaps.
- Scope still covers the remaining not-yet-implemented tails across statistical (now mainly the Google-only pair), engineering, lookup/reference, information, LAMBDA, array/matrix, text, conversion/parsing, and web/external work. Source policy matches the implemented-function audit: Microsoft Support primary, Google Sheets secondary where Microsoft is missing or the function is Google-native, other sources labeled explicitly.
- When a function moves from unsupported to implemented, its unsupported entry should be treated as archived source research and the current status should live in a batch doc under `docs/formula-function-conformity-audit/` plus this report.

## Consolidated Planning Model

- Treat this report as the single place for roadmap scope, prioritization, non-goals, and cross-cutting parity themes.
- Treat the batch docs under [`docs/formula-function-conformity-audit/`](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit) as the detailed evidence ledger for already-implemented functions, not as a second backlog.
- Treat [`docs/formula-function-unsupported/`](/Users/yelouafi/cod/demos/msheet/docs/formula-function-unsupported) as the detailed evidence ledger for not-yet-implemented functions. It is supporting evidence, not a competing roadmap.
- Treat array lifting / spill behavior, coercion policy, parser gaps, locale coupling, lookup semantics, and error contracts as parity axes inside this backlog. They should not fork into separate planning documents just because they cut across many functions.
- When an audit batch surfaces a rating correction, missing function row, or new engine-wide gap, fold the planning consequence back into this file and leave the batch docs at function-evidence granularity.
- Temporary review artifacts such as [`audit-review-findings.md`](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/audit-review-findings.md:1) are useful for reconciliation work, but they should converge back into either this report or the batch evidence docs once incorporated.

## Harness-Driven Execution Policy

- Formula parity work should begin with deterministic headless cases in [`packages/engine/src/engine/formula/__tests__/conformity-audit/`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/formula/__tests__/conformity-audit), then flow outward into implementation and documentation updates.
- Prefer the audit harness in [`harness.ts`](/Users/yelouafi/cod/demos/msheet/packages/engine/src/engine/formula/__tests__/conformity-audit/harness.ts:1) over ad hoc test helpers. The harness now gives us a fixed default locale/date/number context, injectable clocks, parse/tokenize-to-`#VALUE!` normalization, `excelSerial(...)` for pre-1900 expectations, and explicit `conformityTarget` labels.
- Use `conformityTarget: "excel"` as the default, `google-baseline` for intentional non-Excel functions such as `EPOCHTODATE`, `browser-policy` for accepted browser/`Intl` behavior, and `excluded` for documented non-goals such as legacy code-page fidelity.
- Keep locale/time-sensitive tests deterministic unless the purpose of the case is to exercise override or browser-policy behavior. The audit harness should model a stable baseline first and only opt into host-sensitive behavior explicitly.
- If a function is listed in a batch evidence table, it should have at least one corresponding harness case in that batch's test file. The coverage gate exists to stop doc/test drift, including for not-yet-implemented functions that are intentionally documented as gaps.
- UI/rendering-layer behavior is not a formula-parity target, so it should not drive conformity harness design unless a future metadata function is explicitly scoped.
- Preferred sequence for parity work:
  1. Add or tighten the deterministic audit-harness case.
  2. Implement the engine change.
  3. Re-run the narrow conformity batch and any directly-related headless engine tests.
  4. Update the batch evidence doc.
  5. Update this gap report if the change affects prioritization, track wording, or project scope.

## Category Inventory

The categories below are lightly normalized from the two vendor catalogs. Excel compatibility-only buckets, cube/add-in buckets, and Google's internal operator bucket are intentionally excluded from the main backlog.

### Logical (12 total; 12 full, 0 partial)

`AND` ✅, `FALSE` ✅, `IF` ✅, `IFERROR` ✅, `IFNA` ✅, `IFS` ✅, `LAMBDA` ✅, `NOT` ✅, `OR` ✅, `SWITCH` ✅, `TRUE` ✅, `XOR` ✅

### Lookup & Reference (21 total; 16 full, 0 partial)

`ADDRESS` ✅, `AREAS`, `CHOOSE` ✅, `COLUMN` ✅, `COLUMNS` ✅, `FORMULATEXT` ✅, `GETPIVOTDATA`, `GROUPBY`, `HLOOKUP` ✅, `INDEX` ✅, `INDIRECT` ✅, `LOOKUP` ✅, `MATCH` ✅, `OFFSET` ✅, `PIVOTBY`, `ROW` ✅, `ROWS` ✅, `RTD`, `VLOOKUP` ✅, `XLOOKUP` ✅, `XMATCH` ✅

### Math & Trig (90 total; 89 full, 1 partial)

`ABS` ✅, `ACOS` ✅, `ACOSH` ✅, `ACOT` ✅, `ACOTH` ✅, `AGGREGATE` 🟡, `ARABIC` ✅, `ASIN` ✅, `ASINH` ✅, `ATAN` ✅, `ATAN2` ✅, `ATANH` ✅, `BASE` ✅, `CEILING` ✅, `CEILING.MATH` ✅, `CEILING.MATHS` ✅, `CEILING.PRECISE` ✅, `COMBIN` ✅, `COMBINA` ✅, `COS` ✅, `COSH` ✅, `COT` ✅, `COTH` ✅, `CSC` ✅, `CSCH` ✅, `DECIMAL` ✅, `DEGREES` ✅, `DELTA` ✅, `ERFC` ✅, `ERFC.PRECISE` ✅, `EVEN` ✅, `EXP` ✅, `FACT` ✅, `FACTDOUBLE` ✅, `FLOOR` ✅, `FLOOR.MATH` ✅, `FLOOR.PRECISE` ✅, `GAMMALN` ✅, `GAMMALN.PRECISE` ✅, `GCD` ✅, `GESTEP` ✅, `IMLN` ✅, `IMPOWER` ✅, `IMSQRT` ✅, `INT` ✅, `ISEVEN` ✅, `ISO.CEILING` ✅, `ISODD` ✅, `LCM` ✅, `LN` ✅, `LOG` ✅, `LOG10` ✅, `MOD` ✅, `MROUND` ✅, `MULTINOMIAL` ✅, `MUNIT` ✅, `ODD` ✅, `PERCENTOF` ✅, `PI` ✅, `POWER` ✅, `PRODUCT` ✅, `QUOTIENT` ✅, `RADIANS` ✅, `RAND` ✅, `RANDARRAY` ✅, `RANDBETWEEN` ✅, `ROMAN` ✅, `ROUND` ✅, `ROUNDDOWN` ✅, `ROUNDUP` ✅, `SEC` ✅, `SECH` ✅, `SERIESSUM` ✅, `SIGN` ✅, `SIN` ✅, `SINH` ✅, `SQRT` ✅, `SQRTPI` ✅, `SUM` ✅, `SUMIF` ✅, `SUMIFS` ✅, `SUMSQ` ✅, `TAN` ✅, `TANH` ✅, `TRUNC` ✅, `BITAND` ✅, `BITLSHIFT` ✅, `BITOR` ✅, `BITRSHIFT` ✅, `BITXOR` ✅

### Statistical (145 total; 143 full, 0 partial)

`AVEDEV` ✅, `AVERAGE` ✅, `AVERAGE.WEIGHTED`, `AVERAGEA` ✅, `AVERAGEIF` ✅, `AVERAGEIFS` ✅, `BETA.DIST` ✅, `BETA.INV` ✅, `BETADIST` ✅, `BETAINV` ✅, `BINOM.DIST` ✅, `BINOM.DIST.RANGE` ✅, `BINOM.INV` ✅, `BINOMDIST` ✅, `CHIDIST` ✅, `CHIINV` ✅, `CHISQ.DIST` ✅, `CHISQ.DIST.RT` ✅, `CHISQ.INV` ✅, `CHISQ.INV.RT` ✅, `CHISQ.TEST` ✅, `CHITEST` ✅, `CONFIDENCE` ✅, `CONFIDENCE.NORM` ✅, `CONFIDENCE.T` ✅, `CORREL` ✅, `COUNT` ✅, `COUNTIF` ✅, `COUNTIFS` ✅, `COUNTA` ✅, `COVAR` ✅, `COVARIANCE.P` ✅, `COVARIANCE.S` ✅, `CRITBINOM` ✅, `DEVSQ` ✅, `EXPON.DIST` ✅, `EXPONDIST` ✅, `F.DIST` ✅, `F.DIST.RT` ✅, `F.INV` ✅, `F.INV.RT` ✅, `F.TEST` ✅, `FDIST` ✅, `FINV` ✅, `FISHER` ✅, `FISHERINV` ✅, `FORECAST` ✅, `FORECAST.ETS` ✅, `FORECAST.ETS.CONFINT` ✅, `FORECAST.ETS.SEASONALITY` ✅, `FORECAST.ETS.STAT` ✅, `FORECAST.LINEAR` ✅, `FTEST` ✅, `GAMMA` ✅, `GAMMA.DIST` ✅, `GAMMA.INV` ✅, `GAMMADIST` ✅, `GAMMAINV` ✅, `GAMMALN` ✅, `GAMMALN.PRECISE` ✅, `GAUSS` ✅, `GEOMEAN` ✅, `HARMEAN` ✅, `HYPGEOM.DIST` ✅, `HYPGEOMDIST` ✅, `INTERCEPT` ✅, `KURT` ✅, `LARGE` ✅, `LOGINV` ✅, `LOGNORM.DIST` ✅, `LOGNORM.INV` ✅, `LOGNORMDIST` ✅, `MARGINOFERROR`, `MAX` ✅, `MAXA` ✅, `MAXIFS` ✅, `MEDIAN` ✅, `MIN` ✅, `MINA` ✅, `MINIFS` ✅, `MODE` ✅, `MODE.MULT` ✅, `MODE.SNGL` ✅, `NEGBINOM.DIST` ✅, `NEGBINOMDIST` ✅, `NORM.DIST` ✅, `NORM.INV` ✅, `NORM.S.DIST` ✅, `NORM.S.INV` ✅, `NORMDIST` ✅, `NORMINV` ✅, `NORMSDIST` ✅, `NORMSINV` ✅, `PEARSON` ✅, `PERCENTILE` ✅, `PERCENTILE.EXC` ✅, `PERCENTILE.INC` ✅, `PERCENTRANK` ✅, `PERCENTRANK.EXC` ✅, `PERCENTRANK.INC` ✅, `PERMUT` ✅, `PERMUTATIONA` ✅, `PHI` ✅, `POISSON` ✅, `POISSON.DIST` ✅, `PROB` ✅, `QUARTILE` ✅, `QUARTILE.EXC` ✅, `QUARTILE.INC` ✅, `RANK` ✅, `RANK.AVG` ✅, `RANK.EQ` ✅, `RSQ` ✅, `SKEW` ✅, `SKEW.P` ✅, `SLOPE` ✅, `SMALL` ✅, `STANDARDIZE` ✅, `STDEV` ✅, `STDEV.P` ✅, `STDEV.S` ✅, `STDEVA` ✅, `STDEVP` ✅, `STDEVPA` ✅, `STEYX` ✅, `T.DIST` ✅, `T.DIST.2T` ✅, `T.DIST.RT` ✅, `T.INV` ✅, `T.INV.2T` ✅, `T.TEST` ✅, `TDIST` ✅, `TINV` ✅, `TRIMMEAN` ✅, `TTEST` ✅, `VAR` ✅, `VAR.P` ✅, `VAR.S` ✅, `VARA` ✅, `VARP` ✅, `VARPA` ✅, `WEIBULL` ✅, `WEIBULL.DIST` ✅, `Z.TEST` ✅, `ZTEST` ✅

### Text (46 total; 33 full, 0 partial)

`ARABIC` ✅, `ASC`, `BAHTTEXT` ✅, `CHAR` ✅, `CLEAN` ✅, `CODE` ✅, `CONCAT` ✅, `CONCATENATE` ✅, `DBCS`, `EXACT` ✅, `FIND` ✅, `FINDB`, `JOIN`, `LEFT` ✅, `LEFTB`, `LEN` ✅, `LENB`, `LOWER` ✅, `MID` ✅, `MIDB`, `PHONETIC`, `PROPER` ✅, `REGEXEXTRACT` ✅, `REGEXMATCH` ✅, `REGEXREPLACE` ✅, `REGEXTEST` ✅, `REPLACE` ✅, `REPLACEB`, `REPT` ✅, `RIGHT` ✅, `RIGHTB`, `ROMAN` ✅, `SEARCH` ✅, `SEARCHB`, `SPLIT`, `SUBSTITUTE` ✅, `TEXTAFTER` ✅, `TEXTBEFORE` ✅, `TEXTJOIN` ✅, `TEXTSPLIT` ✅, `TRANSLATE`, `TRIM` ✅, `UNICHAR` ✅, `UNICODE` ✅, `UPPER` ✅, `VALUETOTEXT` ✅

### Date & Time (24 total; 24 full, 0 partial)

`DATE` ✅, `DATEDIF` ✅, `DAY` ✅, `DAYS` ✅, `DAYS360` ✅, `EDATE` ✅, `EOMONTH` ✅, `EPOCHTODATE` ✅, `HOUR` ✅, `ISOWEEKNUM` ✅, `MINUTE` ✅, `MONTH` ✅, `NETWORKDAYS` ✅, `NETWORKDAYS.INTL` ✅, `NOW` ✅, `SECOND` ✅, `TIME` ✅, `TODAY` ✅, `WEEKDAY` ✅, `WEEKNUM` ✅, `WORKDAY` ✅, `WORKDAY.INTL` ✅, `YEAR` ✅, `YEARFRAC` ✅

### Financial (55 total; 55 full, 0 partial)

`ACCRINT` ✅, `ACCRINTM` ✅, `AMORDEGRC` ✅, `AMORLINC` ✅, `COUPDAYBS` ✅, `COUPDAYS` ✅, `COUPDAYSNC` ✅, `COUPNCD` ✅, `COUPNUM` ✅, `COUPPCD` ✅, `CUMIPMT` ✅, `CUMPRINC` ✅, `DB` ✅, `DDB` ✅, `DISC` ✅, `DOLLARDE` ✅, `DOLLARFR` ✅, `DURATION` ✅, `EFFECT` ✅, `FV` ✅, `FVSCHEDULE` ✅, `INTRATE` ✅, `IPMT` ✅, `IRR` ✅, `ISPMT` ✅, `MDURATION` ✅, `MIRR` ✅, `NOMINAL` ✅, `NPER` ✅, `NPV` ✅, `ODDFPRICE` ✅, `ODDFYIELD` ✅, `ODDLPRICE` ✅, `ODDLYIELD` ✅, `PDURATION` ✅, `PMT` ✅, `PPMT` ✅, `PRICE` ✅, `PRICEDISC` ✅, `PRICEMAT` ✅, `PV` ✅, `RATE` ✅, `RECEIVED` ✅, `RRI` ✅, `SLN` ✅, `SYD` ✅, `TBILLEQ` ✅, `TBILLPRICE` ✅, `TBILLYIELD` ✅, `VDB` ✅, `XIRR` ✅, `XNPV` ✅, `YIELD` ✅, `YIELDDISC` ✅, `YIELDMAT` ✅

### Information (22 total; 15 full, 0 partial)

`CELL`, `ERROR.TYPE` ✅, `INFO`, `ISBLANK` ✅, `ISDATE`, `ISEMAIL`, `ISERR` ✅, `ISERROR` ✅, `ISEVEN` ✅, `ISFORMULA` ✅, `ISLOGICAL` ✅, `ISNA` ✅, `ISNONTEXT` ✅, `ISNUMBER` ✅, `ISODD` ✅, `ISOMITTED`, `ISREF` ✅, `ISTEXT` ✅, `NA` ✅, `SHEETS`, `STOCKHISTORY`, `TYPE` ✅

### Database (12 total; 12 full, 0 partial)

`DAVERAGE` ✅, `DCOUNT` ✅, `DCOUNTA` ✅, `DGET` ✅, `DMAX` ✅, `DMIN` ✅, `DPRODUCT` ✅, `DSTDEV` ✅, `DSTDEVP` ✅, `DSUM` ✅, `DVAR` ✅, `DVARP` ✅

### Engineering (56 total; 55 full, 0 partial)

`BESSELI` ✅, `BESSELJ` ✅, `BESSELK` ✅, `BESSELY` ✅, `BIN2DEC` ✅, `BIN2HEX` ✅, `BIN2OCT` ✅, `BITAND` ✅, `BITLSHIFT` ✅, `BITOR` ✅, `BITRSHIFT` ✅, `BITXOR` ✅, `COMPLEX` ✅, `DEC2BIN` ✅, `DEC2HEX` ✅, `DEC2OCT` ✅, `DELTA` ✅, `ERF` ✅, `ERF.PRECISE` ✅, `ERFC` ✅, `ERFC.PRECISE` ✅, `GESTEP` ✅, `HEX2BIN` ✅, `HEX2DEC` ✅, `HEX2OCT` ✅, `IMABS` ✅, `IMAGINARY` ✅, `IMARGUMENT` ✅, `IMCONJUGATE` ✅, `IMCOS` ✅, `IMCOSH` ✅, `IMCOT` ✅, `IMCOTH` ✅, `IMCSC` ✅, `IMCSCH` ✅, `IMDIV` ✅, `IMEXP` ✅, `IMLN` ✅, `IMLOG`, `IMLOG10` ✅, `IMLOG2` ✅, `IMPOWER` ✅, `IMPRODUCT` ✅, `IMREAL` ✅, `IMSEC` ✅, `IMSECH` ✅, `IMSIN` ✅, `IMSINH` ✅, `IMSQRT` ✅, `IMSUB` ✅, `IMSUM` ✅, `IMTAN` ✅, `IMTANH` ✅, `OCT2BIN` ✅, `OCT2DEC` ✅, `OCT2HEX` ✅

### Array / Spill / Lambda (42 total; 40 full, 0 partial)

`ARRAYFORMULA`, `ARRAYTOTEXT` ✅, `ARRAY_CONSTRAIN` ✅, `BYCOL` ✅, `BYROW` ✅, `CHOOSECOLS` ✅, `CHOOSEROWS` ✅, `DROP` ✅, `EXPAND` ✅, `FILTER` ✅, `FLATTEN` ✅, `FREQUENCY` ✅, `GROWTH` ✅, `HSTACK` ✅, `LINEST` ✅, `LOGEST` ✅, `MAKEARRAY` ✅, `MAP` ✅, `MDETERM` ✅, `MINVERSE` ✅, `MMULT` ✅, `RANDARRAY` ✅, `REDUCE` ✅, `SCAN` ✅, `SEQUENCE` ✅, `SORT` ✅, `SORTBY` ✅, `SORTN`, `SUMPRODUCT` ✅, `SUMX2MY2` ✅, `SUMX2PY2` ✅, `SUMXMY2` ✅, `TAKE` ✅, `TOCOL` ✅, `TOROW` ✅, `TRANSPOSE` ✅, `TREND` ✅, `TRIMRANGE` ✅, `UNIQUE` ✅, `VSTACK` ✅, `WRAPCOLS` ✅, `WRAPROWS` ✅

### Conversion / Parsing (17 total; 10 full, 1 partial)

`CONVERT` ✅, `DATEVALUE` ✅, `DOLLAR` ✅, `FIXED` ✅, `N` ✅, `NUMBERVALUE` ✅, `PERCENT`, `SUBTOTAL` 🟡, `T` ✅, `TEXT` ✅, `TIMEVALUE` ✅, `TO_DATE`, `TO_DOLLARS`, `TO_PERCENT`, `TO_PURE_NUMBER`, `TO_TEXT`, `VALUE` ✅

### Web / External / Google-specific (17 total; 0 full, 0 partial)

`AI`, `DETECTLANGUAGE`, `ENCODEURL`, `FILTERXML`, `GOOGLEFINANCE`, `GOOGLETRANSLATE`, `HYPERLINK`, `IMAGE`, `IMPORTDATA`, `IMPORTFEED`, `IMPORTHTML`, `IMPORTRANGE`, `IMPORTXML`, `ISURL`, `QUERY`, `SPARKLINE`, `WEBSERVICE`

## Recommended Catch-up Order

1. Partial-parity cleanup after the broader array batch: aggregate coercion, remaining lifting/error-contract cleanup, and other value-layer parity work that stays within the current headless evaluation model.
2. Cross-cutting array-lifting follow-up for already-shipped functions: on top of the landed lifting/coercion groundwork plus the shipped text and first logical follow-up batches, prioritize the remaining logical tail and any smaller text/math/date/conversion tails toward broader Excel-style element-wise lifting.
   Intentionally delayed from this lane: already-array-returning / reference-returning helpers such as `TEXTSPLIT`, `XLOOKUP`, `OFFSET`, `INDEX`, `SEQUENCE`, `TAKE`, `DROP`, `SORT`, and `UNIQUE`, because they need a separate nested-array or variable-shape composition policy rather than the current scalar-cell lifting helper.
3. Remaining array-spill backlog after `MAP` / `REDUCE` / `SCAN`: `ARRAYFORMULA`, `ARRAY_CONSTRAIN`, `FLATTEN`, and matrix-oriented helpers such as `MMULT`, `MDETERM`, `MINVERSE`, `FREQUENCY`, `SUMX2MY2`, `SUMX2PY2`, and `SUMXMY2`.
4. Optional spill-platform polish after the current exposure layer: stronger spill-ownership dependency modeling plus broader UI validation around selection, clipboard, formatting, and merged-cell interactions.

## Notes on Partial Flags

- `SUBTOTAL` / `AGGREGATE` note: the remaining Excel-parity gap is no longer just scalar formula logic. Correct hidden-row, filtered-row, and nested-aggregate behavior appears to require explicit worksheet-view metadata in the evaluation context. That design is **under review** and is intentionally excluded from the current automated remediation plan until we decide whether to model row-visibility state in the headless engine.
- `COUNT`, `CHOOSE`, `INDEX`, `XLOOKUP`, `TAKE`, and `DROP` are no longer flagged partial: the engine now covers the intended direct-argument counting semantics plus the reference-return or array-shaping behavior needed for the existing spill-enabled flows.
  `CHOOSE` note: this status assumes scalar `index_num` plus reference-return/range-endpoint flows only. Excel's array-valued `index_num` broadcast form is explicitly excluded from the v1 backlog.

## Excluded From the Main Backlog

- Excel compatibility aliases and legacy duplicates were not used to inflate the main backlog, even though they remain relevant for import compatibility.
- Legacy Excel code-page fidelity for `CHAR` / `CODE` is intentionally excluded from the roadmap backlog; this project is not targeting ANSI/Mac charset emulation as a parity goal.
- More broadly, we are not currently targeting the smaller family of legacy compatibility-text surfaces whose value is mostly import fidelity rather than modern spreadsheet authoring: byte-count / DBCS variants such as `LEFTB`, `RIGHTB`, `MIDB`, `LENB`, `FINDB`, `SEARCHB`, `REPLACEB`, plus older East-Asian compatibility helpers such as `ASC`, `DBCS`, and `PHONETIC`.
- `CHOOSE` with an array-valued `index_num` selector is explicitly excluded from the v1 backlog. Scalar `index_num` plus range-endpoint/reference-return flows are in scope and already implemented, but the broadcast form falls under the broader "advanced non-scalar broadcasting" non-goal rather than open parity debt.
- Legacy semantic oddities that still matter for mainstream formula compatibility (for example `DATEDIF`, old `CEILING` / `FLOOR` sign rules, or serial-date quirks) are still tracked elsewhere in the audit backlog; this exclusion is only about low-priority compatibility-only surfaces.
- We do not currently intend to support formula semantics that depend on the UI/rendering layer rather than workbook data and formula inputs: font metrics, rendered text measurement, viewport/layout state, or visual row-height / column-width effects are out of scope as parity targets. If explicit metadata functions such as `CELL(...)` are ever scoped later, they should be treated as a separate product decision rather than implied by general formula parity.
- Excel cube/add-in buckets and Google's operator pseudo-functions were excluded because they are not the right near-term target for worksheet parity.
- If we want a second-pass report focused on import compatibility, we should add a dedicated appendix for legacy aliases like `BETADIST`, `CHIDIST`, and `CONFIDENCE`.
