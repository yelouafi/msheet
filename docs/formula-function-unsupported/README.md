# Unsupported-Function Evidence Set

Forward-looking spec/evidence for Excel and Google Sheets worksheet functions that were **unsupported when these research notes were written**. Some entries have since shipped; consult [`FORMULA_GAP_REPORT.md`](../../FORMULA_GAP_REPORT.md) for current status.

## Purpose and Scope

- Goal: produce precise, vendor-grounded specs for functions that were not yet implemented at the time of research, so we can later add matching conformity-harness cases in [`packages/engine/src/engine/formula/__tests__/conformity-audit/`](../../packages/engine/src/engine/formula/__tests__/conformity-audit).
- This set is **separate** from the implemented-function audit under [`docs/formula-function-conformity-audit/`](../formula-function-conformity-audit). The implemented-function docs describe current engine behavior; these docs are source research and may be partly historical where later batches have already landed.
- Top-level planning doc remains [`FORMULA_GAP_REPORT.md`](../../FORMULA_GAP_REPORT.md). This evidence set is supporting material, not a competing roadmap.
- Inventory was originally drawn from the "missing" cells of the `FORMULA_GAP_REPORT.md` category tables as of the audit snapshot date. That means some per-function sections below are now superseded rather than still-open gaps.

## Source Policy

All batches follow the same authoritative-source policy:

1. **Primary:** Microsoft Excel Support / Learn docs (`support.microsoft.com/en-us/office/...`).
2. **Secondary:** Google Sheets official docs (`support.google.com/docs/...`), when Microsoft docs are missing, incomplete, or the function is Google-only.
3. **Other sources** must be labeled explicitly (e.g. `Unofficial — Exceljet`, `Wikipedia`, `SciPy numerical reference`). Used only to fill clearly-labeled gaps.

Each per-function entry cites the concrete URL it used. Several MS Support URLs return `403/404` from automated fetchers; batch authors resolved the canonical slugs via search and cited the working variant. No links were fabricated.

## Entry Schema

Each batch doc follows the same schema so later harness authors can treat these docs as a single evidence surface:

| Field | Meaning |
| --- | --- |
| Function | Canonical function name (English / Excel-canonical form) |
| Vendor baseline | `Excel`, `Google baseline`, or `Mixed/unclear` |
| Signature | Call syntax with argument names and defaults matching vendor docs literally |
| Semantics | Core behavior in prose; formulas where the vendor doc shows them |
| Edge cases & errors | Documented `#VALUE!` / `#NUM!` / `#N/A` / `#DIV/0!` / `#REF!` / `#NAME?` contracts |
| Array / spill behavior | Documented array shape if vendor says anything; otherwise flagged as silent |
| Sources | Authoritative URLs used |
| Candidate harness cases | 1–3 concrete formulas with expected values, happy-path + edge/error |

## Batch Index

Target coverage across the batches is roughly 350+ worksheet functions spread across the categories where `msheet` had gaps when this evidence archive was assembled.

| Batch | Scope | Count | Vendor Mix | Doc |
| --- | --- | ---: | --- | --- |
| FIN-1 | Financial — TVM, cash flow, rate conversion | 20 | Excel | [fin-1-tvm-cashflow.md](fin-1-tvm-cashflow.md) |
| FIN-2 | Financial — Depreciation, dollar fraction | 9 | Excel | [fin-2-depreciation.md](fin-2-depreciation.md) |
| FIN-3 | Financial — Securities, bonds, coupon, treasury | 26 | Excel | [fin-3-securities-bonds.md](fin-3-securities-bonds.md) |
| STAT-1 | Statistical — Descriptives, rank, percentile/quartile | 34 | Excel + Google (`AVERAGE.WEIGHTED`, `MARGINOFERROR`) | [stat-1-descriptives-rank.md](stat-1-descriptives-rank.md) |
| STAT-2 | Statistical — Distributions A (Beta/Binom/Chi/Confidence/Exp/F/Fisher/Gamma/Gauss) | 40 | Excel | [stat-2-distributions-a.md](stat-2-distributions-a.md) |
| STAT-3 | Statistical — Distributions B (Hypergeom/LogNorm/NegBinom/Norm/Phi/Poisson/T/Weibull/Z) | 33 | Excel | [stat-3-distributions-b.md](stat-3-distributions-b.md) |
| STAT-4 | Statistical — Regression, correlation, forecasting, variance, permutations | 29 | Excel | [stat-4-regression-forecast-variance.md](stat-4-regression-forecast-variance.md) |
| ENG-1 | Engineering — Base conversion, bit ops, unit CONVERT, Bessel, Error, Delta/Gestep | 28 | Excel | [eng-1-base-bit-special.md](eng-1-base-bit-special.md) |
| ENG-2 | Engineering — Complex-number operations | 28 | Excel + 2 Google-only (`IMCOTH`, `IMTANH`); `IMLOG` is **not** a real Excel function | [eng-2-complex.md](eng-2-complex.md) |
| DB-1 | Database — D* aggregation over criteria range | 12 | Excel | [db-1-database.md](db-1-database.md) |
| REF / INFO / LAMBDA | Lookup & Reference, Information, and LAMBDA | 21 | Excel + 2 Google-only (`ISDATE`, `ISEMAIL`) | [ref-info-lambda.md](ref-info-lambda.md) |
| ARRAY / MATRIX / MISC | Remaining array/spill + matrix helpers + MUNIT + PERCENTOF | 22 | Mixed: 4 Google-only (`ARRAYFORMULA`, `ARRAY_CONSTRAIN`, `FLATTEN`, `SORTN`) | [array-matrix-misc.md](array-matrix-misc.md) |
| TEXT | Modern text + legacy byte-count / DBCS (latter flagged roadmap-excluded) | 25 | Mixed Excel + Google | [text-modern-legacy.md](text-modern-legacy.md) |
| CONV | Conversion / parsing / formatting | 10 | Excel + Google `TO_*` family | [conversion-parsing.md](conversion-parsing.md) |
| WEB | Web / External / Google-specific (network and host-coupled) | 17 | Mixed Excel + Google | [web-external.md](web-external.md) |

## Superseded Since Initial Research

The following unsupported-research batches are now partly or fully superseded by implemented-function audit docs:

- `fin-1-tvm-cashflow.md` -> [batch-18-financial-foundations.md](../formula-function-conformity-audit/batch-18-financial-foundations.md), [batch-20-financial-tvm-follow-ons.md](../formula-function-conformity-audit/batch-20-financial-tvm-follow-ons.md), and [batch-34-financial-iterative-cashflow.md](../formula-function-conformity-audit/batch-34-financial-iterative-cashflow.md). This research file is now fully superseded.
- `fin-2-depreciation.md` -> [batch-18-financial-foundations.md](../formula-function-conformity-audit/batch-18-financial-foundations.md), [batch-25-financial-depreciation.md](../formula-function-conformity-audit/batch-25-financial-depreciation.md), and [batch-39-financial-pricing-accrual-odd-coupon.md](../formula-function-conformity-audit/batch-39-financial-pricing-accrual-odd-coupon.md). This research file is now fully superseded.
- `fin-3-securities-bonds.md` -> [batch-32-financial-discount-treasury.md](../formula-function-conformity-audit/batch-32-financial-discount-treasury.md), [batch-36-financial-coupon-schedule-duration.md](../formula-function-conformity-audit/batch-36-financial-coupon-schedule-duration.md), and [batch-39-financial-pricing-accrual-odd-coupon.md](../formula-function-conformity-audit/batch-39-financial-pricing-accrual-odd-coupon.md). This research file is now fully superseded.
- `stat-1-descriptives-rank.md` -> [batch-12-statistics-core.md](../formula-function-conformity-audit/batch-12-statistics-core.md), [batch-15-statistics-descriptive.md](../formula-function-conformity-audit/batch-15-statistics-descriptive.md), [batch-16-statistics-percentiles.md](../formula-function-conformity-audit/batch-16-statistics-percentiles.md), and [batch-33-statistics-easy.md](../formula-function-conformity-audit/batch-33-statistics-easy.md) for the shipped descriptive/rank/percentile surface. The remaining open tail is mainly the Google-only `AVERAGE.WEIGHTED` / `MARGINOFERROR` pair.
- `db-1-database.md` -> [batch-29-database.md](../formula-function-conformity-audit/batch-29-database.md)
- `ref-info-lambda.md` -> [batch-19-lookup-formula-text.md](../formula-function-conformity-audit/batch-19-lookup-formula-text.md) for `LOOKUP` and `FORMULATEXT`
- `array-matrix-misc.md` -> [batch-5-lookup-arrays.md](../formula-function-conformity-audit/batch-5-lookup-arrays.md), [batch-12-statistics-core.md](../formula-function-conformity-audit/batch-12-statistics-core.md), [batch-21-array-reducers.md](../formula-function-conformity-audit/batch-21-array-reducers.md), [batch-24-matrix-algebra.md](../formula-function-conformity-audit/batch-24-matrix-algebra.md), and [batch-30-statistics-trend.md](../formula-function-conformity-audit/batch-30-statistics-trend.md) for the now-shipped array, matrix, regression-array, and reducer subset
- `eng-1-base-bit-special.md` -> [batch-10-engineering-base-conversion.md](../formula-function-conformity-audit/batch-10-engineering-base-conversion.md), [batch-11-engineering-bitwise-step.md](../formula-function-conformity-audit/batch-11-engineering-bitwise-step.md), [batch-17-math-special.md](../formula-function-conformity-audit/batch-17-math-special.md), [batch-22-engineering-convert.md](../formula-function-conformity-audit/batch-22-engineering-convert.md), [batch-27-engineering-bessel.md](../formula-function-conformity-audit/batch-27-engineering-bessel.md)
- `eng-2-complex.md` -> [batch-23-engineering-complex-core.md](../formula-function-conformity-audit/batch-23-engineering-complex-core.md), [batch-26-engineering-complex-advanced.md](../formula-function-conformity-audit/batch-26-engineering-complex-advanced.md)
- `stat-2-distributions-a.md` -> [batch-31-statistics-distributions-core.md](../formula-function-conformity-audit/batch-31-statistics-distributions-core.md), [batch-33-statistics-easy.md](../formula-function-conformity-audit/batch-33-statistics-easy.md), [batch-35-statistics-beta-gamma.md](../formula-function-conformity-audit/batch-35-statistics-beta-gamma.md), and [batch-37-statistics-chi-f.md](../formula-function-conformity-audit/batch-37-statistics-chi-f.md). This research file is now fully superseded.
- `stat-3-distributions-b.md` -> [batch-31-statistics-distributions-core.md](../formula-function-conformity-audit/batch-31-statistics-distributions-core.md), [batch-33-statistics-easy.md](../formula-function-conformity-audit/batch-33-statistics-easy.md), and [batch-38-statistics-t-lognorm-discrete.md](../formula-function-conformity-audit/batch-38-statistics-t-lognorm-discrete.md). This research file is now fully superseded.
- `stat-4-regression-forecast-variance.md` -> [batch-14-statistics-regression.md](../formula-function-conformity-audit/batch-14-statistics-regression.md), [batch-15-statistics-descriptive.md](../formula-function-conformity-audit/batch-15-statistics-descriptive.md), [batch-20-financial-tvm-follow-ons.md](../formula-function-conformity-audit/batch-20-financial-tvm-follow-ons.md), [batch-21-array-reducers.md](../formula-function-conformity-audit/batch-21-array-reducers.md), and [batch-30-statistics-trend.md](../formula-function-conformity-audit/batch-30-statistics-trend.md) for the shipped subsets, including the now-implemented `FORECAST.ETS*` family; keep the research file for archived vendor notes and residual parity work
- `text-modern-legacy.md` -> [batch-19-lookup-formula-text.md](../formula-function-conformity-audit/batch-19-lookup-formula-text.md) for older modern text follow-ons, plus [batch-28-text-regex.md](../formula-function-conformity-audit/batch-28-text-regex.md) for `REGEX*` and `BAHTTEXT`

Batch counts above should therefore be read as **historical research coverage**, not as a current list of missing functions.

## Cross-Cutting Findings

Themes that recurred across batches are worth tracking when the harness work starts:

### Legacy-vs-dotted aliases

Many Excel functions have a legacy name and a dotted-name replacement. Some pairs are drop-in (same args, same behavior); others add a `cumulative` flag or change tail direction and are **not** drop-in.

- Drop-in renames (behavior-identical per MS): `VAR`↔`VAR.S`, `VARP`↔`VAR.P`, `STDEV`↔`STDEV.S`, `STDEVP`↔`STDEV.P`, `COVAR`↔`COVARIANCE.P`, `FORECAST`↔`FORECAST.LINEAR`, `CRITBINOM`↔`BINOM.INV`, `NORMDIST`↔`NORM.DIST`, `NORMINV`↔`NORM.INV`, `NORMSDIST`↔`NORM.S.DIST`, `NORMSINV`↔`NORM.S.INV`, `NEGBINOMDIST`↔`NEGBINOM.DIST`.
- **Not** drop-in — adds `cumulative`: `BINOMDIST`→`BINOM.DIST`, `HYPGEOMDIST`→`HYPGEOM.DIST`, `LOGNORMDIST`→`LOGNORM.DIST`, `WEIBULL`→`WEIBULL.DIST`, `POISSON`→`POISSON.DIST`.
- **Not** drop-in — tail direction changes: `CHIDIST`↔`CHISQ.DIST.RT` (right-tail), but `CHISQ.DIST` is a **new** left-tail-or-PDF function; same asymmetry for `CHIINV`↔`CHISQ.INV.RT` vs `CHISQ.INV`, `FDIST`↔`F.DIST.RT` vs `F.DIST`, `FINV`↔`F.INV.RT` vs `F.INV`, `TINV`↔`T.INV.2T` vs `T.INV`, `TDIST`↔`T.DIST`/`T.DIST.RT`/`T.DIST.2T`.

### Sample vs population divisor

Every statistical function with S/P variants cleanly partitions: `n−1` for sample family, `n` for population family, `n−2` for `STEYX`. Algebraic identity `VAR.P · n = VAR.S · (n−1)` is a good cross-function sanity check.

### "A" variants

`AVERAGEA`, `MAXA`, `MINA`, `VARA`, `VARPA`, `STDEVA`, `STDEVPA` all share identical coercion: `TRUE=1`, `FALSE=0`, text=0 — in both inline args **and** ranges. This is the single highest-risk conformity fault for the STAT-1 / STAT-4 batches. Worth a shared helper and dedicated fixtures.

### Basis parameter (financial)

Across FIN-3 (securities/bonds), 23 of 26 functions take a common `[basis]` parameter with the same `{0=US 30/360, 1=actual/actual, 2=actual/360, 3=actual/365, 4=European 30/360}` encoding and default 0. TBILL\* functions are the exception. One shared implementation helper and one shared out-of-range (`#NUM!`) test are warranted.

### Date-order constraints (financial)

Every FIN-3 function enforces `settlement < maturity` or returns `#NUM!`. Issue-bearing variants (ACCRINT, ACCRINTM, PRICEMAT, YIELDMAT, ODDFPRICE, ODDFYIELD) add `issue < settlement`. ODDF\* / ODDL\* family adds the full chain `issue < first_coupon < settlement < maturity` or the last-period mirror.

### Iteration caps on iterative functions

Functions with convergence behavior document different caps and tolerances, which the harness must respect:

- `RATE`: 20 iterations, `1e-7` tolerance (→ `#NUM!` on failure).
- `IRR`: 20 iterations, `1e-7` tolerance (→ `#NUM!`).
- `XIRR`: 100 iterations, `1e-8` tolerance (→ `#NUM!`).
- `CHIINV`, `FINV`, `GAMMAINV`, `NORMINV`, `NORMSINV`, `TINV`: 100 iterations → `#N/A`.
- `CHISQ.INV.RT`, `F.INV.RT`: 64 iterations → `#N/A`.
- Modern (`CHISQ.INV`, `F.INV`, `NORM.INV`, `NORM.S.INV`, `T.INV`, `T.INV.2T`) are silent on iteration limits, suggesting a closed-form or expanded-precision algorithm.

### Two's-complement contract (engineering base conversion)

`BIN2*`, `OCT2*`, `HEX2*`, and their `DEC2*` inverses use a 10-character signed two's-complement representation for negatives. Fixed bit widths: binary = 10 bits, octal = 30 bits, hex = 40 bits. One shared helper plus fixtures for `BIN2DEC("1111111111") = -1` and the corresponding boundary cases across all three bases.

### Complex-number suffix rule (engineering)

All `IM*` functions accept text strings in the form `x+yi` or `x+yj`. Uppercase `I`/`J` is rejected. Binary operations with mixed suffixes yield `#VALUE!`. Documented on the `COMPLEX` page but enforced across every `IM*` binary/variadic function.

### Locale coupling

- `TEXT`, `DOLLAR`, `FIXED` produce locale-dependent output strings.
- `NUMBERVALUE` accepts explicit separators (locale-independent at call time).
- `DATEVALUE`, `TIMEVALUE` (already implemented) likewise carry locale dependencies called out in `FORMULA_GAP_REPORT.md`.

### Host / UI coupling (not harness-feasible without integration)

Several functions are effectively **not** harness-testable in the current headless engine without adding runtime or mock layers. They are documented for completeness but called out in their batch docs:

- `RTD` — requires COM automation server.
- `STOCKHISTORY` — requires Microsoft 365 live market-data service.
- `INFO` — OS/host-specific.
- `GETPIVOTDATA` — requires materialized PivotTable.
- `CELL`, `SHEETS`, `ISFORMULA` — need workbook-model hooks beyond cell values.
- Most of batch WEB: `WEBSERVICE`, `GOOGLEFINANCE`, `GOOGLETRANSLATE`, `DETECTLANGUAGE`, `IMAGE`, `IMPORTDATA`, `IMPORTFEED`, `IMPORTHTML`, `IMPORTRANGE`, `IMPORTXML`, `QUERY`, `SPARKLINE`, `AI`.
- Pure-syntactic exceptions in WEB that **are** harness-feasible today: `ENCODEURL`, `ISURL`, and (with an XPath engine) `FILTERXML`.

### Explicitly no intent to implement (display-format / UI-layer)

`FORMULA_GAP_REPORT.md` excludes UI/rendering-layer behavior from the formula-parity roadmap. Functions whose *only* defined behavior is to attach or strip a cell display format therefore have **no intent to implement**, and their batch entries carry no candidate harness cases:

- Google `TO_*` family — `TO_DATE`, `TO_DOLLARS`, `TO_PERCENT`, `TO_PURE_NUMBER`, `TO_TEXT` (CONV batch). Every member is a display-format operation: the underlying value is untouched; the only effect is UI-visible. Reviving any of these later requires a separate product decision plus a formatting-layer adapter; it is not implied by general formula parity.

These are distinct from "host-coupled, future-feasible-with-adapter" functions above — they are explicit non-goals.

### Vendor mix and Google-only functions

Cleanly-Google-only functions that will need a Google-compat profile when harness coverage lands:

- `AVERAGE.WEIGHTED`, `MARGINOFERROR` (STAT-1).
- `ISDATE`, `ISEMAIL` (REF/INFO/LAMBDA).
- `ARRAYFORMULA`, `SORTN` (ARRAY/MATRIX/MISC).
- `SPLIT`, `JOIN` (TEXT).
- `IMCOTH`, `IMTANH` (ENG-2).
- `TO_DATE`, `TO_DOLLARS`, `TO_PERCENT`, `TO_PURE_NUMBER`, `TO_TEXT` (CONV).
- `AI`, `DETECTLANGUAGE`, `GOOGLEFINANCE`, `GOOGLETRANSLATE`, `IMPORTDATA`, `IMPORTFEED`, `IMPORTHTML`, `IMPORTRANGE`, `IMPORTXML`, `ISURL`, `QUERY`, `SPARKLINE` (WEB).

### Regex flavor split

Excel 365 `REGEXTEST` family uses PCRE2, while Google `REGEX*` uses RE2. `msheet` now ships the current regex lane behind a JavaScript `RegExp` compatibility shim, so the open work is no longer "pick a flavor" but rather deciding whether to pursue fuller PCRE2 parity later. See [batch-28-text-regex.md](../formula-function-conformity-audit/batch-28-text-regex.md) for the current supported surface.

### Non-error `#N/A` as a return value

Several modern functions return `#N/A` as a documented **value** (not an evaluator error) when configured:

- `TEXTBEFORE` / `TEXTAFTER`: `if_not_found` default is `#N/A`.
- `TEXTSPLIT`: `pad_with` default is `#N/A`.
- `EXPAND`: `pad_with` default is `#N/A`.

Harness fixture format needs to represent `#N/A` as a pad-value cell distinct from an evaluation error.

## Notes on Specific Findings

- `IMLOG` is **not** a real Excel function. Microsoft ships only `IMLN`, `IMLOG10`, `IMLOG2`. Documented accordingly in ENG-2.
- `PERCENT` (as a bare function name) does not appear in the current Microsoft or Google function catalogs. Likely a typo / alias for Google's `UNARY_PERCENT` or `TO_PERCENT`. Documented in CONV with the ambiguity flagged.
- Excel `TRANSLATE` (2024) and Google `GOOGLETRANSLATE` are **natural-language machine-translation** functions, not per-character table translators. TEXT batch captures the actual vendor behavior.
- `TRANSLATE` per-character (tr-style) does not exist; if `msheet` wants one, it needs a distinct name.
- `ERROR.TYPE` officially enumerates only codes `1..8`. Newer Microsoft 365 error sentinels (`#SPILL!`, `#CALC!`, `#CONNECT!`, `#BLOCKED!`, `#FIELD!`, `#UNKNOWN!`) are not in the public MS table and should be verified against live Excel before conformity cases are added.

## Roadmap-Excluded Surfaces

Per `FORMULA_GAP_REPORT.md`, the legacy byte-count / DBCS compatibility surface is **excluded from the parity roadmap**. Those functions are documented in the TEXT batch (Part B) for completeness and explicitly carry no harness targets:

- `ASC`, `DBCS`, `PHONETIC`, `LEFTB`, `RIGHTB`, `MIDB`, `LENB`, `FINDB`, `SEARCHB`, `REPLACEB`.

## How to Use This Set

When opening a conformity-harness track for a given unsupported function:

1. Open the relevant batch doc from the index above and find the function section.
2. Use the **Signature** and **Semantics** to implement the evaluator path.
3. Use the **Edge cases & errors** to implement the error contract.
4. Port the **Candidate harness cases** into a new harness file under `packages/engine/src/engine/formula/__tests__/conformity-audit/`, following the established batch-audit harness conventions.
5. After the function is implemented and covered, move its audit status tracking out of this forward-looking set and into the implemented-function evidence docs under `docs/formula-function-conformity-audit/`.
