# Formula Pack Test Migration Inventory

This inventory maps the old engine conformity-audit files to the formula-pack
packages that now own the behavior tests.

| Old engine test file | Target package(s) | Notes |
| --- | --- | --- |
| `aggregates.test.ts` | `@msheet/formula-pack-aggregates` | Aggregate reducers, criteria reducers, subtotal/aggregate/product. |
| `array-reducers.test.ts` | `@msheet/formula-pack-array-reducers` | ARRAY_CONSTRAIN, FLATTEN, FREQUENCY, SUMX* reducers. |
| `conversion-and-date.test.ts` | `@msheet/formula-pack-conversion`, `@msheet/formula-pack-date` | Split parsing/conversion functions from date/time functions. |
| `database.test.ts` | `@msheet/formula-pack-database` | D* database functions and criteria behavior. |
| `engineering-base-conversion.test.ts` | `@msheet/formula-pack-conversion` | Historical filename; NUMBERVALUE and BIN/DEC/HEX/OCT functions live in conversion. |
| `engineering-bessel.test.ts` | `@msheet/formula-pack-engineering` | BESSELI/J/K/Y. |
| `engineering-bitwise-and-step.test.ts` | `@msheet/formula-pack-math` | Historical filename; BIT*, DELTA, and GESTEP live in math. |
| `engineering-complex-core.test.ts` | `@msheet/formula-pack-engineering` | Complex core and advanced IM* functions. |
| `engineering-convert.test.ts` | `@msheet/formula-pack-engineering` | CONVERT. |
| `financial-coupon-schedule-duration.test.ts` | `@msheet/formula-pack-financial` | COUP*, DURATION, MDURATION. |
| `financial-depreciation.test.ts` | `@msheet/formula-pack-financial` | DB, DDB, VDB. |
| `financial-discount-treasury.test.ts` | `@msheet/formula-pack-financial` | DISC, INTRATE, RECEIVED, discount pricing/yield, treasury bill functions. |
| `financial-foundations.test.ts` | `@msheet/formula-pack-financial` | TVM foundations, depreciation basics, DOLLARDE/FR, FVSCHEDULE. |
| `financial-iterative-cashflow.test.ts` | `@msheet/formula-pack-financial` | RATE, IRR, MIRR, XNPV, XIRR, CUMIPMT, CUMPRINC. |
| `financial-pricing-accrual-odd-coupon.test.ts` | `@msheet/formula-pack-financial` | ACCRINT/M, AMOR*, PRICE/YIELD, odd coupon functions. |
| `financial-tvm-follow-ons.test.ts` | `@msheet/formula-pack-financial` | PPMT, IPMT, ISPMT, EFFECT, NOMINAL, PDURATION, NPV. |
| `formatting.test.ts` | `@msheet/formula-pack-formatting` | TEXT, DOLLAR, FIXED. |
| `information-and-logical.test.ts` | `@msheet/formula-pack-information`, `@msheet/formula-pack-logical` | Split N/IS*/ERROR.TYPE/TYPE from TRUE/FALSE/LAMBDA/IF*/AND/OR/XOR/IFS/SWITCH/NOT. |
| `lookup-and-arrays.test.ts` | `@msheet/formula-pack-reference`, `@msheet/formula-pack-array` | Split reference helpers from dynamic-array functions. |
| `lookup-and-match.test.ts` | `@msheet/formula-pack-lookup`, `@msheet/formula-pack-reference` | MATCH/VLOOKUP/HLOOKUP/XMATCH/XLOOKUP to lookup; LOOKUP/FORMULATEXT to reference. |
| `math-core.test.ts` | `@msheet/formula-pack-math` | Core math, random, power/trunc/quotient. |
| `math-rounding-and-combinatorics.test.ts` | `@msheet/formula-pack-math` | Rounding, factorial/combinatorics, GCD/LCM, SERIESSUM, SUMSQ. |
| `math-special.test.ts` | `@msheet/formula-pack-math` | ERF/ERFC/GAMMALN family. |
| `math-trig-and-unary.test.ts` | `@msheet/formula-pack-math` | Trig/hyperbolic/unary math functions. |
| `matrix-algebra.test.ts` | `@msheet/formula-pack-matrix-algebra` | MMULT, MDETERM, MINVERSE. |
| `statistics-beta-gamma.test.ts` | `@msheet/formula-pack-statistics` | BETA/GAMMA distribution families. |
| `statistics-chi-f.test.ts` | `@msheet/formula-pack-statistics` | Chi-square and F distribution/test families. |
| `statistics-core.test.ts` | `@msheet/formula-pack-aggregates` | Historical filename; AVERAGEA/MAXA/MINA/MAXIFS/MINIFS/MEDIAN/LARGE/SMALL/MODE/RANK/SUMPRODUCT/PERCENTOF live in aggregates. |
| `statistics-descriptive.test.ts` | `@msheet/formula-pack-statistics` | VARA/VARPA/STDEVA/STDEVPA and descriptive reducers. |
| `statistics-distributions-core.test.ts` | `@msheet/formula-pack-statistics` | Binomial, exponential, normal, poisson families. |
| `statistics-easy.test.ts` | `@msheet/formula-pack-statistics` | FISHER, MODE.MULT, confidence, Z.TEST. |
| `statistics-percentiles.test.ts` | `@msheet/formula-pack-statistics` | PERCENTILE/PERCENTRANK/QUARTILE families. |
| `statistics-regression.test.ts` | `@msheet/formula-pack-statistics` | Regression, covariance/correlation, forecast/trend spill functions. |
| `statistics-t-lognorm-discrete.test.ts` | `@msheet/formula-pack-statistics` | T, lognormal, hypergeometric, negative binomial, weibull, PROB. |
| `text.test.ts` | `@msheet/formula-pack-text` | Text core, regex functions, BAHTTEXT, ARRAYTOTEXT/VALUETOTEXT. |

No complete `function-groups/*.test.ts` file remains engine-owned. Engine
coverage now stays focused on injected-registry integration, parser/evaluator
runtime behavior, recalc/spill writeback, reference handling, and formula text
flow through real sheet state.

Shared harness capabilities added under `@msheet/formula/test-utils`:

- Formula evaluation against an explicitly supplied formula-function registry.
- Synthetic cells/ranges, `currentCell`, fixed `now`, locale/date-order/separators, and `cellInputs`.
- Scalar, spreadsheet error, approximate numeric, matrix/array, and reference assertions.
- `dateSerial`, `timeSerial`, and `excelSerial` helpers.
- Test-only support packs for composed formulas that intentionally exercise one target pack through helper functions from another pack.
