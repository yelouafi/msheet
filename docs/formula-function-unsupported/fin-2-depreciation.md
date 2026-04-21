# FIN-2 — Financial: Depreciation + Dollar Fraction (Unsupported)

Historical note: this batch is now fully superseded. Current implementation evidence lives in [batch-18-financial-foundations.md](../formula-function-conformity-audit/batch-18-financial-foundations.md) for `SLN` / `SYD` / `DOLLARDE` / `DOLLARFR`, in [batch-25-financial-depreciation.md](../formula-function-conformity-audit/batch-25-financial-depreciation.md) for `DB` / `DDB` / `VDB`, and in [batch-39-financial-pricing-accrual-odd-coupon.md](../formula-function-conformity-audit/batch-39-financial-pricing-accrual-odd-coupon.md) for `AMORDEGRC` / `AMORLINC`. This file is preserved as archived vendor-contract research from the pre-implementation snapshot.

This batch captures forward-looking vendor-baseline evidence for nine Excel
financial functions from the pre-implementation research snapshot:
`SLN`, `DB`, `DDB`, `SYD`, `VDB`, `AMORDEGRC`, `AMORLINC`, `DOLLARDE`,
and `DOLLARFR`. Seven are classical asset-depreciation helpers (including
two French-fiscal-convention variants), and two handle fractional-dollar
securities-pricing conversion. Nothing here describes engine behavior;
every row is sourced from Microsoft's official function references (with
Google Sheets used as secondary only where MS docs are visibly incomplete,
and explicitly labeled otherwise). These specs are kept as vendor-contract
research for the still-open tail and as archival context for the shipped subset.

## Summary

| Function | Vendor Baseline | One-line Summary | Primary Source |
| --- | --- | --- | --- |
| SLN | Excel | Straight-line depreciation per period: `(cost - salvage) / life`. | [MS SLN](https://support.microsoft.com/en-us/office/sln-function-cdb666e5-c1c6-40a7-806a-e695edc2f1c8) |
| DB | Excel | Fixed-declining-balance depreciation for a given period, with optional partial first/last year via `month`. | [MS DB](https://support.microsoft.com/en-us/office/db-function-354e7d28-5f93-4ff1-8a52-eb4ee549d9d7) |
| DDB | Excel | Double- (or n-factor) declining-balance depreciation for a single period, clamped so book value does not dip below `salvage`. | [MS DDB](https://support.microsoft.com/en-us/office/ddb-function-519a7a37-8772-4c96-85c0-ed2c209717a5) |
| SYD | Excel | Sum-of-years'-digits depreciation for a specified period. | [MS SYD](https://support.microsoft.com/en-us/office/syd-function-069f8106-b60b-4ca2-98e0-2a0f206bdb27) |
| VDB | Excel | Variable declining-balance between `start_period` and `end_period`, with optional straight-line crossover. | [MS VDB](https://support.microsoft.com/en-us/office/vdb-function-dde4e207-f3fa-488d-91d2-66d55e861d73) |
| AMORDEGRC | Excel | French-fiscal accelerated depreciation with life-dependent coefficient. | [MS AMORDEGRC](https://support.microsoft.com/en-us/office/amordegrc-function-a14d0ca1-64a4-42eb-9b3d-b0dededf9e51) |
| AMORLINC | Excel | French-fiscal linear depreciation prorated from the purchase date. | [MS AMORLINC](https://support.microsoft.com/en-us/office/amorlinc-function-7d417b45-f7f5-4dba-a0a5-3451a81079a8) |
| DOLLARDE | Excel | Converts a fractional-dollar price (e.g. `1.02` as "1 and 2/16") to decimal. | [MS DOLLARDE](https://support.microsoft.com/en-us/office/dollarde-function-db85aab0-1677-428a-9dfd-a38476693427) |
| DOLLARFR | Excel | Converts a decimal-dollar price to fractional-dollar notation using a specified denominator. | [MS DOLLARFR](https://support.microsoft.com/en-us/office/dollarfr-function-0835d163-3023-4a33-9824-3042c5d4f495) |

## SLN

### Vendor baseline
Excel.

### Signature
`SLN(cost, salvage, life)` — all three arguments required.

### Semantics
Returns the straight-line depreciation of an asset for a single period.
Per MS docs the canonical worked example is
`SLN(30000, 7500, 10) = 2250` per year, i.e. the function evaluates
`(cost - salvage) / life`. Output units match whatever unit `life` is
expressed in (years, months, …).

### Edge cases & errors
MS docs do not enumerate explicit error branches. Implicit contract:
- `life = 0` must raise `#DIV/0!` (direct division by zero).
- Non-numeric args coerce per Excel's normal rules; failures → `#VALUE!`.
- Negative `cost`, `salvage`, or `life` are not forbidden by the text but
  produce mathematically negative/nonsensical depreciation; conformity
  should be pinned via live Excel observation rather than doc-derived.

### Array / spill behavior
Not mentioned in MS docs. Excel's general rule for scalar-in/scalar-out
financial functions is implicit broadcast under dynamic-array engines;
forward conformity should record Excel-observed behavior.

### Sources
- <https://support.microsoft.com/en-us/office/sln-function-cdb666e5-c1c6-40a7-806a-e695edc2f1c8>

### Candidate harness cases
- `SLN(30000, 7500, 10)` → `2250` (MS example; happy path).
- `SLN(10000, 1000, 0)` → `#DIV/0!` (life = 0, implicit from formula).
- `SLN(100, 100, 5)` → `0` (zero-depreciation edge: cost == salvage).

## DB

### Vendor baseline
Excel.

### Signature
`DB(cost, salvage, life, period, [month])` — `month` optional, defaults
to `12`.

### Semantics
Fixed-declining-balance depreciation for `period`. MS docs define:
- `rate = 1 - ((salvage / cost) ^ (1 / life))`, rounded to three decimal
  places.
- First period: `cost * rate * month / 12`.
- Middle periods: `(cost - total depreciation from prior periods) * rate`.
- Last period (when `month < 12`):
  `((cost - total depreciation from prior periods) * rate * (12 - month)) / 12`.

`period` must use the same units as `life`.

### Edge cases & errors
MS docs do not enumerate explicit errors. Derived contract from the
formula definition:
- `cost = 0` → `rate` involves `0 ^ (1/life)` and division by zero; must
  surface `#NUM!` or `#DIV/0!` — pin by observation.
- `salvage < 0` or `cost < 0` make the `salvage/cost` ratio negative and
  the fractional power undefined in the reals → `#NUM!`.
- `period > life + 1` and `period < 1` are outside the documented domain
  and should return `#NUM!` (Excel-observed, not doc-stated).
- `month ∉ [1,12]` is outside the documented domain; rounding/truncation
  rules not specified in MS docs.

### Array / spill behavior
Not documented.

### Sources
- <https://support.microsoft.com/en-us/office/db-function-354e7d28-5f93-4ff1-8a52-eb4ee549d9d7>

### Candidate harness cases
- `DB(1000000, 100000, 6, 1, 7)` → `186083.33` (MS worked example;
  first-period partial-year case).
- `DB(1000000, 100000, 6, 7, 7)` → `15845.10` (MS worked example;
  last-period partial-year case).
- `DB(1000, 100, 5, 6, 12)` → `#NUM!` (period > life, invalid).

## DDB

### Vendor baseline
Excel.

### Signature
`DDB(cost, salvage, life, period, [factor])` — `factor` optional,
defaults to `2` (double-declining).

### Semantics
MS docs define the per-period depreciation as:

```
min(
  (cost - prior_total_depreciation) * (factor / life),
  (cost - salvage - prior_total_depreciation)
)
```

The `min` clamp ensures cumulative depreciation never pushes book value
below `salvage`. `factor` is **not** limited to integers; it controls the
acceleration. `period` and `life` must share units. MS notes that
"all five arguments must be positive numbers."

### Edge cases & errors
- Any of `cost`, `salvage`, `life`, `period`, `factor` ≤ 0 → `#NUM!`
  (derived from MS "must be positive" constraint).
- `period > life` → `0` (cumulative depreciation already saturated) per
  typical Excel behavior; MS docs do not state explicitly.
- `salvage ≥ cost` → `0` for all periods because the second branch of
  `min` goes non-positive immediately.
- Non-numeric coercion failures → `#VALUE!`.
- For straight-line crossover, MS docs explicitly redirect to `VDB`.

### Array / spill behavior
Not documented.

### Sources
- <https://support.microsoft.com/en-us/office/ddb-function-519a7a37-8772-4c96-85c0-ed2c209717a5>

### Candidate harness cases
- `DDB(2400, 300, 10*365, 1)` → `1.32` (MS example: daily depreciation
  on first day; value rounded as shown in docs).
- `DDB(2400, 300, 10, 10)` → `22.12` (MS example: last-year
  depreciation; clamp against salvage visibly active).
- `DDB(1000, 100, 5, 2, 1.5)` → `216` (custom `factor = 1.5`;
  `(1000 - 300) * (1.5/5) = 210` against `min` clamp — use as a
  non-default-factor case).

## SYD

### Vendor baseline
Excel.

### Signature
`SYD(cost, salvage, life, per)` — all four required.

### Semantics
Sum-of-years'-digits depreciation for period `per`. MS docs describe the
method by name and show worked examples but render the formula as an
image; the canonical closed form (matches Google Sheets and all standard
finance references) is:

```
SYD = (cost - salvage) * (life - per + 1) * 2 / (life * (life + 1))
```

MS's worked example confirms the formula: `SYD(30000, 7500, 10, 1) =
4090.91` and `SYD(30000, 7500, 10, 10) = 409.09` match
`(30000-7500) * (10-per+1) * 2 / 110`.

### Edge cases & errors
MS docs do not list explicit errors. Derived from the domain:
- `life ≤ 0` → `#NUM!` (division by zero / negative denominator product).
- `per < 1` or `per > life` → `#NUM!` (outside the documented domain;
  Google Sheets confirms the same constraint).
- Non-numeric → `#VALUE!`.

### Array / spill behavior
Not documented.

### Sources
- <https://support.microsoft.com/en-us/office/syd-function-069f8106-b60b-4ca2-98e0-2a0f206bdb27>
- Secondary (closed-form formula confirmation): <https://support.google.com/docs/answer/3093261>

### Candidate harness cases
- `SYD(30000, 7500, 10, 1)` → `4090.909090…` (MS worked example year 1).
- `SYD(30000, 7500, 10, 10)` → `409.090909…` (MS worked example last year).
- `SYD(10000, 1000, 5, 6)` → `#NUM!` (per > life, invalid).

## VDB

### Vendor baseline
Excel.

### Signature
`VDB(cost, salvage, life, start_period, end_period, [factor], [no_switch])`
— `factor` optional (default `2`), `no_switch` optional (default
`FALSE`).

### Semantics
Returns the depreciation accumulated between `start_period` and
`end_period` using the variable declining-balance method. Mechanics per
MS docs:
- By default (`no_switch = FALSE` or omitted) the function **switches to
  straight-line depreciation** for a given period when the straight-line
  amount exceeds the declining-balance amount — this is the classical
  DDB-to-SL crossover that guarantees full depreciation to `salvage` by
  end of `life`.
- When `no_switch = TRUE` the function stays on declining-balance for
  every period, even past the crossover point (so residual value at end
  of life will typically exceed `salvage`).
- `start_period` and `end_period` **support fractional values** (e.g.
  `0.875` for 7/8 of a year), so VDB can produce partial-year amounts.
- MS docs state: "All arguments except `no_switch` must be positive
  numbers."

### Edge cases & errors
- `start_period < 0`, `end_period < start_period`, or any negative of
  `cost`, `salvage`, `life`, `factor` → `#NUM!`.
- `end_period > life`: behavior not explicitly stated in docs; observed
  Excel behavior is to cap at `life` — pin via conformity.
- Non-numeric coercion failures → `#VALUE!`.
- `no_switch` accepts booleans and numeric 0/non-zero per general Excel
  coercion rules.

### Array / spill behavior
Not documented.

### Sources
- <https://support.microsoft.com/en-us/office/vdb-function-dde4e207-f3fa-488d-91d2-66d55e861d73>

### Candidate harness cases
- `VDB(2400, 300, 10*365, 0, 1)` → `1.32` (MS example; one-day
  depreciation, matches DDB first day since no crossover yet).
- `VDB(2400, 300, 10, 0, 0.875, 1.5)` → `315` (MS example; fractional
  `end_period` and custom `factor`).
- `VDB(2400, 300, 10, 6, 10, 2, TRUE)` → declining-balance-only result;
  expect the standard declining-balance accumulation on that interval
  (`329.15`), not the older copied `392.64` note that was later identified
  as stale documentation drift.

## AMORDEGRC

### Vendor baseline
Excel.

### Signature
`AMORDEGRC(cost, date_purchased, first_period, salvage, period, rate, [basis])`
— `basis` optional (default `0`).

### Semantics
Returns the depreciation for a specified `period` under the French
fiscal accelerated-depreciation convention. `rate` is the base
depreciation rate (i.e. `1/life`); AMORDEGRC multiplies it by a
**life-dependent depreciation coefficient** per MS docs:

| Asset life (years)         | Coefficient |
| -------------------------- | ----------- |
| Between 3 and 4            | 1.5         |
| Between 5 and 6            | 2           |
| More than 6                | 2.5         |

End-of-life acceleration rule (MS docs): the depreciation rate "will
grow to 50 percent for the period preceding the last period and will
grow to 100 percent for the last period." Depreciation ceases once the
cumulative amount would exceed `cost − salvage`.

`basis` selects day-count convention:

| Basis | Convention            |
| ----- | --------------------- |
| 0 / — | US (NASD) 360 days    |
| 1     | Actual/actual         |
| 3     | 365 days              |
| 4     | European 30/360       |

(Note: basis `2` is not listed for AMORDEGRC.)

### Edge cases & errors
- MS docs explicitly state `#NUM!` when the implied asset life falls in
  the gaps `(0,1]`, `(1,2]`, `(2,3]`, or `(4,5]` years — i.e. the
  coefficient table does not cover those ranges.
- Non-numeric dates or dates not produced via `DATE()` may produce
  `#VALUE!` or silently wrong results; MS explicitly recommends using
  `DATE()`.
- `date_purchased > first_period` — not explicitly addressed; expect
  `#NUM!` per general date-ordering conventions.
- AMORDEGRC was designed for French accounting and is described by MS
  as legacy/deprecated — its semantics are frozen for back-compat.

### Array / spill behavior
Not documented.

### Sources
- <https://support.microsoft.com/en-us/office/amordegrc-function-a14d0ca1-64a4-42eb-9b3d-b0dededf9e51>

### Candidate harness cases
- `AMORDEGRC(2400, DATE(2008,8,19), DATE(2008,12,31), 300, 1, 0.15, 1)`
  → `776` (MS worked example; `rate = 0.15` implies ~6.67-year life,
  coefficient 2.5, basis = actual).
- `AMORDEGRC(2400, DATE(2008,8,19), DATE(2008,12,31), 300, 1, 0.25, 1)`
  → `#NUM!` (`rate = 0.25` implies 4-year life, which falls in the
  undefined `(4,5]` gap — use as the documented `#NUM!` case).

## AMORLINC

### Vendor baseline
Excel.

### Signature
`AMORLINC(cost, date_purchased, first_period, salvage, period, rate, [basis])`
— `basis` optional (default `0`).

### Semantics
French-fiscal **linear** depreciation. For the first (stub) period, the
function prorates the annual linear amount based on the fraction of the
fiscal period between `date_purchased` and `first_period`; subsequent
periods receive the full annual amount `cost * rate` until the residual
book value reaches `salvage`. Day-count conventions match AMORDEGRC
(same `basis` table: 0 = NASD 360, 1 = actual, 3 = 365, 4 = European
30/360).

Unlike AMORDEGRC, AMORLINC applies **no** life-dependent coefficient and
**no** end-of-life acceleration — it is purely linear with a prorated
first period.

### Edge cases & errors
- MS docs do not enumerate explicit `#NUM!` conditions. Implicit
  contract:
  - `rate ≤ 0` or `rate > 1` → `#NUM!` (doc-implied: rate is a fraction
    of cost).
  - `cost ≤ salvage` → degenerate (depreciation amounts should clamp to
    zero once cumulative = `cost − salvage`).
  - `date_purchased > first_period` → `#NUM!` (general date-ordering).
- Non-numeric dates or dates not produced via `DATE()` may surface
  `#VALUE!`; MS explicitly recommends using `DATE()`.

### Array / spill behavior
Not documented.

### Sources
- <https://support.microsoft.com/en-us/office/amorlinc-function-7d417b45-f7f5-4dba-a0a5-3451a81079a8>

### Candidate harness cases
- `AMORLINC(2400, DATE(2008,8,19), DATE(2008,12,31), 300, 1, 0.15, 1)`
  → `360` (MS worked example; single-period prorated result).
- `AMORLINC(2400, DATE(2008,8,19), DATE(2008,12,31), 300, 0, 0.15, 1)`
  → first-period prorated amount; conformity should pin exact value.
- `AMORLINC(2400, DATE(2008,12,31), DATE(2008,8,19), 300, 1, 0.15, 1)`
  → `#NUM!` (purchase date after `first_period`; doc-implied invalid
  ordering).

## DOLLARDE

### Vendor baseline
Excel.

### Signature
`DOLLARDE(fractional_dollar, fraction)` — both required.

### Semantics
Converts a fractional-dollar price written in integer.fraction form into
a decimal. The integer part of `fractional_dollar` is preserved; the
fractional part is reinterpreted as a numerator over `fraction`. For
example `DOLLARDE(1.02, 16) = 1 + 2/16 = 1.125`.

MS docs prescribe: "If fraction is not an integer, it is truncated" —
Excel uses truncation toward zero, **not** rounding. The effective
denominator is `TRUNC(fraction)`.

### Edge cases & errors
- `fraction < 0` → `#NUM!` (MS explicit).
- `0 ≤ fraction < 1` → `#DIV/0!` (MS explicit; applies **after**
  truncation, so e.g. `fraction = 0.9` truncates to `0` and returns
  `#DIV/0!`).
- `fraction ≥ 1` → valid (truncated to the floor integer).
- Non-numeric args → `#VALUE!` (general Excel coercion).

### Array / spill behavior
Not documented.

### Sources
- <https://support.microsoft.com/en-us/office/dollarde-function-db85aab0-1677-428a-9dfd-a38476693427>

### Candidate harness cases
- `DOLLARDE(1.02, 16)` → `1.125` (MS example).
- `DOLLARDE(1.1, 32)` → `1.3125` (MS example; 1 + 10/32).
- `DOLLARDE(1.02, 0.5)` → `#DIV/0!` (fraction truncates to `0`).
- `DOLLARDE(1.02, -4)` → `#NUM!` (negative fraction).

## DOLLARFR

### Vendor baseline
Excel.

### Signature
`DOLLARFR(decimal_dollar, fraction)` — both required.

### Semantics
Inverse of `DOLLARDE`. Converts a decimal dollar value into the
fractional notation used for securities pricing, packing the fractional
part as `numerator/fraction` into the decimal portion of the result. For
example `DOLLARFR(1.125, 16) = 1.02` (i.e. 1 and 2/16). The integer part
is preserved; the fractional part of `decimal_dollar` multiplied by
`fraction` is written back as a decimal. MS truncates `fraction` to an
integer before use (same rule family as DOLLARDE).

### Edge cases & errors
- `fraction < 0` → `#NUM!` (MS explicit).
- `fraction = 0` → `#DIV/0!` (MS explicit).
- `0 < fraction < 1` — MS docs do not state this case individually, but
  truncation to `0` puts it in the `#DIV/0!` bucket (parity with
  DOLLARDE).
- Non-numeric args → `#VALUE!`.
- The output's decimal part is not a true fraction — callers must read
  it as numerator-over-`fraction`; there is no doc-stated precision cap.

### Array / spill behavior
Not documented.

### Sources
- <https://support.microsoft.com/en-us/office/dollarfr-function-0835d163-3023-4a33-9824-3042c5d4f495>

### Candidate harness cases
- `DOLLARFR(1.125, 16)` → `1.02` (MS example; inverse of `DOLLARDE`).
- `DOLLARFR(1.3125, 32)` → `1.1` (i.e. 1 and 10/32; MS example).
- `DOLLARFR(1.5, 0)` → `#DIV/0!` (explicit zero fraction).
- `DOLLARFR(1.5, -8)` → `#NUM!` (negative fraction).

## Batch observations

- **MS docs are thin on explicit error contracts for the depreciation
  family.** SLN, SYD, DDB, DB, VDB, and AMORLINC all omit a `#NUM!` /
  `#VALUE!` / `#DIV/0!` table; the most rigorous doc-stated contract in
  this batch belongs to AMORDEGRC (explicit life-gap `#NUM!` rule) and
  the `DOLLAR*` pair (explicit `#NUM!` / `#DIV/0!` branches on
  `fraction`). Conformity cases for the depreciation family will need
  live-Excel verification for negative / zero / out-of-range inputs.
- **No array/spill semantics are documented for any of the nine.**
  Every function in this batch is scalar-in/scalar-out per the
  signatures; dynamic-array broadcast behavior has to be pinned by
  observation.
- **Formulas rendered as images** in the MS docs for SYD (and partially
  DDB's inline `min` form) force reliance on worked examples for
  verification. Google Sheets docs were used as secondary formula
  confirmation for SYD only.
- **French-fiscal heritage** of AMORDEGRC/AMORLINC means their
  semantics are frozen for back-compat — the life-bucket coefficient
  table and end-of-life acceleration in AMORDEGRC are peculiar enough
  that they deserve their own conformity sub-suite (one case per
  coefficient tier plus one case per `#NUM!` life-gap).
- **DOLLARDE/DOLLARFR truncation is pre-check**, not post-check: the
  `#DIV/0!` branch is reachable from non-integer `fraction` in `(0,1)`
  because truncation drops it to zero before the divide. Harness cases
  should cover this explicitly; it is a common mis-implementation.
- **Factor in DDB/VDB is not bounded to 2** per MS docs, and VDB's
  `no_switch = TRUE` vs default path is the primary semantic fork to
  test — the MS worked-example pair on the VDB page (`no_switch`
  omitted vs `TRUE`) is an ideal golden.
