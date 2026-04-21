# FIN-1 — Financial: Core TVM + Cash Flow + Rate Conversion (Unsupported)

Historical note: this batch is now fully superseded. Current implementation evidence lives in [batch-18-financial-foundations.md](../formula-function-conformity-audit/batch-18-financial-foundations.md) for `FV` / `PV` / `PMT` / `NPER` / `RRI` / `FVSCHEDULE`, in [batch-20-financial-tvm-follow-ons.md](../formula-function-conformity-audit/batch-20-financial-tvm-follow-ons.md) for `PPMT` / `IPMT` / `ISPMT` / `EFFECT` / `NOMINAL` / `PDURATION` / `NPV`, and in [batch-34-financial-iterative-cashflow.md](../formula-function-conformity-audit/batch-34-financial-iterative-cashflow.md) for `RATE` / `XNPV` / `IRR` / `MIRR` / `XIRR` / `CUMIPMT` / `CUMPRINC`. This file is preserved as archived vendor-contract research from the pre-implementation snapshot.

This batch covers the core time-value-of-money (TVM) annuity pack (FV, PV, PMT, PPMT, IPMT, NPER, RATE), the cash-flow discounting functions (NPV, XNPV, IRR, MIRR, XIRR), the growth/duration helpers (PDURATION, RRI, FVSCHEDULE), the cumulative amortization helpers (CUMIPMT, CUMPRINC, ISPMT), and the nominal/effective rate conversion pair (EFFECT, NOMINAL). Microsoft Excel is the primary vendor baseline for every function in this batch; Google Sheets matches the signatures and sign conventions on all of them. This document is preserved as vendor-contract research from the pre-implementation snapshot; all argument names and defaults are taken verbatim from the Microsoft Support docs, and iterative-convergence tolerances plus `#NUM!` contracts are quoted directly where available.

## Summary table

| Function | Vendor Baseline | One-line Summary | Primary Source |
| --- | --- | --- | --- |
| FV | Excel | Future value of an annuity with constant rate and constant payment. | [FV](https://support.microsoft.com/en-us/office/fv-function-2eef9f44-a084-4c61-bdd8-4fe4bb1b71b3) |
| PV | Excel | Present value of an annuity with constant rate and constant payment. | [PV](https://support.microsoft.com/en-us/office/pv-function-23879d31-0e02-4321-be01-da16e8168cbd) |
| PMT | Excel | Periodic payment for an annuity with constant rate. | [PMT](https://support.microsoft.com/en-us/office/pmt-function-0214da64-9a63-4996-bc20-214433fa6441) |
| PPMT | Excel | Principal portion of a given annuity payment period. | [PPMT](https://support.microsoft.com/en-us/office/ppmt-function-c370d9e3-7749-4ca4-beea-b06c6ac95e1b) |
| IPMT | Excel | Interest portion of a given annuity payment period. | [IPMT](https://support.microsoft.com/en-us/office/ipmt-function-5cce0ad6-8402-4a41-8d29-61a0b054cb6f) |
| NPER | Excel | Number of periods required for an annuity. | [NPER](https://support.microsoft.com/en-us/office/nper-function-240535b5-6653-4d2d-bfcf-b6a38151d815) |
| RATE | Excel | Periodic interest rate of an annuity (iterative). | [RATE](https://support.microsoft.com/en-us/office/rate-function-9f665657-4a7e-4bb7-a030-83fc59e748ce) |
| NPV | Excel | Net present value of equally-spaced cash flows at end of each period. | [NPV](https://support.microsoft.com/en-us/office/npv-function-8672cb67-2576-4d07-b67b-ac28acf2a568) |
| XNPV | Excel | Net present value of cash flows with explicit dates; 365-day basis. | [XNPV](https://support.microsoft.com/en-us/office/xnpv-function-1b42bbf6-370f-4532-a0eb-d67c16b664b7) |
| IRR | Excel | Internal rate of return of periodic cash flows (iterative). | [IRR](https://support.microsoft.com/en-us/office/irr-function-64925eaa-9988-495b-b290-3ad0c163c1bc) |
| MIRR | Excel | Modified IRR using separate finance and reinvestment rates. | [MIRR](https://support.microsoft.com/en-us/office/mirr-function-b020f038-7492-4fb4-93c1-35c345b53524) |
| XIRR | Excel | IRR of cash flows with explicit dates; 365-day basis (iterative). | [XIRR](https://support.microsoft.com/en-us/office/xirr-function-de1242ec-6477-445b-b11b-a303ad9adc9d) |
| PDURATION | Excel | Number of periods for pv to reach fv at a constant rate. | [PDURATION](https://support.microsoft.com/en-us/office/pduration-function-44f33460-5be5-4c90-b857-22308892adaf) |
| RRI | Excel | Equivalent periodic interest rate for the growth from pv to fv. | [RRI](https://support.microsoft.com/en-us/office/rri-function-6f5822d8-7ef1-4233-944c-79e8172930f4) |
| CUMIPMT | Excel | Cumulative interest paid between two periods of a loan. | [CUMIPMT](https://support.microsoft.com/en-us/office/cumipmt-function-61067bb0-9016-427d-b95b-1a752af0e606) |
| CUMPRINC | Excel | Cumulative principal paid between two periods of a loan. | [CUMPRINC](https://support.microsoft.com/en-us/office/cumprinc-function-94a4516d-bd65-41a1-bc16-053a6af4c04d) |
| ISPMT | Excel | Interest paid in a given period on a straight-line (even-principal) loan. | [ISPMT](https://support.microsoft.com/en-us/office/ispmt-function-fa58adb6-9d39-4ce0-8f43-75399cea56cc) |
| EFFECT | Excel | Effective annual rate from nominal rate and compounding frequency. | [EFFECT](https://support.microsoft.com/en-us/office/effect-function-910d4e4c-79e2-4009-95e6-507e04f11bc4) |
| NOMINAL | Excel | Nominal annual rate from effective rate and compounding frequency. | [NOMINAL](https://support.microsoft.com/en-us/office/nominal-function-7f1ae29b-6b92-435e-b950-ad8b190ddd2b) |
| FVSCHEDULE | Excel | Future value of a principal after a series of per-period compound rates. | [FVSCHEDULE](https://support.microsoft.com/en-us/office/fvschedule-function-bec29522-bd87-4082-bab9-a241f3fb251d) |

## FV

### Vendor baseline
Excel.

### Signature
`FV(rate, nper, pmt, [pv], [type])`

- `rate` (required): interest rate per period.
- `nper` (required): total number of payment periods.
- `pmt` (required): constant payment per period; may be omitted only when `pv` is supplied (in which case `pmt` is treated as 0).
- `pv` (optional, default `0`): present value / lump sum today.
- `type` (optional, default `0`): `0` = payments at end of period; `1` = payments at beginning of period.

### Semantics
Returns the future value of an investment given constant periodic payments and a constant interest rate. Underlying relation (type = 0):
`pv * (1+rate)^nper + pmt * ((1+rate)^nper - 1)/rate + fv = 0`. When `rate = 0`, the degenerate form is `pv + pmt*nper + fv = 0`. `rate` and `nper` units must be consistent (e.g., monthly rate with months). Excel sign convention: cash paid out (deposits, loan-funding outflows) is negative, cash received (proceeds) is positive; inverting signs inverts the sign of the result.

### Edge cases & errors
- Non-numeric `rate`, `nper`, `pmt`, `pv`, or `type`: `#VALUE!`.
- `type` other than `0` or `1`: `#NUM!` (documented generally across the TVM pack).
- No explicit #NUM! contract for `rate` or `nper` domain is documented; extreme magnitudes that overflow the exponentiation are typically returned as `#NUM!`.

### Array / spill behavior
Docs are silent. Excel treats `FV` as a scalar function; under dynamic arrays, array inputs lift element-wise but this is not explicitly documented.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/fv-function-2eef9f44-a084-4c61-bdd8-4fe4bb1b71b3>

### Candidate harness cases
- Happy path: `FV(0.06/12, 10, -200, -500, 1)` ≈ `2581.40` (rounded to 2dp).
- Zero-rate degenerate: `FV(0, 10, -100, 0, 0)` = `1000` (exact).
- Sign inversion: `FV(0.05, 3, 1000, 0, 0)` ≈ `-3152.50` (2dp) — same magnitude as negative-`pmt` case with flipped sign.

## PV

### Vendor baseline
Excel.

### Signature
`PV(rate, nper, pmt, [fv], [type])`

- `rate` (required), `nper` (required), `pmt` (required).
- `fv` (optional, default `0`).
- `type` (optional, default `0`): `0` = end of period; `1` = beginning.

### Semantics
Returns the present value (today's lump sum) of a stream of equal future payments at constant rate. Same underlying relation as `FV` with `pv` solved for. `rate/nper` unit consistency is required. Sign convention: outflows negative, inflows positive. `pmt` must be supplied; if the loan/annuity has no periodic payment, pass `0`.

### Edge cases & errors
- Non-numeric arguments: `#VALUE!`.
- `type` not in `{0, 1}`: `#NUM!`.
- Docs note the units-consistency pitfall (monthly vs. annual) but do not enumerate a specific error for mismatches; results are simply wrong-valued, not errored.

### Array / spill behavior
Docs are silent.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/pv-function-23879d31-0e02-4321-be01-da16e8168cbd>

### Candidate harness cases
- Happy path: `PV(0.08/12, 12*20, 500, 0, 0)` ≈ `-59777.15` (2dp; loan that can be funded by $500/mo payments over 20y at 8%).
- Zero-rate: `PV(0, 10, -100, 0, 0)` = `1000` (exact).
- Type=1 contract: `PV(0.05, 3, -100, 0, 1)` ≈ `285.94` (2dp) — must differ from `type=0` variant by the `(1+rate)` factor.

## PMT

### Vendor baseline
Excel.

### Signature
`PMT(rate, nper, pv, [fv], [type])`

- `rate`, `nper`, `pv` (required).
- `fv` (optional, default `0`).
- `type` (optional, default `0`).

### Semantics
Returns the periodic payment that amortizes `pv` to `fv` at `rate` over `nper` periods. Includes both principal and interest. Unit consistency between `rate` and `nper` is required. Sign convention: for a loan where `pv` is entered as positive (money received), the returned payment is negative (cash paid out).

### Edge cases & errors
- Non-numeric arguments: `#VALUE!`.
- `type` not in `{0, 1}`: `#NUM!`.
- `rate = 0`: degenerates to `-(pv + fv)/nper`.
- `nper = 0`: `#NUM!` (division-by-zero path; docs do not explicitly enumerate).

### Array / spill behavior
Docs are silent.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/pmt-function-0214da64-9a63-4996-bc20-214433fa6441>

### Candidate harness cases
- Happy path: `PMT(0.08/12, 10, 10000)` ≈ `-1037.03` (2dp; 10-month loan of $10,000 at 8% APR).
- Zero-rate: `PMT(0, 5, 1000)` = `-200` (exact).
- Sign contract: `PMT(0.06/12, 360, -200000)` ≈ `1199.10` (2dp) — `pv` negative flips sign of result.

## PPMT

### Vendor baseline
Excel.

### Signature
`PPMT(rate, per, nper, pv, [fv], [type])`

- `rate`, `per`, `nper`, `pv` (required).
- `fv` (optional, default `0`).
- `type` (optional, default `0`).
- `per` must be in `1..nper` (1-based period index).

### Semantics
Returns the principal portion of the payment for period `per` on an amortizing annuity. By identity, `PPMT + IPMT = PMT` for the same period and parameters. Results carry the same sign as the overall `PMT` (outflow for a positive-`pv` loan). As `per` increases from 1 to `nper`, the principal portion grows (magnitude increases) while the interest portion shrinks.

### Edge cases & errors
- `per < 1` or `per > nper`: `#NUM!` (per docs: "must be in the range 1 to nper").
- Non-integer `per` is truncated toward zero per Excel's general rule; docs are silent on whether `per = 1.9` is allowed, so treat as underdocumented.
- Non-numeric args: `#VALUE!`.
- `type` not in `{0, 1}`: `#NUM!`.

### Array / spill behavior
Docs are silent.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/ppmt-function-c370d9e3-7749-4ca4-beea-b06c6ac95e1b>

### Candidate harness cases
- Happy path: `PPMT(0.10/12, 1, 24, 2000)` ≈ `-75.62` (2dp; first-period principal on a $2000, 2-year, 10% APR loan).
- Identity check: for `rate=0.05, nper=12, pv=-10000`, `PPMT(..., 6, ...) + IPMT(..., 6, ...)` ≈ `PMT(0.05, 12, -10000)` ≈ `1128.25` (2dp).
- Out-of-range period: `PPMT(0.05, 0, 12, 1000)` → `#NUM!`.

## IPMT

### Vendor baseline
Excel.

### Signature
`IPMT(rate, per, nper, pv, [fv], [type])`

- `rate`, `per`, `nper`, `pv` (required).
- `fv` (optional, default `0`).
- `type` (optional, default `0`).
- `per` in `1..nper`.

### Semantics
Returns the interest portion of the payment for period `per`. Standard Excel sign convention: for a positive `pv` loan, the interest component is negative (outflow). As `per` increases, interest magnitude decreases. For `type = 1` (payment at beginning of period), period 1 has zero interest.

### Edge cases & errors
- `per < 1` or `per > nper`: `#NUM!`.
- Non-numeric args: `#VALUE!`.
- `type` not in `{0, 1}`: `#NUM!`.
- Documentation does not explicitly note the `type=1, per=1 → 0` edge; flagged as worth pinning in the harness.

### Array / spill behavior
Docs are silent.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/ipmt-function-5cce0ad6-8402-4a41-8d29-61a0b054cb6f>

### Candidate harness cases
- Happy path: `IPMT(0.10/12, 1, 3*12, 8000)` ≈ `-66.67` (2dp; first-period interest on $8000, 3-year, 10% APR loan).
- `type=1` zero-interest contract: `IPMT(0.05, 1, 10, 1000, 0, 1)` = `0` (exact).
- Identity with PPMT: `IPMT(0.05, 3, 12, -10000) + PPMT(0.05, 3, 12, -10000) = PMT(0.05, 12, -10000)` within floating tolerance.

## NPER

### Vendor baseline
Excel.

### Signature
`NPER(rate, pmt, pv, [fv], [type])`

- `rate`, `pmt`, `pv` (required).
- `fv` (optional, default `0`).
- `type` (optional, default `0`).

### Semantics
Returns the number of periods required to amortize `pv` to `fv` given constant `pmt` and `rate`. Non-integer results are returned as-is (the fractional remainder represents a partial final period). Sign convention: typical usage has `pmt` and `pv` of opposite signs (e.g., loan `pv` positive, `pmt` negative, or deposit `pmt` negative with desired positive `fv`).

### Edge cases & errors
- Non-numeric args: `#VALUE!`.
- `type` not in `{0, 1}`: `#NUM!`.
- Infeasible cash-flow configuration (e.g., `pmt` cannot reach `fv` because it's on the wrong side of the balance): `#NUM!`. Docs do not list specific triggering conditions — underdocumented.
- `rate = 0` with `pmt = 0`: `#NUM!` (no unique solution).

### Array / spill behavior
Docs are silent.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/nper-function-240535b5-6653-4d2d-bfcf-b6a38151d815>

### Candidate harness cases
- Happy path: `NPER(0.12/12, -100, -1000, 10000, 1)` ≈ `59.67` (2dp).
- Zero-rate: `NPER(0, -100, 0, 1000)` = `10` (exact).
- Infeasibility: `NPER(0.05, 10, 1000)` → `#NUM!` (both `pmt` and `pv` are positive, so balance can never reach zero).

## RATE

### Vendor baseline
Excel.

### Signature
`RATE(nper, pmt, pv, [fv], [type], [guess])`

- `nper`, `pmt`, `pv` (required).
- `fv` (optional, default `0`).
- `type` (optional, default `0`).
- `guess` (optional, default `0.1` — "If you omit guess, it is assumed to be 10 percent").

### Semantics
Iteratively solves the annuity equation for the per-period rate. Docs: "RATE is calculated by iteration and can have zero or more solutions. If the successive results of RATE do not converge to within 0.0000001 after 20 iterations, RATE returns the #NUM! error value." Recovery: "try different values for guess. RATE usually converges if guess is between 0 and 1." Sign convention: `pv` and `pmt` should have opposite signs for a solution to exist.

### Edge cases & errors
- Non-convergence after 20 iterations: `#NUM!`.
- Non-numeric args: `#VALUE!`.
- `type` not in `{0, 1}`: `#NUM!`.
- Multiple-solution regime (e.g., mixed-sign payment structures) is allowed; Excel returns whichever root the Newton iteration finds from `guess`.

### Array / spill behavior
Docs are silent.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/rate-function-9f665657-4a7e-4bb7-a030-83fc59e748ce>

### Candidate harness cases
- Happy path: `RATE(4*12, -200, 8000)` ≈ `0.00770` per month (≈ 9.24% APR, 5dp).
- Default guess: `RATE(10, -100, 1000)` = `0` exactly (consistent with zero-rate annuity identity `-pmt*nper = pv`).
- Convergence failure contract: `RATE(3, 100, 100, 100, 0, 0.1)` → `#NUM!` (all same-sign cash flows, no root).

## NPV

### Vendor baseline
Excel.

### Signature
`NPV(rate, value1, [value2], ...)`

- `rate` (required): discount rate per period.
- `value1` (required), `value2`, ... optional; up to 254 total value arguments.

### Semantics
Returns `Σ value_i / (1 + rate)^i` for `i = 1..n`. The investment is assumed to begin **one period before `value1`**, and **`value1` is discounted as occurring at the end of period 1** (not period 0). For an initial outflow at period 0, add it to the result outside the function: `initial + NPV(rate, ...)`. Value arguments passed directly (not via a range) that are text, logical, or non-coercible are returned as `#VALUE!`; but values inside a range/array argument (empty cells, text, logicals, errors) are ignored silently.

### Edge cases & errors
- Direct argument that is a non-numeric literal: `#VALUE!`.
- Errors inside a referenced range: ignored for empties/text/logicals; actual error cells propagate as `#N/A` / `#DIV/0!` / etc. — docs are silent on whether error cells propagate vs. are skipped, flag as underdocumented.
- `rate = -1`: `#DIV/0!` (not explicitly documented, deducible from formula).

### Array / spill behavior
Docs describe range-argument handling (ignore non-numerics, count numerics) but do not describe dynamic-array spill. Flag as silent on spill.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/npv-function-8672cb67-2576-4d07-b67b-ac28acf2a568>

### Candidate harness cases
- Happy path (from Excel docs): `NPV(0.1, -10000, 3000, 4200, 6800)` ≈ `1188.44` (2dp).
- End-of-period-1 contract: `NPV(0.1, 110)` = `100` exactly (not `110`) — confirms first value is discounted one period.
- Initial-outflow idiom: `-10000 + NPV(0.08, 2000, 2000, 2000, 2000, 2000)` ≈ `-2010.18` (2dp).

## XNPV

### Vendor baseline
Excel.

### Signature
`XNPV(rate, values, dates)`

- `rate` (required).
- `values` (required): series of cash flows; must include at least one positive and one negative value.
- `dates` (required): parallel series of dates, first date is the reference date (`t0`).

### Semantics
Returns `Σ value_i / (1 + rate)^((date_i - date_0) / 365)`. Uses a 365-day year basis. Date arguments are truncated to integers. The first date establishes `t0`; subsequent dates may be in any order but must all be on or after `t0` per docs ("the first date indicates the beginning of the schedule of payments. All other dates must be later than this date, but may occur in any order").

### Edge cases & errors
- Any date earlier than `dates[0]`: `#NUM!`.
- `values` and `dates` have different lengths: `#NUM!`.
- Non-numeric values or invalid (non-coercible) dates: `#VALUE!`.
- Docs do not explicitly require one-positive-and-one-negative (XNPV — this is XIRR's rule), but values with `rate = -1` would cause `#DIV/0!` or `#NUM!` via the discount denominator.

### Array / spill behavior
`values` and `dates` are array references by design; the result is a single scalar. No spill documentation.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/xnpv-function-1b42bbf6-370f-4532-a0eb-d67c16b664b7>

### Candidate harness cases
- Happy path (from Excel docs): `XNPV(0.09, {-10000, 2750, 4250, 3250, 2750}, {DATE(2008,1,1), DATE(2008,3,1), DATE(2008,10,30), DATE(2009,2,15), DATE(2009,4,1)})` ≈ `2086.65` (2dp).
- Length mismatch: `XNPV(0.05, {-100, 50, 50}, {DATE(2020,1,1), DATE(2020,7,1)})` → `#NUM!`.
- Date-before-t0: `XNPV(0.05, {-100, 110}, {DATE(2020,6,1), DATE(2020,1,1)})` → `#NUM!`.

## IRR

### Vendor baseline
Excel.

### Signature
`IRR(values, [guess])`

- `values` (required): array of periodic cash flows containing at least one positive and one negative entry.
- `guess` (optional, default `0.1` / 10%).

### Semantics
Solves `NPV(irr, values) = 0` iteratively from `guess`, using periods equal to the position index (starting at period 0 for `values[0]`, period 1 for `values[1]`, ...). Docs: "Starting with guess, IRR cycles through the calculation until the result is accurate within 0.00001 percent. If IRR can't find a result that works after 20 tries, the #NUM! error value is returned." Order of values is meaningful. Text, logical, and empty cells in a referenced range are ignored; pass-by-value literals that are non-numeric are `#VALUE!`.

### Edge cases & errors
- No sign change (all-positive or all-negative values): `#NUM!`.
- Non-convergence after 20 iterations: `#NUM!` (retry with a different `guess`).
- `values` is a scalar: `#NUM!` (at minimum two cash flows needed).
- Cash-flow series with multiple roots: Excel returns the root closest to `guess`.

### Array / spill behavior
Input is an array/reference by design. Result is scalar. Docs silent on spill.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/irr-function-64925eaa-9988-495b-b290-3ad0c163c1bc>

### Candidate harness cases
- Happy path (from Excel docs): `IRR({-70000, 12000, 15000, 18000, 21000, 26000})` ≈ `0.0866` (8.66%, 4dp).
- After-two-years failure: `IRR({-70000, 12000, 15000}, -0.1)` → `#NUM!` (if unreachable from guess).
- Sign-change requirement: `IRR({100, 200, 300})` → `#NUM!`.

## MIRR

### Vendor baseline
Excel.

### Signature
`MIRR(values, finance_rate, reinvest_rate)`

- `values` (required): array of periodic cash flows with at least one positive and one negative value.
- `finance_rate` (required): rate paid on financed (negative) cash flows.
- `reinvest_rate` (required): rate earned on reinvested (positive) cash flows.

### Semantics
Returns the modified IRR that explicitly distinguishes financing and reinvestment rates — addresses IRR's implicit-same-rate assumption. Computation: compute PV of negative flows at `finance_rate`, FV of positive flows at `reinvest_rate`, then solve for the rate that equates them over `n-1` periods (where `n = COUNT(values)`). Order of values matters. In referenced ranges, text, logicals, and empty cells are ignored; zero values are included.

### Edge cases & errors
- All-positive or all-negative values: `#DIV/0!` (explicitly documented: values must contain at least one positive and one negative, otherwise division by zero in the interior formula).
- Non-numeric literal values: `#VALUE!`.
- `values` shorter than 2 non-ignored entries: `#DIV/0!`.
- `finance_rate = -1` or `reinvest_rate = -1`: `#DIV/0!`.

### Array / spill behavior
Docs silent on dynamic-array spill.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/mirr-function-b020f038-7492-4fb4-93c1-35c345b53524>

### Candidate harness cases
- Happy path (from Excel docs): `MIRR({-120000, 39000, 30000, 21000, 37000, 46000}, 0.10, 0.12)` ≈ `0.1261` (12.61%, 4dp).
- Sign-change requirement: `MIRR({100, 200, 300}, 0.10, 0.12)` → `#DIV/0!`.
- `reinvest_rate` differs from `finance_rate`: `MIRR({-100, 50, 50, 50}, 0.05, 0.10) != IRR({-100, 50, 50, 50})` (pure differentiation test).

## XIRR

### Vendor baseline
Excel.

### Signature
`XIRR(values, dates, [guess])`

- `values` (required): series of cash flows with at least one positive and one negative entry.
- `dates` (required): parallel series of dates; first date is `t0`.
- `guess` (optional, default `0.1`).

### Semantics
Solves `XNPV(xirr, values, dates) = 0` iteratively from `guess`. Uses a 365-day year basis. Docs: "Microsoft Excel uses an iterative technique for calculating XIRR. ... XIRR cycles through the calculation until the result is accurate within 0.000001 percent. If XIRR can't find a result that works after 100 tries, the #NUM! error value is returned." Date values are truncated to integers.

### Edge cases & errors
- All-positive or all-negative values (no sign change): `#NUM!`.
- Any date earlier than `dates[0]`: `#NUM!`.
- `values.length != dates.length`: `#NUM!`.
- Invalid (non-coercible) date: `#VALUE!`.
- Non-convergence after 100 iterations: `#NUM!`.

### Array / spill behavior
Docs silent on spill.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/xirr-function-de1242ec-6477-445b-b11b-a303ad9adc9d>

### Candidate harness cases
- Happy path (from Excel docs): `XIRR({-10000, 2750, 4250, 3250, 2750}, {DATE(2008,1,1), DATE(2008,3,1), DATE(2008,10,30), DATE(2009,2,15), DATE(2009,4,1)})` ≈ `0.3733` (37.33%, 4dp).
- Length mismatch: `XIRR({-100, 110}, {DATE(2020,1,1)})` → `#NUM!`.
- Sign-change requirement: `XIRR({100, 200}, {DATE(2020,1,1), DATE(2021,1,1)})` → `#NUM!`.

## PDURATION

### Vendor baseline
Excel.

### Signature
`PDURATION(rate, pv, fv)`

- `rate` (required): interest rate per period.
- `pv` (required): present value.
- `fv` (required): future value.

### Semantics
Returns the number of periods required for `pv` to grow to `fv` at a constant `rate`: `log(fv/pv) / log(1+rate)`. All three arguments must be positive. Unlike `NPER`, `PDURATION` is for lump-sum compounding (no periodic payments).

### Edge cases & errors
- Any non-numeric argument: `#VALUE!`.
- `rate <= 0`, `pv <= 0`, or `fv <= 0`: `#NUM!` ("PDURATION requires that all arguments are positive values").

### Array / spill behavior
Docs silent. Scalar inputs / scalar output.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/pduration-function-44f33460-5be5-4c90-b857-22308892adaf>

### Candidate harness cases
- Happy path (from Excel docs): `PDURATION(0.025, 2000, 2200)` ≈ `3.86` (2dp).
- Non-positive input: `PDURATION(0.05, -1000, 2000)` → `#NUM!`.
- Zero rate: `PDURATION(0, 1000, 2000)` → `#NUM!`.

## RRI

### Vendor baseline
Excel.

### Signature
`RRI(nper, pv, fv)`

- `nper` (required): number of periods.
- `pv` (required): present value.
- `fv` (required): future value.

### Semantics
Returns the equivalent per-period interest rate: `(fv/pv)^(1/nper) - 1`. Inverse of `PDURATION` given known periods. Docs do not explicitly enumerate positivity constraints, but `#NUM!` is returned for invalid values — underdocumented on precise triggers.

### Edge cases & errors
- Non-numeric arguments: `#VALUE!`.
- Invalid values (generally: `nper <= 0`, `pv` and `fv` of opposite sign, `pv = 0`, or negative `fv/pv` ratio with non-integer exponent): `#NUM!`. Flag as underdocumented — the Microsoft page says only "Returns the #NUM! error value when argument values are not valid" without enumerating.

### Array / spill behavior
Docs silent.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/rri-function-6f5822d8-7ef1-4233-944c-79e8172930f4>

### Candidate harness cases
- Happy path (from Excel docs): `RRI(96, 10000, 11000)` ≈ `0.000993 4` (0.0993% per period, ≈ 1.195% annualized, 6dp).
- Inverse of PDURATION: `RRI(PDURATION(0.05, 1000, 2000), 1000, 2000)` ≈ `0.05` (within tolerance).
- Invalid argument: `RRI(0, 1000, 2000)` → `#NUM!`.

## CUMIPMT

### Vendor baseline
Excel.

### Signature
`CUMIPMT(rate, nper, pv, start_period, end_period, type)`

All six arguments are required. `type` has no default — must be explicitly supplied as `0` (end of period) or `1` (beginning).

- Periods are numbered beginning with 1.

### Semantics
Returns the cumulative interest paid on a loan between `start_period` and `end_period` inclusive. Equivalent to `SUM(IPMT(..., per, ...))` for `per = start_period..end_period`. For a positive `pv` loan, the result is negative (interest is a cash outflow). Unit consistency: e.g., monthly rate (annual/12) with monthly `nper` and period indices in months.

### Edge cases & errors
Returns `#NUM!` when any of the following hold (from Microsoft docs):
- `rate <= 0`
- `nper <= 0`
- `pv <= 0`
- `start_period < 1`
- `end_period < 1`
- `start_period > end_period`
- `type` is any value other than `0` or `1`

Non-numeric arguments: `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/cumipmt-function-61067bb0-9016-427d-b95b-1a752af0e606>

### Candidate harness cases
- Happy path: `CUMIPMT(0.09/12, 30*12, 125000, 13, 24, 0)` ≈ `-11135.23` (2dp; interest paid in year 2 of a 30-year $125k mortgage at 9% APR).
- `start_period > end_period`: `CUMIPMT(0.05/12, 120, 10000, 10, 5, 0)` → `#NUM!`.
- Invalid `type`: `CUMIPMT(0.05/12, 120, 10000, 1, 12, 2)` → `#NUM!`.

## CUMPRINC

### Vendor baseline
Excel.

### Signature
`CUMPRINC(rate, nper, pv, start_period, end_period, type)`

All six arguments are required. Same argument roles and 1-based period indexing as `CUMIPMT`.

### Semantics
Returns the cumulative principal paid on a loan between `start_period` and `end_period`. Equivalent to `SUM(PPMT(..., per, ...))` for `per = start_period..end_period`. Sign follows `PPMT`: for a positive-`pv` loan, the result is negative. Identity: `CUMIPMT + CUMPRINC = PMT * (end_period - start_period + 1)` within floating tolerance.

### Edge cases & errors
Same `#NUM!` triggers as `CUMIPMT`:
- `rate <= 0`, `nper <= 0`, `pv <= 0`.
- `start_period < 1`, `end_period < 1`, `start_period > end_period`.
- `type` not in `{0, 1}`.

Non-numeric arguments: `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/cumprinc-function-94a4516d-bd65-41a1-bc16-053a6af4c04d>

### Candidate harness cases
- Happy path: `CUMPRINC(0.09/12, 30*12, 125000, 13, 24, 0)` ≈ `-934.11` (2dp; principal paid in year 2 of a 30-year $125k mortgage at 9% APR).
- Full-loan sum: `CUMPRINC(0.05/12, 60, 10000, 1, 60, 0)` ≈ `-10000` (2dp; all principal paid over full term).
- `rate = 0` error: `CUMPRINC(0, 12, 10000, 1, 6, 0)` → `#NUM!`.

## ISPMT

### Vendor baseline
Excel.

### Signature
`ISPMT(rate, per, nper, pv)`

All four arguments are required.

- `per` is in `1..nper` but is internally zero-indexed for the remaining-balance calculation. Docs: "be careful about the way you specify rate and nper. ... Per — Required. The period for which you want to find the interest, and must be between 1 and Nper."

### Semantics
Returns interest paid for period `per` on a loan with **even principal payments** (straight-line amortization), not even total payments as in `IPMT`. Each period, the remaining balance is `pv * (1 - per/nper)` (after `per` principal payments of `pv/nper` each), so `ISPMT(rate, per, nper, pv) = -rate * pv * (1 - per/nper)` when `pv` is positive. Note the zero-origin convention: `ISPMT(rate, 0, nper, pv)` gives interest for the first period before any principal is paid.

### Edge cases & errors
- Non-numeric arguments: `#VALUE!`.
- `per` outside `0..nper`: docs say `per` must be in `1..nper`, but the formula computes for any `per` value; Excel accepts `per = 0` (interest on full balance) without error. Flag as ambiguous — doc range says `1..Nper`, behavior allows `0`.
- `nper = 0`: `#DIV/0!`.

### Array / spill behavior
Docs silent.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/ispmt-function-fa58adb6-9d39-4ce0-8f43-75399cea56cc>

### Candidate harness cases
- Happy path: `ISPMT(0.10/12, 1, 3*12, 8000000)` ≈ `-64814.81` (2dp; first-period interest on $8M, 3-year, 10% APR loan after one principal payment).
- Zero-per interest on full balance: `ISPMT(0.05, 0, 12, -1200)` = `60` (exact, interest on undepreciated $1200 at 5%).
- Final-period zero: `ISPMT(0.05, 12, 12, -1200)` = `0` (balance fully paid).

## EFFECT

### Vendor baseline
Excel.

### Signature
`EFFECT(nominal_rate, npery)`

- `nominal_rate` (required): the nominal annual interest rate.
- `npery` (required): the number of compounding periods per year. **Truncated to an integer** before use.

### Semantics
Returns the effective annual interest rate given a nominal (stated) annual rate compounded `npery` times per year: `effective = (1 + nominal_rate/npery)^npery - 1`. Because `npery` is truncated, `EFFECT(0.05, 4.9)` behaves identically to `EFFECT(0.05, 4)`.

### Edge cases & errors
- Non-numeric arguments: `#VALUE!`.
- `nominal_rate <= 0` or `npery < 1` (after truncation): `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/effect-function-910d4e4c-79e2-4009-95e6-507e04f11bc4>

### Candidate harness cases
- Happy path: `EFFECT(0.0525, 4)` ≈ `0.053543` (6dp).
- Truncation contract: `EFFECT(0.05, 4.9)` = `EFFECT(0.05, 4)` ≈ `0.050945` (6dp).
- Invalid: `EFFECT(0.05, 0.5)` → `#NUM!` (truncates to 0, which is `< 1`).

## NOMINAL

### Vendor baseline
Excel.

### Signature
`NOMINAL(effect_rate, npery)`

- `effect_rate` (required): the effective annual interest rate.
- `npery` (required): compounding periods per year. **Truncated to an integer**.

### Semantics
Inverse of `EFFECT`: `nominal = npery * ((1 + effect_rate)^(1/npery) - 1)`. Satisfies `EFFECT(NOMINAL(r, n), n) = r` (to floating tolerance).

### Edge cases & errors
- Non-numeric arguments: `#VALUE!`.
- `effect_rate <= 0` or `npery < 1` (after truncation): `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/nominal-function-7f1ae29b-6b92-435e-b950-ad8b190ddd2b>

### Candidate harness cases
- Happy path (from Excel docs): `NOMINAL(0.053543, 4)` ≈ `0.05250032` (8dp).
- Round-trip: `EFFECT(NOMINAL(0.06, 12), 12)` ≈ `0.06` (within tolerance).
- Invalid: `NOMINAL(0, 4)` → `#NUM!`.

## FVSCHEDULE

### Vendor baseline
Excel.

### Signature
`FVSCHEDULE(principal, schedule)`

- `principal` (required): present value.
- `schedule` (required): array of per-period interest rates applied sequentially.

### Semantics
Returns `principal * Π (1 + schedule_i)` for each rate in `schedule`. Designed for variable-rate compounding where the rate changes every period. Docs: "Blank cells are taken as zeros (no interest)." Non-numeric non-blank cells in `schedule` cause `#VALUE!`.

### Edge cases & errors
- Any non-numeric, non-blank cell in `schedule`: `#VALUE!`.
- Non-numeric `principal`: `#VALUE!`.
- Empty `schedule`: behavior undocumented — flag as ambiguous.

### Array / spill behavior
`schedule` is an array argument by design; output is scalar. Docs silent on dynamic-array spill.

### Sources
- Microsoft: <https://support.microsoft.com/en-us/office/fvschedule-function-bec29522-bd87-4082-bab9-a241f3fb251d>

### Candidate harness cases
- Happy path (from Excel docs): `FVSCHEDULE(1, {0.09, 0.11, 0.1})` ≈ `1.3309` (4dp).
- Blank-as-zero contract: `FVSCHEDULE(1000, {0.05, "", 0.05})` ≈ `1102.50` (2dp) — middle blank treated as 0% growth.
- Non-numeric in schedule: `FVSCHEDULE(1000, {0.05, "foo", 0.05})` → `#VALUE!`.
