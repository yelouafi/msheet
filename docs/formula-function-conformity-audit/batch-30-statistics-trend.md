# Batch 30: Statistics Trend and Forecast Arrays

| Function | Impl | Excel Source | Status |
| --- | --- | --- | --- |
| `FORECAST` | `statistics-trend.ts` | [MS](https://support.microsoft.com/en-us/office/forecast-and-forecast-linear-functions-50ca49c9-7b40-4892-94e4-7ad38bbeda99) | Aligned |
| `FORECAST.LINEAR` | `statistics-trend.ts`; alias of FORECAST | [MS](https://support.microsoft.com/en-us/office/forecast-and-forecast-linear-functions-50ca49c9-7b40-4892-94e4-7ad38bbeda99) | Aligned |
| `FORECAST.ETS` | `statistics-trend.ts`; additive ETS with shared preprocessing / parameter search core | [MS](https://support.microsoft.com/en-us/office/forecast-ets-function-15389b8b-677e-4fbd-bd95-21d464333f41) | Mostly aligned |
| `FORECAST.ETS.CONFINT` | `statistics-trend.ts`; confidence radius over the shared ETS fit | [MS](https://support.microsoft.com/en-us/office/forecast-ets-confint-function-6d4a7557-11fa-4678-9e6a-dbcc31a7c7df) | Mostly aligned |
| `FORECAST.ETS.SEASONALITY` | `statistics-trend.ts`; penalized seasonal-strength auto-detection over the shared ETS prep | [MS](https://support.microsoft.com/en-us/office/forecast-ets-seasonality-function-32a27a3b-d22f-42ce-8c5d-ef3649269f3c) | Mostly aligned |
| `FORECAST.ETS.STAT` | `statistics-trend.ts`; exposes smoothing params / error metrics / detected step | [MS](https://support.microsoft.com/en-us/office/forecast-ets-stat-function-60f2ae14-d0cf-465e-9736-625ccaaa60b4) | Mostly aligned |
| `LINEST` | `statistics-trend.ts`; OLS via normal equations; spills 1×(k+1) or 5×(k+1) | [MS](https://support.microsoft.com/en-us/office/linest-function-84d7d0d9-6e50-4101-977a-fa7abf772b6d) | Aligned |
| `LOGEST` | `statistics-trend.ts`; log-transformed OLS for y = b·m^x; same shape contract as LINEST | [MS](https://support.microsoft.com/en-us/office/logest-function-f27462d8-3657-4030-866b-a272c1d18b4b) | Aligned |
| `TREND` | `statistics-trend.ts`; linear projection; shape mirrors new_xs | [MS](https://support.microsoft.com/en-us/office/trend-function-e2f135f0-8827-4096-9873-9a7cf7b51ef1) | Aligned |
| `GROWTH` | `statistics-trend.ts`; exponential projection via log-transformed OLS | [MS](https://support.microsoft.com/en-us/office/growth-function-541a91dc-3d5e-437d-b156-21324e68b80d) | Aligned |

## Batch summary

- All six functions share a closed-form OLS solver that builds the normal
  equations `XᵀX β = Xᵀy` and solves with Gaussian elimination and partial
  pivoting. Matrix sizes are small (k+1 ≤ ~30) so explicit inversion is
  also used for the diagnostic standard-error computation.
- `FORECAST` and `FORECAST.LINEAR` are registered together (alias) and
  return a scalar prediction computed directly from centered sums.
- The `FORECAST.ETS*` family shares a single preprocessing pipeline that
  flattens vector inputs, collapses duplicate timestamps via the aggregation
  code, fills up to 30% missing points, auto-detects seasonality, and fits
  an additive ETS state-space model with lightweight parameter search.
- `FORECAST.ETS` returns a scalar forecast; `FORECAST.ETS.CONFINT` returns a
  scalar confidence radius; `FORECAST.ETS.SEASONALITY` returns the detected
  period length; and `FORECAST.ETS.STAT` surfaces smoothing coefficients,
  accuracy metrics, or the detected timeline step size.
- The current ETS implementation is strongest on evenly spaced numeric
  timelines. Excel’s more calendar-aware date cadence handling (for example,
  first-of-month timelines whose raw serial deltas vary by month length)
  still needs deeper parity work, so the ETS rows are tracked as
  `Mostly aligned` rather than `Aligned`.
- `LINEST` returns a spilled 1×(k+1) row of coefficients ordered
  `[m_k, m_{k-1}, ..., m_1, b]`. With `stats=TRUE` it expands to a
  5×(k+1) diagnostics grid: coefficients, standard errors, `[r², seY, …]`,
  `[F, df, …]`, `[ssReg, ssRes, …]`, with trailing cells filled with `#N/A`.
- `LOGEST` fits `ln(y)` with the same solver and exponentiates the
  coefficients and intercept on output; diagnostics are reported in the
  log-space regression per Excel behavior.
- `TREND` and `GROWTH` project the fit onto caller-supplied `new_xs`
  (defaulting to the training xs) and preserve the shape of `new_xs` in
  the spilled result for the single-variable case.
- `LOGEST`/`GROWTH` reject non-positive `known_ys` with `#NUM!` before
  attempting the log transform.
- Shape mismatches (unequal observation counts, k mismatched against the
  xs orientation, fewer observations than parameters) return `#REF!`.
- All multi-cell outputs build a `FormulaArrayValue` via `createArrayValue`
  and rely on the evaluator's generic spill projection.
