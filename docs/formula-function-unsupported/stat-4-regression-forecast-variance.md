# STAT-4 — Statistical: Regression, Correlation, Forecasting, Variance & Permutations (Unsupported)

Historical note: large parts of this batch have since shipped across [batch-14-statistics-regression.md](../formula-function-conformity-audit/batch-14-statistics-regression.md), [batch-15-statistics-descriptive.md](../formula-function-conformity-audit/batch-15-statistics-descriptive.md), [batch-20-financial-tvm-follow-ons.md](../formula-function-conformity-audit/batch-20-financial-tvm-follow-ons.md), [batch-21-array-reducers.md](../formula-function-conformity-audit/batch-21-array-reducers.md), and [batch-30-statistics-trend.md](../formula-function-conformity-audit/batch-30-statistics-trend.md). The `FORECAST.ETS*` family now has an initial headless implementation in `batch-30`; keep this file as archived vendor research for the remaining parity details rather than as a pure missing-function tracker.

This document is a forward-looking specification for a batch of 29 Excel statistical functions covering regression/correlation (CORREL, PEARSON, RSQ, SLOPE, INTERCEPT, STEYX), covariance (COVAR, COVARIANCE.P, COVARIANCE.S), linear and exponential-smoothing forecasting (FORECAST, FORECAST.LINEAR, FORECAST.ETS and its companions), the variance/standard-deviation family including A-variants (VAR, VAR.P, VAR.S, VARA, VARP, VARPA, STDEV, STDEV.P, STDEV.S, STDEVA, STDEVP, STDEVPA), and the permutation counters (PERMUT, PERMUTATIONA). This spec was assembled from the vendor baseline (Microsoft Excel) before much of the batch landed, and now remains mostly as archival source research for residual parity details and the non-ETS tail. Google Sheets docs are used only where noted.

## Summary

| Function | Vendor Baseline | One-line Summary | Primary Source |
|---|---|---|---|
| CORREL | Excel | Pearson correlation coefficient `r` between two ranges | [MS CORREL](https://support.microsoft.com/en-us/office/correl-function-995dcef7-0c0a-4bed-a3fb-239d7b68ca92) |
| COVAR | Excel (legacy → COVARIANCE.P) | Population covariance (`/n`); kept for back-compat | [MS COVAR](https://support.microsoft.com/en-us/office/covar-function-50479552-2c03-4daf-bd71-a5ab88b2db03) |
| COVARIANCE.P | Excel | Population covariance (divisor `n`) | [MS COVARIANCE.P](https://support.microsoft.com/en-us/office/covariance-p-function-6f0e1e6d-956d-4e4b-9943-cfef0bf9edfc) |
| COVARIANCE.S | Excel | Sample covariance (divisor `n-1`) | [MS COVARIANCE.S](https://support.microsoft.com/en-us/office/covariance-s-function-0a539b74-7371-42aa-a18f-1f5320314977) |
| FORECAST | Excel (legacy → FORECAST.LINEAR) | Linear-regression prediction at `x` | [MS FORECAST / FORECAST.LINEAR](https://support.microsoft.com/en-us/office/forecast-and-forecast-linear-functions-50ca49c9-7b40-4892-94e4-7ad38bbeda99) |
| FORECAST.LINEAR | Excel | Linear-regression prediction at `x` | [MS FORECAST.LINEAR](https://support.microsoft.com/en-us/office/forecast-and-forecast-linear-functions-50ca49c9-7b40-4892-94e4-7ad38bbeda99) |
| FORECAST.ETS | Excel | Holt-Winters (AAA ETS) forecast at `target_date` | [MS FORECAST.ETS](https://support.microsoft.com/en-us/office/forecast-ets-function-15389b8b-677e-4fbd-bd95-21d464333f41) |
| FORECAST.ETS.CONFINT | Excel | Scalar confidence interval radius around an ETS forecast | [MS FORECAST.ETS.CONFINT](https://support.microsoft.com/en-us/office/forecast-ets-confint-function-6d4a7557-11fa-4678-9e6a-dbcc31a7c7df) |
| FORECAST.ETS.SEASONALITY | Excel | Scalar detected seasonality period | [MS FORECAST.ETS.SEASONALITY](https://support.microsoft.com/en-us/office/forecast-ets-seasonality-function-32a27a3b-d22f-42ce-8c5d-ef3649269f3c) |
| FORECAST.ETS.STAT | Excel | Scalar ETS model statistic selected by `statistic_type` (1..8) | [MS FORECAST.ETS.STAT](https://support.microsoft.com/en-us/office/forecast-ets-stat-function-60f2ae14-d0cf-465e-9736-625ccaaa60b4) |
| INTERCEPT | Excel | OLS y-intercept of the regression line | [MS INTERCEPT](https://support.microsoft.com/en-us/office/intercept-function-2a9b74e2-9d47-4772-b663-3bca70bf63ef) |
| PEARSON | Excel | Pearson `r` (same as CORREL, minor precision difference) | [MS PEARSON](https://support.microsoft.com/en-us/office/pearson-function-0c3e30fc-e5af-49c4-808a-3ef66e034c18) |
| RSQ | Excel | Coefficient of determination `r²` | [MS RSQ](https://support.microsoft.com/en-us/office/rsq-function-d7161715-250d-4a01-b80d-a8364f2be08f) |
| SLOPE | Excel | OLS slope of the regression line | [MS SLOPE](https://support.microsoft.com/en-us/office/slope-function-11fb8f97-3117-4813-98aa-61d7e01276b9) |
| STEYX | Excel | Standard error of predicted y for each x in the regression | [MS STEYX](https://support.microsoft.com/en-us/office/steyx-function-6ce74b2c-449d-4a6e-b9ac-f9cef5ba48ab) |
| PERMUT | Excel | Permutations without repetition `n!/(n-k)!` | [MS PERMUT](https://support.microsoft.com/en-us/office/permut-function-3bd1cb9a-2880-41ab-a197-f246a7a602d3) |
| PERMUTATIONA | Excel | Permutations with repetition `n^k` | [MS PERMUTATIONA](https://support.microsoft.com/en-us/office/permutationa-function-6c7d7fdc-d657-44e6-aa19-2857b25cae4e) |
| VAR | Excel (legacy → VAR.S) | Sample variance (divisor `n-1`) | [MS VAR](https://support.microsoft.com/en-us/office/var-function-1f2b7ab2-954d-4e17-ba2c-9e58b15a7da2) |
| VAR.P | Excel | Population variance (divisor `n`) | [MS VAR.P](https://support.microsoft.com/en-us/office/var-p-function-73d1285c-108c-4843-ba5d-a51f90656f3a) |
| VAR.S | Excel | Sample variance (divisor `n-1`) | [MS VAR.S](https://support.microsoft.com/en-us/office/var-s-function-913633de-136b-449d-813e-65a00b2b990b) |
| VARA | Excel | Sample variance, A-variant (TRUE=1, FALSE/text=0) | [MS VARA](https://support.microsoft.com/en-us/office/vara-function-3de77469-fa3a-47b4-85fd-81758a1e1d07) |
| VARP | Excel (legacy → VAR.P) | Population variance (divisor `n`) | [MS VARP](https://support.microsoft.com/en-us/office/varp-function-26a541c4-ecee-464d-a731-bd4c575b1a6b) |
| VARPA | Excel | Population variance, A-variant (TRUE=1, FALSE/text=0) | [MS VARPA](https://support.microsoft.com/en-us/office/varpa-function-59a62635-4e89-4fad-88ac-ce4dc0513b96) |
| STDEV | Excel (legacy → STDEV.S) | Sample standard deviation (`n-1`) | [MS STDEV](https://support.microsoft.com/en-us/office/stdev-function-51fecaaa-231e-4bbb-9230-33650a72c9b0) |
| STDEV.P | Excel | Population standard deviation (`n`) | [MS STDEV.P](https://support.microsoft.com/en-us/office/stdev-p-function-6e917c05-31a0-496f-ade7-4f4e7462f285) |
| STDEV.S | Excel | Sample standard deviation (`n-1`) | [MS STDEV.S](https://support.microsoft.com/en-us/office/stdev-s-function-7d69cf97-0c1f-4acf-be27-f3e83904cc23) |
| STDEVA | Excel | Sample stdev, A-variant (TRUE=1, FALSE/text=0) | [MS STDEVA](https://support.microsoft.com/en-us/office/stdeva-function-5ff38888-7ea5-48de-9a6d-11ed73b29e9d) |
| STDEVP | Excel (legacy → STDEV.P) | Population standard deviation (`n`) | [MS STDEVP](https://support.microsoft.com/en-us/office/stdevp-function-1f7c1c88-1bec-4422-8242-e9f7dc8bb195) |
| STDEVPA | Excel | Population stdev, A-variant (TRUE=1, FALSE/text=0) | [MS STDEVPA](https://support.microsoft.com/en-us/office/stdevpa-function-5578d4d6-455a-4308-ba14-b8933de8c74b) |

---

## CORREL

### Vendor baseline
Excel.

### Signature
`CORREL(array1, array2)` — both required, must be equally-sized ranges or arrays of numeric values.

### Semantics
Returns the Pearson product-moment correlation coefficient `r`, i.e. `cov(X,Y) / (σ_X · σ_Y)` using sample means `AVERAGE(array1)` and `AVERAGE(array2)`. Result lies in `[-1, +1]`.

### Edge cases & errors
- `#N/A` if `array1` and `array2` have different numbers of data points.
- `#DIV/0!` if either array is empty or if the standard deviation of either equals zero (i.e. all values identical).
- Text, logical values, and empty cells are **ignored**; zeros are counted.

### A-variants rule
Not applicable (CORREL has no A-variant).

### Legacy aliases
PEARSON computes the same statistic; see notes under PEARSON about documented precision differences in extreme cases.

### Array / spill behavior
Scalar result.

### Sources
- [MS CORREL](https://support.microsoft.com/en-us/office/correl-function-995dcef7-0c0a-4bed-a3fb-239d7b68ca92)

### Candidate harness cases
- Happy path: `=CORREL({3,2,4,5,6},{9,7,12,15,17})` ≈ `0.997054` (strong positive).
- Edge — mismatched lengths: `=CORREL({1,2,3},{1,2})` → `#N/A`.
- Edge — zero variance: `=CORREL({5,5,5},{1,2,3})` → `#DIV/0!`.

---

## COVAR

### Vendor baseline
Excel (legacy; Microsoft recommends COVARIANCE.P / COVARIANCE.S for improved accuracy).

### Signature
`COVAR(array1, array2)` — both required.

### Semantics
Population covariance: `(1/n) · Σ (x_i − x̄)(y_i − ȳ)`. Divisor is `n`.

### Edge cases & errors
- `#N/A` if arrays have unequal length.
- `#DIV/0!` if either array is empty.
- Text, logical, and empty cells ignored; zeros counted.

### A-variants rule
Not applicable.

### Legacy aliases
`COVAR ≡ COVARIANCE.P` (both divide by `n`). Microsoft notes COVAR may be removed in future versions.

### Array / spill behavior
Scalar.

### Sources
- [MS COVAR](https://support.microsoft.com/en-us/office/covar-function-50479552-2c03-4daf-bd71-a5ab88b2db03)

### Candidate harness cases
- Happy path: `=COVAR({3,2,4,5,6},{9,7,12,15,17})` = `5.2`.
- Edge — mismatched sizes: `=COVAR({1,2,3},{1,2})` → `#N/A`.

---

## COVARIANCE.P

### Vendor baseline
Excel.

### Signature
`COVARIANCE.P(array1, array2)` — both required.

### Semantics
Population covariance with divisor `n`: `(1/n) · Σ (x_i − x̄)(y_i − ȳ)`.

### Edge cases & errors
- `#N/A` if arrays differ in length.
- `#DIV/0!` if either array is empty.
- Text, logical, empty cells ignored; zeros counted.

### A-variants rule
Not applicable.

### Legacy aliases
Equivalent to COVAR.

### Array / spill behavior
Scalar.

### Sources
- [MS COVARIANCE.P](https://support.microsoft.com/en-us/office/covariance-p-function-6f0e1e6d-956d-4e4b-9943-cfef0bf9edfc)

### Candidate harness cases
- Happy path: `=COVARIANCE.P({3,2,4,5,6},{9,7,12,15,17})` = `5.2`.
- Edge — empty array: `=COVARIANCE.P({},{1,2,3})` → `#DIV/0!`.

---

## COVARIANCE.S

### Vendor baseline
Excel.

### Signature
`COVARIANCE.S(array1, array2)` — both required.

### Semantics
Sample covariance with divisor `n − 1`: `(1/(n−1)) · Σ (x_i − x̄)(y_i − ȳ)`. Unbiased estimator.

### Edge cases & errors
- `#N/A` if arrays differ in length.
- `#DIV/0!` if either array is empty **or contains only a single data point** (needs `n ≥ 2`).
- Text, logical, and empty cells ignored; zeros counted.

### A-variants rule
Not applicable.

### Legacy aliases
None. Differs from COVAR / COVARIANCE.P purely in the divisor.

### Array / spill behavior
Scalar.

### Sources
- [MS COVARIANCE.S](https://support.microsoft.com/en-us/office/covariance-s-function-0a539b74-7371-42aa-a18f-1f5320314977)

### Candidate harness cases
- Happy path: `=COVARIANCE.S({2,4,8},{5,11,12})` ≈ `9.666666667`.
- Edge — single pair: `=COVARIANCE.S({3},{9})` → `#DIV/0!`.

---

## FORECAST

### Vendor baseline
Excel. Since Excel 2016, **FORECAST is the legacy alias for FORECAST.LINEAR**; Microsoft indicates it may eventually be deprecated.

### Signature
`FORECAST(x, known_y's, known_x's)` — all required.

### Semantics
Linear-regression prediction `ŷ = a + b · x` where `a = INTERCEPT(known_y's, known_x's)` and `b = SLOPE(known_y's, known_x's)`.

### Edge cases & errors
- `#VALUE!` if `x` is non-numeric.
- `#N/A` if `known_y's` or `known_x's` is empty or the arrays differ in length.
- `#DIV/0!` if the variance of `known_x's` is zero (all identical x).

### A-variants rule
Not applicable.

### Legacy aliases
`FORECAST ≡ FORECAST.LINEAR`.

### Array / spill behavior
Scalar.

### Sources
- [MS FORECAST and FORECAST.LINEAR](https://support.microsoft.com/en-us/office/forecast-and-forecast-linear-functions-50ca49c9-7b40-4892-94e4-7ad38bbeda99)

### Candidate harness cases
- Happy path: `=FORECAST(30, {6,7,9,15,21}, {20,28,31,38,40})` ≈ `10.607253`.
- Edge — constant x: `=FORECAST(10, {1,2,3}, {5,5,5})` → `#DIV/0!`.

---

## FORECAST.LINEAR

### Vendor baseline
Excel (preferred modern name; introduced in Excel 2016).

### Signature
`FORECAST.LINEAR(x, known_y's, known_x's)` — all required.

### Semantics
Identical to FORECAST: OLS linear regression `ŷ = a + b · x`.

### Edge cases & errors
- `#VALUE!` if `x` is non-numeric.
- `#N/A` if arrays are empty or of different length.
- `#DIV/0!` if variance of `known_x's` is zero.

### A-variants rule
Not applicable.

### Legacy aliases
`FORECAST` is the legacy alias of this function.

### Array / spill behavior
Scalar. (Note: Microsoft's separate `TREND` function handles multi-x prediction as an array.)

### Sources
- [MS FORECAST and FORECAST.LINEAR](https://support.microsoft.com/en-us/office/forecast-and-forecast-linear-functions-50ca49c9-7b40-4892-94e4-7ad38bbeda99)

### Candidate harness cases
- Happy path: `=FORECAST.LINEAR(30, {6,7,9,15,21}, {20,28,31,38,40})` ≈ `10.607253`.
- Edge — non-numeric x: `=FORECAST.LINEAR("a", {1,2,3}, {1,2,3})` → `#VALUE!`.

---

## FORECAST.ETS

### Vendor baseline
Excel.

### Signature
`FORECAST.ETS(target_date, values, timeline, [seasonality], [data_completion], [aggregation])`

| Arg | Required | Notes |
|---|---|---|
| `target_date` | yes | Numeric or date; must lie strictly after the last timeline point |
| `values` | yes | Historical y values |
| `timeline` | yes | Numeric, equally-spaced; must not contain a zero step |
| `seasonality` | no | `0` = no seasonality (linear/ETS without seasonal component), `1` = auto-detect (**default**), `≥2` = specify integer period length (max `8760`). Docs constrain the seasonality value to ≤ `8760` — exceeding triggers `#NUM!`. |
| `data_completion` | no | `0` = treat missing points as zero, `1` = interpolate from neighbors (**default**). Up to 30% missing data supported. |
| `aggregation` | no | How to aggregate duplicate timestamps. Default `0` = AVERAGE. Codes: `0`=AVERAGE, `1`=SUM, `2`=COUNT, `3`=COUNTA, `4`=MIN, `5`=MAX, `6`=MEDIAN. |

### Semantics
Uses the AAA variant of the **Exponential Triple Smoothing (ETS)** / Holt-Winters algorithm (additive error, additive trend, additive seasonality) to extend the historical series.

### Edge cases & errors
- `#N/A` if `values` and `timeline` differ in length.
- `#NUM!` if a constant step can't be detected in `timeline`, if `seasonality` is out of `[0, 8760]`, or if `data_completion` / `aggregation` are outside their allowed sets.
- `#VALUE!` if `timeline` contains duplicate values **and** `aggregation` is set such that duplicates can't be reconciled; per MS, duplicates are otherwise collapsed using the aggregation rule.
- If the timeline has gaps but `data_completion = 1`, Excel interpolates missing points.

### A-variants rule
Not applicable.

### Legacy aliases
None.

### Array / spill behavior
Scalar.

### Sources
- [MS FORECAST.ETS](https://support.microsoft.com/en-us/office/forecast-ets-function-15389b8b-677e-4fbd-bd95-21d464333f41)
- [MS Forecasting functions reference](https://support.microsoft.com/en-us/office/forecasting-functions-reference-897a2fe9-6595-4680-a0b0-93e0308d5f6e)

### Candidate harness cases
- Happy path: `=FORECAST.ETS(A11, B1:B10, A1:A10)` where `A1:A10` is a monthly date series and `B1:B10` a seasonal sales series → a positive numeric forecast (exact value depends on AAA fit).
- Edge — non-constant timeline: timeline `{1,2,4,8}` → `#NUM!`.
- Edge — mismatched lengths: values of length 9, timeline of length 10 → `#N/A`.

---

## FORECAST.ETS.CONFINT

### Vendor baseline
Excel.

### Signature
`FORECAST.ETS.CONFINT(target_date, values, timeline, [confidence_level], [seasonality], [data_completion], [aggregation])`

- `confidence_level` is optional, must lie in `(0, 1)` (exclusive). **Default `0.95`** (95%).
- `[seasonality]`, `[data_completion]`, `[aggregation]` follow the same semantics and defaults as FORECAST.ETS.

### Semantics
Returns a **scalar positive radius** `c` such that the forecast interval is `FORECAST.ETS(target_date, …) ± c` with probability equal to `confidence_level`.

### Edge cases & errors
- `#NUM!` if `confidence_level ∉ (0, 1)` or if timeline has no constant step, or if seasonality / data_completion / aggregation are out of range.
- `#N/A` if `values` and `timeline` lengths differ.
- `#VALUE!` if timeline has duplicates that aggregation can't reconcile.

### A-variants rule
Not applicable.

### Legacy aliases
None.

### Array / spill behavior
Returns a single scalar (the interval half-width). To render upper/lower bounds the caller wraps in `forecast ± confint`.

### Sources
- [MS FORECAST.ETS.CONFINT](https://support.microsoft.com/en-us/office/forecast-ets-confint-function-6d4a7557-11fa-4678-9e6a-dbcc31a7c7df)

### Candidate harness cases
- Happy path: `=FORECAST.ETS.CONFINT(A11, B1:B10, A1:A10)` → a positive scalar half-width at 95%.
- Edge — bad confidence: `=FORECAST.ETS.CONFINT(A11, B1:B10, A1:A10, 0)` → `#NUM!` (and similarly for `1`).

---

## FORECAST.ETS.SEASONALITY

### Vendor baseline
Excel.

### Signature
`FORECAST.ETS.SEASONALITY(values, timeline, [data_completion], [aggregation])`

### Semantics
Returns the length (integer number of steps) of the **repetitive seasonal pattern** Excel auto-detects in the historical series. Returns `0` if no pattern is detected.

### Edge cases & errors
- `#NUM!` if a constant step can't be identified.
- `#VALUE!` if `timeline` contains duplicates (that aggregation can't reconcile).
- `#N/A` if `values` and `timeline` differ in length.

### A-variants rule
Not applicable.

### Legacy aliases
None.

### Array / spill behavior
Scalar integer.

### Sources
- [MS FORECAST.ETS.SEASONALITY](https://support.microsoft.com/en-us/office/forecast-ets-seasonality-function-32a27a3b-d22f-42ce-8c5d-ef3649269f3c)

### Candidate harness cases
- Happy path: monthly data with a clean 12-step annual cycle → returns `12`.
- Edge — noise only: random i.i.d. series → returns `0` (no detectable seasonality).

---

## FORECAST.ETS.STAT

### Vendor baseline
Excel.

### Signature
`FORECAST.ETS.STAT(values, timeline, statistic_type, [seasonality], [data_completion], [aggregation])`

`statistic_type` is a required integer in `1..8`:

| Code | Returned statistic | Description |
|---|---|---|
| 1 | **Alpha** | Level smoothing parameter — higher ⇒ more weight on recent observations |
| 2 | **Beta** | Trend smoothing parameter — higher ⇒ more weight on recent trend |
| 3 | **Gamma** | Seasonal smoothing parameter — higher ⇒ more weight on recent seasonal period |
| 4 | **MASE** | Mean Absolute Scaled Error — forecast-accuracy metric |
| 5 | **SMAPE** | Symmetric Mean Absolute Percentage Error |
| 6 | **MAE** | Mean Absolute Error |
| 7 | **RMSE** | Root Mean Squared Error |
| 8 | **Step size** | Step size detected in the historical timeline |

### Semantics
Returns a **scalar** diagnostic about the fitted ETS model rather than a forecast value.

### Edge cases & errors
- `#NUM!` if `statistic_type ∉ {1..8}`, or if seasonality/data_completion/aggregation out of range, or if timeline lacks a constant step.
- `#N/A` if `values` and `timeline` differ in length.
- `#VALUE!` on unreconcilable timeline duplicates.

### A-variants rule
Not applicable.

### Legacy aliases
None.

### Array / spill behavior
Scalar.

### Sources
- [MS FORECAST.ETS.STAT](https://support.microsoft.com/en-us/office/forecast-ets-stat-function-60f2ae14-d0cf-465e-9736-625ccaaa60b4)

### Candidate harness cases
- Happy path: `=FORECAST.ETS.STAT(B1:B24, A1:A24, 8)` on monthly dates with uniform 1-month step → returns `1` (or the month-step equivalent).
- Edge — bad statistic_type: `=FORECAST.ETS.STAT(B1:B24, A1:A24, 9)` → `#NUM!`.

---

## INTERCEPT

### Vendor baseline
Excel.

### Signature
`INTERCEPT(known_y's, known_x's)` — both required.

### Semantics
Returns the y-intercept `a` of the OLS regression line `y = a + b·x`, computed as `a = ȳ − b · x̄` where `b` is `SLOPE(known_y's, known_x's)`.

### Edge cases & errors
- `#N/A` if `known_y's` and `known_x's` have different counts, or either is empty.
- `#DIV/0!` on undetermined / collinear input (e.g. all x identical). Behavior differs from `LINEST`, which returns a best-effort fit for collinear data.
- Text, logical values, empty cells ignored; zeros counted.

### A-variants rule
Not applicable.

### Legacy aliases
None.

### Array / spill behavior
Scalar.

### Sources
- [MS INTERCEPT](https://support.microsoft.com/en-us/office/intercept-function-2a9b74e2-9d47-4772-b663-3bca70bf63ef)

### Candidate harness cases
- Happy path: `=INTERCEPT({2,3,9,1,8},{6,5,11,7,5})` ≈ `0.0484`.
- Edge — constant x: `=INTERCEPT({1,2,3},{5,5,5})` → `#DIV/0!`.

---

## PEARSON

### Vendor baseline
Excel.

### Signature
`PEARSON(array1, array2)` — both required (independent and dependent arrays respectively, though the coefficient is symmetric).

### Semantics
Returns the Pearson product-moment correlation coefficient `r`, the same statistic CORREL computes. Range `[-1, +1]`.

### Edge cases & errors
- `#N/A` if either array is empty or arrays are of different length.
- `#DIV/0!` when either sample has zero standard deviation.
- Text, logical, empty cells ignored; zeros counted.

### A-variants rule
Not applicable.

### Legacy aliases
**PEARSON and CORREL are mathematically equivalent.** Per historical MS notes, the two functions may yield slightly different values in extreme/ill-conditioned inputs because of different internal formulations (PEARSON uses the deviation form `Σ(x−x̄)(y−ȳ) / √(Σ(x−x̄)² · Σ(y−ȳ)²)`, which can suffer catastrophic cancellation, while CORREL's implementation is generally more numerically stable). In practice results should agree to many significant digits on normal data. Conformity tests should not assume bit-identical results between the two on pathological inputs.

### Array / spill behavior
Scalar.

### Sources
- [MS PEARSON](https://support.microsoft.com/en-us/office/pearson-function-0c3e30fc-e5af-49c4-808a-3ef66e034c18)
- [MS CORREL](https://support.microsoft.com/en-us/office/correl-function-995dcef7-0c0a-4bed-a3fb-239d7b68ca92)

### Candidate harness cases
- Happy path: `=PEARSON({9,7,5,3,1},{10,6,1,5,3})` ≈ `0.699379`.
- Edge — length mismatch: `=PEARSON({1,2,3},{1,2})` → `#N/A`.

---

## RSQ

### Vendor baseline
Excel.

### Signature
`RSQ(known_y's, known_x's)` — both required.

### Semantics
Returns the coefficient of determination `r²` — the square of the Pearson correlation coefficient — representing the proportion of variance in y explained by x under OLS.

### Edge cases & errors
- `#N/A` if arrays are empty or of different length.
- `#DIV/0!` if either array contains only a single data point, or if variance of x or y is zero.
- Error values in either array propagate as errors.

### A-variants rule
Not applicable.

### Legacy aliases
None.

### Array / spill behavior
Scalar.

### Sources
- [MS RSQ](https://support.microsoft.com/en-us/office/rsq-function-d7161715-250d-4a01-b80d-a8364f2be08f)

### Candidate harness cases
- Happy path: `=RSQ({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})` ≈ `0.05795`.
- Edge — single point: `=RSQ({2},{3})` → `#DIV/0!`.

---

## SLOPE

### Vendor baseline
Excel.

### Signature
`SLOPE(known_y's, known_x's)` — both required.

### Semantics
Returns the OLS slope `b = Σ(x−x̄)(y−ȳ) / Σ(x−x̄)²`.

### Edge cases & errors
- `#N/A` if arrays are empty or of different length.
- `#DIV/0!` on undetermined / collinear data (e.g. all x equal). Differs from LINEST, which attempts a best-fit answer.
- Text, logical, empty cells ignored; zeros counted.

### A-variants rule
Not applicable.

### Legacy aliases
None.

### Array / spill behavior
Scalar.

### Sources
- [MS SLOPE](https://support.microsoft.com/en-us/office/slope-function-11fb8f97-3117-4813-98aa-61d7e01276b9)

### Candidate harness cases
- Happy path: `=SLOPE({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})` ≈ `0.305556`.
- Edge — constant x: `=SLOPE({1,2,3},{7,7,7})` → `#DIV/0!`.

---

## STEYX

### Vendor baseline
Excel.

### Signature
`STEYX(known_y's, known_x's)` — both required.

### Semantics
Returns the **standard error of the y-estimate** for each x in the regression: `sqrt( (Σ(y−ŷ)²) / (n−2) )` — i.e. root-mean-square residual adjusted for 2 degrees of freedom consumed by slope and intercept.

### Edge cases & errors
- `#N/A` if `known_y's` and `known_x's` differ in length.
- `#DIV/0!` if either array is empty or contains **fewer than three** data points (needs `n ≥ 3` due to `n−2` divisor).
- Untranslatable text / error values propagate. Text, logical, empty cells ignored; zeros counted.

### A-variants rule
Not applicable.

### Legacy aliases
None.

### Array / spill behavior
Scalar.

### Sources
- [MS STEYX](https://support.microsoft.com/en-us/office/steyx-function-6ce74b2c-449d-4a6e-b9ac-f9cef5ba48ab)

### Candidate harness cases
- Happy path: `=STEYX({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})` ≈ `3.305719`.
- Edge — n=2: `=STEYX({1,2},{3,4})` → `#DIV/0!`.

---

## PERMUT

### Vendor baseline
Excel.

### Signature
`PERMUT(number, number_chosen)` — both required. Both arguments are truncated to integers.

### Semantics
Returns the count of permutations **without repetition**: `n! / (n − k)!` where `n = number`, `k = number_chosen`.

### Edge cases & errors
- `#VALUE!` if either argument is non-numeric.
- `#NUM!` if `number ≤ 0`, `number_chosen < 0`, or `number_chosen > number`.
- Arguments are truncated to integers (e.g. `PERMUT(5.9, 2)` ⇒ `PERMUT(5, 2)`).

### A-variants rule
Not applicable.

### Legacy aliases
None.

### Array / spill behavior
Scalar integer.

### Sources
- [MS PERMUT](https://support.microsoft.com/en-us/office/permut-function-3bd1cb9a-2880-41ab-a197-f246a7a602d3)

### Candidate harness cases
- Happy path: `=PERMUT(100, 3)` = `970200`.
- Happy path: `=PERMUT(3, 2)` = `6`.
- Edge — k > n: `=PERMUT(3, 5)` → `#NUM!`.

---

## PERMUTATIONA

### Vendor baseline
Excel.

### Signature
`PERMUTATIONA(number, number_chosen)` — both required; truncated to integers.

### Semantics
Returns the count of permutations **with repetition allowed**: `n^k`.

### Edge cases & errors
- `#VALUE!` if arguments are non-numeric.
- `#NUM!` for invalid combinations (e.g. `number = 0` with `number_chosen > 0`; negatives).
- Arguments are truncated to integers.

### A-variants rule
Not applicable.

### Legacy aliases
None. Distinct from PERMUT (PERMUT excludes repetition, PERMUTATIONA allows it).

### Array / spill behavior
Scalar integer.

### Sources
- [MS PERMUTATIONA](https://support.microsoft.com/en-us/office/permutationa-function-6c7d7fdc-d657-44e6-aa19-2857b25cae4e)

### Candidate harness cases
- Happy path: `=PERMUTATIONA(3, 2)` = `9`.
- Happy path: `=PERMUTATIONA(2, 10)` = `1024`.
- Edge — number=0, chosen=2: `=PERMUTATIONA(0, 2)` → `#NUM!`.

---

## VAR

### Vendor baseline
Excel (legacy; Microsoft recommends VAR.S).

### Signature
`VAR(number1, [number2], …)` — up to 255 args; `number1` required.

### Semantics
Sample variance with divisor `n − 1`:
`Σ (x_i − x̄)² / (n − 1)`.

### Edge cases & errors
- Empty cells, logical values, and text **in array/reference arguments are ignored**.
- Direct logical/text arguments typed inline are not — text that can't be coerced to a number causes an error.
- `#DIV/0!` if fewer than 2 numeric values are provided.

### A-variants rule
Non-A family: ignores TRUE/FALSE/text in ranges. VARA is its A-variant.

### Legacy aliases
`VAR ≡ VAR.S`.

### Array / spill behavior
Scalar.

### Sources
- [MS VAR](https://support.microsoft.com/en-us/office/var-function-1f2b7ab2-954d-4e17-ba2c-9e58b15a7da2)

### Candidate harness cases
- Happy path: `=VAR(1345,1301,1368,1322,1310,1370,1318,1350,1303,1299)` ≈ `754.2667`.
- Edge — single point: `=VAR(5)` → `#DIV/0!`.

---

## VAR.P

### Vendor baseline
Excel.

### Signature
`VAR.P(number1, [number2], …)` — up to 254 optional args; `number1` required.

### Semantics
Population variance with divisor `n`:
`Σ (x_i − x̄)² / n`.

### Edge cases & errors
- Empty cells, logical values, text, and error values in arrays/references are ignored.
- Error values or untranslatable text in direct arguments raise errors.
- `#DIV/0!` if no numeric values are supplied.

### A-variants rule
Non-A family. VARPA is its A-variant.

### Legacy aliases
`VAR.P ≡ VARP`.

### Array / spill behavior
Scalar.

### Sources
- [MS VAR.P](https://support.microsoft.com/en-us/office/var-p-function-73d1285c-108c-4843-ba5d-a51f90656f3a)

### Candidate harness cases
- Happy path: `=VAR.P(1345,1301,1368,1322,1310,1370,1318,1350,1303,1299)` ≈ `678.84`.
- Edge — empty: `=VAR.P()` → `#VALUE!` / `#DIV/0!` depending on parse path.

---

## VAR.S

### Vendor baseline
Excel.

### Signature
`VAR.S(number1, [number2], …)` — up to 254 optional args; `number1` required.

### Semantics
Sample variance with divisor `n − 1` (Bessel's correction). Identical formula to VAR.

### Edge cases & errors
- Empty cells, logical values, text in ranges are ignored; inline text that can't be coerced raises errors.
- `#DIV/0!` if fewer than 2 numeric values.

### A-variants rule
Non-A family. STDEVA is the A-variant for standard deviation; for variance the A-variant is VARA.

### Legacy aliases
`VAR.S ≡ VAR`.

### Array / spill behavior
Scalar.

### Sources
- [MS VAR.S](https://support.microsoft.com/en-us/office/var-s-function-913633de-136b-449d-813e-65a00b2b990b)

### Candidate harness cases
- Happy path: `=VAR.S(1345,1301,1368,1322,1310,1370,1318,1350,1303,1299)` ≈ `754.2667`.
- Edge — text in inline args: `=VAR.S(1, 2, "abc")` → `#VALUE!`.

---

## VARA

### Vendor baseline
Excel.

### Signature
`VARA(value1, [value2], …)` — up to 255 args; `value1` required.

### Semantics
**Sample** variance with divisor `n − 1`, same as VAR.S, **but** with extended coercion rules for non-numeric values (see A-variants rule below).

### Edge cases & errors
- Error values or untranslatable text in direct arguments cause errors.
- `#DIV/0!` if fewer than 2 effective values.

### A-variants rule
- Logical `TRUE` evaluates as `1`; `FALSE` evaluates as `0`.
- Text values evaluate as `0`.
- These substitutions apply whether the value is a direct arg or inside a referenced range.
- Empty cells remain ignored.

### Legacy aliases
None (no legacy equivalent). The non-A counterpart is VAR / VAR.S.

### Array / spill behavior
Scalar.

### Sources
- [MS VARA](https://support.microsoft.com/en-us/office/vara-function-3de77469-fa3a-47b4-85fd-81758a1e1d07)

### Candidate harness cases
- Happy path: `=VARA(1, 2, TRUE, FALSE)` with values {1, 2, 1, 0}, `n=4`, mean `1` ⇒ `(0+1+0+1)/(4−1) = 0.6666…`.
- Edge — text in range: range contents `{5, "hi", 3}` treated as `{5, 0, 3}`.

---

## VARP

### Vendor baseline
Excel (legacy; Microsoft recommends VAR.P).

### Signature
`VARP(number1, [number2], …)` — up to 255 args; `number1` required.

### Semantics
Population variance with divisor `n`. Identical formula to VAR.P.

### Edge cases & errors
Same as VAR.P: empties / logical / text in ranges ignored; `#DIV/0!` if no numeric values supplied; error values propagate.

### A-variants rule
Non-A. VARPA is its A-variant.

### Legacy aliases
`VARP ≡ VAR.P`.

### Array / spill behavior
Scalar.

### Sources
- [MS VARP](https://support.microsoft.com/en-us/office/varp-function-26a541c4-ecee-464d-a731-bd4c575b1a6b)

### Candidate harness cases
- Happy path: `=VARP(1345,1301,1368,1322,1310,1370,1318,1350,1303,1299)` ≈ `678.84`.
- Parity: `=VARP(A)` should equal `=VAR.P(A)` for the same range.

---

## VARPA

### Vendor baseline
Excel.

### Signature
`VARPA(value1, [value2], …)` — up to 255 args; `value1` required.

### Semantics
**Population** variance with divisor `n`, same formula as VAR.P, but with A-variant coercion.

### Edge cases & errors
- Error values or untranslatable inline text cause errors.
- `#DIV/0!` only when no values at all (after coercion, TRUE/FALSE/text count, so in practice rare).

### A-variants rule
- `TRUE` = 1, `FALSE` = 0, text = 0.
- Rules apply in ranges as well as direct arguments.
- Empty cells ignored.

### Legacy aliases
None. Non-A counterpart: VARP / VAR.P.

### Array / spill behavior
Scalar.

### Sources
- [MS VARPA](https://support.microsoft.com/en-us/office/varpa-function-59a62635-4e89-4fad-88ac-ce4dc0513b96)

### Candidate harness cases
- Happy path: `=VARPA(1, 2, TRUE, FALSE)` with values {1, 2, 1, 0}, `n=4`, mean `1` ⇒ `(0+1+0+1)/4 = 0.5`.
- Edge — comparing with VARP on same range with text: e.g. range `{5, "x", 3}` → VARPA treats as `{5, 0, 3}`, VARP treats as `{5, 3}`; different results.

---

## STDEV

### Vendor baseline
Excel (legacy; Microsoft recommends STDEV.S).

### Signature
`STDEV(number1, [number2], …)` — up to 255 args; `number1` required.

### Semantics
Sample standard deviation: `sqrt( Σ(x−x̄)² / (n−1) )`.

### Edge cases & errors
Same as VAR: empties / logical / text in ranges ignored; `#DIV/0!` if fewer than 2 values; error values propagate.

### A-variants rule
Non-A. STDEVA is its A-variant.

### Legacy aliases
`STDEV ≡ STDEV.S`.

### Array / spill behavior
Scalar.

### Sources
- [MS STDEV](https://support.microsoft.com/en-us/office/stdev-function-51fecaaa-231e-4bbb-9230-33650a72c9b0)

### Candidate harness cases
- Happy path: `=STDEV(1345,1301,1368,1322,1310,1370,1318,1350,1303,1299)` ≈ `27.46391572`.
- Edge — single value: `=STDEV(42)` → `#DIV/0!`.

---

## STDEV.P

### Vendor baseline
Excel.

### Signature
`STDEV.P(number1, [number2], …)` — up to 254 optional args; `number1` required.

### Semantics
Population standard deviation: `sqrt( Σ(x−x̄)² / n )`.

### Edge cases & errors
Same treatment as VAR.P; `#DIV/0!` on empty effective input; error values propagate.

### A-variants rule
Non-A. STDEVPA is its A-variant.

### Legacy aliases
`STDEV.P ≡ STDEVP`.

### Array / spill behavior
Scalar.

### Sources
- [MS STDEV.P](https://support.microsoft.com/en-us/office/stdev-p-function-6e917c05-31a0-496f-ade7-4f4e7462f285)

### Candidate harness cases
- Happy path: `=STDEV.P(1345,1301,1368,1322,1310,1370,1318,1350,1303,1299)` ≈ `26.05456`.
- Parity: `=STDEV.P(A) = SQRT(VAR.P(A))`.

---

## STDEV.S

### Vendor baseline
Excel.

### Signature
`STDEV.S(number1, [number2], …)` — up to 254 optional args; `number1` required.

### Semantics
Sample standard deviation with `n − 1` in the denominator (Bessel's correction). Identical to STDEV.

### Edge cases & errors
Empty/logical/text in ranges ignored; inline bad text raises errors; `#DIV/0!` if fewer than 2 numeric values.

### A-variants rule
Non-A. STDEVA is the A-variant.

### Legacy aliases
`STDEV.S ≡ STDEV`.

### Array / spill behavior
Scalar.

### Sources
- [MS STDEV.S](https://support.microsoft.com/en-us/office/stdev-s-function-7d69cf97-0c1f-4acf-be27-f3e83904cc23)

### Candidate harness cases
- Happy path: `=STDEV.S(1345,1301,1368,1322,1310,1370,1318,1350,1303,1299)` ≈ `27.46391572`.
- Parity: `=STDEV.S(A) = SQRT(VAR.S(A))`.

---

## STDEVA

### Vendor baseline
Excel.

### Signature
`STDEVA(value1, [value2], …)` — up to 255 args; `value1` required.

### Semantics
**Sample** standard deviation (`n − 1` divisor), with A-variant coercion.

### Edge cases & errors
Error values / untranslatable inline text raise errors; `#DIV/0!` if fewer than 2 effective values.

### A-variants rule
- `TRUE` = 1, `FALSE` = 0, text = 0.
- Applies in both direct args and referenced ranges.
- Empty cells ignored.

### Legacy aliases
None. Non-A counterpart: STDEV / STDEV.S.

### Array / spill behavior
Scalar.

### Sources
- [MS STDEVA](https://support.microsoft.com/en-us/office/stdeva-function-5ff38888-7ea5-48de-9a6d-11ed73b29e9d)

### Candidate harness cases
- Happy path: `=STDEVA(1, 2, TRUE, FALSE)` ⇒ `sqrt(0.6666…)` ≈ `0.8165`.
- Edge — text in range `{5, "x", 3}` treated as `{5, 0, 3}` → nonzero stdev (≠ STDEV on same range which treats as `{5, 3}`).

---

## STDEVP

### Vendor baseline
Excel (legacy; Microsoft recommends STDEV.P).

### Signature
`STDEVP(number1, [number2], …)` — up to 255 args; `number1` required.

### Semantics
Population standard deviation: `sqrt( Σ(x−x̄)² / n )`. Same formula as STDEV.P.

### Edge cases & errors
Empty/logical/text in ranges ignored; inline bad text raises errors.

### A-variants rule
Non-A. STDEVPA is its A-variant.

### Legacy aliases
`STDEVP ≡ STDEV.P`.

### Array / spill behavior
Scalar.

### Sources
- [MS STDEVP](https://support.microsoft.com/en-us/office/stdevp-function-1f7c1c88-1bec-4422-8242-e9f7dc8bb195)

### Candidate harness cases
- Happy path: `=STDEVP(1345,1301,1368,1322,1310,1370,1318,1350,1303,1299)` ≈ `26.05456`.
- Parity: `=STDEVP(A) = STDEV.P(A)`.

---

## STDEVPA

### Vendor baseline
Excel.

### Signature
`STDEVPA(value1, [value2], …)` — up to 255 args; `value1` required.

### Semantics
**Population** standard deviation (`n` divisor) with A-variant coercion.

### Edge cases & errors
Error values / untranslatable inline text cause errors. With A-variant coercion, TRUE/FALSE/text all count, so `#DIV/0!` is rare.

### A-variants rule
- `TRUE` = 1, `FALSE` = 0, text = 0, in both ranges and direct args.
- Empty cells ignored.

### Legacy aliases
None. Non-A counterpart: STDEVP / STDEV.P.

### Array / spill behavior
Scalar.

### Sources
- [MS STDEVPA](https://support.microsoft.com/en-us/office/stdevpa-function-5578d4d6-455a-4308-ba14-b8933de8c74b)

### Candidate harness cases
- Happy path: `=STDEVPA(1, 2, TRUE, FALSE)` ⇒ `sqrt(0.5)` ≈ `0.7071`.
- Edge — comparing against STDEVP with text in range `{5, "x", 3}`: STDEVPA treats as `{5, 0, 3}`, STDEVP treats as `{5, 3}` — different results.

---

## Cross-cutting notes

1. **Divisor parity (population vs sample).** The full family maps cleanly:
   - Population (`n`): VAR.P, VARP, VARPA, STDEV.P, STDEVP, STDEVPA, COVARIANCE.P, COVAR.
   - Sample (`n − 1`): VAR.S, VAR, VARA, STDEV.S, STDEV, STDEVA, COVARIANCE.S.
   - Regression residual SE with `n − 2`: STEYX.
   A conformity harness should verify both `(n)` and `(n−1)` paths on identical inputs and assert the algebraic relationship `VAR.P(A) * n = VAR.S(A) * (n−1)`.

2. **Legacy alias map.** `VAR ↔ VAR.S`, `VARP ↔ VAR.P`, `STDEV ↔ STDEV.S`, `STDEVP ↔ STDEV.P`, `COVAR ↔ COVARIANCE.P`, `FORECAST ↔ FORECAST.LINEAR`. The harness should assert numeric equality between each legacy name and its modern counterpart on non-pathological inputs.

3. **A-variant coercion rule.** For VARA, VARPA, STDEVA, STDEVPA: `TRUE → 1`, `FALSE → 0`, text → `0`. Coercion applies in both inline arguments **and** referenced ranges, unlike the non-A family which ignores logical/text values within ranges. This is the single highest-risk conformity fault for this batch.

4. **PEARSON vs CORREL precision.** Mathematically equivalent, but historically Excel's PEARSON formulation is more susceptible to catastrophic cancellation on ill-conditioned data. Harness tests should allow a small epsilon (≈ 1e-10) when comparing the two, and should not demand bit-identical outputs from the engine on extreme inputs.

5. **FORECAST.ETS family parameter conventions.** `seasonality`: `0` = none, `1` = auto (default), `≥2` = explicit period (max 8760). `data_completion`: `0` = zero-fill, `1` = interpolate (default). `aggregation` uses integer codes `0..6` (`0`=AVERAGE default, `1`=SUM, `2`=COUNT, `3`=COUNTA, `4`=MIN, `5`=MAX, `6`=MEDIAN). These four ETS functions (FORECAST.ETS, FORECAST.ETS.CONFINT, FORECAST.ETS.SEASONALITY, FORECAST.ETS.STAT) all share the timeline/data-completion/aggregation conventions but differ in their additional arguments: CONFINT adds `confidence_level ∈ (0,1)`, default `0.95`; STAT adds `statistic_type ∈ {1..8}`.

6. **FORECAST.ETS.STAT statistic codes.**
   `1`=alpha, `2`=beta, `3`=gamma, `4`=MASE, `5`=SMAPE, `6`=MAE, `7`=RMSE, `8`=step size.
   The official MS doc lists all eight in order but does not literally print the numeric codes next to each name; the `1..8` → metric mapping above is the de-facto convention reflected in Microsoft's VBA reference, Exceljet, and SumProduct's A-to-Z reference. Conformity tests should guard each code with an independent fixture rather than assuming the order.

7. **PERMUT vs PERMUTATIONA.** `PERMUT(n, k) = n! / (n − k)!` (no repetition, requires `k ≤ n`). `PERMUTATIONA(n, k) = n^k` (repetition allowed, `k > n` is fine). Error contracts differ: PERMUT returns `#NUM!` on `k > n`, while PERMUTATIONA returns a valid value for the same input.

8. **Underdocumented areas.** The official MS pages for FORECAST.ETS.STAT do not print the numeric `statistic_type` codes next to their names — only the `1..8` range is stated. The mapping used here is assembled from Microsoft's VBA `WorksheetFunction.Forecast_ETS_STAT` reference (learn.microsoft.com) and corroborated by Exceljet and SumProduct. The FORECAST.ETS duplicate-timestamp + aggregation interaction is also lightly documented: Excel's behavior is to collapse duplicates via the aggregation code when possible and to return `#VALUE!` only when reconciliation fails — the precise boundary is not spelled out. When these are implemented, test fixtures should pin behavior against a live Excel build rather than relying solely on the published docs.
