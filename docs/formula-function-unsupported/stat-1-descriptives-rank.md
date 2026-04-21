# STAT-1 — Statistical: Descriptives, Rank, Percentile/Quartile (Unsupported)

Historical note: most of this batch is now superseded by implemented-function audit docs. Current implementation evidence lives in [batch-12-statistics-core.md](../formula-function-conformity-audit/batch-12-statistics-core.md), [batch-15-statistics-descriptive.md](../formula-function-conformity-audit/batch-15-statistics-descriptive.md), [batch-16-statistics-percentiles.md](../formula-function-conformity-audit/batch-16-statistics-percentiles.md), and [batch-33-statistics-easy.md](../formula-function-conformity-audit/batch-33-statistics-easy.md) for `MODE.MULT`. The remaining open tail from this research batch is mainly the Google-only `AVERAGE.WEIGHTED` / `MARGINOFERROR` pair. This file is preserved as archived vendor-contract research from the pre-implementation snapshot.

Two Google-only functions are included — `AVERAGE.WEIGHTED` and `MARGINOFERROR` — and are labeled `Google baseline`. All other functions in this batch have Microsoft Excel as primary source. Cross-cutting notes up-front:

- **Deprecation pairs.** `MODE` has been superseded by `MODE.SNGL` / `MODE.MULT`; `PERCENTILE` by `PERCENTILE.INC` / `PERCENTILE.EXC`; `QUARTILE` by `QUARTILE.INC` / `QUARTILE.EXC`; `PERCENTRANK` by `PERCENTRANK.INC` / `PERCENTRANK.EXC`; `RANK` by `RANK.EQ` / `RANK.AVG`. The legacy names remain for back-compat but Microsoft warns they "may not be available in future versions of Excel." `PERCENTILE` / `PERCENTRANK` / `QUARTILE` map to the `.INC` semantics; `RANK` maps to `RANK.EQ` semantics.
- **`.INC` vs `.EXC` convention.** `.INC` treats the sample as a closed interval `[0, 1]` — `k=0` returns the min, `k=1` returns the max, and interpolation uses divisor `n − 1`. `.EXC` treats it as the open interval `(0, 1)` — `k` must satisfy `0 < k < 1`, boundary `k` values raise `#NUM!`, and interpolation uses divisor `n + 1`. Equivalent convention for `PERCENTRANK` and `QUARTILE` (`.EXC` only accepts `quart` in `{1, 2, 3}`).
- **"A" variants vs plain.** `AVERAGEA`, `MAXA`, and `MINA` coerce `TRUE → 1`, `FALSE → 0`, and any text value (including empty string) in a reference or array argument to `0`. Plain `AVERAGE` / `MAX` / `MIN` ignore those values in references. For all three "A" functions, text or logicals typed **directly** into the argument list are always counted.
- **RANK family.** All three (`RANK`, `RANK.EQ`, `RANK.AVG`) accept an optional `[order]` flag: `0` or omitted ranks descending (largest gets rank 1); any nonzero value ranks ascending (smallest gets rank 1). `RANK` and `RANK.EQ` assign tied values the top rank of the tied group and skip the next rank(s); `RANK.AVG` returns the arithmetic mean of the tied ranks.
- **`MAXIFS` / `MINIFS` criteria.** Available in Excel 2019+/365 only. Criteria accept numbers, expressions (e.g. `">100"`), text (with `?` / `*` wildcards and `~` escape), and cell references. All `criteria_rangeN` arguments must match the dimensions of `max_range` / `min_range` exactly, otherwise `#VALUE!`. If no cells match, they return `0`, not `#DIV/0!`.
- **`LARGE` / `SMALL` `k`.** 1-based; non-integer `k` is truncated. `k ≤ 0`, `k > n`, or an empty array → `#NUM!`.

## Summary

| Function | Vendor Baseline | One-line Summary | Primary Source |
| --- | --- | --- | --- |
| AVEDEV | Excel | Mean of absolute deviations from the mean. | [AVEDEV](https://support.microsoft.com/en-us/office/avedev-function-58fe8d65-2a84-4dc7-8052-f3f87b5c6639) |
| AVERAGE.WEIGHTED | Google baseline | Weighted arithmetic mean over alternating values / weights. | [AVERAGE.WEIGHTED](https://support.google.com/docs/answer/9084098) |
| AVERAGEA | Excel | AVERAGE that counts TRUE=1, FALSE=0, text=0 in references. | [AVERAGEA](https://support.microsoft.com/en-us/office/averagea-function-f5f84098-d453-4f4c-bbba-3d2c66356091) |
| DEVSQ | Excel | Sum of squared deviations from the sample mean. | [DEVSQ](https://support.microsoft.com/en-us/office/devsq-function-8b739616-8376-4df5-8bd0-cfe0a6caf444) |
| GEOMEAN | Excel | Geometric mean of positive values; `#NUM!` if any `≤ 0`. | [GEOMEAN](https://support.microsoft.com/en-us/office/geomean-function-db1ac48d-25a5-40a0-ab83-0b38980e40d5) |
| HARMEAN | Excel | Harmonic mean of positive values; `#NUM!` if any `≤ 0`. | [HARMEAN](https://support.microsoft.com/en-us/office/harmean-function-5efd9184-fab5-42f9-b1d3-57883a1d3bc6) |
| KURT | Excel | Sample excess kurtosis; `#DIV/0!` if `n < 4` or `s = 0`. | [KURT](https://support.microsoft.com/en-us/office/kurt-function-bc3a265c-5da4-4dcb-b7fd-c237789095ab) |
| LARGE | Excel | k-th largest value; `#NUM!` if `k ≤ 0` or `k > n`. | [LARGE](https://support.microsoft.com/en-us/office/large-function-3af0af19-1190-42bb-bb8b-01672ec00a64) |
| SMALL | Excel | k-th smallest value; `#NUM!` if `k ≤ 0` or `k > n`. | [SMALL](https://support.microsoft.com/en-us/office/small-function-17da8222-7c82-42b2-961b-14c45384df07) |
| MAXA | Excel | MAX that counts logicals/text in references (TRUE=1, FALSE/text=0). | [MAXA](https://support.microsoft.com/en-us/office/maxa-function-814bda1e-3840-4bff-9365-2f59ac2ee62d) |
| MAXIFS | Excel 2019+/365 | Max over cells meeting one or more criteria (AND). | [MAXIFS](https://support.microsoft.com/en-us/office/maxifs-function-dfd611e6-da2c-488a-919b-9b6376b28883) |
| MEDIAN | Excel | Middle value (or mean of two middles) of numeric data. | [MEDIAN](https://support.microsoft.com/en-us/office/median-function-d0916313-4753-414c-8537-ce85bdd967d2) |
| MINA | Excel | MIN that counts logicals/text in references (TRUE=1, FALSE/text=0). | [MINA](https://support.microsoft.com/en-us/office/mina-function-245a6f46-7ca5-4dc7-ab49-805341bc31d3) |
| MINIFS | Excel 2019+/365 | Min over cells meeting one or more criteria (AND). | [MINIFS](https://support.microsoft.com/en-us/office/minifs-function-6ca1ddaa-079b-4e74-80cc-72eef32e6599) |
| MODE | Excel (legacy) | Most frequent value; `#N/A` if no duplicates. Deprecated. | [MODE](https://support.microsoft.com/en-us/office/mode-function-e45192ce-9122-4980-82ed-4bdc34973120) |
| MODE.MULT | Excel | Vertical array of all modes; `#N/A` if no duplicates. | [MODE.MULT](https://support.microsoft.com/en-us/office/mode-mult-function-50fd9464-b2ba-4191-b57a-39446689ae8c) |
| MODE.SNGL | Excel | Lowest-index most-frequent value; `#N/A` if no duplicates. | [MODE.SNGL](https://support.microsoft.com/en-us/office/mode-sngl-function-f1267c16-66c6-4386-959f-8fba5f8bb7f8) |
| PERCENTILE | Excel (legacy) | Inclusive k-th percentile (alias of `.INC`). Deprecated. | [PERCENTILE](https://support.microsoft.com/en-us/office/percentile-function-91b43a53-543c-4708-93de-d626debdddca) |
| PERCENTILE.EXC | Excel | k-th percentile, open interval `(0,1)`; interp over `n+1`. | [PERCENTILE.EXC](https://support.microsoft.com/en-us/office/percentile-exc-function-bbaa7204-e9e1-4010-85bf-c31dc5dce4ba) |
| PERCENTILE.INC | Excel | k-th percentile, closed interval `[0,1]`; interp over `n−1`. | [PERCENTILE.INC](https://support.microsoft.com/en-us/office/percentile-inc-function-680f9539-45eb-410b-9a5e-c1355e5fe2ed) |
| PERCENTRANK | Excel (legacy) | Inclusive percent rank (alias of `.INC`). Deprecated. | [PERCENTRANK](https://support.microsoft.com/en-us/office/percentrank-function-f1b5836c-9619-4847-9fc9-080ec9024442) |
| PERCENTRANK.EXC | Excel | Rank as percent in open `(0,1)`; default `3` significance. | [PERCENTRANK.EXC](https://support.microsoft.com/en-au/office/percentrank-exc-function-d8afee96-b7e2-4a2f-8c01-8fcdedaa6314) |
| PERCENTRANK.INC | Excel | Rank as percent in closed `[0,1]`; default `3` significance. | [PERCENTRANK.INC](https://support.microsoft.com/en-us/office/percentrank-inc-function-149592c9-00c0-49ba-86c1-c1f45b80463a) |
| QUARTILE | Excel (legacy) | Quartile `0..4`; alias of `.INC`. Deprecated. | [QUARTILE](https://support.microsoft.com/en-us/office/quartile-function-93cf8f62-60cd-4fdb-8a92-8451041e1a2a) |
| QUARTILE.EXC | Excel | Quartile `1..3` only; exclusive interpolation. | [QUARTILE.EXC](https://support.microsoft.com/en-us/office/quartile-exc-function-5a355b7a-840b-4a01-b0f1-f538c2864cad) |
| QUARTILE.INC | Excel | Quartile `0..4`; inclusive interpolation. | [QUARTILE.INC](https://support.microsoft.com/en-us/office/quartile-inc-function-1bbacc80-5075-42f1-aed6-47d735c4819d) |
| RANK | Excel (legacy) | Rank by descending/ascending order; alias of `RANK.EQ`. | [RANK](https://support.microsoft.com/en-us/office/rank-function-6a2fc49d-1831-4a03-9d8c-c279cf99f723) |
| RANK.AVG | Excel | Rank; tied values share the mean of their ranks. | [RANK.AVG](https://support.microsoft.com/en-us/office/rank-avg-function-bd406a6f-eb38-4d73-aa8e-6d1c3c72e83a) |
| RANK.EQ | Excel | Rank; tied values share the top rank (ranks are skipped). | [RANK.EQ](https://support.microsoft.com/en-us/office/rank-eq-function-284858ce-8ef6-450e-b662-26245be04a40) |
| SKEW | Excel | Sample skewness; `#DIV/0!` if `n < 3` or `s = 0`. | [SKEW](https://support.microsoft.com/en-us/office/skew-function-bdf49d86-b1ef-4804-a046-28eaea69c9fa) |
| SKEW.P | Excel | Population skewness; `#DIV/0!` if `s = 0`. | [SKEW.P](https://support.microsoft.com/en-us/office/skew-p-function-76530a5c-99b9-48a1-8392-26632d542fcb) |
| STANDARDIZE | Excel | `(x − mean) / standard_dev`; `#NUM!` if `standard_dev ≤ 0`. | [STANDARDIZE](https://support.microsoft.com/en-us/office/standardize-function-81d66554-2d54-40ec-ba83-6437108ee775) |
| TRIMMEAN | Excel | Mean excluding `percent` from both tails (trimmed to even count). | [TRIMMEAN](https://support.microsoft.com/en-us/office/trimmean-function-d90c9878-a119-4746-88fa-63d988f511d3) |
| MARGINOFERROR | Google baseline | Margin of error via `CONFIDENCE.T` on a sample. | [MARGINOFERROR](https://support.google.com/docs/answer/12487850) |

---

## AVEDEV

### Vendor baseline
Excel.

### Signature
`AVEDEV(number1, [number2], ...)` — `number1` required; up to 254 additional numeric values, arrays, or references.

### Semantics
"Returns the average of the absolute deviations of data points from their mean" — `AVEDEV = (1/n) · Σ |xᵢ − x̄|`. Direct logicals and text-as-number arguments are counted; in arrays/references, text, logicals, and empty cells are ignored while zero-valued cells are included.

### Edge cases & errors
- Empty range with no numeric values → the MS docs do not explicitly specify, but behavior matches AVERAGE-style aggregates returning `#DIV/0!`.
- Error values or text that cannot be coerced to a number in direct arguments propagate the error.

### Array / spill behavior
Scalar result.

### Sources
- [AVEDEV function — Microsoft Support](https://support.microsoft.com/en-us/office/avedev-function-58fe8d65-2a84-4dc7-8052-f3f87b5c6639)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=AVEDEV(4, 5, 6, 7, 5, 4, 3)` | `~1.02040816` |
| `=AVEDEV(A1:A3)` where `A1:A3 = {"x", TRUE, 5}` | `0` (text/logical in refs ignored; only one numeric) |
| `=AVEDEV()` / `=AVEDEV(A1:A2)` with no numerics | `#DIV/0!` |

---

## AVERAGE.WEIGHTED

### Vendor baseline
Google baseline (not present in Excel).

### Signature
`AVERAGE.WEIGHTED(values, weights, [additional_values, additional_weights], ...)` — pairs of values and weights. Value / weight ranges must be the same shape; additional pairs append to both sequences.

### Semantics
Weighted arithmetic mean: `Σ(valueᵢ · weightᵢ) / Σ weightᵢ`. Conceptually equivalent to `SUMPRODUCT(values, weights) / SUM(weights)`.

### Edge cases & errors
- Weights cannot be negative; zero is allowed.
- At least one weight must be positive, otherwise the function errors (division by zero in weight sum).
- Dimension mismatch between a `values` range and its paired `weights` range is an error.
- Non-numeric values or weights propagate errors.

### Array / spill behavior
Scalar result.

### Sources
- [AVERAGE.WEIGHTED — Google Docs Editors Help](https://support.google.com/docs/answer/9084098)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=AVERAGE.WEIGHTED({80,90,100}, {1,2,1})` | `90` |
| `=AVERAGE.WEIGHTED({80,90}, {1,2,1})` | error — size mismatch |
| `=AVERAGE.WEIGHTED({80,90}, {-1,2})` | error — negative weight |

---

## AVERAGEA

### Vendor baseline
Excel.

### Signature
`AVERAGEA(value1, [value2], ...)` — `value1` required; up to 255 values, arrays, or references.

### Semantics
Arithmetic mean where **in a reference or array** `TRUE → 1`, `FALSE → 0`, and any text (including `""`) → `0`; empty cells are ignored. Direct-typed logicals and text numerals are counted using the same rules. Unlike `AVERAGE`, text and logicals in references are **not** skipped — they contribute zeros (TRUE contributes 1) to both sum and count.

### Edge cases & errors
- No non-empty arguments → `#DIV/0!`.
- Direct text that cannot be parsed as a number → `#VALUE!`.
- Error values in the input propagate.

### Array / spill behavior
Scalar result.

### Sources
- [AVERAGEA function — Microsoft Support](https://support.microsoft.com/en-us/office/averagea-function-f5f84098-d453-4f4c-bbba-3d2c66356091)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=AVERAGEA(10, 20, TRUE)` | `(10+20+1)/3 = 10.3333...` |
| `=AVERAGEA(A1:A3)` where `A1:A3 = {10, "abc", 20}` | `(10+0+20)/3 = 10` |
| `=AVERAGEA()` with only empty cells in reference | `#DIV/0!` |

---

## DEVSQ

### Vendor baseline
Excel.

### Signature
`DEVSQ(number1, [number2], ...)` — `number1` required; up to 254 additional data points.

### Semantics
"The sum of squares of deviations of data points from their sample mean" — `DEVSQ = Σ (xᵢ − x̄)²`. Text/logicals/empty cells in references are ignored; direct text-as-number and logicals are counted.

### Edge cases & errors
- No numeric data → MS docs do not flag an explicit error; downstream harnesses should treat the empty-input case as undefined.
- Error values or un-parseable direct text propagate.

### Array / spill behavior
Scalar result.

### Sources
- [DEVSQ function — Microsoft Support](https://support.microsoft.com/en-us/office/devsq-function-8b739616-8376-4df5-8bd0-cfe0a6caf444)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=DEVSQ({4,5,8,7,11,4,3})` | `48` |
| `=DEVSQ(5)` | `0` (single value → zero deviation) |
| `=DEVSQ(A1:A3)` where `A1:A3 = {"x", TRUE, 5}` | `0` (only one numeric — text/logical in ref ignored) |

---

## GEOMEAN

### Vendor baseline
Excel.

### Signature
`GEOMEAN(number1, [number2], ...)` — up to 255 arguments.

### Semantics
Geometric mean of positive data: `GEOMEAN = (x₁ · x₂ · … · xₙ)^(1/n)`. Text, logicals, and empty cells in references are ignored; zeros are **included** in the input set (and therefore trigger the error).

### Edge cases & errors
- Any data point `≤ 0` → `#NUM!`.
- No numeric arguments → `#NUM!`.
- Error values propagate.

### Array / spill behavior
Scalar result.

### Sources
- [GEOMEAN function — Microsoft Support](https://support.microsoft.com/en-us/office/geomean-function-db1ac48d-25a5-40a0-ab83-0b38980e40d5)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=GEOMEAN({4,5,8,7,11,4,3})` | `~5.476987` |
| `=GEOMEAN({2, 0, 4})` | `#NUM!` (zero not allowed) |
| `=GEOMEAN({2, -1, 4})` | `#NUM!` (negative not allowed) |

---

## HARMEAN

### Vendor baseline
Excel.

### Signature
`HARMEAN(number1, [number2], ...)` — up to 255 arguments.

### Semantics
Harmonic mean: `HARMEAN = n / Σ(1/xᵢ)`. Always less than or equal to `GEOMEAN` and `AVERAGE` for positive data.

### Edge cases & errors
- Any data point `≤ 0` → `#NUM!`.
- No numeric arguments → `#NUM!`.
- Text/logicals/empty in references ignored; zero values included but trigger `#NUM!`.

### Array / spill behavior
Scalar result.

### Sources
- [HARMEAN function — Microsoft Support](https://support.microsoft.com/en-us/office/harmean-function-5efd9184-fab5-42f9-b1d3-57883a1d3bc6)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=HARMEAN({4,5,8,7,11,4,3})` | `~5.028376` |
| `=HARMEAN({2, 4, 4})` | `~2.909091` |
| `=HARMEAN({2, 0, 4})` | `#NUM!` |

---

## KURT

### Vendor baseline
Excel.

### Signature
`KURT(number1, [number2], ...)` — up to 255 arguments.

### Semantics
Sample excess kurtosis using the bias-corrected formula quoted by MS: `KURT = (n(n+1) / ((n−1)(n−2)(n−3))) · Σ ((xᵢ − x̄)/s)⁴ − 3(n−1)² / ((n−2)(n−3))`, where `s` is the sample standard deviation.

### Edge cases & errors
- `n < 4` → `#DIV/0!`.
- Sample standard deviation = 0 → `#DIV/0!`.
- Text/logicals/empty in references ignored; direct text numerals and logicals counted.
- Error values / un-parseable direct text propagate.

### Array / spill behavior
Scalar result.

### Sources
- [KURT function — Microsoft Support](https://support.microsoft.com/en-us/office/kurt-function-bc3a265c-5da4-4dcb-b7fd-c237789095ab)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=KURT({3,4,5,2,3,4,5,6,4,7})` | `~-0.151800` |
| `=KURT({1,2,3})` | `#DIV/0!` (n < 4) |
| `=KURT({5,5,5,5})` | `#DIV/0!` (s = 0) |

---

## LARGE

### Vendor baseline
Excel.

### Signature
`LARGE(array, k)` — both required.

### Semantics
Returns the `k`-th largest value in `array`. `k` is 1-based: `LARGE(array, 1)` is the max and `LARGE(array, n)` is the min, where `n` is the count of numeric values. Non-integer `k` is truncated toward zero per MS docs.

### Edge cases & errors
- `array` empty → `#NUM!`.
- `k ≤ 0` or `k > n` → `#NUM!`.
- Non-numeric `k` → `#VALUE!`.
- Text, logicals, and empty cells in `array` are ignored.

### Array / spill behavior
Scalar when `k` is scalar. When `k` is an array, Excel returns a matching-shape spill array (`LARGE(A1:A10, {1;2;3})` yields top-3 as a column).

### Sources
- [LARGE function — Microsoft Support](https://support.microsoft.com/en-us/office/large-function-3af0af19-1190-42bb-bb8b-01672ec00a64)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=LARGE({3,1,4,1,5,9,2,6}, 2)` | `6` |
| `=LARGE({3,1,4,1,5,9,2,6}, 9)` | `#NUM!` |
| `=LARGE({3,1,4,1,5,9,2,6}, 0)` | `#NUM!` |

---

## SMALL

### Vendor baseline
Excel.

### Signature
`SMALL(array, k)` — both required.

### Semantics
Returns the `k`-th smallest value. 1-based: `SMALL(array, 1)` is the min, `SMALL(array, n)` is the max. Non-integer `k` is truncated.

### Edge cases & errors
- Empty `array` → `#NUM!`.
- `k ≤ 0` or `k > n` → `#NUM!`.
- Non-numeric `k` → `#VALUE!`.
- Text, logicals, and empty cells ignored.

### Array / spill behavior
Scalar for scalar `k`; supports array-of-`k` spill analogous to `LARGE`.

### Sources
- [SMALL function — Microsoft Support](https://support.microsoft.com/en-us/office/small-function-17da8222-7c82-42b2-961b-14c45384df07)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=SMALL({3,4,5,2,3,4,6,4,7}, 4)` | `4` |
| `=SMALL({1,2,3}, 5)` | `#NUM!` |
| `=SMALL({}, 1)` | `#NUM!` |

---

## MAXA

### Vendor baseline
Excel.

### Signature
`MAXA(value1, [value2], ...)` — up to 255 values.

### Semantics
Like `MAX`, but within a reference or array: `TRUE → 1`, `FALSE → 0`, and any text → `0`. Direct text numerals and logicals are counted normally. If you don't want text/logicals in refs to count, use `MAX` instead.

### Edge cases & errors
- No values supplied → `0` (per MS note for the related MINA; MAXA mirrors the behavior).
- Error values / un-parseable direct text propagate.
- Empty cells are ignored; text values in arrays/refs are treated as `0` only for the purpose of max — they still participate in the comparison.

### Array / spill behavior
Scalar result.

### Sources
- [MAXA function — Microsoft Support](https://support.microsoft.com/en-us/office/maxa-function-814bda1e-3840-4bff-9365-2f59ac2ee62d)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=MAXA(-1, -2, FALSE)` | `0` (FALSE → 0 > -1) |
| `=MAXA(A1:A3)` where `A1:A3 = {-5, "abc", -2}` | `0` (text → 0) |
| `=MAXA(0.5, TRUE)` | `1` (TRUE → 1) |

---

## MAXIFS

### Vendor baseline
Excel 2019+ / Microsoft 365.

### Signature
`MAXIFS(max_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)` — `max_range`, `criteria_range1`, `criteria1` required; up to 126 additional range/criteria pairs.

### Semantics
Maximum of cells in `max_range` whose corresponding cells across every `criteria_rangeN` satisfy the paired `criteriaN` (AND across pairs). Criteria accept numbers, expressions (`">100"`, `"<>0"`), text (with wildcards `?` single char and `*` zero-or-more, `~` escapes literal `?` / `*`), dates, and cell references. An empty criteria reference is treated as `0`.

### Edge cases & errors
- Shape mismatch between `max_range` and any `criteria_rangeN` → `#VALUE!`.
- No cells match criteria → `0` (not `#DIV/0!`).
- Logical cells in `max_range` are ignored; text cells are ignored.

### Array / spill behavior
Scalar result.

### Sources
- [MAXIFS function — Microsoft Support](https://support.microsoft.com/en-us/office/maxifs-function-dfd611e6-da2c-488a-919b-9b6376b28883)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=MAXIFS(B1:B5, A1:A5, ">=3")` with `A={1,2,3,4,5}`, `B={10,20,30,40,50}` | `50` |
| `=MAXIFS(B1:B5, A1:A5, "q*")` with no A-cell starting with `q` | `0` |
| `=MAXIFS(B1:B5, A1:A4, "x")` (shape mismatch) | `#VALUE!` |

---

## MEDIAN

### Vendor baseline
Excel.

### Signature
`MEDIAN(number1, [number2], ...)` — up to 255 arguments.

### Semantics
Middle value of the sorted numeric set; for even `n`, the arithmetic mean of the two middle values. Text, logicals, and empty cells in references are ignored; direct text numerals and logicals are counted.

### Edge cases & errors
- No numeric data → `#NUM!`.
- Error values / un-parseable direct text propagate.

### Array / spill behavior
Scalar result.

### Sources
- [MEDIAN function — Microsoft Support](https://support.microsoft.com/en-us/office/median-function-d0916313-4753-414c-8537-ce85bdd967d2)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=MEDIAN(1,2,3,4,5)` | `3` |
| `=MEDIAN(1,2,3,4,5,6)` | `3.5` |
| `=MEDIAN(A1:A3)` where `A1:A3 = {"x", TRUE, "y"}` | `#NUM!` |

---

## MINA

### Vendor baseline
Excel.

### Signature
`MINA(value1, [value2], ...)` — up to 255 values.

### Semantics
Like `MIN`, but `TRUE → 1`, `FALSE → 0`, and any text (in refs or arrays) → `0`; empty cells ignored. Direct text / logicals counted per the same rules.

### Edge cases & errors
- "If the arguments contain no values, `MINA` returns `0`" (per MS).
- Error values / un-parseable direct text propagate.

### Array / spill behavior
Scalar result.

### Sources
- [MINA function — Microsoft Support](https://support.microsoft.com/en-us/office/mina-function-245a6f46-7ca5-4dc7-ab49-805341bc31d3)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=MINA(1, 2, TRUE)` | `1` |
| `=MINA(A1:A3)` where `A1:A3 = {5, "abc", 3}` | `0` (text → 0 < 3) |
| `=MINA()` on only empty cells | `0` |

---

## MINIFS

### Vendor baseline
Excel 2019+ / Microsoft 365.

### Signature
`MINIFS(min_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)` — up to 126 additional pairs.

### Semantics
Minimum of cells in `min_range` satisfying all `(criteria_rangeN, criteriaN)` pairs. Criteria semantics identical to `MAXIFS` / `SUMIFS` / `AVERAGEIFS`, including wildcards (`?`, `*`, `~`) and empty-ref-as-zero.

### Edge cases & errors
- Any `criteria_rangeN` shape ≠ `min_range` shape → `#VALUE!`.
- No cells match → `0` (not `#NUM!`).

### Array / spill behavior
Scalar result.

### Sources
- [MINIFS function — Microsoft Support](https://support.microsoft.com/en-us/office/minifs-function-6ca1ddaa-079b-4e74-80cc-72eef32e6599)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=MINIFS(B1:B5, A1:A5, "<4")` with `A={1,2,3,4,5}`, `B={10,20,30,40,50}` | `10` |
| `=MINIFS(B1:B5, A1:A5, "z*")` no match | `0` |
| `=MINIFS(B1:B5, A1:A4, 1)` shape mismatch | `#VALUE!` |

---

## MODE

### Vendor baseline
Excel (legacy). Superseded by `MODE.SNGL` / `MODE.MULT`; kept for back-compat.

### Signature
`MODE(number1, [number2], ...)` — up to 255 arguments.

### Semantics
Returns the most frequently occurring value. For ties, returns the mode encountered first in reading order (top-down, left-to-right) — matching `MODE.SNGL`.

### Edge cases & errors
- No repeated value → `#N/A`.
- Text, logicals, and empty cells in refs ignored; zero values counted.

### Array / spill behavior
Scalar result.

### Sources
- [MODE function — Microsoft Support](https://support.microsoft.com/en-us/office/mode-function-e45192ce-9122-4980-82ed-4bdc34973120)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=MODE({5.6, 4, 4, 3, 2, 4})` | `4` |
| `=MODE({1, 2, 3, 4})` | `#N/A` |
| `=MODE({1, 2, 1, 2, 3})` | `1` (first mode encountered) |

---

## MODE.MULT

### Vendor baseline
Excel.

### Signature
`MODE.MULT(number1, [number2], ...)` — up to 254 arguments.

### Semantics
Returns **a vertical array** of all values tied for the highest frequency, in the order they first appear in the input. In legacy Excel entered with Ctrl+Shift+Enter as an array formula; under dynamic arrays (365 / 2021+) it spills automatically. If fewer modes exist than allocated cells (CSE), unused cells return `#N/A`.

### Edge cases & errors
- No duplicates → `#N/A`.
- Text, logicals, and empty cells in refs ignored.

### Array / spill behavior
**Vertical spill** — shape is `k × 1` where `k` is the number of distinct modes. Wrap with `TRANSPOSE` to get a horizontal array.

### Sources
- [MODE.MULT function — Microsoft Support](https://support.microsoft.com/en-us/office/mode-mult-function-50fd9464-b2ba-4191-b57a-39446689ae8c)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=MODE.MULT({1,2,3,4,3,2,1,2,3,5,6,1})` | Vertical spill `{1; 2; 3}` (three-way tie) |
| `=MODE.MULT({5.6, 4, 4, 3, 2, 4})` | `{4}` (single-element spill) |
| `=MODE.MULT({1, 2, 3})` | `#N/A` |

---

## MODE.SNGL

### Vendor baseline
Excel.

### Signature
`MODE.SNGL(number1, [number2], ...)` — up to 254 arguments.

### Semantics
Single most-frequent value; for ties, the one that appears first (same tie-break as legacy `MODE`).

### Edge cases & errors
- No duplicates → `#N/A`.
- Text, logicals, empty cells in refs ignored; zeros counted.

### Array / spill behavior
Scalar.

### Sources
- [MODE.SNGL function — Microsoft Support](https://support.microsoft.com/en-us/office/mode-sngl-function-f1267c16-66c6-4386-959f-8fba5f8bb7f8)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=MODE.SNGL({5.6, 4, 4, 3, 2, 4})` | `4` |
| `=MODE.SNGL({1, 1, 2, 2})` | `1` (first-seen tie winner) |
| `=MODE.SNGL({1, 2, 3})` | `#N/A` |

---

## PERCENTILE

### Vendor baseline
Excel (legacy). Alias of `PERCENTILE.INC`; kept for back-compat.

### Signature
`PERCENTILE(array, k)` — `k ∈ [0, 1]`.

### Semantics
Inclusive k-th percentile. Interpolates linearly between sorted values using divisor `n − 1` when `k` does not fall exactly on `i/(n−1)`.

### Edge cases & errors
- `array` empty → `#NUM!`.
- `k < 0` or `k > 1` → `#NUM!`.
- Non-numeric `k` → `#VALUE!`.

### Array / spill behavior
Scalar (or array-spill if `k` is an array).

### Sources
- [PERCENTILE function — Microsoft Support](https://support.microsoft.com/en-us/office/percentile-function-91b43a53-543c-4708-93de-d626debdddca)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=PERCENTILE({1,2,3,4}, 0.3)` | `1.9` |
| `=PERCENTILE({1,2,3,4}, 0)` | `1` |
| `=PERCENTILE({1,2,3,4}, 1.5)` | `#NUM!` |

---

## PERCENTILE.EXC

### Vendor baseline
Excel.

### Signature
`PERCENTILE.EXC(array, k)` — `k ∈ (0, 1)` strictly exclusive.

### Semantics
Exclusive k-th percentile. Linearly interpolates between sorted values using divisor `n + 1`. `PERCENTILE.EXC(array, k)` is defined only when `1/(n+1) ≤ k ≤ n/(n+1)`.

### Edge cases & errors
- Empty `array` → `#NUM!`.
- `k ≤ 0` or `k ≥ 1` → `#NUM!`.
- `k` outside the interpolatable range (e.g. `k < 1/(n+1)`) → `#NUM!`.
- Non-numeric `k` → `#VALUE!`.

### Array / spill behavior
Scalar.

### Sources
- [PERCENTILE.EXC function — Microsoft Support](https://support.microsoft.com/en-us/office/percentile-exc-function-bbaa7204-e9e1-4010-85bf-c31dc5dce4ba)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=PERCENTILE.EXC({1,2,3,4}, 0.25)` | `1.25` |
| `=PERCENTILE.EXC({1,2,3,4}, 0)` | `#NUM!` |
| `=PERCENTILE.EXC({1,2,3,4}, 0.1)` | `#NUM!` (below `1/(n+1)=0.2`) |

---

## PERCENTILE.INC

### Vendor baseline
Excel.

### Signature
`PERCENTILE.INC(array, k)` — `k ∈ [0, 1]` inclusive.

### Semantics
Inclusive k-th percentile — same formula as legacy `PERCENTILE`. Linearly interpolates between sorted values using divisor `n − 1`.

### Edge cases & errors
- Empty `array` → `#NUM!`.
- `k < 0` or `k > 1` → `#NUM!`.
- Non-numeric `k` → `#VALUE!`.

### Array / spill behavior
Scalar.

### Sources
- [PERCENTILE.INC function — Microsoft Support](https://support.microsoft.com/en-us/office/percentile-inc-function-680f9539-45eb-410b-9a5e-c1355e5fe2ed)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=PERCENTILE.INC({1,2,3,4}, 0.3)` | `1.9` |
| `=PERCENTILE.INC({1,2,3,4}, 1)` | `4` |
| `=PERCENTILE.INC({1,2,3,4}, -0.1)` | `#NUM!` |

---

## PERCENTRANK

### Vendor baseline
Excel (legacy). Alias of `PERCENTRANK.INC`; kept for back-compat.

### Signature
`PERCENTRANK(array, x, [significance])` — `significance` default `3`.

### Semantics
Rank of `x` as a percentage of `array` in `[0, 1]`. If `x` is not in `array`, interpolates linearly between adjacent ranks. Result is truncated (not rounded) to `significance` digits.

### Edge cases & errors
- Empty `array` → `#NUM!`.
- `significance < 1` → `#NUM!`.
- `x` outside the `[min, max]` range → `#N/A`.

### Array / spill behavior
Scalar.

### Sources
- [PERCENTRANK function — Microsoft Support](https://support.microsoft.com/en-us/office/percentrank-function-f1b5836c-9619-4847-9fc9-080ec9024442)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=PERCENTRANK({1,2,3,4,5,6,7,8,9}, 7)` | `0.75` |
| `=PERCENTRANK({1,2,3,4,5,6,7,8,9}, 4.5, 4)` | `0.4375` |
| `=PERCENTRANK({1,2,3}, 10)` | `#N/A` |

---

## PERCENTRANK.EXC

### Vendor baseline
Excel.

### Signature
`PERCENTRANK.EXC(array, x, [significance])` — `significance` default `3`.

### Semantics
Rank as a percentage in `(0, 1)` — exclusive of both endpoints. Typically `rank_exc(x_i) = i / (n + 1)` for sorted unique `array`. Interpolates for `x` not in `array`.

### Edge cases & errors
- Empty `array` → `#NUM!`.
- `significance < 1` → `#NUM!`.
- `x` outside the representable exclusive range → `#N/A`.

### Array / spill behavior
Scalar.

### Sources
- [PERCENTRANK.EXC function — Microsoft Support](https://support.microsoft.com/en-au/office/percentrank-exc-function-d8afee96-b7e2-4a2f-8c01-8fcdedaa6314)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=PERCENTRANK.EXC({1,2,3,4,5,6,7,8,9}, 7)` | `0.7` |
| `=PERCENTRANK.EXC({1,2,3,4,5,6,7,8,9}, 1)` | `0.1` (not `0`) |
| `=PERCENTRANK.EXC({1,2,3}, 4)` | `#N/A` |

---

## PERCENTRANK.INC

### Vendor baseline
Excel.

### Signature
`PERCENTRANK.INC(array, x, [significance])` — `significance` default `3`.

### Semantics
Rank as a percentage in `[0, 1]` — inclusive of both endpoints. Typically `rank_inc(x_i) = (i − 1) / (n − 1)` for sorted unique `array`. Interpolates between values.

### Edge cases & errors
- Empty `array` → `#NUM!`.
- `significance < 1` → `#NUM!`.
- `x` outside `[min, max]` → `#N/A`.

### Array / spill behavior
Scalar.

### Sources
- [PERCENTRANK.INC function — Microsoft Support](https://support.microsoft.com/en-us/office/percentrank-inc-function-149592c9-00c0-49ba-86c1-c1f45b80463a)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=PERCENTRANK.INC({1,2,3,4,5,6,7,8,9}, 7)` | `0.75` |
| `=PERCENTRANK.INC({1,2,3,4,5,6,7,8,9}, 1)` | `0` (inclusive lower endpoint) |
| `=PERCENTRANK.INC({1,2,3,4,5,6,7,8,9}, 9)` | `1` (inclusive upper endpoint) |

---

## QUARTILE

### Vendor baseline
Excel (legacy). Alias of `QUARTILE.INC`; kept for back-compat.

### Signature
`QUARTILE(array, quart)` — `quart ∈ {0, 1, 2, 3, 4}`. Non-integer `quart` is truncated.

### Semantics
- `quart = 0`: min
- `quart = 1`: 25th percentile (Q1)
- `quart = 2`: median (Q2)
- `quart = 3`: 75th percentile (Q3)
- `quart = 4`: max

Equivalent to `PERCENTILE.INC(array, quart/4)`.

### Edge cases & errors
- Empty `array` → `#NUM!`.
- `quart < 0` or `quart > 4` → `#NUM!`.
- Non-numeric `quart` → `#VALUE!`.

### Array / spill behavior
Scalar.

### Sources
- [QUARTILE function — Microsoft Support](https://support.microsoft.com/en-us/office/quartile-function-93cf8f62-60cd-4fdb-8a92-8451041e1a2a)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=QUARTILE({1,2,4,7,8,9,10,12}, 1)` | `3.5` |
| `=QUARTILE({1,2,4,7,8,9,10,12}, 4)` | `12` |
| `=QUARTILE({1,2,3}, 5)` | `#NUM!` |

---

## QUARTILE.EXC

### Vendor baseline
Excel.

### Signature
`QUARTILE.EXC(array, quart)` — `quart ∈ {1, 2, 3}` only (truncated).

### Semantics
Exclusive quartile — equivalent to `PERCENTILE.EXC(array, quart/4)`. Only `quart = 1, 2, 3` are defined; min/max are not retrievable via `.EXC`. `QUARTILE.EXC` may return `#NUM!` for `quart = 1` or `quart = 3` on very small samples because `PERCENTILE.EXC` requires the interpolation point to lie within `[1/(n+1), n/(n+1)]`.

### Edge cases & errors
- Empty `array` → `#NUM!`.
- `quart ≤ 0` or `quart ≥ 4` → `#NUM!`.
- `n < 4` for `quart = 1` or `quart = 3` typically → `#NUM!`.
- Non-numeric `quart` → `#VALUE!`.

### Array / spill behavior
Scalar.

### Sources
- [QUARTILE.EXC function — Microsoft Support](https://support.microsoft.com/en-us/office/quartile-exc-function-5a355b7a-840b-4a01-b0f1-f538c2864cad)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=QUARTILE.EXC({1,2,4,7,8,9,10,12}, 1)` | `2.25` |
| `=QUARTILE.EXC({1,2,4,7,8,9,10,12}, 0)` | `#NUM!` |
| `=QUARTILE.EXC({1,2,4,7,8,9,10,12}, 4)` | `#NUM!` |

---

## QUARTILE.INC

### Vendor baseline
Excel.

### Signature
`QUARTILE.INC(array, quart)` — `quart ∈ {0, 1, 2, 3, 4}`.

### Semantics
Inclusive quartile — identical to legacy `QUARTILE`. Equivalent to `PERCENTILE.INC(array, quart/4)`. When `quart = 0, 2, 4` the result agrees with `MIN`, `MEDIAN`, and `MAX` respectively.

### Edge cases & errors
- Empty `array` → `#NUM!`.
- `quart < 0` or `quart > 4` → `#NUM!`.
- Non-numeric `quart` → `#VALUE!`.

### Array / spill behavior
Scalar.

### Sources
- [QUARTILE.INC function — Microsoft Support](https://support.microsoft.com/en-us/office/quartile-inc-function-1bbacc80-5075-42f1-aed6-47d735c4819d)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=QUARTILE.INC({1,2,4,7,8,9,10,12}, 1)` | `3.5` |
| `=QUARTILE.INC({1,2,4,7,8,9,10,12}, 0)` | `1` |
| `=QUARTILE.INC({1,2,4,7,8,9,10,12}, 2)` | `7.5` |

---

## RANK

### Vendor baseline
Excel (legacy). Alias of `RANK.EQ`; kept for back-compat.

### Signature
`RANK(number, ref, [order])` — `order` omitted or `0` → descending; nonzero → ascending.

### Semantics
Returns the rank of `number` within `ref`. For ties, returns the top-of-group rank; subsequent ranks skip (e.g. two values tie at 5 → next value ranks 7). Non-numeric values in `ref` are ignored. `number` must be numeric.

### Edge cases & errors
- `number` not in `ref` → `#N/A`.
- Non-numeric `number` → `#VALUE!`.
- Empty `ref` → `#N/A`.

### Array / spill behavior
Scalar. Spills when `number` is an array.

### Sources
- [RANK function — Microsoft Support](https://support.microsoft.com/en-us/office/rank-function-6a2fc49d-1831-4a03-9d8c-c279cf99f723)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=RANK(5, {7,3,10,5,5,8,1})` | `4` (descending — 10,8,7,5,5…) |
| `=RANK(5, {7,3,10,5,5,8,1}, 1)` | `3` (ascending — 1,3,5,5…) |
| `=RANK(99, {7,3,10,5,8,1})` | `#N/A` |

---

## RANK.AVG

### Vendor baseline
Excel.

### Signature
`RANK.AVG(number, ref, [order])`.

### Semantics
Same as `RANK.EQ` but tied values receive the arithmetic mean of the ranks they would otherwise occupy. Two tied for ranks 4 and 5 → each receives `4.5`; three tied for 4, 5, 6 → each receives `5`.

### Edge cases & errors
- `number` not in `ref` → `#N/A`.
- Non-numeric `number` → `#VALUE!`.
- Empty `ref` → `#N/A`.

### Array / spill behavior
Scalar.

### Sources
- [RANK.AVG function — Microsoft Support](https://support.microsoft.com/en-us/office/rank-avg-function-bd406a6f-eb38-4d73-aa8e-6d1c3c72e83a)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=RANK.AVG(5, {7,3,10,5,5,8,1})` | `4.5` (descending ties at 4 and 5) |
| `=RANK.AVG(5, {7,3,10,5,5,8,1}, 1)` | `3.5` (ascending ties at 3 and 4) |
| `=RANK.AVG(10, {7,3,10,5,5,8,1})` | `1` (unique — no averaging) |

---

## RANK.EQ

### Vendor baseline
Excel.

### Signature
`RANK.EQ(number, ref, [order])`.

### Semantics
Same as `RANK`. Tied values share the top rank of the tied group; subsequent ranks are skipped to keep total rank count consistent with the sample size.

### Edge cases & errors
- `number` not in `ref` → `#N/A`.
- Non-numeric `number` → `#VALUE!`.
- Empty `ref` → `#N/A`.

### Array / spill behavior
Scalar.

### Sources
- [RANK.EQ function — Microsoft Support](https://support.microsoft.com/en-us/office/rank-eq-function-284858ce-8ef6-450e-b662-26245be04a40)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=RANK.EQ(5, {7,3,10,5,5,8,1})` | `4` (top of the tied pair) |
| `=RANK.EQ(5, {7,3,10,5,5,8,1}, 1)` | `3` (ascending) |
| `=RANK.EQ(1, {7,3,10,5,5,8,1})` | `7` |

---

## SKEW

### Vendor baseline
Excel.

### Signature
`SKEW(number1, [number2], ...)` — up to 255 arguments.

### Semantics
Sample skewness using the bias-corrected formula: `SKEW = (n / ((n−1)(n−2))) · Σ ((xᵢ − x̄)/s)³`, where `s` is the sample standard deviation. Positive values indicate a right-skewed (long-tailed-high) distribution.

### Edge cases & errors
- `n < 3` → `#DIV/0!`.
- `s = 0` → `#DIV/0!`.
- Text, logicals, empty cells in refs ignored; direct text numerals / logicals counted.

### Array / spill behavior
Scalar.

### Sources
- [SKEW function — Microsoft Support](https://support.microsoft.com/en-us/office/skew-function-bdf49d86-b1ef-4804-a046-28eaea69c9fa)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=SKEW({3,4,5,2,3,4,5,6,4,7})` | `~0.3595749` |
| `=SKEW({1,2})` | `#DIV/0!` |
| `=SKEW({5,5,5,5,5})` | `#DIV/0!` |

---

## SKEW.P

### Vendor baseline
Excel.

### Signature
`SKEW.P(number1, [number2], ...)` — up to 254 arguments.

### Semantics
Population skewness: `SKEW.P = (1/n) · Σ ((xᵢ − x̄)/σ)³`, where `σ` is the population standard deviation (divisor `n`, not `n − 1`). Always `≤ SKEW` in magnitude for the same data.

### Edge cases & errors
- Sample/population standard deviation = 0 → `#DIV/0!`.
- MS docs note `n ≥ 3` is required, otherwise `#DIV/0!`.
- Text, logicals, empty cells in refs ignored.

### Array / spill behavior
Scalar.

### Sources
- [SKEW.P function — Microsoft Support](https://support.microsoft.com/en-us/office/skew-p-function-76530a5c-99b9-48a1-8392-26632d542fcb)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=SKEW.P({3,4,5,2,3,4,5,6,4,7})` | `~0.303193` |
| `=SKEW.P({5,5,5})` | `#DIV/0!` |
| `=SKEW.P({1,2})` | `#DIV/0!` (n < 3) |

---

## STANDARDIZE

### Vendor baseline
Excel.

### Signature
`STANDARDIZE(x, mean, standard_dev)` — all required.

### Semantics
Z-score normalization: `STANDARDIZE = (x − mean) / standard_dev`.

### Edge cases & errors
- `standard_dev ≤ 0` → `#NUM!`.
- Any non-numeric argument → `#VALUE!`.

### Array / spill behavior
Scalar. Spills if any argument is an array.

### Sources
- [STANDARDIZE function — Microsoft Support](https://support.microsoft.com/en-us/office/standardize-function-81d66554-2d54-40ec-ba83-6437108ee775)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=STANDARDIZE(42, 40, 1.5)` | `~1.3333333` |
| `=STANDARDIZE(5, 5, 0)` | `#NUM!` |
| `=STANDARDIZE(5, 5, -1)` | `#NUM!` |

---

## TRIMMEAN

### Vendor baseline
Excel.

### Signature
`TRIMMEAN(array, percent)` — both required. `percent` in `[0, 1]`.

### Semantics
Mean after trimming a total fraction `percent` of the data from the two tails. Excel "rounds the number of excluded data points down to the nearest multiple of 2" for symmetric trimming — e.g. with `n = 30` and `percent = 0.1`, `floor(30 · 0.1) = 3`, rounded down to 2, so one point from each tail.

### Edge cases & errors
- `percent < 0` or `percent > 1` → `#NUM!`.
- Empty `array` or array entirely trimmed → `#NUM!`.
- Text, logicals, empty cells in refs ignored.

### Array / spill behavior
Scalar.

### Sources
- [TRIMMEAN function — Microsoft Support](https://support.microsoft.com/en-us/office/trimmean-function-d90c9878-a119-4746-88fa-63d988f511d3)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=TRIMMEAN({4,5,6,7,2,3,4,5,1,2,3}, 0.2)` | `~3.7778` (trims 2 points) |
| `=TRIMMEAN({1,2,3,4,5}, 1.5)` | `#NUM!` |
| `=TRIMMEAN({1,2,3,4,5}, 0)` | `3` (no trim — plain mean) |

---

## MARGINOFERROR

### Vendor baseline
Google baseline (not present in Excel).

### Signature
`MARGINOFERROR(range, confidence)` — both required. `confidence ∈ (0, 1)`.

### Semantics
Margin of error for a sample mean at the given confidence level. Equivalent to `CONFIDENCE.T(1 − confidence, STDEV(range), COUNT(range))` — i.e. `t_{α/2, n−1} · s / √n` where `α = 1 − confidence`, `s` is the sample stdev, and `n` is the sample count. Note it uses Student's t (via `CONFIDENCE.T`), not the normal approximation, so it is appropriate for small samples.

### Edge cases & errors
- `confidence ≤ 0` or `confidence ≥ 1` → error.
- Empty `range` or `n < 2` (stdev undefined) → error.
- Non-numeric values in `range` are ignored.

### Array / spill behavior
Scalar.

### Sources
- [MARGINOFERROR — Google Docs Editors Help](https://support.google.com/docs/answer/12487850)

### Candidate harness cases
| Formula | Expected |
| --- | --- |
| `=MARGINOFERROR({8,4,3,6}, 0.95)` | `~3.528` |
| `=MARGINOFERROR({8,4,3,6}, 0)` | error |
| `=MARGINOFERROR({5}, 0.95)` | error (n < 2) |
