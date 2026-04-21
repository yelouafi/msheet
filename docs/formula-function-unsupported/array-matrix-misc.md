# ARRAY/MATRIX/MISC — Remaining Array & Spill, Matrix Helpers, MUNIT, PERCENTOF (Unsupported)

Historical note: much of this batch has since shipped. Current implementation evidence is spread across [batch-5-lookup-arrays.md](../formula-function-conformity-audit/batch-5-lookup-arrays.md), [batch-12-statistics-core.md](../formula-function-conformity-audit/batch-12-statistics-core.md), [batch-21-array-reducers.md](../formula-function-conformity-audit/batch-21-array-reducers.md), [batch-24-matrix-algebra.md](../formula-function-conformity-audit/batch-24-matrix-algebra.md), and [batch-30-statistics-trend.md](../formula-function-conformity-audit/batch-30-statistics-trend.md). The main remaining open tail from this research file is now the Google-specific `ARRAYFORMULA` / `SORTN` lane.

This batch documents 22 array/matrix/spill/misc functions from a pre-implementation research snapshot. The set is intentionally mixed-vendor: most entries are Excel 365 dynamic-array helpers (EXPAND, RANDARRAY, TRIMRANGE, ARRAYTOTEXT, PERCENTOF, MUNIT, MMULT/MDETERM/MINVERSE, LINEST/LOGEST/TREND/GROWTH, FREQUENCY, SUMPRODUCT/SUMX2MY2/SUMX2PY2/SUMXMY2), while ARRAYFORMULA, ARRAY_CONSTRAIN, FLATTEN, and SORTN are Google-Sheets originated and have no direct Microsoft analogue. Where a function exists in both vendors, the Microsoft baseline is treated as primary and any Google divergences are called out inline.

## Summary

| Function       | Vendor Baseline    | One-line Summary                                                               | Primary Source                                                                                                                     |
| -------------- | ------------------ | ------------------------------------------------------------------------------ | ---------------------------------------------------------------------------------------------------------------------------------- |
| ARRAYFORMULA   | Google             | Wraps a formula to enable array semantics and cell spilling.                   | [Google Docs Help](https://support.google.com/docs/answer/3093275)                                                                 |
| ARRAYTOTEXT    | Excel              | Returns the text representation of an array, concise or strict.                | [MS Support](https://support.microsoft.com/en-us/office/arraytotext-function-9cdcad46-2fa5-4c6b-ac92-14e7bc862b8b)                 |
| ARRAY_CONSTRAIN| Google             | Truncates an array result to at most N rows × M cols.                          | [Google Docs Help](https://support.google.com/docs/answer/3267036)                                                                 |
| EXPAND         | Excel              | Pads an array out to a larger row/col count with a fill value.                 | [MS Support](https://support.microsoft.com/en-us/office/expand-function-7433fba5-4ad1-41da-a904-d5d95808bc38)                      |
| FLATTEN        | Google             | Flattens one or more ranges into a single-column vector (row-major).           | [Google Docs Help](https://support.google.com/docs/answer/10307761)                                                                |
| FREQUENCY      | Excel              | Counts values in bins; returns len(bins)+1 vertical array.                     | [MS Support](https://support.microsoft.com/en-us/office/frequency-function-44e3be2b-eca0-42cd-a3f7-fd9ea898fdb9)                   |
| GROWTH         | Excel              | Predicts exponential y-values along a fit of y = b·m^x.                        | [MS Support](https://support.microsoft.com/en-us/office/growth-function-541a91dc-3d5e-437d-b156-21324e68b80d)                      |
| LINEST         | Excel              | Multi-variable linear regression; optional 5-row diagnostic array.             | [MS Support](https://support.microsoft.com/en-us/office/linest-function-84d7d0d9-6e50-4101-977a-fa7abf772b6d)                      |
| LOGEST         | Excel              | Multi-variable exponential regression; optional 5-row diagnostic array.        | [MS Support](https://support.microsoft.com/en-us/office/logest-function-f27462d8-3657-4030-866b-a272c1d18b4b)                      |
| MDETERM        | Excel              | Determinant of a square numeric matrix.                                        | [MS Support](https://support.microsoft.com/en-us/office/mdeterm-function-e7bfa857-3834-422b-b871-0ffd03717020)                     |
| MINVERSE       | Excel              | Matrix inverse of a square, non-singular numeric matrix.                       | [MS Support](https://support.microsoft.com/en-us/office/minverse-function-11f55086-adde-4c9f-8eb9-59da2d72efc6)                    |
| MMULT          | Excel              | Matrix product A·B where cols(A)=rows(B).                                      | [MS Support](https://support.microsoft.com/en-us/office/mmult-function-40593ed7-a3cd-4b6b-b9a3-e4ad3c7245eb)                       |
| MUNIT          | Excel              | N×N identity matrix.                                                           | [MS Support](https://support.microsoft.com/en-us/office/munit-function-c9fe916a-dc26-4105-997d-ba22799853a3)                       |
| PERCENTOF      | Excel (365 / 2024) | Percentage share SUM(subset)/SUM(all).                                         | [MS Support](https://support.microsoft.com/en-us/office/percentof-function-7c66da0a-ac30-45d0-bfc7-834a8bd7c962)                   |
| RANDARRAY      | Excel              | Volatile rows×cols array of random numbers, bounded, optionally integer.       | [MS Support](https://support.microsoft.com/en-us/office/randarray-function-21261e55-3bec-4885-86a6-8b0a47fd4d33)                   |
| SORTN          | Google             | Returns top-N sorted rows with configurable tie handling.                      | [Google Docs Help](https://support.google.com/docs/answer/7354624)                                                                 |
| SUMPRODUCT     | Excel              | Element-wise products summed across arrays of equal shape.                     | [MS Support](https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e)                  |
| SUMX2MY2       | Excel              | Σ(x² − y²) over paired arrays.                                                 | [MS Support](https://support.microsoft.com/en-us/office/sumx2my2-function-9e599cc5-5399-48e9-a5e0-e37812dfa3e9)                    |
| SUMX2PY2       | Excel              | Σ(x² + y²) over paired arrays.                                                 | [MS Support](https://support.microsoft.com/en-us/office/sumx2py2-function-826b60b4-0aa2-4e5e-81d2-be704d3d786f)                    |
| SUMXMY2        | Excel              | Σ(x − y)² over paired arrays.                                                  | [MS Support](https://support.microsoft.com/en-us/office/sumxmy2-function-9d144ac1-4d79-43de-b524-e2ecee23b299)                     |
| TREND          | Excel              | Linear projection along a fit of y = mx + b.                                   | [MS Support](https://support.microsoft.com/en-us/office/trend-function-e2f135f0-8827-4096-9873-9a7cf7b51ef1)                       |
| TRIMRANGE      | Excel              | Trims leading/trailing blank rows and cols from the edges of a range.          | [MS Support](https://support.microsoft.com/en-us/office/trimrange-function-d7812248-3bc5-4c6b-901c-1afa9564f999)                   |

---

## ARRAYFORMULA

### Vendor baseline
Google baseline. Excel has no direct equivalent — Excel 365 dynamic arrays achieve the same effect implicitly, so this function is chiefly a compatibility wrapper for imports of Google sheets.

### Signature
`ARRAYFORMULA(array_formula)`

- `array_formula` — required. A range, expression over ranges of matching shape, or a function call whose output may span multiple cells.

### Semantics
Forces the wrapped expression to evaluate in array mode, so scalar-only functions (e.g. `IF`, `LEN`, `CONCATENATE`) operate element-wise over their range arguments, and the result spills into neighboring cells. Operators (`+ - * / & = <>` etc.) inside an `ARRAYFORMULA` broadcast across equally-sized ranges. Many Google functions (e.g. `FILTER`, `SORT`) already emit arrays and work identically without the wrapper; `ARRAYFORMULA` is idempotent over those.

### Edge cases & errors
- Range shape mismatches inside the wrapped expression → `#N/A` (Google: "Array arguments to … are of different size").
- Nesting an `ARRAYFORMULA` inside another `ARRAYFORMULA` is tolerated but redundant.
- Google disallows exporting `ARRAYFORMULA` formulas across workbook boundaries in some surfaces.

### Array / spill behavior
Core purpose is spill: output shape equals the broadcast shape of the wrapped expression. A scalar argument broadcasts against any range.

### Sources
- https://support.google.com/docs/answer/3093275

### Candidate harness cases
- `=ARRAYFORMULA(A1:A3 * 2)` on `{1;2;3}` → `{2;4;6}` spilled vertically.
- `=ARRAYFORMULA(IF(A1:A3>1, "big", "small"))` on `{1;2;3}` → `{"small";"big";"big"}`.
- `=ARRAYFORMULA(A1:A3 + B1:B2)` (shape mismatch) → `#N/A` / "Array arguments … different size".

---

## ARRAYTOTEXT

### Vendor baseline
Excel.

### Signature
`ARRAYTOTEXT(array, [format])`

- `array` — required. Any range or array.
- `format` — optional (default `0`). Integer flag: `0` = concise, `1` = strict.

### Semantics
Returns a **single text** representation of the input array.

- `format = 0` (concise): human-readable list, comma+space delimited, row-major, no enclosing braces, no string quoting. `{"Red","Blue"; "Green","Yellow"}` → `"Red, Blue, Green, Yellow"`.
- `format = 1` (strict): a parseable array constant — outer braces, rows separated by `;`, columns by `,` (US locale), text values wrapped in double quotes. `{"Red","Blue"; "Green","Yellow"}` → `{"Red","Blue";"Green","Yellow"}`.

Number formatting is not applied; raw values are stringified. Booleans surface as `TRUE` / `FALSE`; errors surface by name (e.g. `#DIV/0!`).

### Edge cases & errors
- `format` not in `{0, 1}` → `#VALUE!`.
- Locale sensitivity: some European locales substitute `\` for `,` and `;` for row-sep.
- A scalar input is valid; `VALUETOTEXT` is the per-value analogue and the two should match for a 1×1 input.

### Array / spill behavior
Scalar output (a single text). Not itself a spilling function.

### Sources
- https://support.microsoft.com/en-us/office/arraytotext-function-9cdcad46-2fa5-4c6b-ac92-14e7bc862b8b
- https://exceljet.net/functions/arraytotext-function

### Candidate harness cases
- `=ARRAYTOTEXT({1,2;3,4})` → `"1, 2, 3, 4"`.
- `=ARRAYTOTEXT({"a","b"},1)` → `"{\"a\",\"b\"}"`.
- `=ARRAYTOTEXT({1,2}, 2)` → `#VALUE!`.

---

## ARRAY_CONSTRAIN

### Vendor baseline
Google baseline. No direct Excel analogue (closest is `TAKE`, which is similar but not identical — `ARRAY_CONSTRAIN` is truncation-only, always top-left-anchored).

### Signature
`ARRAY_CONSTRAIN(input_range, num_rows, num_cols)`

- `input_range` — required.
- `num_rows` — required integer ≥ 1. Capped at the input's row count (never expands).
- `num_cols` — required integer ≥ 1. Capped at the input's column count (never expands).

### Semantics
Returns the top-left `num_rows × num_cols` sub-array of `input_range`. Never pads. If `num_rows` exceeds actual rows, the original row count is used (same for columns).

### Edge cases & errors
- `num_rows < 1` or `num_cols < 1` → `#NUM!` / "ARRAY_CONSTRAIN must have positive size".
- Non-integer counts are truncated toward zero.
- A scalar `input_range` is legal and returns itself.

### Array / spill behavior
Always a 2-D spill of shape `min(num_rows, rows) × min(num_cols, cols)`.

### Sources
- https://support.google.com/docs/answer/3267036

### Candidate harness cases
- `=ARRAY_CONSTRAIN({1,2,3;4,5,6;7,8,9}, 2, 2)` → `{1,2;4,5}`.
- `=ARRAY_CONSTRAIN({1,2,3}, 10, 10)` → `{1,2,3}` (unchanged; does not pad).
- `=ARRAY_CONSTRAIN({1,2,3}, 0, 1)` → `#NUM!`.

---

## EXPAND

### Vendor baseline
Excel (Microsoft 365).

### Signature
`EXPAND(array, rows, [columns], [pad_with])`

- `array` — required.
- `rows` — required. Final row count.
- `columns` — optional. Final column count; omitted → keep original column count.
- `pad_with` — optional. Fill value for the new cells; default `#N/A`.

### Semantics
Returns `array` anchored at the top-left of a new `rows × columns` grid, with every newly created cell filled with `pad_with`. Never truncates.

### Edge cases & errors
- `rows` < `ROWS(array)` or `columns` < `COLUMNS(array)` → `#VALUE!` (EXPAND cannot shrink).
- Output exceeding workbook grid limits → `#NUM!`.
- Non-numeric `rows`/`columns` → `#VALUE!`.

### Array / spill behavior
Output shape is exactly `rows × (columns | cols(array))`.

### Sources
- https://support.microsoft.com/en-us/office/expand-function-7433fba5-4ad1-41da-a904-d5d95808bc38
- https://exceljet.net/functions/expand-function

### Candidate harness cases
- `=EXPAND({1,2;3,4}, 3, 3)` → `{1,2,#N/A; 3,4,#N/A; #N/A,#N/A,#N/A}`.
- `=EXPAND({1,2;3,4}, 3, 3, 0)` → `{1,2,0; 3,4,0; 0,0,0}`.
- `=EXPAND({1,2,3}, 1, 2)` → `#VALUE!` (cannot shrink columns).

---

## FLATTEN

### Vendor baseline
Google baseline. No direct Excel analogue (Excel users typically compose `TOCOL` for a similar effect).

### Signature
`FLATTEN(range1, [range2, ...])`

- `range1` — required.
- `range2, ...` — optional additional ranges; shapes need not match.

### Semantics
Returns a single column containing every cell from the supplied ranges, appended in argument order, and within each range in **row-major** order (row 1 left→right, then row 2, etc.). Empty cells are preserved as empties (not skipped). Scalar arguments are treated as 1×1 ranges.

### Edge cases & errors
- Any argument yields an error → that error surfaces (short-circuit).
- Output height equals the sum of `rows(rᵢ) × cols(rᵢ)` across all arguments; width is always 1.

### Array / spill behavior
Output is an `N × 1` column vector where `N = Σ rows(rᵢ)·cols(rᵢ)`.

### Sources
- https://support.google.com/docs/answer/10307761

### Candidate harness cases
- `=FLATTEN({1,2;3,4})` → `{1;2;3;4}`.
- `=FLATTEN({1,2},{3;4})` → `{1;2;3;4}`.
- `=FLATTEN(A1:B2, "x")` with `A1:B2 = {1,2;3,4}` → `{1;2;3;4;"x"}`.

---

## FREQUENCY

### Vendor baseline
Excel.

### Signature
`FREQUENCY(data_array, bins_array)`

- `data_array` — required. The numeric sample.
- `bins_array` — required. Upper-bound thresholds for each bin.

### Semantics
For each bin `bᵢ` in `bins_array`, returns the count of `data_array` values in `(bᵢ₋₁, bᵢ]` (with `b₀ = −∞`). The **output length is always `len(bins_array) + 1`**; the final element is the count of values greater than the largest bin. Blanks and text in `data_array` are ignored. If `bins_array` is empty, output is a 1-element array equal to `COUNT(data_array)`.

### Edge cases & errors
- Non-numeric in `bins_array` → ignored or `#N/A` depending on content; duplicates in bins lead to zero-count bins past the first occurrence.
- In legacy Excel, must be entered as CSE; in Excel 365 it spills normally.
- Empty `data_array` → array of zeros of the correct shape (+1 length).

### Array / spill behavior
Vertical spill of shape `(len(bins_array) + 1) × 1`. Use `TRANSPOSE` for horizontal layout.

### Sources
- https://support.microsoft.com/en-us/office/frequency-function-44e3be2b-eca0-42cd-a3f7-fd9ea898fdb9
- https://exceljet.net/functions/frequency-function

### Candidate harness cases
- `=FREQUENCY({1;2;3;4;5}, {2;4})` → `{2;2;1}` (≤2, (2,4], >4).
- `=FREQUENCY({1;"x";2;TRUE}, {1;3})` → `{1;1;0}` (text/logical ignored).
- `=FREQUENCY({1;2;3}, {})` → `{3}` (length = bins+1 = 1).

---

## GROWTH

### Vendor baseline
Excel.

### Signature
`GROWTH(known_y's, [known_x's], [new_x's], [const])`

- `known_y's` — required. Must be strictly positive.
- `known_x's` — optional. Default `{1,2,3,…}` matching `known_y's`.
- `new_x's` — optional. Default equals `known_x's`.
- `const` — optional boolean. `TRUE`/omitted: fit `y = b·m^x` normally. `FALSE`: force `b = 1`, fit `y = m^x`.

### Semantics
Fits the exponential model `y = b · m^x` (equivalently: linear regression of `ln(y)` against `x`) and returns predicted `y` values at `new_x's`. For multiple independent x-variables, `known_x's` has shape `n × k` and `new_x's` must have `k` columns.

### Edge cases & errors
- Any `known_y ≤ 0` → `#NUM!` (ln undefined).
- `known_x's` and `known_y's` length/shape mismatch → `#REF!`.
- Non-numeric inputs → `#VALUE!`.
- Degenerate (singular) design matrix → `#NUM!`.

### Array / spill behavior
Output shape matches `new_x's` (rows × 1 for a single predictor; rows of `new_x's` for multi-variable).

### Sources
- https://support.microsoft.com/en-us/office/growth-function-541a91dc-3d5e-437d-b156-21324e68b80d
- https://exceljet.net/functions/growth-function

### Candidate harness cases
- `=GROWTH({2;4;8;16}, {1;2;3;4}, {5;6})` → `{32;64}`.
- `=GROWTH({1;2;0;4}, {1;2;3;4})` → `#NUM!` (non-positive y).
- `=GROWTH({2;4;8}, {1;2;3}, {4})` → `{16}` (next term of 2^x).

---

## LINEST

### Vendor baseline
Excel.

### Signature
`LINEST(known_y's, [known_x's], [const], [stats])`

- `known_y's` — required. `n × 1` or `1 × n`.
- `known_x's` — optional. `n × k` (or matching 1-D); default `{1,…,n}`.
- `const` — optional boolean. `TRUE`/omitted: fit intercept `b`. `FALSE`: force `b = 0`.
- `stats` — optional boolean. `FALSE`/omitted: return coefficients only. `TRUE`: return the full diagnostic array.

### Semantics
Multiple-linear-regression fit of `y = m_k·x_k + … + m_1·x_1 + b` by ordinary least squares. Output coefficient row is ordered `{m_k, m_{k-1}, …, m_1, b}` — **reverse of the input x-column order**, with the intercept in the final position.

With `stats = TRUE`, returns a 5-row diagnostic array of shape `5 × (k+1)`:

| Row | Columns                                                            |
| --- | ------------------------------------------------------------------ |
| 1   | `m_k … m_1 b` (coefficients)                                       |
| 2   | `se_k … se_1 se_b` (standard errors; `se_b = #N/A` when `const=FALSE`) |
| 3   | `r²` in col 1, `se_y` in col 2; remaining cols `#N/A`              |
| 4   | `F` in col 1, `df` in col 2; remaining cols `#N/A`                 |
| 5   | `ss_reg` in col 1, `ss_resid` in col 2; remaining cols `#N/A`      |

### Edge cases & errors
- Fewer observations than parameters → `#REF!`.
- Singular / rank-deficient design matrix → engine may emit `#NUM!` or report corresponding std errors as `#N/A`; MS does not guarantee a canonical error code.
- Non-numeric in y or x → `#VALUE!`.
- `const=FALSE` forces `b=0` and its standard error column is reported as `#N/A`.

### Array / spill behavior
- `stats=FALSE`: shape `1 × (k+1)`.
- `stats=TRUE`: shape `5 × (k+1)`.

### Sources
- https://support.microsoft.com/en-us/office/linest-function-84d7d0d9-6e50-4101-977a-fa7abf772b6d
- https://exceljet.net/functions/linest-function

### Candidate harness cases
- `=LINEST({2;4;6;8}, {1;2;3;4})` → `{2, 0}` (slope=2, intercept=0).
- `=INDEX(LINEST({2;4;6;8}, {1;2;3;4}, TRUE, TRUE), 3, 1)` → `1` (r² on a perfect line).
- `=LINEST({1;2;3}, {1,2;2,4;3,6}, TRUE, FALSE)` → collinear x-columns; engine returns coefficients but diagnostics may contain `#NUM!` / `#N/A`.

---

## LOGEST

### Vendor baseline
Excel.

### Signature
`LOGEST(known_y's, [known_x's], [const], [stats])`

- Same argument semantics as `LINEST`, with `const=FALSE` forcing `b = 1` instead of `b = 0` (because the model is multiplicative).

### Semantics
Fits the exponential/multiplicative model `y = b · m_1^{x_1} · … · m_k^{x_k}` by regressing `ln(y)` on the x-columns. Returns `{m_k, …, m_1, b}` in the first row. With `stats = TRUE`, returns the same 5-row diagnostic block as `LINEST`, with statistics computed in log-space.

### Edge cases & errors
- Any `known_y ≤ 0` → `#NUM!`.
- All other error rules match `LINEST` (mismatch → `#REF!`, non-numeric → `#VALUE!`, singular design → `#NUM!`).

### Array / spill behavior
- `stats=FALSE`: `1 × (k+1)`.
- `stats=TRUE`: `5 × (k+1)`.

### Sources
- https://support.microsoft.com/en-us/office/logest-function-f27462d8-3657-4030-866b-a272c1d18b4b

### Candidate harness cases
- `=LOGEST({2;4;8;16}, {1;2;3;4})` → `{2, 1}` (m=2, b=1; i.e. y = 2^x).
- `=LOGEST({1;2;-1;4})` → `#NUM!` (non-positive y).
- `=INDEX(LOGEST({2;4;8;16}, {1;2;3;4}, TRUE, TRUE), 3, 1)` → `1` (r² ≈ 1 on a perfect exponential).

---

## MDETERM

### Vendor baseline
Excel.

### Signature
`MDETERM(array)`

- `array` — required. Must be square and entirely numeric.

### Semantics
Returns the scalar determinant. For a singular matrix, MDETERM returns a value that is either exactly `0` or, due to ~16-digit floating-point precision, a value indistinguishable from zero (e.g. `1e-16`). **It does not return `#NUM!` for singular matrices.** Callers wanting an "is invertible" test should compare `ABS(MDETERM(...)) < eps`.

### Edge cases & errors
- Non-square (rows ≠ cols) → `#VALUE!`.
- Any empty or text cell → `#VALUE!`.
- Very large matrices may emit `#NUM!` on overflow.

### Array / spill behavior
Scalar output.

### Sources
- https://support.microsoft.com/en-us/office/mdeterm-function-e7bfa857-3834-422b-b871-0ffd03717020
- https://exceljet.net/functions/mdeterm-function

### Candidate harness cases
- `=MDETERM({1,2;3,4})` → `-2`.
- `=MDETERM({1,2;2,4})` → `0` (or ≈ `1e-16`, singular — not `#NUM!`).
- `=MDETERM({1,2,3;4,5,6})` → `#VALUE!` (non-square).

---

## MINVERSE

### Vendor baseline
Excel.

### Signature
`MINVERSE(array)`

- `array` — required. Must be square, entirely numeric, and non-singular.

### Semantics
Returns the matrix inverse. `MMULT(A, MINVERSE(A))` should equal `MUNIT(N)` up to floating-point noise.

### Edge cases & errors
- Singular matrix (determinant ≈ 0) → `#NUM!`.
- Non-square or any empty/text cell → `#VALUE!`.
- Output exceeding array-size limits → `#VALUE!` (historically capped at 52×52 in legacy Excel; Excel 365 lifts this).

### Array / spill behavior
Output shape equals input shape: `n × n`.

### Sources
- https://support.microsoft.com/en-us/office/minverse-function-11f55086-adde-4c9f-8eb9-59da2d72efc6
- https://exceljet.net/functions/minverse-function

### Candidate harness cases
- `=MINVERSE({4,7;2,6})` → `{0.6,-0.7; -0.2,0.4}`.
- `=MINVERSE({1,2;2,4})` → `#NUM!` (singular).
- `=MINVERSE({1,2,3;4,5,6})` → `#VALUE!` (non-square).

---

## MMULT

### Vendor baseline
Excel.

### Signature
`MMULT(array1, array2)`

- `array1` — required. `m × k`, numeric.
- `array2` — required. `k × n`, numeric.

### Semantics
Returns the matrix product `A · B` of shape `m × n`, where `C[i,j] = Σ_l A[i,l] · B[l,j]`.

### Edge cases & errors
- `cols(array1) ≠ rows(array2)` → `#VALUE!`.
- Any empty cell or text in either input → `#VALUE!`.
- Output size exceeding legacy 5460-cell cap → `#VALUE!` (relaxed in Excel 365).

### Array / spill behavior
Output shape is exactly `rows(array1) × cols(array2)`.

### Sources
- https://support.microsoft.com/en-us/office/mmult-function-40593ed7-a3cd-4b6b-b9a3-e4ad3c7245eb
- https://exceljet.net/functions/mmult-function

### Candidate harness cases
- `=MMULT({1,2;3,4}, {5,6;7,8})` → `{19,22; 43,50}`.
- `=MMULT({1,2;3,4}, {1,2,3})` → `#VALUE!` (2 cols vs 1 row).
- `=MMULT(A, MINVERSE(A))` where `A = {4,7;2,6}` → identity (up to float noise).

---

## MUNIT

### Vendor baseline
Excel.

### Signature
`MUNIT(dimension)`

- `dimension` — required positive integer.

### Semantics
Returns the `n × n` identity matrix: `1` on the main diagonal, `0` elsewhere.

### Edge cases & errors
- `dimension ≤ 0` → `#VALUE!`.
- Non-integer `dimension` is truncated toward zero before the check.
- Non-numeric `dimension` → `#VALUE!`.

### Array / spill behavior
Output shape is exactly `dimension × dimension`.

### Sources
- https://support.microsoft.com/en-us/office/munit-function-c9fe916a-dc26-4105-997d-ba22799853a3
- https://exceljet.net/functions/munit-function

### Candidate harness cases
- `=MUNIT(3)` → `{1,0,0; 0,1,0; 0,0,1}`.
- `=MUNIT(0)` → `#VALUE!`.
- `=MMULT(MUNIT(2), {5,6;7,8})` → `{5,6; 7,8}` (identity-multiplication).

---

## PERCENTOF

### Vendor baseline
Excel. Introduced in Excel for Microsoft 365 / Excel 2024 as a companion to `GROUPBY` and `PIVOTBY`.

### Signature
`PERCENTOF(data_subset, data_all)`

- `data_subset` — required. Numeric value/range.
- `data_all` — required. Numeric value/range; the whole against which to compute the share.

### Semantics
Logically equivalent to `SUM(data_subset) / SUM(data_all)`. Returns a decimal (e.g. `0.25`), not a pre-formatted percent. Designed to be nested inside `GROUPBY`/`PIVOTBY` aggregation lists.

### Edge cases & errors
- `SUM(data_all) = 0` → `#DIV/0!`.
- Non-numeric values in either argument are treated as `0` (SUM behavior).
- Both arguments scalar is legal: `=PERCENTOF(25, 100)` → `0.25`.

### Array / spill behavior
Scalar output when called stand-alone. When used inside `GROUPBY`/`PIVOTBY` as an aggregator, it is invoked per group and participates in the host function's spill.

### Sources
- https://support.microsoft.com/en-us/office/percentof-function-7c66da0a-ac30-45d0-bfc7-834a8bd7c962

### Candidate harness cases
- `=PERCENTOF(250, 1000)` → `0.25`.
- `=PERCENTOF({1;2;3}, {1;2;3;4})` → `6/10 = 0.6`.
- `=PERCENTOF(5, 0)` → `#DIV/0!`.

---

## RANDARRAY

### Vendor baseline
Excel.

### Signature
`RANDARRAY([rows], [columns], [min], [max], [whole_number])`

- `rows` — optional, default `1`.
- `columns` — optional, default `1`.
- `min` — optional, default `0`.
- `max` — optional, default `1`.
- `whole_number` — optional boolean, default `FALSE`. `TRUE` → integer results, inclusive on both ends.

### Semantics
Returns a `rows × columns` spill of random numbers drawn uniformly in `[min, max]` (continuous mode) or from the integer range `{min, min+1, …, max}` (discrete mode when `whole_number = TRUE`). **Volatile**: recalculates on every workbook recalculation.

### Edge cases & errors
- `min > max` → `#VALUE!`.
- `rows < 1` or `columns < 1` → `#VALUE!` / `#CALC!`.
- Non-integer `rows`/`columns` are truncated.
- With `whole_number = TRUE`, non-integer `min`/`max` are truncated (implementation-defined).

### Array / spill behavior
Output shape is exactly `rows × columns`. The harness must tolerate volatility — assertions should check range membership and shape, not specific values.

### Sources
- https://support.microsoft.com/en-us/office/randarray-function-21261e55-3bec-4885-86a6-8b0a47fd4d33

### Candidate harness cases
- `=RANDARRAY(3, 2)` → a `3×2` array; every cell in `[0, 1)`.
- `=RANDARRAY(2, 2, 1, 10, TRUE)` → integer cells in `{1,…,10}`.
- `=RANDARRAY(1, 1, 5, 1)` → `#VALUE!` (min > max).

---

## SORTN

### Vendor baseline
Google baseline. (Excel has no `SORTN`; approximations use `TAKE(SORT(...), n)`.)

### Signature
`SORTN(range, [n], [display_ties_mode], [sort_column1, is_ascending1], ...)`

- `range` — required.
- `n` — optional, default `1`. Number of top rows to return.
- `display_ties_mode` — optional, default `0`. See below.
- `sort_columnX, is_ascendingX` — optional pairs. Column reference/index and sort direction.

### Semantics
Sorts `range` by the given sort keys and returns the first `n` rows. Tie handling is controlled by `display_ties_mode`:

| Mode | Behavior                                                                |
| ---- | ----------------------------------------------------------------------- |
| 0    | Show at most `n` rows (ties at the boundary are truncated arbitrarily). |
| 1    | Show `n` rows plus any additional rows that tie the `n`-th row.         |
| 2    | Remove duplicates (by full row) first, then return top `n`.             |
| 3    | Show top `n` **distinct** rows, including all duplicates of those rows. |

### Edge cases & errors
- `n < 0` → `#NUM!`.
- `n ≥ rows(range)` → entire sorted range returned.
- `display_ties_mode ∉ {0,1,2,3}` → `#NUM!` / "Invalid argument".
- Invalid `sort_columnX` (out of range or 0) → `#VALUE!`.

### Array / spill behavior
Spill shape `≤ n × cols(range)` under modes 0 and 2; can exceed `n` rows under modes 1 and 3.

### Sources
- https://support.google.com/docs/answer/7354624

### Candidate harness cases
- `=SORTN({5;3;8;1;4}, 2)` → `{1;3}` (ascending by only column).
- `=SORTN({5;3;8;5;4}, 2, 1, 1, TRUE)` → `{3;4}` (top-2 with no ties at boundary).
- `=SORTN({5;5;5;4;3}, 1, 1, 1, TRUE)` → `{3;4;5;5;5}` is wrong — boundary ties are at row 1 (`3`); mode 1 with n=1 returns `{3}`. `=SORTN({3;3;4;5}, 1, 1, 1, TRUE)` → `{3;3}` (n=1 plus tie).

---

## SUMPRODUCT

### Vendor baseline
Excel.

### Signature
`SUMPRODUCT(array1, [array2], ...)`

- `array1` — required.
- `array2, ...` — optional. All must have identical shape to `array1`.

### Semantics
Computes the element-wise product across all supplied arrays and returns the scalar sum of those products: `Σ_i (a1[i] · a2[i] · … · ak[i])`. With a single argument, reduces to `SUM(array1)`.

### Edge cases & errors
- Any array of different shape → `#VALUE!`. SUMPRODUCT does **not** broadcast a scalar column/row against a 2-D array the way Excel 365 dynamic arrays do; shapes must match exactly.
- Text or empty cells are treated as `0` (not propagated as errors).
- Error values inside any array propagate: any `#DIV/0!` etc. → same error.

### Array / spill behavior
Scalar output — not a spilling function. Widely used as a pre-dynamic-array idiom for array math.

### Sources
- https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e
- https://exceljet.net/functions/sumproduct-function

### Candidate harness cases
- `=SUMPRODUCT({1,2,3}, {4,5,6})` → `1·4 + 2·5 + 3·6 = 32`.
- `=SUMPRODUCT({1;2;3}, {1,2,3})` → `#VALUE!` (3×1 vs 1×3 shape mismatch).
- `=SUMPRODUCT(({1;2;3}>1) * {10;20;30})` → `50` (boolean-mask idiom).

---

## SUMX2MY2

### Vendor baseline
Excel.

### Signature
`SUMX2MY2(array_x, array_y)`

### Semantics
Returns `Σ (xᵢ² − yᵢ²)`. The "m" abbreviates "minus".

### Edge cases & errors
- Arrays of different sizes → `#N/A`.
- Empty cells and text are skipped for that pair; zeros count.
- Error values propagate.

### Array / spill behavior
Scalar output.

### Sources
- https://support.microsoft.com/en-us/office/sumx2my2-function-9e599cc5-5399-48e9-a5e0-e37812dfa3e9

### Candidate harness cases
- `=SUMX2MY2({0,1}, {1,2})` → `-4`.
- `=SUMX2MY2({1;2;3}, {1;2})` → `#N/A` (size mismatch).
- `=SUMX2MY2({3,4}, {0,0})` → `25`.

---

## SUMX2PY2

### Vendor baseline
Excel.

### Signature
`SUMX2PY2(array_x, array_y)`

### Semantics
Returns `Σ (xᵢ² + yᵢ²)`. The "p" abbreviates "plus".

### Edge cases & errors
- Arrays of different sizes → `#N/A`.
- Text/empty-pair skipping and error propagation as per `SUMX2MY2`.

### Array / spill behavior
Scalar output.

### Sources
- https://support.microsoft.com/en-us/office/sumx2py2-function-826b60b4-0aa2-4e5e-81d2-be704d3d786f

### Candidate harness cases
- `=SUMX2PY2({1,2,3}, {1,2,3})` → `28`.
- `=SUMX2PY2({3,4}, {0,0})` → `25`.
- `=SUMX2PY2({1,2}, {1,2,3})` → `#N/A`.

---

## SUMXMY2

### Vendor baseline
Excel.

### Signature
`SUMXMY2(array_x, array_y)`

### Semantics
Returns `Σ (xᵢ − yᵢ)²`. The "m" abbreviates "minus" (squared difference).

### Edge cases & errors
- Arrays of different sizes → `#N/A`.
- Text/empty-pair skipping and error propagation as per `SUMX2MY2`.

### Array / spill behavior
Scalar output.

### Sources
- https://support.microsoft.com/en-us/office/sumxmy2-function-9d144ac1-4d79-43de-b524-e2ecee23b299

### Candidate harness cases
- `=SUMXMY2({0,1}, {1,2})` → `2`.
- `=SUMXMY2({1,2,3}, {1,2,3})` → `0`.
- `=SUMXMY2({1}, {1,2})` → `#N/A`.

---

## TREND

### Vendor baseline
Excel.

### Signature
`TREND(known_y's, [known_x's], [new_x's], [const])`

- `known_y's` — required.
- `known_x's` — optional. Default `{1,2,…,n}`.
- `new_x's` — optional. Default equals `known_x's`.
- `const` — optional boolean. `TRUE`/omitted: normal intercept. `FALSE`: force `b = 0`.

### Semantics
Fits the linear model `y = m_k·x_k + … + m_1·x_1 + b` (ordinary least squares, as in `LINEST`) and returns predicted `y` values at `new_x's`. For multi-variable regression, each row of `new_x's` is one prediction point.

### Edge cases & errors
- `known_x's` and `known_y's` shape mismatch → `#REF!`.
- `new_x's` column count differs from `known_x's` column count → `#REF!`.
- Non-numeric inputs → `#VALUE!`.
- Singular design matrix → `#NUM!` (or `#N/A` in diagnostic rows if embedded).

### Array / spill behavior
Output shape matches `new_x's`: `rows(new_x's) × 1` for single-variable; `rows(new_x's) × 1` for multi-variable.

### Sources
- https://support.microsoft.com/en-us/office/trend-function-e2f135f0-8827-4096-9873-9a7cf7b51ef1

### Candidate harness cases
- `=TREND({2;4;6;8}, {1;2;3;4}, {5;6})` → `{10;12}`.
- `=TREND({1;3;5;7}, {1;2;3;4})` → `{1;3;5;7}` (fits data, no new x).
- `=TREND({1;2;3}, {1;2;3;4})` → `#REF!` (length mismatch).

---

## TRIMRANGE

### Vendor baseline
Excel (Microsoft 365, released alongside the RANGETRIM `.` operator). This entry documents only the function form; the `.` operator is out of scope for this batch.

### Signature
`TRIMRANGE(range, [trim_rows], [trim_cols])`

- `range` — required.
- `trim_rows` — optional. `0` = none, `1` = leading only, `2` = trailing only, `3` = both (default).
- `trim_cols` — optional. Same codes and default as `trim_rows`.

### Semantics
Scans inward from the edges of `range` and removes blank rows/columns on the leading and/or trailing sides as specified. **Interior blanks are preserved.** The returned array is a proper sub-rectangle of `range`, so downstream spill dimensions shrink dynamically as the source data shrinks.

### Edge cases & errors
- `range` entirely blank → `#REF!` ("no data to trim").
- `trim_rows` / `trim_cols` not in `{0,1,2,3}` → `#VALUE!`.
- Does not work with 3-D references → `#VALUE!` / `#REF!`.
- Cells containing only empty strings (`""`) are treated as non-blank by `TRIMRANGE` (Excel semantics: a formula-produced `""` is a value, not a true blank).

### Array / spill behavior
Output shape is the trimmed sub-rectangle, preserving relative ordering. Never exceeds the input's dimensions.

### Sources
- https://support.microsoft.com/en-us/office/trimrange-function-d7812248-3bc5-4c6b-901c-1afa9564f999
- https://exceljet.net/functions/trimrange-function

### Candidate harness cases
- `=TRIMRANGE({"","a","b","","";"","c","","",""})` → `{"a","b","";"c","",""}` with blank *edges* removed but interior blanks kept (exact shape depends on input; assertion is on edge-only trimming).
- `=TRIMRANGE(A1:D5)` where data only occupies `A1:B3` → spills as the `3 × 2` sub-array.
- `=TRIMRANGE(A1:D5)` where `A1:D5` is entirely empty → `#REF!`.

---

## Cross-function notes

- **Mixed vendor surface.** Four functions (`ARRAYFORMULA`, `ARRAY_CONSTRAIN`, `FLATTEN`, `SORTN`) have no Microsoft documentation and must be specified against Google Sheets semantics; `ARRAY_CONSTRAIN` and `FLATTEN` now ship, but all four still belong to a Google-compat profile rather than the pure Excel baseline.
- **Shape-critical functions.** `FREQUENCY` (`len(bins)+1`), `LINEST` / `LOGEST` (`5 × (k+1)` with `stats=TRUE`), `MUNIT` (`n × n`), `EXPAND` / `RANDARRAY` (`rows × cols`) have deterministic output shapes independent of the data values — these make the strongest harness assertions.
- **Volatility.** `RANDARRAY` is the only volatile function in the batch; any recalculation-based harness must check "shape + range membership", not literal equality.
- **Error-code polymorphism.** Shape mismatches surface as `#VALUE!` for `MMULT` / `EXPAND` / `SUMPRODUCT`, but as `#N/A` for `SUMX2MY2` / `SUMX2PY2` / `SUMXMY2` and as `#REF!` for `TREND` / `GROWTH`. The harness must pin each exact error code, not just "is-error".
- **Ambiguity flagged in sources.** MS documentation for `MDETERM` does not explicitly promise a specific error on singular matrices — it states only that the determinant is calculated to ~16-digit precision. We specify "returns `0` or a value indistinguishable from `0`"; a strict-parity harness case may need tolerance. Similarly, `LINEST`/`LOGEST` behavior on a rank-deficient design matrix is not fully pinned by MS docs; expect either `#NUM!` or `#N/A` in the standard-error row.
