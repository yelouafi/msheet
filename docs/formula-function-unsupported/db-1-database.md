# DB-1 — Database (D*) Aggregation over Criteria Range (Unsupported)

Historical note: this batch has since shipped in the engine. Current implementation evidence lives in [batch-29-database.md](../formula-function-conformity-audit/batch-29-database.md); keep this file only as archived vendor-contract research.

This document is a forward-looking specification for Excel's Database family of functions (the "D*" functions) that was originally assembled before implementation. The entire batch shares a single calling contract — `D<Agg>(database, field, criteria)` — so the interesting design surface is the shared criteria-range machinery (wildcards, comparison operators, computed criteria) plus per-aggregate semantics. We therefore capture the shared contract once, then describe each aggregate's variation.

Vendor baseline for every function below is **Microsoft Excel**; Google Sheets follows the same contract and is noted only where it diverges.

## Shared contract

Every D* function takes three arguments with identical meaning:

| Argument | Meaning |
| --- | --- |
| `database` | A labeled table: the **first row is headers**, subsequent rows are records. Must be a rectangular range. |
| `field` | Either (a) a **column-header string** (case-insensitive match against the header row), OR (b) a **1-based column index integer** into the database's columns. Anything else must error. |
| `criteria` | A labeled range whose **header row(s) reference database headers**. Each non-header row describes a conjunction; multiple rows are disjoined. |

### Criteria range rules

- **Headers**: the first row of `criteria` must contain header names that match (a subset of) the `database` headers. Headers are matched case-insensitively by string.
- **AND within a row**: two criteria cells in the same row, under different header columns, must both match (intersection).
- **OR across rows**: two criteria rows are independent; a record matches if any single row matches.
- **Empty cell** in a criteria row means "no constraint on this column for this row". An entirely empty row (just the header present) matches every record, so a `criteria` region with a blank second row degenerates to "all rows".
- **Value criterion**: a literal value in a criteria cell means equality (case-insensitive for text, exact for numbers). For text, Excel treats `"foo"` as "begins with foo" unless the cell contains a comparison operator — see the wildcards note below.
- **Wildcards** (`*`, `?`) and the literal-escape `~` are honored in text criteria.
- **Comparison operators**: a criterion starting with `=`, `<>`, `<`, `<=`, `>`, `>=` parses the remainder as the comparand (e.g. `>10`, `<>""`, `>=2024-01-01`). `<>""` means "non-empty"; `=""` means "empty".
- **Computed / formula criteria**: a criterion may be a formula that evaluates to `TRUE`/`FALSE`. The formula's column header in the criteria range must differ from any real database header (or be blank), and the formula must reference the **first data row** of the database using relative references (which Excel then iterates across records). References to cells outside the database should be absolute.
- **Placement**: criteria range must not overlap the database. (This is a workbook-layout caveat in MS docs, not a per-evaluation error.)

### No-match behavior

- DGET: **`#VALUE!`** when zero records match; **`#NUM!`** when more than one record matches.
- All other D* aggregates: `0` when no records match (including DMAX/DMIN, which deviate from MAX/MIN's handling of empty ranges).
- DSTDEV / DSTDEVP / DVAR / DVARP: with zero matches, Excel returns `#DIV/0!` (no sample to compute from) per observed behavior; MS docs do not enumerate this contract explicitly.
- Non-numeric values in the selected field are **skipped** by numeric aggregates (DSUM, DAVERAGE, DMAX, DMIN, DPRODUCT, DSTDEV*, DVAR*). DCOUNT is the explicit "count of numeric matches" flavor; DCOUNTA is the "count of non-empty matches" flavor.

### Array / spill behavior

MS docs are silent on dynamic-array behavior for every D* function. All aggregates return a scalar; DGET is by definition scalar (it returns a single field of a single record). None of these functions should spill; when called in array context they should broadcast as a scalar.

## Summary table

| Function | Vendor Baseline | One-line Summary | Primary Source |
| --- | --- | --- | --- |
| DAVERAGE | Excel | Mean of a field over records matching criteria | [MS DAVERAGE](https://support.microsoft.com/en-us/office/daverage-function-a6a2d5ac-4b4b-48cd-a1d8-7b37834e5aee) |
| DCOUNT | Excel | Count of **numeric** cells in a field over matches | [MS DCOUNT](https://support.microsoft.com/en-us/office/dcount-function-c1fc7b93-fb0d-4d8d-97db-8d5f076eaeb1) |
| DCOUNTA | Excel | Count of **non-empty** cells in a field over matches | [MS DCOUNTA](https://support.microsoft.com/en-us/office/dcounta-function-00232a6d-5a66-4a01-a25b-c1653fda1244) |
| DGET | Excel | Extract the single matching record's field (`#VALUE!` / `#NUM!` otherwise) | [MS DGET](https://support.microsoft.com/en-us/office/dget-function-455568bf-4eef-45f7-90f0-ec250d00892e) |
| DMAX | Excel | Maximum of a field over matches | [MS DMAX](https://support.microsoft.com/en-us/office/dmax-function-f4e8209d-8958-4c3d-a1ee-6351665d41c2) |
| DMIN | Excel | Minimum of a field over matches | [MS DMIN](https://support.microsoft.com/en-us/office/dmin-function-4ae6f1d9-1f26-40f1-a783-6dc3680192a3) |
| DPRODUCT | Excel | Product of a field over matches | [MS DPRODUCT](https://support.microsoft.com/en-us/office/dproduct-function-4f96b13e-d49c-47a7-b769-22f6d017cb31) |
| DSTDEV | Excel | **Sample** std. dev. (divisor `n-1`) of a field over matches | [MS DSTDEV](https://support.microsoft.com/en-us/office/dstdev-function-026b8c73-616d-4b5e-b072-241871c4ab96) |
| DSTDEVP | Excel | **Population** std. dev. (divisor `n`) of a field over matches | [MS DSTDEVP](https://support.microsoft.com/en-us/office/dstdevp-function-04b78995-da03-4813-bbd9-d74fd0f5d94b) |
| DSUM | Excel | Sum of a field over matches | [MS DSUM](https://support.microsoft.com/en-us/office/dsum-function-53181285-0c4b-4f5a-aaa3-529a322be41b) |
| DVAR | Excel | **Sample** variance (divisor `n-1`) of a field over matches | [MS DVAR](https://support.microsoft.com/en-us/office/dvar-function-d6747ca9-99c7-48bb-996e-9d7af00f3ed1) |
| DVARP | Excel | **Population** variance (divisor `n`) of a field over matches | [MS DVARP](https://support.microsoft.com/en-us/office/dvarp-function-eb0ba387-9cb7-45c8-81e9-0394912502fc) |

### Shared sample database for harness cases

Harness cases below reference this 7-row "orchard" database at `A1:E8`, with a 3-row criteria block built at `G1:K3`. Each case specifies only the criteria cells that are populated; other criteria cells are blank.

Database (`A1:E8`):

| `Tree` (A) | `Height` (B) | `Age` (C) | `Yield` (D) | `Profit` (E) |
| --- | --- | --- | --- | --- |
| Apple | 18 | 20 | 14 | 105.00 |
| Pear | 12 | 12 | 10 | 96.00 |
| Cherry | 13 | 14 | 9 | 105.00 |
| Apple | 14 | 15 | 10 | 75.00 |
| Pear | 9 | 8 | 8 | 76.80 |
| Apple | 8 | 9 | 6 | 45.00 |
| Apple | 16 | 20 | 12 | 80.00 |

---

## DAVERAGE

### Vendor baseline
Excel.

### Signature
`DAVERAGE(database, field, criteria)`

### Semantics
Arithmetic mean of the numeric values in `field` across every record of `database` that matches `criteria`. Non-numeric cells in `field` are ignored (not counted into either numerator or denominator).

### Edge cases & errors
- No matching records → `0` (an Excel quirk inherited from "empty aggregate"; contrast ordinary `AVERAGE` which returns `#DIV/0!`).
- `field` resolves to a non-existent header or an out-of-range 1-based index → `#VALUE!`.
- Criteria row containing only empty cells under real headers = "match everything".
- Wildcards and comparison operators live in the criteria value, not in the header.

### Array / spill behavior
Scalar. Docs silent on dynamic-array behavior.

### Sources
- [MS DAVERAGE](https://support.microsoft.com/en-us/office/daverage-function-a6a2d5ac-4b4b-48cd-a1d8-7b37834e5aee)

### Candidate harness case
Criteria `G1:G2` = `Tree` / `Apple`. Formula:

```
=DAVERAGE(A1:E8, "Yield", G1:G2)
```

Expected: `(14 + 10 + 6 + 12) / 4 = 10.5`.

---

## DCOUNT

### Vendor baseline
Excel.

### Signature
`DCOUNT(database, field, criteria)`. `field` is formally "required" in MS docs but, in practice, omitting it (or passing the empty string) counts all matching records regardless of numeric content — harness cases should cover both forms.

### Semantics
Count of cells in `field` that (a) belong to records matching `criteria` and (b) contain a **number**. Text, empty cells, and errors in `field` are excluded from the count.

### Edge cases & errors
- No matching records → `0`.
- Invalid `field` → `#VALUE!`.
- `DCOUNT(db, , criteria)` behaves like "count matching records" — distinct from `DCOUNTA(db, , criteria)` when optional-field handling matters (MS docs note the field is optional in practice).

### Array / spill behavior
Scalar.

### Sources
- [MS DCOUNT](https://support.microsoft.com/en-us/office/dcount-function-c1fc7b93-fb0d-4d8d-97db-8d5f076eaeb1)

### Candidate harness case
Criteria `G1:H2` = headers `Tree` / `Height`, row = `Apple` / `>10`. Formula:

```
=DCOUNT(A1:E8, "Age", G1:H2)
```

Expected: `3` (Apple records with Height>10 are rows 1, 4, 7; all three have numeric `Age`).

---

## DCOUNTA

### Vendor baseline
Excel.

### Signature
`DCOUNTA(database, field, criteria)`. Like DCOUNT, `field` is effectively optional.

### Semantics
Count of cells in `field` that are **non-empty** among the records matching `criteria`. Text counts; empty (truly blank) cells don't. Errors in the field are typically counted as non-empty.

### Edge cases & errors
- No matching records → `0`.
- Invalid `field` → `#VALUE!`.
- The distinction from DCOUNT is load-bearing: text entries in a mostly-numeric column shift the two counts apart.

### Array / spill behavior
Scalar.

### Sources
- [MS DCOUNTA](https://support.microsoft.com/en-us/office/dcounta-function-00232a6d-5a66-4a01-a25b-c1653fda1244)

### Candidate harness case
Criteria `G1:G2` = `Tree` / `Apple`. Formula:

```
=DCOUNTA(A1:E8, "Tree", G1:G2)
```

Expected: `4` (every Apple row has a non-empty `Tree` cell).

---

## DGET

### Vendor baseline
Excel.

### Signature
`DGET(database, field, criteria)`

### Semantics
Returns the scalar value of `field` for the **single** record matching `criteria`. DGET is the only D* function that does not reduce a multi-record selection to an aggregate — it requires exactly one match.

### Edge cases & errors
- Zero matching records → `#VALUE!`.
- Two or more matching records → `#NUM!`.
- Invalid `field` → `#VALUE!`.
- The multi-match `#NUM!` contract is distinctive across Excel functions and must be tested explicitly.

### Array / spill behavior
Always scalar. Does not spill regardless of how many records match (on multi-match it errors rather than spilling).

### Sources
- [MS DGET](https://support.microsoft.com/en-us/office/dget-function-455568bf-4eef-45f7-90f0-ec250d00892e)

### Candidate harness cases
1. **Single match (happy path).** Criteria `G1:H2` = `Tree` / `Height`, row = `Pear` / `12`. Formula:

   ```
   =DGET(A1:E8, "Profit", G1:H2)
   ```

   Expected: `96.00`.

2. **Multi-match → `#NUM!`.** Criteria `G1:G2` = `Tree` / `Apple` (matches four rows). Formula:

   ```
   =DGET(A1:E8, "Profit", G1:G2)
   ```

   Expected: `#NUM!`.

3. **No match → `#VALUE!`.** Criteria `G1:G2` = `Tree` / `Plum`. Formula:

   ```
   =DGET(A1:E8, "Profit", G1:G2)
   ```

   Expected: `#VALUE!`.

---

## DMAX

### Vendor baseline
Excel.

### Signature
`DMAX(database, field, criteria)`

### Semantics
Maximum numeric value in `field` among records matching `criteria`. Non-numeric cells in the field are ignored.

### Edge cases & errors
- No matching records → `0` (unlike `MAX` of an empty set, which returns `0` only when the whole range is empty; behavior is the same here).
- Invalid `field` → `#VALUE!`.

### Array / spill behavior
Scalar.

### Sources
- [MS DMAX](https://support.microsoft.com/en-us/office/dmax-function-f4e8209d-8958-4c3d-a1ee-6351665d41c2)

### Candidate harness case
Use wildcard + comparison criteria: `G1:H2` = `Tree` / `Height`, row = `A*` / `>=14`. Formula:

```
=DMAX(A1:E8, "Profit", G1:H2)
```

Expected: `105.00` (Apple rows with Height≥14 are Height 18 → Profit 105, Height 14 → Profit 75, Height 16 → Profit 80; max = 105).

---

## DMIN

### Vendor baseline
Excel.

### Signature
`DMIN(database, field, criteria)`

### Semantics
Minimum numeric value in `field` among records matching `criteria`.

### Edge cases & errors
- No matching records → `0`.
- Invalid `field` → `#VALUE!`.

### Array / spill behavior
Scalar.

### Sources
- [MS DMIN](https://support.microsoft.com/en-us/office/dmin-function-4ae6f1d9-1f26-40f1-a783-6dc3680192a3)

### Candidate harness case
Criteria `G1:G2` = `Tree` / `Apple`. Formula:

```
=DMIN(A1:E8, "Profit", G1:G2)
```

Expected: `45.00` (the four Apple profits are 105, 75, 45, 80).

---

## DPRODUCT

### Vendor baseline
Excel.

### Signature
`DPRODUCT(database, field, criteria)`

### Semantics
Product of the numeric values in `field` across records matching `criteria`.

### Edge cases & errors
- No matching records → `0` (note: not `1`; this is the documented Excel behavior — a zero-matches product is `0`, not the empty-product identity).
- Invalid `field` → `#VALUE!`.
- Non-numeric cells in the field are skipped.

### Array / spill behavior
Scalar.

### Sources
- [MS DPRODUCT](https://support.microsoft.com/en-us/office/dproduct-function-4f96b13e-d49c-47a7-b769-22f6d017cb31)

### Candidate harness case
Criteria `G1:G2` = `Tree` / `Pear` (matches two rows: Yield 10 and Yield 8). Formula:

```
=DPRODUCT(A1:E8, "Yield", G1:G2)
```

Expected: `80`.

---

## DSTDEV

### Vendor baseline
Excel.

### Signature
`DSTDEV(database, field, criteria)`

### Semantics
**Sample** standard deviation (divisor `n-1`) of the numeric values in `field` across records matching `criteria`. I.e. treats the matched rows as a sample of a larger population and estimates the population standard deviation.

### Edge cases & errors
- Fewer than 2 matching numeric records → `#DIV/0!` (sample divisor `n-1` is undefined at `n<2`).
- Invalid `field` → `#VALUE!`.
- Distinct from `DSTDEVP` by the divisor only.

### Array / spill behavior
Scalar.

### Sources
- [MS DSTDEV](https://support.microsoft.com/en-us/office/dstdev-function-026b8c73-616d-4b5e-b072-241871c4ab96)

### Candidate harness case
Criteria `G1:G2` = `Tree` / `Apple` (Yields 14, 10, 6, 12; mean = 10.5). Formula:

```
=DSTDEV(A1:E8, "Yield", G1:G2)
```

Expected: `SQRT(((14-10.5)^2 + (10-10.5)^2 + (6-10.5)^2 + (12-10.5)^2) / 3)` ≈ `3.41565` (divisor `n-1 = 3`).

---

## DSTDEVP

### Vendor baseline
Excel.

### Signature
`DSTDEVP(database, field, criteria)`

### Semantics
**Population** standard deviation (divisor `n`) of the numeric values in `field` across records matching `criteria`. Treats the matched rows as the entire population.

### Edge cases & errors
- Zero matching numeric records → `#DIV/0!`.
- `n=1` is defined: result is `0`.
- Invalid `field` → `#VALUE!`.

### Array / spill behavior
Scalar.

### Sources
- [MS DSTDEVP](https://support.microsoft.com/en-us/office/dstdevp-function-04b78995-da03-4813-bbd9-d74fd0f5d94b)

### Candidate harness case
Criteria `G1:G2` = `Tree` / `Apple` (same data as DSTDEV). Formula:

```
=DSTDEVP(A1:E8, "Yield", G1:G2)
```

Expected: `SQRT((12.25 + 0.25 + 20.25 + 2.25) / 4) = SQRT(8.75)` ≈ `2.95804` (divisor `n = 4`). Pair with the DSTDEV case above to assert the `n` vs `n-1` distinction.

---

## DSUM

### Vendor baseline
Excel.

### Signature
`DSUM(database, field, criteria)`

### Semantics
Sum of the numeric values in `field` across records matching `criteria`.

### Edge cases & errors
- No matching records → `0`.
- Invalid `field` → `#VALUE!`.
- Non-numeric cells in the field are skipped.

### Array / spill behavior
Scalar.

### Sources
- [MS DSUM](https://support.microsoft.com/en-us/office/dsum-function-53181285-0c4b-4f5a-aaa3-529a322be41b)

### Candidate harness case
Use a comparison criterion only: `G1:G2` = `Height` / `>=14`. Formula:

```
=DSUM(A1:E8, "Profit", G1:G2)
```

Expected: `105 + 75 + 80 = 260` (rows with Height ≥ 14 are Apple-18, Apple-14, Apple-16).

---

## DVAR

### Vendor baseline
Excel.

### Signature
`DVAR(database, field, criteria)`

### Semantics
**Sample** variance (divisor `n-1`) of the numeric values in `field` across records matching `criteria`.

### Edge cases & errors
- Fewer than 2 matching numeric records → `#DIV/0!`.
- Invalid `field` → `#VALUE!`.
- Relationship to DSTDEV: `DSTDEV = SQRT(DVAR)`.

### Array / spill behavior
Scalar.

### Sources
- [MS DVAR](https://support.microsoft.com/en-us/office/dvar-function-d6747ca9-99c7-48bb-996e-9d7af00f3ed1)

### Candidate harness case
Criteria `G1:G2` = `Tree` / `Apple`. Formula:

```
=DVAR(A1:E8, "Yield", G1:G2)
```

Expected: `(12.25 + 0.25 + 20.25 + 2.25) / 3` ≈ `11.66667`.

---

## DVARP

### Vendor baseline
Excel.

### Signature
`DVARP(database, field, criteria)`

### Semantics
**Population** variance (divisor `n`) of the numeric values in `field` across records matching `criteria`.

### Edge cases & errors
- Zero matching numeric records → `#DIV/0!`.
- `n=1` is defined: result is `0`.
- Invalid `field` → `#VALUE!`.
- Relationship to DSTDEVP: `DSTDEVP = SQRT(DVARP)`.

### Array / spill behavior
Scalar.

### Sources
- [MS DVARP](https://support.microsoft.com/en-us/office/dvarp-function-eb0ba387-9cb7-45c8-81e9-0394912502fc)

### Candidate harness case
Criteria `G1:G2` = `Tree` / `Apple`. Formula:

```
=DVARP(A1:E8, "Yield", G1:G2)
```

Expected: `(12.25 + 0.25 + 20.25 + 2.25) / 4 = 8.75`. Pair with DVAR above to assert the `n` vs `n-1` distinction.
