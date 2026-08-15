# REF/INFO/LAMBDA — Lookup & Reference, Information, and LAMBDA (Unsupported)

Historical note: parts of this batch have since shipped. Current implementation evidence for `LOOKUP` and `FORMULATEXT` lives in [batch-19-lookup-formula-text.md](../formula-function-conformity-audit/batch-19-lookup-formula-text.md), while `GETPIVOTDATA` shipped with PivotTables Slice 5A. This file remains useful as archived vendor research for the still-open host-coupled and service-coupled tail.

This document specifies the vendor-baseline behavior of 21 Excel / Google Sheets functions
across three categories — **Lookup & Reference**, **Logical (LAMBDA family)**, and
**Information** — from the pre-implementation research snapshot. It is
forward-looking source material: each entry captures signature, semantics, error contracts,
array/spill behavior, and 1–3 candidate harness formulas so that future conformity-harness
cases can be generated consistently.

Several of these functions are **host- or UI-coupled**: they depend on workbook state,
rendering metadata, or external services beyond raw cell values. Those are flagged
explicitly below because they are **not roadmap-feasible** inside a headless engine
without host integration:

- `CELL` — depends on cell format/color/width metadata and workbook filename.
- `INFO` — depends on OS/environment and Excel build.
- `SHEETS` — depends on workbook shape (sheet count, hidden sheets).
- `STOCKHISTORY` — external market-data service; Microsoft-365-only.
- `RTD` — requires a registered COM automation server; effectively **not harness-testable**
  in a headless engine at all.

---

## Summary table

| Function      | Vendor Baseline  | One-line Summary                                                                                | Primary Source |
|---------------|------------------|-------------------------------------------------------------------------------------------------|----------------|
| ADDRESS       | Excel            | Builds a cell-address text from (row, col, abs_num, a1, sheet_text).                            | MS             |
| AREAS         | Excel            | Counts the number of disjoint areas inside a reference expression.                              | MS             |
| FORMULATEXT   | Excel            | Returns the formula text of a referenced cell as a string; host-coupled.                        | MS             |
| GETPIVOTDATA  | Excel            | Reads a value from a PivotTable by field/item; host-coupled.                                    | MS             |
| GROUPBY       | Excel (2024+)    | Dynamic-array grouping and aggregation over a range; spills a summary table.                    | MS             |
| INDIRECT      | Excel            | Resolves a text string to a reference (A1 or R1C1).                                             | MS             |
| LOOKUP        | Excel            | Vector/array lookup into a sorted series; returns the value at the last-≤-match position.       | MS             |
| OFFSET        | Excel            | Returns a reference offset from a base by rows/cols with optional height/width; volatile.       | MS             |
| PIVOTBY       | Excel (2024+)    | Dynamic-array two-axis pivot / aggregation; spills a pivot-shaped table.                        | MS             |
| RTD           | Excel            | Real-time-data bridge to a registered COM automation server; not harness-testable headless.     | MS             |
| LAMBDA        | Excel            | Defines an inline or Name-Manager-reusable parametric function.                                 | MS             |
| CELL          | Excel            | Returns metadata about a cell by info_type; host-coupled.                                       | MS             |
| ERROR.TYPE    | Excel            | Maps a spreadsheet error value to its integer code (1..8).                                      | MS             |
| INFO          | Excel            | Returns environment/OS/Excel metadata by info_type; host-coupled.                               | MS             |
| ISDATE        | Google baseline  | Returns TRUE when a value parses as a valid date.                                               | Google         |
| ISEMAIL       | Google baseline  | Returns TRUE when a value matches a standard email format.                                      | Google         |
| ISFORMULA     | Excel            | Returns TRUE when a referenced cell contains a formula; host-coupled (cell source).             | MS             |
| ISOMITTED     | Excel            | Inside a LAMBDA, returns TRUE if a parameter was omitted by the caller.                         | MS             |
| ISREF         | Excel            | Returns TRUE when the argument is a reference value.                                            | MS             |
| SHEETS        | Excel            | Returns the number of sheets in a reference (or workbook-wide when omitted); host-coupled.      | MS             |
| STOCKHISTORY  | Excel (M365)     | Fetches historical market data for a ticker; external data service.                             | MS             |

---

## Lookup & Reference

### ADDRESS

- **Vendor baseline**: Excel.
- **Signature**: `ADDRESS(row_num, column_num, [abs_num], [a1], [sheet_text])`.
  - `row_num` (required), `column_num` (required): positive integers.
  - `abs_num` (optional, default `1`): reference-type flag, valid values `1..4`.
  - `a1` (optional, default `TRUE`): `TRUE` → A1 style; `FALSE` → R1C1 style.
  - `sheet_text` (optional): sheet name to prefix; omitted → no sheet prefix.
- **Semantics**:
  - Returns a **text** address (not a reference).
  - `abs_num` mapping:

    | `abs_num` | Row   | Column | Example A1 result for (2, 3) |
    |-----------|-------|--------|------------------------------|
    | `1`       | abs   | abs    | `$C$2`                       |
    | `2`       | abs   | rel    | `C$2`                        |
    | `3`       | rel   | abs    | `$C2`                        |
    | `4`       | rel   | rel    | `C2`                         |

  - With `a1 = FALSE`: returns `R{row}C{col}` style, with absolute rows/cols rendered as
    `R2C3`, and relative rows/cols rendered as `R[2]C[3]`.
  - With `sheet_text`: prefixes result as `{sheet_text}!{addr}`; the sheet name is quoted
    by the host when it contains spaces.
- **Edge cases & errors**:
  - `row_num <= 0` or `column_num <= 0` → `#VALUE!`.
  - `abs_num` not in `1..4` → `#VALUE!`.
  - Column beyond 16,384 (XFD) → `#VALUE!` in A1 style.
  - Non-numeric `row_num` / `column_num` that cannot be coerced → `#VALUE!`.
- **Host / UI coupling**: None. Pure formatting / arithmetic.
- **Array / spill behavior**: Scalar. Lifts naturally over array arguments via Excel's
  implicit broadcasting.
- **Sources**:
  - https://support.microsoft.com/en-us/office/address-function-d0c26c0d-3991-446b-8de4-ab46431d4f89
- **Candidate harness cases**:
  - `=ADDRESS(2, 3)` → `"$C$2"` (happy path, defaults).
  - `=ADDRESS(2, 3, 4, FALSE, "My Sheet")` → `"'My Sheet'!R[2]C[3]"` (R1C1 + quoted sheet).
  - `=ADDRESS(2, 3, 5)` → `#VALUE!` (invalid `abs_num`).

### AREAS

- **Vendor baseline**: Excel.
- **Signature**: `AREAS(reference)`. A single argument; if it is a union of ranges, the
  union expression must be wrapped in an extra set of parentheses so that the comma is
  parsed as a union operator rather than an argument separator.
- **Semantics**: Returns the integer count of **disjoint contiguous areas** inside the
  reference. A single cell counts as one area.
- **Edge cases & errors**:
  - Non-reference argument → `#VALUE!`.
  - Intersection operator (` `, space) that yields an empty intersection → `#NULL!`.
- **Host / UI coupling**: None, but depends on the engine being able to represent and
  carry a *union of ranges* as a single reference value — a feature not yet present in
  `msheet`.
- **Array / spill behavior**: Scalar.
- **Sources**:
  - https://support.microsoft.com/en-us/office/areas-function-8392ba32-7a41-43b3-96b0-3695d2ec6152
- **Candidate harness cases**:
  - `=AREAS(B2:D4)` → `1`.
  - `=AREAS((B2:D4, E5, F6:I9))` → `3`.
  - `=AREAS(B2:D4 B2)` → `1` (intersection is itself one area).

### FORMULATEXT

- **Vendor baseline**: Excel.
- **Signature**: `FORMULATEXT(reference)`.
- **Semantics**: Returns the formula of the referenced cell as a text string, exactly
  as it appears in the formula bar (including the leading `=`, per the MS wording
  "what appears in the formula bar"). For a multi-cell range, the top-left cell is
  used.
- **Edge cases & errors**:
  - Cell has no formula → `#N/A`.
  - Formula text > 8192 characters → `#N/A`.
  - Worksheet protection hides the formula → `#N/A`.
  - External workbook not open in Excel → `#N/A`.
  - Non-reference argument → `#VALUE!`.
  - Self-reference (`FORMULATEXT` pointing at its own cell) does **not** raise a
    circular-reference warning.
- **Host / UI coupling**: Requires access to the cell's **raw formula source**, not just
  its computed value. The engine must expose a "get formula at ref" hook; that is not
  available today.
- **Array / spill behavior**: Scalar (reads top-left only).
- **Sources**:
  - https://support.microsoft.com/en-us/office/formulatext-function-0a786771-54fd-4ae2-96ee-09cda35439c8
- **Candidate harness cases**:
  - With `A1 = "=SUM(B1:B3)"`: `=FORMULATEXT(A1)` → `"=SUM(B1:B3)"`.
  - With `A1 = 42`: `=FORMULATEXT(A1)` → `#N/A`.
  - `=FORMULATEXT("not a ref")` → `#VALUE!`.

### GETPIVOTDATA

Implementation note (2026-07-31): shipped through a formula evaluation host resolver backed by the workbook's materialized PivotTable identity and semantic result coordinates. The reference function pack remains workbook-neutral.

- **Vendor baseline**: Excel.
- **Signature**: `GETPIVOTDATA(data_field, pivot_table, [field1, item1, field2, item2, ...])`.
  Up to 126 field/item pairs.
  - `data_field` (required, quoted text): the value field name.
  - `pivot_table` (required): any cell reference inside the target PivotTable.
  - `field{i}` / `item{i}` (optional pairs): filter coordinates inside the PivotTable.
    Non-date, non-numeric items must be quoted.
- **Semantics**:
  - Reads a **visible** cell value from a materialized PivotTable, addressed by
    logical field/item filters rather than physical row/column offsets. Stable against
    pivot layout changes.
  - When multiple PivotTables overlap the `pivot_table` reference, the most recently
    created one is used.
- **Edge cases & errors**:
  - `pivot_table` does not sit inside a PivotTable → `#REF!`.
  - Field/item pair describes a non-existent or currently filtered-out (hidden) cell →
    `#REF!`.
  - A report filter excludes the requested value → `#REF!`.
- **Host / UI coupling**: **Yes — depends on a materialized PivotTable object**. The
  formula evaluation context now delegates this query to workbook.
- **Array / spill behavior**: Scalar.
- **Sources**:
  - https://support.microsoft.com/en-us/office/getpivotdata-function-8c083b99-a922-4ca0-af5e-3af55960761f
- **Harness and workbook cases**:
  - `=GETPIVOTDATA("Sales", A3, "Region", "West")` → numeric sales total for West (happy
    path, requires a fixture PivotTable).
  - `=GETPIVOTDATA("Sales", A3, "Region", "Atlantis")` → `#REF!` (item does not exist).
  - `=GETPIVOTDATA("Sales", Z99)` → `#REF!` (`Z99` is not inside any PivotTable).

### GROUPBY

- **Vendor baseline**: Excel (Microsoft 365, 2024+).
- **Signature**:

  `GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array], [field_relationship])`

  - `row_fields` (required): column-oriented array/range used to group rows.
  - `values` (required): column-oriented array/range of values to aggregate.
  - `function` (required): an aggregation function — may be a built-in (`SUM`, `AVERAGE`,
    `COUNT`, `MAX`, `MIN`, `PERCENTOF`, …) or a user `LAMBDA` (eta-reduced, e.g. `SUM`,
    or `LAMBDA(v, SUM(v))`).
  - `field_headers` (optional, default auto): `0` = no / don't show, `1` = yes / don't
    show, `2` = no / generate, `3` = yes / show.
  - `total_depth` (optional, default auto): `0` = none, `1` = grand totals only,
    `2` = grand + subtotals, `-1`/`-2` = same but at top.
  - `sort_order` (optional): integer column index; positive → ascending, negative →
    descending. Columns are numbered across `row_fields` followed by `values`.
  - `filter_array` (optional): 1-D column Boolean array aligned with the data rows.
  - `field_relationship` (optional): `0` = Hierarchy (default for multi-column
    `row_fields`), `1` = Table.
- **Semantics**: Spills a grouped summary. Output shape = (number of groups + total rows)
  × (number of `row_fields` columns + number of `values` columns), plus optional header
  row.
- **Edge cases & errors**:
  - `row_fields` and `values` row-counts disagree → `#VALUE!`.
  - `function` cannot be coerced to an aggregation lambda → `#VALUE!`.
  - Output would collide with non-empty cells → `#SPILL!`.
  - `filter_array` length mismatch → `#VALUE!`.
- **Host / UI coupling**: None, but requires **dynamic-array / spill** infrastructure and
  the ability to pass first-class functions as arguments. The latter depends on LAMBDA /
  eta-reduced builtins being first-class values in the engine.
- **Array / spill behavior**: **Dynamic-array native**. This *is* the function.
- **Sources**:
  - https://support.microsoft.com/en-us/office/groupby-function-5e08ae8c-6800-4b72-b623-c41773611505
- **Candidate harness cases**:
  - `=GROUPBY(A2:A11, B2:B11, SUM)` → 2-column spill: group key + summed value per group.
  - `=GROUPBY(A2:A11, B2:B11, SUM, 3, 1, -2)` → with header row and grand total, sorted
    descending by the `values` column.
  - `=GROUPBY(A2:A11, B2:B5, SUM)` → `#VALUE!` (row-count mismatch).

### INDIRECT

- **Vendor baseline**: Excel.
- **Signature**: `INDIRECT(ref_text, [a1])`.
  - `ref_text` (required): a text string describing a reference, or a reference to a
    cell whose value is such a text string.
  - `a1` (optional, default `TRUE`): `TRUE` → A1 style, `FALSE` → R1C1 style.
- **Semantics**:
  - Parses `ref_text` as a reference and returns that reference's value(s).
  - Cross-sheet references are supported: `"Sheet2!A1"`, `"'Q1 Data'!B2:B10"`.
  - Excel's dependency graph cannot statically analyze `INDIRECT`, so `INDIRECT` is
    treated as **volatile** (recalculated on every workbook change).
- **Edge cases & errors**:
  - `ref_text` cannot be parsed as a reference → `#REF!`.
  - Reference points past the sheet's row/column limits (1,048,576 rows / 16,384 cols) →
    `#REF!`.
  - External workbook reference while that workbook is closed → `#REF!` (and not
    supported in Excel Web App).
  - Non-text, non-coercible argument → `#VALUE!`.
- **Host / UI coupling**: None for intra-workbook; **yes** for external workbooks. For
  `msheet`, intra-workbook is plausible; cross-workbook is out of scope.
- **Array / spill behavior**: Can return a multi-cell reference that spills as a dynamic
  array.
- **Sources**:
  - https://support.microsoft.com/en-us/office/indirect-function-474b3a3a-8a26-4f44-b491-92b6306fa261
- **Candidate harness cases**:
  - With `A1 = "B5"`, `B5 = 7`: `=INDIRECT(A1)` → `7`.
  - `=INDIRECT("Sheet2!A1")` → value at `Sheet2!A1`.
  - `=INDIRECT("not a ref")` → `#REF!`.

### LOOKUP

- **Vendor baseline**: Excel.
- **Signature (vector form)**: `LOOKUP(lookup_value, lookup_vector, [result_vector])`.
- **Signature (array form)**: `LOOKUP(lookup_value, array)`.
- **Semantics**:
  - **Vector form**: Searches `lookup_vector` (a single row or column) for the largest
    value that is less than or equal to `lookup_value`, and returns the value at the
    corresponding position of `result_vector` (or of `lookup_vector` itself if
    `result_vector` is omitted).
  - **Array form**: If the array is wider than tall, searches the first **row** and
    returns from the last row. If it is taller than wide or square, searches the first
    **column** and returns from the last column.
  - **Sort requirement** (per MS): *"The values in lookup_vector must be placed in
    ascending order: ..., -2, -1, 0, 1, 2, ..., A-Z, FALSE, TRUE; otherwise, LOOKUP
    might not return the correct value."* This is a **silent correctness foot-gun** —
    unsorted data does not raise an error; it returns a wrong value.
  - `result_vector` must have the same size as `lookup_vector`.
- **Edge cases & errors**:
  - `lookup_value` < smallest value in the search vector → `#N/A`.
  - `result_vector` size does not match → `#N/A` (effectively).
  - Empty lookup vector → `#N/A`.
  - Unsorted input → *no error*; value may be wrong (document this).
- **Host / UI coupling**: None.
- **Array / spill behavior**: Scalar return; Excel recommends `VLOOKUP` / `XLOOKUP` for
  modern use.
- **Sources**:
  - https://support.microsoft.com/en-us/office/lookup-function-446d94af-663b-451d-8251-369d5e3864cb
- **Candidate harness cases**:
  - With `A1:A5 = {10, 20, 30, 40, 50}`, `B1:B5 = {"a","b","c","d","e"}`:
    `=LOOKUP(35, A1:A5, B1:B5)` → `"c"` (largest ≤ 35 is 30 → row 3).
  - `=LOOKUP(5, A1:A5, B1:B5)` → `#N/A` (below smallest).
  - With `A1:A5 = {30, 10, 20, 40, 50}` (unsorted), `=LOOKUP(25, A1:A5, B1:B5)` returns
    **silently wrong** result — the harness should assert the MS-documented wrong value,
    not the intuitively-correct one.

### OFFSET

- **Vendor baseline**: Excel.
- **Signature**: `OFFSET(reference, rows, cols, [height], [width])`.
  - `reference` (required): base cell or contiguous range.
  - `rows` (required): row offset from the top-left of `reference`; positive = down,
    negative = up.
  - `cols` (required): column offset; positive = right, negative = left.
  - `height` (optional, default = reference height): row count of returned range.
  - `width` (optional, default = reference width): column count of returned range.
- **Semantics**:
  - Returns a **reference** (not a value), usable anywhere a reference is accepted
    (e.g. inside `SUM`, `INDEX`, another `OFFSET`).
  - **Volatile** per MS docs — recalculates whenever *any* value in the workbook changes.
- **Edge cases & errors**:
  - `reference` is not a cell or a range of *adjacent* cells → `#VALUE!`.
  - `rows`/`cols`/`height`/`width` drive the result past sheet edges → `#REF!`.
  - Non-positive `height` / `width` → `#REF!`.
- **Host / UI coupling**: None.
- **Array / spill behavior**: Produces a multi-cell reference; spills when fed directly
  to a cell. Volatility has perf implications for large workbooks.
- **Sources**:
  - https://support.microsoft.com/en-us/office/offset-function-c8de19ae-dd79-4b9b-a14e-b4d906d11b66
- **Candidate harness cases**:
  - With `B2:D4 = {1,2,3; 4,5,6; 7,8,9}`: `=SUM(OFFSET(B2, 1, 1, 2, 2))` → `5+6+8+9 = 28`.
  - `=OFFSET(A1, -1, 0)` → `#REF!` (off the top).
  - `=OFFSET(A1, 0, 0, 0, 1)` → `#REF!` (non-positive height).

### PIVOTBY

- **Vendor baseline**: Excel (Microsoft 365, 2024+).
- **Signature**:

  `PIVOTBY(row_fields, col_fields, values, function,
          [field_headers], [row_total_depth], [row_sort_order],
          [col_total_depth], [col_sort_order], [filter_array], [relative_to])`

  - `row_fields`, `col_fields`, `values`, `function` — required, same semantics as
    `GROUPBY` but with an additional column-grouping axis.
  - `field_headers` — `0` / `1` / `2` / `3` like `GROUPBY`.
  - `row_total_depth`, `col_total_depth` — `0` = none, `1` = grand only, `2` = grand +
    subtotals, `-1` / `-2` = totals at top.
  - `row_sort_order`, `col_sort_order` — positive ascending / negative descending, by
    column index.
  - `filter_array` — Boolean column aligned with source rows.
  - `relative_to` — for two-argument aggregation (e.g. `PERCENTOF`): `0` = column totals
    (default), `1` = row totals, `2` = grand total, `3` = parent column total, `4` =
    parent row total.
- **Semantics**: Spills a two-axis aggregation table — conceptually a formula-native
  PivotTable.
- **Edge cases & errors**:
  - Row-count mismatch between `row_fields`, `col_fields`, `values`, or `filter_array` →
    `#VALUE!`.
  - Unusable `function` → `#VALUE!`.
  - Output collides with non-empty cells → `#SPILL!`.
- **Host / UI coupling**: None, but requires dynamic-array / spill + first-class function
  arguments (see `GROUPBY`).
- **Array / spill behavior**: Dynamic-array native.
- **Sources**:
  - https://support.microsoft.com/en-us/office/pivotby-function-de86516a-90ad-4ced-8522-3a25fac389cf
- **Candidate harness cases**:
  - `=PIVOTBY(A2:A11, B2:B11, C2:C11, SUM)` → row × col aggregation of column C.
  - `=PIVOTBY(A2:A11, B2:B11, C2:C11, SUM, 3, 1, , 1, , , 1)` → headers shown, row grand
    totals only, col ascending, relative to row totals.
  - `=PIVOTBY(A2:A11, B2:B11, C2:C5, SUM)` → `#VALUE!` (row-count mismatch).

### RTD

- **Vendor baseline**: Excel.
- **Signature**: `RTD(ProgID, server, topic1, [topic2], ...)`. Up to 253 topic strings.
  - `ProgID` (required): quoted ProgID of a registered COM RTD server.
  - `server` (required): remote server name, or `""` / empty for local.
  - `topic1..topicN`: together uniquely identify a real-time data feed.
- **Semantics**: Bridges to a **registered COM automation server** that streams
  real-time values into the workbook; refreshes continuously while Excel is in
  automatic calculation mode.
- **Edge cases & errors**:
  - COM server not registered → `#N/A`.
  - Server unreachable → `#N/A`.
  - Missing ProgID → `#VALUE!`.
- **Host / UI coupling**: **Entirely host-dependent.** Not harness-testable from a
  headless engine — there is no COM server, no streaming pipe, and no registered
  RTD surface to point at.
- **Array / spill behavior**: Historically scalar; modern servers may return arrays, but
  this is implementation-defined.
- **Sources**:
  - https://support.microsoft.com/en-us/office/rtd-function-e0cc001a-56f0-470a-9b19-9455dc0eb593
- **Candidate harness cases** (argument-validation only):
  - `=RTD("Nonexistent.Progid", "", "TOPIC")` → `#N/A`.
  - `=RTD(, "", "TOPIC")` → `#VALUE!` (missing ProgID).

---

## Logical (LAMBDA)

### LAMBDA

- **Vendor baseline**: Excel.
- **Signature**: `LAMBDA([parameter1, parameter2, …,] calculation)`.
  - Up to **253 parameters**.
  - Parameter names follow Excel name syntax with one caveat: **no period (`.`)** in a
    parameter name.
  - Parameters may be wrapped in `[brackets]` to mark them optional (queryable with
    `ISOMITTED`): `LAMBDA(x, [y], IF(ISOMITTED(y), x, x + y))`.
  - `calculation` is any formula that may reference the parameter names.
- **Semantics**:
  - **Inline invocation**: `=LAMBDA(x, x^2)(5)` → `25`.
  - **Named function**: defined in the **Name Manager** with a workbook-scoped name, then
    called like a built-in: `=MYSQUARE(5)` → `25`.
  - Supports recursion (self-reference by name once named in the Name Manager); recursion
    depth / stack limits apply.
  - Used as a function argument to higher-order functions (`MAP`, `REDUCE`, `SCAN`,
    `BYROW`, `BYCOL`, `MAKEARRAY`, `GROUPBY`, `PIVOTBY`, …).
- **Edge cases & errors**:
  - More than 253 parameters → `#VALUE!`.
  - Arity mismatch (caller supplies too few required args, or too many) → `#VALUE!`.
  - A `LAMBDA` placed in a cell without being called (`=LAMBDA(x, x+1)` alone) → `#CALC!`.
  - Runaway recursion → `#NUM!`.
  - Inside the body, `ISOMITTED(param)` on a non-LAMBDA-parameter → `#NAME?` /
    `#VALUE!`.
- **Host / UI coupling**: None for inline use. Name-Manager reuse requires a **named-name
  storage layer** — this is a modest engine extension, not a host dependency.
- **Array / spill behavior**: A `LAMBDA`'s body can return arrays that spill; `LAMBDA`
  itself is the primitive that makes array-aware higher-order functions composable.
- **Sources**:
  - https://support.microsoft.com/en-us/office/lambda-function-bd212d27-1cd1-4321-a34a-ccbf254b8b67
  - https://support.microsoft.com/en-us/office/isomitted-function-831d6fbc-0f07-40c4-9c5b-9c73fd1d60c1
- **Candidate harness cases**:
  - `=LAMBDA(x, y, x + y)(3, 4)` → `7`.
  - `=LAMBDA(x, [y], IF(ISOMITTED(y), x * x, x * y))(5)` → `25` (optional `y` omitted).
  - `=LAMBDA(x, x + 1)(1, 2)` → `#VALUE!` (too many arguments).
  - `=LAMBDA(x, x + 1)` (cell-level, uninvoked) → `#CALC!`.

---

## Information

### CELL

- **Vendor baseline**: Excel.
- **Signature**: `CELL(info_type, [reference])`.
  - `info_type` (required): one of the strings below.
  - `reference` (optional): a cell or range. If a range, Excel uses the top-left cell.
    If omitted, the behavior is platform-dependent (MS recommends always supplying it).
- **Semantics**: Returns metadata about `reference`. The full `info_type` set:

  | `info_type`     | Returns                                                                   |
  |-----------------|---------------------------------------------------------------------------|
  | `"address"`     | Reference as absolute A1 text, e.g. `"$A$1"`.                             |
  | `"col"`         | Column number of the cell.                                                |
  | `"color"`       | `1` if the cell's number format colors negatives, else `0`.               |
  | `"contents"`    | The cell's value (no formula).                                            |
  | `"filename"`    | Full path + filename of the workbook as text, `""` if unsaved.            |
  | `"format"`      | Text code for the cell's number format (`"G"`, `"F0"`, `"C2"`, `"D1"`…).  |
  | `"parentheses"` | `1` if positive values are parenthesized by format, else `0`.             |
  | `"prefix"`      | Label alignment prefix: `'` left, `"` right, `^` center, `\` fill, `""`. |
  | `"protect"`     | `0` if unlocked, `1` if locked.                                           |
  | `"row"`         | Row number of the cell.                                                   |
  | `"type"`        | `"b"` blank, `"l"` label / text, `"v"` value.                             |
  | `"width"`       | Column width + default-flag (array of 2 items).                           |

- **Edge cases & errors**:
  - Unknown `info_type` → `#VALUE!`.
  - Some `info_type` values (notably `"format"`, `"color"`, `"parentheses"`, `"width"`)
    are **language-dependent** and require a recalculation (F9) after format changes.
- **Host / UI coupling**: **Yes — heavy.** `"filename"`, `"format"`, `"color"`,
  `"parentheses"`, `"protect"`, `"width"`, `"prefix"` all depend on workbook-level state
  that a headless engine does not currently model. `"address"`, `"col"`, `"row"`,
  `"contents"`, `"type"` are more feasible.
- **Array / spill behavior**: Scalar.
- **Sources**:
  - https://support.microsoft.com/en-us/office/cell-function-51bd39a5-f338-4dbe-a33f-955d67c2b2cf
- **Candidate harness cases**:
  - `=CELL("address", B5)` → `"$B$5"`.
  - `=CELL("row", B5)` → `5`.
  - `=CELL("filename")` → `""` before save, full path after save (**host-coupled**).
  - `=CELL("bogus", B5)` → `#VALUE!`.

### ERROR.TYPE

- **Vendor baseline**: Excel.
- **Signature**: `ERROR.TYPE(error_val)`.
- **Semantics**: Maps a spreadsheet error value to an integer code:

  | Error value       | `ERROR.TYPE` |
  |-------------------|--------------|
  | `#NULL!`          | `1`          |
  | `#DIV/0!`         | `2`          |
  | `#VALUE!`         | `3`          |
  | `#REF!`           | `4`          |
  | `#NAME?`          | `5`          |
  | `#NUM!`           | `6`          |
  | `#N/A`            | `7`          |
  | `#GETTING_DATA`   | `8`          |
  | (anything else)   | `#N/A`       |

  (The MS docs define values `1..8`; newer error sentinels such as `#SPILL!`, `#CALC!`,
  `#CONNECT!`, `#BLOCKED!`, `#FIELD!`, `#UNKNOWN!` have been introduced in Microsoft 365
  but are not enumerated in the original `ERROR.TYPE` table; vendor-exact behavior for
  those is unclear from the MS doc page and should be confirmed against live Excel when
  a conformity case is added.)

- **Edge cases & errors**:
  - Input is not a recognized error → `#N/A`.
  - Input passed through array lifting: each element is mapped individually.
- **Host / UI coupling**: None.
- **Array / spill behavior**: Scalar, but lifts per-element over arrays.
- **Sources**:
  - https://support.microsoft.com/en-us/office/error-type-function-10958677-7c8d-44f7-ae77-b9a9ee6eefaa
- **Candidate harness cases**:
  - `=ERROR.TYPE(#DIV/0!)` → `2`.
  - `=ERROR.TYPE(#N/A)` → `7`.
  - `=ERROR.TYPE(42)` → `#N/A`.

### INFO

- **Vendor baseline**: Excel.
- **Signature**: `INFO(type_text)`.
- **Semantics**:

  | `type_text`     | Returns                                                                 |
  |-----------------|-------------------------------------------------------------------------|
  | `"directory"`   | Current default directory as text.                                      |
  | `"numfile"`     | Count of active worksheets across all open workbooks.                   |
  | `"origin"`      | Absolute A1 reference of top-left visible cell, prefixed `"$A:"`.       |
  | `"osversion"`   | Current OS version as text.                                             |
  | `"recalc"`      | `"Automatic"` or `"Manual"`.                                            |
  | `"release"`     | Excel version as text (e.g. `"16.0"`).                                  |
  | `"system"`      | `"pcdos"` (Windows) or `"mac"`.                                         |

  The legacy `"memavail"`, `"memused"`, `"totmem"` arguments now return `#N/A`. `INFO`
  is volatile and **is not available in Excel Web App**.
- **Edge cases & errors**:
  - Unknown `type_text` → `#VALUE!`.
  - Legacy memory arguments → `#N/A`.
- **Host / UI coupling**: **Yes — entirely.** Depends on OS, Excel build, window state,
  and workbook shape. Not roadmap-feasible inside a headless engine.
- **Array / spill behavior**: Scalar.
- **Sources**:
  - https://support.microsoft.com/en-us/office/info-function-725f259a-0e4b-49b3-8b52-58815c69acae
- **Candidate harness cases** (argument validation only):
  - `=INFO("recalc")` → `"Automatic"` or `"Manual"` (host-dependent).
  - `=INFO("memavail")` → `#N/A` (deprecated arg).
  - `=INFO("bogus")` → `#VALUE!`.

### ISDATE

- **Vendor baseline**: Google baseline (Google Sheets; not present in Excel).
- **Signature**: `ISDATE(value)`.
- **Semantics**: Returns `TRUE` if `value` is a valid, recognizable date (either a date
  serial, a cell holding a date, or a text literal that parses as a date); `FALSE`
  otherwise. Date string literals must be quoted when inlined.
- **Edge cases & errors**:
  - Blank / empty input → `FALSE`.
  - Impossible calendar date (`"Feb 30"`) → `FALSE`.
  - Numeric date serials → `TRUE`.
  - Ambiguous strings follow the spreadsheet's locale.
- **Host / UI coupling**: None beyond locale.
- **Array / spill behavior**: Scalar; lifts over arrays.
- **Sources**:
  - https://support.google.com/docs/answer/9061381?hl=en
- **Candidate harness cases**:
  - `=ISDATE("2024-05-01")` → `TRUE`.
  - `=ISDATE("Feb 30")` → `FALSE`.
  - `=ISDATE("hello")` → `FALSE`.

### ISEMAIL

- **Vendor baseline**: Google baseline (Google Sheets; not present in Excel).
- **Signature**: `ISEMAIL(value)`.
- **Semantics**: Returns `TRUE` if `value` matches a commonly accepted email address
  format; `FALSE` otherwise. Does **not** verify deliverability or existence; format
  detection was broadened in August 2025 to accept more TLDs and formatting patterns.
- **Edge cases & errors**:
  - Blank / empty → `FALSE`.
  - Local-part only (`"alice"`) → `FALSE`.
  - `"alice@example.com"` → `TRUE`.
  - Internationalized (IDN) domains: accepted per post-Aug-2025 rules.
- **Host / UI coupling**: None.
- **Array / spill behavior**: Scalar; lifts over arrays.
- **Sources**:
  - https://support.google.com/docs/answer/3256503?hl=en
- **Candidate harness cases**:
  - `=ISEMAIL("alice@example.com")` → `TRUE`.
  - `=ISEMAIL("not-an-email")` → `FALSE`.
  - `=ISEMAIL("")` → `FALSE`.

### ISFORMULA

- **Vendor baseline**: Excel.
- **Signature**: `ISFORMULA(reference)`.
- **Semantics**: Returns `TRUE` if `reference` points to a cell that contains a
  formula, `FALSE` otherwise.
- **Edge cases & errors**:
  - `reference` is not a reference / range → `#VALUE!`.
  - On a multi-cell reference, behavior matches Excel's implicit-intersection /
    array rules depending on evaluation context.
- **Host / UI coupling**: **Yes — mild.** Requires a "is this cell's source a formula"
  hook, shared with the formula-source plumbing now used by `FORMULATEXT`.
- **Array / spill behavior**: Scalar per element; lifts over arrays.
- **Sources**:
  - https://support.microsoft.com/en-us/office/isformula-function-e4d1355f-7121-4ef2-801e-3839bfd6b1e5
- **Candidate harness cases**:
  - With `A1 = "=1+1"`: `=ISFORMULA(A1)` → `TRUE`.
  - With `A1 = 42`: `=ISFORMULA(A1)` → `FALSE`.
  - `=ISFORMULA("abc")` → `#VALUE!`.

### ISOMITTED

- **Vendor baseline**: Excel.
- **Signature**: `ISOMITTED(argument)`.
- **Semantics**: **Only meaningful inside a `LAMBDA` body.** Returns `TRUE` when the
  corresponding optional parameter was not supplied by the caller, `FALSE` otherwise.
  Used to implement default-value logic.
- **Edge cases & errors**:
  - Used outside a `LAMBDA` → `#NAME?` / `#VALUE!` depending on context.
  - Applied to a non-parameter identifier → `#NAME?`.
  - The `argument` must be a direct parameter name, not a computed expression.
- **Host / UI coupling**: None — purely LAMBDA-internal.
- **Array / spill behavior**: Scalar.
- **Sources**:
  - https://support.microsoft.com/en-us/office/isomitted-function-831d6fbc-0f07-40c4-9c5b-9c73fd1d60c1
- **Candidate harness cases**:
  - `=LAMBDA(x, [y], IF(ISOMITTED(y), x, x + y))(10)` → `10` (y omitted).
  - `=LAMBDA(x, [y], IF(ISOMITTED(y), x, x + y))(10, 5)` → `15`.
  - `=ISOMITTED(A1)` at the top level → `#NAME?` / `#VALUE!`.

### ISREF

- **Vendor baseline**: Excel.
- **Signature**: `ISREF(value)`.
- **Semantics**: Returns `TRUE` if `value` is a reference (cell, range, named range,
  structured-table reference), `FALSE` otherwise (numbers, strings, booleans, errors,
  arrays).
- **Edge cases & errors**:
  - `ISREF(#REF!)` → `FALSE` (it's an error, not a reference).
  - A named range resolving to a reference → `TRUE`.
  - A calculated value that *came from* a reference but is no longer referential →
    `FALSE`.
- **Host / UI coupling**: None, but requires the engine to distinguish "reference
  value" from "materialized value" in its argument-passing machinery.
- **Array / spill behavior**: Scalar.
- **Sources**:
  - https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665
- **Candidate harness cases**:
  - `=ISREF(A1)` → `TRUE`.
  - `=ISREF("A1")` → `FALSE` (text literal, not a reference).
  - `=ISREF(INDIRECT("A1"))` → `TRUE`.

### SHEETS

- **Vendor baseline**: Excel.
- **Signature**: `SHEETS([reference])`.
- **Semantics**:
  - No argument → total number of sheets in the workbook (including hidden / very
    hidden / macro / chart / dialog sheets).
  - With a 3-D named reference spanning multiple sheets → number of sheets that
    reference spans.
- **Edge cases & errors**:
  - `reference` is not a valid reference → `#REF!`.
- **Host / UI coupling**: **Yes — depends on workbook shape.** Needs a "how many sheets
  does this workbook have" hook and optional 3-D reference support (which `msheet` does
  not model today).
- **Array / spill behavior**: Scalar.
- **Sources**:
  - https://support.microsoft.com/en-us/office/sheets-function-770515eb-e1e8-45ce-8066-b557e5e4b80b
- **Candidate harness cases**:
  - `=SHEETS()` → integer count of sheets (host-coupled).
  - `=SHEETS(My3DRef)` → sheet count of that 3-D named range.
  - `=SHEETS("foo")` → `#REF!`.

### STOCKHISTORY

- **Vendor baseline**: Excel (Microsoft 365 subscription required).
- **Signature**:

  `STOCKHISTORY(stock, start_date,
               [end_date], [interval], [headers],
               [property0], [property1], [property2],
               [property3], [property4], [property5])`

  - `stock` (required): ticker symbol as quoted text (optionally `"XNAS:MSFT"`) or a
    linked Stock data type.
  - `start_date` (required): inclusive range start.
  - `end_date` (optional, default = `start_date`): inclusive range end.
  - `interval` (optional, default `0`): `0` = daily, `1` = weekly, `2` = monthly.
  - `headers` (optional, default `1`): `0` = no headers, `1` = show column headers,
    `2` = show instrument identifier + column headers.
  - `property0..property5` (optional): columns to include and their order:
    `0` = Date, `1` = Close, `2` = Open, `3` = High, `4` = Low, `5` = Volume.
    Defaults to `0, 1` when all are omitted.
- **Semantics**: Spills a 2-D array of historical prices for `stock`. Data comes from
  Microsoft's linked market-data service.
- **Edge cases & errors**:
  - Invalid / unsupported ticker → `#BUSY!` / `#CONNECT!` / `#FIELD!` depending on
    failure mode.
  - No data available for the requested range (e.g. most index funds) → empty / error.
  - Missing Microsoft 365 subscription → `#NAME?` or similar unavailability error.
  - `start_date > end_date` → `#VALUE!`.
- **Host / UI coupling**: **Yes — entirely.** Depends on Microsoft's Stocks data-type
  service and a live network connection. Not harness-testable without either a real
  service or a mocked data provider.
- **Array / spill behavior**: Dynamic-array native (2-D spill).
- **Sources**:
  - https://support.microsoft.com/en-us/office/stockhistory-function-1ac8b5b3-5f62-4d94-8ab8-7504ec7239a8
- **Candidate harness cases** (argument validation only):
  - `=STOCKHISTORY("MSFT", "2024-01-01", "2024-01-05", 0, 1, 0, 1)` → date + close spill
    (**requires a live service or fixture**).
  - `=STOCKHISTORY("MSFT", "2024-01-10", "2024-01-01")` → `#VALUE!` (start > end).
  - `=STOCKHISTORY("$$$NOTATICKER", "2024-01-01")` → connect/field-class error.
