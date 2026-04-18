# Formula Function Conformity Audit

Generated: 2026-04-18

## Goal

- Establish the current Excel-conformity gap for every implemented formula function.
- Scope includes full function semantics, not only array lifting:
  - core compute behavior
  - coercion and type rules
  - array and spill behavior
  - documented edge cases and error contracts
  - current test coverage in the engine
- Primary specification source: Microsoft Excel Support / Learn.
- Secondary source when Microsoft documentation is incomplete: Google Sheets documentation.
- Last-resort sources, if used, are explicitly labeled.

## Status Legend

- `Aligned`: implementation and tests appear consistent with documented Excel semantics.
- `Aligned (Google baseline)`: non-Excel function behavior matches the documented Google Sheets baseline; tracked separately from Excel-parity statuses.
- `Mostly aligned`: primary behavior matches, with minor gaps or unverified edges.
- `Partially aligned`: some important semantics match, but notable gaps or mismatches remain.
- `Diverges`: implementation behavior clearly conflicts with documented Excel semantics.
- `Needs deeper verification`: documentation or implementation ambiguity remains too high for a confident call.

## Audit Coverage

- Audited functions: `203`
- Batch reports: `9`
- Per-function tables live in [`docs/formula-function-conformity-audit/`](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit) so each session-sized slice stays readable.

> A post-audit review surfaced status-rating corrections, missing function rows, and harness gaps. See [audit-review-findings.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/audit-review-findings.md).

### Status Totals

| Status | Count |
| --- | ---: |
| `Aligned` | 58 |
| `Aligned (Google baseline)` | 1 |
| `Mostly aligned` | 72 |
| `Partially aligned` | 34 |
| `Diverges` | 33 |
| `Needs deeper verification` | 5 |

## Batch Reports

| Batch | Scope | Functions | Status Mix | Report |
| --- | --- | ---: | --- | --- |
| 1 | Aggregates | 16 | `6 Mostly`, `7 Partially`, `3 Diverges` | [batch-1-aggregates.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-1-aggregates.md) |
| 2 | Conversion + Date | 29 | `2 Aligned`, `1 Google baseline`, `13 Mostly`, `11 Partially`, `1 Diverges`, `1 Verify` | [batch-2-conversion-date.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-2-conversion-date.md) |
| 3 | Information + Logical | 28 | `9 Aligned`, `4 Mostly`, `5 Partially`, `9 Diverges`, `1 Verify` | [batch-3-information-logical.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-3-information-logical.md) |
| 4 | Text | 27 | `5 Aligned`, `9 Mostly`, `1 Partially`, `12 Diverges` | [batch-4-text.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-4-text.md) |
| 5 | Lookup / Dynamic Arrays | 32 | `5 Aligned`, `16 Mostly`, `7 Partially`, `4 Diverges` | [batch-5-lookup-arrays.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-5-lookup-arrays.md) |
| 6 | Classic Lookup / Match | 5 | `3 Mostly`, `2 Partially` | [batch-6-lookup-match.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-6-lookup-match.md) |
| 7 | Math: Trig + Unary Numeric | 29 | `22 Aligned`, `6 Mostly`, `1 Verify` | [batch-7-math-trig-unary.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-7-math-trig-unary.md) |
| 8 | Math: Rounding + Combinatorics | 26 | `8 Aligned`, `13 Mostly`, `1 Partially`, `3 Diverges`, `1 Verify` | [batch-8-math-rounding-combinatorics.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-8-math-rounding-combinatorics.md) |
| 9 | Math: Logs + Random + Core Numeric | 11 | `7 Aligned`, `2 Mostly`, `1 Diverges`, `1 Verify` | [batch-9-math-core.md](/Users/yelouafi/cod/demos/msheet/docs/formula-function-conformity-audit/batch-9-math-core.md) |

## Highest-Priority Gaps

- Date-system mismatch is the broadest foundational issue: `DATE` and shared temporal helpers do not match Excel's 1900 model for years `0..1899` or the fake `1900-02-29`, so pre-March-1900 behavior diverges across multiple date functions.
- Aggregate coercion is too broad: shared collection helpers make `SUM`, `AVERAGE`, `MIN`, `MAX`, and `PRODUCT` treat referenced numeric text, and likely referenced logicals, as numeric values more often than Excel does.
- `AVERAGE` is a direct semantic mismatch: it currently counts direct logical values and direct text numerals that Microsoft documents say should not be counted.
- `SUBTOTAL` and `AGGREGATE` are materially incomplete: missing function numbers, missing hidden-row/filter semantics, and partial option coverage.
- `AND`, `OR`, and `XOR` are effectively top-left scalarizing ranges instead of following Excel's documented logical-range behavior.
- `IFS` uses generic truthiness for `logical_test` values, where Excel documents a `#VALUE!` contract for non-boolean tests.
- `SEARCH` does not implement Excel wildcard semantics (`?`, `*`, `~`), which creates a real compatibility gap for criteria and text-search formulas.
- `CHAR` and `CODE` use JS UTF-16 code units instead of Excel's documented `1..255` / code-page behavior; `TRIM` also strips Unicode whitespace more aggressively than Excel.
- `CONCATENATE` behaves like modern `CONCAT`, not legacy Excel `CONCATENATE`.
- `INDEX` is incomplete beyond reference form: no `area_num`, incomplete array-form behavior over computed arrays, and wrong error typing for negative indexes.
- `ROW` and `COLUMN` do not spill multi-cell row/column arrays the way modern Excel can.
- `FILTER` is too permissive for `include`: non-empty text is treated as truthy instead of erroring when it is not Boolean-convertible.
- `XMATCH` and `XLOOKUP` accept `search_mode=2/-2` without doing Excel-style binary search, so sorted-array behavior is materially wrong.
- `POWER` maps invalid numeric operations and overflow to `#VALUE!` instead of an Excel-style numeric error.
- Several reciprocal trig functions (`COT`, `COTH`, `CSC`, `CSCH`, `SEC`, `SECH`) miss Excel's documented `|number| < 2^27` bound.
- `ROUND` currently accepts omitted `num_digits`, but Microsoft documents the second argument as required.
- Engine-wide tokenizer gap: `{a,b;c,d}` array-constant literals are not tokenized, so any audit case relying on MS array-constant examples throws at parse time. Surfaces across batches 2 (NETWORKDAYS.INTL holidays) and 5 (CHOOSEROWS selectors).

## Secondary / Verification Buckets

- `VALUE`, `DATEVALUE`, and `TIMEVALUE` use a much narrower parser than Excel; month-name forms, omitted-year behavior, currency-like numeric text, and OS-controlled parsing still need alignment work.
- `TOCOL`, `TOROW`, and `HSTACK` likely differ from Excel on how blanks materialize when not ignored or padded.
- Approximate lookup ordering for `MATCH`, `VLOOKUP`, and `HLOOKUP` needs more direct verification around Excel's mixed-type sort order.
- `MROUND` still needs direct Excel verification for decimal midpoint cases.
- `RANDBETWEEN` currently normalizes decimal bounds inward; Microsoft only documents integer bounds, so current behavior remains a verification item rather than a confirmed parity match.
- `EPOCHTODATE` is not an Excel function and should stay explicitly out-of-scope for strict Excel-parity planning.
- Locale/OS parser coupling: `VALUE`, `DATEVALUE`, `TIMEVALUE` use an Intl-driven path whose default is `dateOrderPreference: "browser"` — neither matches Excel's OS-locale coupling for en-US.

## Suggested Planning Tracks

- Track 1: Fix foundational serial-date compatibility before making deeper date-function promises.
- Track 2: Split scalar-vs-reference coercion rules for aggregates and logical reducers so Excel's direct-arg vs referenced-cell semantics are modeled explicitly.
- Track 3: Tighten lookup semantics around `INDEX`, approximate matching, and true binary-search modes for `XMATCH` / `XLOOKUP`.
- Track 4: Correct high-visibility text mismatches first: `SEARCH`, `CONCATENATE`, `TRIM`, `CHAR`, and `CODE`.
- Track 5: Clean up error typing and boundary rules in math where the docs are specific: `POWER`, reciprocal trig bounds, `ROUND`, and any remaining scalar-only helpers that Excel lifts.
- Track 6: Align spilling / array-lifting policy across function families. Mirror of Track 2 (reducing coercion) — several math and information functions are scalar-only where Excel lifts (`EVEN`, `ODD`, `CEILING.*`, `FLOOR.*`, `ROW`, `COLUMN`, plus `ISLOGICAL`/`ISNONTEXT` and others that collapse ranges to a single scalar verdict).
