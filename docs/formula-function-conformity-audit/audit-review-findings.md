# Audit Review Findings

Reviewed: 2026-04-18. Ten parallel sub-audits cross-checked every batch doc, its test file, the implementation, and the Microsoft Support pages cited.

This is a review of the review. It does not redo the function-level audits; it corrects and extends them.

Status note: this file is now a historical review ledger, not the source of truth for current remediation status. Several findings recorded below have since been resolved in code and tests, including `ISREF`, `ISFORMULA`, `ERROR.TYPE`, `TEXTJOIN`, `TEXTBEFORE`, `TEXTAFTER`, `TEXTSPLIT`, `UNICHAR`, `UNICODE`, `VALUETOTEXT`, `ARRAYTOTEXT`, `OFFSET`, `INDIRECT`, `RANDARRAY`, `EXPAND`, `ADDRESS`, `MUNIT`, `TRIMRANGE`, `NUMBERVALUE`, the engineering base-conversion family, the engineering bitwise/step family, the statistics-core batch (`AVERAGEA`, `MAXA`, `MINA`, `MAXIFS`, `MINIFS`, `MEDIAN`, `LARGE`, `SMALL`, `MODE`, `MODE.SNGL`, `RANK`, `RANK.EQ`, `RANK.AVG`, `SUMPRODUCT`, `PERCENTOF`), the later easy-win batches 13-18 (`TEXT`, `DOLLAR`, `FIXED`, the regression/descriptive/percentile statistics families, `ERF*`, `ERFC*`, `GAMMALN*`, and the financial foundations batch), the newer statistical follow-ons `FORECAST.ETS*` and `CONFIDENCE.T`, the BITLSHIFT/BITRSHIFT shift-boundary review finding, strict-mode `VALUETOTEXT` error propagation, TRIMRANGE optional trim flags plus all-blank `#REF!`, `RANK` / `RANK.AVG` optional-order error propagation, direct-call `LAMBDA(...)(...)`, `CHOOSE` range-endpoint parsing and array-selector support, `PERMUT`, `PERMUTATIONA`, and the `CEILING(-5,2)` audit-contract case. Use the per-batch docs plus [FORMULA_GAP_REPORT.md](/Users/yelouafi/cod/demos/msheet/FORMULA_GAP_REPORT.md) for the current branch state.

## Cross-cutting harness / infrastructure issues

These affect the conformity suite as a whole and mask or invalidate findings across multiple batches.

1. **`dateSerial` helper uses the engine's own `buildDateSerial`.** Any expected value computed via `dateSerial(y,m,d)` inherits the same proleptic-Gregorian model the engine uses, so tests cannot detect the 1900-system bug that the main audit names as the #1 foundational gap. Pre-March-1900 and 1900-02-29 cases must use hand-computed literal serials, not the helper.
2. **Parser errors are uncaught exceptions in `runAuditCase`.** `parse(tokenize(...))` is called outside any try/catch; the parser throws raw `Error`s. Two NETWORKDAYS.INTL tests (Batch 2) and one CHOOSEROWS `{1,3}` test (Batch 5) currently throw rather than returning a formula error — this is the same root cause surfaced as different "test failures." The harness should wrap parse/tokenize and map failures to `#NAME?` / `#VALUE!` so error-contract tests on ill-formed input work.
3. **Tokenizer does not support `{...}` array-constant syntax at all.** This is an engine-wide gap exposed by the throwing tests above. No batch doc flags it as a cross-cutting issue. Any audit case that relies on `{1,2;3,4}` literals fails at tokenize time, not at evaluation.
4. **`dateOrderPreference` defaults to `"browser"`.** Locale-dependent on the CI runner; Excel follows OS locale. Default should be `"mdy"` (en-US Excel) with explicit opt-in for other orderings.
5. **`approx` matcher uses absolute-error `toBeCloseTo(v, 10)`.** Meaninglessly loose for small magnitudes, far stricter than Excel's 15-significant-digit contract for large ones. Should be relative-error / ULP-based.
6. **No CI consumer.** `test:formula:conformity` exists in `package.json` but no GitHub Actions / pre-commit runs it. A regression in a foundational helper could flip dozens of assertions silently.
7. **No coverage-gate test** that every function listed in each batch-N.md table has at least one `it` case in batch-N.test.ts. Several doc-claimed tests (MOD `#DIV/0!`, QUOTIENT `#DIV/0!`, ATAN2 `#DIV/0!`, many `#NUM!` cases in Batch 7) do not exist in the corresponding test file.
8. **`makeContext` omits named ranges, real cross-sheet reads, and recalc/volatile clocks.** All `_sheet` args are ignored. Fine for current batches; a blocker once `INDIRECT`, `OFFSET`, cross-sheet refs, or volatile semantics are audited.

## Legacy top-level audit summary

**Totals are correct.** Verified: Aligned 58 / Mostly 74 / Partially 32 / Diverges 16 / Verify 5 = 185. Every batch mix string matches its table rows.

**Missing item in Highest-Priority Gaps / Planning Tracks:**

- **Inconsistent lifting policy.** Multiple batches call out scalar-only functions (`EVEN`, `ODD`, `CEILING.*`, `FLOOR.*`, `BASE`, `DECIMAL`, `ROW`, `COLUMN`, several IS* scalarizing ranges). Track 5 mentions "scalar-only helpers" in passing; this should be its own track alongside direct-vs-ref coercion (Track 2) — the two are mirror gaps (reduction vs spilling).
- **Locale/OS parser coupling.** `VALUE`, `DATEVALUE`, `TIMEVALUE` rely on an Intl-coupled path while the harness default is `"browser"`. Worth surfacing as a cross-cutting secondary item.
- **Engine-wide parse gap: `{a,b;c,d}` array-constant literals are not tokenized.** Affects any conformity test that cites MS array-constant examples. Not mentioned in the summary.

## Batch-specific corrections

### Batch 1 — Aggregates
- **AGGREGATE "SMALL missing k → `#VALUE!`" test passes for the wrong reason** — `SMALL` is not implemented; the error is "unknown function," not "missing argument." Remove or replace.
- **MAX coercion test is non-discriminating** — `[["5"],[10],[true],[2]]` returns `10` whether or not logicals/text-numerals are coerced. Replace with a grid where coercion would change the result, e.g. `[["5"],[0.5],[true],[0.3]]` → expected `0.5`.
- **AVERAGEIF: MS says TRUE/FALSE cells in `range` are ignored.** Not in the audit's gap column; impl currently coerces them to 1/0.
- **"Localized name" coverage claimed in several rows** (SUMIF, SUMIFS, COUNTIF, COUNTA, SUBTOTAL, AGGREGATE) is not present in the Batch 1 test file; those cases live outside the conformity-audit folder.
- Consider downgrading **COUNTA** from `Mostly aligned` to `Partially aligned` given the single happy-path test and the unexercised computed-array gap.

### Batch 2 — Conversion + Date
- **WEEKDAY: `Mostly aligned` → `Partially aligned`.** Impl returns `#VALUE!` on invalid `return_type`; MS documents `#NUM!`. The doc flags it but still rates Mostly.
- **EPOCHTODATE: `Diverges` is misleading.** Non-Excel function; no Excel baseline to diverge from. Relabel as `Aligned (Google baseline)` or `N/A — non-Excel`.
- **Add to batch summary:** tokenizer rejects array-constant holidays (e.g. `{"2006/1/2","2006/1/16"}`). Two NETWORKDAYS.INTL tests currently *throw* rather than asserting.
- **YEARFRAC basis 1 uses a custom heuristic** (`endMonth===1 && endDay===29` forces 366-day denominator) — not ISDA-standard, not tested against Excel, deserves a flag.
- **YEARFRAC basis 2 has no test coverage.**
- **DATEDIF MD/YM known-issue inputs untested** (Microsoft documents specific bugs).
- **DATEVALUE/TIMEVALUE accept numeric input silently.** Impl divergence; no dedicated test.

### Batch 3 — Information + Logical
- **`ISREF`, `ISFORMULA`, `ERROR.TYPE` are not implemented.** The batch header counts 25 functions; the table has 22. These are missing entirely. ISREF has *active tests* in the file that currently fail for this reason. Add rows stating `Not implemented / Diverges`.
- **`ISLOGICAL`, `ISNONTEXT`: `Partially aligned` → `Diverges`.** On a multi-cell range, `evaluate` returns a `ReferenceValue`; `typeof === "boolean"` is always false and `typeof !== "string"` is always true. Every range result is uniformly wrong, not just "missing lift."
- **`IF` array-branch claim was partly wrong.** The review initially flagged eager per-cell branch evaluation, but `liftTernary` in the evaluator already selects per-cell, so `=IF(A1:A3>0, 1/A1:A3, 0)` returns `0` for the zero row without dividing. Leaving only the generic-truthiness gap already documented.
- **LAMBDA direct-call test asserts `2` but the parser throws.** Doc rates `Partially aligned`; the test pretends direct-call works. Reconcile.
- **ERROR.TYPE codes 1–8 untested** (follows from not being implemented).
- **AND/OR/XOR 0-arg behavior** silently returns vacuous booleans; MS requires ≥1.
- Minor off-by-one line ranges on `TYPE` (cited 205-212, actual 205-213), `IF` (153-177 vs 153-178), `SWITCH` (325-368 vs 325-369).

### Batch 4 — Text
- **`CONCATENATE` 8192 test is wrong.** Test expects `#VALUE!` on `REPT("a",8192)&"b"`, but the impl enforces Excel's modern 32,767 cap, so the result is the concatenated string. The *legacy* 8192 limit correctly isn't in the impl. Either rewrite to assert the 32,767 cap or remove the case.
- **`TEXTJOIN`, `TEXTBEFORE`, `TEXTAFTER`, `TEXTSPLIT`, `UNICHAR`, `UNICODE` are not implemented.** Doc silently omits them; add explicit `Not implemented` rows so the gap is visible.
- **`EXACT` on number-vs-text-number: Excel returns FALSE; impl returns TRUE.** Not flagged.
- **`CONCATENATE` accepts 0 args** (returns `""`). MS requires ≥1.
- `REPT` 32,767 overflow cap is implemented but untested.
- `SUBSTITUTE` `instance_num` beyond occurrence count is correct but untested.

### Batch 5 — Lookup / Dynamic Arrays
- **`OFFSET`, `INDIRECT`, `RANDARRAY`, `EXPAND` are not implemented.** Doc omits them; add `Not implemented` rows. These are core Lookup / Dynamic Array functions in the batch's scope.
- **`CHOOSE`: `Mostly aligned` → `Partially aligned`.** Historical finding; array-valued `index_num` broadcast is now implemented in the reference pack.
- **Tokenizer rejects `{1,3}` array-literal** — CHOOSEROWS test throws rather than returning `#VALUE!`. Same root cause as the Batch 2 array-constant gap.
- Missing tests: `SORTBY` multi-key, `UNIQUE exactly_once`, `FILTER if_empty`, `CHOOSECOLS` negative selector, `WRAPROWS` default-pad `#N/A`, `SEQUENCE` explicit-start-and-step.

### Batch 6 — Lookup / Match
- **`XLOOKUP` omitted-`lookup_value` test (`=XLOOKUP(,A1:A3,B1:B3)`) contradicts the documented gap.** The gap column says omitted-lookup is not supported; the test expects it to work. One of them must change.
- **No test for `search_mode=2/-2`** — this is the batch's own headline divergence (silent binary-search acceptance) and is entirely unexercised.
- **No error-contract tests:** `VLOOKUP` with `col_index_num < 1` (`#VALUE!`) or `> width` (`#REF!`); `XLOOKUP` return_array shape mismatch; `if_not_found` error propagation.
- **`MATCH` `match_type=-1` *is* covered** (`expected: #N/A` on ascending data). The doc's "not directly covered" is wrong.
- **`compareLookupValues` text comparison** uses `toLocaleLowerCase()` + JS `<`; not locale-aware collation. Subtle divergence from Excel's approximate-match ordering; not flagged.

### Batch 7 — Math: Trig + Unary
- **`LN` is in scope and implemented (`math.ts:1183-1198`) but missing from the doc table.**
- **Claimed `#NUM!` coverage is overstated.** Only `SQRT(-16)` and `ACOTH(1)` actually assert `#NUM!` in the file; `ASIN`/`ACOS`/`ACOSH`/`ATANH`/`SQRTPI` have none despite the doc's "tested" language.
- **`ATAN2` `#DIV/0!` on (0,0) claimed tested — test doesn't exist.**
- **`COT`/`CSC` near-`k*π` tolerance** (`1e-15` on `angle/π`) can flag legitimate finite values as `#DIV/0!`. Call it a behavioral divergence, not "fuzz tolerance."
- **`ACOTH(-1)` unverified** (code handles it, no test).
- `normalizeNearInteger` with `1e-15` tolerance is aggressive enough to mask true Excel results near integer-multiple angles.

### Batch 8 — Math: Rounding + Combinatorics
- **`ODD(0)` bug.** Impl: `roundAwayToParity(0, 1)` = `Math.sign(0) * 1 = 0`. Excel: `ODD(0) = 1`. Not flagged anywhere.
- **`FACT`, `FACTDOUBLE`, `COMBIN`, `COMBINA` truncate before the negative-domain check.** `FACT(-0.5)` returns `1` instead of `#NUM!`. Same pattern for the others.
- **`INT` and `TRUNC` are in batch scope but absent from the doc table.** The single most famous distinguishing behavior — `INT(-2.5) = -3` vs `TRUNC(-2.5) = -2` — is not exercised.
- **`PERMUT` and `PERMUTATIONA` are not implemented.** Doc should list them as missing.
- **`MROUND(5, 0)` returns `0` silently** (zero-short-circuit before sign check). Excel errors.
- Missing: `CEILING` sign-mismatch test, `CEILING.MATH` / `FLOOR.MATH` default-arg tests, `FACT(170)` near-boundary test, `COMBIN(n<k)` test, `GCD/LCM` 255-arg limit, `TRUNC` 1-arg default.

### Batch 9 — Math: Core
- **`MOD` `#DIV/0!` coverage claimed in doc, absent in test file.**
- **`QUOTIENT` `#DIV/0!` coverage claimed in doc, absent in test file.**
- **`LOG(base=1)`, `LOG(negative)`, `LN(0)`, `LOG10(0)` error branches** all implemented, none tested.
- **`RANDBETWEEN` `bottom > top → #NUM!`** implemented at `math.ts:245`, not tested.
- **`LOG(x, 1)` returns `#NUM!`; MS documents `#DIV/0!`.** Surfaced during the test-fix pass when `=LOG(100,1)` was added as an assertion.
- **Scope mismatch:** batch title suggests "Logs + Random + Core Numeric" but `SUMSQ` and `EXP` exist in code and are unreviewed here; `SUMPRODUCT` is referenced in the main audit's planning but is not implemented (no hits under `function-groups/`).

## Recommended quick fixes

Ordered by leverage:

1. **Wrap `parse(tokenize(...))` in `runAuditCase`** so parse failures become `#NAME?`/`#VALUE!` (unblocks at least three currently-throwing tests and makes array-constant / ill-formed-input cases expressible).
2. **Add literal `excelSerial(n)` helper**; replace `dateSerial(...)` in any pre-1900 or 1900-02-29 audit expectation so the date-system parity gap can actually be detected by tests.
3. **Fix `CONCATENATE` 8192 test** (it asserts the wrong behavior).
4. **Fix `ODD(0)` bug** — one-line fix in `roundAwayToParity`.
5. **Add `Not implemented` rows** for `TEXTJOIN` / `TEXTBEFORE` / `TEXTAFTER` / `TEXTSPLIT` / `UNICHAR` / `UNICODE` (Batch 4), `OFFSET` / `INDIRECT` / `RANDARRAY` / `EXPAND` (Batch 5), `ISREF` / `ISFORMULA` / `ERROR.TYPE` (Batch 3), `PERMUT` / `PERMUTATIONA` (Batch 8), `INT` / `TRUNC` / `LN` into their batch tables.
6. **Correct status downgrades:** `ISLOGICAL`/`ISNONTEXT` → `Diverges`; historical `CHOOSE` downgrade is now resolved; `WEEKDAY` → `Partially aligned`; `EPOCHTODATE` relabel away from `Diverges`.
7. **Add coverage-gate test** that every documented function has at least one `it` in its batch test file (would have caught the MOD / QUOTIENT / ATAN2 `#DIV/0!` and the `#NUM!` trig claims).
8. **Change `approx` to relative-error** and `dateOrderPreference` default to `"mdy"`.
9. **Minimal CI workflow** running `test:formula:conformity` on PRs.

## Scope totals after review

If the missing-function rows are added as `Not implemented / Diverges`:

- Batch 3 +3 (ISREF, ISFORMULA, ERROR.TYPE)
- Batch 4 +6 (TEXTJOIN, TEXTBEFORE, TEXTAFTER, TEXTSPLIT, UNICHAR, UNICODE)
- Batch 5 +4 (OFFSET, INDIRECT, RANDARRAY, EXPAND)
- Batch 7 +1 (LN restored to table)
- Batch 8 +4 (INT, TRUNC, PERMUT, PERMUTATIONA)

Corrected function total: ~203, not 185. Most of the delta is `Diverges` (not implemented) or `Aligned` (LN, INT, TRUNC already work).
