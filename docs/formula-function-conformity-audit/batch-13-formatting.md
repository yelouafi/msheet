# Batch 13: Formatting Text

| Function | Impl | Excel Source | Array Semantics | Core Semantics | Edge Cases / Gaps | Current Tests | Status |
| --- | --- | --- | --- | --- | --- | --- | --- |
| TEXT | `formatting.ts:41-65`; uses `formatCellScalarValue` with compiled display format | [TEXT](https://support.microsoft.com/en-us/office/text-function-20d5ac4d-7b94-49fd-bb38-93d29371225c) | Scalar only in this batch | Coerces value to numeric, applies Excel format string via existing display-format infrastructure; date serials and number patterns both handled | Format strings unsupported by the display-format compiler silently fall back to numeric default; full array lifting deferred | Date serial with `yyyy-mm-dd` pattern | Aligned |
| DOLLAR | `formatting.ts:66-90`; uses `roundHalfAwayFromZero` + `addThousandsSeparators` | [DOLLAR](https://support.microsoft.com/en-us/office/dollar-function-a6cd05d9-9740-4ad3-a469-8109d18ff611) | Scalar only in this batch | Rounds to `decimals` places (default 2) using half-away-from-zero, prepends `$`, uses thousands separators; negative decimals round left of decimal | Negative values use `-$` prefix (not parentheses); locale is hardcoded to en-US comma grouping | en-US currency string with default 2 decimals | Aligned |
| FIXED | `formatting.ts:91-118`; uses `roundHalfAwayFromZero` + `addThousandsSeparators` | [FIXED](https://support.microsoft.com/en-us/office/fixed-function-ffd5723c-324c-45e9-8b96-e41be2a8274a) | Scalar only in this batch | Rounds to `decimals` places (default 2), formats with grouping separators unless `no_commas` is truthy; negative decimals round left of decimal | Locale hardcoded to en-US comma grouping; full array lifting deferred | Grouping separators by default, 1 decimal place | Aligned |

## Batch summary

- Batch result: **3/3 tests pass**.
- All 3 functions implemented in `src/engine/formula/function-groups/formatting.ts`.
- `TEXT`: delegates entirely to the existing `formatCellScalarValue` display-format infrastructure, which handles date serials, number patterns, and currency patterns.
- `DOLLAR` / `FIXED`: share `roundHalfAwayFromZero` (half-away-from-zero rounding, matching Excel) and `addThousandsSeparators` helpers for consistent en-US grouping output.
