# Batch 13: Formatting Text

| Function | Impl | Excel Source | Array Semantics | Core Semantics | Edge Cases / Gaps | Current Tests | Status |
| --- | --- | --- | --- | --- | --- | --- | --- |
| TEXT | `formatting.ts`; uses `formatCellScalarValue` with compiled display format | [TEXT](https://support.microsoft.com/en-us/office/text-function-20d5ac4d-7b94-49fd-bb38-93d29371225c) | Binary lift over `value` and `format_text`; scalar args broadcast; same-shape arrays only | Coerces each lifted value to numeric, applies the paired format string, and spills 1:1 output | Format strings unsupported by the display-format compiler silently fall back to numeric default | Date serial with `yyyy-mm-dd` pattern; lifted array + mismatch coverage | Aligned |
| DOLLAR | `formatting.ts`; uses `roundHalfAwayFromZero` + `addThousandsSeparators` | [DOLLAR](https://support.microsoft.com/en-us/office/dollar-function-a6cd05d9-9740-4ad3-a469-8109d18ff611) | Binary lift over `number` and `decimals`; scalar default `2` broadcasts | Rounds to `decimals` places using half-away-from-zero, prepends currency text, and spills 1:1 output | Locale is still hardcoded to en-US comma grouping / `$` symbol | en-US currency string, negative parentheses, lifted array coverage | Mostly aligned |
| FIXED | `formatting.ts`; uses `roundHalfAwayFromZero` + `addThousandsSeparators` | [FIXED](https://support.microsoft.com/en-us/office/fixed-function-ffd5723c-324c-45e9-8b96-e41be2a8274a) | Ternary lift over `number`, `decimals`, and `no_commas`; scalar defaults broadcast | Rounds to `decimals` places, formats with or without grouping separators per lifted `no_commas`, and spills 1:1 output | Locale hardcoded to en-US comma grouping | Grouping separators by default, lifted array + mismatch coverage | Mostly aligned |

## Batch summary

- Batch result: **4/4 tests pass**.
- All 3 functions implemented in `packages/engine/src/engine/formula/function-groups/formatting.ts`.
- `TEXT`: delegates entirely to the existing `formatCellScalarValue` display-format infrastructure, which handles date serials, number patterns, and currency patterns.
- `DOLLAR` / `FIXED`: share `roundHalfAwayFromZero` (half-away-from-zero rounding, matching Excel) and `addThousandsSeparators` helpers for consistent en-US grouping output.
- The later review finding about `DOLLAR` negative formatting has been resolved: the conformity suite now pins the Excel-style parenthesized negative string `($1,234.57)`.
