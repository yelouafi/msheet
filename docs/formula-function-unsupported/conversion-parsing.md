# CONV — Conversion / Parsing / Formatting (Unsupported)

This document is a forward-looking specification for conversion, parsing, and formatting functions that are **not** implemented in msheet today. It is intended to drive future conformity-harness cases. The batch mixes Excel-native builtins (`TEXT`, `DOLLAR`, `FIXED`, `NUMBERVALUE`) with Google-baseline coercion helpers (`TO_DATE`, `TO_DOLLARS`, `TO_PERCENT`, `TO_PURE_NUMBER`, `TO_TEXT`, and the ambiguous `PERCENT`). Several of these functions are deeply **locale-coupled** (thousands/decimal separators, currency symbols, date pattern tokens) — the project's formula gap report already calls out that locale policy should be driven by browser/Intl defaults with user overrides, and that policy is the relevant baseline for specifying these functions.

A second cross-cutting observation: Google's `TO_*` family is designed to **apply display formatting to the underlying numeric value** (equivalent to menu-driven `Format > Number > …`) rather than producing formatted text; Excel's `TEXT`/`DOLLAR`/`FIXED` return **text strings**. The distinction matters because it places the `TO_*` family entirely outside the formula-parity roadmap — see the explicit roadmap status below.

> **Roadmap status — Google `TO_*` family: NO INTENT TO IMPLEMENT.**
>
> `TO_DATE`, `TO_DOLLARS`, `TO_PERCENT`, `TO_PURE_NUMBER`, and `TO_TEXT` are display-format operations: their only effect is to attach or strip a cell-display format while leaving the underlying value untouched. That behavior is UI/rendering-layer, which [`FORMULA_GAP_REPORT.md`](../../FORMULA_GAP_REPORT.md) explicitly excludes from the parity roadmap ("we do not currently intend to support formula semantics that depend on the UI/rendering layer rather than workbook data and formula inputs"). These functions are documented below for inventory completeness only — they carry **no candidate harness cases** and should not be ported into the conformity harness. If msheet ever wants them, it needs to be a separate product decision that also scopes a display-format adapter, not an implied parity target.
>
> The in-scope (Excel) members of this batch — `TEXT`, `DOLLAR`, `FIXED`, `NUMBERVALUE` — return text values or parse text and are fully harness-feasible as specified.

## Summary

| Function | Vendor Baseline | One-line Summary | Primary Source |
|---|---|---|---|
| `DOLLAR` | Excel | Format a number as locale-aware currency text (negatives in parentheses by default). | [MS — DOLLAR](https://support.microsoft.com/en-us/office/dollar-function-a6cd05d9-9740-4ad3-a469-8109d18ff611) |
| `FIXED` | Excel | Round a number to N decimals and return as text, optionally with thousands commas. | [MS — FIXED](https://support.microsoft.com/en-us/office/fixed-function-ffd5723c-324c-45e9-8b96-e41be2a8274a) |
| `NUMBERVALUE` | Excel | Parse locale-agnostic text to a number given explicit decimal / group separators. | [MS — NUMBERVALUE](https://support.microsoft.com/en-us/office/numbervalue-function-1b05c8cf-2bfa-4437-af70-596c7ea7d879) |
| `TEXT` | Excel (also Google) | Format a value into text using the Excel number-format mini-language. | [MS — TEXT](https://support.microsoft.com/en-us/office/text-function-20d5ac4d-7b94-49fd-bb38-93d29371225c) |
| `PERCENT` | Mixed/unclear | No function literally named `PERCENT` exists in either vendor's documented function list; most-likely intended as Google's `UNARY_PERCENT` (value as percentage, i.e. `UNARY_PERCENT(100) = 1`). | [Google — function list](https://support.google.com/docs/table/25273?hl=en) |
| `TO_DATE` | Google baseline | Coerce a serial number to a value with date display format (underlying value unchanged). | [Google — TO_DATE](https://support.google.com/docs/answer/3094239?hl=en) |
| `TO_DOLLARS` | Google baseline | Apply currency display format to a number (not text-producing, unlike `DOLLAR`). | [Google — TO_DOLLARS](https://support.google.com/docs/answer/3094241?hl=en) |
| `TO_PERCENT` | Google baseline | Apply percentage display format to a number; `1 = 100%`. | [Google — TO_PERCENT](https://support.google.com/docs/answer/3094284?hl=en) |
| `TO_PURE_NUMBER` | Google baseline | Strip display formatting (currency, percent, date) back to a plain number. | [Google — TO_PURE_NUMBER](https://support.google.com/docs/answer/3094243?hl=en) |
| `TO_TEXT` | Google baseline | Coerce a value to text, preserving any formatted representation. Contrast with `T()`. | [Google — TO_TEXT](https://support.google.com/docs/answer/3094285?hl=en) |

---

## TEXT

### Vendor baseline
Excel (also available in Google Sheets with a reduced format-token set).

### Signature
```
TEXT(value, format_text)
```
Both arguments required. `value` is a number (or a value coercible to number, including dates/times represented as serial numbers). `format_text` is a quoted Excel number-format code.

### Semantics
Returns a **text string** that represents `value` formatted according to `format_text`. The format mini-language (same as cell custom number formats) supports, at minimum:

- Digit placeholders: `0` (significant + leading/trailing zeros), `#` (significant digits only), `?` (aligns decimals with spaces).
- Separators: `,` as thousands separator (locale-aware), `.` as decimal point (locale-aware).
- Scaling / suffixes: `%` (multiplies by 100 and appends `%`), trailing `,` scales by 1000, scientific `E+` / `E-`.
- Currency: `$`, `£`, `¥`, `€`, locale-specific `[$-409]` etc.
- Color codes: `[Red]`, `[Blue]`, `[Cyan]`, `[Green]`, `[Magenta]`, `[Yellow]`, `[White]`, `[Black]` (Excel docs note color codes produce no color in the string returned by `TEXT` — they simply parse without error).
- Bracketed conditions: `[>100]`, `[<=100]`.
- Date/time tokens: `yy` / `yyyy`, `m` / `mm` / `mmm` / `mmmm`, `d` / `dd` / `ddd` / `dddd`, `h` / `hh`, `m` / `mm` (minutes when adjacent to hours/seconds), `s` / `ss`, `AM/PM`, `[h]` / `[mm]` elapsed-time brackets.
- Literal text via `"..."` or `\<char>`; `@` represents the text portion; `_` reserves width; `*` fills.
- Four-section syntax `positive;negative;zero;text`.

Google's `TEXT` implements the numeric (`0`, `#`) and date/time tokens but **does not** support `?`, fractional patterns, or mixing date tokens with `#`/`0`.

### Edge cases & errors
- Invalid `format_text` → `#VALUE!`.
- Non-numeric `value` that cannot be coerced → `#VALUE!`.
- Leading zeros are preserved only if the format code contains enough `0` placeholders.
- `TEXT` strips color from output (format tokens like `[Red]` do not colorize the returned string).
- When concatenating with `&`, numbers lose native formatting unless wrapped in `TEXT`.

### Locale coupling
The `,` thousands and `.` decimal meanings swap in many locales (e.g. de-DE). Excel resolves the meaning at evaluation time per the workbook/OS locale. In msheet this should follow the browser `Intl`/user-override policy noted in the gap report. Date token localization (`mmmm` → month name) is likewise locale-bound. Use `[$-409]` or equivalent locale prefixes to pin a locale.

### Array / spill behavior
MS docs do not describe array behavior for `TEXT`; Excel 365 spills naturally when `value` is an array. Spec: lift element-wise over arrays.

### Sources
- [MS — TEXT function](https://support.microsoft.com/en-us/office/text-function-20d5ac4d-7b94-49fd-bb38-93d29371225c)
- [MS — Review guidelines for customizing a number format](https://support.microsoft.com/en-us/office/review-guidelines-for-customizing-a-number-format-c0a1d1fa-d3f4-4018-96b7-9c9354dd99f5)
- [MS — Number format codes](https://support.microsoft.com/en-us/office/number-format-codes-5026bbd6-04bc-48cd-bf33-80f18b4eae68)
- [Google — TEXT](https://support.google.com/docs/answer/3094139?hl=en)

### Candidate harness cases
- `=TEXT(0.12, "0.0%")` → `"12.0%"`
- `=TEXT(1234.5, "#,##0.00")` → `"1,234.50"` (en-US locale)
- `=TEXT(44927, "yyyy-mm-dd")` → `"2023-01-01"` (serial 44927)
- `=TEXT("abc", "0")` → `#VALUE!`
- `=TEXT(5, "not a format {{")` → `#VALUE!`

---

## DOLLAR

### Vendor baseline
Excel.

### Signature
```
DOLLAR(number, [decimals])
```
`decimals` defaults to **2** when omitted.

### Semantics
Converts `number` to text using the currency format `$#,##0.00_);($#,##0.00)` (US-locale template). Negative values are wrapped in parentheses by default in en-US. The literal currency symbol substitutes per the active locale. Rounding is standard half-away-from-zero to `decimals` places.

### Edge cases & errors
- **Negative `decimals`**: rounds to the left of the decimal point. `DOLLAR(1234.567, -2)` → `"$1,200"`.
- Result is **text**; downstream numeric aggregations (`SUM`, `AVERAGE`) will typically ignore it or raise errors in strict mode.
- Non-numeric `number` → `#VALUE!` (inferred; not explicitly documented).

### Locale coupling
Strongly locale-dependent: currency glyph (`$`, `€`, `£`), thousands/decimal separators, and the negative-in-parentheses convention all shift per locale. msheet should resolve via `Intl.NumberFormat({ style: 'currency' })` with user locale override.

### Array / spill behavior
Not documented. Spec: lift element-wise over arrays.

### Sources
- [MS — DOLLAR function](https://support.microsoft.com/en-us/office/dollar-function-a6cd05d9-9740-4ad3-a469-8109d18ff611)

### Candidate harness cases
- `=DOLLAR(1234.567)` → `"$1,234.57"` (en-US)
- `=DOLLAR(-1234.567)` → `"($1,234.57)"` (en-US; parentheses)
- `=DOLLAR(1234.567, -2)` → `"$1,200"`
- `=DOLLAR(0.5, 0)` → `"$1"` (rounds half away from zero)

---

## FIXED

### Vendor baseline
Excel.

### Signature
```
FIXED(number, [decimals], [no_commas])
```
`decimals` defaults to **2**; `no_commas` defaults to **FALSE** (commas included).

### Semantics
Rounds `number` to `decimals` fractional digits and returns the result as text. When `no_commas` is `FALSE`, the integer part uses the locale thousands separator.

### Edge cases & errors
- **Negative `decimals`**: rounds to the left of the decimal point. Per MS: `FIXED(1234.567, -1)` → `"1,230"`.
- Example matrix from MS docs:

  | Formula | Result |
  |---|---|
  | `FIXED(1234.567, 1)` | `"1,234.6"` |
  | `FIXED(1234.567, -1)` | `"1,230"` |
  | `FIXED(-1234.567, -1, TRUE)` | `"-1,230"` |
  | `FIXED(44.332)` | `"44.33"` |
- Max supported `decimals`: 127. Max significant digits: 15 (standard IEEE-754 envelope).
- Non-numeric `number` → `#VALUE!`.

### Locale coupling
Thousands / decimal glyphs are locale-dependent. `no_commas=TRUE` bypasses the thousands separator entirely.

### Array / spill behavior
Not documented. Spec: lift element-wise over arrays.

### Sources
- [MS — FIXED function](https://support.microsoft.com/en-us/office/fixed-function-ffd5723c-324c-45e9-8b96-e41be2a8274a)

### Candidate harness cases
- `=FIXED(1234.567, 1)` → `"1,234.6"`
- `=FIXED(-1234.5, -2)` → `"-1,200"`
- `=FIXED(44.332)` → `"44.33"`
- `=FIXED(1234.567, 2, TRUE)` → `"1234.57"`

---

## NUMBERVALUE

### Vendor baseline
Excel.

### Signature
```
NUMBERVALUE(text, [decimal_separator], [group_separator])
```
When omitted, `decimal_separator` and `group_separator` default to the **current locale** separators.

### Semantics
Parses `text` into a number using the **explicit** separators supplied, making it a locale-agnostic alternative to `VALUE`. Trailing `%` signs are consumed and treated multiplicatively: `NUMBERVALUE("9%%")` returns `0.0009`, matching the formula `=9%%`.

### Edge cases & errors
- **Empty `text`** (`""`): returns `0`.
- Whitespace inside `text` is ignored.
- If `decimal_separator` or `group_separator` contains multiple characters, only the **first character** is used.
- Multiple occurrences of the group separator inside the integer portion are allowed (e.g. `"1,234,567"`).
- If a group separator appears **after** the decimal separator, returns `#VALUE!`.
- Only one decimal separator is allowed; multiple → `#VALUE!`.
- Any invalid argument → `#VALUE!`.
- Percent signs are additive: each trailing `%` divides the parsed numeric by 100.

### Locale coupling
The whole point of `NUMBERVALUE` is to avoid locale dependency by specifying separators explicitly. When the arguments are omitted, the locale defaults apply — msheet should source those from the user-locale policy (Intl-driven with override).

### Array / spill behavior
Not documented. Spec: lift element-wise over arrays.

### Sources
- [MS — NUMBERVALUE function](https://support.microsoft.com/en-us/office/numbervalue-function-1b05c8cf-2bfa-4437-af70-596c7ea7d879)

### Candidate harness cases
- `=NUMBERVALUE("1.234,56", ",", ".")` → `1234.56`
- `=NUMBERVALUE("2,500.27", ".", ",")` → `2500.27`
- `=NUMBERVALUE("3.5%%")` → `0.00035`
- `=NUMBERVALUE("")` → `0`
- `=NUMBERVALUE("1,234.5,67", ".", ",")` → `#VALUE!` (group separator after decimal)

---

## PERCENT — Unresolved inventory item (no vendor contract)

**Status:** No authoritative vendor contract. This entry does **not** define a signature, semantics, or candidate harness cases — per the source policy, we do not invent specs for functions that no vendor documents.

No function literally named `PERCENT` appears in either the [Microsoft Excel function catalog](https://support.microsoft.com/en-us/office/excel-functions-by-category-5f91f4e9-7b42-46d2-9bd1-63f26a86c0eb) or the [Google Sheets function list](https://support.google.com/docs/table/25273?hl=en). The name most likely originated as either:

- a typo / confusion with Google's `TO_PERCENT` (display-format coercion; documented in this batch), or
- an intended alias for Google's `UNARY_PERCENT(value)` (the function form of the `%` postfix operator), or
- a msheet-specific coinage carried over from the gap-report normalization pass that does not map to any vendor baseline.

**Action required before this becomes harness-spec-able:** `FORMULA_GAP_REPORT.md` should resolve the `PERCENT` row to whichever real vendor function is intended (`UNARY_PERCENT` or `TO_PERCENT`) — or drop it from the inventory entirely if it was a normalization artifact. Only after that resolution does it become appropriate to write signature / semantics / harness-case content here. This entry intentionally stays as a no-contract note to avoid seeding conformity tests for a non-existent vendor surface.

---

## TO_DATE

### Vendor baseline
Google baseline.

### Signature
```
TO_DATE(value)
```

### Semantics
Interprets `value` as a **serial number of days since December 30, 1899** and applies the default date display format to the underlying number. The numeric value itself is unchanged — `TO_DATE` is equivalent to selecting `Format > Number > Date` for the cell. Fractional components represent time-of-day; negative values represent pre-epoch dates.

### Edge cases & errors
- **Non-numeric input**: per Google docs, "`TO_DATE` returns `value` without modification." No coercion, no error, just passthrough. So `TO_DATE("hello")` → `"hello"`.
- Already-a-date input: passthrough (still a date, still formatted).
- String date literals like `"2024-01-01"` are **not** parsed — `TO_DATE` is numeric-only. Use `DATEVALUE` to parse strings.
- `TO_DATE(10/10/2000)` does not do what it looks like: the unquoted expression becomes the arithmetic `10/10/2000` ≈ `0.0005`, which `TO_DATE` then formats as a date near the epoch.

### Locale coupling
The applied display format follows the locale's default short-date pattern. Underlying number is locale-independent.

### Array / spill behavior
Not documented. Spec: lift element-wise over arrays.

### Sources
- [Google — TO_DATE](https://support.google.com/docs/answer/3094239?hl=en)

### Roadmap status
**No intent to implement.** See the batch-level callout. `TO_DATE` is a display-format operation (applies a date format to an already-numeric value); UI/rendering-layer behavior is out of parity scope per [`FORMULA_GAP_REPORT.md`](../../FORMULA_GAP_REPORT.md). No candidate harness cases are specified.

---

## TO_DOLLARS

### Vendor baseline
Google baseline.

### Signature
```
TO_DOLLARS(value)
```

### Semantics
Applies the locale **currency display format** to `value` while keeping the underlying numeric value unchanged. Unlike Excel's `DOLLAR`, the result remains a number and participates in downstream arithmetic. Equivalent to `Format > Number > Currency` from the menu.

### Edge cases & errors
- **Non-numeric input**: "`TO_DOLLARS` returns `value` without modification." Text passes through unchanged.
- Already-formatted numeric values (percent, date): re-formatted as currency (documented but "not typically meaningful").
- Does **not** perform currency exchange — use `GOOGLEFINANCE` for that.

### Locale coupling
Currency symbol, thousands separator, and decimal separator all follow the user locale. The function's name (`DOLLARS`) is misleading — the applied currency is the locale default, not always `$`.

### Array / spill behavior
Not documented. Spec: lift element-wise over arrays.

### Sources
- [Google — TO_DOLLARS](https://support.google.com/docs/answer/3094241?hl=en)

### Roadmap status
**No intent to implement.** See the batch-level callout. `TO_DOLLARS` applies a currency display format; UI/rendering-layer behavior is out of parity scope. No candidate harness cases are specified.

---

## TO_PERCENT

### Vendor baseline
Google baseline.

### Signature
```
TO_PERCENT(value)
```

### Semantics
Applies percentage display formatting to `value`. Uses the interpretation `1 = 100%`. Equivalent to `Format > Number > Percent`. The underlying numeric value is **preserved** — only the display changes.

> Note: Google's own help text is slightly self-contradictory. One passage says `TO_PERCENT` "converts" (implying multiplicative coercion), while its definition as a display-only formatter means the value `0.5` after `TO_PERCENT` is still numerically `0.5` but renders as `50%`. Treat as **display-only**: no multiplication by 100, only formatting.

### Edge cases & errors
- **Non-numeric input**: returns `value` without modification.
- Booleans: coerced via the usual `TRUE=1 / FALSE=0` path.
- Dates / currency inputs: re-skinned as percent (allowed, not typically meaningful).

### Locale coupling
Percent glyph placement and decimal separator follow locale conventions.

### Array / spill behavior
Not documented. Spec: lift element-wise over arrays.

### Sources
- [Google — TO_PERCENT](https://support.google.com/docs/answer/3094284?hl=en)

### Roadmap status
**No intent to implement.** See the batch-level callout. `TO_PERCENT` applies a percent display format (no multiplicative conversion); UI/rendering-layer behavior is out of parity scope. No candidate harness cases are specified.

---

## TO_PURE_NUMBER

### Vendor baseline
Google baseline.

### Signature
```
TO_PURE_NUMBER(value)
```

### Semantics
Strips **display formatting** (currency, percentage, date, custom) from `value`, returning the bare underlying number. The underlying numeric is unchanged; only the format is cleared. For example, a cell holding `0.5` displayed as `50%` becomes `0.5` displayed as `0.5`.

### Edge cases & errors
- **Non-numeric input**: returns `value` without modification (text passes through as-is). This is distinct from `N()`, which coerces to `0` for most non-numerics.
- **Booleans**: per docs, returned unchanged (not coerced to 0/1 as in `N`).
- Dates → their underlying serial number (e.g. `2023-01-01` → `44927`).

### Locale coupling
None — result carries no display format at all.

### Array / spill behavior
Not documented. Spec: lift element-wise over arrays.

### Sources
- [Google — TO_PURE_NUMBER](https://support.google.com/docs/answer/3094243?hl=en)

### Roadmap status
**No intent to implement.** See the batch-level callout. `TO_PURE_NUMBER` strips display formatting from a cell; its only observable effect is UI-layer, which is out of parity scope. No candidate harness cases are specified.

---

## TO_TEXT

### Vendor baseline
Google baseline.

### Signature
```
TO_TEXT(value)
```

### Semantics
Coerces `value` to a **text** representation while preserving the formatted appearance (currency symbol, percent sign, date pattern, decimals). Equivalent to prefixing a literal with `'` in the sheet UI, but programmatic. Compare to Excel's `T(value)`, which returns `""` for non-text inputs rather than stringifying them — `TO_TEXT` **always stringifies**.

### Edge cases & errors
- **Text input**: returned unchanged (no wrapping, no escaping).
- **Number input**: returned as its formatted display string if the cell had formatting; otherwise the natural decimal representation.
- **Boolean input**: rendered as `"TRUE"` / `"FALSE"` (inferred; docs do not detail but this matches Sheets display).
- **Error input**: behavior not explicitly documented — expected to propagate the error.

### Locale coupling
The generated string inherits any display-format locale rules (currency glyph, date tokens, decimal separator).

### Array / spill behavior
Not documented. Spec: lift element-wise over arrays.

### Sources
- [Google — TO_TEXT](https://support.google.com/docs/answer/3094285?hl=en)

### Roadmap status
**No intent to implement.** See the batch-level callout. `TO_TEXT`'s distinctive behavior — preserving the cell's display format in its stringified output — is UI/rendering-coupled, which is out of parity scope. Pure stringification without format preservation overlaps with existing scalar coercion and does not justify a separate function. No candidate harness cases are specified.

---

## Cross-cutting notes for the harness

1. **In-scope vs. out-of-scope members.** The Excel members of this batch — `TEXT`, `DOLLAR`, `FIXED`, `NUMBERVALUE` — are text-producing or text-parsing value-layer functions and are fully harness-feasible. The Google `TO_*` family is deliberately **not** in the parity roadmap (display-format operations are UI-layer; see the batch-level callout). Treat `TO_*` entries as inventory evidence only, not harness targets.
2. **Locale policy for the in-scope text functions.** `TEXT`, `DOLLAR`, and `FIXED` depend on the resolved user locale (thousands/decimal glyph, currency symbol, date pattern). The harness should fix a locale (`en-US`) explicitly — or run matched pairs across locales — to keep assertions stable.
3. **Negative `decimals`.** `DOLLAR` and `FIXED` both round to the left of the decimal point when `decimals < 0`. This is a common edge case and should be explicitly tested.
4. **Unresolved `PERCENT`.** No documented vendor function by that exact name; no signature or candidate cases proposed here. See the `PERCENT` note above — this needs to be reconciled at the gap-report inventory level (probably replacing `PERCENT` with the real `UNARY_PERCENT` or `TO_PERCENT`, or dropping it) before it becomes harness-spec-able.
5. **`NUMBERVALUE` percent additivity.** `NUMBERVALUE("9%%") = 0.0009` — worth a harness case because many implementations mishandle trailing percent stacks.
