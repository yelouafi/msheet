# Batch 28: Modern Text Regex Surface

| Function | Impl | Excel Source | Status |
| --- | --- | --- | --- |
| `REGEXEXTRACT` | `text.ts` | [MS](https://support.microsoft.com/en-us/office/regexextract-function-77033a87-4d29-422d-aa00-f0b5b8e906f2) | Aligned with shipped compatibility notes |
| `REGEXREPLACE` | `text.ts` | [MS](https://support.microsoft.com/en-us/office/regexreplace-function-d1cdab9d-2ee8-43d4-8f86-33cbea6af8a9) | Aligned with shipped compatibility notes |
| `REGEXTEST` | `text.ts` | [MS](https://support.microsoft.com/en-us/office/regextest-function-f9b2bbe9-7404-40f0-be70-62c5f9b5d8d4) | Aligned with shipped compatibility notes |
| `REGEXMATCH` | `text.ts` | [Google Sheets](https://support.google.com/docs/answer/3098292) | Compatibility helper; returns `TRUE`/`FALSE` |
| `BAHTTEXT` | `text.ts` | [MS](https://support.microsoft.com/en-us/office/bahttext-function-5ba4d0b4-abd3-4325-8d22-7a92d59aab9c) | Aligned |

## Regex engine decision

Current Excel documentation describes the regex flavor as **PCRE2**. This batch still runs on **JavaScript's native `RegExp` engine**, but now ships a small compatibility shim on top:

- Patterns are compiled with the `u` flag so surrogate pairs and `\p{...}` character classes work consistently.
- `REGEXREPLACE` supports negative `occurrence` values by selecting matches from the end.
- Leading inline `(?i)` / `(?-i)` case toggles are translated into the corresponding JavaScript flags before compilation.
- `REGEXMATCH` is a separate Google-Sheets-style compatibility function that returns a logical `TRUE`/`FALSE` result.

This still leaves a gap versus full PCRE2. The following constructs are **not fully supported** and may error or behave differently than Excel:

- `(?P<name>...)` Python-style named groups — use ES2018's `(?<name>...)` instead.
- Possessive quantifiers `*+`, `++`, `?+` and their bounded variants.
- Inline flag scoping `(?i:...)` / `(?-i:...)` is not supported beyond a leading global `(?i)` / `(?-i)` toggle.
- Atomic groups `(?>...)`.
- `\A` / `\Z` anchors — use `^` / `$` with the default non-multiline mode.
- Character class shorthand `\p{...}` requires the `u` flag; this batch always opts in, so `\p{L}` works but consumers should not rely on legacy non-Unicode behavior for `\w` vs `\p{L}` distinctions.

Other notable contract decisions implemented by this batch:

- `case_sensitivity` follows the Microsoft docs: **`0` (default) means case-sensitive, `1` means case-insensitive**. Any non-zero numeric value is treated as case-insensitive; `0` is treated as case-sensitive.
- `REGEXEXTRACT`:
  - `return_mode=0` returns the first match as text, or `#N/A` if there is no match.
  - `return_mode=1` returns every match as a vertical 1-D spill; no matches return `#N/A`.
  - `return_mode=2` returns the capture groups of the first match as a horizontal 1-D spill. When the pattern contains no capture groups, the whole match is returned as a single-cell row so that the result never collapses to an empty array.
  - An invalid pattern is surfaced as `#VALUE!`.
- `REGEXREPLACE`:
  - `occurrence=0` (default) replaces every non-overlapping match; `occurrence=n>0` replaces only the nth match; `occurrence=n<0` replaces the nth match counting backward from the end.
  - `$1`, `$2`, ... capture-group backreferences in the replacement string are expanded natively by JavaScript's `String.prototype.replace`.
  - A pattern that matches nothing returns the original text unchanged.
- `REGEXTEST` is non-anchored; invalid patterns return `#VALUE!`.
- `REGEXMATCH` follows the Google Sheets contract `REGEXMATCH(text, pattern)` and returns a logical result, not extracted text.

## BAHTTEXT implementation notes

`BAHTTEXT` converts a number to its Thai-script baht/satang currency string. The implementation is a pure JavaScript port that avoids any locale library dependency:

- Coerces the input through `coerceScalarToNumeric`. Non-numeric text that cannot be parsed returns `#VALUE!`.
- Rounds the absolute value to two decimals in the satang domain (`Math.round(|value| * 100)`) so that floating-point jitter does not produce a spurious satang reading.
- Splits the integer baht portion into six-digit chunks and reads each chunk using the standard Thai place-value words (`สิบ`, `ร้อย`, `พัน`, `หมื่น`, `แสน`), joining chunks with `ล้าน`.
- Applies the two Thai reading irregularities:
  - Tens position: a digit of `1` renders as the bare place word (`สิบ`, not `หนึ่งสิบ`), and a digit of `2` renders as `ยี่สิบ`.
  - Units position after a non-zero tens digit: `1` renders as `เอ็ด` (e.g. `21` → `ยี่สิบเอ็ด`, `11` → `สิบเอ็ด`).
- When satang is zero the suffix is ` บาทถ้วน`; otherwise the suffix is `บาท` + satang text + `สตางค์`.
- Negative values are prefixed with `ลบ`.

The Thai digit words are `ศูนย์ หนึ่ง สอง สาม สี่ ห้า หก เจ็ด แปด เก้า` for `0..9`.

## Conformity test coverage

All functions have conformity tests in `text.test.ts`:

- `REGEXEXTRACT`: happy path, `return_mode=1` spill, `return_mode=1` no-match, `return_mode=2` capture groups, `return_mode=2` no-match, case-sensitivity toggle (both `0` and `1`), Unicode `\p{L}` case, invalid pattern, `return_mode=0` no-match, array-lift over a text range.
- `REGEXREPLACE`: capture-group backreferences, targeted occurrence, negative occurrence from the end, no-match passthrough, case-sensitivity toggle (both `0` and `1`), Unicode `\p{L}` replacement, invalid pattern, array-lift over a text range.
- `REGEXTEST`: match, no-match, default case-sensitive behavior, case-insensitive via `1`, leading `(?i)` inline modifier support, explicit `0` parity with default, Unicode `\p{L}` match, invalid pattern, array-lift over a text range.
- `REGEXMATCH`: boolean Google Sheets compatibility behavior.
- `BAHTTEXT`: zero, baht + satang pair, million-chunked integer, negative with `ลบ`, satang rounding, array-lift over a numeric range, non-numeric input error.
