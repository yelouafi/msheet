# TEXT — Modern Text + Legacy Byte/DBCS (Unsupported)

Historical note: much of the "modern text" subset here has since shipped. Current implementation evidence lives in [batch-19-lookup-formula-text.md](../formula-function-conformity-audit/batch-19-lookup-formula-text.md) for earlier modern text follow-ons and [batch-28-text-regex.md](../formula-function-conformity-audit/batch-28-text-regex.md) for `REGEX*` and `BAHTTEXT`. This file now mainly acts as archived source research for the still-open `JOIN` / `SPLIT` / `TRANSLATE` lane and the roadmap-excluded legacy byte / DBCS surface.

Forward-looking specification for 25 text-family functions from the pre-implementation research set. The batch mixes three origins:

1. **Excel-native modern text** (Excel 365, 2022–2024 waves): `TEXTAFTER`, `TEXTBEFORE`, `TEXTJOIN`, `TEXTSPLIT`, `UNICHAR`, `UNICODE`, `VALUETOTEXT`, `BAHTTEXT`, `TRANSLATE`, `REGEXTEST`, `REGEXEXTRACT`, `REGEXREPLACE`.
2. **Google-baseline** (Sheets-only or Sheets-first): `SPLIT`, `JOIN`, `REGEXMATCH` (Excel has no direct equivalent at time of writing; `REGEXEXTRACT`/`REGEXREPLACE` exist in both, `REGEXTEST` is Excel 2024+).
3. **Legacy byte-count / DBCS compatibility surface**: `ASC`, `DBCS`, `PHONETIC`, `LEFTB`, `RIGHTB`, `MIDB`, `LENB`, `FINDB`, `SEARCHB`, `REPLACEB` — documented in Part B only for completeness.

This doc will seed future `packages/engine/src/engine/__tests__/` conformity-harness cases; it intentionally does **not** reference the current engine implementation.

Vendor-labelling convention used below:

- `Excel` — documented in Microsoft 365 / Excel 2021+ support docs; Google Sheets may or may not mirror it.
- `Google baseline` — documented first (or only) in Google Sheets; Excel may ship an analogue later.
- `Mixed / both` — present in both vendors with comparable semantics (differences called out).

---

## Part A — Modern Text (active roadmap)

### Summary table (Part A)

| Function | Vendor Baseline | One-line Summary | Primary Source |
|---|---|---|---|
| `TEXTAFTER` | Excel (365) | Return substring after *n*-th occurrence of a delimiter. | [MS Support: TEXTAFTER](https://support.microsoft.com/en-us/office/textafter-function-c8db2546-5b51-416a-9690-c7e6722e90b4) |
| `TEXTBEFORE` | Excel (365) | Return substring before *n*-th occurrence of a delimiter. | [MS Support: TEXTBEFORE](https://support.microsoft.com/en-us/office/textbefore-function-d099c28a-dba8-448e-ac6c-f086d0fa1b29) |
| `TEXTJOIN` | Mixed / both | Concatenate a range / list with a delimiter, optionally skipping empties. | [MS Support: TEXTJOIN](https://support.microsoft.com/en-us/office/textjoin-function-357b449a-ec91-49d0-80c3-0e8fc845691c) |
| `TEXTSPLIT` | Excel (365) | Split text into a 1-D row or 2-D grid using column and row delimiters. | [MS Support: TEXTSPLIT](https://support.microsoft.com/en-us/office/textsplit-function-b1ca414e-4c21-4ca0-b1b7-bdecace8a6e7) |
| `SPLIT` | Google baseline | Split text into a horizontal array around characters or strings. | [Google Docs: SPLIT](https://support.google.com/docs/answer/3094136) |
| `JOIN` | Google baseline | Concatenate 1-D arrays with a delimiter. | [Google Docs: JOIN](https://support.google.com/docs/answer/3094077) |
| `UNICHAR` | Mixed / both | Return Unicode character for a code point (BMP + supplementary). | [MS Support: UNICHAR](https://support.microsoft.com/en-us/office/unichar-function-ffeb64f5-f131-44c6-b332-5cd72f0659b8) |
| `UNICODE` | Mixed / both | Return the Unicode code point of the first character of text. | [MS Support: UNICODE](https://support.microsoft.com/en-us/office/unicode-function-adb74aaa-a2a5-4dde-aff6-966e4e81f16f) |
| `VALUETOTEXT` | Excel (365) | Convert any value to its text representation; strict mode quotes text. | [MS Support: VALUETOTEXT](https://support.microsoft.com/en-us/office/valuetotext-function-5fff61a2-301a-4ab2-9ffa-0a5242a08fea) |
| `TRANSLATE` | Mixed (Excel 2024; Google as `GOOGLETRANSLATE`) | Machine-translate text between natural languages. | [MS Support: TRANSLATE](https://support.microsoft.com/en-us/office/translate-function-d34f71c7-2ffe-409a-9a63-5eb5e91aa3dd) |
| `REGEXEXTRACT` | Mixed / both | Extract the first (or all) regex match(es) from text. | [MS Support: REGEXEXTRACT](https://support.microsoft.com/en-us/office/regexextract-function-4b96c140-9205-4b6e-9fbe-6aa9e783ff57) |
| `REGEXMATCH` | Google baseline | Boolean test whether text matches a regular expression. | [Google Docs: REGEXMATCH](https://support.google.com/docs/answer/3098292) |
| `REGEXREPLACE` | Mixed / both | Replace matches of a regex with a replacement string. | [MS Support: REGEXREPLACE](https://support.microsoft.com/en-us/office/regexreplace-function-9c030bb2-5e47-4efc-bad5-4582d7100897) |
| `REGEXTEST` | Excel (365, 2024) | Boolean test whether any part of text matches a regex. | [MS Support: REGEXTEST](https://support.microsoft.com/en-us/office/regextest-function-7d38200b-5e5c-4196-b4e6-9bff73afbd31) |
| `BAHTTEXT` | Excel | Convert a number to Thai baht words (legal / financial Thai spelling). | [MS Support: BAHTTEXT](https://support.microsoft.com/en-us/office/bahttext-function-5ba4d0b4-abd3-4325-8d22-7a92d59aab9c) |

> **Note on `TRANSLATE`.** Microsoft's `TRANSLATE` (Excel 365, 2024 wave) and Google's `GOOGLETRANSLATE` are **machine-translation** functions over natural languages. Some specs circulating online describe a per-character translation-table function (Unix `tr`-style); no such `TRANSLATE` ships in Excel or Google Sheets. This doc targets the vendor-documented MT semantics. If a per-character variant is desired, it would have to be a msheet-specific extension and should be named differently (e.g. `TRANSLATETABLE`).

---

### `TEXTAFTER`

#### Vendor baseline
`Excel` — Microsoft 365 / Excel 2021+.

#### Signature
```
TEXTAFTER(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])
```

#### Semantics
Returns the substring of `text` that occurs **after** the *n*-th occurrence of `delimiter`.

- `text` — required; source string.
- `delimiter` — required; search string.
- `instance_num` — optional; **default `1`**. Positive values search from the start; negative values from the end (so `-1` = last occurrence).
- `match_mode` — optional; **default `0`** (case-sensitive). `1` = case-insensitive.
- `match_end` — optional; **default `0`**. `1` treats the end of `text` as a virtual delimiter.
- `if_not_found` — optional; **default is the `#N/A` error**. Supplying any value suppresses the error.

Empty `delimiter` matches immediately: searching forward returns the full text; searching backward returns an empty string.

#### Edge cases & errors
- `#N/A` — delimiter not found and `if_not_found` omitted; also when `|instance_num|` exceeds the number of occurrences.
- `#VALUE!` — `instance_num = 0`, or `|instance_num|` larger than `LEN(text)`.
- With `match_end = 1` and `instance_num = 1`, a not-found delimiter returns an empty string (end-of-text counts as delimiter, so "after" is empty).
- With `match_end = 1` and `instance_num = -1`, a not-found delimiter returns the entire string.
- Numeric inputs are coerced to text (Excel text coercion).

#### Array / spill behavior
Scalar per argument; broadcasts to an array when passed an array `text` (implicit array / spill). Not array-native the way `TEXTSPLIT` is.

#### Sources
- [MS Support: TEXTAFTER](https://support.microsoft.com/en-us/office/textafter-function-c8db2546-5b51-416a-9690-c7e6722e90b4)
- [Exceljet: TEXTAFTER](https://exceljet.net/functions/textafter-function) (secondary)

#### Candidate harness cases
| Formula | Expected |
|---|---|
| `=TEXTAFTER("red;green;blue", ";")` | `"green;blue"` |
| `=TEXTAFTER("a.b.c.d", ".", -1)` | `"d"` |
| `=TEXTAFTER("Alpha Beta", "x")` | `#N/A` (no `if_not_found`) |
| `=TEXTAFTER("Alpha Beta", "x", 1, 0, 1)` | `""` (match_end=1, end is virtual delimiter, nothing after it) |
| `=TEXTAFTER("foo-bar", "-", 0)` | `#VALUE!` |

---

### `TEXTBEFORE`

#### Vendor baseline
`Excel` — Microsoft 365 / Excel 2021+.

#### Signature
```
TEXTBEFORE(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])
```

#### Semantics
Mirror of `TEXTAFTER`: returns the substring **before** the *n*-th occurrence of `delimiter`. Same defaults: `instance_num = 1`, `match_mode = 0` (case-sensitive), `match_end = 0` (end-of-text is not treated as a delimiter unless set to `1`), `if_not_found` defaults to `#N/A`.

Empty delimiter: forward search returns empty string (match at position 0); backward search returns the full text.

#### Edge cases & errors
- `#N/A` — delimiter not found and `if_not_found` omitted.
- `#VALUE!` — `instance_num = 0`, or out-of-range values.
- With `match_end = 1` and no delimiter found, the full text is returned (start/end acts as boundary).

#### Array / spill behavior
Scalar; broadcasts when `text` is an array.

#### Sources
- [MS Support: TEXTBEFORE](https://support.microsoft.com/en-us/office/textbefore-function-d099c28a-dba8-448e-ac6c-f086d0fa1b29)

#### Candidate harness cases
| Formula | Expected |
|---|---|
| `=TEXTBEFORE("red;green;blue", ";")` | `"red"` |
| `=TEXTBEFORE("a.b.c.d", ".", -1)` | `"a.b.c"` |
| `=TEXTBEFORE("Alpha Beta", ",")` | `#N/A` |
| `=TEXTBEFORE("Alpha Beta", ",", 1, 0, 1, "?")` | `"Alpha Beta"` (match_end=1, not-found; if_not_found unused because match_end handles it) |

---

### `TEXTJOIN`

#### Vendor baseline
`Mixed / both` — Excel 2019+ and Google Sheets.

#### Signature
```
TEXTJOIN(delimiter, ignore_empty, text1, [text2], ...)
```
Up to 252 `textN` arguments in Excel; each may be a scalar, a range, or an array constant.

#### Semantics
Concatenates every text fragment from `text1..textN` (flattening ranges/arrays in reading order: across rows then columns per vendor) separated by `delimiter`.

- `delimiter` — required; any string, may be empty (pure concatenation). Numeric delimiters are coerced to text.
- `ignore_empty` — required Boolean. `TRUE` skips empty strings and empty cells so you do not get consecutive delimiters; `FALSE` keeps them (producing empty segments).
- `textN` — required at least one.

#### Edge cases & errors
- `#VALUE!` — the resulting string exceeds Excel's 32 767-char cell limit.
- Non-text scalars are coerced to text using general formatting.
- `ignore_empty = FALSE` with all-empty cells still emits pure delimiters: `TEXTJOIN("-", FALSE, "", "", "")` → `"--"`.

#### Array / spill behavior
**Scalar** output; collapses all inputs to a single string. The array-ness lives in the inputs, not the result.

#### Sources
- [MS Support: TEXTJOIN](https://support.microsoft.com/en-us/office/textjoin-function-357b449a-ec91-49d0-80c3-0e8fc845691c)
- [Google Docs: TEXTJOIN](https://support.google.com/docs/answer/7013992)

#### Candidate harness cases
| Formula | Expected |
|---|---|
| `=TEXTJOIN(", ", TRUE, "a", "", "b", "c")` | `"a, b, c"` |
| `=TEXTJOIN(", ", FALSE, "a", "", "b")` | `"a, , b"` |
| `=TEXTJOIN("-", TRUE, {"a","b";"c","d"})` | `"a-b-c-d"` (2-D array flattened) |
| `=TEXTJOIN("", TRUE, "x", 1, TRUE)` | `"x1TRUE"` (scalar coercion) |

---

### `TEXTSPLIT`

#### Vendor baseline
`Excel` — Microsoft 365 (shipped 2022).

#### Signature
```
TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with])
```

#### Semantics
Splits `text` into a 1-D row array (if only `col_delimiter`) or a 2-D grid (if `row_delimiter` also supplied).

- `col_delimiter` — required; string or array constant of multiple alternative delimiters (e.g. `{",",";"}` splits on either).
- `row_delimiter` — optional; when omitted, output is a single row.
- `ignore_empty` — optional; `FALSE` by default. If `TRUE`, consecutive delimiters do not produce empty cells.
- `match_mode` — optional; `0` = case-sensitive (default), `1` = case-insensitive.
- `pad_with` — optional; **default `#N/A`**. Used to fill short rows when the 2-D grid is jagged.

Either `col_delimiter` or `row_delimiter` may be empty string (`""`), but not both.

#### Edge cases & errors
- `#N/A` — default filler for jagged 2-D results when `pad_with` not supplied; surfaces as #N/A cells in the spill.
- `#VALUE!` — both delimiters empty, or result exceeds grid size limits.
- `#NAME?` — Excel versions without TEXTSPLIT.
- Delimiter of length > 1 matches the exact substring.
- Empty `text` with non-empty delimiter → single-cell empty string (or `#CALC!` for entirely empty result depending on vendor build).

#### Array / spill behavior
**Array-native.** Always returns a spilled range; even `TEXTSPLIT("abc", "")` is not valid and must go through delimiter arguments.

#### Sources
- [MS Support: TEXTSPLIT](https://support.microsoft.com/en-us/office/textsplit-function-b1ca414e-4c21-4ca0-b1b7-bdecace8a6e7)

#### Candidate harness cases
| Formula | Expected |
|---|---|
| `=TEXTSPLIT("a,b,c", ",")` | Row array `{"a","b","c"}` |
| `=TEXTSPLIT("a,b;c,d", ",", ";")` | 2-D `{"a","b";"c","d"}` |
| `=TEXTSPLIT("a,,b", ",", , TRUE)` | `{"a","b"}` (empties skipped) |
| `=TEXTSPLIT("a,b;c", ",", ";")` | `{"a","b";"c", #N/A}` (jagged → pad with #N/A by default) |
| `=TEXTSPLIT("a,b;c", ",", ";", , , "")` | `{"a","b";"c",""}` |

---

### `SPLIT`

#### Vendor baseline
`Google baseline` — Google Sheets only; Excel has no direct equivalent (use `TEXTSPLIT`).

#### Signature
```
SPLIT(text, delimiter, [split_by_each], [remove_empty_text])
```

#### Semantics
Splits `text` around `delimiter` into a horizontal array.

- `split_by_each` — optional, **default `TRUE`**. When `TRUE`, each character in `delimiter` is treated as its own delimiter (so `"abc"` splits on `a`, `b`, **and** `c`). When `FALSE`, `delimiter` is used as a whole multi-char separator.
- `remove_empty_text` — optional, **default `TRUE`**. When `TRUE`, consecutive delimiters collapse to one. When `FALSE`, empty cells appear between consecutive delimiters.

The delimiter is **not** included in the output.

#### Edge cases & errors
- Empty `delimiter` → `#VALUE!` (Google returns a "delimiter required" error).
- `text` empty → single empty cell, or nothing if `remove_empty_text = TRUE`.
- Numeric `text` is coerced to string using its display form.

#### Array / spill behavior
**Array-native**, always a single row (horizontal). Unlike `TEXTSPLIT`, no row-delimiter dimension.

#### Sources
- [Google Docs: SPLIT](https://support.google.com/docs/answer/3094136)

#### Candidate harness cases
| Formula | Expected |
|---|---|
| `=SPLIT("1,2,3", ",")` | `{1,2,3}` (horizontal; values may be coerced to numbers when assigned) |
| `=SPLIT("a-b=c", "-=")` | `{"a","b","c"}` (split_by_each=TRUE by default) |
| `=SPLIT("a-b=c", "-=", FALSE)` | `{"a-b=c"}` (treats "-=" as one multi-char delimiter; not present → single cell) |
| `=SPLIT("a,,b", ",")` | `{"a","b"}` (default removes empties) |
| `=SPLIT("a,,b", ",", TRUE, FALSE)` | `{"a","","b"}` |

---

### `JOIN`

#### Vendor baseline
`Google baseline` — Google Sheets. Excel's closest equivalent is `TEXTJOIN` (covered above).

#### Signature
```
JOIN(delimiter, value_or_array1, [value_or_array2, ...])
```

#### Semantics
Concatenates the elements of one or more 1-D arrays using `delimiter`. An empty `delimiter` behaves like `CONCATENATE`.

- Empty cells are **included** as empty strings between delimiters (no `ignore_empty` flag — this is the main semantic difference vs. `TEXTJOIN`).

#### Edge cases & errors
- Passing a 2-D array: Google returns `#VALUE!` ("argument must be a 1-dimensional range").
- Numeric values are coerced to their display string.

#### Array / spill behavior
Scalar result.

#### Sources
- [Google Docs: JOIN](https://support.google.com/docs/answer/3094077)

#### Candidate harness cases
| Formula | Expected |
|---|---|
| `=JOIN("-", {"a","b","c"})` | `"a-b-c"` |
| `=JOIN("", {1,2,3})` | `"123"` |
| `=JOIN(",", {"a","","b"})` | `"a,,b"` (blanks kept) |
| `=JOIN("-", {"a","b";"c","d"})` | `#VALUE!` (2-D not allowed) |

---

### `UNICHAR`

#### Vendor baseline
`Mixed / both` — Excel 2013+ and Google Sheets.

#### Signature
```
UNICHAR(number)
```

#### Semantics
Returns the Unicode character whose code point is `number`. Valid range is **1 .. 1 114 111** (`0x10FFFF`), covering the BMP and the supplementary planes.

MS documentation: the returned character "can be a string of characters, for example in UTF-8 or UTF-16 codes" — meaning for supplementary-plane code points the result is a two-UTF-16-code-unit surrogate pair in Excel's internal UTF-16 representation.

#### Edge cases & errors
- `#VALUE!` — `number = 0`, negative, or larger than `1114111`.
- `#N/A` — `number` is a **partial surrogate** value (the half-range `0xD800..0xDFFF`) that cannot stand alone as a valid code point.
- Non-integer `number` is truncated (Excel/Sheets standard numeric coercion).

#### Array / spill behavior
Scalar with broadcasting.

#### Sources
- [MS Support: UNICHAR](https://support.microsoft.com/en-us/office/unichar-function-ffeb64f5-f131-44c6-b332-5cd72f0659b8)
- [Google Docs: UNICHAR](https://support.google.com/docs/answer/9061514) (secondary)

#### Candidate harness cases
| Formula | Expected |
|---|---|
| `=UNICHAR(65)` | `"A"` |
| `=UNICHAR(128512)` | `"😀"` (supplementary plane; U+1F600) |
| `=UNICHAR(0)` | `#VALUE!` |
| `=UNICHAR(1114112)` | `#VALUE!` (out of range) |
| `=UNICHAR(55357)` | `#N/A` (partial surrogate, U+D83D) |

---

### `UNICODE`

#### Vendor baseline
`Mixed / both` — Excel 2013+ and Google Sheets.

#### Signature
```
UNICODE(text)
```

#### Semantics
Returns the Unicode code point of the **first character** of `text`. For supplementary-plane characters encoded as a surrogate pair, `UNICODE` returns the full code point in the `0x10000..0x10FFFF` range (inverse of `UNICHAR`).

#### Edge cases & errors
- `#VALUE!` — `text` is empty, starts with a partial/lone surrogate, or is not a valid data type.
- Trailing characters are ignored — only the leading character/codepoint matters.

#### Array / spill behavior
Scalar with broadcasting.

#### Sources
- [MS Support: UNICODE](https://support.microsoft.com/en-us/office/unicode-function-adb74aaa-a2a5-4dde-aff6-966e4e81f16f)

#### Candidate harness cases
| Formula | Expected |
|---|---|
| `=UNICODE("A")` | `65` |
| `=UNICODE("😀rest")` | `128512` (U+1F600) |
| `=UNICODE("")` | `#VALUE!` |
| `=UNICHAR(UNICODE("😀"))` | `"😀"` (round-trip) |

---

### `VALUETOTEXT`

#### Vendor baseline
`Excel` — Microsoft 365 (shipped 2020 wave).

#### Signature
```
VALUETOTEXT(value, [format])
```

#### Semantics
Converts `value` to text.

- `format` — optional.
  - `0` (default) — **Concise**: matches general cell formatting. Text is returned without quotes; numbers use their default string form; Booleans uppercase; errors become their error string representation.
  - `1` — **Strict**: text is wrapped in `"..."` double quotes (inner quotes doubled), numbers are output in a literal form suitable for round-tripping, and errors remain **as errors** (not coerced to strings). Strict mode is intended to be parseable by the formula bar.

Any other `format` value → `#VALUE!`.

#### Edge cases & errors
- Format 1 with error input: propagates the error (e.g. `=VALUETOTEXT(1/0, 1)` → `#DIV/0!`).
- Format 0 with error input: returns the error string `"#DIV/0!"` (documented behavior — errors coerce to text).
- Arrays: propagates as text array.

#### Array / spill behavior
Scalar with array propagation (applies to each element of an array argument).

#### Sources
- [MS Support: VALUETOTEXT](https://support.microsoft.com/en-us/office/valuetotext-function-5fff61a2-301a-4ab2-9ffa-0a5242a08fea)

#### Candidate harness cases
| Formula | Expected |
|---|---|
| `=VALUETOTEXT("Hello", 0)` | `"Hello"` |
| `=VALUETOTEXT("Hello", 1)` | `"\"Hello\""` (visible as `"Hello"` including quotes) |
| `=VALUETOTEXT(TRUE, 1)` | `"TRUE"` (no quotes — Booleans unquoted in strict) |
| `=VALUETOTEXT(NA(), 1)` | `#N/A` (error passes through) |
| `=VALUETOTEXT(1.5, 2)` | `#VALUE!` (invalid format flag) |

---

### `TRANSLATE`

#### Vendor baseline
`Mixed` — Excel's `TRANSLATE` (Microsoft 365, 2024 wave) and Google Sheets' `GOOGLETRANSLATE`. Both are **natural-language machine translation**; they require a network service.

#### Signature
Excel:
```
TRANSLATE(text, [source_language], [target_language])
```
Google (function name differs):
```
GOOGLETRANSLATE(text, [source_language], [target_language])
```

#### Semantics
Translates `text` from `source_language` (ISO-639-like code, e.g. `"en"`, `"es"`, `"ja"`) into `target_language`.

- Defaults:
  - `source_language` — if omitted, the service auto-detects (Google accepts the explicit `"auto"` sentinel).
  - `target_language` — if omitted: Excel falls back to the system/display language; Google falls back to the spreadsheet's locale.
- Both support 100+ languages. Exact supported sets come from the MS / Google translation backend.

#### Edge cases & errors
- `#VALUE!` — invalid language code, or `text` type cannot be coerced to string.
- Service errors (throttling, offline, auth) surface as `#BUSY!`, `#CONNECT!`, or vendor-specific transient errors.
- Results are **non-deterministic across dates** (MT models drift). Conformity harness cases must pin a specific, simple phrase or mock the service.
- Excel requires being signed in; Google requires the doc to be able to call the Translate API.

#### Array / spill behavior
Scalar per call; broadcasts elementwise over array `text`.

#### Sources
- [MS Support: TRANSLATE](https://support.microsoft.com/en-us/office/translate-function-d34f71c7-2ffe-409a-9a63-5eb5e91aa3dd)
- [MS Tech Community: Translation functions in Excel](https://techcommunity.microsoft.com/blog/microsoft365insiderblog/new-translation-functions-in-excel-translate-and-detectlanguage/4231456) (secondary, for launch context)
- Google: the `GOOGLETRANSLATE` function — [Google support index](https://support.google.com/docs/table/25273) entry

#### Candidate harness cases
> Because output depends on a live MT model, harness cases should either (a) mock the call or (b) assert on *type* (text, non-empty) and a known-stable short phrase.

| Formula | Expected |
|---|---|
| `=TRANSLATE("Hello", "en", "es")` | `"Hola"` (or service-equivalent; assertion: non-empty text, `LEN > 0`) |
| `=TRANSLATE("Hello", "en", "zz")` | `#VALUE!` (invalid target) |
| `=TRANSLATE("", "en", "es")` | `""` |

---

### `REGEXEXTRACT`

#### Vendor baseline
`Mixed / both` — Excel 365 (2024 wave) and Google Sheets. Syntax differs.

#### Signature
Excel:
```
REGEXEXTRACT(text, pattern, [return_mode], [case_sensitivity])
```
Google:
```
REGEXEXTRACT(text, regular_expression)
```

#### Semantics
Returns the first (or all, or capture groups) regex match(es) from `text`.

- Excel `return_mode`:
  - `0` (default) — first match as a single string.
  - `1` — all matches as a column array.
  - `2` — capture groups from the first match, as a row array.
- Excel `case_sensitivity` — default case-sensitive; pass `1` / `TRUE` to flip to insensitive (MS pattern convention: `0` = case-sensitive, `1` = case-insensitive).
- Google has no mode flag: returns the first match by default; when the pattern contains **capture groups**, it returns each group as a separate cell (row array).

**Regex flavor:**
- Excel: **PCRE2** (MS officially confirms PCRE2 for `REGEXTEST`/`REGEXEXTRACT`/`REGEXREPLACE`).
- Google: **RE2** (no arbitrary lookaround, no backreferences in pattern beyond capture reference for replace; Unicode character classes unsupported).

#### Edge cases & errors
- `#N/A` — no match (Excel).
- `#VALUE!` — invalid regex (compile error), or empty required arg.
- Google: invalid regex surfaces as a `#ERROR!` parser error.
- Input only accepts text; numbers must be coerced via `TEXT(...)` in Google (Excel coerces automatically).

#### Array / spill behavior
Scalar by default; **array-native** when Excel `return_mode` is 1/2 or when Google pattern has capture groups.

#### Sources
- [MS Support: REGEXEXTRACT](https://support.microsoft.com/en-us/office/regexextract-function-4b96c140-9205-4b6e-9fbe-6aa9e783ff57)
- [Google Docs: REGEXEXTRACT](https://support.google.com/docs/answer/3098244)
- [Google RE2 syntax reference](https://github.com/google/re2/wiki/Syntax)

#### Candidate harness cases
| Formula | Expected |
|---|---|
| `=REGEXEXTRACT("order-12345", "[0-9]+")` | `"12345"` |
| `=REGEXEXTRACT("a1 b2 c3", "[a-z][0-9]", 1)` (Excel) | `{"a1";"b2";"c3"}` (column array) |
| `=REGEXEXTRACT("2026-04-18", "(\d{4})-(\d{2})-(\d{2})", 2)` (Excel) | `{"2026","04","18"}` |
| `=REGEXEXTRACT("foo", "[")` | `#VALUE!` (invalid pattern) |
| `=REGEXEXTRACT("foo", "z")` | `#N/A` (no match) |

---

### `REGEXMATCH`

#### Vendor baseline
`Google baseline` — Google Sheets only. (Excel's equivalent is `REGEXTEST`.)

#### Signature
```
REGEXMATCH(text, regular_expression)
```

#### Semantics
Returns `TRUE` if any part of `text` matches `regular_expression`, else `FALSE`. RE2 flavor, case-sensitive by default (use `(?i)` inline flag for case-insensitive). No built-in case-sensitivity argument.

#### Edge cases & errors
- `#ERROR!` — invalid regex.
- `#VALUE!` — non-text `text` input (use `TEXT(...)` to coerce).

#### Array / spill behavior
Scalar; broadcasts over array `text`.

#### Sources
- [Google Docs: REGEXMATCH](https://support.google.com/docs/answer/3098292)
- [Google RE2 syntax](https://github.com/google/re2/wiki/Syntax)

#### Candidate harness cases
| Formula | Expected |
|---|---|
| `=REGEXMATCH("Spreadsheets", "S.r")` | `TRUE` |
| `=REGEXMATCH("Sheets", "sheet")` | `FALSE` (case-sensitive) |
| `=REGEXMATCH("Sheets", "(?i)sheet")` | `TRUE` |
| `=REGEXMATCH("x", "[")` | `#ERROR!` (invalid regex) |

---

### `REGEXREPLACE`

#### Vendor baseline
`Mixed / both` — Excel 365 (2024) and Google Sheets. Excel has additional flags.

#### Signature
Excel:
```
REGEXREPLACE(text, pattern, replacement, [occurrence], [case_sensitivity])
```
Google:
```
REGEXREPLACE(text, regular_expression, replacement)
```

#### Semantics
Replaces matches of `pattern` in `text` with `replacement`.

- Excel `occurrence`:
  - `0` (default) — replace **all** matches.
  - Positive `n` — replace only the *n*-th match from the start.
  - Negative `n` — replace the *n*-th match from the end.
- Excel `case_sensitivity` — default `0` (case-sensitive); `1` = case-insensitive.
- Google: always replaces all matches; case sensitivity must be handled via inline `(?i)` in the pattern.
- Replacement syntax: `$1`, `$2`, ... for capture groups (both vendors). Excel (PCRE2) also supports `\1`-style in some forms; Google (RE2) prefers `$1`.

#### Edge cases & errors
- `#VALUE!` — invalid regex, or `occurrence` out of range (e.g. asking for 3rd match when only 2 exist).
- `#N/A` — Excel when `occurrence` exceeds available matches and caller expects a replacement.
- Numeric `text` coerced to string.

#### Array / spill behavior
Scalar; broadcasts elementwise over array `text`.

#### Sources
- [MS Support: REGEXREPLACE](https://support.microsoft.com/en-us/office/regexreplace-function-9c030bb2-5e47-4efc-bad5-4582d7100897)
- [Google Docs: REGEXREPLACE](https://support.google.com/docs/answer/3098245)

#### Candidate harness cases
| Formula | Expected |
|---|---|
| `=REGEXREPLACE("Spreadsheets", "S.*d", "Bed")` | `"Bed"` |
| `=REGEXREPLACE("2026-04-18", "(\d{4})-(\d{2})-(\d{2})", "$3/$2/$1")` | `"18/04/2026"` |
| `=REGEXREPLACE("a b a b a", "a", "X", 2)` (Excel) | `"a b X b a"` |
| `=REGEXREPLACE("a b a b a", "a", "X", -1)` (Excel) | `"a b a b X"` |
| `=REGEXREPLACE("foo", "[", "x")` | `#VALUE!` |

---

### `REGEXTEST`

#### Vendor baseline
`Excel` — Microsoft 365 (launched 2024 wave with the rest of the regex family).

#### Signature
```
REGEXTEST(text, pattern, [case_sensitivity])
```

#### Semantics
Returns `TRUE` if any part of `text` matches `pattern`, else `FALSE`. PCRE2 flavor. `case_sensitivity` defaults to `0` (case-sensitive); `1` toggles insensitive.

Behaviorally this is the Excel twin of Google's `REGEXMATCH`.

#### Edge cases & errors
- `#VALUE!` — invalid pattern or invalid `case_sensitivity` value.
- Non-text inputs are coerced to text.

#### Array / spill behavior
Scalar; broadcasts elementwise over array `text`.

#### Sources
- [MS Support: REGEXTEST](https://support.microsoft.com/en-us/office/regextest-function-7d38200b-5e5c-4196-b4e6-9bff73afbd31)
- [MS Tech Community: New regex functions in Excel](https://techcommunity.microsoft.com/blog/microsoft365insiderblog/new-regular-expression-regex-functions-in-excel/4226334) (secondary; launch context)

#### Candidate harness cases
| Formula | Expected |
|---|---|
| `=REGEXTEST("order-12345", "\d+")` | `TRUE` |
| `=REGEXTEST("ABC", "abc")` | `FALSE` |
| `=REGEXTEST("ABC", "abc", 1)` | `TRUE` (case-insensitive) |
| `=REGEXTEST("x", "[")` | `#VALUE!` |

---

### `BAHTTEXT`

#### Vendor baseline
`Excel` — long-standing Excel function (legacy locale-specific, but MS still documents it for Microsoft 365).

#### Signature
```
BAHTTEXT(number)
```

#### Semantics
Converts a number to Thai text with the Thai baht currency suffix. The output uses Thai digits/words for the whole-baht amount and satang (hundredths), suffixed with `บาทถ้วน` ("baht exactly") when the number has no fractional part, or `บาทxxสตางค์` form when it does.

Example: `BAHTTEXT(1234)` → `หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน`.

#### Edge cases & errors
- `#VALUE!` — non-numeric input.
- Negative numbers: MS docs do not explicitly define; practitioners recommend wrapping in `ABS(...)` and handling sign separately. Conservative target: keep whatever Excel returns; a harness case should assert shape rather than exact string until confirmed against Excel live.
- Decimals are rounded to two places (baht + satang).
- Zero: returns `ศูนย์บาทถ้วน` (zero baht exactly).
- Very large numbers follow Thai numeric-word grammar (`ล้าน` = million, recursively).

#### Array / spill behavior
Scalar with elementwise broadcasting over an array input.

#### Sources
- [MS Support: BAHTTEXT](https://support.microsoft.com/en-us/office/bahttext-function-5ba4d0b4-abd3-4325-8d22-7a92d59aab9c)

#### Candidate harness cases
| Formula | Expected |
|---|---|
| `=BAHTTEXT(0)` | `"ศูนย์บาทถ้วน"` |
| `=BAHTTEXT(1234)` | `"หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน"` |
| `=BAHTTEXT(1.25)` | `"หนึ่งบาทยี่สิบห้าสตางค์"` |
| `=BAHTTEXT("abc")` | `#VALUE!` |

---

## Part B — Legacy Byte-count / DBCS (roadmap-excluded)

> **Roadmap status: EXCLUDED from main backlog — legacy byte-count / DBCS compatibility surface.**
> Per `FORMULA_GAP_REPORT.md` (§ "More broadly, we are not currently targeting the smaller family of legacy compatibility-text surfaces..."), these functions target double-byte (DBCS) / East-Asian import-fidelity compatibility and are **not parity targets** for msheet. The entries below exist for completeness; each notes its exclusion status explicitly. **These are not conformity-harness targets.** Harness cases are omitted (or limited to a single reference case) intentionally.

### Summary table (Part B)

| Function | Vendor Baseline | One-line Summary | Primary Source |
|---|---|---|---|
| `ASC` | Excel | Convert full-width (double-byte) letters to half-width (single-byte). | [MS Support: ASC](https://support.microsoft.com/en-us/office/asc-function-0b6abf1c-c663-4004-a964-ebc00b723266) |
| `DBCS` / `JIS` | Excel | Convert half-width characters to full-width; `JIS` alias in JP locales. | [MS Support: DBCS](https://support.microsoft.com/en-us/office/dbcs-function-a4025e73-63d2-4958-9423-21a24794c9e5) |
| `PHONETIC` | Excel | Extract the phonetic (furigana) reading from a Japanese text cell. | [MS Support: PHONETIC](https://support.microsoft.com/en-us/office/phonetic-function-9a329dac-0c0f-42f8-9a55-639086988554) |
| `LEFTB` | Excel | `LEFT` but argument counts **bytes**, double-byte chars count as 2. | [MS Support: LEFT/LEFTB](https://support.microsoft.com/en-us/office/left-leftb-functions-9203d2d2-7960-479b-84c6-1ea52b99640c) |
| `RIGHTB` | Excel | `RIGHT` byte-count variant. | [MS Support: RIGHT/RIGHTB](https://support.microsoft.com/en-us/office/right-rightb-functions-240267ee-9afa-4639-a02b-f19e1786cf2f) |
| `MIDB` | Excel | `MID` byte-count variant. | [MS Support: MID/MIDB](https://support.microsoft.com/en-us/office/mid-midb-functions-d5f9e25c-d7d6-472e-b568-4ecb12433028) |
| `LENB` | Excel | `LEN` byte-count variant. | [MS Support: LEN/LENB](https://support.microsoft.com/en-us/office/len-lenb-functions-29236f94-cedc-429d-affd-b5e33d2c67cb) |
| `FINDB` | Excel | `FIND` byte-count variant (case-sensitive). | [MS Support: FIND/FINDB](https://support.microsoft.com/en-us/office/find-findb-functions-c7912941-af2a-4bdf-a553-d0d89b0a0628) |
| `SEARCHB` | Excel | `SEARCH` byte-count variant (case-insensitive, wildcards). | [MS Support: SEARCH/SEARCHB](https://support.microsoft.com/en-us/office/search-searchb-functions-9ab04538-0e55-4719-a72e-b6f54513b495) |
| `REPLACEB` | Excel | `REPLACE` byte-count variant. | [MS Support: REPLACE/REPLACEB](https://support.microsoft.com/en-us/office/replace-replaceb-functions-8d799074-2425-4a8a-84bc-82472868878a) |

All entries below share one context rule that is the core reason they are excluded: **on single-byte locales (including msheet's target locales), they behave identically to their non-`B` counterparts.** They only diverge on DBCS locales (Japanese, Chinese, Korean) where each DBCS character counts as 2 bytes.

---

### `ASC`
- **Signature:** `ASC(text)` — convert each full-width (double-byte) letter or katakana character to its half-width single-byte equivalent.
- **Roadmap:** excluded (East-Asian compatibility; msheet does not target DBCS import fidelity).
- **Harness:** not targeted.

### `DBCS` (alias `JIS` in JP locales)
- **Signature:** `DBCS(text)` — inverse of `ASC`: half-width → full-width.
- **Roadmap:** excluded.
- **Harness:** not targeted.

### `PHONETIC`
- **Signature:** `PHONETIC(reference)` — extract furigana data that Excel stores as ruby metadata alongside Japanese text.
- **Roadmap:** excluded. This function depends on locale-specific cell metadata that msheet does not model.
- **Harness:** not targeted.

### `LEFTB`
- **Signature:** `LEFTB(text, [num_bytes])` — first `num_bytes` bytes of `text` (default 1). DBCS characters count as 2 bytes.
- **Roadmap:** excluded.
- **Harness (reference only):** `=LEFTB("ABC", 2)` → `"AB"` (equals `LEFT` on single-byte locales).

### `RIGHTB`
- **Signature:** `RIGHTB(text, [num_bytes])` — last `num_bytes` bytes (default 1).
- **Roadmap:** excluded.
- **Harness:** not targeted.

### `MIDB`
- **Signature:** `MIDB(text, start_byte, num_bytes)` — byte-indexed substring; may split a DBCS character across boundaries, in which case Excel substitutes a space.
- **Roadmap:** excluded.
- **Harness:** not targeted.

### `LENB`
- **Signature:** `LENB(text)` — returns byte length (`LEN` returns character length).
- **Roadmap:** excluded.
- **Harness:** not targeted.

### `FINDB`
- **Signature:** `FINDB(find_text, within_text, [start_byte])` — like `FIND` but in byte units; case-sensitive, no wildcards.
- **Roadmap:** excluded.
- **Harness:** not targeted.

### `SEARCHB`
- **Signature:** `SEARCHB(find_text, within_text, [start_byte])` — like `SEARCH` but in byte units; case-insensitive, supports `?`/`*` wildcards.
- **Roadmap:** excluded.
- **Harness:** not targeted.

### `REPLACEB`
- **Signature:** `REPLACEB(old_text, start_byte, num_bytes, new_text)` — byte-indexed replacement.
- **Roadmap:** excluded.
- **Harness:** not targeted.

---

## Cross-cutting notes for harness design

1. **PCRE2 vs RE2.** The regex family splits down vendor lines: Excel uses PCRE2, Google uses RE2. For `msheet`, the engine will need to pick a flavor (likely RE2 via a Rust/WASM or JS RE2 port) and document which PCRE2-only features (e.g. lookbehinds, recursive patterns) are intentionally unsupported. Harness cases should tag expected-behavior-per-vendor.
2. **`TEXTSPLIT` pad default is `#N/A`.** When authoring test fixtures, expect `#N/A` as a first-class spill cell, not as a call-level error.
3. **Default-`#N/A` argument semantics** (`TEXTBEFORE`, `TEXTAFTER`, `REGEXEXTRACT`). These are among the functions where omitting the fallback argument and passing `NA()` explicitly must behave identically, which is worth an explicit harness assertion.
4. **Supplementary-plane round-tripping.** `UNICHAR`/`UNICODE` must correctly handle code points above `0xFFFF`; partial-surrogate inputs (`0xD800..0xDFFF`) return `#N/A` (UNICHAR) or `#VALUE!` (UNICODE) per MS docs — these are distinct error kinds and the harness should pin both.
5. **`TRANSLATE` non-determinism.** Natural-language translation output is inherently model-dependent. Harness cases for `TRANSLATE` should either mock the backend or assert shape (non-empty text, length bound) rather than a specific Spanish/French string.
6. **Strict `VALUETOTEXT`** (`format = 1`) must propagate errors as **errors**, not as text. This is the single most-often-missed invariant when implementing this function from memory.
7. **`TEXTJOIN` flattening order** (Excel: reads row-major across the flattened range union) can differ subtly from Google's; harness cases on 2-D inputs should call out the expected order explicitly.
