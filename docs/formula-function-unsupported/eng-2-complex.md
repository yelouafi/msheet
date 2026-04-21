# ENG-2 — Engineering: Complex Number Operations (Unsupported)

Historical note: the main `COMPLEX` / `IM*` surface in this file has since shipped in [batch-23-engineering-complex-core.md](../formula-function-conformity-audit/batch-23-engineering-complex-core.md) and [batch-26-engineering-complex-advanced.md](../formula-function-conformity-audit/batch-26-engineering-complex-advanced.md). Keep this file for archived vendor notes such as the `IMLOG` non-function clarification and the Google-only `IMCOTH` / `IMTANH` provenance.

This batch documents Microsoft Excel's engineering-category complex-number functions as a **forward-looking specification** that was originally assembled before the implementation landed. It captures the intended vendor-parity behaviour (Excel primary, Google Sheets secondary) so harness fixtures can be authored from vendor contracts rather than from the current engine.

Across this batch, Excel represents complex numbers as **text strings** in the form `"x+yi"` or `"x+yj"` (e.g. `"3+4i"`, `"-2-1.5j"`). Real-only values may appear as `"3"` or `"3+0i"`. Every binary or variadic function requires **consistent suffix choice** across its complex-text inputs — mixing `i` and `j` in the same call is an error. Constructor `COMPLEX` accepts an optional `[suffix]` argument; IM* functions have no suffix parameter and return a string that uses whichever suffix appeared in the input (defaulting to `i` for `COMPLEX` when the argument is omitted). All input suffixes must be lowercase `i`/`j`; uppercase `I`/`J` is not accepted.

**IMLOG is not a real Microsoft Excel function.** Excel ships three complex logarithm functions only: `IMLN` (natural), `IMLOG10` (base 10), `IMLOG2` (base 2). The name `IMLOG` yields no hit on support.microsoft.com. This doc documents the three that exist and drops `IMLOG` from the batch (the summary table below reflects 28 real functions + a note on the two Google-Sheets-only entries).

**IMCOTH and IMTANH are Google Sheets functions, not Microsoft Excel functions.** They appear in Google's docs (support.google.com/docs) but return no Microsoft Support hit. They are documented in this file against their **Google Sheets vendor baseline** so the harness can exercise them under that baseline if desired; implementers targeting Excel parity may treat them as out-of-scope.

## Summary

| Function | Vendor Baseline | One-line Summary | Primary Source |
|---|---|---|---|
| COMPLEX | Excel | Build a complex text string from real and imaginary coefficients, with optional suffix `"i"` (default) or `"j"`. | [MS COMPLEX](https://support.microsoft.com/en-us/office/complex-function-f0b8f3a9-51cc-4d6d-86fb-3a9362fa4128) |
| IMABS | Excel | Modulus √(x²+y²) of a complex text string. | [MS IMABS](https://support.microsoft.com/en-us/office/imabs-function-b31e73c6-d90c-4062-90bc-8eb351d765a1) |
| IMAGINARY | Excel | Imaginary coefficient y of `"x+yi"`. | [MS IMAGINARY](https://support.microsoft.com/en-us/office/imaginary-function-dd5952fd-473d-44d9-95a1-9a17b23e428a) |
| IMARGUMENT | Excel | Argument θ in radians, in (−π, π]. | [MS IMARGUMENT](https://support.microsoft.com/en-us/office/imargument-function-eed37ec1-23b3-4f59-b9f3-d340358a034a) |
| IMCONJUGATE | Excel | Complex conjugate: negate the imaginary part. | [MS IMCONJUGATE](https://support.microsoft.com/en-us/office/imconjugate-function-2e2fc1ea-f32b-4f9b-9de6-233853bafd42) |
| IMCOS | Excel | Cosine of a complex number. | [MS IMCOS](https://support.microsoft.com/en-us/office/imcos-function-dad75277-f592-4a6b-ad6c-be93a808a53c) |
| IMCOSH | Excel | Hyperbolic cosine of a complex number. | [MS IMCOSH](https://support.microsoft.com/en-us/office/imcosh-function-053e4ddb-4122-458b-be9a-457c405e90ff) |
| IMCOT | Excel | Cotangent of a complex number. | [MS IMCOT](https://support.microsoft.com/en-us/office/imcot-function-dc6a3607-d26a-4d06-8b41-8931da36442c) |
| IMCOTH | Google Sheets (not in Excel) | Hyperbolic cotangent of a complex number. | [GS IMCOTH](https://support.google.com/docs/answer/9366256) |
| IMCSC | Excel | Cosecant of a complex number. | [MS IMCSC](https://support.microsoft.com/en-us/office/imcsc-function-9e158d8f-2ddf-46cd-9b1d-98e29904a323) |
| IMCSCH | Excel | Hyperbolic cosecant of a complex number. | [MS IMCSCH](https://support.microsoft.com/en-us/office/imcsch-function-c0ae4f54-5f09-4fef-8da0-dc33ea2c5ca9) |
| IMDIV | Excel | Quotient of two complex numbers. | [MS IMDIV](https://support.microsoft.com/en-us/office/imdiv-function-a505aff7-af8a-4451-8142-77ec3d74d83f) |
| IMEXP | Excel | Exponential e^z of a complex number. | [MS IMEXP](https://support.microsoft.com/en-us/office/imexp-function-c6f8da1f-e024-4c0c-b802-a60e7147a95f) |
| IMLN | Excel | Natural logarithm of a complex number (principal branch). | [MS IMLN](https://support.microsoft.com/en-us/office/imln-function-32b98bcf-8b81-437c-a636-6fb3aad509d8) |
| IMLOG10 | Excel | Base-10 logarithm of a complex number. | [MS IMLOG10](https://support.microsoft.com/en-us/office/imlog10-function-58200fca-e2a2-4271-8a98-ccd4360213a5) |
| IMLOG2 | Excel | Base-2 logarithm of a complex number. | [MS IMLOG2](https://support.microsoft.com/en-us/office/imlog2-function-152e13b4-bc79-486c-a243-e6a676878c51) |
| IMPOWER | Excel | Complex number raised to a real power (principal branch). | [MS IMPOWER](https://support.microsoft.com/en-us/office/impower-function-210fd2f5-f8ff-4c6a-9d60-30e34fbdef39) |
| IMPRODUCT | Excel | Product of 1–255 complex numbers. | [MS IMPRODUCT](https://support.microsoft.com/en-us/office/improduct-function-2fb8651a-a4f2-444f-975e-8ba7aab3a5ba) |
| IMREAL | Excel | Real coefficient x of `"x+yi"`. | [MS IMREAL](https://support.microsoft.com/en-us/office/imreal-function-d12bc4c0-25d0-4bb3-a25f-ece1938bf366) |
| IMSEC | Excel | Secant of a complex number. | [MS IMSEC](https://support.microsoft.com/en-us/office/imsec-function-6df11132-4411-4df4-a3dc-1f17372459e0) |
| IMSECH | Excel | Hyperbolic secant of a complex number. | [MS IMSECH](https://support.microsoft.com/en-us/office/imsech-function-f250304f-788b-4505-954e-eb01fa50903b) |
| IMSIN | Excel | Sine of a complex number. | [MS IMSIN](https://support.microsoft.com/en-us/office/imsin-function-1ab02a39-a721-48de-82ef-f52bf37859f6) |
| IMSINH | Excel | Hyperbolic sine of a complex number. | [MS IMSINH](https://support.microsoft.com/en-us/office/imsinh-function-dfb9ec9e-8783-4985-8c42-b028e9e8da3d) |
| IMSQRT | Excel | Principal square root of a complex number. | [MS IMSQRT](https://support.microsoft.com/en-us/office/imsqrt-function-e1753f80-ba11-4664-a10e-e17368396b70) |
| IMSUB | Excel | Difference of two complex numbers. | [MS IMSUB](https://support.microsoft.com/en-us/office/imsub-function-2e404b4d-4935-4e85-9f52-cb08b9a45054) |
| IMSUM | Excel | Sum of 1–255 complex numbers. | [MS IMSUM](https://support.microsoft.com/en-us/office/imsum-function-81542999-5f1c-4da6-9ffe-f1d7aaa9457f) |
| IMTAN | Excel | Tangent of a complex number. | [MS IMTAN](https://support.microsoft.com/en-us/office/imtan-function-8478f45d-610a-43cf-8544-9fc0b553a132) |
| IMTANH | Google Sheets (not in Excel) | Hyperbolic tangent of a complex number. | [GS IMTANH](https://support.google.com/docs/answer/9366655) |
| ~~IMLOG~~ | **Not a real Excel function** | Dropped from batch. Excel ships only IMLN, IMLOG10, IMLOG2. | — |

### Parsing & suffix conventions (applies to every IM* function)

- Input accepted: real-only literal (`"3"`, `3`) or `"x+yi"` / `"x-yi"` / `"x+yj"` / `"x-yj"`.
- Pure-imaginary shorthand `"i"`, `"-i"`, `"j"`, `"-j"`, `"2i"`, `"-3.5j"` must parse as `0+1i`, `0-1i`, etc.
- Whitespace inside the text is generally rejected — MS examples always use compact form.
- Output string convention: omit trailing `+0i` (e.g. `IMSUM("3+0i","-3+0i")` returns `"0"`), omit coefficient `1` (`"0+1i"` prints as `"i"`), preserve whichever suffix appeared in the input (fall back to `"i"` when the result was constructed from `COMPLEX` with suffix omitted).
- Suffix consistency: every complex-text argument to a binary/variadic call must use the same suffix. Mixing yields `#VALUE!` (per the MS suffix-consistency note) — harnesses should assert the documented behaviour even though some of the per-function pages omit it.
- Uppercase `I`/`J` or any other suffix character yields `#NUM!` at parse time (or `#VALUE!` for `COMPLEX`'s own `[suffix]` arg, per MS COMPLEX doc).
- Non-numeric / logical (`TRUE`/`FALSE`) inputs yield `#VALUE!` per most IM* function pages (e.g. IMCOT, IMCSC, IMCSCH, IMSEC, IMSECH, IMTAN).

---

## COMPLEX

### Vendor baseline
Excel.

### Signature
`COMPLEX(real_num, i_num, [suffix])`
- `real_num`: number.
- `i_num`: number.
- `[suffix]`: `"i"` (default) or `"j"`.

### Semantics
Builds the text string `"x+yi"` (or `"x+yj"`) from its two numeric coefficients. Normalisation rules as per the parsing conventions above: drop `+0i`, drop coefficient `1`, etc. When `real_num == 0 && i_num == 0`, returns `"0"`.

### Edge cases & errors
- `real_num` or `i_num` non-numeric → `#VALUE!`.
- `[suffix]` other than lowercase `"i"` or `"j"` (including uppercase `"I"`, `"J"`) → `#VALUE!`.
- `COMPLEX(0, 1)` → `"i"`; `COMPLEX(1, 0)` → `"1"`; `COMPLEX(0, −1)` → `"-i"`.

### Array / spill behavior
MS docs are silent. Forward-looking: expect scalar-only today; future lifting to dynamic arrays likely follows generic calc-engine broadcast rules.

### Sources
- [MS COMPLEX](https://support.microsoft.com/en-us/office/complex-function-f0b8f3a9-51cc-4d6d-86fb-3a9362fa4128)

### Candidate harness cases
- `=COMPLEX(3, 4) = "3+4i"`
- `=COMPLEX(3, 4, "j") = "3+4j"`
- `=COMPLEX(0, 1) = "i"`
- `=COMPLEX(3, 4, "I") → #VALUE!` (uppercase suffix)

---

## IMABS

### Vendor baseline
Excel.

### Signature
`IMABS(inumber)`

### Semantics
Modulus `|z| = √(x² + y²)` for `z = x + yi`. Returns a non-negative real number.

### Edge cases & errors
- Malformed text → `#NUM!`.
- Logical inputs → `#VALUE!`.
- `IMABS("0")` → `0`; `IMABS("-3")` → `3`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMABS](https://support.microsoft.com/en-us/office/imabs-function-b31e73c6-d90c-4062-90bc-8eb351d765a1)

### Candidate harness cases
- `=IMABS("5+12i") = 13`
- `=IMABS("3-4j") = 5`
- `=IMABS("3+4I") → #NUM!` (uppercase suffix invalid)

---

## IMAGINARY

### Vendor baseline
Excel.

### Signature
`IMAGINARY(inumber)`

### Semantics
Returns `y` from `"x+yi"`.

### Edge cases & errors
- `IMAGINARY("3+4i")` → `4`; `IMAGINARY("0-j")` → `-1`; `IMAGINARY(4)` → `0`.
- Malformed text → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMAGINARY](https://support.microsoft.com/en-us/office/imaginary-function-dd5952fd-473d-44d9-95a1-9a17b23e428a)

### Candidate harness cases
- `=IMAGINARY("3+4i") = 4`
- `=IMAGINARY("0-j") = -1`
- `=IMAGINARY("notacomplex") → #NUM!`

---

## IMARGUMENT

### Vendor baseline
Excel.

### Signature
`IMARGUMENT(inumber)`

### Semantics
Returns the argument θ = `atan2(y, x)` in radians. Standard branch: result lies in `(-π, π]`.

### Edge cases & errors
- `IMARGUMENT("0")` — MS docs are silent on this edge; conventional (C99 `atan2(0,0)`) returns `0`. Harness should assert observed Excel behaviour and flag any discrepancy.
- Malformed text → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMARGUMENT](https://support.microsoft.com/en-us/office/imargument-function-eed37ec1-23b3-4f59-b9f3-d340358a034a)

### Candidate harness cases
- `=IMARGUMENT("3+4i") ≈ 0.9272952180016122` (radians)
- `=IMARGUMENT("-1+0i") ≈ 3.141592653589793` (π, upper bound of range)
- `=IMARGUMENT("bogus") → #NUM!`

---

## IMCONJUGATE

### Vendor baseline
Excel.

### Signature
`IMCONJUGATE(inumber)`

### Semantics
Returns `x − yi` from `x + yi`. Preserves the input's suffix in the returned string.

### Edge cases & errors
- Malformed text → `#NUM!`.
- Real-only input → real number string unchanged (imaginary part was 0, now `-0`, reported as `x`).

### Array / spill behavior
Docs silent.

### Sources
- [MS IMCONJUGATE](https://support.microsoft.com/en-us/office/imconjugate-function-2e2fc1ea-f32b-4f9b-9de6-233853bafd42)

### Candidate harness cases
- `=IMCONJUGATE("3+4i") = "3-4i"`
- `=IMCONJUGATE("5-2j") = "5+2j"`
- `=IMCONJUGATE("3+4I") → #NUM!`

---

## IMCOS

### Vendor baseline
Excel.

### Signature
`IMCOS(inumber)`

### Semantics
`cos(x+yi) = cos(x)·cosh(y) − i·sin(x)·sinh(y)`.

### Edge cases & errors
- Malformed text → `#NUM!`.
- Logical → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMCOS](https://support.microsoft.com/en-us/office/imcos-function-dad75277-f592-4a6b-ad6c-be93a808a53c)

### Candidate harness cases
- `=IMCOS("1+i") ≈ "0.833730025131149-0.988897705762865i"`
- `=IMCOS(TRUE) → #VALUE!`

---

## IMCOSH

### Vendor baseline
Excel.

### Signature
`IMCOSH(inumber)`

### Semantics
`cosh(x+yi) = cosh(x)·cos(y) + i·sinh(x)·sin(y)`.

### Edge cases & errors
- Malformed text → `#NUM!`; logical → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMCOSH](https://support.microsoft.com/en-us/office/imcosh-function-053e4ddb-4122-458b-be9a-457c405e90ff)

### Candidate harness cases
- `=IMCOSH("4+3i") = "-27.0349456030742+3.85115333481178i"`
- `=IMCOSH("garbage") → #NUM!`

---

## IMCOT

### Vendor baseline
Excel.

### Signature
`IMCOT(inumber)`

### Semantics
`cot(z) = cos(z)/sin(z)`.

### Edge cases & errors
- Malformed text → `#NUM!`; logical → `#VALUE!`.
- `IMCOT("0")` → `#NUM!` / `#DIV/0!` (division by zero; harness should confirm which code Excel emits).

### Array / spill behavior
Docs silent.

### Sources
- [MS IMCOT](https://support.microsoft.com/en-us/office/imcot-function-dc6a3607-d26a-4d06-8b41-8931da36442c)

### Candidate harness cases
- `=IMCOT("4+3i") ≈ "0.00490118239430447-0.999266927805902i"`
- `=IMCOT("0") → #NUM!` (or `#DIV/0!` — confirm live)

---

## IMCOTH

### Vendor baseline
**Google Sheets only.** Not a Microsoft Excel function — do not assert parity against Excel. Included for completeness because the batch listed it.

### Signature
`IMCOTH(number)`

### Semantics
`coth(z) = cosh(z)/sinh(z)`. Accepts a COMPLEX result, a real number (treated as `z+0i`), or a `"x+yi"` / `"x+yj"` string.

### Edge cases & errors
- Invalid complex input → error (Google docs say simply "an error").
- `IMCOTH(0)` → pole → error.

### Array / spill behavior
Docs silent.

### Sources
- [GS IMCOTH](https://support.google.com/docs/answer/9366256)

### Candidate harness cases
- `=IMCOTH("3+2i") ≈ "0.996757796569358+0.00373971037633696i"`
- `=IMCOTH(3.5) ≈ 1.00182542850644`
- `=IMCOTH("garbage") → #NUM!` (mapped error)

---

## IMCSC

### Vendor baseline
Excel.

### Signature
`IMCSC(inumber)`

### Semantics
`csc(z) = 1/sin(z)`.

### Edge cases & errors
- Malformed text → `#NUM!`; logical → `#VALUE!`.
- `IMCSC("0")` → pole (expect `#NUM!` or `#DIV/0!`).

### Array / spill behavior
Docs silent.

### Sources
- [MS IMCSC](https://support.microsoft.com/en-us/office/imcsc-function-9e158d8f-2ddf-46cd-9b1d-98e29904a323)

### Candidate harness cases
- `=IMCSC("4+3i") ≈ "-0.0754898329158637+0.0648774713706355i"`
- `=IMCSC("4+3I") → #NUM!`

---

## IMCSCH

### Vendor baseline
Excel.

### Signature
`IMCSCH(inumber)`

### Semantics
`csch(z) = 1/sinh(z)`.

### Edge cases & errors
- Malformed text → `#NUM!`; logical → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMCSCH](https://support.microsoft.com/en-us/office/imcsch-function-c0ae4f54-5f09-4fef-8da0-dc33ea2c5ca9)

### Candidate harness cases
- `=IMCSCH("4+3i") ≈ "-0.036275889628626-0.0051744731840194i"`
- `=IMCSCH(TRUE) → #VALUE!`

---

## IMDIV

### Vendor baseline
Excel.

### Signature
`IMDIV(inumber1, inumber2)`

### Semantics
Complex division: `(a+bi)/(c+di) = ((ac+bd) + (bc−ad)i)/(c² + d²)`. Result uses whichever suffix both inputs share.

### Edge cases & errors
- Divisor `"0"` or `"0+0i"` → `#NUM!` (complex division by zero).
- Malformed text → `#NUM!`.
- **Mixed suffixes** (`"3+4i"` ÷ `"1+2j"`) → `#VALUE!` per suffix-consistency rule.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMDIV](https://support.microsoft.com/en-us/office/imdiv-function-a505aff7-af8a-4451-8142-77ec3d74d83f)

### Candidate harness cases
- `=IMDIV("-238+240i","10+24i") = "5+12i"`
- `=IMDIV("6+8j","2+0j") = "3+4j"` (suffix preserved)
- `=IMDIV("3+4i","1+2j") → #VALUE!` (mixed suffixes)
- `=IMDIV("1+i","0") → #NUM!`

---

## IMEXP

### Vendor baseline
Excel.

### Signature
`IMEXP(inumber)`

### Semantics
`exp(x+yi) = eˣ·(cos(y) + i·sin(y))`.

### Edge cases & errors
- Malformed text → `#NUM!`.
- Very large real part may overflow → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMEXP](https://support.microsoft.com/en-us/office/imexp-function-c6f8da1f-e024-4c0c-b802-a60e7147a95f)

### Candidate harness cases
- `=IMEXP("1+i") ≈ "1.46869393991589+2.28735528717884i"`
- `=IMEXP("0") = "1"`

---

## IMLN

### Vendor baseline
Excel.

### Signature
`IMLN(inumber)`

### Semantics
Principal natural log: `ln(z) = ln|z| + i·arg(z)`, with `arg(z) ∈ (−π, π]` (same branch as `IMARGUMENT`). Returned string preserves input suffix.

### Edge cases & errors
- `IMLN("0")` → pole → `#NUM!`.
- Negative real input (e.g. `"-1"`): imaginary part of result is `π`, NOT an error. Excel evaluates the principal branch.
- Malformed text → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMLN](https://support.microsoft.com/en-us/office/imln-function-32b98bcf-8b81-437c-a636-6fb3aad509d8)

### Candidate harness cases
- `=IMLN("3+4i") ≈ "1.6094379124341+0.927295218001612i"`
- `=IMLN("-1") ≈ "0+3.14159265358979i"` (principal branch, no error)
- `=IMLN("0") → #NUM!`

---

## IMLOG10

### Vendor baseline
Excel.

### Signature
`IMLOG10(inumber)`

### Semantics
`log₁₀(z) = IMLN(z) / ln(10)`. Principal branch follows IMLN.

### Edge cases & errors
- `IMLOG10("0")` → `#NUM!`.
- Negative real → imaginary component `π/ln(10) ≈ 1.3643`, no error.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMLOG10](https://support.microsoft.com/en-us/office/imlog10-function-58200fca-e2a2-4271-8a98-ccd4360213a5)

### Candidate harness cases
- `=IMLOG10("3+4i") ≈ "0.698970004336019+0.402719196273373i"`
- `=IMLOG10("0") → #NUM!`

---

## IMLOG2

### Vendor baseline
Excel.

### Signature
`IMLOG2(inumber)`

### Semantics
`log₂(z) = IMLN(z) / ln(2)`. Principal branch follows IMLN.

### Edge cases & errors
- `IMLOG2("0")` → `#NUM!`.
- Negative real → imaginary component `π/ln(2) ≈ 4.5324`, no error.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMLOG2](https://support.microsoft.com/en-us/office/imlog2-function-152e13b4-bc79-486c-a243-e6a676878c51)

### Candidate harness cases
- `=IMLOG2("3+4i") ≈ "2.32192809488736+1.33780421245098i"`
- `=IMLOG2("0") → #NUM!`

---

## IMPOWER

### Vendor baseline
Excel.

### Signature
`IMPOWER(inumber, number)`
- `inumber`: complex-text.
- `number`: real exponent (integer, fractional, or negative).

### Semantics
Computes `zⁿ` via polar form: `zⁿ = rⁿ · (cos(nθ) + i·sin(nθ))` where `r = |z|`, `θ = arg(z) ∈ (−π, π]`. This is the **principal branch**; for non-integer `n` with negative real `z`, the result picks the principal root via `θ = π`, not `θ = -π`.

### Edge cases & errors
- Integer exponent on `"0"`: `IMPOWER("0", 0)` → `#NUM!` (0⁰ indeterminate); `IMPOWER("0", n)` for `n>0` → `"0"`; for `n<0` → `#NUM!`.
- Fractional exponent with `z = 0` and `n > 0` → `"0"`.
- Non-numeric `number` → `#VALUE!`.
- Malformed `inumber` → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMPOWER](https://support.microsoft.com/en-us/office/impower-function-210fd2f5-f8ff-4c6a-9d60-30e34fbdef39)

### Candidate harness cases
- `=IMPOWER("2+3i", 3) ≈ "-46+9i"` (integer exponent)
- `=IMPOWER("-1", 0.5) ≈ "6.12323399573677E-17+i"` (principal √(−1) = i, real part floats to ~0)
- `=IMPOWER("0", -1) → #NUM!`
- `=IMPOWER("3+4i", "x") → #VALUE!`

---

## IMPRODUCT

### Vendor baseline
Excel.

### Signature
`IMPRODUCT(inumber1, [inumber2], …)` — 1 to 255 args.

### Semantics
Associative product of all complex-text arguments. Real scalars are promoted to `r+0i`.

### Edge cases & errors
- Any malformed arg → `#NUM!`.
- Mixed suffixes across args → `#VALUE!`.
- Logical → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMPRODUCT](https://support.microsoft.com/en-us/office/improduct-function-2fb8651a-a4f2-444f-975e-8ba7aab3a5ba)

### Candidate harness cases
- `=IMPRODUCT("3+4i","5-3i") = "27+11i"`
- `=IMPRODUCT("1+2i", 30) = "30+60i"` (real scalar coerced)
- `=IMPRODUCT("1+2i","3+4j") → #VALUE!` (mixed suffixes)

---

## IMREAL

### Vendor baseline
Excel.

### Signature
`IMREAL(inumber)`

### Semantics
Returns `x` from `"x+yi"`.

### Edge cases & errors
- Real-only input → the number itself. `IMREAL("3.5")` → `3.5`.
- Malformed text → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMREAL](https://support.microsoft.com/en-us/office/imreal-function-d12bc4c0-25d0-4bb3-a25f-ece1938bf366)

### Candidate harness cases
- `=IMREAL("6-9i") = 6`
- `=IMREAL("i") = 0`
- `=IMREAL("3+4I") → #NUM!`

---

## IMSEC

### Vendor baseline
Excel.

### Signature
`IMSEC(inumber)`

### Semantics
`sec(z) = 1/cos(z)`.

### Edge cases & errors
- Malformed text → `#NUM!`; logical → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMSEC](https://support.microsoft.com/en-us/office/imsec-function-6df11132-4411-4df4-a3dc-1f17372459e0)

### Candidate harness cases
- `=IMSEC("4+3i") ≈ "-0.0652940278579471-0.0752249603027732i"`
- `=IMSEC(TRUE) → #VALUE!`

---

## IMSECH

### Vendor baseline
Excel.

### Signature
`IMSECH(inumber)`

### Semantics
`sech(z) = 1/cosh(z)`.

### Edge cases & errors
- Malformed text → `#NUM!`; logical → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMSECH](https://support.microsoft.com/en-us/office/imsech-function-f250304f-788b-4505-954e-eb01fa50903b)

### Candidate harness cases
- `=IMSECH("4+3i") ≈ "-0.0362534969158689-0.00516434460775318i"`
- `=IMSECH(TRUE) → #VALUE!`

---

## IMSIN

### Vendor baseline
Excel.

### Signature
`IMSIN(inumber)`

### Semantics
`sin(x+yi) = sin(x)·cosh(y) + i·cos(x)·sinh(y)`.

### Edge cases & errors
- Malformed text → `#NUM!`; logical → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMSIN](https://support.microsoft.com/en-us/office/imsin-function-1ab02a39-a721-48de-82ef-f52bf37859f6)

### Candidate harness cases
- `=IMSIN("4+3i") ≈ "-7.61923172032141-6.548120040911i"`
- `=IMSIN("garbage") → #NUM!`

---

## IMSINH

### Vendor baseline
Excel.

### Signature
`IMSINH(inumber)`

### Semantics
`sinh(x+yi) = sinh(x)·cos(y) + i·cosh(x)·sin(y)`.

### Edge cases & errors
- Malformed text → `#NUM!`; logical → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMSINH](https://support.microsoft.com/en-us/office/imsinh-function-dfb9ec9e-8783-4985-8c42-b028e9e8da3d)

### Candidate harness cases
- `=IMSINH("0") = "0"`
- `=IMSINH("4+3i") ≈ "-27.0168132580039+3.85373803791938i"`

---

## IMSQRT

### Vendor baseline
Excel.

### Signature
`IMSQRT(inumber)`

### Semantics
Principal square root: `√z = √r · (cos(θ/2) + i·sin(θ/2))` with `r = |z|`, `θ = arg(z) ∈ (−π, π]`. Result has non-negative real part; when real part is zero, imaginary part is non-negative.

### Edge cases & errors
- `IMSQRT("0")` → `"0"`.
- Malformed text → `#NUM!`.
- `IMSQRT("-1")` → `"6.12323399573677E-17+i"` (principal, `θ=π` → θ/2=π/2).

### Array / spill behavior
Docs silent.

### Sources
- [MS IMSQRT](https://support.microsoft.com/en-us/office/imsqrt-function-e1753f80-ba11-4664-a10e-e17368396b70)

### Candidate harness cases
- `=IMSQRT("1+i") ≈ "1.09868411346781+0.455089860562227i"`
- `=IMSQRT("0") = "0"`
- `=IMSQRT("-4") ≈ "1.22464679914735E-16+2i"` (principal root)

---

## IMSUB

### Vendor baseline
Excel.

### Signature
`IMSUB(inumber1, inumber2)`

### Semantics
`(a+bi) − (c+di) = (a−c) + (b−d)i`. Preserves shared suffix.

### Edge cases & errors
- Malformed → `#NUM!`.
- Mixed suffixes → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMSUB](https://support.microsoft.com/en-us/office/imsub-function-2e404b4d-4935-4e85-9f52-cb08b9a45054)

### Candidate harness cases
- `=IMSUB("13+4i","5+3i") = "8+i"`
- `=IMSUB("3+4i","3+4j") → #VALUE!` (mixed suffix)

---

## IMSUM

### Vendor baseline
Excel.

### Signature
`IMSUM(inumber1, [inumber2], …)` — 1 to 255 args.

### Semantics
Sum of all complex-text arguments; real scalars promoted to `r+0i`.

### Edge cases & errors
- Any malformed arg → `#NUM!`.
- Mixed suffixes across args → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMSUM](https://support.microsoft.com/en-us/office/imsum-function-81542999-5f1c-4da6-9ffe-f1d7aaa9457f)

### Candidate harness cases
- `=IMSUM("3+4i","5+3i") = "8+7i"`
- `=IMSUM("3+4i","5+3j") → #VALUE!` (mixed suffixes)
- `=IMSUM("3+4i","-3-4i") = "0"`

---

## IMTAN

### Vendor baseline
Excel.

### Signature
`IMTAN(inumber)`

### Semantics
`tan(z) = sin(z)/cos(z)`.

### Edge cases & errors
- Malformed → `#NUM!`; logical → `#VALUE!`.
- Poles at `z = (k+½)π` on the real axis: expect `#NUM!` or very large modulus depending on floating-point cos.

### Array / spill behavior
Docs silent.

### Sources
- [MS IMTAN](https://support.microsoft.com/en-us/office/imtan-function-8478f45d-610a-43cf-8544-9fc0b553a132)

### Candidate harness cases
- `=IMTAN("4+3i") ≈ "0.00490825806749606+1.00070953606723i"`
- `=IMTAN(TRUE) → #VALUE!`

---

## IMTANH

### Vendor baseline
**Google Sheets only.** Not a Microsoft Excel function.

### Signature
`IMTANH(number)`

### Semantics
`tanh(z) = sinh(z)/cosh(z)`. Accepts COMPLEX result, real number, or `"x+yi"`/`"x+yj"` string.

### Edge cases & errors
- Invalid complex input → error (Google docs say simply "an error").

### Array / spill behavior
Docs silent.

### Sources
- [GS IMTANH](https://support.google.com/docs/answer/9366655)

### Candidate harness cases
- `=IMTANH("3+2i") ≈ "1.00323862735361-0.00376402564150425i"`
- `=IMTANH(3.5) ≈ 0.998177897611199`
- `=IMTANH("garbage") → #NUM!` (mapped error)

---

## Cross-cutting harness guidance

- **Tolerance**: prefer numeric comparison after parsing result back to `(real, imag)` with a per-component tolerance (e.g. `1e-10`) rather than string-equality. Excel formats to ~15 significant digits with non-canonical rounding; string equality is fragile across vendors.
- **Suffix policy**: harness fixtures should assert both the `"i"` and `"j"` paths, and always include at least one mixed-suffix negative (`#VALUE!`).
- **Normalization round-trip**: add fixtures for `COMPLEX(0,0) = "0"`, `COMPLEX(0,1) = "i"`, `COMPLEX(1,0) = "1"`, `COMPLEX(1,-1) = "1-i"`.
- **Principal-branch sentinels**: for IMLN, IMLOG10, IMLOG2, IMSQRT, IMPOWER (fractional), include at least one negative-real input to pin the principal-branch choice (`θ = π`, not `-π`).
- **Google-only functions**: mark `IMCOTH` / `IMTANH` fixtures with a `vendor: google` tag so Excel-parity runs can skip them.
