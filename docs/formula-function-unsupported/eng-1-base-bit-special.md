# ENG-1 — Engineering: Base Conversion, Bit Ops, CONVERT, Bessel, Error, Delta/Gestep (Unsupported)

Historical note: the functions in this batch have since landed across [batch-10-engineering-base-conversion.md](../formula-function-conformity-audit/batch-10-engineering-base-conversion.md), [batch-11-engineering-bitwise-step.md](../formula-function-conformity-audit/batch-11-engineering-bitwise-step.md), [batch-17-math-special.md](../formula-function-conformity-audit/batch-17-math-special.md), [batch-22-engineering-convert.md](../formula-function-conformity-audit/batch-22-engineering-convert.md), and [batch-27-engineering-bessel.md](../formula-function-conformity-audit/batch-27-engineering-bessel.md). Keep this file as archived source research only.

This batch scopes 28 Excel engineering functions as a forward-looking research set from before implementation. Nothing below describes the current engine — every reference is to Microsoft Excel Support / Learn (with a few Google Sheets fallbacks where MS URLs were unreachable at time of writing). The base-conversion and bit-op sections lean heavily on two's-complement semantics, because that is the single highest-density source of subtle bugs when reimplementing the family from scratch.

## Summary

| Function | Vendor Baseline | One-line Summary | Primary Source |
| --- | --- | --- | --- |
| BIN2DEC | Excel | Binary text (≤10 chars, two's complement) → signed decimal. | [MS](https://support.microsoft.com/en-us/office/bin2dec-function-63905b57-b3a0-453d-99f4-647bb519cd6c) |
| BIN2HEX | Excel | Binary → hex text; optional `[places]` padding; negatives spill to 10 hex chars. | [MS](https://support.microsoft.com/en-us/office/bin2hex-function-0375e507-f5e5-4077-9af8-28d84f9f41cc) |
| BIN2OCT | Excel | Binary → octal text; optional `[places]`; negatives → 10-char two's complement. | [MS](https://support.microsoft.com/en-us/office/bin2oct-function-0a4e01ba-ac8d-4158-9b29-16c25c4c23fd) |
| DEC2BIN | Excel | Decimal integer in −512..511 → binary text; negatives produce 10-bit two's complement. | [MS](https://support.microsoft.com/en-us/office/dec2bin-function-0f63dd0e-5d1a-42d8-b511-5bf5c6d43838) |
| DEC2HEX | Excel | Decimal integer in −2³⁹..2³⁹−1 → hex text; negatives produce 10 hex chars (40-bit). | [MS](https://support.microsoft.com/en-us/office/dec2hex-function-6344ee8b-b6b5-4c6a-a672-f64666704619) |
| DEC2OCT | Excel | Decimal integer in −2²⁹..2²⁹−1 → octal text; negatives produce 10 octal chars (30-bit). | [MS](https://support.microsoft.com/en-us/office/dec2oct-function-c9d835ca-20b7-40c4-8a9e-d3be351ce00f) |
| HEX2BIN | Excel | Hex text (≤10 chars, two's complement) → binary text; restricted to 10-bit range. | [MS](https://support.microsoft.com/en-us/office/hex2bin-function-a13aafaa-5737-4920-8424-643e581828c1) |
| HEX2DEC | Excel | Hex text (≤10 chars) → signed decimal via 40-bit two's complement. | [MS](https://support.microsoft.com/en-us/office/hex2dec-function-8c8c3155-9f37-45a5-a3ee-ee5379ef106e) |
| HEX2OCT | Excel | Hex text (≤10 chars) → octal text; restricted to 30-bit range. | [MS](https://support.microsoft.com/en-us/office/hex2oct-function-54d52808-5d19-4bd0-8a63-1096a5d11912) |
| OCT2BIN | Excel | Octal text (≤10 chars) → binary text; restricted to 10-bit range. | [MS](https://support.microsoft.com/en-us/office/oct2bin-function-55383471-3c56-4d27-9522-1a8ec646c589) |
| OCT2DEC | Excel | Octal text (≤10 chars) → signed decimal via 30-bit two's complement. | [MS](https://support.microsoft.com/en-us/office/oct2dec-function-87606014-cb98-44b2-8dbb-e48f8c1b847f) |
| OCT2HEX | Excel | Octal text (≤10 chars) → hex text; negatives produce 10 hex chars. | [MS](https://support.microsoft.com/en-us/office/oct2hex-function-912175b4-d497-41b4-a029-221f051b858f) |
| BITAND | Excel | Bitwise AND on integers in `[0, 2⁴⁸−1]`. | [MS](https://support.microsoft.com/en-us/office/bitand-function-8a2be3d7-91c3-4b48-9517-64548008563a) |
| BITLSHIFT | Excel | Left shift, `|shift_amount| ≤ 53`; negative shift flips direction. | [MS](https://support.microsoft.com/en-us/office/bitlshift-function-c55bb27e-cacd-4c7c-b258-d80861a03c9c) |
| BITOR | Excel | Bitwise OR on integers in `[0, 2⁴⁸−1]`. | [MS](https://support.microsoft.com/en-us/office/bitor-function-f6ead5c8-5b98-4c9e-9053-8ad5234919b2) |
| BITRSHIFT | Excel | Right shift, `|shift_amount| ≤ 53`; negative shift flips direction. | [MS](https://support.microsoft.com/en-us/office/bitrshift-function-274d6996-f42c-4743-abdb-4ff95351222c) |
| BITXOR | Excel | Bitwise XOR on integers in `[0, 2⁴⁸−1]`. | [MS](https://support.microsoft.com/en-us/office/bitxor-function-c81306a1-03f9-4e89-85ac-b86c3cba10e4) |
| CONVERT | Excel | Unit conversion across 13 categories; cross-category pair → `#N/A`. | [MS](https://support.microsoft.com/en-us/office/convert-function-d785bef1-808e-4aac-bdcd-666c810f9af2) |
| BESSELI | Excel | Modified Bessel `Iₙ(x)` of the first kind; order `n ≥ 0`, truncated. | [MS](https://support.microsoft.com/en-us/office/besseli-function-8d33855c-9a8d-444b-98e0-852267b1c0df) |
| BESSELJ | Excel | Bessel `Jₙ(x)` of the first kind; order `n ≥ 0`, truncated. | [MS](https://support.microsoft.com/en-au/office/besselj-function-839cb181-48de-408b-9d80-bd02982d94f7) |
| BESSELK | Excel | Modified Bessel `Kₙ(x)` of the second kind; order `n ≥ 0`, truncated. | [MS](https://support.microsoft.com/en-gb/office/besselk-function-606d11bc-06d3-4d53-9ecb-2803e2b90b70) |
| BESSELY | Excel | Weber/Bessel `Yₙ(x)` of the second kind; order `n ≥ 0`, truncated. | [MS](https://support.microsoft.com/en-us/office/bessely-function-f3a356b3-da89-42c3-8974-2da54d6353ce) |
| ERF | Excel | Error function with optional `[upper_limit]`; accepts signed inputs. | [MS](https://support.microsoft.com/en-au/office/erf-function-c53c7e7b-5482-4b6c-883e-56df3c9af349) |
| ERF.PRECISE | Excel | Single-argument error function `erf(x)`; lower bound 0. | [MS](https://support.microsoft.com/en-us/office/erf-precise-function-9a349593-705c-4278-9a98-e4122831a8e0) |
| ERFC | Excel | Complementary error function `1 − erf(x)` over `[x, ∞)`. | [MS](https://support.microsoft.com/office/erfc-function-736e0318-70ba-4e8b-8d08-461fe68b71b3) |
| ERFC.PRECISE | Excel | Single-argument complementary error function (alias of ERFC on one arg). | [MS](https://support.microsoft.com/office/erfc-precise-function-e90e6bab-f45e-45df-b2ac-cd2eb4d4a273) |
| DELTA | Excel | Kronecker delta; `1` iff `number1 = number2` (default `0`), else `0` (numeric). | [MS](https://support.microsoft.com/en-gb/office/delta-function-2f763672-c959-4e07-ac33-fe03220ba432) |
| GESTEP | Excel | Step function; `1` iff `number ≥ step` (default `0`), else `0` (numeric). | [MS](https://support.microsoft.com/en-us/office/gestep-function-f37e7d2a-41da-4129-be95-640883fca9df) |

## Cross-cutting notes

- **Two's-complement contract for base conversions.** The MS docs repeat the same shape for every `A2B` conversion: the input text may be up to 10 characters, the most-significant bit is the sign bit, and negative values are represented as two's complement across the *output base's* 10-character field (10-bit for binary, 30-bit for octal, 40-bit for hex). When a result is negative, every `*2HEX`, `*2OCT`, `*2BIN` function **ignores `places`** and emits the full 10-character padded form. Conversions that cross into a narrower base (e.g. `HEX2BIN`, `OCT2BIN`) therefore reject inputs whose two's-complement magnitude falls outside the narrower base's range even though they are legal hex/octal strings.
- **`places` arg.** Optional on every `*2HEX`, `*2OCT`, `DEC2BIN`, `BIN2HEX`, `BIN2OCT`, `HEX2BIN`, `HEX2OCT`, `OCT2BIN`, `OCT2HEX`. Truncates non-integers. Must be strictly positive and large enough to hold the positive-result digits — otherwise `#NUM!`. Nonnumeric `places` → `#VALUE!`. Ignored for negative numbers.
- **`BIN2DEC`, `HEX2DEC`, `OCT2DEC` have no `[places]` arg** — they return a number, not a padded string.
- **Bit-op width.** `BITAND`, `BITOR`, `BITXOR`, `BITLSHIFT`, `BITRSHIFT` operate on nonnegative integers up to `2⁴⁸ − 1 = 281 474 976 710 655`. Negative inputs or non-integers → `#NUM!`; nonnumeric → `#VALUE!`.
- **Array / spill.** MS docs are silent on spill for every function in this batch. Implementers should assume single-cell output today and broadcast via the generic dynamic-array path later; no explicit array-form contract is published.

## BIN2DEC

### Vendor baseline
Excel.

### Signature
`BIN2DEC(number)` — `number` is the binary text (or numeric-looking binary, e.g. `111` treated as `"111"`). No `[places]` argument.

### Semantics
- Up to 10 characters. The leftmost bit is the sign bit; the remaining 9 bits are magnitude.
- Negative inputs use two's-complement: `1111111111` → `−1`; `1000000000` → `−512`.
- Valid range of result: `−512 … 511`.
- Valid digits: `0`, `1`.

### Edge cases & errors
- More than 10 characters, or any digit outside `{0,1}` → `#NUM!`.
- Nonnumeric/unparseable text (other than valid binary) → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/bin2dec-function-63905b57-b3a0-453d-99f4-647bb519cd6c

### Candidate harness cases
- `BIN2DEC("1100100")` → `100` (happy path, magnitude only).
- `BIN2DEC("1111111111")` → `−1` (two's-complement critical case).
- `BIN2DEC("2")` → `#NUM!` (invalid digit).

## BIN2HEX

### Vendor baseline
Excel.

### Signature
`BIN2HEX(number, [places])`.

### Semantics
- Same 10-bit signed input domain as `BIN2DEC` (`−512 … 511`).
- Positive results pad to `places` characters when supplied; omitted `places` uses the minimum needed.
- Negative input produces a 10-character hex (40-bit two's complement), and `places` is ignored.
- Valid input digits: `0`, `1`.

### Edge cases & errors
- Invalid binary input or >10 chars → `#NUM!`.
- `places` nonnumeric → `#VALUE!`; negative, zero, or too small to hold the positive-result digits → `#NUM!`.
- Non-integer `places` truncates toward zero.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/bin2hex-function-0375e507-f5e5-4077-9af8-28d84f9f41cc

### Candidate harness cases
- `BIN2HEX("11111011", 4)` → `"00FB"` (positive + padding).
- `BIN2HEX("1111111111")` → `"FFFFFFFFFF"` (negative → 10-char two's complement, ignores `places`).
- `BIN2HEX("1111011", 2)` → `#NUM!` (`places` too small).

## BIN2OCT

### Vendor baseline
Excel.

### Signature
`BIN2OCT(number, [places])`.

### Semantics
- 10-bit signed input (same as `BIN2DEC`).
- Positive: zero-pad to `places` if provided.
- Negative: returns 10-character octal (30-bit two's complement); `places` ignored.

### Edge cases & errors
- Non-binary digit, >10 input chars → `#NUM!`.
- `places` nonnumeric → `#VALUE!`; negative, zero, or too small → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/bin2oct-function-0a4e01ba-ac8d-4158-9b29-16c25c4c23fd

### Candidate harness cases
- `BIN2OCT("1001", 3)` → `"011"`.
- `BIN2OCT("1111111111")` → `"7777777777"` (negative full-width).
- `BIN2OCT("1001", 1)` → `#NUM!` (`places` < required).

## DEC2BIN

### Vendor baseline
Excel.

### Signature
`DEC2BIN(number, [places])`.

### Semantics
- `number` must be in `[−512, 511]`; truncated if non-integer per Excel convention.
- Negative → 10-character (10-bit) binary in two's complement; `places` ignored.
- Positive → minimum characters, or zero-padded to `places`.

### Edge cases & errors
- `number` outside `[−512, 511]` → `#NUM!`.
- `places ≤ 0` or `places` too small for positive result → `#NUM!`.
- Nonnumeric `number` or `places` → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/dec2bin-function-0f63dd0e-5d1a-42d8-b511-5bf5c6d43838

### Candidate harness cases
- `DEC2BIN(9, 4)` → `"1001"`.
- `DEC2BIN(-1)` → `"1111111111"` (two's complement).
- `DEC2BIN(512)` → `#NUM!` (out of range).

## DEC2HEX

### Vendor baseline
Excel.

### Signature
`DEC2HEX(number, [places])`.

### Semantics
- Valid range `−549 755 813 888 … 549 755 813 887` (`−2³⁹ … 2³⁹ − 1`).
- Negative → 10 hex characters (40-bit two's complement), uppercase; `places` ignored.
- Positive → minimum characters, or zero-padded to `places`.

### Edge cases & errors
- Out of range → `#NUM!`.
- `places` nonnumeric → `#VALUE!`; negative, zero, or insufficient for positive result → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/dec2hex-function-6344ee8b-b6b5-4c6a-a672-f64666704619

### Candidate harness cases
- `DEC2HEX(100, 4)` → `"0064"`.
- `DEC2HEX(-54)` → `"FFFFFFFFCA"` (40-bit two's complement).
- `DEC2HEX(549755813888)` → `#NUM!` (just past range).

## DEC2OCT

### Vendor baseline
Excel.

### Signature
`DEC2OCT(number, [places])`.

### Semantics
- Valid range `−536 870 912 … 536 870 911` (`−2²⁹ … 2²⁹ − 1`).
- Negative → 10-character (30-bit) octal in two's complement; `places` ignored.
- Positive → minimum characters, or zero-padded to `places`.

### Edge cases & errors
- Out of range → `#NUM!`.
- `places` nonnumeric → `#VALUE!`; negative, zero, or too small → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/dec2oct-function-c9d835ca-20b7-40c4-8a9e-d3be351ce00f

### Candidate harness cases
- `DEC2OCT(58, 3)` → `"072"`.
- `DEC2OCT(-100)` → `"7777777634"` (two's complement 30-bit).
- `DEC2OCT(536870912)` → `#NUM!`.

## HEX2BIN

### Vendor baseline
Excel.

### Signature
`HEX2BIN(number, [places])`.

### Semantics
- Hex text may be up to 10 chars; letters `A`–`F` are case-insensitive.
- Result must fit in 10-bit signed range (`−512 … 511`) — i.e. input must lie in `[FFFFFFFE00, 1FF]` in its two's-complement-40 representation.
- Negative → 10-char binary string, `places` ignored.
- Positive → minimum chars, or zero-padded to `places`.

### Edge cases & errors
- Non-hex digit, or input whose two's-complement value is outside 10-bit signed range → `#NUM!`.
- `places` nonnumeric → `#VALUE!`; too small, negative, zero → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/hex2bin-function-a13aafaa-5737-4920-8424-643e581828c1

### Candidate harness cases
- `HEX2BIN("F", 8)` → `"00001111"`.
- `HEX2BIN("FFFFFFFFFF")` → `"1111111111"` (−1, two's complement).
- `HEX2BIN("200")` → `#NUM!` (512, outside 10-bit signed range).

## HEX2DEC

### Vendor baseline
Excel.

### Signature
`HEX2DEC(number)`. No `[places]`.

### Semantics
- Up to 10 hex characters; sign bit is the 40th bit from the right.
- Result range: `−549 755 813 888 … 549 755 813 887`.
- Case-insensitive `A`–`F`.

### Edge cases & errors
- Non-hex digit, or >10 chars → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/hex2dec-function-8c8c3155-9f37-45a5-a3ee-ee5379ef106e

### Candidate harness cases
- `HEX2DEC("A5")` → `165`.
- `HEX2DEC("FFFFFFFF5B")` → `−165` (40-bit two's complement).
- `HEX2DEC("ZZ")` → `#NUM!`.

## HEX2OCT

### Vendor baseline
Excel.

### Signature
`HEX2OCT(number, [places])`.

### Semantics
- Up to 10 hex chars on input; result must fit in 30-bit signed range (`−536 870 912 … 536 870 911`), i.e. the acceptable input window is `[FFE0000000, 1FFFFFFF]`.
- Negative → 10-char octal, `places` ignored.
- Positive → minimum chars or zero-padded to `places`.

### Edge cases & errors
- Invalid hex digit, >10 chars, or value outside 30-bit signed range → `#NUM!`.
- `places` nonnumeric → `#VALUE!`; too small, negative, zero → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/hex2oct-function-54d52808-5d19-4bd0-8a63-1096a5d11912

### Candidate harness cases
- `HEX2OCT("F", 3)` → `"017"`.
- `HEX2OCT("FFFFFFFF00")` → `"7777777400"` (negative, 10-char two's complement).
- `HEX2OCT("FFDFFFFFFF")` → `#NUM!` (just past 30-bit negative range).

## OCT2BIN

### Vendor baseline
Excel.

### Signature
`OCT2BIN(number, [places])`.

### Semantics
- Up to 10 octal digits; valid digits `0`–`7`.
- Result must fit in 10-bit signed range: acceptable input window is `[7777777000, 777]`.
- Negative → 10-char binary, `places` ignored.
- Positive → minimum chars or zero-padded to `places`.

### Edge cases & errors
- Invalid digit, >10 chars, or value outside 10-bit signed range → `#NUM!`.
- `places` nonnumeric → `#VALUE!`; too small, negative, zero → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/oct2bin-function-55383471-3c56-4d27-9522-1a8ec646c589

### Candidate harness cases
- `OCT2BIN("3", 3)` → `"011"`.
- `OCT2BIN("7777777000")` → `"1000000000"` (−512, two's complement).
- `OCT2BIN("1000")` → `#NUM!` (512, out of 10-bit signed range).

## OCT2DEC

### Vendor baseline
Excel.

### Signature
`OCT2DEC(number)`. No `[places]`.

### Semantics
- Up to 10 octal characters (30 bits). MSB is sign bit.
- Valid digits `0`–`7`; result range `−536 870 912 … 536 870 911`.

### Edge cases & errors
- Non-octal digit or >10 chars → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/oct2dec-function-87606014-cb98-44b2-8dbb-e48f8c1b847f
- Secondary (used for confirmation when MS URL returned 403/404 at audit time): https://exceljet.net/functions/oct2dec-function

### Candidate harness cases
- `OCT2DEC("54")` → `44`.
- `OCT2DEC("7777777533")` → `−165` (two's complement 30-bit).
- `OCT2DEC("89")` → `#NUM!` (digit `8` invalid in octal).

## OCT2HEX

### Vendor baseline
Excel.

### Signature
`OCT2HEX(number, [places])`.

### Semantics
- Up to 10 octal digits on input (30-bit signed domain).
- Negative → 10 hex chars, `places` ignored.
- Positive → minimum chars or zero-padded to `places`.

### Edge cases & errors
- Invalid digit or >10 chars → `#NUM!`.
- `places` nonnumeric → `#VALUE!`; too small, negative, zero → `#NUM!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/oct2hex-function-912175b4-d497-41b4-a029-221f051b858f

### Candidate harness cases
- `OCT2HEX(100, 4)` → `"0040"`.
- `OCT2HEX("7777777533")` → `"FFFFFFFF5B"` (negative, 10-char two's complement).
- `OCT2HEX(100, 1)` → `#NUM!`.

## BITAND

### Vendor baseline
Excel.

### Signature
`BITAND(number1, number2)` — both required.

### Semantics
- Inputs must be integers in `[0, 2⁴⁸ − 1] = [0, 281 474 976 710 655]`.
- Returns bitwise AND as a decimal number.

### Edge cases & errors
- Non-integer, negative, or > `2⁴⁸ − 1` → `#NUM!`.
- Nonnumeric argument → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/bitand-function-8a2be3d7-91c3-4b48-9517-64548008563a

### Candidate harness cases
- `BITAND(5, 3)` → `1`.
- `BITAND(-1, 1)` → `#NUM!`.
- `BITAND(281474976710656, 1)` → `#NUM!` (just over `2⁴⁸ − 1`).

## BITLSHIFT

### Vendor baseline
Excel.

### Signature
`BITLSHIFT(number, shift_amount)`.

### Semantics
- `number` is an integer in `[0, 2⁴⁸ − 1]`.
- `shift_amount` is an integer with `|shift_amount| ≤ 53`.
- Positive `shift_amount` left-shifts (multiplies by `2^shift_amount`); negative `shift_amount` right-shifts (same result as `BITRSHIFT(number, -shift_amount)`).
- The MS docs do *not* cap the result at `2⁴⁸ − 1` explicitly — implementations typically overflow into the full 53-bit integer zone; adopt the documented ceiling from the input constraint and mirror Excel empirically if divergence shows up in the harness.

### Edge cases & errors
- Non-integer arg → `#NUM!`.
- `number` outside `[0, 2⁴⁸ − 1]` → `#NUM!`.
- `|shift_amount| > 53` → `#NUM!`.
- Nonnumeric arg → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/bitlshift-function-c55bb27e-cacd-4c7c-b258-d80861a03c9c

### Candidate harness cases
- `BITLSHIFT(4, 2)` → `16`.
- `BITLSHIFT(16, -2)` → `4` (negative shift acts as `BITRSHIFT`).
- `BITLSHIFT(1, 54)` → `#NUM!`.

## BITOR

### Vendor baseline
Excel.

### Signature
`BITOR(number1, number2)`.

### Semantics
- Inputs integers in `[0, 2⁴⁸ − 1]`.
- Bitwise OR; returns decimal.

### Edge cases & errors
- Non-integer, negative, or over range → `#NUM!`.
- Nonnumeric → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/bitor-function-f6ead5c8-5b98-4c9e-9053-8ad5234919b2

### Candidate harness cases
- `BITOR(23, 10)` → `31`.
- `BITOR(1.5, 1)` → `#NUM!` (non-integer).
- `BITOR("x", 1)` → `#VALUE!`.

## BITRSHIFT

### Vendor baseline
Excel.

### Signature
`BITRSHIFT(number, shift_amount)`.

### Semantics
- `number` integer in `[0, 2⁴⁸ − 1]`.
- `|shift_amount| ≤ 53`.
- Positive `shift_amount` right-shifts; negative `shift_amount` left-shifts (same as `BITLSHIFT(number, -shift_amount)`).
- Equivalent to `⌊number / 2^shift_amount⌋` for nonnegative `shift_amount`.

### Edge cases & errors
- Non-integer, negative `number`, or `number > 2⁴⁸ − 1` → `#NUM!`.
- `|shift_amount| > 53` → `#NUM!`.
- Nonnumeric → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/bitrshift-function-274d6996-f42c-4743-abdb-4ff95351222c

### Candidate harness cases
- `BITRSHIFT(13, 2)` → `3`.
- `BITRSHIFT(4, -2)` → `16` (negative shift flips direction).
- `BITRSHIFT(13, 54)` → `#NUM!`.

## BITXOR

### Vendor baseline
Excel.

### Signature
`BITXOR(number1, number2)`.

### Semantics
- Inputs integers in `[0, 2⁴⁸ − 1]`.
- Bitwise XOR; each output bit is `1` iff exactly one of the corresponding input bits is `1`.

### Edge cases & errors
- Negative, non-integer, or over range → `#NUM!`.
- Nonnumeric → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/bitxor-function-c81306a1-03f9-4e89-85ac-b86c3cba10e4

### Candidate harness cases
- `BITXOR(5, 3)` → `6`.
- `BITXOR(0, 0)` → `0`.
- `BITXOR(-1, 1)` → `#NUM!`.

## CONVERT

### Vendor baseline
Excel.

### Signature
`CONVERT(number, from_unit, to_unit)`. Both unit arguments are case-sensitive text codes per the MS CONVERT table.

### Semantics
- MS groups units into 13 categories: *weight and mass, distance, time, pressure, force, energy, power, magnetism, temperature, volume, area, information, speed*.
- Decimal SI prefixes apply to metric unit codes: `Y` (yotta), `Z` (zetta), `E` (exa), `P` (peta), `T` (tera), `G` (giga), `M` (mega), `k` (kilo), `h` (hecto), `e` (deka/"da"), `d` (deci), `c` (centi), `m` (milli), `u` (micro), `n` (nano), `p` (pico), `f` (femto), `a` (atto), `z` (zepto), `y` (yocto).
- Binary prefixes apply to the *information* category (bits/bytes): `Yi`, `Zi`, `Ei`, `Pi`, `Ti`, `Gi`, `Mi`, `ki`.
- Temperature category includes `"C"`, `"F"`, `"K"`, `"Rank"`, `"Reau"`; pressure includes `"Pa"`, `"atm"`, `"mmHg"`, `"psi"`, `"Torr"`; the full per-category unit list is long and normative — do not re-spell it here; pull from the MS doc at implementation time.
- Negative `number` is valid (e.g. negative temperatures or signed quantities) and is converted linearly, with temperature using the vendor-defined affine offsets.

### Edge cases & errors
- `from_unit` and `to_unit` in different groups → `#N/A`.
- Unrecognized unit code (typo, wrong case for a case-sensitive code) → `#N/A`.
- Nonnumeric `number` → `#VALUE!`.
- SI-prefix allowed only on units that accept a prefix per the MS table; otherwise `#N/A`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/convert-function-d785bef1-808e-4aac-bdcd-666c810f9af2 (canonical unit table)

### Candidate harness cases
- `CONVERT(68, "F", "C")` → `20` (temperature, affine).
- `CONVERT(1, "lbm", "kg")` → `0.45359237` (weight & mass).
- `CONVERT(1, "ft", "sec")` → `#N/A` (cross-category).

## BESSELI

### Vendor baseline
Excel.

### Signature
`BESSELI(X, N)` — both required.

### Semantics
- Returns the modified Bessel function of the first kind `Iₙ(x)`, which is equivalent to the unmodified `Jₙ` evaluated on purely imaginary arguments.
- `N` is truncated toward zero if non-integer; must satisfy `N ≥ 0` after truncation.
- `X` may be any real.

### Edge cases & errors
- `N < 0` → `#NUM!`.
- Nonnumeric `X` or `N` → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/besseli-function-8d33855c-9a8d-444b-98e0-852267b1c0df

### Candidate harness cases
- `BESSELI(1.5, 1)` ≈ `0.981666` (happy path; compare with tolerance `1e-6`).
- `BESSELI(0, 0)` = `1` (identity).
- `BESSELI(1, -1)` → `#NUM!`.

## BESSELJ

### Vendor baseline
Excel.

### Signature
`BESSELJ(X, N)`.

### Semantics
- Returns the (unmodified) Bessel function of the first kind `Jₙ(x)`.
- `N` truncated if non-integer; must be `≥ 0`.

### Edge cases & errors
- `N < 0` → `#NUM!`.
- Nonnumeric → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-au/office/besselj-function-839cb181-48de-408b-9d80-bd02982d94f7

### Candidate harness cases
- `BESSELJ(1.9, 2)` ≈ `0.329926` (MS published example).
- `BESSELJ(0, 0)` = `1`.
- `BESSELJ(1, -1)` → `#NUM!`.

## BESSELK

### Vendor baseline
Excel.

### Signature
`BESSELK(X, N)`.

### Semantics
- Returns the modified Bessel function of the **second** kind `Kₙ(x)`.
- `N` truncated if non-integer; must be `≥ 0`.
- Unlike `BESSELI`, the result is undefined for `x ≤ 0` (MS treats the functional domain as `x > 0`; divergence at `0`).

### Edge cases & errors
- `N < 0` → `#NUM!`.
- Nonnumeric → `#VALUE!`.
- `x ≤ 0` behavior is not explicitly documented — expect `#NUM!` by analogy with the mathematical domain; verify against Excel when implementing.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-gb/office/besselk-function-606d11bc-06d3-4d53-9ecb-2803e2b90b70

### Candidate harness cases
- `BESSELK(1.5, 1)` ≈ `0.277388` (MS published example).
- `BESSELK(2, 0)` ≈ `0.113894`.
- `BESSELK(1, -1)` → `#NUM!`.

## BESSELY

### Vendor baseline
Excel.

### Signature
`BESSELY(X, N)`.

### Semantics
- Returns the Bessel function of the second kind (Weber function) `Yₙ(x)`.
- `N` truncated if non-integer; must be `≥ 0`.
- Domain `x > 0`; `Yₙ` diverges at `0`.

### Edge cases & errors
- `N < 0` → `#NUM!`.
- `x ≤ 0` → `#NUM!` per Excel's long-standing convention for singular points (confirm empirically).
- Nonnumeric → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/bessely-function-f3a356b3-da89-42c3-8974-2da54d6353ce (returned `403` during audit; doc exists and is canonical in Excel)
- Secondary reference: Google Sheets does **not** implement `BESSELY`, so no cross-check vendor is available; use MS + numerical libraries (SciPy `scipy.special.yn`) for ground truth.

### Candidate harness cases
- `BESSELY(2.5, 1)` ≈ `0.145918` (compare with tolerance `1e-6`).
- `BESSELY(1, 0)` ≈ `0.088257`.
- `BESSELY(1, -1)` → `#NUM!`.

## ERF

### Vendor baseline
Excel.

### Signature
`ERF(lower_limit, [upper_limit])`.

### Semantics
- When only `lower_limit` is supplied, returns the error function integrated from `0` to `lower_limit`:
  `erf(x) = (2 / √π) · ∫₀ˣ e^(−t²) dt`.
- When `upper_limit` is supplied, returns `erf(upper_limit) − erf(lower_limit)` (integral from `lower_limit` to `upper_limit`).
- `ERF` accepts **signed** real inputs — `ERF(−x) = −ERF(x)`.

### Edge cases & errors
- Nonnumeric `lower_limit` or `upper_limit` → `#VALUE!`.
- Historical note: legacy Excel versions rejected negative arguments with `#NUM!`, but current MS docs and modern Excel accept them — implementations should follow the modern signed behavior.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-au/office/erf-function-c53c7e7b-5482-4b6c-883e-56df3c9af349

### Candidate harness cases
- `ERF(1)` ≈ `0.842701` (MS published example).
- `ERF(0.745)` ≈ `0.707929`.
- `ERF(0, 1)` ≈ `0.842701` (two-limit form; same as `ERF(1) − ERF(0)`).
- `ERF("x")` → `#VALUE!`.

## ERF.PRECISE

### Vendor baseline
Excel (introduced in Excel 2010 alongside the `.PRECISE` family).

### Signature
`ERF.PRECISE(x)` — **single argument**. No `upper_limit`.

### Semantics
- Returns `erf(x)` — the error function integrated from `0` to `x`.
- Accepts signed `x`; `ERF.PRECISE(−x) = −ERF.PRECISE(x)`.
- Numerically equivalent to `ERF(x)` on a single argument; `.PRECISE` signals the stricter single-signature contract intended for tooling migrated from other statistical environments.

### Edge cases & errors
- Nonnumeric `x` → `#VALUE!`.
- No `#NUM!` for negative `x` (distinct from the legacy `ERF` behavior some references describe).

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/erf-precise-function-9a349593-705c-4278-9a98-e4122831a8e0

### Candidate harness cases
- `ERF.PRECISE(0.745)` ≈ `0.707929` (MS published example).
- `ERF.PRECISE(-1)` ≈ `-0.842701` (signed input; distinguishes from hypothetical legacy `#NUM!` regime).
- `ERF.PRECISE("x")` → `#VALUE!`.

## ERFC

### Vendor baseline
Excel.

### Signature
`ERFC(x)`.

### Semantics
- Returns the complementary error function `erfc(x) = 1 − erf(x) = (2/√π) · ∫ₓ^∞ e^(−t²) dt`.
- Accepts signed real `x`.

### Edge cases & errors
- Nonnumeric `x` → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/office/erfc-function-736e0318-70ba-4e8b-8d08-461fe68b71b3

### Candidate harness cases
- `ERFC(1)` ≈ `0.157299` (MS published example).
- `ERFC(0)` = `1`.
- `ERFC("x")` → `#VALUE!`.

## ERFC.PRECISE

### Vendor baseline
Excel.

### Signature
`ERFC.PRECISE(x)` — single argument.

### Semantics
- Equivalent to `ERFC(x)`; exists for API parity with `ERF.PRECISE`.
- `erfc(x) = 1 − erf(x)`.

### Edge cases & errors
- Nonnumeric `x` → `#VALUE!`.

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/office/erfc-precise-function-e90e6bab-f45e-45df-b2ac-cd2eb4d4a273

### Candidate harness cases
- `ERFC.PRECISE(1)` ≈ `0.157299`.
- `ERFC.PRECISE(-1)` ≈ `1.842701` (signed input; `1 − erf(−1)`).
- `ERFC.PRECISE("x")` → `#VALUE!`.

## DELTA

### Vendor baseline
Excel.

### Signature
`DELTA(number1, [number2])`. If `number2` is omitted, Excel treats it as `0`.

### Semantics
- Kronecker delta: returns the **number** `1` if `number1 = number2`, otherwise the **number** `0`. Not a boolean.
- Comparison is exact numeric equality — no tolerance.

### Edge cases & errors
- Nonnumeric `number1` or `number2` → `#VALUE!`.
- Empty/blank `number2` behaves as `0` (the default).

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-gb/office/delta-function-2f763672-c959-4e07-ac33-fe03220ba432

### Candidate harness cases
- `DELTA(5, 4)` → `0` (numeric, not `FALSE`).
- `DELTA(5, 5)` → `1` (numeric, not `TRUE`).
- `DELTA(0)` → `1` (default `number2 = 0`).

## GESTEP

### Vendor baseline
Excel.

### Signature
`GESTEP(number, [step])`. If `step` is omitted, Excel treats it as `0`.

### Semantics
- Step function: returns the **number** `1` if `number ≥ step`, otherwise the **number** `0`. Not a boolean.

### Edge cases & errors
- Nonnumeric `number` or `step` → `#VALUE!`.
- Equality case `number = step` returns `1` (inclusive threshold).

### Array / spill behavior
Docs silent.

### Sources
- https://support.microsoft.com/en-us/office/gestep-function-f37e7d2a-41da-4129-be95-640883fca9df

### Candidate harness cases
- `GESTEP(5, 4)` → `1`.
- `GESTEP(5, 5)` → `1` (inclusive).
- `GESTEP(-1)` → `0` (default `step = 0`; `-1 < 0`).
