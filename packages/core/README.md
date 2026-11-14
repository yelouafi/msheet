# Core spreadsheet primitives

## Typed times and durations

The entry temporal grammar follows the Excel duration probes: hours have one or
two digits, or three or four without a leading zero. One-digit minutes and
seconds are accepted. Extended hours infer `[h]:mm:ss`. Minute/second overflow
is accepted only with hours at most 23 and without AM/PM; its entry shape is
`general`. The parser still returns kind `time` (or `date-time` with a date), so
non-cell consumers retain their existing domain checks. Total time must remain
below 10,000 hours after carry. Overflow fields accept one to three digits;
acceptance throughout that range beyond the probed examples is inferred.

Fractions use only the workbook decimal separator, resolved by the numeric
separator policy. Two-field fractions mean minutes:seconds; three-field
fractions mean hours:minutes:seconds. Fractions round half up to milliseconds
and divided by 86,400 as seconds. Fractional minutes:seconds permits one to
three minute digits, including minute overflow (the conservative inferred
extension of the probes). Fractions infer `mm:ss.0`, including date-time inputs.
A trailing decimal mark without digits does not count as a fraction.
Stored temporal input uses one reconstruction for typed entry and series output,
including fractional dates before the epoch and elapsed hours. Typed temporal series
values settle to entry precision only when the difference is floating-point
noise (less than 0.000001 milliseconds). Otherwise series arithmetic remains
authoritative, with non-authoritative millisecond input just as for entry.

Entry and formula temporal grammars intentionally differ: formula coercion
retains its existing two-digit minute/second fields and permits 60 but rejects
values above 60. The entry changes do not change formula grammar or single-cell
time-drag stepping.
