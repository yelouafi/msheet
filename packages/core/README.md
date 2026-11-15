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


## Excel 1900 calendar

Core owns the serial calendar: 1 is 1900-01-01, 59 is 1900-02-28,
60 is the fictitious 1900-02-29, and display/field functions show 0 as
January 0, 1900. Weekdays come from serials, so 1 is Sunday and 0 Saturday.
Serials from 61 onwards retain the Gregorian 1899-12-30 epoch mapping.
The continuous pre-1900 extension is retained: -1 is 1899-12-30 and
1899-12-31 enters as 0. Excel rejects these pre-1900 inputs/negative dates.
Reparsable editor and draft text spells day 0 as `12/31/1899` in en-US
(with the workbook's date order elsewhere), while display spells `1/0/1900`.

`getSerialDateParts` returns Excel display/field values;
`getSerialEntryDateParts` returns reparsable entry values (only day 0 differs).
Both round to seconds before choosing the whole day. `buildDateSerial` normalizes
months and then adds day offsets on the Excel calendar, without a year+1900 rule.
`getSerialWeekday` uses the same rounded whole day and floor for negatives.
`daysInMonth` is Gregorian (February 1900 = 28); `excelDaysInMonth` is for
Excel-calendar fill clamping (February 1900 = 29). Parser validity is independent
of constructor overflow: February 29, 1900 is valid; day-zero and February 30
spellings are rejected. Native saves retain serials without migration.

EPOCH-a retains a transitional legacy serial ↔ JS Date pair in
`formula/src/date-runtime.ts`, marked "EPOCH-b removes this". Calendar-arithmetic
and financial Date helpers stay on the plain 1899-12-30 epoch in both directions
until EPOCH-b; they must not mix with the new core field mapping.
