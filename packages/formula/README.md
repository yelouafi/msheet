# Formula formatting semantics

Temporal input kind follows the value-selected compiled display-format section.
Elapsed sections (`[h]`, `[m]`, `[s]`, including repeated-width fields) with only
elapsed and clock fields infer `time`. A duration section containing calendar
parts infers no temporal kind: mixing elapsed and calendar meaning has no safe
editor interpretation. This does not alter display rendering.

The shared inference helpers accept `{elapsed: "number"}` for consumers whose
semantic domain treats elapsed values as numbers; the default is `time`.
Pivots use that option by owner decision (2026-11-14). Ordinary clock formats
still infer time, and section selection still depends on the numeric value.

| Consumer | Elapsed-format policy |
| --- | --- |
| Runtime editor, Find Formulas, session formula bar | Time; negative values keep numeric editor text, and rounded times of at least one day upgrade to date-time. Regional spelling is retained with the Excel 1900 calendar described below. |
| Runtime autofill lanes | Clock and elapsed seeds share the time kind and form arithmetic series without changing serial values. |
| Session filter menu | Number, as before: time kinds map to numeric filters. |
| Toolbar Series defaults, runtime calendar Fill Series | Number default; calendar series still exclude time. |
| XLSX autofilter date-column detection | Unchanged: only date kind qualifies. |
| XLSX cell import | Temporal time source with ISO input; elapsed serials receive no 1904 calendar offset. |
| Pivot source classification and grouped member layout | Explicit numeric elapsed policy; Values/Sum, numeric grouping, recommendations and grouped presentation retain their numeric behavior. |

Validation and Text to Columns do not call format-kind inference directly.
Their existing editor-text paths for source-less numeric cells inherit the
format-aware editor rule; typed sources retain their source-input policy.
TEXT/formula evaluation renders formats and does not use input-kind inference.


## Excel 1900 calendar

See [core’s Excel 1900 calendar contract](../core/README.md#excel-1900-calendar).

Date arithmetic and financial helpers in `src/date-runtime.ts` use core's Excel
fields and serial day counts. Month rolls clamp on real Gregorian February;
US 30/360 explicitly selects Excel February for DAYS360 and real February for
YEARFRAC and coupons. The add-in functions (EDATE, EOMONTH, YEARFRAC,
COUP*) use real February lengths for field tests and serial differences for
counts; the original worksheet functions (DAYS360, DATEDIF) use the Excel calendar.
Real-February US 30/360 tests end-day 31 against the original start day before adjusting February; this follows the Excel probe and may differ from other implementations' US 30/360 ordering.

ACCRINT follows Excel's quirks: calc_method FALSE does not accrue “from
first_interest” as documented, but drops whole periods before the first coupon;
basis 1 divides settlement accrual by the first period's length. Its schedule
rolls are iterative, and required pre-1900 schedule dates return #NUM!.

Odd first coupons must lie on maturity's direct coupon schedule; an odd first
period exactly one regular period long returns #NUM!. Long-first quasi counts
add a period for month-end first coupons when settlement is not a month end;
ODDL uses simple interest over summed quasi fractions. The long-period structure was informed by fsprojects/ExcelFinancialFunctions (Apache-2.0) and verified against Excel probes.

DATEDIF counts whole months by field differences, subtracting one when the end
day is smaller; whole years are whole months divided by 12, rounded down.
`ym` is whole months modulo 12. `md` subtracts day fields, borrowing the Excel
length of the month before the end when necessary (so it can be negative).
`yd` subtracts the start anniversary in the last whole year, using Excel overflow
rather than clamping; `d` is the serial difference. DAYS360 US adjusts the start
at month end but does not apply the both-dates-at-end-of-February clause;
YEARFRAC basis 0 and coupons retain that clause.

Literal date sections use `[$-xx-YY]` locale tags for month and weekday names
across years; the compiler resolves the tag once per section. For serial 45292,
`[$-fr-FR]mmmm` displays `janvier` and `[$-fr-FR]dddd` displays `lundi`.
Untagged literal names stay English, independent of workbook locale. `mmmmm`
displays the first letter of the chosen month name (`J` for 45292, or `j` with
`[$-fr-FR]mmmmm`). Out-of-range literal date display remains a known gap;
Excel shows `####`.

## Repeat fill in number formats

`*x` repeats one full Unicode code point to fill the available text width. The
last fill in a section wins; earlier fills and their characters disappear.
`FormattedCellDisplay.text` remains fill-free, including ordinary `_x` spacing.
Its optional `fill: {char, index}` identifies the repeat character and its UTF-16
insertion offset. Canvas and print lay out the surrounding text at opposite
edges, including single-line wrapped text and centre-across runs. Multiline or
over-wide content keeps its ordinary layout without fill. Numeric patterns and
scaling remain unchanged; numeric fill metadata is accepted only when a marked
second pass reproduces the unmarked text exactly. `TEXT()` and other string
consumers (clipboard, CSV, previews and auto-fit) drop the fill and its character.

Numeric marker templates are built from the compiled section and cached per
resolved decimal/grouping separator pair. A leading fill before `General` on a
signed negative value sits after the sign. General sections with preceding
literal output keep their existing text and computed fill index; those Excel
combinations remain unprobed. Non-BMP fill characters are consumed as full code
points: `0*😀` on 5 produces text `"5"` (the former broken `"5\uDE00"` is not
preserved).

## Near-zero cancellation

Cell formulas and defined-name expressions whose outermost syntax is an
unparenthesised binary `+` or `-` apply Excel's near-zero cancellation after a
successful numeric operation. For nonzero operands `a`, `b` and nonzero result
`r`, snap to exactly positive zero when `abs(r) < 2^(e-49)`, where `e` is the
exact binary exponent of `max(abs(a), abs(b))`. Zero operands and subnormal
scales do not snap; the eight-ulp boundary is strict. Excel 16.115.2 Mac probes
(2026-12-16) confirm that a binade straddle uses the larger operand.

Only that final operation snaps, element-wise for arrays. Whole-formula
parentheses disable it: `=0.5-0.4-0.1` stores zero, while
`=(0.5-0.4-0.1)` retains `-2.7755575615628914e-17`. Operand parentheses do not
disable it (`=(0.5-0.4)-0.1`). Dependants consume the stored zero.

The syntax helper owns eligibility. The compiler stores `cancelsAtRoot` as an
always-present boolean template constant: parenthesised and unparenthesised
roots therefore cannot share executable templates. Both compiled execution and
its instruction oracle honour the root instruction flag. The separate root
entry keeps recursive evaluation, LET and LAMBDA bodies unchanged for the NZ-1
arithmetic-root rule; no flag is inherited on evaluation contexts. Defined names
use the root entry in value and reference consumers, including conditional
formatting and data validation.
CF/DV rule formulas themselves keep their existing NZ-1 arithmetic-root behavior.
SUM inside CF/DV formulas and LET/LAMBDA bodies intrinsically snaps its last
numeric addition under NZ-2.

The shared `snapNearZeroSum` helper leaves the numeric backend and ordinary
summation unchanged. SUM, SUBTOTAL(9/109) and AGGREGATE(9, ...) now snap only
their last collected numeric addition, intrinsically even inside another expression.
Arguments retain left-to-right order and ranges row-major order; skipped blanks
and referenced text are not steps. A numeric zero, including a coerced direct
`FALSE` or `"0"`, is a step and never snaps. SUMIF(S) and SUMPRODUCT do not snap (Excel
probed for SUMIF and SUMPRODUCT; SUMIFS inferred). AVERAGE, AVERAGEIF(S) and
PERCENTOF remain unchanged (unprobed). SUBTOTAL 109 follows 9 (inferred). See
[known gaps](../../docs/known-gaps.md#near-zero-cancellation) for remaining scope.
