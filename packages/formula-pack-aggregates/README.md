# Aggregate argument evaluation

Bare cell and range arguments retain reference coercion. A computed argument is
evaluated once, then its result is classified as a scalar, array, or reference.
This rule also applies to `SUMPRODUCT`; do not probe a computed argument for a
reference by evaluating it and then evaluate it again as a scalar.

Consequently, a volatile function nested inside a computed aggregate argument
runs once per evaluation of that aggregate, and runs again when the formula is
recalculated. Its volatile and cell dependencies remain recorded. Resource
limits charge the work actually performed: removing the duplicate evaluation
can make a computed array fit under a limit that previously produced `#CALC!`.
The limit still applies to every evaluation, materialized cell, and cell read.

## SUBTOTAL and filter mode

Excel probes `resettle/s.out` and `resettle/t.out` (S0–S3, T1–T9, T4b)
show that SUBTOTAL 1–11 ignores all hidden rows when the **referenced sheet**
has an active range or table filter criterion. A criterion counts even when
it hides no rows (T1); filter/table presence without criteria does not
(T2, T6, T9). Manual hides outside the filter body also count (T3, T5, T8).
Cross-sheet references use the source sheet's mode (T4, T4b).
First Apply evaluates criteria on values from before the mode change, then
recalculates SUBTOTAL for publication; Reapply evaluates the current values
(`resettle/v.out`: row 2 stays visible with B2=0 after Apply, then is hidden by Reapply).
SUBTOTAL 101–111 always ignores manual and outline hiding; AGGREGATE is unchanged.

Collapsed-group hiding follows manual hiding in filter mode. This case is
inferred: Excel outline hiding sets the same row-hidden flag, but the scripting
probe could not create a group. Nested SUBTOTAL/AGGREGATE results remain excluded.
The host queries mode once per reference area and uses the existing hidden-row
path. Runtime calculation, validation, conditional formatting and visible copy
share the runtime's memoized active-criteria read.

Filter-snapshot rows are always skipped, including the normally unreachable
fallback of snapshot rows without any active criterion. XLSX cannot preserve
unsupported criteria: if every criterion is unsupported and dropped on import,
the sheet has no filter mode. Existing XLSX loss diagnostics describe that loss;
SUBTOTAL then follows the surviving imported visibility and criteria.
