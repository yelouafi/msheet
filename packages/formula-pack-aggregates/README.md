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
