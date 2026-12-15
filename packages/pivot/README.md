# Pivot domain

Headless Pivot source resolution, definition normalization, grouping, aggregation,
value calculations, tabular layout and staged calculation jobs. Depends only on
core domain types and formula formatting semantics. It owns no workbook state,
publication, revisions, history, placement collision policy, scheduling or file I/O.

Both workbook implementations consume these algorithms. The existing workbook
retains its lifecycle orchestration and compatibility exports; the replacement
must prepare and publish Pivot changes through its atomic command coordinator.

Staged jobs capture input data at creation and return detached output data, so
callers cannot change a pending job by editing their input or mutate retained job
results through getters. Numeric backend functions and the timing callback are
trusted executable policy; their external closure state is not captured. Capturing
input and returning detached output add allocation costs that still need broad
scale validation before the replacement is ready.

Hosts may supply an invocation-scoped allocation budget through computation-job
options and tabular-layout input. Jobs capture its callback at creation and never
include it in output data. Current reservations cover new aggregation slots,
dense merge workspace, semantic result cells, value-calculation output and layout
cells. They do not yet account for every grouping/hierarchy allocation or bound
all execution work; this is not a general memory or CPU sandbox.

The domain corpus lives here. Workbook lifecycle, transport, persistence and
integration tests remain in the existing workbook until their consumers migrate.

Elapsed-format source columns (`[h]:mm:ss`, `[h]:mm`, `[mm]:ss`, `[s]`) remain
number fields by owner decision (2026-11-14). Source classification and grouped
member layout ask the shared formula helper for `{elapsed: "number"}`; they do
not duplicate its section walk. Values placement defaults to Sum, numeric grouping
remains available, and recommended layouts keep their numeric-field policy.
Ordinary clock-time formats retain their existing time classification.


## Excel 1900 calendar

See [core’s Excel 1900 calendar contract](../core/README.md#excel-1900-calendar).

Grouping and timeline buckets use Excel fields, including `1900-01-00` day
keys. Pivot member labels are display text and are not re-parsed, so day 0
uses `1/0/1900`, including members without a source display format.
