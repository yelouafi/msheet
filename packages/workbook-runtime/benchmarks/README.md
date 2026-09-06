# Cell storage experiments

Run `npm --workspace @msheet/workbook-runtime run bench:cells`.

The initial comparison evaluates immutable flat-record replacement, two-level
row-record replacement, and an owned persistent radix index. These measurements
are local development timings, not a CI latency guarantee. All alternatives
perform the same 100 edits against a 100-column dense sheet.

Initial run, 2026-09-05, Bun on the development host:

| Operation | 10,000 cells | 100,000 cells |
| --- | ---: | ---: |
| Flat record: 100 single edits | 41.43 ms | 557.67 ms |
| Row records: 100 single edits | 1.02 ms | 5.68 ms |
| Persistent tree: 100 single edits | 2.91 ms | 3.09 ms |
| Persistent tree: 10,000 rectangular writes | 192.05 ms | 311.81 ms |
| Persistent tree: 100,000 reads | 11.32 ms | 21.85 ms |
| Persistent tree: full iteration | 8.34 ms | 77.68 ms |

The persistent representation is promising for ordinary edits. The deterministic
test also verifies that a single edit adds at most two safe-integer radix paths,
sharing all other index nodes. The current implementation uses a row tree whose
values are column trees, so it supports every nonnegative safe-integer row and
column without packing coordinates into an overflowing integer.

Batch preparation now groups changes by radix path and rebuilds each affected
branch once. A follow-up run measured 10,000 rectangular writes at 44.13 ms for
the 10,000-cell sheet and 43.64 ms for the 100,000-cell sheet. The corresponding
100-single-edit timings were 3.83 ms and 8.24 ms. These timings include owned,
frozen effect records; repeated runs and broader shapes are still needed.

This is not a completed performance gate. Still required: sparse/tall/wide
workloads, structural moves, ordered/range reads,
formula recalculation access patterns, export, and retained-history memory.
Measure those before considering the storage representation settled.
