# Native export measurements

Run `bun packages/msheet-format/benchmarks/runtime-native-export.ts 10000`
from the repository root. The optional row count supports 1–100,000 source rows.
The script creates numeric cells and a single sum Pivot, checks its result against
the arithmetic series sum, then measures one warmup and three export samples.
Each export must match the baseline envelope as parsed data and survive an exact
native document round trip. Assertions and imports are outside measured export
intervals. JSON property ordering is not a persistence guarantee.

Local macOS arm64, Bun 1.3.12, 2026-09-08, separate process per row count:

| Source rows | Snapshot document capture | JSON + UTF-8 encoding | Synchronous native export |
| --- | ---: | ---: | ---: |
| 1,000 | 2.56 ms | 1.75–1.91 ms | 46.97–49.13 ms |
| 10,000 | 30.92 ms | 20.13–23.45 ms | 582.23–617.86 ms |

The output sizes are in the [raw results](runtime-native-export-2026-09-08.json).
Capture is measured once; encoding/export ranges cover three post-warmup samples.
`synchronousExportMs` measures time until the async export method returns its
promise; `exportMs` also includes awaiting that promise. Nearly all export work
is synchronous. Native export currently reloads and validates the document,
including reconstruction of retained Pivot calculation, before serialization.
The difference from plain encoding includes all of that validation and ownership
work; this benchmark does not isolate Pivot aggregation cost.

These measurements establish an unresolved persistence responsiveness cost. They
do not establish browser frame latency or a safe validation bypass. Any optimized
export must retain arbitrary-input validation, calculation-limit enforcement and
rejection of getters/serialization hooks. Larger, grouped and multi-Pivot workloads
and the production browser autosave path remain to be measured.

The replacement app now performs native autosave validation and encoding in a
dedicated worker. `apps/msheet/tests/webview/native-export-worker.test.ts` checks
a real 10,000-row Pivot export, exact document round trip, malformed-document
rejection and worker termination. A local development WebView sample measured
37 ms for dispatch/structured cloning and 827 ms through completion, with 134
five-millisecond timer callbacks processed by the main thread while it waited.
The mounted-app Pivot suite also verifies native save workers and their cleanup.
Total elapsed times are not directly comparable to the standalone Bun benchmark:
worker startup, browser engines and function presets differ. Document capture and
structured cloning still happen on the main thread, and production-route and
larger-workload measurements remain open.
