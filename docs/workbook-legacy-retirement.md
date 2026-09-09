# Legacy workbook retirement inventory

Regenerate the direct dependency inventory with:

```sh
node scripts/audit-legacy-workbook-imports.mjs > docs/workbook-legacy-import-inventory.json
```

The TypeScript parser records exact package imports, exports, type queries,
dynamic imports and require calls, with source locations and individual binding
names. It distinguishes explicit type-only syntax from value syntax. Value
syntax alone does not prove runtime reachability after bundling. Responsibility
groups use file paths; test fixtures are not automatically differential oracles.
The JSON includes the current manifests and explains exclusions.

## Replacement bundle isolation

The dedicated replacement production build now emits module inventories for the
app and each worker. `test:webview:runtime-release` checks that all rendered
modules exclude `packages/workbook` and the legacy `App`/store/runtime entry
files. The native export and Pivot worker inventories are both required. The
four-test release suite passes with 35 assertions, including the existing file,
worker, save/reload, retry, migration and corrupt-record flows.

An explicit `else` branch prevents the bundler from retaining unreachable legacy
dynamic imports after a return. `@msheet/session/runtime` exposes the replacement
session and shared presentation helpers without initializing the legacy engine;
a regression fails if that entry loads `@msheet/workbook`. Paste-special options
now live separately from legacy clipboard payload handling. Shared app UI no
longer reexports legacy file adapters, and `@msheet/workbook-xlsx/format` provides
format identification without loading an adapter. Replacement session consumers
in the app, renderer and interaction use the isolated public entry.

The build clears its dedicated `.tmp/workbook-runtime-dist` output directory, so
inventories and files cannot be confused with artifacts from earlier builds.
This proves isolation of the tested replacement artifacts, not retirement of
legacy source, type contracts, compatibility APIs, manifests, or the default app.

Validation after the split: session 1,448 tests, renderer 486, interaction 76 and
app 713 pass. The complete repository build and boundary checks pass, and the
clean replacement build plus four release tests pass together. Focused clipboard
tests also pass after separating equivalent error branches to satisfy type
checking under the XLSX package's compilation context.

Current direct references after removing the generic IO dependency:

| Responsibility | Files | Type-only declarations | Declarations with value syntax |
| --- | ---: | ---: | ---: |
| App consumers | 3 | 3 | 1 |
| Session consumers | 56 | 54 | 8 |
| Native format and migration | 2 | 2 | 0 |
| Legacy XLSX adapter | 6 | 6 | 0 |
| Tests, benchmarks and fixtures | 97 | 5 | 92 |

One file may contain multiple declarations. Direct references remain in the app,
session, native-format and XLSX manifests. Interaction and the replacement runtime
reference the legacy workbook only through development dependencies and tests.
Transitive session dependencies still prevent treating interaction as fully
independent of the legacy implementation.

The remaining production app value import is the legacy store runtime. The Pivot
worker and executor now import their transport and computation contracts directly
from `@msheet/pivot`. Transport implementation and its three tests moved out of
the legacy engine; a compatibility re-export preserves existing consumers.
The worker regression uses a real browser worker, verifies grouped values and
grand totals, and proves request/response dataset reuse without loading the app.
Worker construction and message-deserialization failures now use the existing
synchronous fallback. Retiring the store still requires production host startup
and the replacement async Pivot lifecycle. The session value imports are in
`SpreadsheetSession`, cell-data helpers, clipboard capture/paste, selection,
find/replace, text paste and toolbar mutation effects. Their replacement paths
must be verified before removing these legacy implementations and exports.

The shared executor now accepts an optional `allocationLimit` and reports
`allocatedCells` after settlement. These count reserved materialization units,
including conservative grouping bounds; they are not heap-byte measurements.
Source capture, grouping records, distinct members, aggregation and worker error
encoding/decoding participate in accounting. Transport version 5 carries the
limit and usage. Cached requests, queued requests and synchronous fallback retain
the submitted limit; invalid worker usage reports reject and retire that worker.
Legacy custom executors may omit the usage property when no limit is requested.
Replacement-runtime integration must require valid accounting for bounded work.

The bounded browser regression verifies zero-limit rejection, valid totals,
dataset reuse and subsequent recovery on the same actual worker. The existing
9,988-row/13-field browser benchmark also passed locally after accounting was
added: 102 ms cold, 35 ms cached and 67 ms for a new source on a warm worker,
against existing 200/50/120 ms ceilings. This establishes those exercised worker
paths; it does not prove replacement scheduling, cancellation or async history.
The type-only references include legacy read views and document contracts; they
must not be replaced mechanically with incompatible replacement types.

Native parsing still recognizes legacy document versions for migration. Retiring
the engine must preserve those readable formats. Legacy XLSX adapter contracts
must remain until replacement format coverage is proved; the generic OOXML/XLSX
packages already have no direct legacy workbook imports.

`workbook-io` now requires the document type as its first generic parameter,
followed by an optional diagnostic type. All native/XLSX adapters declare their
own document contract, and the generic package has no workbook dependency.
Boundary rules prohibit reintroducing either engine into this contract package.
This removes one dependency; it does not prove complete consumer retirement.
