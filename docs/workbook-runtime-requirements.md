# Replacement requirements and evidence

The requested outcome is the complete workbook execution-model replacement,
consumer migration, and legacy retirement in `workbook-runtime-rewrite.md`.
`engine-next` is excluded. This matrix keeps the original thirteen gates; it
records exercised invariants separately from feature parity and production use.
A passing suite does not, by itself, prove that all legacy behavior was ported.

## Gate matrix

| Gate | Reviewed implementation and evidence | Status / remaining evidence |
| --- | --- | --- |
| 1. Complete authored schema, semantic runtime, validation, import ownership, numeric and formula-extension ownership | `packages/workbook-runtime/src/model/workbook.ts`, the document decoders, `prepare-workbook-document.ts`, and `formula-environment.ts`; `document-*`, `workbook-document-export`, and calculation tests. The public loader reconstructs and checks the corresponding semantic results. | Caller-supplied numeric adapters are now captured per runtime outside document data, retained through formula-pack installation/history, and supplied to parsing, calculation, fill, validation, conditional formats and Pivot paths. The original ownership declaration and additional custom-backend runtime regressions are reviewed; the remaining baseline schema/semantic review stays open. |
| 2. Stable versions, atomic commits, stale/foreign/reused plan rejection, observer isolation and reentrant queue | `internal/version-store.ts` owns preparation/publication/history; `internal/command-coordinator.ts` queues publication and owns background settlement. `version-store.test.ts` explicitly tests owned inputs, getters/cycles, stable reads, forged/foreign/consumed/stale preparations, observer failures and reentrancy. `command-coordinator.test.ts` and `background-command-coordinator.test.ts` test queued commands, stale output, cancellation, and fresh preparation after intervening edits. | Verified for the current runtime API. Background re-preparation never installs the previous candidate; it must prepare and publish against the current exact base. Rerun these tests after the remaining consumer changes. |
| 3. Scoped capabilities, composition, exact effects and incremental/full equivalence | Package boundary checker, narrow feature inputs, `prepare-command.ts`, `structural-commit-effects.test.ts`, calculation and mutation/structural tests. | Partial evidence. Review all legacy mutation/construction cases and preparation failure boundaries; successful example workloads are not a complete equivalence proof. |
| 4. Cells, formulas, spills, formatting, validation, conditional formats, merges, sheets, names, settings | Public `commands.ts`, `create-workbook-snapshot.ts`, and feature-specific runtime suites. Current-workbook name capture now passes rename/move, native reload, history and XLSX tests. | Functional paths exist; complete the case-level baseline mapping for construction, formulas, structural references and formatting. |
| 5. Tables, calculated columns, totals, sorting, filters, outlines | Public table/filter/outline commands, their preparation modules, and runtime table/filter/outline suites; replacement session read models and UI tests. | Complete the table/filter scenarios in both large legacy engine suites and add representative populated table scale evidence. |
| 6. Copy/cut/paste/fill/structural transfers and all reference/annotation/object owners | `prepare-range-copy.ts`, `prepare-range-move.ts`, `prepare-range-paste-special.ts`, cell-shift plans, sheet-copy features; public transfer tests and session/UI/WebView suites. | Complete the baseline transfer-family review and remaining external-text clipboard check. Whole-axis edits now preserve per-sheet bounds and trim overflow, with the original visible-grid declaration reviewed. Oversized edits retain named caller history, project rule/table/Pivot source coverage and reject targeted table growth beyond the grid. Multi-second large structural preparation remains a responsiveness gap. |
| 7. Charts, Pivots, slicers/timelines, async computation and refresh | Runtime visual/Pivot commands and readers; `async-pivot-runtime.test.ts`, `pivot-calculation-task.test.ts`, slicer suites, and the real-worker WebView suite. Explicit refresh now re-prepares by report identity and reuses only matching validated computation inputs. | Suspended commands, including batches, can re-prepare after calculation-only publication while authored roots remain unchanged. Explicit refresh, definition edits and slicer selections now release the session submission queue and carry per-commit command identity; other foreground operations remain serialized. Full async migration and scale coverage are open. |
| 8. Exact history, stale-history rejection and async history integration | Version-store restoration and `packages/session/src/workbook-history-timeline.ts`; seeded coordinator histories, feature undo/redo/reload tests, session tests and real-worker exact-document restoration. | Current exercised histories pass. Keep this gate open until all migrated command families and overlapping authored calculations are reviewed. |
| 9. Session/renderer/app migration and persistence failure handling | Replacement `workbook-session.ts`, renderer/interaction adapters, `WorkbookWorkspace.tsx`, `mount-workbook-workspace.tsx`, and browser persistence; DOM and dedicated compiled release tests. | The default entry point still initializes the legacy application. Runtime submission identities now associate each publication with its own session intent. Explicit refresh, definition edits and slicer selections can overlap foreground edits. Definition edits validate report definition, retained capture, result revision and locale before re-preparing; other authored interleavings still need migration. |
| 10. Native and XLSX adapters with full supported behavior | Runtime native adapter, runtime XLSX import/export adapters, native format tests, XLSX corpus tests and compiled release file flows. | Complete supported-feature comparison with the legacy adapters and verify the final default production entry point. Preserve legacy native save migration after engine retirement. |
| 11. Ported semantic tests, construction/command parity, differential/metamorphic/seeded coverage and injected failures | `calculation-parity.test.ts`, seeded coordinator/structural tests, import validation tests, and the captured legacy case inventory below. | Open: the inventory contains 871 static legacy declarations; it is not a completed case-to-case coverage map. |
| 12. Full builds, boundaries, tests, UI checks and scale; no legacy kernel behind facade | Isolated replacement app/worker bundle inventories and compiled release checks; package suites; correctness-checked storage, formula and structural benchmarks, plus sequential before/after shared-core samples in `benchmarks/core-performance-2026-09-08.json`. | Repeat full final checks after cutover. Combined table/Pivot/chart samples now cover 25,000 records and an additional 4,000-bucket report; production responsiveness and isolated retained memory still need evidence. At 50,000 formulas, synchronous move/insert commands take several seconds. |
| 13. Retire the old implementation after parity | `workbook-legacy-retirement.md`, direct import/manifests inventory, and isolated replacement bundle checks. | Open: legacy source, production entry point, consumer exports/types and dependencies remain. |

## Baseline inventory

Run from the repository root:

```sh
node scripts/audit-workbook-parity.mjs > .tmp/workbook-parity-inventory.json
```

The TypeScript-based inventory records test declarations, suite titles, locations,
file/body fingerprints, and direct command/call syntax. It does not expand
parameterized cases or inspect imported helper behavior. A matching title or
command is only a candidate for review, not proof of equivalent assertions.
`workbook-legacy-test-baseline.json` retains the original 58-file, 871-declaration
baseline so retirement cannot silently erase its obligations. The legacy
workspace's current actual run passes 1,120 expanded tests. File fingerprints
also cover fixtures declared outside test bodies within those files; imported
fixtures must still be inspected separately.

The two large engine suites contain 327 declarations; construction validation
contains 59, range deletion 55, data validation 47, Pivot reports 44, and async
Pivot computation 25. These are priority families for a case-level mapping.
Remaining files are listed individually in the baseline, including transfer,
reference, history, protection, chart, dependency, and Pivot consumer invariants.

The checked assertion ledger currently covers 649/871 declarations, with 222 open.
Recent mappings retain original list and formula-validation fixtures for writes,
coverage, sources, complete batch results, warning/error behavior and table
expansion. Formula-syntax cases exposed and fixed malformed rule authoring.
API representation changes are recorded per mapping; passing these cases does
not complete the broader validation or migration gates.

Construction table mappings cover all five identity/geometry defects, five typed
payload defects, and nine legal totals with exact style metadata. The new authored
schema requires explicit overrides for retained total-row cells. Legacy partial
table-style acceptance remains unmapped: the strict runtime decoder requires all
six style flags, and the native v0/v1 migration path still needs verification.

## Async cases reviewed during this audit

The source baseline is
`packages/workbook/src/pivot/__tests__/async-computation.test.ts`.

| Legacy behavior | Current replacement evidence | Assessment |
| --- | --- | --- |
| Own executor output; do not expose mutable source-cache data | `pivot-calculation-task.test.ts` tests detached input/output, frozen shared datasets, malformed output, and delayed cancellation. | Runtime ownership behavior exercised. |
| Commit independent computations despite unrelated revisions | `async-pivot-runtime.test.ts` now tests unrelated gridline edits and two independent concurrent refreshes. | Explicit refresh preserves the intervening commit and publishes against the latest base. Independent definition edits also commit after unrelated authored changes; other authored async commands retain stricter preconditions. |
| Avoid two publications for concurrent refresh of the same owner | `async-pivot-runtime.test.ts` tests two refreshes of one report; only one commits. | Target result revision is checked before re-preparation. |
| Handle report moves, renames and deletion during refresh | Parameterized runtime tests exercise all three, including native reload. | Moves/renames survive; deleted reports are not resurrected. Creation/duplication and the automatic-refresh variants still need direct baseline review. |
| Do not apply obsolete source/locale computation | Source edits force another computation; cache tests separately vary data, schema, normalized definition and locale. | Correct refreshed source and cache-key behavior exercised. The definition-edit parity suite now directly verifies stale-locale rejection and exact preservation of the report/result. |
| Cancellation and exact history during asynchronous work | Runtime, generic coordinator, and real-worker tests cover cancellation, latest-base history, undo/redo and ignored late output. | Exercised for these refresh paths; session tests additionally cover an intervening edit, exact commit-order history, undo cancellation and editor attribution. |
| Slicer cancellation and initiating-object/connection changes | `async-slicer-parity.test.ts` directly holds worker results, cancels after partial calculation, deletes the initiating object, and changes connections before completion. | These scenarios are mapped. Submission-ticket cancellation now also verifies that one of two concurrent Pivot commands can be canceled while the other publishes. |
| Slicer error read models and automatic-refresh replanning | Host failures reject the runtime command promise without publishing partial workbook state; successful recovery is tested. | Legacy per-report error display and the remaining automatic-refresh interleavings still need review. |

The audit exposed the unnecessary stale rejection on an unrelated edit and led
to the explicit-refresh fix. Session publication now looks up captured selection,
editing and clipboard intent by a runtime-issued command identity. The identity
is available before publication, survives background re-preparation, conveys no
history/publication authority, and is absent from the persisted document. The
session releases its submission queue for explicit refresh and definition edits. Its mapping is
removed when each submission settles.

`workbook-background-refresh.test.ts` exercises both raw and semantic refresh,
intervening edits, exact history order, undo cancellation, and a held foreground
editor calculation. The latter retains its draft when refresh publishes, then commits its cell edit
using a fresh preparation if authored roots remain unchanged. This path shares
one time and resource budget and reuses only validated matching computations.
For this foreground editor path, intervening authored changes still reject. The shared path now includes batches,
report creation, definition edits, slicer selection and worksheet copies. Batch
revision expectations and explicit refresh owners are checked on re-preparation.
Definition edits additionally re-prepare across unrelated authored changes; remaining command families still need their authored-interleaving migration. The real-worker WebView
refresh test now exercises the public session, with two worker requests total
(creation and refresh) and exact undo/redo after an intervening edit.

## Checked case-level evidence

`workbook-runtime-parity-evidence.json` records reviewed legacy-to-replacement
assertion mappings. The first six mappings cover every declaration in the
legacy notes and hyperlinks suites. The public runtime scenarios verify exact
annotation metadata and owning content, omitted/explicitly cleared metadata,
row movement/deletion, cross-sheet hyperlink targets and named-target renames.
Every mutation additionally verifies JSON reload and exact undo/redo documents.
The legacy combined content/metadata write is explicitly mapped to one atomic
`workbook.batch` containing content and annotation commands.

`npm run check:workbook-parity-evidence` is part of `npm run check`. It validates
references against the frozen baseline and current replacement inventory, rejects
duplicate credit and changed file/body/helper fingerprints, and reports remaining
obligations. Test identity includes the body fingerprint because two legacy
parameterized declarations can share a title. Hashes detect drift; they do not
prove semantic equivalence or replace manual assertion/fixture review. Local
helpers are covered by the source-file fingerprint; imported fixture helpers
are separately recorded with their review and fingerprint.

The replacement inventory includes runtime, core, and data-validation tests.
Pure helpers moved out of the legacy workbook are verified in their owning domain
packages. Adding an inventory source grants no parity credit by itself; every
declaration still requires a reviewed assertion mapping with unchanged fingerprints.

For the complete outstanding list, run
`node scripts/check-workbook-parity-evidence.mjs --json`. Adding
`--require-complete` makes unmapped cases fail the retirement gate. The current
result is reported from the current ledger; ordinary checks
validate recorded evidence without pretending the entire gate is complete.

Validation for this addition: 2,489 runtime tests pass, the runtime and parity
builds pass, and the three checker tests verify incomplete coverage reporting,
changed/missing references, duplicate credit and imported-helper drift. The
strict completion command correctly exits unsuccessfully while cases remain.


## Manual Pivot definition and async parity

The four newly reviewed legacy async declarations cover atomic definition/result
publication, independent concurrent definition edits, retained source data during
live edits, and stale-locale rejection. Review exposed two failures: definition
edits implicitly captured new manual worksheet data, and unrelated authored
changes rejected otherwise independent computations.

Manual definition edits now calculate each report's own retained source snapshot,
including its original source revision. Reports sharing a source may have distinct
captures. Live automatic reports continue to settle current inputs; explicit
refresh replaces manual captures. Operation-local retained-result identities keep
batch finalization and revision stamping from silently refreshing those results.
A later explicit refresh invalidates that hint by producing a new result.

Pending direct definition commands re-prepare only while the target definition,
source binding, retained capture, result revision and locale still match their
initial expectations. Moves and renames are preserved; deletion, competing
updates, refresh and locale changes reject. Current placement is checked again,
so newly occupied output cells cannot be overwritten by completed worker output.
One command budget and computation cache span all attempts.

The session releases both raw definition commands and semantic field, grouping,
filter, measure and presentation edits after submission. The runtime still owns
publication; actual publication order determines history and pending-command
counts. Session tests verify intervening live edits and navigation, retained manual
results, and exact undo/redo. The real-worker WebView case verifies the semantic
presentation-edit path with exactly two worker requests (creation and edit),
including JSON load and history. Source edits, creation, copies and arbitrary
batches still need their remaining authored-interleaving review.

Validation of this definition/async change: 2,504 runtime, 1,454 session and 713 app
tests pass; runtime/parity, session and app builds pass; all six real-browser Pivot
worker tests pass; `npm run check` validates the 10 reviewed mappings and reports
861 remaining declarations. These results do not close the remaining cutover gates.


## Slicer definition calculation and async parity

Slicer selection, connection changes, removal and host-sheet removal now use the
same manual definition-calculation path. `prepare-pivot-definition-calculation.ts`
centralizes retained per-report source captures and operation-local result hints;
automatic reports continue to settle live data. A direct legacy-runtime probe
confirmed that after changing a worksheet value from 3 to 33, selecting its cached
member yields 3 and removing the filter yields the original total 10. Replacement
tests now assert that behavior instead of implicitly refreshing manual data.

A pending selection validates its initiating object's source, field, connections
and selection as well as each connected report's definition, capture, result
revision and locale. It can preserve unrelated live edits, but rejects a removed
object, changed connections or competing report definitions. Publication remains
atomic across all connected computations; cancellation after one completed result
still publishes nothing. Raw and semantic list-slicer selections release the
session submission queue. Timeline and connection-editor submission behavior
remains to be reviewed separately.

Ten runtime scenarios cover partial-worker atomicity, failure recovery, cancellation,
owner/connection conflicts, live source edits, connection/deletion retention and
host-sheet removal. The failure test preserves the current promise-rejection API;
it does not establish parity for legacy per-report `lastRefreshError` display.
Four additional legacy async declarations are mapped, bringing the checked review
to 14/871; 857 remain open. Full validation passes 2,514 runtime, 1,456 session,
713 app tests and seven real-browser worker tests. Runtime/parity, session and app
builds pass. The browser selection case retains result 3 after a source edit to 33,
with JSON loading, exact history and two worker computations total.


## Cancellation of individual submissions

`WorkbookRuntime.submit` now returns a ticket with `cancel()`. It cancels only that
queued or pending command and returns false after settlement or publication.
Queued cancellation prevents preparation. Pending cancellation detaches delivery,
cancels the active host task and preserves other pending commands. The ticket
continues to target the current computation after re-preparation. Publication
revokes cancellation before notifying observers, so reentrant cancellation cannot
turn a committed command into a canceled result. Settled tickets clear their
cancellation relay rather than retain the coordinator through that callback.

Nine focused cases exercise queued cancellation, independent pending commands,
late unsafe output, publication observers, cancellation during initial preparation
and re-preparation, replacement tasks, disposal and public Pivot history/reload.
The slicer partial-computation test now cancels its own submission ticket. Its
legacy mapping includes the independent public Pivot scenario, removing the prior
single-pending-command limitation of that evidence. Session-wide cancellation
remains available; this does not claim a new per-report cancellation UI.

Validation: the full runtime suite passed 2,521 tests before two final reentrant
initial-preparation cases were added; all 19 tests in the final cancellation and
async slicer files pass. The 1,456 session and 713 app tests pass, as do the runtime,
parity, session and app builds and repository checks. The checked baseline remains
14/871 reviewed; the other cutover gates are unchanged.

### Resolved spill-child direct-write mismatch

The legacy integration declaration `blocks a spill when a child cell is edited
directly` is now mapped. Direct `cells.write` commands author a blocker inside
an existing spill, preserving the original behavior: the anchor becomes SPILL,
the authored child loses generated metadata and other generated cells disappear.
Recalculation already handles this ownership transition; the extra direct-write
rejection was removed. Separate partial-spill guards on clears and range
operations remain in place. Runtime history/reload, ordered batches and the
session editor regression cover the restored behavior and undo/redo.
