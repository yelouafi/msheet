# Replacement requirements and evidence

## Scope update — 2026-09-27

The user reaffirmed that performance optimization is deferred until after product completion and
legacy cleanup. Prioritize correctness, complete product behavior and removal of
obsolete implementations. Record existing responsiveness, formula/persistence
throughput and memory-performance gaps for later review; do not continue tuning
these metrics or treat their timing targets as blockers for this correctness and
cleanup phase. Ownership, cancellation, bounded resource use and data integrity
remain correctness requirements. Historical performance requirements and results
below remain evidence, with optimization deferred by this instruction. The current
follow-up list is in [Deferred performance review](workbook-deferred-performance.md).


## Current scope clarification — 2026-09-12

The user explicitly removed compatibility with old native formats from the goal:
this is a development project and the final implementation is what matters.
Native v0/v1 migration, legacy autosave migration and preservation of old native
files are therefore not acceptance gates. Earlier migration obligations and
historical audit entries below are superseded on that point. Current native-v2
save/reload integrity, supported XLSX behavior, complete product behavior,
memory ownership and legacy implementation retirement remain required.
Responsiveness targets are deferred by the scope update above. Existing migration code may be removed during retirement; do not add
new compatibility work or delay completion for it.

The requested outcome is the complete workbook execution-model replacement,
consumer migration, and legacy retirement in `workbook-runtime-rewrite.md`.
`engine-next` is excluded. This matrix keeps the original thirteen gates; it
records exercised invariants separately from feature parity and production use.
A passing suite does not, by itself, prove that all legacy behavior was ported.

## Latest verification checkpoints — increments 678–869

**Current broad checkpoint — increment 869:** full npm test passes all builds/root
checks and 11,643 tests / 1,698 files / 37 workspaces, including 974 app tests.
All 193 compiled-browser cases / 12 groups / 3,005 assertions pass sequentially
after the workspace suite, without retries. Evidence: .tmp/full-workspace-869.log,
.tmp/release869-browser.log and workbook-acceptance-869.json. The digest of 3,567
source/config/test files is unchanged throughout verification. Total gzipped
JavaScript exceeds its unchanged budget by 1,362 bytes; the gap is recorded for
later review in workbook-deferred-performance.md. Six legacy session facets and
22 session files importing the old workbook remain. This checkpoint covers the
clipboard tiling/overlay fixes and migrations through 868, including retirement
of the old main/integration, atomic-precondition and rich-insertion test harnesses.
Final source retirement and architecture/adapter review remain open.


Increment 753 fixes autofill reinterpreting old input after date-order or numeric-
separator changes. Current runtime uses committed values and temporal types.
All 3,889 runtime and 1,751 session tests, runtime/session/app builds and root
checks pass; details and retained failure evidence are in
workbook-legacy-session-retirement.md.


A fresh complete `npm test` run passes all workspace builds, root boundary and
parity checks (871/871 reviewed mappings), and 11,517 tests / 1,578 files across
37 workspaces. This includes 965 app tests / 145 files, 1,706 session tests / 236
files, 91 interaction tests / 13 files and 396 renderer tests / 87 files.
Evidence: `.tmp/full-workspace-678.log`. Product sources remained unchanged during
this run. Increment-by-increment legacy contract mappings and focused UI evidence
are retained in `workbook-legacy-session-retirement.md`.

Session cleanup through 677 removes the legacy Text to Columns, whitespace and
duplicate cleanup, delimited text, status bar, format painter, hyperlink and Go To
facets and related wiring. The review also fixed oversized-table duplicate cleanup,
Go To/name-box clipboard outline dismissal and malformed Go To descriptor handling.
After increment 680, the direct import inventory lists 37 non-test session files
referring to the old workbook package, seven with value bindings. Legacy SpreadsheetSession and its
production dependency remain; source retirement is not complete.

Increment 679 fixes the Find/Replace clipboard outline gap discovered during the
broad checkpoint. Successful navigation/replacement now dismisses the submitted
outline while retaining clipboard data and newer copies; Find All and failures
preserve it. Nine guarded cases, current navigation DOM coverage, all 1,714 session
tests and session/app builds pass. Increment 680 also retires the remaining legacy Find/Replace facet after migrating
its replacement and validation fixtures; all 1,711 session tests / 238 files,
session/app builds and root checks pass. See
`workbook-legacy-session-retirement.md` and `.tmp/find679-*-final.log`.

Increment 682 fixes Name Manager navigation's copied-cell outline dismissal,
including table entries and preservation of a newer subscriber-created copy.
All 1,715 session tests / 239 files, ten Name Manager DOM cases, session/app builds
and root checks pass. Legacy Name Manager retirement remains open. See the
increment 682 record in `workbook-legacy-session-retirement.md`.

Increment 683 retires the legacy Name Manager facet and moves the current command
and read-model types to a neutral module. Six migrated fixtures exposed and fixed
silent conversion of whole-axis name definitions into finite rectangles. Creation
and update now reject that shorthand while explicit rectangles remain valid.
All 1,715 session tests / 240 files, ten Name Manager DOM cases, builds and root
checks pass. Direct old-workbook imports remain 37 session files / seven value
files; remaining legacy facets still require retirement.

Increment 684 retires the 871-line legacy print facet, its state/wiring and fourteen
migrated print contracts. All 1,715 session tests / 241 files, 22 print DOM cases,
session/app builds and root checks pass. Direct old-workbook imports now remain
in 36 non-test session files, seven with value bindings. Current print APIs and
behavior are unchanged; broader retirement and architectural review remain open.

Increment 685 retires the legacy formula-suggestion facet and preserves its six
inference/localization/preview/history/reload contracts in the current session.
An additional regression fixes a newer clipboard being cleared after a subscriber
cancels the preview and copies. All 1,716 session tests / 241 files and 30 command/
toolbar DOM tests pass. Direct old-workbook imports remain in 35 non-test session
files, seven with value bindings. Remaining retirement and final architecture
review are still open; performance remains deferred.

Increment 686 removes the chart panel's obsolete React reference/highlight fallback
and requires the current session reference commands. The panel is 230 lines shorter;
37 chart DOM tests, all 1,716 session tests, builds/root checks and 10 compiled
chart/Pivot integration cases (333 assertions) pass. The legacy reference-highlight
facet remains connected to old session consumers and is not yet retired. See
workbook-chart-reference-fallback-retirement.json and the retirement audit.

Increment 687 retires the 247-line legacy reference-highlight facet and grid hook.
The conditional-format editor accepts current typed drafts directly and ignores
disposed callbacks. All 1,718 session tests / 242 files, 65 conditional-format app
tests / four files, builds and root checks pass. See
workbook-legacy-reference-highlight-retirement.json. Direct old-workbook imports
remain in 35 non-test session files, seven with value bindings; final retirement
and architectural acceptance remain open. Performance stays deferred.

Increment 688 moves conditional-format commands and semantic panel contracts out
of the legacy facet into the current runtime API. The editor checks its panel
output against the shared read-model contract; custom-color consumers accept
read-only snapshots. All 1,718 session tests, 65 affected app tests, five color control tests,
session/app type builds and root checks pass. This separates contracts but does not retire the remaining legacy facet.

Increment 689 fixes late color-picker callbacks after unmount. Two regressions
first failed against the original code; all ten affected DOM tests now pass.
Already submitted mutations are preserved, while later palette writes and close
callbacks from an unmounted menu are suppressed.

Increment 690 migrates conditional-format range/formula helpers and panel-selection
contracts to the current editor, removing fourteen legacy helper methods and the
legacy selection view-model declaration. All 1,718 session tests / 243 files and
root checks pass. The remaining legacy panel/Pivot and mutation methods stay until
their consumers are migrated. See workbook-conditional-format-helper-retirement.json.

Increment 691 migrates the Pivot-values conditional-format scope fixture and
removes the legacy panel/scope/active-rule readers plus unused context callbacks.
The current test also verifies effective formatting and exact undo/redo. All 1,718
session tests / 244 files, session/app type builds and root checks pass. The legacy
conditional-format facet now retains only mutation methods; their migration remains
open. See workbook-conditional-format-pivot-retirement.json.

Increment 692 migrates rule-dispatch/history fixtures and removes the 80-line
legacy dispatcher. The migration exposed a current copy-outline dismissal gap;
committed rule changes now dismiss only the captured clipboard outline, preserving
new copies and paste data. All 1,720 session tests / 245 files pass. See
workbook-conditional-format-command-retirement.json. Direct legacy mutations and
final architectural acceptance remain open.

Increment 693 migrates six duplicate/delete/reorder/clear integration contracts
and removes five legacy methods (101 lines). The new fixture proves duplicates
follow their source, correcting an inaccurate note in increment 692. Session and
app type builds, the full session suite and root checks pass. Legacy create/update
and evaluation/structural/persistence fixture migration remain open. See
workbook-conditional-format-mutations-retirement.json.

Increment 694 migrates four rule-update/rejection contracts and removes the
111-line legacy update implementation. A fifth regression exposed omitted update
fields being replaced; current updates now retain existing ranges and stop-if-true
when omitted, while explicit edits still apply. All 1,721 session tests / 247 files
pass. See workbook-conditional-format-update-retirement.json. Legacy creation and
broader acceptance remain open.

Increment 695 migrates five conditional-format structural/reload fixtures to
current commands and snapshots. The tests preserve row/column formula rewrites,
cross-sheet #REF! behavior, effective formatting and serialized-document reload.
The full session suite, session build and root checks pass. This does not renew
browser persistence or native-byte-adapter acceptance. Legacy evaluation and
other integration fixtures still keep the creation facet alive.

Increment 696 migrates 33 conditional-format evaluation fixtures to current
commands and snapshots, retaining the original cases and expected numeric/color
results. All focused cases, the full session suite, session build and root checks
pass. Six cases remain in the old conditional-format integration file, alongside
other creation consumers. See workbook-conditional-format-evaluation-retirement.json.

Increment 697 removes the last legacy conditional-format integration file. Five
current-session tests cover cell formats/read models, names and controlled-clock
date evaluation; the owning formatting package now retains the full non-matching
identity check. Session and formatting suites, both builds and root checks pass.
Other clipboard/table fixtures still consume the legacy creation facet; its full
retirement and final acceptance remain open.

Increment 698 deletes the final 130-line legacy conditional-format facet and its
209-line validation module, retaining its sole predicate beside the legacy
clipboard caller. Ten remaining test setup calls now use their existing engine
directly; downstream assertions remain. All 1,720 session tests and 188 focused
clipboard/integration tests pass, with builds/root checks. Old-workbook imports
remain in 34 non-test session files, seven with value bindings. See
workbook-legacy-conditional-format-retirement.json; broader retirement remains open.

The latest renderer traversal (662) found all 101 top-level modules reachable from
the public entry with zero unreachable candidates. Reachability is not proof that
every exported helper remains necessary. Final schema/adapter/preparation-boundary
review and broader equivalence evidence remain required; compiled-browser
acceptance is renewed below.

The latest complete compiled acceptance checkpoint is increment 699:
193 tests / 12 groups / 3,005 assertions, all passing in one sequential run against
the rebuilt app. Evidence: .tmp/full-workspace-699.log and
.tmp/release699-browser.log. This renews browser acceptance without claiming
completion of legacy retirement or the remaining architectural audit.
The intermittent PivotChart report-opening observation retains diagnostics and
remains unproven. Performance optimization/timing gates remain deferred.

## Gate matrix

This matrix retains historical evidence and open correctness obligations. Use
checkpoint 869 above for the latest broad counts; older counts in individual rows
are historical. Timing, throughput, bundle size and unproven memory-performance
gaps are tracked in [Deferred performance review](workbook-deferred-performance.md)
and are not completion gates for the current correctness/cleanup phase. Tested
resource bounds, ownership, cancellation and save integrity remain required.

| Gate | Reviewed implementation and evidence | Status / remaining evidence |
| --- | --- | --- |
| 1. Complete authored schema, semantic runtime, validation, import ownership, numeric and formula-extension ownership | `packages/workbook-runtime/src/model/workbook.ts`, the document decoders, `prepare-workbook-document.ts`, and `formula-environment.ts`; `document-*`, `workbook-document-export`, and calculation tests. The public loader reconstructs and checks the corresponding semantic results. | Caller-supplied numeric adapters are now captured per runtime outside document data, retained through formula-pack installation/history, and supplied to parsing, calculation, fill, validation, conditional formats and Pivot paths. The original ownership declaration and additional custom-backend runtime regressions are reviewed; all baseline declarations are mapped. Native/XLSX adapter constructors and deferred app format setup now capture the supplied numeric methods; regressions cover export validation, import recalculation, caller mutation and v0/v1 migration. Final schema/adapter and production verification remain open. |
| 2. Stable versions, atomic commits, stale/foreign/reused plan rejection, observer isolation and reentrant queue | `internal/version-store.ts` owns preparation/publication/history; `internal/command-coordinator.ts` queues publication and owns background settlement. `version-store.test.ts` explicitly tests owned inputs, getters/cycles, stable reads, forged/foreign/consumed/stale preparations, observer failures and reentrancy. `command-coordinator.test.ts` and `background-command-coordinator.test.ts` test queued commands, stale output, cancellation, and fresh preparation after intervening edits. | Verified for the current runtime API. Background re-preparation never installs the previous candidate; it must prepare and publish against the current exact base. Rerun these tests after the remaining consumer changes. |
| 3. Scoped capabilities, composition, exact effects and incremental/full equivalence | Package boundary checker, narrow feature inputs, `prepare-command.ts`, `structural-commit-effects.test.ts`, calculation and mutation/structural tests. | Partial evidence. Mutation/construction declarations are mapped. Final preparation-boundary and integrated equivalence verification remain; successful example workloads are not a complete equivalence proof. |
| 4. Cells, formulas, spills, formatting, validation, conditional formats, merges, sheets, names, settings | Public `commands.ts`, `create-workbook-snapshot.ts`, and feature-specific runtime suites. Current-workbook name capture now passes rename/move, native reload, history and XLSX tests. | Case-level baseline mappings cover construction, formulas, structural references and formatting. Verify these through the final default production integration. |
| 5. Tables, calculated columns, totals, sorting, filters, outlines | Public table/filter/outline commands, their preparation modules, and runtime table/filter/outline suites; replacement session read models and UI tests. | Table/filter baseline scenarios are mapped. Populated table/Pivot/chart samples exist; final production correctness review remains; responsiveness and memory-performance measurements are deferred. Any demonstrated ownership leak remains a correctness defect. |
| 6. Copy/cut/paste/fill/structural transfers and all reference/annotation/object owners | `prepare-range-copy.ts`, `prepare-range-move.ts`, `prepare-range-paste-special.ts`, cell-shift plans, sheet-copy features; public transfer tests and session/UI/WebView suites. | Baseline transfer-family review is complete; compiled quoted-text paste now preserves tabs/newlines, formula values, saved undo/redo and reload; native external system-paste now passes in an isolated visible Chrome profile, including compiled-app calculation, autosave, live undo/redo and exact reload. Rich system clipboard transfer also passes through WebKit between replacement and explicit legacy fixtures. Final integration checks remain. Whole-axis edits now preserve per-sheet bounds and trim overflow, with the original visible-grid declaration reviewed. Oversized edits retain named caller history, project rule/table/Pivot source coverage and reject targeted table growth beyond the grid. Multi-second large structural preparation remains a responsiveness gap. |
| 7. Charts, Pivots, slicers/timelines, async computation and refresh | Runtime visual/Pivot commands and readers; `async-pivot-runtime.test.ts`, `pivot-calculation-task.test.ts`, slicer suites, and the real-worker WebView suite. Explicit refresh now re-prepares by report identity and reuses only matching validated computation inputs. | Suspended commands, including batches, can re-prepare after calculation-only publication while authored roots remain unchanged. Explicit refresh, definition edits and slicer selections now release the session submission queue and carry per-commit command identity; other foreground operations remain serialized. All async baseline cases are mapped, with atomic-edit scheduling differences explicit. Final application integration and scale coverage remain open. |
| 8. Exact history, stale-history rejection and async history integration | Version-store restoration and `packages/session/src/workbook-history-timeline.ts`; seeded coordinator histories, feature undo/redo/reload tests, session tests and real-worker exact-document restoration. | Current exercised histories pass. Baseline histories and the reviewed overlapping calculations pass; final production command/history integration remains open. |
| 9. Session/renderer/app migration and persistence failure handling | Replacement `workbook-session.ts`, renderer/interaction adapters, `WorkbookWorkspace.tsx`, `mount-workbook-workspace.tsx`, and browser persistence; DOM and default compiled release tests. | The default entry point now mounts the replacement workspace. One hundred and seventy-one compiled release tests (2,781 assertions, across twelve isolated browser groups) pass against the normal production build, including migration, the full create/open/edit/validate/print/save/reopen lifecycle, delayed-open cancellation, native download/edit/reopen with French UI preference and rejected-open document/history/reload preservation, hyperlink authoring and guarded external activation including imported unsafe targets, worksheet-scoped name creation/cross-sheet picking/editing/navigation/reload and rich XLSX export/warning/reopen/rejected-open preservation, quoted external-text paste/save/history, CSV/TSV import/export, Text to Columns with quoted fields, separate-destination overwrite approval and exact saved undo/redo/reload, page/split-pane controls with active draft/text-selection preservation across page-view commands, combined pane scrolling and sheet-switch restoration, New-workbook split preference reset, command-finder dispatch, selection summaries and desktop menu keyboard/row-insertion flows and toolbar keyboard traversal and responsive overflow at 360/640 pixels, workbook identity editing/persistence/undo/download names, native-pointer sheet-tab reorder/cancel with capture cleanup, inactive-tab context commands and mobile color/unhide dialogs, all-sheets navigation with overflow scrolling and committed sheet announcements, View-menu formula/headings/formula-bar toggles with focus, geometry, saved-data and undo preservation, all seven localized formula/settings and seven formula-editing browser scenarios, full/compact whitespace cleanup and range/table duplicate removal with exact saved history and reload, table creation/filter placement, multi-key sorting, Tab row expansion, filtered row paste, adjacent calculated-column paste with totals and metadata reload, filter-menu keyboard navigation, checklist wheel containment, virtual-scroll header alignment and current-region filter creation/clearing, automatic/manual value filtering, color filtering/sorting/reload, decimal-comma numeric conditions and date-specific conditions, all eight Go To/Special workflows with exact selection-area and unchanged-document checks, name-box naming/navigation and pointer/formula editing with font presets and size steps, Shift-arrow selection with visible endpoint scrolling, AutoSum menu focus/positioning and editable unsaved previews with exact history/reload and French shortcut cancellation, Insert Cells dialog and context-menu deletion with rewritten formulas, selected whole-row insertion and exact saved undo/redo/reload, generated-Pivot cell-shift guards across desktop menus and command search, visible held-arrow updates and 110%-zoom header hit testing with expanded formula bar and nonmodal Find, all eleven grid browser scenarios with real border/divider pixel checks, frozen hit testing and fractional-scroll line thickness, fill shortcuts/series/context commands with exact history and relative formulas, cell and whole-axis context menus with paste-special/structural/visibility commands and native Enter activation in Chrome, menu-authored print areas/repeated titles/manual breaks, header/footer edits and cleanup, frozen print focus, table/text lanes and hidden-value conditional graphics, anchored charts with visible unsupported-slicer warnings and generated PivotTable palettes/totals, actual Chrome PDF page count, margins, scaling, grid origin and page-specific content against preview, deferred XLSX codec loading and app/worker isolation. The finder self-entry now resets its query and focus in the compiled browser; final full-catalog coverage review remains open. Runtime submission identities now associate each publication with its own session intent. Explicit refresh, definition edits and slicer selections can overlap foreground edits. Definition edits validate report definition, retained capture, result revision and locale before re-preparing; other authored interleavings still need migration. |
| 10. Native and XLSX adapters with full supported behavior | Runtime native adapter, runtime XLSX import/export adapters, native format tests, XLSX corpus tests and compiled release file flows. | Complete supported-feature comparison with the legacy adapters and verify the final default production entry point. Current native-v2 save/reload integrity remains required; old-native migration compatibility is explicitly out of scope. Native v0/v1 compatibility types are now format-owned, with exact historical type compatibility and rich round-trips verified; the native package no longer has a production legacy-engine dependency. The XLSX bridge likewise owns its exact compatibility data contract and has no production legacy-engine dependency. Fourteen existing feature scenarios plus the mixed grid/name scenario now compare replacement/legacy data. Table reconciliation preserves overrides during XLSX and v0/v1 import; the compiled table import/autosave/reload case passes. Comparisons now also cover eighteen chart serialization sites and twelve Pivot scenarios; shared retained-cache identity is fixed and verified through compiled XLSX download. Current 126 bridge tests pass. Shared differential checks now require import/export/redecoded diagnostics and byte/document ownership as well as complete data equality; additional filter, conditional-format normalization, shared/array formula, date-system, data-table, rich-text, core-grid and annotation fixtures exercise both adapters, with typed malformed/oversized rejection checked on both paths. The table-total override warning is an explicit fixture-level difference. Five direct authored chart comparisons now cover Scatter/Bubble omission and Pie approximation before XLSX normalization; imported chart defaults and definition-name warning/rejection cases are also compared. Source-level schema coverage reconciliation and native adapter comparisons remain open; this is not exhaustive adapter completion. |
| 11. Ported semantic tests, construction/command parity, differential/metamorphic/seeded coverage and injected failures | `calculation-parity.test.ts`, seeded coordinator/structural tests, import validation tests, and the captured legacy case inventory below. | All 871 static legacy declarations now have reviewed assertion mappings, including explicit architectural migrations. Final production integration and broader generated/injected-failure coverage still require verification. |
| 12. Full builds, boundaries, tests, UI checks and scale; no legacy kernel behind facade | Isolated replacement app/worker bundle inventories and compiled release checks; package suites; correctness-checked storage, formula and structural benchmarks, plus sequential before/after shared-core samples in `benchmarks/core-performance-2026-09-08.json`. | Checkpoint 869 passes all builds, boundary/parity checks and 11,643 tests across 37 workspaces; all 193 compiled browser cases also pass with an unchanged source digest. All 41 current source smoke files are verified across repaired/resumed runs (124 tests / 1,997 assertions). Broader catalog review and later retirement changes require renewed acceptance checks. Combined table/Pivot/chart samples now cover 25,000 records and an additional 4,000-bucket report; further responsiveness and isolated retained-memory measurements are deferred. At 50,000 formulas, synchronous move/insert commands take several seconds. The scaled browser workload now passes seven operations with default work limits after correcting copy accounting; observed browser-task gaps remain recorded for the deferred performance review. The ownership-tracking update reduces the isolated copy-cell phase median about 4.7%, but the complete 50,000-formula browser run remains about 57 seconds with 293–679 ms task gaps (ownership-2026-09-10.json). |
| 13. Retire the old implementation after parity | `workbook-legacy-retirement.md`, direct import/manifests inventory, and isolated replacement bundle checks. | Default production cutover and compiled app/worker isolation pass. Native-format and XLSX bridge production dependencies are retired and their compatibility schemas are retained independently. Open: legacy source and remaining app/session exports/types and dependencies remain; retire those legacy APIs and sources while preserving current native-v2 and supported XLSX behavior. Old-native compatibility is not a retirement condition. |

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

The checked assertion ledger currently covers 871/871 declarations, with no open declarations.
The latest review includes retained-source Show Details through the replacement
UI, deterministic refresh ordering with atomic shared-source updates, and
Pivot-backed name/chart lifecycles, slicer connections and default naming,
and conditional-format scope movement, copying, clearing and persistence.
Recent mappings retain original list and formula-validation fixtures for writes,
coverage, sources, complete batch results, warning/error behavior and table
expansion. Formula-syntax cases exposed and fixed malformed rule authoring.
API representation changes are recorded per mapping; passing these cases does
not complete the broader validation or migration gates.

Construction table mappings cover all five identity/geometry defects, five typed
payload defects, and nine legal totals with exact style metadata. The new authored
schema requires explicit overrides for retained total-row cells. The strict runtime decoder requires all six table-style flags. Final adapter
verification must cover legacy partial styles and native v0/v1 migration; baseline
declaration mapping alone does not prove complete file compatibility.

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
| Slicer error read models and automatic-refresh replanning | Host failures return typed computation rejections with report/source ownership without publishing partial workbook state; successful recovery is tested. | Legacy per-report error display and the remaining automatic-refresh interleavings still need review. |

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


## Pivot calculation browser migration update (2026-09-10)

The final compiled release run passes 156 cases and 2,365 assertions across ten sequential groups. The original five Pivot calculation scenarios are migrated, preserving their scenario names and adding exact native history/reload checks. Coverage includes all six base-field modes, automatic subtotals, date/numeric grouping, and grouping selected grid members followed by rename and ungroup. Selected-member semantics are read from bounded retained-layout queries; numeric defaults and localized input formatting live in session. Fourteen original Pivot formatting/integration browser scenarios remain, along with the broader UI-affordance review and all still-open gates above. Detailed current checks and the accounted 1,086,555-byte gzip bundle are recorded in `workbook-runtime-cutover-audit.md`.

The current compiled formatting group covers Show Details with bold extracted headers, measure number-format presets, displayed clipboard text with rich editable pasted cells, and Pivot style/banding; exact history and native reload pass. Ten original Pivot formatting/integration scenarios and the broader acceptance/retirement gates remain open.

The formatting source/compiled group now passes six scenarios (107 assertions), adding filtered-out empty Pivot items and complete icon-set authoring/navigation/reference picking. Eight original Pivot browser scenarios remain; the last whole-release result remains 160 tests pending the next complete run.

The current whole-release run passes 163 tests / 2,525 assertions. Restored Pivot grid field headers now cover contained keyboard focus, sorting, draft member Apply/Cancel, label/value/rank dialogs and exact history/reload. Seven original Pivot scenarios remain, including comprehensive field-list drag/report-filter affordances, plus the broader gates.


Increment 440 restores inspector field dragging, insertion/reordering and edge scrolling with session-authored commands and headless pointer handling. The affected compiled browser group passes 8 tests / 188 assertions, including pointer cancellation and exact history/reload. Session 1,667, interaction 85 and app 926 tests pass, with final panel cancellation validation (19 tests), builds, boundaries and explicit bundle budgets also passing. This adds coverage without retiring the still-incomplete comprehensive Pivot workflow; seven original Pivot browser scenarios and the broader acceptance/retirement gates remain open. The last whole compiled run is still increment 439's 163 tests / 2,525 assertions.


Increment 441 completes the original PivotTable formatting workflow, including staged grid report filters, active report outlines, Refresh All, source replacement and final-report/source cleanup. The workflow also exposed and fixed blank generated numeric formula-bar values. The canonical source suite passes 9 tests / 247 assertions; the whole compiled release suite passes 165 tests / 2,612 assertions across 11 groups. Runtime 3,803, session 1,671 and renderer 508 tests pass; app 928 tests plus final affected 66 DOM tests, package/app builds, root checks, visual inspection and explicit bundle budgets pass. Six original integration scenarios remain (M2 acceptance, named/chart binding, GETPIVOTDATA, slicer, timeline and PivotChart), along with the broader gates.


Increment 442 adds four source/compiled Pivot integration cases (81 assertions each), restores slicer/timeline selection summaries and passes the whole compiled release suite: 169 tests / 2,693 assertions across 12 groups. Session 1,671, renderer 508, affected slicer DOM tests, builds, root checks and unchanged bundle budgets pass. GETPIVOTDATA, slicer and synchronized PivotChart replacement coverage is present. Timeline interaction coverage passes, but its original explicit source-date formatting remains unverified: restore the general formatting picker and assert generated date display before retiring that scenario. M2 acceptance and named-range/chart result binding remain unported. The legacy integration wrapper and broader acceptance/retirement gates remain open.


Increment 443 restores the general number-format picker and a custom-pattern popup, and fixes missing source formats on generated Pivot member cells. The timeline now applies its original date format through UI and verifies all four displayed dates; both Pivot axes have format regression coverage. Full runtime 3,803, session 1,671, Pivot 153 and app 930 tests pass, along with builds, root checks, visual inspection and explicit bundle budgets. The full compiled release suite passes 169 tests / 2,697 assertions across 12 groups. Two original integration scenarios remain: M2 acceptance and named-range/chart result binding. The custom-format preview and broader UI-affordance review remain open, along with the other acceptance/performance/adapter/retirement gates.


Increment 444 completes the six original Pivot integration scenarios in the canonical source suite, including full acceptance across reload and named-range/chart result binding. It restores YMD settings, automatic aggregation-caption updates and guarded tab pointer capture. Final compiled release verification passes 171 tests / 2,780 assertions across 12 groups. All 41 current source smoke files are verified (124 tests / 1,997 assertions) across unchanged successful prefixes, repaired cases and resumed suffixes, with exact file coverage recorded in `.tmp/pivot-m2-smoke-summary.json`; this was not one uninterrupted green run. Session 1,672 tests, affected app DOM checks, builds, root checks and unchanged bundle budgets pass. All original Pivot browser scenarios now have replacement coverage. The initial source-only blank-reload cause remains unconfirmed, and broader UI/catalog, custom-format preview, adapter comparison, responsiveness, memory and legacy retirement remain open.


Increment 445 restored the custom-format preview; source startup diagnostics and 20 passing repeated reloads do not establish the original blank-reload cause. Increment 446 extends XLSX comparison evidence as recorded in gate 10 and the cutover audit. The remaining original gates stay open.


Increment 448 removes old-native v0/v1 and legacy-autosave compatibility from acceptance per the user's explicit instruction. It adds resumable formula selection and projection cleanup. Final repository validation passes all builds/checks and 11,450 tests in 37 workspaces; all 171 compiled cases / 2,781 assertions pass. Isolated 50,000-formula samples reduce worst task gaps for move/write/copy/sort to 318/309/340/297 ms from 902/691/782/749 ms with similar total duration. Insert/fill still approach 720 ms and memory/legacy-removal gates remain open. The raw benchmark and limits are recorded in the cutover audit; no statistical latency guarantee or complete responsiveness claim is made.
