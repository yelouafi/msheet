# Replacement requirements and evidence

Final acceptance (1091): all thirteen gates are verified for the agreed correctness
and legacy-cleanup scope. The uninterrupted root run passes all 36 builds, repository
checks and 10,736 tests across 1,770 files / 36 workspace suites. All twelve compiled
browser groups pass 195 tests / 3,069 assertions after correcting a browser helper
race: it now waits for inputs mounted by an asynchronous details toggle. The original
failure is retained; no product code, semantic assertions or timeout bounds changed.
Production/package-test sources and all 19 build files stayed unchanged. The sole
source change during root acceptance was that browser-only helper; all 3,537 files
match the start of the successful browser rerun. App and worker inventories exclude
the retired workbook. See `workbook-acceptance-1091.json` and
`workbook-browser-acceptance-1091.json`. Performance optimization remains deferred;
known XLSX losses and old-native migration exclusions remain explicit below.

Test coverage audit (1090): gate 11 is verified. The current evidence checker
reports all 871 baseline declarations reviewed, with no missing mappings or hash
drift. Source review confirms construction/captured-input checks, finite legacy
oracles, authored-only reconstruction and independent seeded Pivot models, plus
real feature/final-preparation fault injection with zero publication and exact
retry/history assertions. All 17 preparation and 99 schema audit fingerprints
match their passing evidence. `workbook-test-coverage-audit-1090.json` records the
requirements and limits. The final 1091 root and browser acceptance below now verifies gate 12.

Adapter acceptance (1089): gate 10 is verified for current-native v2 and the
supported XLSX mappings with explicit format limitations. All 78 inventoried
shapes / 495 field entries now have reviewed codec policies and test references.
New list/timeline slicer cases verify native exactness, connected report updates
after reopening, and XLSX omission/materialization diagnostics. All 77 native and
243 bridge tests pass. The rebuilt default production app passes all seven file
workflows / 117 assertions. `workbook-adapter-acceptance-1089.json` records current
source/log/build evidence; known external-resave failures remain documented, not
reclassified as passes. Gates 11 and 12 remain open.

Name/rule/table/worksheet reconciliation (1088): source-level mapping and current
assertions now cover named formula scope/error/binding policies, conditional-format
and validation fields, table formulas/overrides, filters/sorts, and worksheet
metadata/outlines/anchors. Native exact round trips and later-edit XLSX cases are
linked per group in the field inventory. Existing warnings cover reviewed losses;
no product code or tests changed and passing 1087 suites were not rerun. Seven
aggregate/chart-source/object shapes remain pending. External LibreOffice resave
limitations remain distinct from direct round-trip guarantees. Gate 10 stays open.

Cell/settings reconciliation (1087): format, value/source, spill, annotation,
hyperlink and workbook-preference mappings now have reviewed codec/test policies.
The outstanding automatic-format ownership loss is explicit: XLSX export warns
that inferred number formats become explicit formats. Paired byte/reopen/edit
cases verify native percent formatting clears on a later plain-number edit,
while XLSX retains its explicit format. All 75 native and 241 bridge tests, root
checks and the bridge build pass. The broader gate 10 remains open for pending
name/rule/sheet/chart-source/table fields; see the field inventory.

Pivot field reconciliation (1086): retained source/cache inputs, definition
mapping, schema changes, grouping/filter/sort/style/total fields and explicit
flattening policies have codec and case-level evidence in the field inventory.
Native tests preserve complete retained state through reload, refresh and history.
The review found that automatic source-change refresh became manual on XLSX
reopen without a diagnostic. Export now warns that this policy is not retained;
two range/table cases verify current totals, subsequent source edits and explicit
refresh, without changing the source workbook. All 240 bridge tests, bridge build
and root checks pass; final warning wording passes both focused cases. Gate 10
remains open for the pending field groups.

Hidden table filter repair (1085): a valid public-command workbook kept its active
predicate after hiding filter buttons, but XLSX export dropped that predicate.
The bridge now exports it and the standalone codec encodes every column button
as hidden. Import preserves the table-wide visibility flag, criteria and sort;
mixed per-column button visibility retains its existing normalization warning.
Three layer-specific regressions pass, including row visibility and re-enabling
buttons after strict reload. All 138 standalone XLSX tests, 238 bridge tests,
both builds and root checks pass. Field reconciliation remains partial and gate
10 remains open. Logs and source references are recorded in
`workbook-adapter-field-inventory-1082.json`. No external-resave claim is made.

Chart presentation reconciliation (1084): populated native/XLSX byte tests cover
fill, line, marker and text styles, axis/gridline metadata, chart/plot areas, title
references, legends, labels and visibility settings. Native preserves all fields.
XLSX export silently discarded literal axis-title text when a cell reference was
also present; it now warns explicitly while retaining that reference. Value-axis
type omission is an equivalent default. All 74 native tests, 237 bridge tests and
root checks pass; detailed logs and reviewed field policies are recorded in
`workbook-adapter-field-inventory-1082.json`. This does not close gate 10 or claim
external-resave fidelity.

Adapter nested metadata review (1083): direct native and XLSX round trips now
exercise legacy/modern protection verifiers, password-protected multi-area edit
ranges, and custom print sizes/margins/scaling/header/footer metadata. Reopened
workbooks retain their verification requirement. Four new cases pass with all
73 native and 236 bridge tests; both package builds pass. The existing native
image case now includes title metadata alongside exact image/document equality.
The field checklist has 77 shapes / 489 entries; reviewed annotation, image and
print/protection groups have codec/test references. Remaining groups stay pending.
No product code changed, and no external-resave claim is added. Gate 10 remains
open; evidence is in `workbook-adapter-field-inventory-1082.json`.

Adapter field reconciliation (1082): gate 10 remains open. The explicit checklist
now includes 70 shapes / 468 field entries, including nested annotation and image
payloads. Annotation codec review covers every person, comment and mention field;
two new native cases assert exact whole-document preservation of formatting,
notes, hyperlinks and threads, including annotations on otherwise empty cells.
All 71 native tests / 22 files pass. Image XLSX mapping is reviewed with its
existing byte/metadata/anchor assertions. Unreviewed shapes remain explicitly
pending in `workbook-adapter-field-inventory-1082.json`; this is not a complete
recursive schema or acceptance claim. Product source is unchanged.

Application migration audit (1081): gate 9 is verified. Reviewed default mounting,
session subscriptions/commands, renderer viewport ownership, file replacement and
host persistence agree with the architecture boundaries. Existing assertions
cover stale opens and drafts, malformed storage without blank overwrites, ordered
saves, failure/retry, disposal and localized command errors. All twelve reviewed
files match the passing full acceptance fingerprints; fresh worker lifecycle
coverage is recorded at 1080. No product code changed or tests were rerun.
Evidence: `workbook-app-migration-audit-1081.json`. External adapters remain gate 10.

Charts/Pivots/async audit (1080): gate 7 is verified. Source and assertion review
covers chart lifecycle, manual/automatic Pivot captures, connected slicer/timeline
updates, cancellation, stale-work rejection, session publication order and exact
history. All seven real-worker browser cases pass freshly (34 assertions),
including re-preparation and out-of-order editor completion. Thirteen reviewed
files match full acceptance; compiled chart and Pivot groups remain the passing
1071 production evidence. `workbook-visual-async-audit-1080.json` records the
review. Other foreground operations remain serialized; performance optimization
and external-format losses remain separately tracked. No product code changed.

Transfer audit (1079): gate 6 is verified. Reviewed owner preparation and public
assertions cover rich copy/move, captured paste, fill/paste-special, structural
references and metadata, and sheet-copy identities/shared sources. Compiled
acceptance covers rejected transfers, clipboard reuse, exact history and reload.
All 16 reviewed files match the 1070 fingerprint. Historical actual-system rich
WebKit and external-text Chrome passes were inspected separately; stale clipboard
documentation is corrected without treating earlier host failures as passes.
Evidence: `workbook-transfer-audit-1079.json`. No product code changed or tests
were rerun; large structural responsiveness remains deferred.

Core editing audit (1078): gate 4 is verified. Reviewed runtime assertions and
compiled application flows cover cells/formulas/spills, formatting and borders,
validation and conditional formats, merges, sheet lifecycle, names and settings.
The localization flow explicitly checks that display-language changes and reload
leave the complete workbook document unchanged. All 21 reviewed source/test files
match the passing 1070/1071 acceptance fingerprints, and the latest runtime suite
at 1077 passes 3,928 tests. No product code changed or tests were rerun for this
audit. Evidence: `workbook-core-editing-audit-1078.json`; adapter losses and the
remaining integration gates remain separate.

Preparation audit (1077): gate 3 is verified by scoped feature and publication
boundaries, private ordered batch composition, actual-write/structural effects,
and incremental/full reconstruction evidence. New injected failures after final
candidate settlement and final write validation prove that a complete multi-sheet
structural/formula batch publishes nothing on failure and permits an exact retry
and undo/redo. Both focused cases, all 3,928 runtime tests / 820 files, runtime
builds and root checks pass. `workbook-preparation-audit-1077.json` records the
review and hashes. Generated equivalence coverage is finite; no exhaustive proof
or performance claim is implied. No product code or budgets changed.

Tables, filters and outlines audit (1076): gate 5 is verified. Reviewed source
and assertions cover calculated-column overrides and expansion, totals with
stable multi-key sorting and filtered visibility, atomic resize rejection,
nested outlines, hidden-aware formulas, selection/history and saved reload.
Compiled production scenarios also check filter controls and reachable outline
controls inside collapsed frozen panes. All 15 reviewed files exactly match the
passing 1070 repository/1071 browser acceptance fingerprints; no tests were rerun
or product code changed. Evidence: `workbook-table-filter-outline-audit-1076.json`.
Performance remains deferred; external format losses remain gate 10.

Schema and ownership audit (1075): gate 1 is verified for the current canonical
document and runtime loading APIs. TypeScript-resolved field sets match decoder
field lists for ten owner shapes, including all authored owners and saved result
fields. Source review traces complete export, descriptor-based input capture,
cross-owner validation, private result reconstruction and host formula/numeric
ownership to passing document, import, native and production evidence. The review
and source/test hashes are in `workbook-schema-ownership-audit-1075.json`.
No source changed or tests were rerun for this audit. External-format loss policy,
feature commands and scoped preparation remain their separate open gates.

Structural effect review (1074): `CellEditor` captures changes from actual writes,
collapses canceled edits against its base, and has an existing independent-map
test covering 100 batches / 2,000 edits. Published structural effects are derived
from ordered prepared validation steps only after settlement and validation.
A new intersecting-lane batch regression checks the reported transformations
against three actual cell movements, one publication, frozen lane metadata,
exact undo/redo without repeated structural effects, and no event/state change
when a later batch step rejects. The initial test incorrectly expected an empty
cell to be null; the public API returns undefined, and that assertion was fixed.
All 19 focused tests, 3,926 runtime tests / 819 files, runtime builds and root
checks pass. Evidence: `workbook-structural-effects-1074.json`. This strengthens
write/effect evidence without closing the broader preparation audit; no product
implementation changed.

Publication boundary enforcement (1073): source review confirms only the
coordinator constructs VersionStore and calls publication, while feature helpers
receive scoped inputs. The boundary checker now additionally parses all production
runtime modules and rejects value imports of the publication store outside the
coordinator, including aliases, namespaces, mixed type/value imports, re-exports,
side-effect imports, require and deferred imports. Type-only version/history
contracts remain allowed. Eleven guard tests and all repository checks pass;
the new tests run as part of `check:boundaries`. Evidence:
`workbook-publication-boundary-1073.json`, `.tmp/product1073-check.log`.
This enforces store access without claiming every preparation input/effect is
fully audited. No product runtime behavior changed.

Mixed-command reconstruction equivalence (1072): three deterministic seeds cover
120 transitions across writes, filters, manual row visibility, cross-sheet copy,
row insertion/deletion, name retargeting, sheet rename, filter removal, range move
and clearing. Each transition reconstructs from authored data without cached cell
results and compares all authored fields, calculated values/spills and filtered
rows. Committed operations also verify exact undo/redo, unchanged outcomes retain
snapshot identity, and the initial snapshot stays unchanged. All 3,925 runtime
tests / 819 files, runtime build and repository checks pass. Evidence:
`workbook-rebuild-equivalence-1072.json`. Logs:
`.tmp/product1072-focused.log`, `.tmp/product1072-runtime-test.log`, and
`.tmp/product1072-runtime-build-verified.log`, and `.tmp/product1072-check.log`.
The new cases intentionally exclude volatile
formulas and do not cover every command combination or close the broader scoped
preparation-capability gate. No production behavior changed at this checkpoint.

Full compiled-browser acceptance (1071): all 195 cases / 12 isolated groups /
3,069 assertions pass on first execution against the normal production build from
1070. All 3,521 source/config files remain unchanged since the root run, and all
19 production assets are unchanged across browser verification. Coverage includes
charts, commands, files, grid, navigation, four Pivot groups, print, shell and the
main product workflows. Evidence and asset/log hashes:
`workbook-browser-acceptance-1071.json`. This renews complete compiled-browser
acceptance without changing timing targets or claiming external-consumer or
remaining requirement/schema/preparation-boundary review is complete.

Full repository acceptance (1070): one uninterrupted `VITEST_MAX_WORKERS=1 npm test`
run passes all 36 workspace builds, repository checks, and 10,711 tests across
1,756 files / 36 workspace suites. The 3,521-file source/config fingerprint is
unchanged from start to finish. App acceptance includes 1,004 tests / 154 files;
runtime 3,922 / 818, session 1,839 / 415, native 69 / 21 and XLSX bridge 234 / 53.
Evidence: `workbook-acceptance-1070.json` and `.tmp/product1070-repository-test.log`.
No test timeout, assertion, calculation limit or budget was changed. This command
does not run compiled browsers, external XLSX consumers or deferred benchmarks.
The latest file browser group is 1068; broader browser/requirement review remains
open, so the full goal is not declared complete.

Native test cleanup (1069): removed the obsolete suite-wide formula preset setup.
Native tests now run without ambient legacy formula defaults. The existing
rejection assertion explicitly installs global packs only around the check that
native loading without host packs rejects the file, then clears them in finally.
All 69 native tests / 21 files, native build and repository checks pass. Original sources and
hashes are preserved in `workbook-native-test-cleanup-1069.json`; logs are
`.tmp/product1069-native-test.log`, `.tmp/product1069-native-build.log` and
`.tmp/product1069-check.log`.
The legacy clipboard wire bridge remains required by current browser copy/paste
and is independent of the excluded old-native-file versions.

Production file acceptance (1068): the rebuilt default app passes all seven
compiled file workflows / 117 assertions, including a new XLSX dependent-filter
fixture opened through the browser file input. Both sheets retain manual hiding,
the dependent SUBTOTAL is correct, and native autosave/reload preserves the exact
document. Existing native/XLSX download, warnings, rejected-open preservation,
named-range, hyperlink, repeated-autosave and IndexedDB recovery cases also pass.
Production build, repository checks and whitespace checks pass. Evidence and
source/log hashes: `workbook-file-acceptance-1068.json`. This renews the file group
only; the broader browser catalog and remaining gates are not marked complete.

Native visibility integrity (1067): native import/export and the worker export
entry validate and own the document synchronously, with no archive-decoding await
before reading calculation inputs. New range/table regressions verify exact v2
round trips when rows are manually hidden and independently filter-hidden,
clearing filters without losing either manual flag, correct SUBTOTAL values,
and a second exact save/reopen. Altered saved filter results and SUBTOTAL values
are rejected with `invalid-document`; the original snapshot stays unchanged.
All 69 native tests / 21 files and the native build pass. Evidence:
`.tmp/product1067-focused.log`, `.tmp/product1067-native-test.log`, and
`.tmp/product1067-native-build.log`. This is direct native integrity evidence,
not a claim that every remaining adapter or production gate is complete.

Direct XLSX parser ownership (1066): `parseRuntimeXlsxWorkbook` is a public entry
point independent of adapter construction. It previously read caller-owned
formula definitions and evaluation inputs after awaiting ZIP decoding. A pending
import reproduced a formula changing from 7 to 99 after caller mutation. The
parser now captures formula metadata, numeric methods, calculation limits and
evaluation inputs before that boundary, preserving host executor identities.
The regression verifies the original result and evaluation time/seed. All 234
bridge tests / 53 files, bridge build and repository checks pass. Evidence:
`.tmp/product1066-before.log`, `.tmp/product1066-bridge.log`, and
`.tmp/product1066-build.log`, and `.tmp/product1066-check.log`. This closes the reproduced direct-entry gap;
remaining adapter/schema and production acceptance requirements stay open.

Dependent-filter visibility recovery (1065): a cross-sheet regression exposed
the remaining single-pass gap in 1064. Restoring manual hiding changes SUBTOTAL
on another sheet, which changes that sheet's filter and reveals another row's
manual hiding. Import now repeats private reconstruction until no further rows
are restored. Progress is monotonic and bounded by the finite decoded hidden
rows; every temporary runtime is disposed and evaluation/Pivot inputs stay fixed.
The regression also clears the dependent filter after reopening to verify manual
hiding survives. All four visibility regressions and 233 bridge tests / 53 files
pass; bridge build and repository checks pass. Logs: `.tmp/product1065-before.log`,
`.tmp/product1065-focused.log`, `.tmp/product1065-bridge.log`, and
`.tmp/product1065-build.log`, and `.tmp/product1065-check.log`. Repeated import
cost is deferred explicitly.

XLSX manual row visibility (1064): reopening an active range or table filter
previously lost manual hiding for rows that passed its criteria. Import now
compares decoded hidden rows with authoritative calculated filter results,
restores manual hiding for passing rows, and recalculates the corrected authored
document privately before returning it. Three regressions cover both filter
kinds, clearing filters, visibility-sensitive SUBTOTAL results, source ownership,
and an explicit export warning for rows hidden both manually and by filters.
XLSX has only one hidden flag, so that overlapping ownership remains ambiguous.
All 232 bridge tests / 53 files, bridge build and repository checks pass. Logs:
`.tmp/product1064-before-valid.log`, `.tmp/product1064-focused.log`,
`.tmp/product1064-bridge.log`, `.tmp/product1064-build-verified.log`, and
`.tmp/product1064-check.log`. No external-consumer validation was run for this
change. The additional import cost is recorded in `workbook-deferred-performance.md`;
performance optimization and the broader remaining acceptance gates stay open.

Persistence environment capture (1063): a reproduced asynchronous-startup gap
let the serializer capture one host formula environment while the session read
later-mutated definitions after storage load. Persistence now captures formula
capabilities, numeric methods, dimensions and calculation limits before awaiting
storage, reusing them for replacement and New workbook. Two regressions verify
calculation, successful autosave, exact replacement and New after host mutation.
All 150 persistence/file-host tests / 37 files, app build and repository checks
pass. The parity-guarded persistence helper was explicitly reviewed; its exact
prior source hash and text are retained in
`workbook-persistence-options-review-1063.json`. The unchanged original
bulk-validation save/reload/undo fixture still passes. Logs:
`.tmp/product1063-before.log`, `.tmp/product1063-host.log`,
`.tmp/product1063-build.log`, `.tmp/product1063-check-verified.log`.
This closes the reproduced host-options mismatch, not the broader remaining gates.

Formula-adapter ownership fix (1062): native/XLSX adapters and deferred format
setup now capture formula metadata rather than retaining mutable host definitions.
The reproduced defect changed later calculation and rejected a native save after
host mutation. The existing opaque pack capability now supports construction,
load/import and validation, with per-runtime arithmetic capture. All 3,922 runtime
tests / 818 files, 67 native tests / 20 files, 229 bridge tests / 52 files and four
focused runtime/app tests pass. All affected builds and repository checks pass;
the rebuilt app passes six compiled file cases / 103 assertions. Evidence and
qualifications: `workbook-formula-adapter-ownership-1062.json`. No claim is made
about ownership of arbitrary state inside trusted host function closures.
Caller-dependent XLSX export and broader completion gates remain open.

Synchronous command feedback (1061): the workspace command wrapper now invokes
command callbacks inside its error boundary, so synchronous throws and promise
rejections reach the same localized alert and host report. Undo, Redo, object
duplication and ordering use that wrapper. Four English/French failure/retry
cases and the current shell suite pass (24 tests / two files); the production app
build passes. Logs: `.tmp/product1061-ui.log`, `.tmp/product1061-build.log`.
The existing bundle warning remains deferred. No semantic command behavior or
resource budgets changed; this focused run does not replace full acceptance.

Visible command failures (1060): unexpected command errors previously reached
only the mount host's console logger for ordinary toolbar operations. The workspace
now shows localized operation-failure feedback and preserves the original error
for host reporting. A throwing logger cannot create a second unhandled rejection.
English/French DOM regressions verify unchanged workbook/history and successful
Undo retry clearing the alert. All 999 app tests / 153 files, the production app
build and repository checks pass. Logs: `.tmp/product1060-app.log`,
`.tmp/product1060-build-verified.log`, `.tmp/product1060-check.log`.
This changes only app presentation/error reporting; semantic command ownership
remains in session/runtime. The bundle warning remains in the deferred performance
review. Broader migration and XLSX correctness gates are still open.

Preparation-failure coverage (1059): three new table-conversion cases inject
exceptions after real format, border and reference preparation. Each verifies
no publication, identical retained snapshot/document, a successful retry and
exact-document undo/redo. Unexpected internal errors reject the command promise,
as required by the existing coordinator contract; the initial test assumption
of a semantic rejection result was corrected. All 3,920 runtime tests / 817 files,
the runtime build and repository checks pass. Logs: `.tmp/product1059-runtime.log`,
`.tmp/product1059-build.log`, `.tmp/product1059-check.log`; focused cases:
`packages/workbook-runtime/src/__tests__/table-conversion-preparation-failures.test.ts`.
The gate matrix now points to current acceptance checkpoints rather than 892.
Broader preparation/equivalence review and caller-dependent XLSX export remain open.
No production code or performance budgets changed.

Native future-caller regression (1058): an unused named formula retains both its
converted-table and surviving-table contexts through row insertion, worksheet
rename and native byte export/import. Formulas authored only after reopening
calculate correctly; exact-document undo/redo, subsequent source edits and a
second native round trip pass. All 66 native-format tests / 19 files and the
native package build pass (`.tmp/product1058-native.log`,
`.tmp/product1058-build.log`). The regression is
`packages/msheet-format/src/__tests__/runtime-future-name-callers.test.ts`.
No production implementation changed. This verifies the native preservation path;
caller-dependent XLSX export and the broader adapter gate remain open.

Uniform-name diagnostic correction (1057): XLSX export now uses the runtime
caller-formula query to prove when a converted explicit whole-table name has
one unchanged expression across all caller worksheets. Such names no longer
receive a false loss warning. Workbook/local scope, callers on sheets created
after reopening, later source edits and original snapshot ownership are tested.
Implicit and explicit current-row names retain their warning. All 228 bridge
tests / 51 files, bridge build and repository checks pass. Evidence and exact
proof conditions: `workbook-uniform-name-export-1057.json`. Caller-dependent,
structural and mixed-transform historical-name export remains open.

Named-formula export prerequisite (1056): the runtime snapshot now exposes
`definedNameFormula(key, callerSheetId, cell)`. It returns the exact retained
formula plus its reference worksheet without evaluating values or creating
cells. It shares the calculation binding reader, resolves converted-table
history, retains live structured references, supports previously empty callers,
and keeps local-name reference scope separate from caller coordinates. The
exporter still needs a representation covering every caller region and nested
name scope; this query alone does not fix or close historical-name XLSX loss.
The full runtime suite passes 3,917 tests / 816 files; the final query and
inventory also pass 11 focused tests after retaining live structured references.
The runtime build and repository checks pass. Qualifications are recorded in the
review artifact.
The snapshot inventory adds one read capability with the prior test archived in
`workbook-name-formula-review-1056.json`; other assertions remain unchanged.

Persistence and product check (1055): all 996 app tests / 152 files pass, followed
by a fresh production build and all 194 compiled browser cases / 12 groups /
3,055 assertions, without retries. A new delayed-open regression preserves an
unsaved editor draft and history; its complete six-test file passes after the
full app run. Source review confirms validate-before-replace ownership, ordered
writes, superseded snapshot/export handling and retry without losing the active
workbook. Evidence and qualifications: `workbook-persistence-audit-1055.json`.
Gate 9 remains open for its broader migration/catalog reconciliation, and XLSX
correctness gaps remain open. No production code, resource limits or performance
budgets changed.

History audit (1054): gate 8 is verified against the current runtime, session,
host persistence and browser paths. All 3,915 runtime tests / 815 files, 1,839
session tests / 415 files and 10 focused host tests pass. Seven real-worker
browser cases (34 assertions) and six compiled Pivot integration cases (172
assertions) pass without retries. The compiled scenarios click Undo/Redo and
compare complete decoded IndexedDB documents, including reload checks. The source
review confirms opaque runtime-owned handles, stale/foreign rejection,
publication-driven timeline changes and cancellation of pending work after
successful restoration. Plain restoration reuses captured state without formula
or Pivot recomputation; the separate measured session path may atomically refresh
derived row geometry and reconnect both history branches. Evidence and source/log
hashes: `workbook-history-audit-1054.json`. No production code or budgets changed.
This is not a new full-repository or full compiled-browser acceptance claim;
remaining architecture, feature and adapter gates stay open.

Cleanup checkpoint (1053): the old workbook package is absent, with zero source
consumers, manifest references or lockfile package entries. Its 157-file archive
passes every stored hash and the archive-manifest hash; all 871 baseline
declarations remain reviewed. Fresh app and both worker inventories exclude the
legacy engine, entry point and removed preference modules. Four unused global
UI preference models and eight dedicated persistence wrappers were removed;
current ownership remains `useWorkbookGridView` and renderer state. The settings
record and current workspace shell pass all 25 focused tests. The app build,
four retirement-guard tests and root checks pass. Evidence:
`workbook-retirement-audit-1053.json`; original removed sources and the prior
preference test are retained in `workbook-ui-preference-retirement-1053.json`.
Gate 13 is closed for legacy workbook retirement. Other feature/adapter gates
and the overall goal remain open; this is not a fresh full browser acceptance run.

Latest focused fix (1052): moved named validation lists retain their original
scope through direct XLSX round trips, including source edits, retargeting,
unresolved/deleted references, name collisions and copying after reopening.
All 225 bridge tests / 50 files, the bridge build and root checks pass.
Four Open XML SDK validations pass. LibreOffice resave strips the named-reference
worksheet qualifier and remains an explicitly unverified compatibility path;
the failed external checks are retained in the adapter review. Historical
named-formula export and the broader completion gates remain open.

Latest focused fix (1051): caller-dependent cell-value, text and date conditional
format operands now survive XLSX export/reopening and later edits. Four new cases
pass; all 221 bridge tests / 49 files and the bridge build pass. Four files pass
Open XML SDK validation and retain the tested formatting through LibreOffice
save/reopen, which independently drops their stop flags. Direct bridge round
trips preserve those flags. Details and limitations are in
`workbook-adapter-schema-review-977.md`. This does not close the named-formula
issue or the overall completion gates.

## Scope update — 2026-09-30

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

### Deletion behavior disposition — increment 923

Deletion of a column may leave one shared implicit formula rule with different
meanings in its surviving table contexts. The current product intentionally
accepts that edit: per-caller historical bindings preserve each context, including
invalidation in the affected table and live validation/formatting in the other.
The old engine rejected the edit because its shared formula representation could
not express that result. Recreating that limitation is not required for product
correctness. This is an explicit behavior change, not rejection parity.

Original fixtures now pass current session checks plus real host save/reopen,
exact undo/redo, clipboard preservation and consumer behavior tests. Read-only
preparation does not save; a valid deletion publishes/saves once; subsequent
invalid validation input changes neither document, history nor stored bytes.
The last old deletion cases are retired. Evidence and original source are in
workbook-delete-table-context-disposition.json; increment 914's historical open
status is superseded here. Broader adapter and final acceptance gates remain open.

## Latest full validation — recorded in increment 1048

**Open correctness issue (1050):** XLSX export of a historical caller-dependent
named formula can lose reference meaning. Reproduction: create tables T at B2:C3
(Amount, Probe) and U at B5:C6 (Probe, Amount), define CurrentAmount as
`=[@Amount]`, use it in both Probe cells, then convert T to a range. Native saves
retain both contexts. XLSX reopening changes T's Probe from 1 to `#REF!`; U's
Probe remains -1. Editing B3 to 7 and C6 to 3 leaves the XLSX T caller broken while
U updates to 3. This is a compatibility failure, not a performance gap. The export
warning now identifies the name, describes the potential result/error change and
points to `.msheet` preservation. The warning does not fix or close the issue.
Evidence: `.tmp/product1050-name-probe.log`; the permanent historical-name warning
regression verifies the diagnostic and unchanged, live source workbook. Existing
native context tests verify exact round trips and subsequent edits.
Validation: all 217 XLSX bridge tests / 48 files, 65 native-format tests / 18 files,
the bridge TypeScript build and root checks pass. Root retirement checks still
report zero old-workbook source imports and manifest dependencies. No performance
optimization, resource-limit change or benchmark relaxation was made.

The root command `VITEST_MAX_WORKERS=1 npm test` completed successfully: 36
workspace builds, root checks, 10,662 tests / 1,738 files / 36 workspace suites.
Fresh compiled-browser release acceptance also passed all 194 tests / 12 groups /
3,055 assertions without retries. Evidence: `workbook-acceptance-1048.json` and
`workbook-browser-acceptance-1047.json`.

This run explicitly limited Vitest concurrency; assertions, timeouts and budgets
were unchanged. The 1046 XLSX diagnostic correction landed after the root build
but before its bridge tests; the bridge build and root checks were rerun. The
subsequent 1048 chart-conversion label correction is covered separately and is
not included in these aggregate counts. The prior 996 checkpoint remains in
`workbook-validation-996.json`. Contextual XLSX rule fidelity and the final
architecture/product requirement audit remain open. Performance optimization
stays deferred.

## Historical verification checkpoints — increments 678–961

**Historical compiled browser checkpoint — increment 961:** all 194 release tests /
12 groups / 3,055 assertions pass without retries against the current app build,
including the increment 960 source-first repair. All 1,834 session tests / 407
files, app/session builds and root checks pass. The digest of 3,626 source/config/
test files is unchanged throughout verification. Evidence:
workbook-browser-acceptance-961.json. The queue overlap test preserves the explicit
stale rejection of successors captured before an external source publication;
fresh retry succeeds with exact intermediate history. Immediate cancellation
priority, legacy retirement and final architecture/adapter acceptance remain open.
Latest full workspace checkpoint remains 892. Performance is deferred.

**Previous compiled browser checkpoint — increment 918:** all 194 release tests /
12 groups / 3,055 assertions pass with no retries against the increment 917 app
build. The new protected-lane test exercises both deletion directions through
the actual context menu, rich cell movement, exact undo/redo and saved reload.
Root checks pass; 3,593 source/config/test files retain the same digest before
and after the run. Evidence: workbook-browser-acceptance-918.json and
.tmp/release918-browser.log. This refreshes browser evidence through the recent
product fixes; the last full workspace suite remains checkpoint 892. Final
cleanup and adapter/architecture review remain open. Performance optimization stays deferred.

**Historical broad checkpoint — increment 892:** full npm test passes all builds/root
checks and 11,644 tests / 1,710 files / 37 workspaces, including 976 app tests.
All 193 compiled-browser cases / 12 groups / 3,005 assertions pass sequentially
after the workspace suite, without retries. Evidence: .tmp/full-workspace-892.log,
.tmp/release892-browser.log and workbook-acceptance-892.json. The digest of 3,576
source/config/test files is unchanged throughout verification. Total gzipped
JavaScript still exceeds its unchanged budget by 1,362 bytes; the gap remains
recorded in workbook-deferred-performance.md. Six legacy session facets and
21 session files importing the old workbook remain. This checkpoint covers
migrations and legacy text-paste/history/API cleanup through 891, including the
complete old insert-copy suite/harness and cut rejection-suite retirement.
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

This matrix retains historical evidence and open correctness obligations. The
latest full-repository and app acceptance is checkpoint 1070; complete
compiled-browser acceptance is renewed at 1071. Later
focused results appear at the top of this document. Counts in individual rows are historical unless their
checkpoint is explicitly current. Timing, throughput, bundle size and unproven memory-performance
gaps are tracked in [Deferred performance review](workbook-deferred-performance.md)
and are not completion gates for the current correctness/cleanup phase. Tested
resource bounds, ownership, cancellation and save integrity remain required.

| Gate | Reviewed implementation and evidence | Status / remaining evidence |
| --- | --- | --- |
| 1. Complete authored schema, semantic runtime, validation, import ownership, numeric and formula-extension ownership | `packages/workbook-runtime/src/model/workbook.ts`, the document decoders, `prepare-workbook-document.ts`, and `formula-environment.ts`; `document-*`, `workbook-document-export`, and calculation tests. The public loader reconstructs and checks the corresponding semantic results. | Verified for the current canonical document and loading APIs. `workbook-schema-ownership-audit-1075.json` records exact decoder/type field coverage, private semantic reconstruction, malformed-input and ownership evidence, numeric/formula environment capture, and full repository/production acceptance. Host service closures remain trusted. External format-supported mappings and losses remain gate 10; command-feature and preparation gates remain independent. |
| 2. Stable versions, atomic commits, stale/foreign/reused plan rejection, observer isolation and reentrant queue | `internal/version-store.ts` owns preparation/publication/history; `internal/command-coordinator.ts` queues publication and owns background settlement. `version-store.test.ts` explicitly tests owned inputs, getters/cycles, stable reads, forged/foreign/consumed/stale preparations, observer failures and reentrancy. `command-coordinator.test.ts` and `background-command-coordinator.test.ts` test queued commands, stale output, cancellation, and fresh preparation after intervening edits. | Verified for the current runtime API. Background re-preparation never installs the previous candidate; it must prepare and publish against the current exact base. Rerun these tests after the remaining consumer changes. |
| 3. Scoped capabilities, composition, exact effects and incremental/full equivalence | Package boundary checker, narrow feature inputs, `prepare-command.ts`, `structural-commit-effects.test.ts`, calculation and mutation/structural tests. | Verified by `workbook-preparation-audit-1077.json`: guarded publication authority, scoped feature inputs, ordered private batch composition with shared budgets, actual write/structural effects, seeded forced-full and authored-only reconstruction comparisons, independent Pivot lifecycle models, and injected failures at feature preparation, final settlement and final validation. All 3,928 runtime tests, runtime builds and root checks pass. Equivalence testing is finite, not an exhaustive proof. |
| 4. Cells, formulas, spills, formatting, validation, conditional formats, merges, sheets, names, settings | Public `commands.ts`, `create-workbook-snapshot.ts`, and feature-specific runtime suites. Current-workbook name capture now passes rename/move, native reload, history and XLSX tests. | Verified by `workbook-core-editing-audit-1078.json`: reviewed semantic assertions, failure/history behavior and final compiled production editing flows. All 21 reviewed files match the passed acceptance fingerprints. Locale, function language and display language separation is explicitly asserted; external format fidelity remains gate 10. |
| 5. Tables, calculated columns, totals, sorting, filters, outlines | Public table/filter/outline commands, their preparation modules, and runtime table/filter/outline suites; replacement session read models and UI tests. | Verified by `workbook-table-filter-outline-audit-1076.json`: reviewed runtime/session assertions and preparation ownership, plus passing compiled production table/filter/outline flows, exact history and reload. Reviewed files match the 1070/1071 acceptance fingerprints. Responsiveness and retained-memory measurements remain deferred; external format losses remain gate 10. |
| 6. Copy/cut/paste/fill/structural transfers and all reference/annotation/object owners | `prepare-range-copy.ts`, `prepare-range-move.ts`, `prepare-range-paste-special.ts`, cell-shift plans, sheet-copy features; public transfer tests and session/UI/WebView suites. | Verified by `workbook-transfer-audit-1079.json`: explicit owner preparation, semantic transfer/history assertions, compiled rich transfer/rejection/reload flows and separate actual-system clipboard evidence. All 16 reviewed files match full acceptance. Per-sheet bounds/overflow and copied/shared identities are covered. Multi-second large structural preparation remains a deferred responsiveness gap. |
| 7. Charts, Pivots, slicers/timelines, async computation and refresh | Runtime visual/Pivot commands and readers; `async-pivot-runtime.test.ts`, `pivot-calculation-task.test.ts`, slicer suites, and the real-worker WebView suite. Explicit refresh now re-prepares by report identity and reuses only matching validated computation inputs. | Verified by `workbook-visual-async-audit-1080.json`: runtime/session async assertions, current re-preparation preconditions, compiled chart/Pivot/slicer/timeline lifecycle scenarios and a fresh seven-case real-worker browser pass (34 assertions). Refresh, definition edits and slicer selections may overlap foreground edits; other foreground operations remain serialized. Performance optimization and external-format fidelity remain separate. |
| 8. Exact history, stale-history rejection and async history integration | `workbook-history-audit-1054.json`: source review of version-store/coordinator/runtime and session timeline/owner; full runtime/session suites, host persistence/timeline tests, real-worker and compiled Pivot history scenarios. | Verified. Runtime restoration installs captured states only for valid current handles without formula/Pivot recomputation. Timeline ordering, stale/foreign rejection, bounded retention, failure recovery, clear/dispose, selection checkpoints and async cancellation are covered. The distinct measured session path refreshes derived row geometry atomically and composes both history branches. Browser Undo/Redo and reload compare complete saved documents. |
| 9. Session/renderer/app migration and persistence failure handling | Replacement `workbook-session.ts`, renderer/interaction adapters, `WorkbookWorkspace.tsx`, `mount-workbook-workspace.tsx`, and browser persistence; DOM and default compiled release tests. | Verified by `workbook-app-migration-audit-1081.json`: default replacement mounting, session/interaction command ownership, renderer frame/placement ownership, guarded file replacement, ordered persistence and failure/retry/disposal behavior. Full repository acceptance and all 195 compiled production cases pass, with fresh worker lifecycle coverage at1080. The previous long scenario inventory is consolidated in the 1071 browser acceptance and gates4-7 audits. External adapter fidelity remains separate. |
| 10. Native and XLSX adapters with full supported behavior | Runtime native/XLSX adapters, complete legacy decoded-output comparisons, field-level source review and default compiled file flows. | Verified by `workbook-adapter-acceptance-1089.json` and `workbook-adapter-field-inventory-1082.json`: all reviewed supported mappings, exact native-v2 preservation, typed rejection/ownership, explicit XLSX loss policies, 77 native tests, 243 bridge tests and rebuilt production file acceptance (7 cases / 117 assertions). Historical native migration is out of scope. Arbitrary XLSX/external-resave losslessness is not claimed; previously observed LibreOffice metadata losses remain documented. Final full repository/browser renewal remains gate 12. |
| 11. Ported semantic tests, construction/command parity, differential/metamorphic/seeded coverage and injected failures | Baseline assertion mappings, current construction/capture tests, captured formula oracles, mixed-command reconstruction, independent Pivot models and preparation fault-injection suites. | Verified by `workbook-test-coverage-audit-1090.json`: 871/871 current mapped declarations, explicit architectural dispositions, current helper/file fingerprints, targeted differential/metamorphic cases and real feature/final-boundary failure tests. The coverage is finite; final all-suite and compiled production renewal remains gate 12. |
| 12. Full builds, boundaries, tests, UI checks and scale; no legacy kernel behind facade | Current root acceptance command, source/build fingerprints, production app/worker inventories, compiled release groups and retained correctness-checked scale evidence. | Verified by `workbook-acceptance-1091.json` and `workbook-browser-acceptance-1091.json`: all 36 builds, repository checks and 10,736 tests / 1,770 files / 36 suites; all 12 compiled browser groups with 195 tests / 3,069 assertions. Source/build fingerprints and app/worker retirement inventories verified. One browser-only asynchronous input-readiness fix separates the retained failed browser attempt from the complete successful rerun; product and package-test sources stayed unchanged. Retained correctness-checked scale evidence remains in `workbook-deferred-performance.md`; timing targets were not relaxed and optimization remains deferred by the user. |
| 13. Retire the old implementation after parity | `workbook-retirement-audit-1053.json`, hash-verified 157-file source archive, all 871 reviewed baseline declarations, retirement guard and fresh app/worker inventories. | Verified: old package absent, zero source consumers/manifest references/lockfile entries, replacement production entry and isolated workers. Four remaining disconnected UI preference models and eight wrappers are removed, with original sources archived and 25 current settings/workspace-shell tests passing. The guard rejects a restored old package even without consumers. Other product and adapter gates remain independent; old-native migration is out of scope. |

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

### Manual Pivot duplicate history disposition — increment 932

The original session duplicate case copied a retained manual-source value20 after
the source had changed to25, but expected redo to display25. The current session
must restore the exact duplicated document/value20 through redo; explicit refresh
then picks up25. This is an intentional correction of implicit refresh during
history restoration, not identical legacy assertion parity. The full original
case and disposition are archived in workbook-pivot-placement-retirement.json;
workbook-pivot-placement-retirement.test.ts verifies retained duplication, exact
undo/redo, shared-source ownership and the subsequent explicit refresh. Broader
product/architecture/adapter acceptance remains open.

### Explicit Pivot refresh history disposition — increment 934

Explicit Refresh and Refresh All each add one current session history entry.
The original legacy cases expected no history entry. Retain the current exact
history contract: undo restores the previous retained report and redo restores
the refreshed report. This is a documented behavior difference, not identical
legacy assertion parity. The original cases and mapping are archived in
workbook-pivot-refresh-delete-retirement.json; the replacement test also verifies
manual/automatic policy, revisions, deletion of the last source and exact owner
restoration. Broader acceptance remains open.

### Open session dispatch gap and automatic cancellation — increment 936

A controlled reproduction found that a field edit submitted while a foreground
source edit waits for automatic Pivot computation remains queued behind that edit.
WorkbookCommandOwner.executeBackground releases its own completion ordering, but
first waits for the prior foreground promise. The second executor never starts.
The original field-priority legacy case remains live; it is not retired or claimed
covered. Reproduction source and required follow-up are in
workbook-pivot-session-ordering-gap.json. Resolve dispatch ordering while retaining
foreground ordering, revision checks, automatic-source replanning and exact history.

Automatic-source cancellation is separately verified and migrated. Current source
write and automatic refresh form one atomic transaction: cancel leaves both the
source input and retained report unchanged. Legacy source writes published before
independent refresh. The exact original case and this intentional disposition are
in workbook-pivot-automatic-cancel-retirement.json. Late output cannot publish or
create history. Broader concurrency and acceptance remain open.

### Session field-dispatch repair — increment 937

The dispatch portion of increment936's gap is repaired: report-scoped field edits
can start after a foreground command starts without waiting for its calculation.
Ordinary foreground edits remain completion-ordered. Explicit Refresh retains its
previous ordering behind source edits; undo/redo/clear remain barriers for later
concurrent submissions. Tests cover a queued foreground edit ahead of the field
command and recovery after rejection.

When the field computation wins, its publication cancels/replans obsolete source
work and both commands commit as separate exact history entries. If the source
computation wins first, retained-owner validation still rejects the stale field
result; a fresh descriptor succeeds. This does not yet reproduce the original
legacy priority case's unconditional field-command success, so that original case
remains live and the broader priority behavior stays open. Runtime stale guards
were not relaxed. The original reproduction archive remains unchanged.

### Pivot rename interleaving disposition — increment 939

An intervening report rename does not invalidate a held field edit when definition,
retained source/results and locale still satisfy runtime preconditions. Preserve
both the rename and field edit with separate exact history, instead of reproducing
the legacy blanket staleComputation rejection. The original source/digest and this
behavior difference are archived in workbook-pivot-field-cancel-retirement.json.
The replacement also changes the report definition during computation and proves
stale rejection preserves that intervening document/history. Cancellation remains
nonpublishing and late output cannot revive the edit. No stale guards were relaxed.

### Rapid Pivot edits — increment 940

Field edits, measure patches and presentation patches now run through a per-report
semantic queue. Each command captures owned data and validates its submission
revision. Successors rebase only across their lane's own completed publications;
any intervening workbook publication retains stale rejection. Runtime source and
retained-owner guards remain unchanged. Separate reports retain concurrency.
Undo, redo, clear history, cancellation and disposal invalidate queued successors.

The original rapid field and five-command presentation cases are archived in
workbook-pivot-queued-edits-retirement.json and replaced with current-session
coverage of cumulative definitions, one history entry per edit, exact full-sequence
undo/redo, cancellation, undo while pending and intervening rename rejection for
the successor. This does not close the separate source-first priority gap.

### Label filter normalization — increment 945

Current session label-filter commands trim surrounding whitespace before storing
the authored value, matching the original product behavior. Whitespace-only input
still rejects. The original spaced ` n ` beginsWith scenario exposed the missing
normalization; replacement coverage verifies North/Northeast output, total40,
subsequent Sales descending order, unchanged repeated input and exact history.
The original source and failure disposition are archived in
workbook-pivot-label-filter-retirement.json. No formula, workbook-storage or
performance behavior is changed.

### Rank-filter authoring bounds — increment 947

Session Top/Bottom N authoring again enforces the existing1–1000 integer range.
The original1001 rejection exposed the missing upper bound in the current command
path. Tests now check1000 accepted,1001 rejected, zero/fraction rejection, unchanged
02 normalization and exact document/history on failure. This is command validation,
not an optimization or a change to persisted rank calculation semantics.
Original evidence and mapping: workbook-pivot-rank-filter-retirement.json.

### Atomic measure number-format validation — increment 949

Session measure settings trim number-format input and reject normalized patterns
longer than255 before any caption/format publication. Blank/null removes an explicit
format; undefined retains the existing override under partial-patch semantics.
The original256-character regression exposed the missing validation. Current
coverage verifies exact unchanged workbook/history on combined caption+invalid
format, valid currency formatting and exact undo/redo. The panel shows the existing
localized invalid-number-format message, covered through the workspace DOM test.
Original source and mapping: workbook-pivot-measure-settings-retirement.json.

### Increment 960 — Source-first Pivot definition repair

A pending definition edit now survives an automatic value refresh that publishes
first, provided the source configuration/schema and authored definition remain
unchanged. Fresh preparation uses the new capture; exact history and save/reload
are verified. Schema-name/type changes and existing manual-refresh conflicts still
reject stale commands. Evidence: workbook-pivot-source-first-repair.json; 3,893
runtime, 1,833 session and 32 focused UI tests pass, with builds and root checks.
This supersedes increment 937's source-first retry requirement, not its remaining
immediate-cancellation priority obligation. The legacy priority case remains live.
Final cleanup, broader acceptance and queued-successor analysis remain open.

### Increment 967 — Atomic refresh scheduling disposition

The final legacy PivotTable session case is retired with an explicit scheduling
change, superseding the open immediate-cancellation notes in increments 937–966.
Legacy source input was already published before automatic refresh; field dispatch
synchronously canceled that separate worker. Current source writes and their
automatic results publish atomically. A field command may finish before or after
the source command, but both must survive, every published capture/result must
match its source and definition, and old output must not overwrite the edit.
Those invariants now pass in both completion orders, without retry, with exactly
two publications and exact history. Canceling both suspended commands leaves no
publication/history and ignores both late results. Synchronous worker-cancellation
timing is not retained as a contract; potential early-preemption efficiency is
recorded for deferred performance review. This is not identical timing parity.
Evidence: workbook-pivot-priority-retirement.json. All 1,833 session tests / 411
files, build and root checks pass. Legacy slicer/timeline suites still require the
old session/facets; their retirement and final architecture/adapter acceptance
remain open.

### Increment 974 — Legacy session composition and facets removed

All former SpreadsheetSession construction suites are now mapped to current
WorkbookSession coverage and retired (through increment 972). Increments 973–974
remove the unused composition, selection/sheet/sheet-object/PivotTable facets,
legacy history/queue/kernel, and closed Pivot source/drill-through/validation
implementation group. Remaining renderer/UI command and read-model type bodies
are preserved in explicit compatibility modules. Original sources, digests,
consumer review and validation are recorded in the retirement ledger and
workbook-legacy-session-root-removal.json, workbook-sheet-object-facet-removal.json
and workbook-pivot-facet-removal.json. This establishes removal of those concrete
implementations, not completion of every legacy helper, adapter comparison or
architecture/acceptance gate. Performance optimization remains deferred.


Increment 977 begins top-level source/schema reconciliation in
workbook-adapter-schema-review-977.md and adds two native-v2 byte-level cases for
shared manual Pivot reports with equal or distinct retained source captures.
Exact document/byte round-trips, retained volatile values and refresh undo/redo
pass. All 93 native and 127 XLSX bridge tests, native type build and root checks
pass. Nested field/loss-policy reconciliation and renewed final acceptance remain
open; no native-v0/v1 acceptance obligation or performance gate was added.

Increment 978 fixes XLSX export of a valid unresolved multi-area hyperlink. It
now matches single-range behavior: omit the unavailable target with a warning,
preserve the cell/annotations and leave the live document untouched. The
parameterized regression fails on the original multi-area path and passes after
the fix. All 129 bridge tests, bridge type build and root checks pass; details and
logs are in workbook-adapter-schema-review-977.md. Broader gate 10 remains open.

Increment 979 fixes XLSX literal/formula ownership: explicit text source metadata
now wins over formula-looking input, and runtime source-less literals bypass the
legacy codec's input inference. Real formulas retain their existing encoding.
Three regressions cover actual XLSX records, reload and input ownership. All 132
bridge tests, the final focused regressions, bridge/app builds and root checks
pass. Source findings and test-fixture corrections are recorded in
workbook-adapter-schema-review-977.md. Nested schema and final acceptance remain
open; performance optimization remains deferred.

Increment 980 adds direct current-runtime XLSX byte-round-trip coverage for
populated cell formats, external hyperlink metadata, notes, threaded comments
with replies/mentions/identity metadata, and annotation-only blank cells. Clip
wrapping has an exact warning assertion. All 134 bridge tests, bridge type build
and root checks pass. The per-field reconciliation in
workbook-adapter-schema-review-977.md explicitly leaves automatic-format
provenance, temporal/source normalization and spill/rule review open. No product
code, performance limit or acceptance scope changed.

Increment 981 adds direct runtime-to-XLSX spill lifecycle coverage: exact dynamic
array reference/caches, annotated-child reload and shrink, blocked-array recovery,
and exact undo/redo document restoration. Both new cases and all 136 bridge tests,
the bridge type build and root checks pass. Details and remaining schema gaps are
in workbook-adapter-schema-review-977.md. Broader acceptance remains open.

Increment 982 verifies direct runtime date/time/datetime/percentage export and
reload, including two consecutive XLSX round-trips with stable numeric values,
source classification and explicit number formats. All 140 bridge tests, bridge
build and root checks pass. workbook-adapter-schema-review-977.md distinguishes
normalized input from exact native preservation and clarifies that ordinary 1904
date/time and percent-token/provenance review remain open; prior generic
'date-system' coverage wording is not exhaustive acceptance evidence.

Increment 983 fixes percentage source classification during XLSX import by using
the existing format compiler and active-section selector. Seven previously
failing cases now pass within ten quoted/escaped/section-aware regressions. All
150 bridge tests, bridge/app builds and root checks pass. The source/schema review
records the fix and remaining 1904/provenance gaps; repeated parsing cost is
explicitly unmeasured in workbook-deferred-performance.md. No performance budget
changed and the overall acceptance gates remain open.

Increment 984 fixes 1904 XLSX time-only import: calendar-date offsets no longer
alter time fractions or their dependent calculations. Paired 1900/1904 OOXML
fixtures verify dates, datetimes, times, durations, ordinary fractions, DATE and
dependent arithmetic through import/export/reload. All 152 bridge tests,
bridge/app builds and root checks pass. Source references, the pre-fix failure
and remaining broader scope are in workbook-adapter-schema-review-977.md.

Increment 985 reports an existing XLSX worksheet loss: independent manual hiding
inside collapsed outline groups is combined with collapsed visibility and cannot
be reconstructed by the supported mapping. Export now warns, with four row/column
and expanded/collapsed regressions checking actual bytes and reload disposition.
All 156 bridge tests, bridge build and root checks pass. This does not claim
lossless XLSX owner preservation; details remain explicit in the adapter review.


Increment 986 refreshes full-workspace and default compiled-browser acceptance
through the adapter repairs in 978–985. The sequential root npm test command exits
zero after all 37 builds, root checks and 11,727 tests / 1,779 files; the app portion
passes all 994 tests / 151 files. All 12 compiled release groups pass 194 tests /
3,055 assertions without retries. Source fingerprints before build, after workspace
validation and after browser completion match. No product source changed during
the checkpoint. workbook-acceptance-986.json records commands, counts, per-package
results, source digest and log hashes.

The read-only compatibility inventory in workbook-compatibility-inventory-986.json
finds 81 declarations in three compatibility modules, seven external consumer roots
and a 24-declaration dependency closure, leaving 57 cleanup candidates. Public
exports and consumer intent require review before deletion. This is a concrete
next cleanup set, not proof that the remaining types or renderer consumers are
required final architecture. Nested adapter and final architecture/product-catalog
review remain open. Performance optimization stays deferred with unchanged limits.

Increment 987 removes the 57 unused legacy compatibility declarations identified
in 986, their public barrel exports, and the empty legacy validation read-model
module (732 lines net). The 24 remaining declaration bodies are unchanged. Session,
renderer and production app builds and root checks pass; emitted-JavaScript
comparison proves this edit changes only erased types. The 986 full-test/browser
checkpoint remains the latest runtime acceptance evidence. Source archives and
validation are recorded in workbook-compatibility-type-removal-987.json and the
legacy session retirement ledger. Remaining consumer, adapter and architecture
review stays open.

Increment 988 removes the unused legacy sheet-object placement command wrapper
and re-exports, migrating its collision/boundary fixtures to the current anchor
API and asserting current slicer insertion dimensions. All nine retained placement
functions are unchanged. All 397 renderer tests, renderer/app builds and root
checks pass; source archives/dispositions are in
workbook-placement-wrapper-removal-988.json. Remaining overlay consumers and
broader adapter/architecture acceptance stay open; performance remains deferred.

Increment 989 retires the unused old Pivot overlay renderer, its public exports
and the final 16 Pivot compatibility declarations. Three replacement geometry
cases preserve original viewport/member/pane-edge obligations with explicit current
presentation dispositions. Net removal is 1,100 lines. All 397 renderer tests,
focused current session cell-role tests, renderer/session/app builds and root
checks pass. Archive/mapping: workbook-pivot-overlay-removal-989.json. Remaining
sheet-object compatibility, nested adapter and final architecture review remain
open; this is not a full-goal completion claim.

Cleanup 990 removes the last legacy slicer read-model compatibility module and its
unused renderer metadata path. The replacement test exercises current public
session/renderer APIs while preserving original placement and selection checks;
all 397 renderer tests pass. See the retirement ledger and
`workbook-slicer-metadata-removal-990.json` for the original sources and disposition.
Full acceptance remains checkpoint 986; remaining product/adapter/architecture
review is still open. Performance budgets are unchanged and optimization deferred.

Cleanup 991 retires the unused generic sheet-object overlay builder/types. Current
chart renderer coverage preserves the original chart geometry/data fixture; the
anchor helper is relocated without behavior changes. Renderer tests (397), focused
chart DOM tests (24), builds and root checks pass. See the retirement ledger and
`workbook-sheet-object-overlay-removal-991.json` for source preservation and API
retirement dispositions. This is not a new full workspace/browser acceptance run
or a completion claim; performance optimization remains deferred.

Cleanup 992 removes the shared chart content's unreachable duplicate pivot-field
controls and no-op command callback. Original supplied-model language, rendering,
command and disabled-state obligations now run against the live chart overlay;
55 focused DOM tests pass, including real workspace PivotChart integration. See
`workbook-chart-content-controls-removal-992.json` and the retirement ledger.
This remains a focused checkpoint, not a full-goal completion claim.

Adapter review 993 adds explicit XLSX preference-loss reporting for customized
workbook settings, backed by nine direct real-byte tests and the existing temporal
fixture. All 165 bridge tests, 11 file-flow DOM tests, bridge/app builds and root
checks pass. See the adapter schema review for the exact loss policy and remaining
formula/locale scope. This does not close the full adapter or product gate.

Adapter review 994 fixes explicit workbook-qualified defined names becoming
#NAME? after XLSX import. Collision-free auxiliary global names preserve binding
against local shadowing across cells, name expressions, validation/conditional
formatting and table formulas, with a representation warning. Three real-byte
regressions verify live recalculation after import; all 168 bridge tests, builds
and root checks pass. Broader formula/adapter and final acceptance review remain
open; this is not a new full workspace/browser checkpoint.

Adapter review 995 prevents synthetic global and hyperlink names from binding
previously unresolved references. Both reproduced value/error changes now retain
the original errors through real XLSX bytes. All 171 bridge tests, bridge/app
builds and root checks pass. Literal spelling reservation is conservative;
arbitrarily computed dynamic references remain outside this evidence. Broader
adapter review and fresh final acceptance remain open.

Cleanup 997 removes 27 obsolete session reexports from the old workbook and derives
the live formatting/settings contract from current WorkbookDocument. The unused
validation-message helper is removed; current source-error handling remains.
Session public entry points no longer reexport old workbook types, but clipboard.ts
still imports live old-workbook utilities and the package dependency remains.
Builds/root checks pass; type-only entry-point changes emit identical JavaScript.
See workbook-session-type-exports-removal-997.json and the retirement ledger.

Cleanup 998 corrects the preliminary clipboard assessment above: its old utilities
have no current consumers. The obsolete clipboard module and unused payload
exports are removed; paste-special exports point directly to their current owner.
Session no longer has a production dependency on the old workbook. The seeded
chart test retains a development dependency pending its own retirement review.
Historical clipboard MIME support remains in the format-owned codecs.

Cleanup 998 validation passes: 1,837 session tests / 414 files, nine focused app
clipboard tests / three files, session/app builds and root checks. Final product
and adapter review remain open; full workspace/browser evidence remains 996.

Correctness/cleanup 999 migrates all twelve seeded Scatter cases to the current
session and point-render APIs. Their unchanged expected results exposed nine
failures: lost labels under role visibility changes and lost trailing gaps for
short roles. The workbook now retains categories independently of explicit
Scatter roles. A direct runtime regression covers fully hidden roles, unfiltered
projection and undo/redo. All 3,894 runtime tests / 807 files, 1,837 session tests /
414 files, runtime/session/app builds and root checks pass. Session's final old
workbook test dependency is removed. This focused evidence does not close the
broader product, adapter or legacy-retirement gates.

Cleanup 1000 removes unused old-workbook development dependencies from app and
interaction manifests and their lockfile entries. All remaining occurrences in
those packages are negative dependency guards. The current direct-import census
records 36 test/fixture files elsewhere (2 runtime, 15 XLSX bridge, 19 native
format); it does not prove transitive closure. Native v0/v1 migration is still
reachable and is an explicit next retirement target under the scope exclusion.
See workbook-remaining-consumers-1000.json and the retirement ledger.

Cleanup 1000 validation: 96 interaction tests / 15 files and 994 app tests / 151
files pass, as do interaction/app builds and root checks. No runtime code or
performance thresholds changed in this cleanup.

Cleanup 1001 enforces the native-version scope decision in the current product:
v0/v1 files now reject as unsupported without changing the active workbook. Eight
migration implementations, twelve migration-only test files and the app migration
notice are retired. Current v2 validation, retained-state round trips and numeric
semantics remain covered. All 58 native tests / 17 files, 17 focused app file-flow
tests / 5 files, builds and root checks pass. Ten archived evidence mappings now
explicitly record the excluded historical behavior; retained current domain and
print evidence remains. The old root native codec/test closure and other legacy
consumers still require retirement. This is not full-goal completion.

Cleanup 1002 preserves the two seeded structural chart-reference scenarios and
both same/cross-sheet moved-reference scenarios on current runtime commands and
native v2 bytes. All original reference/ownership and complete-document
assertions remain, with additional live chart-data reload equality and disposal.
All 58 native tests / 17 files, native build and root checks pass. Two more tests
no longer execute the old engine; delete-shift/cut-insert and remaining codec
fixtures still need review before deleting the old codec.

Cleanup 1003 ports all four native delete-shift cases onto the current runtime:
rich up/left bundles and detached table-chart/dropped-merge cases now round-trip
complete v2 documents and reloaded chart data. Original fixtures and assertions
are preserved, with owned-source and disposal checks added. All 58 native tests /
17 files, native build and root checks pass. Cut-insertion and general legacy
native codec fixtures remain before codec retirement; no production code changed.

Cleanup 1004 migrates both native cut-insertion directions to current range.move
and native v2 bytes. Original moved/shifted references and owners remain asserted,
as do all four semantic warning coordinates. Exact undo/redo, complete imported
document and live chart-data equality are added. All 58 native tests / 17 files,
native build and root checks pass. The old native codec now has only its general
feature/validation suites and fixture helper left to review before retirement.

Cleanup 1005 completes historical native codec retirement: current feature,
rich-workbook, byte/ownership and malformed-metadata cases use native v2; old
serializer/adapter/document types and package dependency are removed. Package root
exposes the current adapter. Excluded legacy defaults/golden import/type contract
are explicitly disposed in the retirement ledger. All 61 native tests, 16 focused
app tests, builds/root checks and the Bun.WebView save/retry/reload/XLSX file flow
pass. Native has no old-engine imports. Two runtime oracle files and fifteen XLSX
test/fixture consumers remain, alongside broader final acceptance work.

Cleanup 1006 removes runtime's last old-engine dependency. Original formula/spill
and wildcard oracle outputs are captured as fixed references with every original
input retained. All 3,894 runtime tests / 807 files, runtime build and root checks
pass. Fifteen XLSX test/fixture consumers remain before old-engine retirement;
broader product audit and fresh full acceptance are still open. Performance work
remains deferred, with existing budgets unchanged.

Cleanup 1007 preserves the three existing runtime XLSX import scenarios as fixed
independent byte fixtures, retiring two more old-engine consumers. Stale-cache
recalculation, Pivot ownership and table override/total loss assertions remain.
All 171 bridge tests / 31 files, package build and root checks pass. Thirteen
XLSX test/fixture consumers and broader final audit remain open.

Cleanup 1008 retires the live old-engine chart-loss oracle while retaining all
five independent XLSX reference exports, exact warnings, complete document
comparisons and ownership assertions. All 171 bridge tests / 31 files, package
build and root checks pass. Twelve direct XLSX old-engine consumers remain;
full product audit and fresh broad acceptance remain outstanding.

Cleanup 1009 migrates both seeded XLSX structural chart scenarios to current
runtime insert/rename/reorder/export. All original format/reference assertions
remain, with explicit shifted-coordinate and loaded X/Y/size assertions added.
All 171 bridge tests, final focused cases, bridge build and root checks pass.
Eleven direct XLSX old-engine consumers remain; broader final audit is open.

Cleanup 1010 migrates cross-sheet XLSX range-move coverage to current commands,
preserving all original moved-reference and warning assertions and adding strict
reload, calculated values, chart values and source ownership checks. All 171
bridge tests, package build and root checks pass. Ten direct XLSX old-engine
consumers remain; broader final product audit and acceptance are outstanding.

Cleanup/correctness 1011 migrates both XLSX cell-deletion cases and fixes their
exposed stale Pivot refresh location on export. Same-shape, same-field relocated
sources use current coordinates while retaining manual cache values; two new
same-/cross-sheet regressions distinguish 99 current input from 10 retained total.
All 173 bridge tests / 32 files, bridge build and root checks pass. Nine old-engine
XLSX consumers and broader product/adapter audit remain; full acceptance is open.

Cleanup 1012 migrates both XLSX cut-insertion directions to current commands,
retaining original moved/shifted owner and Bubble loss assertions, plus the
existing warning for retained CF formula bindings. Four semantic
validation warnings, full undo/redo, current strict reload and calculated outputs
are checked. All 173 bridge tests / 32 files, bridge build and root checks pass.
Eight direct old-engine XLSX consumers and broader final audit remain open.

Cleanup 1013 moves the adapter smoke test and public type contracts to the current
runtime document, retaining internal codec/bridge shape checks without old-engine
type imports. Literal round trip, strict reload and source/byte ownership pass.
All 174 bridge tests / 32 files, bridge build and root checks pass. Six direct
XLSX old-engine consumers and broader final acceptance work remain open.

Cleanup 1014 migrates the four public XLSX workbook tests to current commands and
strict runtime reload, preserving full independent captured document comparisons,
formatting/annotations/font ordering and both byte/expanded-range rejection limits.
All 174 bridge tests / 32 files, bridge build and root checks pass. Five direct
XLSX old-engine consumers remain, alongside the broader final audit and acceptance.

Cleanup 1015 migrates the nine-case chart compatibility matrix to current runtime
commands. AST comparison proves every original matrix expectation is unchanged;
current strict reload and source ownership checks are added. All 174 bridge tests,
bridge build and root checks pass. Four direct XLSX old-engine consumers remain;
broader final audit and fresh acceptance remain outstanding.

Cleanup 1016 captures all 59 shared adapter-oracle invocations at 56 call sites,
then removes that helper's live old-engine dependency. Complete input matching,
independent output documents, warnings/diagnostics and ownership checks remain.
All 174 bridge tests / 32 files, bridge build and root checks pass. Three direct
XLSX old-engine consumers and broader final audit/acceptance remain outstanding.

Cleanup 1017 removes old-engine use from all 20 SpreadsheetML Pivot tests,
preserving cache/definition and semantic-series/date-grouping expectations and
independent captured comparisons. All 174 bridge tests, bridge build and root
checks pass. Two direct XLSX old-engine consumers remain; broader final audit and
fresh full acceptance are still outstanding.

Cleanup 1018 migrates external note/thread fixtures to current commands. All 176
bridge tests / 33 files, build and root checks pass. Microsoft Open XML SDK
validation plus both selected LibreOffice annotation flows pass (3 tests; 11
unselected). Existing shared chart-fixture warnings now match the established
compatibility matrix. Remaining external fixture groups, general codec migration
and broader final audit/acceptance remain open; direct consumer count stays two.

Cleanup 1019 migrates external validation/link fixture groups to current commands
without changing external assertions. All 178 bridge tests / 34 files, bridge
build and root checks pass. Open XML SDK validation plus selected LibreOffice
hyperlink/validation flows pass (3 selected, 11 unselected). Remaining external
fixtures, general codec migration and broader final audit/acceptance are open.

Cleanup 1020 migrates external print/protection fixtures to current commands,
preserving original external assertions and adding local full-settings checks.
All 180 bridge tests / 35 files, bridge build and root checks pass. Open XML SDK
validation and selected LibreOffice print/protection checks pass (3 selected,
11 unselected). Remaining external groups, codec migration and broad acceptance
are still open; performance optimization remains deferred.

Cleanup 1021 migrates the external image fixture to current image.create/export,
preserving exact payload/placement and adding strict reload coverage. All 181
bridge tests / 36 files, bridge build and root checks pass. Open XML SDK validation
and the selected LibreOffice image round trip pass (2 selected, 12 unselected).
Remaining external fixtures, general codec migration and full acceptance are open.


Cleanup 1022 migrates the external eight-family chart fixture to current runtime
commands/export, retaining combination charts, axes, styles and external checks.
All 182 bridge tests / 37 files, bridge build and root checks pass. Open XML SDK
validation and selected LibreOffice chart checks pass (2 selected, 12 unselected).
Core grid/Pivot external fixtures, general codec migration and full acceptance
remain open. Performance optimization remains deferred with existing targets.


Cleanup 1023 migrates external date-grouped Pivot authoring and LibreOffice Pivot
reload to the current runtime, preserving grouping and strengthening report
existence checks. All 183 bridge tests / 38 files, bridge build and root checks
pass; SDK validation and selected LibreOffice Pivot checks pass (2 selected,
12 unselected). Core-grid external setup, general codec migration and full
acceptance remain open. Performance work stays deferred.


Cleanup 1024 completes migration of external interoperability fixture authoring
away from the old engine. All 184 bridge tests / 39 files and all 14 external
interoperability tests pass, including SDK validation and LibreOffice feature
round trips. Root checks pass. General codec test migration, package retirement,
product/adapter audit and fresh full acceptance remain open; performance work is
deferred with existing targets unchanged.


Cleanup 1025 removes 11 old-engine constructions from the remaining codec suite,
using current commands for authored metadata and fixed original input data for
format-specific cases. Captured input/output parity expectations remain unchanged.
All 184 bridge tests / 39 files, bridge build and root checks pass. Codec migration
still has 34 constructions, with package retirement and full acceptance open.


Cleanup 1026 migrates five codec settings/hyperlink/validation fixtures to current
commands with unchanged captured input/output comparisons. All 184 bridge tests /
39 files, bridge build and root checks pass. Remaining old-engine constructions
in the codec suite: 29. Package retirement and broad acceptance remain open;
performance optimization stays deferred.


Cleanup 1027 retires three more codec setup constructions, preserving raw
Table/filter edge-case inputs and authoring dynamic arrays through current
commands. All 184 bridge tests / 39 files, bridge build and root checks pass with
unchanged captured input/output parity. Twenty-six old-engine constructions
remain; package retirement and full acceptance remain open. Performance is deferred.


Cleanup 1028 migrates thirteen chart authoring fixtures to current commands while
preserving existing source/style specifications and captured parity comparisons.
All 184 bridge tests / 39 files, bridge build and root checks pass. Thirteen old-
engine constructions remain in the codec suite. Package retirement and full
product acceptance remain open; performance work stays deferred.


Cleanup 1029 retires all thirteen remaining codec old-engine constructions,
including strict Bubble reloads, logarithmic-axis and general-grid tests. All
184 bridge tests / 39 files, bridge build and root checks pass with unchanged
captured parity comparisons. No direct old-engine source imports remain outside
retired packages, but the bridge devDependency and package retirement are still
open. Broad product/adapter acceptance remains unproven; performance is deferred.


Cleanup 1030 removes the last old-workbook consumer manifest dependency and adds
an AST consumer guard to root check. The complete audit finds only three imports
inside the old package's own tests; no consumer imports or manifest dependencies
remain. A rejection probe, all 184 bridge tests / 39 files, bridge build and root
checks pass. Root scripts, boundary rules and parity source inventory still need
reconciliation before physical package retirement. Full acceptance remains open.


Cleanup 1031 archives and removes the obsolete workbook package (157 files),
preserving all 58 baseline files / 871 declarations and referenced helper bytes.
Evidence checks still enforce original source hashes; current replacement tests
are read from disk. Root scripts/boundaries/lock are reconciled, with no remaining
old-package source imports or manifest dependencies. Root checks and all 184
bridge tests / 39 files pass. Full build evidence is `.tmp/cleanup1031-build.log`.
Fresh all-workspace/browser acceptance and broader product/adapter audit remain
open; performance optimization is deferred.

Cleanup 1031 full build finished successfully across 36 workspaces, including the production app. This is build evidence, not a new all-suite/browser acceptance claim.


Increment 1032 fixes stale XLSX refresh ranges after row insertion/deletion inside
manual Pivot sources, retaining the unrefreshed cached records/results. Two
regressions fail before the fix; all 186 bridge tests / 39 files and strict reload
checks pass afterward. Both new files pass Open XML SDK validation. Build/root
checks pass. Remaining adapter schema/dynamic-reference audit and broad product
acceptance are open; performance optimization remains deferred.


Increment 1033 is IN PROGRESS: column-schema export regressions demonstrate stale
Pivot source ranges. Draft field-identity mapping passes export tests, but the
new strict round-trip test finds that an inserted blank-header source fails XLSX
runtime import. Current focused result is 1 failure / 1 pass; this is an explicit
open correctness issue, not completed validation. See adapter schema review.

Increment 1035 preserves cache records in the standalone XLSX reader and supports
re-export of direct cached values. All 136 standalone tests, XLSX build, root
checks and mixed-value Open XML SDK validation pass. The bridge still reports
187 passing tests and the known blank-header import failure: consuming retained
cache records in the runtime importer remains required. No completion claim or
performance optimization is made.

Increment 1036 adds bounded calculation from validated captured Pivot source
inputs to the format-neutral import contract. The new regression retains manual
results over invalid live headers, strictly reloads, then refreshes after repair.
All 3,895 runtime tests / 808 files, runtime build and root checks pass. XLSX
mapping must still consume this capability; the bridge failure remains open.

Increment 1037 connects retained XLSX Pivot records to bounded runtime import.
The blank-header round trip is fixed: cached total 30 survives strict import and
reload, then becomes 119 after header repair and explicit refresh. Resized rows
retain their cached totals; range/table sources honor refresh-on-load separately.
All 190 bridge tests / 41 files, bridge build, root checks and 14 external
interoperability tests pass. Broader adapter audit and fresh product acceptance
remain open; performance optimization remains deferred.

Increment 1038 finds and fixes cache/table field-count mismatches after column
insertion/deletion in manual Pivot sources. Both regressions failed before the
fix; they now preserve cached total 30 through strict reload and refresh to 119.
All 192 bridge tests / 42 files, bridge build and root checks pass, and both XLSX
outputs pass Open XML SDK validation. Table conversion/source retirement and
broader product acceptance remain open.

Increment 1039 exposes a product-path conversion failure. Public session source
retirement guards pass, but the toolbar's Convert to Range descriptor dispatches
table deletion and rejects a Pivot-backed table. The new enabled regression has
1 passing guard case and 1 failing conversion case. Existing private conversion
fixtures do not prove full command orchestration. This is an open correctness
requirement; see the adapter schema review for evidence and required behavior.

Increment 1040 adds validated historical table-conversion replay to formula
bindings, a prerequisite for preserving names and rule formulas during the
conversion command. All 3,898 runtime tests / 809 files, runtime build and root
checks pass. The actual toolbar conversion remains incomplete and its enabled
regression still fails; command orchestration and complete save/reload checks
remain required.

Increment 1041 wires a distinct `table.convertToRange` command into the toolbar.
The 1039 product regression now passes with manual Pivot retention, explicit
refresh and exact history. Focused command tests cover formulas, totals, range
filters, presentation, chart data, strict document reload, protection and batch
rollback. Full session validation passes 1,839 tests / 415 files; runtime/session
builds and root checks pass. Full runtime validation also passes 3,900 tests /
810 files. Remaining contextual formula/chart edge cases, file round trips and browser acceptance are still
required before closing conversion acceptance.

Increment 1042 fixes contextual table conversion for shared conditional-format
rules, validation rules and named formulas. Two rules regressions failed before
the fix; all three context cases now preserve independent caller semantics,
subsequent edits, strict reload and exact history. All 3,903 runtime tests / 811
files, 7 focused session tests, runtime build and root checks pass. A separate
probe finds chart category loss for explicit series with table-inherited labels;
that known failure is the next required fix. File/browser acceptance remains open.

Increment 1043 fixes inherited chart category loss when table-backed charts use
explicit value ranges. Column, Scatter and Bubble regressions compare full chart
data through conversion, strict reload and exact undo/redo, then verify live label
edits. All 3,906 runtime tests / 812 files, runtime build and root checks pass.
The two affected parity helper fingerprints were reviewed without changing test
assertions; the review is recorded in workbook-chart-conversion-helper-review-1043.json.
An unreachable Bubble conversion branch was removed. File-byte round trips,
remaining chart variants and browser acceptance remain open. Performance work
continues to be deferred and tracked in workbook-deferred-performance.md.

Increment 1044 validates table conversion through native and XLSX bytes and
fixes two discovered gaps: representable explicit Pivot regions now export as
refreshable ranges with retained records, and fully explicit chart categories
are no longer truncated by inferred source geometry. Mixed indexed/explicit
series preserve their existing length contract. Native documents round-trip
exactly; supported XLSX data survives reopening, live edits and explicit refresh.
Headerless/changed-header Pivot regions retain explicit materialization warnings.
All 3,907 runtime tests / 813 files, 195 bridge tests / 43 files, 62 native tests /
17 files, affected builds, root checks, 14 external integrations and Open XML SDK
validation pass. Two individual Bun WebView tests pass for table conversion and
native save/reopen; the table test now checks active sort/filter preservation.
Pivot-backed conversion in the browser, more source variants, contextual-rule
file coverage and fresh whole-repository acceptance remain open. Performance
costs remain documented and deferred.

Increment 1045 adds passing browser coverage for Pivot-backed table conversion,
exact download-based undo/redo, reopening, explicit refresh and local persistence.
Three native-file context cases also pass for conditional formatting, validation
and named formulas. All 65 native tests / 18 files and its build pass. A fresh
root build/test run is in progress in `.tmp/product1045-repository-test.log`;
completion is unproven until its terminal result is inspected. XLSX contextual
compatibility, additional source variants and the final requirement audit remain
open. No performance optimization or budget changes were made.

Increment 1046 confirms a warned historical-rule compatibility gap in XLSX:
conditional-format and validation caller contexts can change on reopening.
It also fixes false external-workbook diagnostics for local structured-reference
and string-valued defined names. Seventeen focused cases and the affected bridge
build pass. The 1045 root build/test process remains active; inspect its terminal
result before claiming repository-wide acceptance. The compact contextual export
probe is recorded in workbook-context-export-probe-1046.json. Context preservation
or explicit compatibility disposition remains part of the unfinished audit.

Increment 1047 completes fresh compiled-browser release acceptance: all 194
cases / 12 groups / 3,055 assertions pass with no retries. The app was rebuilt
with the 1046 diagnostic correction before those tests. A digest of 3,462 selected
source/config/test files under apps, packages and scripts stayed unchanged across
the browser run; this is not a pre-root-run digest. Evidence:
`workbook-browser-acceptance-1047.json`. The root `npm test` process remains active
in its final app suite; all preceding workspace suites passed. Its terminal
result is still required. The contextual XLSX and final audit items remain open.

Increment 1048 records the successful root run (10,662 tests / 1,738 files / 36
suites) and fixes a separately discovered generated chart-label loss on table
conversion. Repeated/reordered, headerless, totals, row-oriented and empty sources
now retain their complete current chart data; unresolved identities are guarded.
Generated/disambiguated names are materialized as explicit labels, while ordinary
header names keep live references. All 3,914 runtime tests / 814 files, 7 focused
adapter/session integration tests, affected builds and root checks pass. The
specific chart-variant gap is closed. Contextual XLSX rule fidelity and the final
architecture/product acceptance audit remain open. Performance stays deferred.

Increment 1049 fixes the reproduced conditional-format and validation XLSX caller
context losses using a bounded immutable runtime rule-instance read model. XLSX
exports independent formula rules at their actual coordinates/anchors. Custom and
numeric validation, later source edits and invalid-write rejection are covered.
All 216 bridge tests / 47 files, affected builds and root checks pass. Full runtime
verification passed 3,914 cases and exposed one stale snapshot-key inventory;
a reviewed one-key update then passes all 10 focused snapshot/read-model tests.
Two rule files pass Open XML SDK and LibreOffice save/reopen semantic checks.
Original changed test sources are archived in workbook-rule-export-review-1049.json.
Named-formula contexts, aggregate/Pivot/list rule compatibility and the final
architecture/requirements audit remain open. Expansion cost is documented for
later profiling; no performance budget was relaxed.
