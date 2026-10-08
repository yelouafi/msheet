# Adapter schema review — increment 977

## Current follow-up — 1068: production file acceptance

The rebuilt default app passes seven compiled file workflows / 117 assertions.
A test-side XLSX fixture with cross-sheet SUBTOTAL/filter dependencies is opened
through the real browser file input, then verified through persisted document
state and exact reload. Both manual hidden flags and the dependent formula value
survive. The existing native/XLSX, warning, rejected-open, autosave, IndexedDB,
name and hyperlink file workflows also pass. Build/root checks pass; source/log
hashes and limits of this check are in `workbook-file-acceptance-1068.json`.
No broader browser or external-consumer completeness claim is made.

## Current follow-up — 1067: native visibility integrity

Review of `runtime-msheet-adapter.ts` and `export-runtime-msheet.ts` confirms
native document validation completes synchronously before returning, including
the worker export entry. The adapter's captured calculation options therefore
have no corresponding XLSX archive-await gap. Two new range/table cases exercise
manual and filter hiding together, exact native round trips, clearing filters,
SUBTOTAL, and a second save/reopen. Native data retains the two visibility owners
separately. Corrupt saved filter results and formula results are rejected rather
than admitted as authoritative state. The source snapshot remains unchanged.
All 69 native tests / 21 files and the native build pass; logs are
`.tmp/product1067-focused.log`, `product1067-native-test.log`, and
`product1067-native-build.log` (under `.tmp/`). No production change was needed
for these cases. Native-v2 scope is unchanged; historical migration remains
excluded, and this review does not close the broader adapter gate.

## Current follow-up — 1066: direct parser calculation ownership

The adapter constructor already captures its calculation environment, but callers
can also invoke the public `parseRuntimeXlsxWorkbook` function directly. That
entry point awaited ZIP decoding before reading mutable formula metadata and
evaluation inputs. A regression changed a pending import's custom formula from
7 to 99 by mutating the caller's definition. The parser now captures formula
metadata, numeric methods, calculation limits and evaluation time/random seed
before its first await. Host executor/scheduler identities remain unchanged.
The direct-entry regression verifies both formula result and evaluation inputs;
all 234 bridge tests / 53 files, bridge build and root checks pass. Logs:
`.tmp/product1066-before.log`, `product1066-bridge.log`, and
`product1066-build.log`, and `product1066-check.log` (under `.tmp/`). No file payload or external-consumer
compatibility claim changes here.

## Current follow-up — 1065: dependent filter formulas

The 1064 single recovery pass was insufficient when restoring manual hiding
changed SUBTOTAL on another sheet and made its hidden row pass a filter. A byte
round-trip regression reproduces that missing manual hiding, then verifies it
survives reopening and clearing the dependent filter after the fix. Recovery now
continues until no decoded hidden row can newly be restored. Every additional
pass restores at least one new row, providing a finite termination bound; each
private runtime is disposed before the next import. The same evaluation and
Pivot inputs are reused. All 233 bridge tests / 53 files, bridge build and root checks pass;
logs are `.tmp/product1065-before.log`, `product1065-focused.log`,
`product1065-bridge.log`, `product1065-build.log`, and `product1065-check.log` (under `.tmp/`).
This extends direct import correctness, with no new external-consumer claim.
The added reconstruction cost is tracked for deferred performance review.

## Current follow-up — 1064: manual hiding inside active filters

The decoder classifies hidden rows inside active filters as filter-hidden.
Runtime import previously discarded that classification and recomputed filters,
which exposed manually hidden rows passing the filter. Both range and table
filters reproduced the loss, including changed SUBTOTAL results.

Import now uses authoritative calculation to identify passing hidden rows,
restores their authored manual hiding, and privately imports the corrected source
again so visibility-sensitive formulas recalculate before publication. Both
temporary runtimes are disposed. Clearing the reopened filter retains manual
hiding. The source document and retained snapshot remain unchanged.

A row hidden both manually and by its filter cannot carry separate ownership in
XLSX's single hidden flag. Export now reports that approximation explicitly.
Three focused regressions and all 232 bridge tests / 53 files pass, as do the
bridge build, root checks and whitespace checks. Evidence logs are
`.tmp/product1064-before-valid.log`, `product1064-focused.log`,
`product1064-bridge.log`, `product1064-build-verified.log`, and
`product1064-check.log` (under `.tmp/`). External-consumer validation was not run
for this change. The extra private import is an unmeasured deferred performance
gap; no budgets or calculation limits were relaxed.

Formula-environment ownership was separately hardened in 1062–1063; see the
requirements checkpoint and `workbook-formula-adapter-ownership-1062.json`.
Caller-dependent named-formula XLSX loss and the earlier external-resave
limitations below remain open.

## Current follow-up — 1052: moved named validation lists

Public cross-sheet moves can retain a list's original local-name binding while
the destination has a different local name with the same spelling. Previously,
XLSX export dropped that binding and reopening selected the destination's list.
The reproduced unresolved and deleted-source cases even began accepting values
from that unrelated destination name.

The bridge now exports each captured name expression through a collision-safe
auxiliary workbook name. The list continues to refer to the original name, so
source-value edits, later name creation and named-range retargeting remain live.
The helper is workbook-scoped so copying the reopened validation across sheets
does not orphan it. Existing unresolved auxiliary-looking references are reserved
and retain their errors. Quoted names, renamed source sheets, partial rule moves,
invalid-write atomicity and deleted-sheet name reuse are covered by four public
command/byte-round-trip regressions. Reinstating only the old export gate makes
all four fail (`.tmp/product1052-before-valid-fixture.log`).
Final validation passes all 225 bridge tests / 50 files, the bridge build, root
checks and whitespace checks. Logs: `.tmp/product1052-bridge-verified.log`,
`product1052-build-verified.log` and `product1052-check-verified.log` (under `.tmp/`).

The supported path accepts captured name or error expressions. Imported programs
with other expression shapes keep the compatibility warning: moving a relative
cell expression into an auxiliary name with an A1 base would change its meaning.
This does not resolve historical formulas inside the referenced defined name.

All four generated files pass Open XML SDK validation. **LibreOffice resave is
not verified as lossless:** it removes the worksheet qualifier from the helper's
named-reference expression, after which msheet reopening selects the wrong local
name. Changing the helper to worksheet scope did not fix that loss and was
reverted. Evidence: `.tmp/product1052-sdk.log`, `product1052-lo-check.log`, and
`product1052-lo-check-local.log` (all under `.tmp/`). No claim is made that the
external resave checks passed. Direct msheet XLSX round trips preserve the tested
behavior. Named-formula context export, aggregate/Pivot rules, broader historical
list programs and the final architecture/requirements audit remain open.

## Current follow-up — 1051: independent conditional-format operands

Historical cell-value, text and date formula operands now use the same bounded
caller-instance export as independent formula conditions. The shared domain
formula walker rewrites every operand, including both bounds of a comparison.
Each exported rule retains its own cell anchor, presentation and stop flag.
Aggregate and Pivot-scoped rules do not use this path: splitting their coverage
would change their population or scope.

Four permanent bridge regressions exercise reversed table-column layouts,
conversion of only one table, actual XLSX bytes, initial formatting, later source
edits, stop flags and unchanged source snapshots. All four failed before the fix.
Text/date rules retain the existing equivalent-formula normalization diagnostic;
the historical-binding-loss diagnostic no longer applies to these independent
forms. Tests explicitly supply the full formula environment used by the app,
including functions used by normalized XLSX conditions.

Validation: 221 bridge tests / 49 files, the bridge TypeScript build and root
checks pass. Restoring only the old export gate under the final test's full
formula environment reproduces all four failures; the current implementation
was then restored byte-for-byte and the four focused cases rerun successfully.
Four generated files pass Open XML SDK validation. LibreOffice save/reopen retains
the tested formatting and later-edit behavior for all four cases, but removes
their `stopIfTrue` flags. That external metadata loss is recorded separately;
the bridge's direct round trips preserve the flags. The first external check
failed that assertion and is retained rather than reported as a full pass.
Logs: `.tmp/product1051-before-full-environment.log`, `product1051-bridge-final.log`,
`product1051-build-final.log`, `product1051-sdk.log`, `product1051-lo-check.log`
and `product1051-lo-semantics.log` (all under `.tmp/`).

Historical named-formula contexts remain open. Their stored programs cover all
caller coordinates, can retain distinct reference hosts, and replay moves,
renames and structural edits. Replacing only currently occupied callers does not
preserve the definition for future callers. Aggregate/Pivot/list rule mapping and
the final architecture/requirements audit also remain unfinished.

Scope: source inspection of the current document's top-level owners and retained
results, plus native byte-level regressions for shared manual Pivot captures.
This is a reconciliation starting point, not exhaustive nested-schema acceptance.
Old native v0/v1 compatibility is outside the requested acceptance scope.
Performance optimization remains deferred in workbook-deferred-performance.md.

## Authoritative paths

- Schema: packages/workbook-runtime/src/workbook-document.ts and model/workbook.ts.
- Native v2: packages/msheet-format/src/export-runtime-msheet.ts and runtime-msheet-adapter.ts.
- XLSX bridge: packages/workbook-xlsx/src/runtime-xlsx-export.ts and runtime-xlsx-import.ts.
- XLSX feature mapping: packages/workbook-xlsx/src/xlsx-codec.ts and its feature modules.

Native v2 validates and serializes the complete document, then validates the
complete decoded document on import. It does not use a per-owner projection.
That source fact supports structural coverage but does not replace populated
feature round-trips or validation review.

| Document owner | Native v2 policy | XLSX bridge policy observed in source |
| --- | --- | --- |
| sheets | Whole validated owner | Converts authored and retained cells through snapshot reads; maps sheet metadata and rule collections into the feature codec. Nested feature coverage still needs reconciliation. |
| sheetOrder | Exact | Explicit ordered copy on export and codec order on import. |
| namedRanges | Exact, including retained bindings | Removes historical formula bindings with a warning; emits current expressions. Scoped hyperlinks may materialize range targets with a binding-loss warning. |
| tables | Exact, including total overrides | Converts total overrides to displayed content; warns for hidden overrides or replacement of underlying totals. Import reconstructs nonstandard direct total content as overrides. |
| pivotSources | Exact | Retained captures drive export; region sources are materialized by the codec. Import rebuilds reports from decoded caches/sources. |
| pivotTables | Exact | Separates authored owner from retained definition/source/result/layout for export. Import explicitly rebuilds calculations. |
| sheetObjects | Exact | Maps chart references/presentation and other objects to the feature codec. Named chart binding loss and disjoint chart omission have warnings. Object-kind and nested-chart coverage remains to be reconciled. |
| defaultGrid | Exact | Maps through bridge config and sheet grid sizes; the XLSX feature codec determines external representation. |
| settings | Exact | workbookName is omitted from the bridge document; XLSX import uses host runtime defaults. Locale, formula language and input separators are not restored from XLSX workbook settings. This differs from native persistence; final user-facing loss-policy review remains open. |
| customColors | Exact | Explicitly copied in both bridge directions; feature codec normalizes the palette. |
| results | Exact validated retained semantics | Export uses displayed cells, filtered rows and retained Pivot captures; import recalculates semantic results rather than trusting cached formula cells. See below. |

## Retained-result fields

| Result field | Native v2 | XLSX |
| --- | --- | --- |
| evaluation / formulaEvaluations | Saved evaluation inputs replay with retained values | Import chooses a new evaluation context and recalculates. |
| cells | Retained formula values/spills validated and saved | Snapshot values exported as caches; source expressions recalculated on import. |
| pivots | Captured definition/source/result/layout/revisions remain distinct from current authored data | Export captures drive Pivot serialization; separate cache fidelity needs format-level comparison. |
| filteredRows | Exact | Current row visibility is exported, with warnings for filter controls XLSX cannot represent. |
| automaticRows | Exact, including original minimum | Measured height exported; original minimum omitted with a dimensions-approximated warning. |

## New direct native evidence

runtime-native-retained-pivot.test.ts constructs two reports sharing one manual
source, each summing 3 + 7. It changes the authored 3 to 33 without refreshing.
The file retains both 10 totals, the newer authored 33, and RAND evaluation data.
Both import and public runtime load preserve the entire document. Re-export is
byte-identical and the live originating snapshot is unchanged.

Two refresh cases then exercise distinct ownership states:

- Refresh both reports: both become 40 and share equivalent captured source data.
- Refresh only the explicitly targeted report: it becomes 40 while the sibling
  retains its original capture and 10 total. This is the raw runtime command
  contract; session refresh commands can deliberately expand the target set.

Both states survive another native export/import. Undo restores the exact initial
document and bytes; redo restores the refreshed document. An initial test assumed
a raw single-report refresh expanded to siblings; source/API review corrected that
assumption and expanded the test to verify both cases rather than weakening the
retention checks. No product code or acceptance budget changed.

## Remaining evidence

Reconcile each nested sheet/cell/chart/Pivot field against the feature codecs and
existing tests; document supported mappings and explicit loss per field. Complete
native-v2 feature comparisons without relying on v0/v1 migration as their sole
entry point. Refresh the whole-workspace and production acceptance checkpoints
after the remaining cleanup. This review does not close gate 10 or the full goal.

## Validation

All 93 native-format tests / 28 files and 127 XLSX bridge tests / 21 files pass.
The native package type build, root boundary/parity checks and diff whitespace
check pass. Logs: .tmp/adapter977-native.log, .tmp/adapter977-xlsx.log,
.tmp/adapter977-native-build.log and .tmp/adapter977-check.log. These are adapter
checks, not a refreshed full-workspace or compiled-browser acceptance claim.

## Increment 978 — Missing-sheet multi-area hyperlink export

Cell review reached the extended runtime hyperlink type in model/cell.ts. Native
v2 deliberately permits unresolved sheet identities, including multi-area links
(the native adapter suite already covers that shape). The single-range XLSX path
warned and omitted a missing-sheet target, but the multi-area materialization path
read the target sheet name without checking it existed. A valid native document
could therefore crash XLSX export with a TypeError.

Added the target existence check before allocating an auxiliary defined name.
Missing multi-area targets now use the established single-range diagnostic:
“A hyperlink targeting a missing worksheet was not exported.” Cell content and
notes remain intact; the original document retains its unresolved link.

The new parameterized test exercises both single-range and multi-area targets via
the public runtime and XLSX adapter. It checks the exact diagnostic, absence of
exported hyperlinks and auxiliary defined names, text/note preservation after
reimport, and unchanged originating snapshot/document. The pre-fix run passed the
single-range case and failed the multi-area case at runtime-xlsx-export.ts:56
with “Cannot read properties of undefined (reading 'name')”. Evidence is retained
in .tmp/adapter978-before.log.

After the fix all 129 XLSX bridge tests / 21 files, the bridge type build, root
checks and diff whitespace check pass. Logs: .tmp/adapter978-xlsx.log,
.tmp/adapter978-build.log and .tmp/adapter978-check.log. This fixes one concrete
adapter correctness gap; it does not complete the nested cell/style/schema audit.

## Increment 979 — Formula-looking literal text

Review of CellData.input/value/source reached stateCellToCore in
xlsx-codec-cells-styles.ts. Its formula detection previously interpreted any
trimmed input beginning with '=' as a formula, overriding even explicit text
source metadata. A native/runtime literal '=1+2' therefore became a formula
on XLSX export and changed meaning after reload.

The shared codec now honors an explicit source and only uses its historical
input-based inference when source metadata is absent. Runtime formula snapshots
always supply a formula source. For source-less runtime literals whose input
looks like a formula, the bridge clears only the temporary codec input; the
literal value remains the XLSX payload. No authored document is rewritten.
This preserves the shared legacy codec's source-less formula compatibility while
respecting the runtime's explicit formula/literal ownership.

runtime-xlsx-literal-text.test.ts covers '=1+2', leading-whitespace '=SUM(A1)',
and malformed formula-looking text with and without text source metadata. It
checks actual XLSX cell values and absence of formula records, reimported literal
content, diagnostics and unchanged originating snapshot/document. A codec control
also verifies genuine formulas with explicit or absent legacy source metadata.
Both runtime variants fail before the fix (.tmp/adapter979-before.log).

The first post-fix test compared the loaded document with a hand-authored input
whose retained cell results were empty. Loading validly materializes those
results; the final ownership assertion instead captures the public snapshot's
whole document before export and compares it afterward. The original XLSX and
reimport assertions are unchanged.

All 132 XLSX bridge tests / 22 files pass (.tmp/adapter979-xlsx.log). Root checks
pass (.tmp/adapter979-check.log). These additions cover one input/value/source
failure mode; broader annotation/style and nested-schema reconciliation remains
open. No performance budgets or formula semantics were relaxed.

Final increment-979 validation also passes the bridge type build and production
app build (.tmp/adapter979-build.log and .tmp/adapter979-app-build.log). The type
build first caught a test assigning to the readonly cells field; the fixture now
constructs a new document owner instead, and all three focused regressions pass
again (.tmp/adapter979-focused.log). The production build still reports its known
large-chunk warning; optimization remains deferred and no limit was changed.

## Increment 980 — Direct cell-format and annotation coverage

Inspected all CellData owners in core/types.ts against the runtime cell snapshot
and XLSX cell/style/annotation codec. The new runtime-xlsx-cell-metadata.test.ts
starts with current runtime commands, without importing through the legacy
engine. Two combined cases exercise wrapped and clipped text, exact annotation
payloads, and an annotation-only blank cell.

| Cell owner / field family | Mapping and direct evidence |
| --- | --- |
| input/value/source | Runtime literal/formula ownership is covered by increment 979; numeric value retained in 980. Formula recalculation and stale-cache rejection remain in runtime-xlsx-import.test.ts. Temporal/percent/source normalization requires its own final reconciliation. |
| bold, italic, underline, strikethrough | Explicit enabled flags survive the 980 byte round-trip. The codec omits disabled font flags, normalizing them to XLSX defaults. |
| fontFamily, fontSize, textColor, bgColor | All four survive exactly in the 980 combined case. |
| align, verticalAlign, indent | Nondefault right/middle/2 values survive exactly. Other enumerated choices use the same direct codec mapping; not every combination is claimed tested here. |
| wrapStyle | wrap survives; clip becomes unwrapped with the exact unsupported-cell-style diagnostic. overflow is the ordinary unwrapped default and is not persisted as a distinct flag. |
| displayFormat | Explicit 0.00 survives. General normalizes to absence in the reader. |
| displayFormatSource | Automatic-authoring provenance has no XLSX mapping. Increment 1087 adds an explicit diagnostic and a later-edit regression: native auto-percent formatting clears on a nonpercent edit, while XLSX retains the exported explicit format. |
| locked, hiddenFormula | Explicit false/true survives even without enabling worksheet protection. |
| dataBar, iconSet | These are derived effective-format fields. The runtime's authored-cell decoder explicitly excludes both; authored conditional-format rules must be reviewed separately. |
| hyperlink | External target, fragment, tooltip and display metadata survive exactly in 980. Range/scoped/disjoint targets use the separate existing cases and increment 978 missing-target regression. |
| note | Author and multiline text survive on both a numeric and an otherwise empty cell. |
| commentThread | Person UUID/display/user/provider metadata, root/reply UUIDs and parent relation, ISO timestamps, Unicode text, resolved flag and mention UUID/person/offset/length survive exactly. |
| spill | Uses dynamic-array anchor and child mapping in stateCellToCore. Full shape/reference and cached-child behavior still need final source/test reconciliation. |

The 980 test compares the complete populated format and thread objects, not only
selected labels; it also requires no unexpected diagnostics and an unchanged
originating snapshot/document. No production code was changed in this increment.
This advances the nested-cell audit while leaving the listed normalization and
spill/conditional-rule work explicit.

Validation: all 134 XLSX bridge tests / 23 files, the bridge type build, root
checks and diff whitespace check pass. Logs: .tmp/adapter980-xlsx.log,
.tmp/adapter980-build.log and .tmp/adapter980-check.log. The latest production
build remains 979; this increment adds tests and review evidence only.

## Increment 981 — Dynamic-array ownership through XLSX reload

The import bridge explicitly turns spill children into empty authored literals
while retaining their annotations, then recalculates from the anchor formula.
stateCellToCore writes the anchor as a dynamic-array formula with its rectangle
and writes children as cached values without independent formulas. The generic
codec's array import pass reconstructs the anchor/child relationship.

runtime-xlsx-spill.test.ts now exercises those paths directly from current runtime
commands, complementing the legacy-source differential dynamic-array fixture:

- A 2-by-2 SEQUENCE controlled by F1 exports the exact A1:B2 reference and values
  10/15/20/25. Only the anchor has a formula. The lower-right child owns a note and
  fill color. Reload restores the child relationship and annotations. Changing F1
  shrinks the spill to one row, clears the former child value and spill metadata,
  and preserves its note/fill through another XLSX export/import. Undo and redo
  restore whole runtime documents exactly.
- A blocked SEQUENCE retains its formula, #SPILL! result and occupied child cell
  after XLSX reload. Clearing the obstruction recovers the 2-by-2 spill and value
  4 in the lower-right child. Undo restores the entire blocked document.

Both scenarios require empty import/export diagnostics and unchanged originating
runtime snapshots. No production code changed. This closes the specific
shape/child-ownership evidence gap called out in increment 980; it does not claim
exhaustive external-consumer or all-formula-shape compatibility. Temporal/source
normalization, automatic-format provenance and conditional-rule reconciliation
remain open alongside the broader schema and final acceptance gates.

Validation: all 136 XLSX bridge tests / 24 files, bridge type build, root checks
and diff whitespace check pass. Logs: .tmp/adapter981-focused.log,
.tmp/adapter981-xlsx.log, .tmp/adapter981-build.log and .tmp/adapter981-check.log.
No performance measurements or budget changes were made.

## Increment 982 — Temporal and percent value normalization

Added runtime-xlsx-temporal.test.ts with direct runtime-authored date, time,
datetime and percentage values. Each case applies an explicit display pattern,
checks the emitted XLSX numeric value and number-format record, imports through
the adapter and public loader, then repeats the export/import. Numeric values,
temporal/percent source classification and explicit patterns remain stable; the
originating snapshot remains unchanged and no diagnostics are introduced.

The source mapping uses XLSX numbers plus number formats for these values. Import
may canonicalize date/time input to ISO text and percentage input to the stored
numeric spelling; it infers source metadata from value/style. Therefore exact
input spelling, trailing-zero authoring precision and automatic-format provenance
are not the same contract as native-v2 persistence. The tests require numeric
meaning and explicit display patterns, not an incorrect exact-input claim.

These four cases cover the current exporter, which writes the 1900 date system.
Inspection found only an out-of-range numeric fixture explicitly parameterized
for 1904 in this bridge's source tests. Ordinary 1904 dates, time-only values and
date-formatted formula calculations still need targeted comparison; the older
generic date-system wording in gate 10 must not be read as exhaustive evidence.
Automatic-format provenance and percent-format token interpretation also remain
explicit review items. No product implementation changed in this increment.

Validation: all 140 XLSX bridge tests / 25 files, bridge type build, root checks
and diff whitespace check pass. Logs: .tmp/adapter982-focused.log,
.tmp/adapter982-xlsx.log, .tmp/adapter982-build.log and .tmp/adapter982-check.log.
Performance work and benchmarks remain deferred.

## Increment 983 — Active percentage-format semantics

Replaced the XLSX bridge's raw percent-character regular expression with the
public display-format compiler and section selector. Numeric source metadata now
uses the active section for the value and recognizes only numeric percent tokens.
Quoted/escaped percent signs, spacing/fill characters and percent tokens in
inactive positive/negative/conditional/text sections no longer misclassify a cell.
An escaped backslash followed by an active percent token is classified correctly.

runtime-xlsx-percent-format.test.ts exercises ten direct current-runtime XLSX
export/import cases. It verifies literal numeric value, expected isPercent source
metadata, unchanged custom pattern, empty diagnostics and originating snapshot
identity. Seven of ten cases fail with the old regular expression; all ten pass
with the shared parser. Pre-fix evidence: .tmp/adapter983-before.log. This repairs
source classification, not numeric scaling or formula evaluation.

The bridge uses existing public formula-package APIs; it introduces no parser or
format semantics in the app. Compilation cost for repeated numeric formats is an
unmeasured performance follow-up, recorded separately without changing budgets.
Ordinary 1904 date/time and automatic-format-provenance review remain open; this
increment resolves the concrete percent-token gap identified in 982.

Validation: all 150 XLSX bridge tests / 26 files, bridge type build, production
app build, root checks and diff whitespace check pass. Logs:
.tmp/adapter983-focused.log, .tmp/adapter983-xlsx.log, .tmp/adapter983-build.log,
.tmp/adapter983-app-build.log and .tmp/adapter983-check.log. The production build's
large-chunk warning remains part of deferred performance work.

## Increment 984 — 1904 time-only import correction

The existing import path added the date-system epoch offset to every numeric
cell with a temporal format. That includes time-only values, so 0.5 (noon)
became 1462.5 in a 1904 workbook and a dependent multiplication by 24 changed
meaning. Calendar dates need epoch normalization; time fractions do not.

Primary references used for the review:
[Microsoft date systems](https://support.microsoft.com/en-gb/excel/date-systems-in-excel)
describes the 1,462-day calendar-date difference, and
[Microsoft date/time interpretation](https://support.microsoft.com/en-us/excel/change-the-date-system-format-or-two-digit-year-interpretation)
describes times as decimal fractions. The failing executable fixture establishes
the concrete bridge defect; it is not inferred solely from those documents.

coreCellToCellData now applies the epoch adjustment only when the selected format
contains a calendar date (date or datetime). Time-only values retain their numeric
fraction. Elapsed-time formats remain numeric and unchanged. Representability
checks use the same date-versus-time distinction; existing out-of-range behavior
is retained.

runtime-xlsx-date-system.test.ts constructs real OOXML bytes for both 1900 and
1904 workbooks, containing a date, datetime, noon, elapsed 36 hours, an ordinary
fraction, a dependent time multiplication and a DATE formula. Both inputs must
produce the same canonical values. It checks public import/load, current 1900
export caches, another import/load, diagnostics, input-byte ownership and
originating snapshot identity. Before the fix the 1900 control passed and the
1904 noon cell failed with 1462.5 instead of 0.5 (.tmp/adapter984-before.log).
Both cases pass after the fix (.tmp/adapter984-focused.log).

This closes the ordinary 1904 date/time and dependent-formula gap identified in
982. It does not claim that arbitrary embedded numeric date constants in formulas
can be rewritten across epochs, or that all historic date-system edge cases have
been exhaustively verified. Automatic-format provenance and remaining nested
rule/sheet/object reconciliation are still open.

Validation: all 152 XLSX bridge tests / 27 files, bridge type build, production
app build, root checks and diff whitespace check pass. Logs:
.tmp/adapter984-xlsx.log, .tmp/adapter984-build.log,
.tmp/adapter984-app-build.log and .tmp/adapter984-check.log. The known build chunk
warning remains deferred; no performance budget was changed.

## Increment 985 — Outline/manual-visibility overlap warning

Worksheet review found a distinct owner collision: export combines manual hiding
and collapsed-outline hiding into the XLSX dimension hidden bit. Import assigns
hidden dimensions within a collapsed group to outline visibility, so a separate
manual hide inside that group cannot be reconstructed by the supported mapping.
The initially visible result survives, but expanding the reloaded group can
reveal a dimension that was independently manually hidden before export.

The feature codec now emits a dimensions-approximated warning when a manually
hidden row or column overlaps a collapsed outline. This reports the existing loss;
it does not claim to preserve the two independent owners in XLSX. Manual hiding
outside collapsed groups and inside expanded groups remains representable.

Four direct runtime/byte/reload cases in runtime-xlsx-outline-visibility.test.ts
cover both axes and expanded/collapsed groups. They require the exact warning only
for the overlapping collapsed case, inspect the actual exported hidden bits,
verify restored group range/state, verify the disposition of manual visibility
inside/outside the group, expand the reloaded group and check external manual
hiding still survives. Original snapshot/document ownership remains unchanged.
The two collapsed cases fail before the warning fix; all four pass afterward.
Logs: .tmp/adapter985-before.log and .tmp/adapter985-focused.log.

The warning is in the generic feature codec used by both adapter paths, so
replacement/legacy diagnostics remain aligned. Native-v2 continues to retain the
independent owners exactly. This is explicit XLSX compatibility-loss reporting,
not a relaxation of native persistence or a claim that all worksheet settings have
completed schema reconciliation.

Validation: all 156 XLSX bridge tests / 28 files, bridge type build, root checks
and diff whitespace check pass (.tmp/adapter985-xlsx.log,
.tmp/adapter985-build.log and .tmp/adapter985-check.log). Production/browser
acceptance is not newly claimed by these package checks. Performance work stays
deferred and no budget changed.

## Workbook settings loss policy — increment 993

Current XLSX has no bridge mapping for the seven WorkbookSettings fields. Import
uses the current runtime defaults: en-US locale, automatic formula language,
browser date order, automatic separators/currency and no workbook-name binding.
The export previously discarded custom settings without a diagnostic. It now
compares against settings obtained from the public default runtime and emits one
`unsupported-content` warning if any preference differs. The warning explicitly
lists the omitted settings and distinguishes them from exported cell values,
formulas and explicit formats. Default settings do not produce this warning.
No private OOXML extension or workbook-specific state was added to the standalone
XLSX package. The comparison runtime is disposed immediately after reading defaults.

`runtime-xlsx-settings.test.ts` covers each omitted field independently, the default
control, and a combined French configuration. The latter verifies actual XLSX
formula text SUM(A1,2), reimported 1.5/3.5 values, explicit euro formatting, default
settings and restored English editor input; export does not mutate the source.
Eight cases failed before the warning was added, while the default control passed
(.tmp/adapter993-before.log). All 165 bridge tests / 29 files now pass. The temporal
fixture intentionally sets ymd date-entry order and now asserts this exact warning;
all numeric/type/format assertions remain unchanged. This establishes preference
loss reporting, not equivalence of arbitrary formulas referring to workbook names
or a complete locale-dependent calculation audit. Those remain part of the nested
formula/owner review.

## Explicit workbook-qualified names — increment 994

A direct fixture found that `=Budget!Rate` calculated 5 before export and #NAME?
after XLSX import because workbookName is not restored. Stripping the qualifier
would also be wrong: the fixture has a worksheet-local Rate equal to 11. Retained
failure: `.tmp/adapter994-before.log`.

The runtime XLSX bridge now rewrites matching tokenized workbook-qualified names
to collision-free auxiliary global names, each retaining the original global
name definition and scope. It handles quoted/escaped workbook names, reuses each
alias, avoids existing global/local name and table names, and processes aliases
introduced by nested defined-name expressions. Unknown qualifiers/names remain
unchanged. String literals are not token identifiers and remain literal. The
owned export copy is modified; the originating document remains unchanged.

Formula owners covered by the transformation are ordinary/spill-anchor cell
inputs, defined-name expressions, conditional-format and validation formula
operands, calculated table columns and custom table totals. A `named-ranges`
warning reports the auxiliary-name representation; the settings-loss warning
still correctly reports that workbook preferences themselves are not preserved.
Neither formula flattening nor a private OOXML extension is used.

Three direct byte round-trip cases cover plain and quoted apostrophe-containing
workbook names, worksheet shadowing, an existing auxiliary-name collision, literal
text, unchanged unknown qualifiers, a nested defined name, conditional formatting,
validation, calculated columns and custom totals. Editing the imported source
changes direct references from 5 to 17 and nested/table values from 10/5/15 to
14/7/21. All 168 bridge tests / 30 files pass. A draft fixture initially used the
stored table-total shape as a command; it was corrected to the public formula
command descriptor without changing the total formula or expected values.
This closes the demonstrated direct workbook-name qualifier loss, not the broader
historical-binding, INDIRECT text interpretation or locale-dependent audit.

## Auxiliary-name collision safety — increment 995

The follow-up review found that avoiding only declared names and tables was not
enough. Export could allocate an auxiliary name already used by an unresolved
formula. `_MSHEET_GLOBAL_1` changed from #NAME? to 5 after global-name export; the
older multi-area hyperlink allocator similarly changed `_msheet_link_1` from
#NAME? to #SPILL!. Original failures are retained in `.tmp/adapter995-before.log`
and `.tmp/adapter995-link-before.log`.

Both allocators now reserve existing auxiliary-name spellings across the document,
case-insensitively, before allocation. Reservation is conservative: literal strings
and metadata are included without modifying them, protecting directly spelled
reference text as well as parsed names. Formula rewriting itself remains token-
based. The shared collector covers the two auxiliary-name prefixes currently used
by the runtime XLSX bridge. Arbitrarily computed reference strings are not proven
by this spelling-based check and remain a separate dynamic-reference review item.

Three real-byte tests preserve the exact direct-reference error and input, retain
valid qualified-name results, avoid an INDIRECT literal spelling, and preserve a
multi-area hyperlink while keeping its previously unresolved name unresolved.
The INDIRECT case's cached error already survived before this fix; its failing
assertion was the unsafe allocated spelling, not a claimed evaluator regression.
All originating documents remain unchanged. All 171 bridge tests / 31 files pass.

### Follow-up 1011: retained Pivot source relocation

Current-runtime deletion integration exposed a stale XLSX refresh location for a
manual Pivot: authored range moved, retained capture kept old coordinates. Export
now substitutes the current authored sheet/range when source dimensions and field
identities are unchanged; cached records/result/layout/definition stay retained.
Same-/cross-sheet relocation tests verify source value 99, exported total 10 and
new source coordinates. Both original shifted-deletion cases also pass. Broader
cases where source shape/schema changes, table conversion or source retirement
make the current source incompatible with its retained capture still require
explicit review; this fix does not prove those mappings or losses correct.


### Follow-up 1032: retained Pivot source row resizing

Structural row insertion/deletion within a manual range source leaves cached
records unchanged while changing the authored refresh range. The prior same-height
condition wrongly exported the captured old range. New insert/delete fixtures
failed exactly on the exported endpoint (old A1:A4 instead of A1:A5/A1:A3);
retained failure: `.tmp/adapter1032-before.log`.

Export now accepts changed source height when field identities/order and column
span still match. XLSX permits retained cache record count to differ from the
current refresh source's row count. Existing captured records/results remain
unchanged; schema compatibility checks remain. Both new cases preserve cached
sum 60 and exact current source range, and all four relocation/resize cases
strictly reload into the runtime without mutating the source snapshot/document.

All 186 bridge tests / 39 files, focused strict-reload cases, bridge build and
root checks pass. The two newly generated XLSX files independently pass Microsoft
Open XML SDK validation with no errors (`.tmp/adapter1032-sdk.log`). Temporary
capture instrumentation was removed after recording the bytes. Logs also include
`.tmp/adapter1032-tests.log`, `.tmp/adapter1032-focused.log`,
`.tmp/adapter1032-build-final.log`, `.tmp/adapter1032-check.log`.

This closes row-count changes with compatible field identities. Column/schema
changes, table conversion/source retirement and dynamic-name/locale behavior are
still open audit items; this does not claim complete nested-schema acceptance.
No new performance experiment or budget change was made.


### In-progress follow-up 1033: changed manual Pivot column schema

New range-source column insertion/deletion fixtures fail before the draft fix on
stale source columns (`.tmp/adapter1033-before.log`). Draft export now matches
retained values to current field identities, dropping retired unused fields and
adding blank cached values for new fields. Existing fields keep their cached
names/types, while source-column positions and refresh range are current. New
empty/invalid/duplicate header names get distinct generated cache names with an
explicit pivot-tables warning; source cells are not changed.

The export-only tests passed (188 bridge tests / 40 files), and build/root checks
passed (`.tmp/adapter1033-tests-final.log`, `.tmp/adapter1033-build-final.log`,
`.tmp/adapter1033-check.log`). THESE ARE NOT FINAL ACCEPTANCE for this change.
An added strict import/reload/refresh check reveals a further correctness defect:
`parseRuntimeXlsxWorkbook` rebuilds reports from current cells, so the inserted
empty header causes import to fail despite the retained cache field metadata.
The focused current test is deliberately failing (1 failed / 1 passed in
`.tmp/adapter1033-reload.log`); do not skip it or claim this work complete. The
source of truth is `runtime-xlsx-pivot-schema.test.ts`. The deletion case imports,
strictly reloads and refreshes to 119; the insertion case must also do so after
its header is filled. Draft export changes remain under review pending this fix.

Next required work is a correct import policy for valid retained Pivot caches
whose live source cannot currently refresh, preserving the report rather than
silently deleting it or changing authored source cells. Source retirement/table
conversion and other nested-schema items remain open. No performance work done.

### Follow-up 1035: preserve standalone XLSX cache records

The format reader validated Pivot cache records and discarded them. It now
retains typed records in the existing format-native `records` field, resolving
shared-item indexes and preserving direct values and semantic blanks. Validation
of counts, widths, indexes, value types and resource limits remains in place.
The writer now emits direct record values when no shared-item index exists,
allowing valid imported records to survive standalone read/write/read.

All 136 standalone XLSX tests / 8 files (including the vendor corpus) pass, with
new typed-value round-trip and malformed-value regressions. XLSX build and root
checks pass. The mixed record-value output also passes Open XML SDK validation
with zero errors. Evidence: `.tmp/adapter1035-xlsx-tests-final.log`,
`.tmp/adapter1035-xlsx-build-final.log`, `.tmp/adapter1035-check.log` and
`.tmp/adapter1035-sdk.log`.

This is the format-level prerequisite, not completion of the runtime import fix.
The full bridge run still has exactly the known blank-header import failure
(187 passed / 1 failed; `.tmp/adapter1035-bridge-tests.log`). Next, the bridge must
map these retained inputs to validated runtime Pivot calculations and preserve
manual results before explicit refresh. Existing worksheet values must remain
unchanged. The broader acceptance audit remains open.

### Follow-up 1036: bounded runtime calculation from imported captures

The format-neutral import contract now accepts `capturedPivotSources`, keyed by
report identity. Runtime validates each source snapshot, calculates with the
authored definition and workbook locale under the existing import budget, and
applies the same strict result/owner validation used for retained results.
Captures cannot overlap retained results or the explicit live-source rebuild
list. Unknown owners, malformed records, invalid source identities/revisions,
accessors and exhausted budgets reject without publishing runtime authority.

The new public-path regression preserves a manual report over a blank live
header and changed source value, verifies strict native reload, then repairs the
header and explicitly refreshes to the new value. This completes the runtime
input capability; connecting XLSX cache mapping to it remains required before
the existing bridge blank-header failure can be considered fixed.

The focused import suites pass (8 tests / 3 files), runtime build including parity
types passes, and root checks pass. Logs: `.tmp/adapter1036-runtime-focused.log`,
`.tmp/adapter1036-runtime-build-final2.log`, `.tmp/adapter1036-check.log`. The full
runtime suite subsequently passed all 3,895 tests / 808 files in
`.tmp/adapter1036-runtime-tests.log`. Bridge integration remains open.

### Completed follow-up 1037: retained cache import and explicit refresh

Runtime XLSX import now consumes format-level cache records when the file does
not request refresh-on-load. It derives source fields from cache metadata and
records, leaves worksheet values untouched, and sends captured inputs to the
bounded runtime import calculation. Missing caches and explicit refresh-on-load
continue to rebuild from live cells. Historical range heights follow retained
record counts while the authored source retains its current refresh location.
Grouped fields remain derived from their database fields. Temporary default and
import runtimes are disposed after extracting their owned document snapshots.

The previously failing blank-header insertion case now strictly imports/reloads
with total 30 and an unchanged blank header, then refreshes to 119 after header
repair. Deletion also retains 30 before refresh. Row insertion/deletion cases
retain total 60 after strict import/reload. New range/table tests distinguish
retained total 10 from current source value 99, honor explicit refresh-on-load,
and verify explicit refresh and source ownership. The unchanged captured codec
oracles and date-grouping regression pass.

All 190 bridge tests / 41 files, bridge build, root checks, and all 14 external
interoperability tests pass. Evidence: `.tmp/adapter1037-bridge-final.log`,
`.tmp/adapter1037-build-final.log`, `.tmp/adapter1037-check.log`, and
`.tmp/adapter1037-external.log`. This resolves the failure recorded in 1033–1036;
it does not close remaining source retirement/table conversion, nested-schema
review or fresh all-workspace/browser acceptance.

### Follow-up 1038: table-backed Pivot column schema changes

The table-backed equivalents of the range-source insertion/deletion tests both
failed before the fix: the exported cache kept its historical field count while
the exported table had four/two columns. The bridge rejected each file as a
cache/table schema mismatch (`.tmp/adapter1038-before.log`). Export now reconciles
table column identities as well as range field identities, retaining existing
cached values and adding blank values for new columns. New table fields use
their current column names, including tables without visible headers.

Both regressions verify cached total 30, the current four/two-column cache,
strict runtime import and exact native reload, then explicit refresh to 119.
The originating runtime snapshot/document remain unchanged. All 192 bridge
tests / 42 files, bridge build and root checks pass; both output files pass Open
XML SDK validation with zero errors. Evidence: `.tmp/adapter1038-tests.log`,
`.tmp/adapter1038-build.log`, `.tmp/adapter1038-check.log` and
`.tmp/adapter1038-sdk.log`. Table conversion/source retirement and the broader
acceptance audit remain open. No performance optimization was attempted.

### Open product failure 1039: toolbar table conversion

Source retirement is now exercised through the public session: deleting the
source table, its worksheet or its source identity while a report depends on it
rejects without changing the workbook snapshot or history. That test passes.

The paired conversion regression fails: the toolbar's `convertToRangeCommand`
is currently `table.delete`, so a Pivot-backed table cannot be converted. The
existing runtime `table-pivot-conversion-lifecycle` suite uses a private
`fixture.convert` command and explicitly excludes complete conversion
orchestration. It is not evidence that the product path works.

Executable evidence is
`packages/session/src/__tests__/workbook-table-pivot-conversion-product.test.ts`
and `.tmp/product1039-conversion-regression.log` (1 passed / 1 failed). The intended
product path must convert table ownership to a fixed region, preserve manual
cached results and current source values, support one exact undo/redo entry, and
refresh against the converted source. The regression remains enabled. A complete
conversion command also needs reconciliation of table formula/style/filter and
object references before this feature can be called reliable. Do not weaken
deletion guards or treat the private fixture as a replacement for this work.

### In-progress 1040: conversion replay for retained formula bindings

Before command orchestration, saved formula bindings now support a
`convertTableToRange` lifecycle transform. It stores only validated historical
table geometry, column identity/name/index and sheet name. Replay converts
explicit structured references and applicable implicit references at each
caller's historical coordinate; unrelated implicit references remain unchanged.
The native binding decoder validates this transform without requiring the retired
table to exist in the current document. Later sheet renames continue to rewrite
the resulting range references.

Focused tests verify per-row reference replay, native binding decoding, input
ownership, unrelated worksheet contexts, malformed historical schemas, getter
rejection and budget exhaustion. The product regression from 1039 remains
enabled and failing: this prerequisite is not the toolbar command fix. Command
orchestration, chart references, preserved cell presentation/filter state and
complete product save/reload remain required.

Validation: all 3,898 runtime tests / 809 files pass, runtime build (including
parity types) passes, and root checks pass. Logs:
`.tmp/product1040-runtime-tests.log`, `.tmp/product1040-build-final2.log`,
`.tmp/product1040-check.log`; focused replay tests are in
`.tmp/product1040-focused.log`. No session-suite completion is claimed while
the product conversion regression remains unresolved.

### In-progress 1041: product table conversion command

The toolbar now dispatches `table.convertToRange`, with an explicit reveal policy
for hidden headers. `table.delete` keeps its dependency guards. The unpublished
conversion candidate preserves table formatting and totals borders, converts
active filtering to an independent range filter, rewrites formulas and historical
bindings, migrates Pivot sources to fixed regions, and maps ordinary chart series
to explicit worksheet references. The normal calculation/publication path owns
atomic commit and source revision updates. Worksheet protection and submitted
clipboard-epoch behavior include the new command.

The enabled product regression from 1039 now passes: manual total 10 remains
beside current source value 99, undo/redo restores exact documents, and explicit
refresh produces 99. A broader runtime regression verifies calculated columns,
totals, external formulas, filtering, fills/emphasis, total separator borders,
chart values and strict native-document reload. Table series indexes disappear
when references become explicit; all remaining chart data is compared exactly.
Hidden-header rejection, protection and a late batch failure preserve state.

This is not complete conversion acceptance. Still reconcile shared contextual
rule/name bindings, Bubble and empty/unresolved chart sources, native byte-level
persistence and XLSX loss diagnostics, then verify the actual browser flow.
Unresolved chart series currently reject atomically rather than losing data.

Validation for this increment: all 3,900 runtime tests / 810 files and all 1,839
session tests / 415 files pass. Runtime/session builds and root checks pass.
Logs: `.tmp/product1041-runtime-tests.log`, `.tmp/product1041-session-tests.log`,
`.tmp/product1041-runtime-build-final.log`, `.tmp/product1041-session-build.log`,
and `.tmp/product1041-check.log`. The toolbar-style regression's expected command
descriptor now names conversion; all behavioral/history assertions remain.

### Follow-up 1042: caller-specific conversion formulas

Two new public-runtime regressions initially failed: a shared conditional-format
or validation rule over two tables with differently positioned `Amount` columns
was rewritten using only the first table's anchor. Formatting changed in the
unconverted table and validation incorrectly accepted an invalid edit. Evidence:
`.tmp/product1042-before.log` (2 failures).

Conversion now captures original formula bases for affected unbound range rules
and named formulas before rewriting their labels. Existing bindings remain
intact and receive the conversion transform. Each caller resolves its own
implicit table context; references inside the converted table become fixed-column
range references, while the unconverted table retains its own live column lookup.
Slot creation includes every formula in an affected rule, preserving strict
complete-slot validation.

All three new cases pass: conditional formatting, rejecting/accepting validation,
and a caller-dependent named formula. They verify original values, subsequent
edits in both sources, exact undo/redo and strict document reload. Remaining
conversion acceptance includes chart variants, native/XLSX bytes and browser
validation; this does not close the overall product audit.

An independent public-runtime chart probe found a remaining conversion defect:
when a chart has explicit value ranges but inherits category labels from its
table source, conversion removes that source without retaining the categories.
`Jan`/`Feb` become generated labels `1`/`2`. Reproduction and observed output:
`.tmp/product1042-chart-probe.ts` and `.tmp/product1042-chart-probe.log`.
`readChartSeriesDefinitions` returns early for explicit series, leaving the
converter without `sourceCategorySource`. Add a permanent regression and fix
this before treating chart conversion as complete.

Validation: all 3,903 runtime tests / 811 files and 7 focused session tests pass;
runtime build and root checks pass. Logs: `.tmp/product1042-runtime-tests.log`,
`.tmp/product1042-session-focused.log`, `.tmp/product1042-build-final.log`,
`.tmp/product1042-check.log`. These passing suites do not cover the newly probed
chart category-loss case above, which remains a known correctness failure.

### Follow-up 1043: chart category inheritance on conversion

Permanent Column, Scatter and Bubble regressions reproduce the 1042 probe: all
three fail before the fix when explicit value ranges coexist with inherited
table category labels (`.tmp/product1043-before.log`). Conversion now requests
source metadata even for explicit series, retaining category cell references
before removing the table source. Normal series-definition reads keep their
existing behavior. An unreachable implicit-Bubble branch was removed from the
table-only converter; implicit Bubble inference applies to range sources.

The regressions compare complete chart data before/after conversion and strict
reload, verify exact undo/redo, and edit a category cell afterward to prove labels
remain live. All 13 focused chart/conversion tests pass in
`.tmp/product1043-focused.log`. This resolves the specific inherited-label loss;
file-byte round trips, remaining source variants and browser/product acceptance
remain open.

Final 1043 validation: all 3,906 runtime tests / 812 files pass, as do the
runtime build and root checks. Logs: `.tmp/product1043-runtime-tests.log`,
`.tmp/product1043-build.log`, `.tmp/product1043-check-final.log`. Root checks
initially detected the changed chart helper fingerprint; both affected parity
mappings were reviewed against unchanged range/table assertions before updating
only their helper hashes and review notes. The review record is
`docs/workbook-chart-conversion-helper-review-1043.json`. Conversion acceptance
remains open for the file/browser and source variants listed above.

### Follow-up 1044: converted tables through native and XLSX bytes

The new public-command file regression converts a table with contextual cell
formulas, an explicit chart series with inherited labels, and a manual Pivot.
Native byte export/import preserves the entire document. XLSX initially
materialized the Pivot because conversion leaves an explicit region source;
after that fix, the same regression exposed a second failure: an inferred chart
source matrix truncated the explicit category vector from Jan/Feb to Jan.
Evidence: `.tmp/product1044-focused.log` and
`.tmp/product1044-focused-final.log` (the latter is a failure log despite its name).

The runtime XLSX bridge now maps an explicit region to a range only when its
physical header row is adjacent, its columns are contiguous and complete, and
its physical header values match the explicit field names. Cached field values
are still matched by identity and retained; export does not refresh the report.
Headerless and changed-header regions retain the materialization warning rather
than inventing refresh semantics. Separate regressions assert that warning and
preservation of the materialized result. Broader disjoint/empty-region semantic
export remains outside the supported XLSX subset.

The runtime chart reader now lets fully explicit category/value vectors determine
their own cardinality instead of bounding them by an inferred source's header
geometry. Mixed indexed/explicit series retain the existing source-count padding
and truncation contract. The first full runtime run caught that distinction
(`.tmp/product1044-runtime.log`); the fix was narrowed without changing the
existing parity assertions. A
headless regression covers that rule independently of file I/O. File regressions
verify formula values 198/40, retained Pivot total 30, both labels and values,
then reopen, edit source values/labels, verify formula recalculation and chart
updates, and explicitly refresh the Pivot to 27. Native reload is exact; XLSX
retains its existing repeated-item-label normalization warning.

All 195 XLSX bridge tests / 43 files and 62 native tests / 17 files pass. The
converted-table XLSX passes Open XML SDK validation with no errors
(`.tmp/product1044-sdk.log`). Runtime suite/build and broader integration results
are recorded below when complete. Browser acceptance and remaining conversion
source variants are still open.

Final 1044 validation: 3,907 runtime tests / 813 files pass after retaining the
mixed-series contract; all three affected package builds, root checks and all
14 external XLSX integration checks pass. Logs:
`.tmp/product1044-runtime-final.log`, `.tmp/product1044-builds.log`,
`.tmp/product1044-runtime-build-final.log`, `.tmp/product1044-check-final.log`,
`.tmp/product1044-adapter-tests.log`, `.tmp/product1044-external.log`.

Both Bun WebView checks pass individually: create/sort/convert/undo a table, and
native Save a Copy/open/reload (`.tmp/product1044-webview-table-final.log`,
`.tmp/product1044-webview-native-final.log`). The initial sandbox attempt could
not bind localhost; the authorized retry exposed a stale browser assertion that
expected conversion to discard the active sort/filter. Captured DOM showed the
table controls gone and two range-filter buttons, with the first still sorted.
The assertion now verifies exactly that preservation. No product behavior was
changed to satisfy the old deletion expectation. The browser harness requires
separate test-file processes; the initial combined invocation also closed the
server before the second file. Individual reruns passed without retries.

These browser checks do not yet prove the Pivot-backed conversion UI workflow;
that integrated browser case, additional chart/source variants, contextual-rule
file coverage, and a fresh repository-wide acceptance run remain open.

### Follow-up 1045: Pivot conversion browser acceptance and native contexts

A permanent Bun WebView test opens a native fixture with a Pivot-backed table,
opens the visible toolbar, converts through the UI, and compares downloaded
native documents exactly across undo/redo. It reopens the converted download,
checks retained result 10 against current input 99, refreshes through the Pivot
panel, and verifies result 99 after a fresh navigation/local persistence load.
The passing run is `.tmp/product1045-browser-navigation.log`; its screenshot
`.tmp/workbook-table-pivot-conversion-browser.png` was inspected and shows the
converted source and refreshed report. The initial attempts identified test
mechanics: collapsed toolbar controls were not actionable, then WebView.reload
raised NotReadableError after the preceding six assertions passed. Opening the
toolbar and using the harness's established fresh-navigation pattern resolved
those mechanics without changing product code or weakening state assertions.

Three native byte regressions cover shared conditional-format rules, validation
rules and caller-specific named formulas over tables with reversed column order.
After converting one table, export/import is document-exact, independent caller
semantics persist, invalid edits reject without mutation, and later valid edits
update the correct cells/rules. A second native round trip preserves the edited
document. All 65 native tests / 18 files and the native package build pass
(`.tmp/product1045-native.log`, `.tmp/product1045-native-build.log`).

A fresh root `npm test` run has started with `VITEST_MAX_WORKERS=1`, preserving
all assertions and resource/performance budgets. Its log is
`.tmp/product1045-repository-test.log`; it is not yet a passing acceptance result.
Remaining work includes evaluating that full run, contextual formula compatibility
through XLSX, remaining chart/source variants, and the broader requirement audit.

### Follow-up 1046: contextual XLSX export audit and diagnostic correction

The byte-level probe in `.tmp/product1046-context-probe.ts` confirms that the
existing historical-binding approximation can change semantics: a shared
conditional-format rule incorrectly applies in the remaining table after XLSX
reopening, and validation accepts a write that the native document rejects.
Both exports emit their historical-binding loss diagnostic. The named formula
retains the tested cached value but its later caller-specific behavior remains
unproven. This evidence does not close contextual XLSX compatibility. Compact
before/after observations are retained in
`docs/workbook-context-export-probe-1046.json`.

The probe separately exposed a false external-link warning for `[@Amount]` in a
defined-name expression. Import/export previously treated every bracket pair as
an external workbook. The bridge now examines formula tokens for a workbook
qualifier before `!`, distinguishing structured references, string content and
current-workbook index zero. Quoted external paths, indexed/name references and
3D sheet qualifiers remain diagnosed. For syntax the tokenizer cannot read,
the previous conservative warning behavior is retained rather than silently
hiding a possible external link. No linked-workbook resolution was added.

All 17 focused cases pass, including public runtime XLSX byte round trips for
local structured references and bracketed string values. The bridge build
passes (`.tmp/product1046-warning-tests-final.log`, `.tmp/product1046-build.log`).
The root build/test run started in 1045 is still active and has reached runtime
tests; its earlier build preceded this diagnostic change, so the affected bridge
build was rerun separately. No aggregate passing result is claimed yet.

Follow-up 1047 confirms the historical-rule export mechanism: the adapter strips
formula bindings and writes a displayed expression, while runtime rule evaluation
resolves a structural binding at each caller coordinate. Export fidelity needs
caller-specific expression resolution and appropriate range partitioning, or a
clearly bounded supported-subset disposition; the current warnings alone are not
evidence of semantic equivalence. No production code changed during this review.
Fresh compiled-browser acceptance passes all 194 cases / 12 groups / 3,055
assertions without retries (`docs/workbook-browser-acceptance-1047.json`). The
workspace run remains active in the app suite and is not yet a passing root result.

### Follow-up 1048: remaining chart conversion variants

Seven cases cover headerless sources, included totals, reordered/repeated columns,
row orientation, empty bodies and unresolved references. The repeated-column
case failed before the fix: `Amount 2` became `Amount` when its generated unique
label was replaced by the raw header-cell reference. Conversion now retains a
live header reference only when it produces the actual source label; generated
or disambiguated labels become explicit strings. That preserves the displayed
name without claiming a range cell contains the generated suffix. Ordinary
header-based names remain live. Generated names are materialized at conversion;
they no longer participate in table-source name generation after table removal.

The missing-column fixture initially failed at chart creation, demonstrating an
existing guard rather than a conversion bug. Its test now verifies that creation
rejects atomically and leaves the valid table convertible. A retained unresolved
series index is permitted in a chart and rejects conversion atomically. The other
five variants preserve complete chart data (apart from removed source indices),
strict document reload and exact undo/redo.

All 12 focused runtime tests and 7 file/session integration tests pass. A new XLSX
byte case preserves both labels `Amount`/`Amount 2`, both value vectors and category
labels without warnings. Runtime build and root checks pass. Logs:
`.tmp/product1048-variants-before.log`, `.tmp/product1048-focused.log`,
`.tmp/product1048-integration.log`, `.tmp/product1048-build.log`,
`.tmp/product1048-check.log`. Full runtime verification is still running in
`.tmp/product1048-runtime.log`; this later fix is outside the root checkpoint
recorded in `workbook-acceptance-1048.json`.

Final 1048 validation: all 3,914 runtime tests / 814 files pass, along with the
runtime and bridge builds, root checks and the focused integration cases above.
Logs: `.tmp/product1048-runtime.log`, `.tmp/product1048-bridge-build.log`.
The specifically identified chart-conversion variants now have passing coverage.
Contextual XLSX rule fidelity and the final architecture/requirements audit remain
open; the goal is not complete.

### Follow-up 1049: exact independent rule formulas in XLSX

The runtime now exposes a format-neutral `ruleFormulaInstances` read model. It
resolves historical slots at their covered caller coordinates and translates
current structured references to those caller's concrete worksheet references.
Results contain owned immutable cells/formula strings, not bindings, storage,
callbacks or mutation capabilities. One query budget charges coverage, output,
table scans and expression work; an explicit host bound limits expansion before
allocation. The read-model test covers reversed table columns, immutable results,
bounded rejection without mutation and old-snapshot stability after a later edit.

The XLSX bridge uses these instances for independent conditional-format formula
rules and custom/numeric-formula validation. Each emitted rule has its own cell
range and matching anchor; priority, style, stop behavior and validation behavior
are retained. Whole-range aggregate-dependent conditional formats, Pivot formula
programs, validation list bindings and named-formula bindings keep their existing
compatibility path and remain separate review items. The bridge bounds expansion
to 65,534 covered cells per rule, matching the validation-record ceiling; excess
work fails rather than silently exporting the wrong conditions. The format
writer also enforces its total record limits. This does not claim arbitrary
historical programs can be represented in one XLSX expression.

The 1046 conditional-format and validation regressions now pass through XLSX bytes
without the historical-binding loss warning. Added numeric-operand coverage also
passes. Later source edits update the correct rule; invalid validation writes
reject unchanged, and become valid only after the relevant source changes. The
older cut/copy tests now retain their literal top-cell formula assertions, check
explicit per-cell coverage, and compare formatting at every covered cell. Their
pre-change source and the reviewed snapshot inventory are preserved in
`workbook-rule-export-review-1049.json`. Only the newly supported semantic-loss
warnings were removed; unrelated Bubble-loss assertions remain.

Both generated rule files pass Open XML SDK validation. LibreOffice rewrites both
successfully; reopening those files preserves initial independent rule behavior
and later source-dependent updates. LibreOffice adds unrelated style/print/size
compatibility diagnostics, recorded in `.tmp/product1049-lo-check.log`.
Evidence: `.tmp/product1049-sdk.log`, `.tmp/product1049-libreoffice.log`, and
`.tmp/product1049-lo-check.log`.

Export now disposes the temporary validation runtime in a finally block on both
successful serialization and failure (including expansion-limit errors).

Validation: all 216 bridge tests / 47 files pass, as do runtime/bridge/app builds
and root checks. The full runtime run passed 3,914 cases and failed only the
exhaustive snapshot API inventory because the new read method was absent from
its expected keys. After reviewing that capability, only its key was added;
all 10 focused snapshot/read-model cases pass. This is full-run-plus-focused
verification, not a clean second full-runtime invocation. The parity mapping was
reviewed and updated without weakening existing ownership assertions.
Logs: `.tmp/product1049-runtime-tests.log`,
`.tmp/product1049-runtime-focused-final.log`, `.tmp/product1049-bridge-verified.log`,
`.tmp/product1049-builds-final.log`, `.tmp/product1049-bridge-build-verified.log`,
`.tmp/product1049-app-build.log`, `.tmp/product1049-check-reviewed.log`.
