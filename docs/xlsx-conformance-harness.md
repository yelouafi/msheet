# XLSX Conformance Harness

Updated: 2026-08-19

The workbook package now tests XLSX interchange against workbooks and
consumers that are independent of msheet's ExcelJS-based codec. This closes the
largest testability weakness in the earlier round-trip tests: the writer and
reader can no longer agree with each other and be treated as sufficient proof.

## Test lanes

### Pinned corpus lane

```sh
npm run test:xlsx:corpus
```

This lane is offline and part of the workbook package's normal test command.
It currently contains 19 workbooks checked by SHA-256:

- 14 from LibreOffice Calc's XLSX regression suite;
- four Microsoft Excel/Excel Online-authored files from Apache POI's XSSF
  regression suite; and
- one direct XLSX export of Google's official Sheets API sample spreadsheet.

For each fixture, the manifest declares normalized semantic expectations such
as cell values, table metadata, filter ranges, conditional formats, panes,
print scaling, names, validation rules, borders, visibility, and loss warnings.
Eleven fixtures currently pass import. Ten also pass msheet export/reimport;
one Excel Online fixture has an exact export-only ratchet. Across the corpus,
nine fixture paths expose known compatibility gaps.

Known gaps are an exact ratchet, not skipped or expected-failure tests. The
observed failing check keys must equal `expectedFailingChecks` or
`expectedRoundtripFailingChecks` exactly. This means:

- a new regression fails the suite;
- an existing gap unexpectedly changing shape fails the suite; and
- fixing a gap also fails until the fixture is intentionally promoted by
  removing its ratchet entry.

The manifest is
`packages/workbook/src/__tests__/xlsx-corpus-manifest.ts`; each source has a
`PROVENANCE.md` beside its binaries.

### Independent consumer lane

```sh
npm run test:xlsx:external
```

This slower lane exports every currently passing external fixture, then checks
the resulting files with two independent implementations:

1. Microsoft Open XML SDK 3.5.1 validates the OPC/SpreadsheetML package and
   schema. The version is locked by `tools/openxml-validator/packages.lock.json`.
2. LibreOffice runs headlessly, opens and resaves every file, after which msheet
   reimports the output and checks the original normalized expectations.

Prerequisites are .NET SDK 8 or newer and a `soffice` executable. Override the
binary paths with `DOTNET_BIN` and `SOFFICE_BIN`. NuGet restore needs network
access only when the locked validator dependency is not already cached; the
XLSX fixtures themselves are always local.

The first run of this lane found that ExcelJS emitted `CT_Font` children in an
order accepted by tolerant spreadsheet applications but rejected by the Open
XML schema. The workbook adapter now repairs that narrowly bounded serializer
defect at the export boundary, and a fast unit regression test protects the
ordering even when the external tools are unavailable.

### First-party codec lanes

The normal workbook test command also runs a first-party corpus ratchet over
the same pinned files. It independently checks the currently supported core
and everyday slice, including workbook/local names, worksheet filter ranges,
table relationships and bounds, standard totals, custom total formulas,
Apache POI differential-style rules, and LibreOffice two/three-color scales.
It also promotes the LibreOffice Office-2010 x14 validation fixture, preserving
all four list rules while warning when static `INDIRECT` expressions are
flattened to their currently resolved named ranges. The Apache POI various-data
fixture additionally ratchets its relationship-backed cell hyperlink target
and two legacy notes with their original authors and exact multiline text. The
LibreOffice page-scale fixture now ratchets its original 90% worksheet scaling
through the first-party reader.

The generated first-party package has a separate local external gate:

```sh
npm --workspace @msheet/workbook run test:xlsx:first-party-external
```

Microsoft Open XML SDK validates the generated schema and relationship graph.
LibreOffice then opens and resaves a workbook containing styles, formulas,
dynamic arrays, defined names, a table with a totals row, and a standalone
filter region plus conditional-format differential styles and a color scale;
the first-party reader rechecks those normalized semantics. The same generated
package includes direct workbook MRU custom colors, so Microsoft Open XML SDK
validates their `styles.xml` schema placement. LibreOffice accepts the package
but removes this UI-history-only palette on resave, so preservation is pinned by
the direct codec tests rather than attributed to LibreOffice.
The same gate validates a separate workbook containing standard numeric and
cross-sheet x14 list validation, then checks the LibreOffice-resaved rules.
Another generated workbook covers external relationship targets plus internal
worksheet-range and named-range hyperlink locations through both validators.
A generated legacy-notes workbook likewise passes SDK validation and preserves
distinct authors and multiline Unicode text through LibreOffice resave,
including a note attached to an otherwise empty cell.
A generated Office 2019 threaded-comment workbook covers person identities,
root/reply hierarchy, mentions, timestamps, and resolved state. Microsoft Open
XML SDK validates its person/thread parts, content types, relationships, and
schema. LibreOffice opens and resaves the workbook without losing ordinary cell
content, but removes the threaded-comment parts; direct codec round trips pin
semantic preservation rather than attributing it to LibreOffice.
A generated print workbook passes both consumers while preserving orientation,
paper and margins, fit scaling, gridlines/headings, multiple print areas,
repeating rows/columns, manual row/column breaks, and supported header/footer
fields. The reader explicitly tolerates LibreOffice's semantically identical,
reordered duplicate `_xlnm.Print_Titles` records while rejecting conflicts.
A generated protection workbook also passes both consumers while preserving
positive worksheet permissions, an open multi-cell editable range, an unlocked
input cell, and a locked hidden-formula cell. Password verifiers have focused
round-trip tests; the external workbook stays passwordless so the gate never
confuses edit protection with file security.
A generated chart workbook covers column, bar, line, area, pie, doughnut, and
scatter chart parts; worksheet/drawing/chart relationship graphs; range and
series formulas; titles, legends, axes, and cell-relative anchors. Its line
chart additionally exercises direct-RGB chart/plot/series/point styling,
line width and dash, markers, styled and formatted data labels, title/legend
typography, and detailed date/logarithmic primary axes. Its column, bar, area,
and scatter charts cover vertical and horizontal combinations, same-type
secondary series, a secondary scatter overlay, dual-axis scatter, global
series ordering, and detailed secondary axes. Microsoft Open XML SDK validates
all generated parts, including formula-linked `strCache` and `numCache`
snapshots and a workbook-theme-linked series color with a DrawingML tint
transform, system and preset colors, luminance modulation/offset, plus gradient
and percentage-pattern fills. LibreOffice opens and
resaves the workbook while the
first-party reader recovers all seven base chart families plus the supported
normalized combo, axis, and style semantics. LibreOffice normalizes the
explicit title-overlay placement flag and horizontal bar/line secondary-axis
placement; the exact first-party codec tests pin msheet's durable forms.
Focused cache tests cover sparse points, number formats, cached formula results,
stale-cache regeneration, and atomic rejection of malformed cache structures.
The external gate also imports a generated local-range PivotTable fixture and
exports it through the first-party writer before Microsoft Open XML SDK
validation. This covers workbook/worksheet/PivotTable/PivotCache/cache-record
relationships plus regenerated shared items, records, and materialized report
cells. The SDK gate also validates first-party manual, numeric, and multi-level
date-grouping workbooks, including source/generated cache fields, parent/base
links, range properties, group items, and discrete maps. A separate advanced
report validates label, measure-value, and top/bottom count filters plus a
measure-bound `autoSortScope`. LibreOffice opens and
resaves the ordinary and manually grouped outputs; the reader restores the
durable report and manual group membership before recomputing from source
cells. Its generated grouping-field caption normalization is pinned explicitly.
LibreOffice also opens the advanced report but drops its advanced filters and
value sort on resave; that consumer-specific normalization is pinned explicitly.
The generated PivotChart workbook adds a native chart-space `pivotSource`,
regenerated series formulas, and the complete PivotTable/PivotCache graph to the
Microsoft SDK gate. Exact tests prove that redirected chart formulas do not
override PivotTable identity. LibreOffice currently retains the PivotTable but
removes the PivotChart on resave, and that loss is pinned explicitly.
Focused tests cover range/table sources, shared caches, multiple measures,
report/axis filters, deterministic archives, all three grouping kinds, and
advanced filters and value sorts on ordinary or grouped axes. Unsupported
filter families flatten safely; malformed relationship, filter/measure
reference, record-count, and discrete-map structures fail atomically.
Focused chart-color tests cover scheme aliases, system fallbacks, the standard
preset-color vocabulary, concrete RGB normalization, tint/shade and luminance
transforms, source-link warnings, percent-sign syntax, and malformed values.
Focused advanced-fill tests cover gradient midpoint interpolation, alpha
interpolation, percentage-pattern blending, deterministic solid re-export, and
malformed gradient-stop bounds.
The same external lane validates a generated shape-only worksheet drawing with
Microsoft Open XML SDK. LibreOffice opens and resaves that workbook; the
first-party reader then returns a fresh transient round-trip envelope, and an
exact package assertion proves the normalized drawing XML remains byte-identical
through the following first-party export. Focused tests separately pin exact
drawing, relationship, and reachable-media bytes, explicit envelope opt-out,
forged-token rejection, and same-sheet semantic chart/image invalidation.
The external lane also validates a generated unsupported radar-chart package,
then sends it through LibreOffice and proves its normalized chart part can be
re-enveloped and copied byte-for-byte. Focused tests cover wholly unsupported
charts, linked images, unsupported embedded media, and a mixed line/radar layer
that intentionally receives no envelope.
Active worksheet/table filter predicates and sort definitions remain outside
this slice and are covered by focused warning tests instead.

## Adding or promoting a fixture

1. Choose a workbook with a real upstream assertion, not just an arbitrary
   sample file.
2. Vendor it under the source-specific corpus directory and update provenance.
3. Add its full SHA-256 digest and normalized expectations to the manifest.
4. Run the corpus lane and record only independently verified import or export
   gaps in the corresponding exact ratchet.
5. A fixture with empty import and round-trip ratchets is included in the
   external consumer lane automatically.
6. When implementation closes a gap, remove the exact ratchet key and rerun
   both lanes.

The next corpus expansion should deepen the Excel and Google Sheets lanes with
formula, date-system, table, validation, and style-specific exports while
keeping every fixture small and assertion-backed.
