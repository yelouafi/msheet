# XLSX Conformance Harness

Updated: 2026-08-20

The harness tests the standalone XLSX package and workbook adapter against independent
files, an independent OOXML validator, and a second spreadsheet application.
Reader/writer agreement alone is not treated as proof of interoperability.

## Local test lanes

### Canonical package and semantic suite

```sh
npm --workspace @msheet/xlsx run test
npm --workspace @msheet/workbook-xlsx run test
```

The XLSX suite owns the format-native reader/writer, pinned corpus, and detailed
corpus assertions. The workbook-XLSX suite owns only msheet mapping,
approximation/loss diagnostics, and a small external-fixture integration smoke
set. Both are offline and part of the normal repository test command.

### Cached-value parity check

Run `bun packages/workbook-xlsx/scripts/xlsx-cached-diff.ts <file.xlsx> [--json] [--samples N]`
(or the workbook-XLSX package's `diff:xlsx-cached` script) by hand to compare
ordinary, expanded shared and classic array formula cells' Excel caches with
msheet's freshly recalculated results. XLSX caches are untrusted at import;
this diagnostic never substitutes them for runtime results. It is for local,
private-file use only: the tool reads the given path, performs no uploads or
file writes, and prints only the report to stdout. Samples include workbook
text and values (default five per category; use `--samples 0` for counts only).
Date caches retain the decoder's ISO string and `date` kind rather than being
converted to serials; numeric date caches remain numbers. Two integer results
must match exactly; other numeric pairs use a relative tolerance of 1e-9.
Error-vs-value categories include the msheet error text in the key, such as
`error-vs-value:#DIV/0!`; remaining boolean or error-text differences fall under
`type-mismatch`. Unsupported formula kinds and missing expressions are counted
as skipped with reasons.

### Pinned corpus

```sh
npm run test:xlsx:corpus
```

The corpus contains 19 SHA-256-pinned workbooks:

- 14 from LibreOffice Calc's XLSX regression suite;
- four Excel/Excel Online files vendored from Apache POI's XSSF regression
  suite; and
- one direct XLSX export of Google's official Sheets API sample workbook.

The manifest declares normalized format-native expectations for cells,
formulas, styles, date systems, borders, dimensions, visibility, panes, names,
tables, filters, conditional formats, validation, print scaling, links, notes,
and reader warnings. Every fixture passes its direct `readXlsx` contract and
then survives `writeXlsx`/`readXlsx` without a known corpus gap.

Known gaps are exact check-key lists, never skipped tests. A regression, a gap
whose behavior changes, and a fixed gap all fail until the manifest is reviewed
and intentionally updated. The manifest lives at
`packages/xlsx/external-tests/xlsx-corpus-manifest.ts`; the binaries and their
source-specific provenance live under `packages/xlsx/test-data/xlsx-corpus`.

### External consumers

```sh
npm run test:xlsx:external
```

This single slower command runs both external suites:

1. Standalone corpus exports produced directly by `writeXlsx` are validated by
   Microsoft Open XML SDK 3.5.1, opened and resaved by LibreOffice, then
   reimported with `readXlsx` and checked against the original expectations.
2. Adapter-generated feature workbooks exercise styles, formulas, arrays, names,
   tables, filters, conditional formats, validation, hyperlinks, legacy notes,
   threaded comments, print settings, protection, images, chart families and
   combinations, PivotTables, grouping, advanced filters/sorts, and
   PivotCharts through the same consumers.

Prerequisites are .NET SDK 8 or newer and a `soffice` executable. Override
their paths with `DOTNET_BIN` and `SOFFICE_BIN`. The Open XML SDK version is
locked in `tools/openxml-validator/packages.lock.json`; network access is only
needed if that dependency is not cached.

The first suite is the reusable library guarantee and has no workbook-engine
dependency. The second is a composed adapter integration guarantee. The
feature suite distinguishes consumer normalization from codec loss. For
example, LibreOffice may normalize some chart-axis placement, remove threaded
comments or PivotCharts, or drop UI-history palette data. Those behaviors are
pinned only where the independent consumer actually owns the change; focused
codec tests retain the authoritative msheet contract.

The direct corpus currently pins three LibreOffice-only resave changes: two of
four x14 list validations remain, a locale-qualified date display format is
rewritten equivalently, and a hidden column's stored width is normalized. All
three remain lossless through `writeXlsx`/`readXlsx` without LibreOffice in the
middle.

## Excel acceptance

The orchestrator-run real-Excel open check (`scripts/excel-probe.mjs` style)
on Excel 16.113.3 for Mac, 2026-10-12, caught repair prompts that the Open XML SDK
did not: relationship namespaces declared on child sheet elements, incompatible
dynamic-array metadata, and non-classic cached formula errors. The bisection
opened cleanly after root namespace placement, Excel-form metadata, and omission
of those error caches. Schema validation alone does not establish Excel acceptance;
a real-Excel open check complements the automated lanes.

## Fixture policy

To add or promote a fixture:

1. Choose a small workbook backed by a real upstream assertion.
2. Vendor it in `packages/xlsx/test-data/xlsx-corpus/<source>` and record provenance.
3. Add its complete SHA-256 digest and normalized expectations to the manifest.
4. Record only independently verified gaps in the exact import or round-trip
   ratchet.
5. Run the canonical suite and the external-consumer lane.
6. When a gap closes, remove its key intentionally and rerun both lanes.

The corpus should grow by semantic risk, especially additional Excel and
Google Sheets formula, date-system, table, validation, drawing, and style
cases. It should not become a collection of unasserted sample files.
