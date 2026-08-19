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

These run the format-native reader/writer tests, semantic adapter tests, pinned
corpus lane, and detailed corpus assertions. They are offline and part of the
normal repository test command.

### Pinned corpus

```sh
npm run test:xlsx:corpus
```

The corpus contains 19 SHA-256-pinned workbooks:

- 14 from LibreOffice Calc's XLSX regression suite;
- four Excel/Excel Online files vendored from Apache POI's XSSF regression
  suite; and
- one direct XLSX export of Google's official Sheets API sample workbook.

The manifest declares normalized expectations for cells, formulas, borders,
dimensions, visibility, panes, names, tables, filters, conditional formats,
validation, print scaling, links, notes, and compatibility warnings. Every
fixture passes its import contract. Every fixture also runs export/reimport;
one Excel Online column-width conversion is retained as an exact export-only
ratchet.

Known gaps are exact check-key lists, never skipped tests. A regression, a gap
whose behavior changes, and a fixed gap all fail until the manifest is reviewed
and intentionally updated. The manifest lives at
`packages/workbook-xlsx/src/__tests__/xlsx-corpus-manifest.ts`; each source directory
contains provenance beside its binaries.

### External consumers

```sh
npm run test:xlsx:external
```

This single slower command runs both external suites:

1. Corpus exports with no known round-trip gap are validated by Microsoft Open
   XML SDK 3.5.1, opened and resaved by LibreOffice, then reimported and checked
   against the original semantic expectations.
2. Generated feature workbooks exercise styles, formulas, arrays, names,
   tables, filters, conditional formats, validation, hyperlinks, legacy notes,
   threaded comments, print settings, protection, images, chart families and
   combinations, PivotTables, grouping, advanced filters/sorts, and
   PivotCharts through the same consumers.

Prerequisites are .NET SDK 8 or newer and a `soffice` executable. Override
their paths with `DOTNET_BIN` and `SOFFICE_BIN`. The Open XML SDK version is
locked in `tools/openxml-validator/packages.lock.json`; network access is only
needed if that dependency is not cached.

The feature suite distinguishes consumer normalization from codec loss. For
example, LibreOffice may normalize some chart-axis placement, remove threaded
comments or PivotCharts, or drop UI-history palette data. Those behaviors are
pinned only where the independent consumer actually owns the change; focused
codec tests retain the authoritative msheet contract.

## Fixture policy

To add or promote a fixture:

1. Choose a small workbook backed by a real upstream assertion.
2. Vendor it in the source-specific corpus directory and record provenance.
3. Add its complete SHA-256 digest and normalized expectations to the manifest.
4. Record only independently verified gaps in the exact import or round-trip
   ratchet.
5. Run the canonical suite and the external-consumer lane.
6. When a gap closes, remove its key intentionally and rerun both lanes.

The corpus should grow by semantic risk, especially additional Excel and
Google Sheets formula, date-system, table, validation, drawing, and style
cases. It should not become a collection of unasserted sample files.
