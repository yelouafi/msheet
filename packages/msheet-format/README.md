# @msheet/msheet-format

Lossless native `.msheet` serialization for the current `WorkbookDocument`.
The package owns the version-3 UTF-8 JSON envelope and semantic validation.
Historical native versions 0, 1 and 2 are unsupported.

The package root exports `RuntimeMsheetFormatAdapter` for the generic byte-oriented
adapter contract, `exportRuntimeMsheet`, format constants and typed errors.
The `/runtime` entry exposes the same current adapter; `/runtime-export` is the
export-only worker entry. Construct the adapter with an options object (use
`{}` for defaults), then await `export(document)` or `import(bytes)`.

The separate `/clipboard` entry owns the versioned workbook clipboard envelope
(`application/x-msheet-ranges+json`), bound to its companion plain text. The
earlier `application/x-msheet` wire format was removed before release (2026-10).

Browser file selection, downloads, and local persistence remain app-owned.

Native v3 keeps `{format, version, document}` and the MIME type. Its document
contains plain workbook metadata, sheets, retained results and an error table.
Each sheet's authored cells and result cells have independent, order-preserving
coordinate runs (flat `[row, col, count]` triples), residual intern tables,
residual indexes and typed payload columns. Runs extend only along consecutive
columns in the same row. Formula evaluations use their own runs and indexes
into `{time, randomSeed}` pair tables. Other payloads remain plain JSON.

Literal values encode as JSON numbers, strings, booleans or null; errors encode
as `[errorIndex]` with optional messages retained in the error table. A result
payload `[]` means deeply equal to its authored literal. Absent results remain
absent. Authored input is derived only when it exactly equals `String(number)`,
the text itself, `TRUE`/`FALSE`, the empty string for null, or the error type;
otherwise a sparse input exception preserves it. Formula text stays in A1 form.
Residuals preserve every other field and decode into independent objects.
The generic column module has no runtime/core dependency; the document mapping
is native-adapter specific. Wire structure is checked before the mandatory
`validateWorkbookDocument` semantic validation. There is no compression or
binary encoding, migration reader, or production round-trip self-check.

The file cap is 64 MiB by default. S2's command-built 50,000-cell profiles must
fit at most 32 B/cell for a ten-column mix (six numbers, two texts, two formulas)
and 56 B/cell for all formulas. These ceilings concern cell encoding, not a
proof of one-million-cell capacity (S3). Large non-cell payloads, including
manual Pivot source snapshots and automatic row metadata, are not compacted
in M1. An over-cap save fails loudly; the successful edit remains committed
and the host can report the save failure and allow retry.
