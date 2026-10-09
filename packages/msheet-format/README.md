# @msheet/msheet-format

Lossless native `.msheet` serialization for the current `WorkbookDocument`.
The package owns the version-2 JSON envelope and semantic validation. Historical
native versions 0 and 1 are unsupported.

The package root exports `RuntimeMsheetFormatAdapter` for the generic byte-oriented
adapter contract, `exportRuntimeMsheet`, format constants and typed errors.
The `/runtime` entry exposes the same current adapter; `/runtime-export` is the
export-only worker entry. Construct the adapter with an options object (use
`{}` for defaults), then await `export(document)` or `import(bytes)`.

The separate `/clipboard` entry owns the versioned workbook clipboard envelope
(`application/x-msheet-ranges+json`), bound to its companion plain text. The
earlier `application/x-msheet` wire format was removed before release (2026-10).

Browser file selection, downloads, and local persistence remain app-owned.
