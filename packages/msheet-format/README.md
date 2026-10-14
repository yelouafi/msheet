# @msheet/msheet-format

Lossless native `.msheet` serialization for the current `WorkbookDocument`.
The package owns the gzip-compressed version-3 UTF-8 JSON envelope and semantic
validation.
Historical native versions 0, 1 and 2 are unsupported.

The package root exports `RuntimeMsheetFormatAdapter` for the generic byte-oriented
adapter contract, `exportRuntimeMsheet`, format constants and typed errors.
The `/runtime` entry exposes the same current adapter; `/runtime-export` is the
export-only worker entry. Construct the adapter with an options object (use
`{}` for defaults), then await `export(document)` or `import(bytes)`.

For native opening, `prepareImport(bytes)` performs the same complete runtime
semantic validation and reconstruction, returning an opaque prepared load plus
its report and settings. `exportPrepared(prepared)` writes canonical recomputed
bytes before the load is consumed, without repeating reconstruction. The runtime
or session prepared-load constructor adopts it once with its captured host
functions, arithmetic and limits. Startup can adopt directly without producing
another document or rewriting the stored bytes. Ordinary `import` and `export`
retain their document-based validation contracts.

Strict export and prepared export encode reusable canonical runtime records
directly into the existing v3 columns. They do not expand a second complete
`WorkbookDocument`. All authored columns precede result columns, preserving error
intern order and exact file output. Compact authored-column cursors check literal
cache tags and formula evaluation pairing without retaining a map of every cell.
The ordinary document encoder keeps its order-preserving array contract for
workers; both paths share the wire mapping, JSON checks, byte caps and compression.

The separate `/clipboard` entry owns the versioned workbook clipboard envelope
(`application/x-msheet-ranges+json`), bound to its companion plain text. The
earlier `application/x-msheet` wire format was removed before release (2026-10).

Browser file selection, downloads, and local persistence remain app-owned.

Native v3 keeps `{format, version, document}` and uses `application/vnd.msheet`.
Its document contains plain workbook metadata, sheets, retained results and an error table.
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
is native-adapter specific. Wire structure is checked before mandatory runtime semantic validation and
reconstruction. Compression uses concurrent
writers and readers on CompressionStream / DecompressionStream, without Blob.stream() or a library. Import accepts gzip
only and aborts decompression as soon as its document cap is exceeded. There
is no migration reader or production round-trip self-check.

The compressed file cap (`maxFileBytes`) is 64 MiB by default; the decompressed
JSON cap (`maxDocumentBytes`) is 256 MiB. Export checks JSON before compression
and compressed bytes afterwards; import checks file size before decompression.
The exported constants are `NATIVE_WORKBOOK_MAX_FILE_BYTES` and
`NATIVE_WORKBOOK_MAX_DOCUMENT_BYTES`. Both cap failures report `too-large`;
invalid gzip reports `invalid-compression`, and invalid UTF-8 JSON reports
`invalid-json`. Browser storage requires IndexedDB and stores tight Uint8Array
copies of opaque native bytes; there is no localStorage fallback. Clipboard
envelopes remain JSON text: clipboard compression is an explicit non-goal.

S2's command-built 50,000-cell profiles must fit at most 32 B/cell for a ten-column mix (six numbers, two texts, two formulas)
and 56 B/cell for all formulas. These JSON ceilings remain asserted on
decompressed bytes. Compressed ceilings are 6 B/cell for the typical profile and
9.5 B/cell for all formulas. They are not a proof of one-million-cell capacity (S3). Large non-cell payloads, including
manual Pivot source snapshots and automatic row metadata, are not compacted
in M1. An over-cap save fails loudly; the successful edit remains committed
and the host can report the save failure and allow retry.

## Golden calculation corpus

The command generators in `src/__tests__/helpers/corpus-workbooks.ts` freeze
small workbooks as readable `golden-corpus/*.results.json` and native v3
`*.msheet.json` envelopes. Clock and random inputs are pinned for every command;
tests pin UTC and generators use the workbook locale `en-US` with canonical
function language. `limits` records host overrides (an empty object uses host
defaults). Gzip is produced in memory during tests, never committed.

When calculation behavior changes, bump `CALCULATION_SEMANTICS_VERSION` in
workbook-runtime in the same change, then run
`npm --workspace @msheet/msheet-format run corpus:regenerate`. Review each
changed address, value and error message in the results diff before accepting
it. Name the affected cell families and reason in the eventual commit. Never
hand-edit the corpus files. If the change is not exhibited by a corpus cell, add
such a cell to its command generator before bumping.

Regeneration validates all workbooks before writing and refuses incomplete
native/results pairs. Changing or removing existing results under the same stamp
refuses; adding cell addresses and filtered visibility for wholly new rows is
allowed. A bump without changed results refuses with
“add a corpus cell that exhibits this change”. With unchanged results and stamp,
a format-only change writes only native envelopes and preserves results bytes.
Projection comparisons ignore object-key order, including inside arrays. Pivot
number formats and styles stay in native envelopes but are excluded from semantic
projections; removing those metadata fields regenerates the projection shape
without changing the calculation stamp.
Added addresses are safe because projection throws `Missing corpus intent` for
any address without a matching generator intent. Dormant intents are forbidden:
every intent key must project an address, as the corpus tests assert. An engine
change therefore cannot silently fill a pre-authorized empty address.
`verify:change` compares working-tree fixtures with HEAD, then checks every commit
touching the corpus in `base..HEAD` against its first parent. The range base comes
from `scripts/changed-files.mjs` (upstream merge-base, otherwise HEAD, or `--base`).
Every comparison uses the regeneration planner with the fixtures' recorded
stamps and rejects disappeared fixture pairs. This catches committed hand edits
even when the upstream base predates the corpus or later commits restore the
fixtures. New workbooks absent in the comparison's parent remain allowed.
Repeating regeneration is idempotent. The normal suite checks recompute reports
(including literal resource-error counts), strict gzip import, exact native
re-export, public-read projections, current stamps and generator replay of both
the projection and the exact native envelope. The
rich encoding oracle also retains its independent literal RAND assertion.
