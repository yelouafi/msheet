# @msheet/msheet-format

Lossless native `.msheet` serialization of authored inputs and semantic replay state.
The package owns the gzip-compressed version-5 UTF-8 JSON envelope and delegates
semantic validation and recalculation to the runtime. Versions 0–4 are unsupported;
there is no migration reader.

The package root exports `RuntimeMsheetFormatAdapter` for the generic byte-oriented
adapter contract, `exportRuntimeMsheet`, format constants and typed errors.
The `/runtime` entry exposes the same current adapter; `/runtime-export` is the
export-only worker entry. Construct the adapter with an options object (use
`{}` for defaults), then await `export(document)` or `import(bytes)`.

For native opening, `prepareImport(bytes)` validates authored inputs and replay state,
recalculates once, and returns an opaque prepared load with report and settings.
`exportPrepared(prepared)` streams canonical inputs before adoption, without another
calculation or expanded document arrays. Runtime/session adoption consumes the load
once with its captured host functions, arithmetic and limits. Startup and library
duplication use this path. Generic `import(bytes)` materializes the reconstructed
canonical `WorkbookDocument` for callers that require the adapter's document contract.

Export of committed snapshot documents encodes without recalculation. Untrusted
full-document callers still undergo strict saved-result validation; the strict
`WorkbookDocument` oracle remains independent of native replay. Prepared export
projects detached authored pages from the sealed runtime blocks and streams
formula evaluations, reading spill extents from the runtime index. It never
expands common authored graphs or iterates calculated cell values. Ordinary
committed-document and worker exports still materialize document arrays, then
group those authored records by column/band and capture one bounded page at a
time into the same canonical wire format, without constructing a temporary
runtime store. Both
paths share byte caps and compression. Formula/evaluation agreement still
allocates and sorts formula coordinates; evaluation replay still expands its
records separately.

The separate `/clipboard` entry owns the versioned workbook clipboard envelope
(`application/x-msheet-ranges+json`), bound to its companion plain text. The
earlier `application/x-msheet` wire format was removed before release (2026-10).

Browser file selection, downloads, and local persistence remain app-owned.

Native v5 keeps `{format, version, document}` and uses `application/vnd.msheet`.
Its document contains workbook metadata, authored sheets and replay inputs.
Authored cells use runtime-owned version-1 pages: each column/64-row band has
low/high occupancy masks and either a sparse record page (fewer than eight
occupied cells) or a packed graph page. Sparse records containing admitted own
undefined properties use the same graph wire to preserve property presence;
import still returns these pages to ordinary reference-backed storage. Packed pages reference a sheet-wide
intern table of data-only graph templates with numeric/text parameter channels
and explicit starts when slot sizes differ. Templates encode undefined fields
and graph references; no private storage root, identity cache, executable code,
compiled formula or derived index is serialized. Canonical property, node and
channel ordering gives identical ordinary-document and prepared-reader bytes.

The runtime checks all page structure before interpreting content: coordinates,
masks/populations, duplicate bands, template topology/references, channel domains,
lengths and starts. Common bare formulas and ordinary literal/source descriptors
are validated through shared domain checks and adopted into owned private
channels without expanding, capturing or repacking authored graphs. Rich cells
use the complete existing authored decoder and codec, bounded to one 64-cell
page. Both paths feed the ordinary directory, cross-owner validation and
calculation transaction. Formula evaluations keep coordinate runs and indexes
into `{time, timeZoneOffsetMinutes, randomSeed}` tables (offset = local − UTC minutes at capture), preserving each
formula's evaluation history and the local calendar it was evaluated in.

Exact literal inputs, precision, source descriptors, original A1 formula spelling,
error messages and authored metadata are retained. Native files contain no calculated cell records, duplicate literal
results, spill children or derived Pivot fields/results/layout. Replay retains the
global evaluation/semantics stamp, automatic row heights, per-filter hidden-row
snapshots, explicit spill-anchor coordinates/extents, and every Pivot's sourceSnapshot,
definitionSnapshot, locale, sourceRevision and resultRevision, including automatic
captures and distinct sibling manual captures.

The runtime validates owners, coordinates, catalogs, captures and formula evaluation
pairing before a prepared load can escape. Unknown and removed wire fields reject.
Malformed claim dimensions/coordinates or non-formula owners reject; overlapping,
out-of-grid or over-limit rectangles follow the existing claim policy: drop the
claims and report `droppedClaimCells`, then recalculate. Native reports set
`resultsCompared:false`; zero changed-cell/Pivot/filter counts make no saved-output
agreement claim. Resource errors and semantics changes remain reported. Host
`resultAgreement` applies to full documents, not native inputs with no saved outputs.
Native blank literal caches normalize to absence; authored cells and public blank
reads retain their meaning. Lossless replay assumes the same host environment/limits.

Native envelope/replay structure and runtime page structure are checked before
semantic publication. The generic column module has no runtime/core dependency. Compression streams readers/writers concurrently;
import accepts gzip only and aborts decompression at its document cap. There is no
production saved-result comparison or round-trip self-check.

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
small workbooks as readable `golden-corpus/*.results.json` and native v5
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
