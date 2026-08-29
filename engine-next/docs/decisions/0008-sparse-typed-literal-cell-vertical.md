# Decision 0008: Sparse Typed-Literal Cell Vertical

Date: 2026-08-25

Status: accepted

## Context

The sheet lifecycle vertical proved typed commands and atomic publication, but
worksheets had no canonical cell content and calculation snapshots contained
only an epoch. Formula work needs a proven positional cell command, storage,
calculation, and change path before dependency or evaluation machinery is
introduced.

The first cell representation should expose the required empty-value semantics
without committing to an optimized persistent store before representative
benchmarks exist.

## Decision

Each worksheet owns a sparse ordered map from `CellCoordinate` to
`CellContent`. The current content algebra contains typed `ScalarValue`
literals. Absence from the map means no canonical content. A stored
`ScalarValue::Blank` is an authored blank, and `ScalarValue::Text("")` is empty
text; neither is equivalent to absence. Formatting without content remains a
future, separate canonical feature.

`SetCellLiteral` and `ClearCell` target a `CellAddress` and validate its stable
`SheetId` before mutation. `ClearCell` removes the map entry. Ordered batches
apply these commands to one evolving private candidate and calculate only after
every command succeeds.

The eager calculation path rebuilds a sparse result map for the candidate.
Each literal result equals its canonical typed value and the snapshot records
the exact candidate version identity and epoch.

Cell change entries compare the base and final candidate. Repeated writes to
one address therefore produce one final `CellChanged` entry, and a sequence
that returns to the base content produces none. Cell changes use candidate
workbook order and coordinate order, after sheet lifecycle changes and before
the calculation-epoch change.

Canonical workbook clones share workbook order and immutable worksheet
storage. Editing a cell uses copy-on-write to make only the targeted worksheet
private; unaffected worksheets stay shared. The private worksheet currently
copies one straightforward sparse map. Tiles, tries, and adaptive storage are
deferred until benchmarks justify them.

The testkit eager oracle keeps an independent sparse literal map and applies
commands by copying its whole candidate. Fixed seeded sequences compare
production results, failures, canonical content, sheet state, and calculated
values with that oracle.

## Consequences

- Literal cell edits and clears use the same sealed prepare/publish path as
  sheet lifecycle commands.
- Failed cell commands and batches cannot publish partial canonical or
  calculated state.
- Retained versions keep both their old canonical literals and their matching
  old calculation results.
- A cell write no longer copies unaffected worksheet contents or workbook
  order, but it may copy all populated cells in the affected worksheet.
- Formula content, dependency indexes, SCC calculation, parsing, optimized
  cell storage, formatting, and Wasm remain later work.

## Rejected alternatives

### Treat clear as an authored blank

Rejected because absence and authored blank have distinct spreadsheet and
persistence semantics.

### Store empty text as absence

Rejected because empty text is a present text scalar and must remain observable
through calculation and future formula coercion.

### Introduce an optimized persistent cell store now

Rejected because no representative cell-store benchmark exists yet and the
eager sparse map is the required correctness baseline.
