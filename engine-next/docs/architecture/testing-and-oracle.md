# Testing and Oracle Strategy

Status: normative architecture detail

Read [`../../NORTH_STAR.md`](../../NORTH_STAR.md) first. This document owns the
slow oracle, differential properties, generated sequences, diagnostics, and
external compatibility evidence.

## Testing Strategy

### Slow oracle

`msheet-next-testkit` contains a deliberately simple reference implementation
that:

- uses straightforward sparse storage;
- rebuilds all formula programs;
- rebuilds all dependencies;
- recalculates every formula;
- applies structural edits directly and clearly;
- favors inspectability over performance.

The oracle is an architectural component, not temporary test scaffolding.

The implemented oracle covers sheet lifecycle, sparse typed literals,
reference-free formulas, direct cell references, direct-cell defined names, and
deterministic occurrence-keyed `RAND`, full dependency rebuilding,
full scalar recalculation, and atomic candidate copying. Fixed seeded command
sequences differentially check production results, failures, identities, names,
sheet order, canonical cell content, dependencies, cycles, and calculation
results. The oracle independently reproduces the specified
formula subset validation, formula-entry binding, reference inspection,
rebuild-time target resolution, scalar evaluation and coercion, and random-key
derivation without calling production semantic services. A source audit
prevents the testkit oracle from importing or
calling those production paths. Generated formula sequences include volatile
formulas and recalculation with explicit epochs. Focused contracts verify that
unrelated random occurrences do not shift an existing result.

The implemented oracle also covers whole-row and whole-column insertion and
deletion, bounded downward and rightward cell insertion, bounded upward and
leftward cell deletion, and same- or cross-sheet rectangular range move
independently. Seeded mixed sequences eagerly move or remove sparse cells,
transform formula anchors and direct targets, retarget or invalidate
defined-name targets, rebuild dependencies, and recalculate. Bounded sequences
vary lane position, width, height, start row or column, shift count, formula
placement, and command order. Range-move sequences vary source and destination
worksheet, rectangle shape, overlap, destination overwrite, and contextual-name
placement. Focused production contracts separately cover retained spill-claim
movement, removal, and split-footprint rejection because the current public
formula subset cannot produce arrays end to end.

Focused engine contracts additionally cover exact retained-version undo/redo,
calculation-epoch restoration, foreign-version rejection, stale restoration,
runtime-revision ABA protection, and allocator non-reuse after branching from
undo. Restoration itself reuses the retained immutable graph and therefore has
no alternate calculation algorithm for the eager oracle to reproduce.

Focused production contracts feed precomputed array results into the snapshot
projection boundary. They cover visible row-major values, anchor ownership,
canonical blockers, coordinate overflow, incumbent overlap arbitration and
blocker lifecycle, footprint-only and claim-order-only change reporting,
snapshot-to-candidate claim seeding, ordered spill-child writes and clears,
empty-seed address-order initialization, exact retained restoration, and old-
version isolation. Equal current outputs and footprints are explicitly tested
to retain different precedence and produce different later overlap winners.

The active Phase 1 formula subset remains scalar-producing, so no valid public
formula command can yet publish a newly evaluated array result. A complete
prepare/rebuild/publish transaction with array-producing formulas therefore
cannot be exercised without adding out-of-scope formula behavior, a test-only
production evaluator, or a fixture that falsely claims the scalar evaluator
produced an array. Phase 1 instead uses canonical formula anchors with
precomputed arrays only at the existing calculation-snapshot boundary, and
separately covers every currently real path: snapshot seed extraction,
candidate preparation and command mutation, deterministic projection,
`ChangeSet::between`, restoration publication, and retained-version isolation.
Generated command sequences do not yet require an independent array-function or
spill-dependency oracle.

### Required differential properties

At minimum, differential properties establish that:

- incremental calculation equals full rebuild for the same canonical workbook,
  epoch, and captured spill-claim seed;
- optimized storage equals naive storage;
- a command batch equals its specified command sequence;
- command followed by undo restores the exact original version;
- redo after undo restores the exact edited version;
- parsing, printing, and reparsing preserve parsed formula semantics;
- formula serialization and loading preserve stored formula meaning;
- saving and loading preserve canonical state;
- deterministic printing is a pure read of stored meaning and one exact
  workbook snapshot;
- printed formula text reflects that snapshot's current display names without
  rewriting canonical formula cells;
- printing equivalent stored meaning repeatedly produces identical text;
- resolved dependencies equal dependencies rebuilt from stored formula meaning;
- semantic dependency queries equal the dependencies implied by formula IR and
  address;
- equal formula meaning evaluated at different addresses equals independent direct
  stored-tree evaluation;
- every published calculation snapshot belongs to its published canonical
  version;
- stale asynchronous or versioned work cannot publish.

Focused generated properties also cover:

- different formula-language spellings parse to the same parsed formula where
  the compatibility contract declares them equivalent;
- deterministic formula text reflects semantic identity rename in the new
  snapshot while retained versions continue printing their retained names;
- editing one formula cell cannot change another formula cell;
- unqualified cell references use the formula address's sheet;
- explicit sheet references survive rename through `SheetId`;
- worksheet-scoped names shadow workbook-scoped names only where applicable;
- explicit missing or deleted names never rebind after same-spelling creation;
- contextual names may bind, shadow, or fall back after definition lifecycle
  commands;
- missing sheet names become broken once and never auto-rebind;
- deletion followed by same-name recreation does not retarget old formulas;
- rename preserves stable target identity and affects only derived formula text;
- ordered batches resolve names against the candidate state visible at the
  formula command;
- a reference value cannot read through a foreign runtime identity;
- cyclic SCCs produce cycle values without preventing unrelated evaluation;
- repeated writes in a batch produce one deterministic final change entry.
- retaining an old version while executing arbitrary command sequences never
  changes any value observable through the old handle;
- sealing consumes draft ownership and the public crate API offers no path from
  a published version to mutable semantic state;
- Wasm handles cannot cross runtimes, outlive release, or resolve to a reused
  generation;
- mutating a disposable Wasm output buffer cannot change workbook answers.

### Generated command sequences

Seeded generators should eventually cover:

- add, rename, reorder, and delete sheet;
- set typed literal or parsed formula;
- clear cell;
- define, rename, and delete name;
- insert/delete rows and columns;
- insert/delete bounded cell lanes;
- copy and move range;
- undo and redo;
- recalculate with a new epoch;
- serialize and reload canonical state.

Every failure prints the seed, minimized sequence, semantic version, and
calculation epoch.

### External compatibility evidence

Excel and LibreOffice fixtures validate claimed external behavior. The current
engine may be used as a differential source only for behavior already known to
be correct. Current behavior is never automatically the oracle.

Range-move compatibility includes a repeatable native cut/paste matrix against
Excel desktop. It covers ordinary overwrite, same-sheet overlap, blank payload,
cross-sheet transfer, formula references, defined names, source spill children,
source spill anchors, and destination spill anchors and children. The committed
contracts encode the resulting owner and target rules independently of the
external application.
