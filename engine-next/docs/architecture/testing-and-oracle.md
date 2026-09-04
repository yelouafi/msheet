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
reference-free formulas, direct cell references, direct-cell defined names,
deterministic occurrence-keyed `RAND`, and the scalar `ABS`, `SIGN`, `SQRT`,
`ROUND`, `INT`, `TRUNC`, `MOD`, `POWER`, `PI`, `EXP`, `LN`, `LOG10`, and `LOG`
families, plus bounded range resolution and the origin-sensitive `SUM`,
`COUNT`, `COUNTA`, `MIN`, `MAX`, and `AVERAGE` aggregate family, full dependency
rebuilding, exact-mode `MATCH`, full scalar recalculation, and atomic
candidate copying. Fixed seeded command
sequences differentially check production results, failures, identities, names,
sheet order, canonical cell content, dependencies, cycles, and calculation
results. The oracle independently reproduces the specified
formula subset validation, formula-entry binding, reference inspection,
rebuild-time target resolution, scalar evaluation and coercion, migrated scalar
function evaluation, and random-key derivation without calling production
semantic services. A source audit
prevents the testkit oracle from importing or
calling those production paths. Generated formula sequences include volatile
formulas and recalculation with explicit epochs. Focused contracts verify that
unrelated random occurrences do not shift an existing result.

The range oracle deliberately expands bounded descriptors into exact addresses
and eagerly collects values tagged as direct or referenced because it is small
and inspectable; production retains one descriptor and streams sparse values.
Focused differential coverage compares sparse million-row meaning with only
populated values and verifies origin-sensitive coercion and error rules. Seeded
mixed structural sequences compare
independently transformed ranges, canonical content, calculation, and exact
dependency meaning across whole-axis edits, bounded lane edits, move, and copy.
Production contracts separately assert descriptor retention, range cycles, and
typed rejection of edits that would split one rectangle.

The implemented oracle also covers whole-row and whole-column insertion and
deletion, bounded downward and rightward cell insertion, bounded upward and
leftward cell deletion, and same- or cross-sheet rectangular range move and
copy independently. Seeded mixed sequences eagerly move, copy, or remove sparse
cells, transform formula anchors and direct targets where the command requires,
provision copied local names, rebuild dependencies, and recalculate. Bounded
sequences vary lane position, width, height, start row or column, shift count,
formula placement, and command order. Range sequences vary source and
destination worksheet, rectangle shape, overlap, destination overwrite, and
contextual-name placement or conflict resolution. Focused production contracts
separately cover retained spill-claim movement and removal, edit-specific
split-footprint rejection, and range move/copy owner semantics because the
current public formula subset cannot produce arrays end to end.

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

Range-copy compatibility uses the same matrix through Excel's native range-copy
command. It additionally covers relative formula rebasing and cross-sheet
worksheet-local names: automatic target-local cloning when absent, the visible
use-destination conflict choice, and the rename-copied choice that creates a
workbook-scoped definition and rewrites the copied formula.

Phase 3 function compatibility has a provisional 44-case recalculation witness
in `crates/testkit/fixtures/excel/phase3-functions-16.111.3.tsv`. Microsoft
Excel desktop 16.111.3 (26080215) calculated the disposable workbook on
2026-08-30 with automatic calculation and the 1900 date system. The run exposed
three corrected contracts: `POWER(0,-1)` returns `#DIV/0!`, `LOG(100,)` returns
`#NUM!`, and `SUM()` returns zero. It also confirms Excel's numeric-text
coercion, which remains an explicit intentional divergence from the engine's
locale-neutral no-text-coercion policy. The witness is provisional because this
unactivated Excel installation repaired the repository-generated,
Open-XML-valid input workbook before calculation; a future clean licensed run
should replace or promote it.

Aggregate arity has a focused UI witness in
`crates/testkit/fixtures/excel/phase3-aggregate-arity-16.111.3.tsv`. On
2026-08-31, the five-function zero-argument workbook required Excel recovery,
while the otherwise identical one-argument control opened cleanly, retained all
five formulas, and displayed one for every result. This supports the audited
Microsoft Support 1–255 arity without treating recovered cached values as
calculation evidence.

Reference-form `INDEX` is covered by a deliberately separate bounded-selection
oracle in `crates/testkit/tests/index_reference_oracle.rs`. The oracle computes
cell, row, column, whole-source, and out-of-bounds selections without calling
the production formula evaluator, then compares both calculated values and the
exact selected cell/range dependency. The compatibility contract is anchored
to [Microsoft's `INDEX` reference-form documentation](https://support.microsoft.com/en-us/excel/functions/index-function).
Computed arrays,
multi-area `area_num`, omitted-row special cases, and dynamic-array spilling are
not claimed by this slice.

Exact-mode `MATCH` is covered by a separate positional oracle in
`crates/testkit/tests/match_exact_oracle.rs`. It expands one-dimensional vectors,
counts absent sparse positions while excluding them as match candidates,
performs an independent same-type comparison, and checks first-match positions
plus the retained full range descriptor. For text patterns, the
oracle uses a dynamic-programming wildcard implementation independent of the
production greedy matcher. Focused workbook contracts
separately cover `INDEX` composed with `MATCH`, dynamic selected-value
replacement, and lookup-range cycles. The
compatibility boundary is anchored to
[Microsoft's `MATCH` documentation](https://support.microsoft.com/en-us/excel/functions/match-function):
only explicit exact mode is claimed; approximate ordering, omitted/default
mode, and locale-sensitive comparison remain deferred.

The 25-case Microsoft Excel 16.111.3 witness in
`crates/testkit/fixtures/excel/phase3-match-exact-16.111.3.tsv` records vertical
and horizontal duplicates, blank/empty/zero distinctions, strict value types,
errors, direct cells, case folding, wildcard escapes, two-dimensional input,
and mode coercion. It corrected two claimed behaviors: blank positions count
but do not match, and fractional modes select approximate behavior rather than
truncating to exact zero. The four recorded `*`, `?`, and `~` escape cases now
match production; approximate/default modes and two-dimensional input remain
outside the slice. Text `"0"`
mode coercion remains an intentional consequence of the engine's broader
locale-neutral no-text-coercion policy. The disposable workbook opened without
repair, was fully recalculated and read through AppleScript, and closed without
saving while the pre-existing workbook remained open.

The minimal table spine is covered by black-box workbook contracts in
`crates/workbook/tests/table_foundation_contract.rs` and an independently eager
model in `crates/testkit/tests/table_reference_oracle.rs`. The oracle binds
structured references and derives data-column/current-row geometry without the
production resolver. It compares stable identities, calculated values, expanded
dependency meaning, rename/resize continuity, uniform structural translation,
header-cell/metadata synchronization, convert-to-range rewriting, bounded
data-body copy/move, and typed rejection when a transfer touches a header or
crosses a table boundary. The
black-box `table_metadata_lifecycle_contract.rs` additionally retains old
versions and verifies failed-batch atomicity.

`crates/workbook/tests/table_range_transfer_contract.rs` mirrors the four
Excel-observed copy/move directions, transfers formulas as ordinary cell
content, retains table identities and geometry, restores exact retained
versions, and verifies failed-batch atomicity. The eager oracle performs its own
data-body containment check and cell transfer before comparing canonical and
calculated results.

`table_internal_structural_contract.rs` covers whole-row expansion/shrink,
current-row meaning after relocation, whole-column identity allocation/removal,
generated headers, deleted-column `#REF!`, boundary rejection, and retained-
version isolation. The eager oracle projects the same cases independently from
absolute intervals and its own identity allocator.

The 25-case Microsoft Excel 16.111.3 witness in
`crates/testkit/fixtures/excel/phase3-table-foundation-16.111.3.tsv` confirms the
data-column/current-row boundary, stable formula meaning across table and column
rename, row-only resize, empty-table placeholder behavior, and uniform table
translation. It also establishes the next two foundation contracts: editing a
header cell renames the table-column metadata and dependent formulas, while
converting a table to an ordinary range freezes structured references as direct
cell ranges instead of invalidating them. Both contracts are implemented.

The Microsoft Excel 16.112.2 edge witness in
`crates/testkit/fixtures/excel/phase3-table-metadata-16.112.2.tsv` adds blank,
duplicate, and numeric header edits plus full-column and current-row conversion.
The oracle implements those rules and formula rewrites independently instead of
calling the production structural visitor.

Excel expands or shrinks tables for whole-row/whole-column edits inside their
footprint and permits ordinary copy/move to or from data cells. The four
witnessed whole-axis cases are implemented: rows remain positional, inserted
columns receive fresh stable identities, surviving columns retain identity, and
deleted identities do not rebind. The four witnessed data-cell copy/move cases
are also implemented with table metadata excluded from the transfer. Excel
rejected partial single-cell insertions inside a table, supporting the current
typed rejection for that narrower case. Header transfers, boundary-crossing
edits, and complete row/column removal remain deliberately bounded rather than
being presented as general Excel parity.

### Probing real Excel on macOS with AppleScript

Use AppleScript when a semantic question can be expressed through Excel's object
model. This is programmatic and repeatable, but not headless: `osascript` drives
the installed Excel application and therefore exercises Excel's own command and
calculation behavior. Prefer it to mouse/keyboard automation; use visible UI
control only when the object model cannot expose the operation or result.

Before probing:

- record the date and exact Excel version with
  `osascript -e 'tell application "Microsoft Excel" to version'`;
- list the already open workbook names with
  `osascript -e 'tell application "Microsoft Excel" to name of every workbook'`
  and treat all of them as user data;
- expect macOS to request Automation permission for the process driving Excel;
- use only newly created, disposable, unsaved workbooks;
- retain an explicit workbook reference and close exactly that workbook with
  `saving no`, including on errors;
- never issue a blanket close command or operate on a workbook that existed
  before the probe.

The minimal native move is `cut` followed by `paste worksheet ... destination`.
This invokes Excel's move semantics rather than emulating them with reads,
writes, and clears:

```applescript
tell application "Microsoft Excel"
    set wb to make new workbook
    try
        set sourceWs to active sheet of wb
        set value2 of range "B3" of sourceWs to "ordinary"
        set formula2 local of range "D2" of sourceWs to "={10;11;12}"
        calculate full rebuild

        cut (range "B3:D3" of sourceWs)
        paste worksheet sourceWs destination (range "H3" of sourceWs)
        calculate full rebuild

        -- Snapshot `string value`, `formula2`, and named-item references here.
        close wb saving no
    on error errorMessage number errorNumber
        try
            close wb saving no
        end try
        error errorMessage number errorNumber
    end try
end tell
```

The corresponding native copy is one range command; do not emulate it by
reading and writing values:

```applescript
copy range (range "B3:D3" of sourceWs) destination (range "H3" of targetWs)
```

When a copied contextual worksheet-local name conflicts with the target sheet,
Excel displays a modal choice that AppleScript does not resolve. Use visible UI
control only for that prompt: **Yes** keeps the destination definition; **No**
opens a rename dialog. Supplying a new name in the latter path rewrites the
copied formula and, in Excel 16.111.3, creates a workbook-scoped definition.
Snapshot formulas and named items after dismissing the dialog, then allow the
waiting AppleScript probe to finish and close only its disposable workbook.

For cross-sheet probes, create the required worksheet count in the disposable
workbook and pass the target worksheet to `paste worksheet`. Restore Excel's
`sheets in new workbook` preference immediately if a script temporarily changes
it. Snapshot both visible results and stored meaning: use `string value` for the
calculated display, `formula2` for formulas, and the `references` property on
each named item for defined-name targets. Iterate named items by index when
lookup by name is unreliable. To target a spill child with a defined name,
create the named item with an explicit reference string; assigning the range's
`name` property may fail for a derived child.

Formula entry is locale-sensitive. `formula2 local` plus a small dynamic-array
constant is a reliable way to create a spill without depending on localized
function names. If a function such as `SEQUENCE` produces `#NAME?` through
automation, do not treat that as evidence about move semantics; use an array
constant or first settle the formula-language boundary separately.

Every compatibility run should use a matrix, not a single anecdote. Include the
ordinary baseline, overlap, blank payload, same- and cross-sheet movement,
source and destination references, direct defined names, source spill child,
source spill anchor, destination spill child, and destination spill anchor.
After the run, verify that only the pre-existing workbooks remain open. Record
the durable conclusion and Excel version/date in the owning decision, then
encode the behavior in production contracts and the independent oracle. Probe
scripts may remain disposable; the repository tests and decision are the
lasting specification.

Office Scripts can be an alternative when an authenticated Excel environment is
available; its range move operation is suitable for the same kind of matrix.
Open XML libraries and direct `.xlsx` editing are not alternatives for semantic
probing because they manipulate stored files without executing Excel's move,
reference-rewrite, spill, or recalculation rules. On Windows, Excel COM
automation is the corresponding real-application path.
