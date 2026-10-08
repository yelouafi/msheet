# Commands, Structural Editing, and History

Status: normative architecture detail

Read [`../../NORTH_STAR.md`](../../NORTH_STAR.md) first. This document owns
command preparation/publication, structural edit compilation, and exact retained
version restoration semantics.

## Command and Transaction Model

### Commands

Commands are typed semantic intent. Initial command families set typed literals
or formulas, clear cells, add, rename, or delete sheets, perform structural
edits, execute ordered batches, and request recalculation. Formula commands
carry a `ParsedFormula`, never localized source text, retained lexical syntax,
dependency patches, or executable runtime objects.

Ergonomic methods may construct commands, but there is one implementation path.

Commands do not contain caller-supplied dirty roots, dependency patches, cache
instructions, or other incremental-correctness obligations.

The first implemented command vertical is worksheet lifecycle. Add, rename, and
delete target stable identities and apply through the same sealed transaction
boundary as recalculation. A canonical sheet name pairs display text with an
explicitly boundary-normalized lookup key; the kernel never consults ambient
locale to derive that key. The canonical workbook retains at least one sheet.

`BatchWorkbookCommand` contains an ordered sequence of non-batch typed commands.
Nested batches are rejected at the command boundary with a typed error before
candidate execution. A batch's specified semantics match executing its sequence
against one evolving candidate, but it performs one calculation, one validation,
and one publication after all canonical edits are staged. No intermediate dirty
candidate is published. The public API does not expose an arbitrary callback
that can mutate engine internals while calculation is suspended.

The initial defined-name commands create, rename, and delete stable definitions.
Definitions have workbook or worksheet scope and initially target one direct
cell. Explicit qualified formula references bind against the candidate visible
when their formula command executes. Contextual unqualified references remain
live lookups and observe the final candidate during the batch's one rebuild.

A literal or formula write targeting a derived child in the captured published
spill footprint is accepted as ordinary canonical content. It invalidates the
incumbent claim, so recalculation blocks the former anchor and derives no former
children. Clearing an untouched derived child is a successful no-op because no
canonical content exists there; clearing an anchor invalidates its claim.
Ordered formula writes become contenders in command order. Recalculation then
derives the final candidate's complete footprints atomically; commands never
materialize or patch spill children in canonical storage. See
[slice 0019](../slices.md#slice-0019).

### Preparation

Command preparation:

1. captures one immutable base version;
2. normalizes intent;
3. validates preconditions;
4. creates a new candidate through persistent transformations or an exclusively
   owned draft whose storage primitives enforce copy-on-write;
5. applies canonical semantic changes;
6. rebuilds the dependency index and calculated snapshot from the canonical
   candidate, command epoch, and captured spill-claim seed;
7. validates the complete candidate;
8. seals a prepared transaction.

Failure discards the candidate. It does not roll back published state because
published state was never mutated.

Command code receives published state through shared immutable references. It
cannot request mutable access to that state. Draft ownership is moved into the
sealed transaction, so the preparer cannot retain a usable alias after sealing.
Interior mutability is forbidden in canonical and calculated graphs;
version-aware caches are separate ephemeral state.

### Prepared transaction

A prepared transaction is an engine-issued sealed capability containing the
base runtime identity, base runtime revision, and version identity, the next
workbook version, its matching dependency index, and the final change set.

The change set reports the final observable difference between the base and
candidate versions. Repeated writes to one cell are coalesced to one final
entry; range-level entries may replace covered per-cell entries when their
semantics are equivalent. Canonical cell changes and calculated-result changes
are reported separately so unchanged dependent formulas still report changed
observable outputs. A spill-claim-order entry reports precedence changes even
when current calculated values and footprints are equal, because that retained
input can change a later overlap winner. Ordering and compaction rules are
deterministic and part of the public change-set contract.

Prepared transactions are engine-issued, runtime-local sealed capabilities.
They cannot be forged, serialized, reused, committed to a foreign runtime, or
committed after their base version becomes stale.

Publication freshness is guarded by a monotonic runtime revision rather than
only `WorkbookVersionId`. Restoring an older version may move the current
workbook version identity backward, and redo may move it forward to an identity
that was current before. The runtime revision advances across both operations,
so prepared work from the earlier publication cannot become current again
through this ABA sequence.

Sealing and publication consume ownership. Rust's move semantics make reuse of
the draft or prepared transaction a compile-time error in ordinary safe code.

### Publication

The publisher:

1. verifies transaction ownership and base version;
2. performs a no-domain-failure atomic installation of the version and matching
   runtime;
3. advances runtime revision;
4. emits one coherent change set/notification;
5. schedules only version-bound follow-up work.

The publisher does not:

- parse formula source, resolve parsed formulas, or prepare formula programs;
- recalculate;
- resize tables;
- transform ranges;
- allocate semantic IDs;
- perform persistence I/O;
- invoke command-specific feature logic.

Listener failure does not undo a committed workbook version. Listener errors are
isolated and reported through an explicit host policy.

## Structural Edit Compiler

Structural edits are command-specific compilers built on the generic transaction
spine.

Distinct command kinds remain explicit:

- insert rows;
- delete rows;
- insert columns;
- delete columns;
- insert cells down;
- insert cells right;
- delete cells up;
- delete cells left;
- move range;
- copy range where copy semantics differ from move semantics.

They do not collapse into a generic `shift(dx, dy)` operation.

The structural compiler normalizes the command, constructs one coordinate
transform, preflights bounds and indivisible owners, projects stable identity-
bearing structures, applies explicit feature policies, transforms semantic
formula and name references, assembles a detached canonical candidate,
calculates and validates it, and finally seals a generic prepared transaction.

Every participant transforms its own old value with the command's one fixed
coordinate transform. A participant never queries an already transformed
participant to derive its result.

Shared geometry does not imply one generic feature policy. Tables, formulas,
names, validations, conditional formats, merges, borders, objects, and future
Pivots retain explicit semantics.

The first table vertical adds explicit create, table rename, column rename,
data-row resize, and delete commands. Creation allocates one stable `TableId`
and stable `TableColumnId` values in positional order. Rename and row-only
resize retain those identities; deletion leaves grid cell content untouched.
Table names are workbook-wide lookup keys, column names are unique within a
table, and canonical table footprints cannot overlap.

Table structural policy is planned from the same immutable before-state used by
the generic grid transform. A detached table plan contains complete table
replacements and generated header writes; it is applied only after cells,
formulas, names, and spill claims have projected through the normalized edit.
No participant reads partially transformed table state.

A complete header-plus-data footprint may still translate uniformly. A whole-
row insertion strictly inside the data body expands its positional rows, and a
contained deletion shrinks them while retaining at least one data row. A whole-
column insertion strictly inside a table allocates new stable `TableColumnId`
values and generated unique headers. A contained column deletion removes the
corresponding stable identities; formulas bound to removed IDs become durable
`#REF!`, while surviving references continue following their original IDs.

Edits crossing the header or complete footprint boundary, deletion of every
data row or column, and partial cell shifts inside a table are rejected with
`StructuralEditTouchesTable`. Range move/copy may use ordinary cell-transfer
semantics when every source or destination rectangle that intersects a table is
wholly contained in that table's data body. The transfer changes cells and
formulas only; it never moves, copies, resizes, or re-identifies table metadata.
A rectangle that touches a header or crosses a table boundary remains a typed
unsupported case.

The focused Excel 16.111.3 table witness narrows that future work. Excel grows
or shrinks a table for whole worksheet-row/column edits inside its footprint and
allows ordinary copy/move to or from data cells, while rejecting partial
single-cell insertions inside the table. The witnessed internal whole-row and
whole-column edits now match the table plan above. Excel also treats conversion to a range as
a semantic rewrite: dependent structured references freeze to ordinary cell
ranges. `DeleteTable` now performs that rewrite before removing metadata:
full-column references become explicit absolute worksheet ranges and current-row
references become explicit worksheet cells with a relative row and absolute
column. Bounded data-body copy/move now follows the witnessed ordinary transfer
behavior while preserving the stricter header and boundary-crossing rejection.

Table header cells and column metadata are likewise one command-level invariant.
Creation and explicit column rename write literal header cells. A literal cell
edit in a header derives the final column name, including generated blank names,
duplicate suffixing, and scalar-to-text conversion, then changes both
representations atomically. Formula entry in a table header is a typed rejected
command rather than a second competing representation.

Worksheet replacement is narrower than workbook-wide reference inspection. The
edited worksheet projects its sparse cells, while other worksheets inspect only
formula cells that may reference the edit. A worksheet receives a replacement
only when its final canonical cell map differs; storage identity is not command
semantics. Direct-cell names are transformed only when their target belongs to
the edited worksheet.
Retained spill preflight and coordinate transformation likewise apply only to
claims on the edited worksheet, while claims on other worksheets and their
positions in the complete workbook claim order are preserved verbatim.

The initial reference path discovers formula owners by exhaustively scanning
the sparse worksheet maps, compares complete before/candidate state when
deriving changes, and carries the complete retained spill-claim projection.
Formula indexes, identity-aware diff skipping, partitioned spill storage, and
change-aware AST visitors are deferred optimizations rather than command
semantics.

### Invalid direct-cell references by command

Formula IR distinguishes a raw `Cell` whose relative encoding currently
resolves outside the coordinate domain from durable `InvalidCell` and
`DeletedCell` markers. A meaning-preserving structural transform retains the raw
encoding while its formula owner stays fixed, but materializes `InvalidCell`
when it relocates that owner so the old offset cannot heal. Copy is deliberately
different: it preserves raw encoding so relative references rebase. Existing
durable markers are invariant under every command. The complete V1
representation and future serialization contract are owned by
[`formula-and-calculation.md`](formula-and-calculation.md) and
[slice 0031](../slices.md#slice-0031).

| Command | Raw placement-invalid `Cell` | Other direct-cell outcome |
| --- | --- | --- |
| `InsertRows` | Keep the raw encoding when the owner stays fixed; materialize `InvalidCell` when the owner moves. | Transform valid targets; preserve existing durable markers. |
| `InsertColumns` | Keep the raw encoding when the owner stays fixed; materialize `InvalidCell` when the owner moves. | Transform valid targets; preserve existing durable markers. |
| `InsertCellsDown` | Keep the raw encoding when the owner stays fixed; materialize `InvalidCell` when the owner moves within the lane. | Transform valid targets through the lane; preserve existing durable markers. |
| `InsertCellsRight` | Keep the raw encoding when the owner stays fixed; materialize `InvalidCell` when the owner moves within the lane. | Transform valid targets through the lane; preserve existing durable markers. |
| `DeleteRows` | Remove the occurrence with a deleted owner; otherwise keep the raw encoding for a fixed owner or materialize `InvalidCell` for a moved owner. | A removed valid target becomes `DeletedCell`; preserve existing durable markers. |
| `DeleteColumns` | Remove the occurrence with a deleted owner; otherwise keep the raw encoding for a fixed owner or materialize `InvalidCell` for a moved owner. | A removed valid target becomes `DeletedCell`; preserve existing durable markers. |
| `DeleteCellsUp` | Remove the occurrence with a deleted owner; otherwise keep the raw encoding for a fixed owner or materialize `InvalidCell` for a moved owner. | A removed valid target becomes `DeletedCell`; preserve existing durable markers. |
| `DeleteCellsLeft` | Remove the occurrence with a deleted owner; otherwise keep the raw encoding for a fixed owner or materialize `InvalidCell` for a moved owner. | A removed valid target becomes `DeletedCell`; preserve existing durable markers. |
| `MoveRange` | Remove the occurrence with an overwritten owner; otherwise keep the raw encoding for a fixed owner or materialize `InvalidCell` for a moved owner. | Source targets follow, destination-only targets become `DeletedCell`, and existing durable markers remain unchanged. |
| `CopyRange` | Copy the raw encoding unchanged; relative rebasing may make it valid at the destination. | Copy existing `InvalidCell` and `DeletedCell` unchanged; do not inspect source resolution to create a marker. |

### Initial whole-row insertion vertical

The first Phase 2 command is `InsertRows`, normalized as one stable worksheet,
one zero-based start row, and a non-zero row count. The implementation directly
transforms the disposable private draft: each worksheet replacement is derived
from that worksheet's old cell map, direct-cell names transform from their old
targets, and retained spill claims project from their captured state. Any error
discards the complete draft. Commands later in the same ordered batch use the
post-insertion coordinate space, while the batch still performs one rebuild and
publication.

Coordinates at or after the insertion move down; other sheets and earlier rows
remain fixed. Coordinate or relative-reference overflow rejects the complete
command. A retained spill footprint is indivisible: a complete footprint may
move, but insertion through its rows is rejected. No generic future-feature
participant registry is part of this vertical. See
[slice 0020](../slices.md#slice-0020).

### Whole-row deletion vertical

`DeleteRows` is normalized as one stable worksheet, one zero-based start row,
and a non-zero row count. Every current participant transforms its own old
value with the same deletion transform. Cells inside the interval are removed,
later cells move up, surviving formulas transform from their old placements,
direct-cell targets inside the interval become permanent deleted-cell
tombstones, and direct-cell defined names retain identity while their removed
targets become deleted target states.

A deleted formula or defined-name target stores one payload-free `DeletedCell`
state that always resolves as `#REF!`; formula occurrences also print as
`#REF!`. Deleted targets cannot rebind after coordinate reuse or transform
through later structural edits. Retained spill claims move when complete,
disappear when their anchor is deleted, and reject a deletion that removes
children while leaving the anchor. Later batch commands use the post-deletion
coordinate space. See
[slice 0022](../slices.md#slice-0022).

### Whole-column insertion vertical

`InsertColumns` is normalized as one stable worksheet, one zero-based start
column, and a non-zero column count. It reuses the settled direct-draft
transformation contract while remaining a distinct command. Sparse cells,
formula placements and direct-cell references, direct-cell defined-name targets,
and retained spill claims all project from the same pre-insertion candidate.

Coordinates at or after the insertion move right; other sheets and earlier
columns remain fixed. Absolute and relative formula axes retain their modes and
are re-encoded against the transformed formula placement. Coordinate or
relative-reference overflow rejects the complete command. A retained spill
footprint is indivisible: a complete footprint may move, but insertion through
its columns is rejected. Later batch commands use the post-insertion coordinate
space. See
[slice 0023](../slices.md#slice-0023).

### Whole-column deletion vertical

`DeleteColumns` is normalized as one stable worksheet, one zero-based start
column, and a non-zero column count. Every current participant transforms its
own old value with the same deletion transform. Cells inside the interval are
removed, later cells move left, surviving formulas transform from their old
placements, and removed direct-cell formula or defined-name targets become the
same permanent payload-free `DeletedCell` state used by row deletion.

Deleted targets remain `#REF!` and cannot rebind or transform later. Retained
spill claims move when complete, disappear when their anchor is deleted, and
reject a deletion that removes children while leaving the anchor. Later batch
commands use the post-deletion coordinate space. See
[slice 0024](../slices.md#slice-0024).

### Bounded insert-cells-down vertical

`InsertCellsDown` is normalized as one stable worksheet, one zero-based start
row, a non-zero downward shift count, one zero-based start column, and a
non-zero lane column count. The row and column counts describe the selected
rectangle's height and width. Lane membership uses widened interval arithmetic
and cannot wrap near the coordinate limit.

Only coordinates on the edited worksheet, within the bounded column lane, and
at or below the start row move down. Every worksheet formula still transforms
its own old meaning with the same fixed transform because an owner outside the
lane or on another sheet may target a moved cell. Formula placements and valid
direct targets transform independently, relative axes are re-encoded, and
direct-cell defined names use the same bounded transform.

A retained spill footprint moves only when its anchor and every child receive
the same transform. If the start-row or lane-column boundary would move only
part of the footprint, preparation rejects the command as an indivisible-owner
conflict. Coordinate or relative-reference overflow also rejects the complete
candidate. Later batch commands use the post-insertion coordinate space. See
[slice 0025](../slices.md#slice-0025).

### Bounded insert-cells-right vertical

`InsertCellsRight` is normalized as one stable worksheet, one zero-based start
row, a non-zero row-lane count, one zero-based start column, and a non-zero
rightward shift count. The row and column counts describe the selected
rectangle's height and width. Row-lane membership uses widened interval
arithmetic and cannot wrap near the coordinate limit.

Only coordinates on the edited worksheet, within the bounded row lane, and at
or right of the start column move right. Every worksheet formula transforms its
own old meaning with the same fixed transform because an owner outside the lane
or on another sheet may target a moved cell. Formula placements and valid direct
targets transform independently, relative axes are re-encoded, and direct-cell
defined names use the same bounded transform.

A retained spill footprint moves only when its anchor and every child receive
the same transform. If the start-column or lane-row boundary would move only
part of the footprint, preparation rejects the command as an indivisible-owner
conflict. Coordinate or relative-reference overflow also rejects the complete
candidate. Later batch commands use the post-insertion coordinate space. See
[slice 0026](../slices.md#slice-0026).

### Bounded delete-cells-up vertical

`DeleteCellsUp` is normalized as one stable worksheet, one zero-based start
row, a non-zero deletion and upward-shift count, one zero-based start column,
and a non-zero lane column count. Only coordinates within the edited
worksheet's bounded column lane participate: cells inside the row interval are
removed, later cells move up, and other coordinates remain fixed. Lane and
deletion-interval membership use widened arithmetic.

Every worksheet formula transforms its own old meaning with the same fixed
transform. Removed formula and direct-name targets become the permanent
payload-free deleted-cell states used by whole-row and whole-column deletion.
Surviving formula placements and valid targets transform independently, so
formula owners outside the lane still observe target deletion or movement.

A retained spill claim whose anchor is deleted is discarded with all of its
derived children. If the anchor survives, every child must also survive and
receive the same movement; deleting only children or shifting only the part of
a footprint inside the bounded lane rejects the complete command. Later batch
commands use the post-deletion coordinate space. See
[slice 0027](../slices.md#slice-0027).

### Bounded delete-cells-left vertical

`DeleteCellsLeft` is normalized as one stable worksheet, one zero-based start
row, a non-zero lane row count, one zero-based start column, and a non-zero
deletion and leftward-shift count. Only coordinates within the edited
worksheet's bounded row lane participate: cells inside the column interval are
removed, later cells move left, and other coordinates remain fixed. Lane and
deletion-interval membership use widened arithmetic.

Every worksheet formula transforms its own old meaning with the same fixed
transform. Removed formula and direct-name targets become the permanent
payload-free deleted-cell states used by the other deletion commands. Surviving
formula placements and valid targets transform independently, so formula owners
outside the lane still observe target deletion or movement.

A retained spill claim whose anchor is deleted is discarded with all of its
derived children. If the anchor survives, every child must also survive and
receive the same movement; deleting only children or shifting only the part of
a footprint inside the bounded lane rejects the complete command. Later batch
commands use the post-deletion coordinate space. See
[slice 0028](../slices.md#slice-0028).

### Range-move vertical

`MoveRange` carries one non-empty half-open source range and one target top-left
address. Normalization derives a same-shaped target range and rejects target
extent overflow. Source and target may share a worksheet, overlap, cross
worksheets, or be identical.

Canonical cell projection is a full before-state cut: the target rectangle is
overwritten including positions paired with blank canonical source cells,
source-only positions are cleared, and overlapping target positions receive the
corresponding old canonical source content. Formula owners in the source move,
target-only owners are overwritten, and other owners stay fixed. Every surviving
formula target and direct-cell name target inside the source follows to the
corresponding destination. A target in destination-only space becomes the same
permanent deleted-cell state used by deletion commands; other targets stay
fixed. Source membership wins under overlap.

Cross-sheet formula moves preserve old local meaning. Current-sheet cell
references become explicit when their transformed target is no longer on the
formula's transformed sheet, and contextual defined-name references freeze to
the old placement's resolved definition or durable old-worksheet unresolved
intent. Relative axes are re-encoded after placement and target transformation.

Derived spill children are not canonical cut payload. Selecting children without
their anchor leaves the spill owner and visible children in place, while direct
references and names to selected child coordinates still follow geometrically.
Selecting the anchor moves its retained ownership and complete child geometry,
including children outside the source rectangle. A blank payload over a
stationary derived child leaves its claim intact; canonical payload written onto
a child invalidates the old claim and blocks its anchor, while overwriting the
canonical anchor removes the claim. These cases succeed rather than rejecting
the whole move. Later batch commands observe the post-move coordinate space. See
[slice 0029](../slices.md#slice-0029).

### Range-copy vertical

`CopyRange` carries one non-empty half-open source range, one target top-left
address, and zero or more explicit worksheet-local-name conflict resolutions.
Normalization derives a same-shaped target and rejects extent overflow. Source
and target may overlap, cross worksheets, or be identical.

Canonical projection reads one complete before-state, retains the source, clears
the complete canonical target rectangle including positions paired with absent
source cells, then installs corresponding source content. Same-sheet overlap
never reads an already overwritten target. External formula references and
existing direct-cell defined-name targets remain fixed at their old coordinates.
Copied formula IR keeps its relative offsets and absolute axes unchanged, so
relative references naturally resolve from the new placement while explicit
sheet and defined-name identities remain explicit.

Cross-sheet contextual defined names retain Excel's copy behavior rather than
move's freezing rule. If a copied contextual occurrence resolves to a source
worksheet-local definition and no same-lookup target local exists, the command
allocates one target-local copy of the definition. If the target local already
exists, preparation requires a per-source choice: `UseDestination` keeps the
lookup and uses that target definition; `RenameCopied` creates a caller-named
workbook definition and rewrites only the copied contextual occurrences. A
missing, duplicate, unused, or still-colliding resolution rejects the complete
candidate. The command result reports every source and newly allocated name ID.

Derived spill children are not canonical copy payload. Copying children without
their anchor leaves the source spill intact and copies no child value. Copying
the anchor retains the original claim and adds the copied formula as a new
destination contender, whose spill is derived during the command's rebuild. A
blank source position over a destination child leaves its incumbent claim
intact; canonical copied content on a child invalidates that claim, and any
target covering the incumbent anchor removes it. Later batch commands observe
the copied canonical destination. See
[slice 0030](../slices.md#slice-0030).

### Future lazy transformation constraints

The initial oracle applies structural transformations eagerly while preparing a
detached candidate. A later optimized engine may retain a versioned persistent
transform chain, but only under these constraints:

- reading a published version never mutates that version or command history;
- every lazily transformed value is keyed by source version and transform
  version, and stale results cannot publish;
- compaction occurs during candidate preparation or explicit maintenance, not
  as a surprise side effect of an ordinary read;
- compaction has a measured memory and latency budget and a rebuild path;
- irreversible transformations do not rely on an unbounded parser cache to make
  undo possible;
- dynamic-array and other derived footprints are fully coherent at publication
  and are never repaired lazily by a reader.

Lazy transformation is therefore a measured representation optimization, not a
change to command semantics, immutability, or exact version restoration.

## History and Version Restoration

The future session owns the undo/redo timeline, but the engine provides exact,
opaque version restoration capabilities.

Undo publishes a retained previous version and its exact calculation snapshot;
redo publishes the retained next version and its exact calculation snapshot.

Undo does not execute an approximate inverse command and does not recalculate
volatile formulas merely to reconstruct a previous view.

Restoration uses a separate sealed publication capability rather than a
semantic workbook command. The retained version is bound to its issuing runtime.
Preparation derives the deterministic current-to-target change set and captures
the current runtime revision. Publication verifies the runtime and revision,
then installs the retained canonical workbook, calculation snapshot, epoch, and
dependency index together without parsing, recalculation, or semantic ID
allocation.

Runtime publication revision and identity-allocation high-water marks never
rewind. A command after undo receives a fresh workbook version identity and
fresh sheet or defined-name identities even when retained redo versions still
contain the earlier allocations.

Initial history should retain bounded structurally shared versions. A patch or
command log is not required for the first engine.
