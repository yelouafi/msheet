# Stable Cell-Slot Anchors Design Spike

Status: archived; positional baseline retained

Date: 2026-08-29

This historical spike tested whether stable identity for referenceable cell
slots could replace most eager formula-reference rewriting during structural
edits. The experiment is complete and archived. It does not change the accepted
positional-cell contract in
[`semantic-model.md`](../../docs/architecture/semantic-model.md), settle a new
storage format, or authorize production implementation.

## Question

The current direct-cell representation stores absolute coordinates or relative
offsets in each formula occurrence. A structural edit therefore transforms the
formula placement and visits every potentially affected formula occurrence to
resolve, transform, and re-encode its target.

Stable identities already avoid this class of rewrite for explicitly named
worksheets and defined names. This spike asks whether a similar indirection can
work for cells:

> Can a direct-cell occurrence bind to a stable cell-slot anchor while retaining
> its axis modes and qualification intent, so ordinary structural edits update
> anchor placement rather than formula trees?

The hypothesis is narrower than "give stored cell content an ID." A formula may
reference a blank coordinate, and structural commands distinguish clearing,
copying, moving, deleting, and overwriting. The proposed identity therefore
belongs to a **referenceable slot lineage**, not to its current content or
calculated value.

## Current Baseline

The accepted implementation is positional:

- a formula cell is owned at an ordinary `CellAddress`;
- a direct reference stores current or explicit sheet intent plus absolute or
  relative row and column encodings;
- rebuild resolves the encoding against the formula address;
- each structural command transforms formula placement and valid targets from
  the same before-coordinate space, then re-encodes relative axes;
- deleted targets become durable payload-free `DeletedCell` occurrences;
- formulas remain ordinary placement-independent values, so equivalent filled
  formulas can retain equal stored `Formula` values.

That model is the oracle for the spike. Matching it is required; reducing work
does not justify changing observable semantics.

## Proposed Vocabulary

### Cell-slot anchor

A `CellSlotAnchorId` identifies the lineage of one referenceable grid slot. Its
state in one immutable workbook version is one of:

- `Live(CellAddress)`: the lineage currently occupies this coordinate;
- `Deleted`: the lineage was permanently removed or destructively overwritten.

An anchor does not identify a literal, formula, spill value, or other payload.
Changing or clearing ordinary content at a coordinate retains its live anchor.

### Materialized anchor

The grid remains conceptually large and mostly blank. The prototype must not
allocate an anchor for every possible coordinate. A live anchor is materialized
only when the version needs to distinguish its lineage, initially when:

- canonical content occupies the coordinate;
- a direct-cell formula occurrence or defined name targets the coordinate;
- the coordinate owns a formula whose occurrence bindings need an owner;
- an implemented structural rule requires an otherwise blank coordinate to
  retain distinguishable identity.

An unmaterialized coordinate behaves as an implicit fresh live slot until an
operation or binding makes its lineage observable. The prototype must prove
that this lazy rule is deterministic and equivalent to eager conceptual
allocation.

### Reference edge

A direct-cell occurrence becomes one logical edge split across reusable formula
shape and placement-specific binding:

- the shape-side descriptor retains formula-local occurrence identity,
  absolute or relative row mode, absolute or relative column mode, and authored
  current-sheet or explicit-sheet qualification intent;
- the instance-side binding retains the target `CellSlotAnchorId` or one typed
  non-live state.

If sequential cross-sheet edits prove that qualification must permanently
transition rather than be derived from descriptor plus placement, that small
transition state belongs to the formula instance binding. It must not silently
mutate a shared formula shape.

Other binding states remain explicit because they have no live target anchor:

- an already-invalid relative coordinate retains its encoded invalid intent;
- an entry-time unresolved explicit worksheet remains broken;
- a deleted target remains a permanent tombstone;
- contextual and unresolved names retain their existing distinct lookup
  semantics.

The complete logical edge is semantic state, not a rebuild-only dependency
edge. Calculation may derive disposable scheduling edges from it.

### Formula shape and formula instance

Binding an occurrence to an anchor makes that binding placement-specific. If
the target ID were stored directly in the existing `Formula` tree, two filled
formulas with identical relative encodings would no longer have equal stored
meaning because they target different anchor IDs.

The prototype must therefore test an explicit separation:

- **formula shape** retains operators, functions, occurrence IDs, reference
  kinds, axis modes, and normalized syntactic intent;
- **formula instance bindings** associate reference occurrences owned by one
  formula cell with live anchors or typed invalid states.

This is a fundamental canonical-model change, not merely a new reference-node
field. The combined shape and bindings remain the complete formula-cell meaning,
while shape equality may preserve the useful equivalence of filled formulas.

## Core Invariants to Test

1. One live materialized anchor occupies at most one address.
2. One address has at most one live materialized anchor.
3. Every live target edge resolves through exactly one anchor state in the same
   workbook version.
4. Clearing or replacing ordinary content does not by itself change slot
   identity.
5. A deleted anchor never becomes live again and cannot rebind after coordinate
   reuse.
6. A newly exposed or reused coordinate receives a distinct lineage when its
   previous anchor was deleted or moved away.
7. Every command derives anchor placement, content, and copied bindings from one
   before-version; overlap never observes partial mutation.
8. Published versions retain their own immutable anchor placement and binding
   states. Undo restores the retained version rather than reversing anchor
   operations.
9. Printing is a pure derivation from formula shape, formula-instance bindings,
   owner placement, target placement, and current presentation names.
10. Calculation and exact dependency queries resolve the same target addresses
    as the current positional formula model.
11. Formula occurrence identity and deterministic volatility remain independent
    of anchor allocation order.
12. Lazy anchor materialization cannot change command results, printed formulas,
    dependency answers, or identity allocation visible at public boundaries.

## Operation Model

The following table is the candidate anchor policy. It is a set of hypotheses
for the prototype, not accepted behavior.

| Operation | Slot-anchor projection | Existing reference edges | New or copied edges |
| --- | --- | --- | --- |
| Set or replace content | Retain the anchor at the address; materialize one if required | Unchanged | Entered formula occurrences bind from their parsed coordinates |
| Clear content | Retain the anchor even when it becomes blank if its lineage remains observable | Unchanged | None |
| Rename sheet | Retain all anchors and addresses because the address already uses `SheetId` | Unchanged | None |
| Insert whole rows/columns | Move affected live anchors through the insertion transform; inserted coordinates expose fresh implicit lineages | Unchanged when owner and target bindings remain valid | None |
| Insert cells down/right | Move live anchors only inside the bounded lane; newly inserted slots expose fresh implicit lineages | Unchanged | None |
| Delete whole rows/columns | Mark anchors in the deleted interval `Deleted`; move surviving affected anchors; vacated boundary coordinates cease to exist | Edges to deleted anchors derive `#REF!`; others remain bound | None |
| Delete cells up/left | Mark removed lane anchors `Deleted`; move surviving lane anchors; newly exposed boundary slots receive fresh implicit lineages | Edges remain bound or observe target tombstones | None |
| Move range | Move every source anchor to its corresponding target; mark destination-only anchors `Deleted`; source-only coordinates receive fresh implicit lineages; source membership wins under overlap | Ordinarily unchanged because owner and target lineages project independently | Cross-sheet contextual qualification/name state may still require a local transition |
| Copy range | Retain source and destination slot anchors; replace destination content without replacing destination slot identity | External edges remain unchanged | Clone formula shape; bind each copied relative axis through copy displacement and each absolute axis to its original coordinate; apply existing cross-sheet name-copy policy |
| Identical range move/copy | Retain all anchors and bindings | Unchanged | None |
| Restore retained version | Reinstall that version's exact anchor map and bindings | Restored exactly | None |

### Why move and copy differ

Suppose formula owner `B1` contains `=A1`. Its occurrence has relative-column
mode and is bound to anchor `alpha` at `A1`.

- Moving `B1` to `D1` retains the edge to `alpha`; printing from the new owner
  still produces `=A1` after deriving the new relative offset.
- Moving `A1` to `D4` changes `alpha`'s live address; the unchanged edge now
  prints a reference to `D4`.
- Copying `B1` to `D1` creates a new formula instance. Its relative-column edge
  binds to the anchor at `C1`, while an absolute-column edge would continue to
  bind to the anchor at column `A`.

Copy therefore needs local edge transport. The claim is not that all reference
transformation disappears; it is that unrelated formula instances no longer
need structural AST visits.

### Move overwrite

Range move is not ordinary content replacement. If source anchor `alpha` moves
onto an address occupied by destination-only anchor `beta`, the candidate rule
is:

- `alpha` becomes live at the destination;
- `beta` becomes permanently deleted;
- edges to `alpha` follow the moved source;
- edges to `beta` produce `#REF!`;
- the vacated source coordinate exposes a fresh lineage.

This reproduces the accepted source-follow and destination-invalidating range-
move behavior without rewriting those edges.

### References to blank coordinates

A formula can target a coordinate with no canonical content. Binding that
formula materializes an anchor for the blank slot. A later move or deletion must
project that anchor exactly as it projects an occupied source or target, even
though there is no canonical payload to transfer.

This case is mandatory. A model that identifies only stored cells cannot match
the current direct-reference contract.

## Qualification and Name Pressure Points

Stable target identity does not by itself encode how a reference was authored
or how it should be transported.

For cell references, the prototype must distinguish:

- a current-sheet occurrence whose owner and target remain colocated;
- a current-sheet occurrence whose owner or target moves across worksheets;
- an originally explicit sheet occurrence, even when owner and target later
  share a worksheet;
- broken explicit-sheet intent that has no target anchor.

Purely deriving qualification from whether owner and target currently share a
worksheet may lose the difference between originally current and originally
explicit intent. Conversely, permanently promoting current-sheet intent to an
explicit sheet after one cross-sheet move may require a small edge-state
transition. The prototype must compare both policies with sequential move
fixtures before choosing one.

Defined names remain separate binding kinds:

- explicit name occurrences already use stable `DefinedNameId`;
- contextual name occurrences intentionally remain live lookups from the
  formula placement;
- a formula moving across sheets may freeze contextual lookup to its old
  definition;
- cross-sheet copy may clone a worksheet-local definition or follow an explicit
  conflict resolution.

Slot anchors may simplify direct-cell defined-name targets, but they do not
replace name lookup policy.

## Spill Pressure Points

Derived spill children have addresses but no canonical cell content. Existing
range-move semantics deliberately allow a reference to a selected spill-child
coordinate to follow geometrically even when the derived child itself remains
with its stationary spill anchor.

The prototype must therefore avoid equating a slot anchor with visible spill
ownership. A referenced child coordinate may require a materialized slot anchor
whose lineage moves while recalculation later derives a value again at the old
coordinate under a different fresh lineage.

Spill claims remain calculation-snapshot participants with their existing
indivisible-owner policies. They are not replaced by cell-slot anchors.

## Formula Reconstruction

For a live direct-cell edge, normalized formula text can be derived as follows:

1. resolve the formula owner's live address;
2. resolve the target anchor's live address;
3. preserve the stored row and column absolute/relative modes;
4. print an absolute axis from the target coordinate;
5. print a relative axis from target minus owner coordinate;
6. apply the retained sheet-qualification intent and current display name.

A deleted edge prints `#REF!`. Broken sheets and already-invalid relative
coordinates require their own retained encodings because no live target address
exists.

This reconstructs normalized semantic formula text, not original lexical trivia
or spelling. Lossless authored source remains outside this spike.

## Range Falsification Questions

Direct cells are only the first proof. Cell ranges may disprove a naive anchor
model because a rectangular reference is not necessarily the identity of all
currently covered cells or merely two endpoint cells.

The later range stage must cover at least:

- insertion before, inside, and after `A1:A3`;
- deletion of the first, last, interior, or complete rows of `A1:A3`;
- copying formulas containing relative, absolute, and mixed range endpoints;
- moving the complete referenced range;
- moving a strict subrange of a referenced range;
- moving a range that strictly contains the referenced range;
- source or destination partial overlap that would turn the followed cell set
  into a non-rectangular area;
- whole-row, whole-column, union, intersection, and spill-range forms when those
  enter scope.

The rectangular-cell subset now favors a typed rectangular anchor with explicit
structural policies. Boundary cell anchors and per-covered-cell membership are
both unnecessary for the observed Excel rules. Whole-row, whole-column, union,
intersection, and spill-range forms remain outside this conclusion.

## Prototype Boundary

The preserved disposable non-production crate lives under
[`cell-anchor-model/`](cell-anchor-model/). It
depends only on the semantics crate for addresses and normalized structural
geometry. Its differential tests use the production formula and workbook crates
as development-only oracles; production crates do not depend on the spike.

The first executable subset contains only:

- sparse live/deleted slot anchors;
- canonical blank/literal/formula placement sufficient to observe ownership;
- direct-cell formula shapes and instance bindings;
- absolute, relative, and mixed axes;
- current and explicit sheet intent;
- whole-row/column and bounded insert/delete;
- same- and cross-sheet range move/copy;
- deterministic normalized reference rendering and resolved-target queries.

The second executable subset adds normalized rectangular-cell range anchors,
authored endpoint orientation, independent absolute/relative modes on all four
endpoint axes, and range-specific insert/delete/move/copy projection.

Do not add evaluation, general functions, persistence, Wasm, UI, optimized
collections, or production integration to the first prototype.

## Direct-Cell Differential Result

The direct-cell model passes eight focused contracts plus a deterministic
differential harness against the accepted positional workbook engine. Four
fixed seeds each execute 96 sequential commands, for 384 generated steps. The
corpus exercises every implemented command class: content set/clear, formula
entry, whole and bounded insert/delete, and same- or cross-sheet range move and
copy.

After every command, the harness compares:

- canonical blank, literal, and formula content by address;
- stored formula sheet and axis encoding;
- independently derived deterministic formula text;
- resolved direct precedents and reverse dependents;
- formula count; and
- command outcome, with both candidates required to remain unchanged on a
  shared rejection.

A focused production differential also proves that copied invalid relative
intent remains encoded and can resolve again after a later copy to another
placement.

The prototype demonstrates:

- whole-row/column and bounded insert/delete relocate or tombstone materialized
  slot anchors without modifying unrelated formula shapes or bindings;
- references to blank coordinates work because binding materializes the blank
  slot lineage independently of canonical content;
- range move relocates source anchors, retires destination-only anchors, and
  leaves source-following or destination-invalidated target bindings untouched;
- range copy preserves destination slot identity and transports only cloned
  formula bindings, including mixed absolute and relative axes;
- a reusable formula shape remains equal across copy while its placement-owned
  binding targets a different anchor;
- coordinate reuse after deletion allocates a fresh lineage and cannot revive a
  tombstoned reference; and
- an out-of-domain copied relative reference retains its encoded axes rather
  than collapsing to a permanent deletion marker.

One necessary qualification to the original hypothesis emerged. A cross-sheet
move can change a current-sheet occurrence into an explicit-sheet occurrence,
and an originally explicit occurrence follows a moved target to its new stable
worksheet. That requires a small formula-instance edge transition. The
prototype finds only owners incident to moved anchors through a reverse target
index; it does not scan or rewrite unrelated formula trees.

A second qualification came from the production differential. Range copy does
not reject merely because an unchanged relative encoding is invalid at the
destination. The instance binding must retain the row and column encodings in a
typed invalid state, because copying that formula again can make the same
encoding valid. This is still local to the copied edge and does not require
rewriting unrelated formulas.

The prototype currently projects the simple `BTreeMap` of all materialized live
anchors for each structural command. It therefore proves representation and
semantic locality, not an asymptotic performance improvement. A production
design would still need measured spatial indexing or persistent partitioning.

Still unproven:

- coordinate-boundary rejection cases and a larger generated corpus;
- contextual names and spill-child participation;
- immutable retained-version storage costs;
- cross-sheet range-instance qualification transitions;
- whole-row, whole-column, union, intersection, and spill-range representation;
- measured spatial and range-interval indexing.

## Rectangular Range Result

The second slice implements a distinct `RangeAnchorId` whose live state is one
normalized `CellRange`. Area does not affect representation size: a
million-cell rectangle and its reversed endpoint spelling share one range
anchor, while each formula instance retains its own endpoint orientation and
four independent axis modes.

The model implements:

- whole-row and whole-column insert/delete;
- bounded down/right insert and up/left delete, applied only when the edit lane
  covers the rectangle's complete perpendicular extent;
- range move by complete source/destination containment;
- formula-copy transport for relative, absolute, mixed, and reversed endpoints;
- retained invalid-relative endpoint encodings that can resolve after a later
  copy; and
- permanent range tombstones after complete deletion or destination overwrite.

Six focused contracts pass. Four fixed seeds also run 128 sequential structural
commands against an independent eager-coordinate oracle, for 512 generated
steps covering all nine implemented range-anchor transform classes.

### Excel compatibility evidence

The range policy was probed on 2026-08-29 against Microsoft Excel desktop
16.111.3 through the documented AppleScript procedure. The probe used only a
new disposable unsaved workbook, closed that exact workbook with `saving no`,
and verified that the pre-existing `Book3` remained the only open workbook.

For a formula referencing one rectangle, Excel produced these rules:

- moving a source that contains the complete referenced rectangle translates
  the rectangle, including same-sheet overlap and a source strictly containing
  it;
- moving only an interior, leading, or other strict subrange leaves the
  referenced rectangle unchanged;
- a destination containing the complete referenced rectangle changes it to
  `#REF!`, while partial destination overlap leaves it unchanged;
- insertion before the rectangle shifts it, insertion inside expands it, and
  insertion after it leaves it unchanged;
- deletion of the first, last, or interior rows shrinks it, while complete
  deletion changes it to `#REF!`; and
- a bounded insertion spanning the rectangle's full width expands it, while a
  partial-width lane leaves it unchanged.

These results resolve the feared partial-move non-rectangle: Excel treats a
rectangular reference as one structural area, not as the set of member cell
lineages. Stable point anchors and stable rectangular anchors therefore form a
coherent provisional hybrid. Range anchors still require their own interval
index in production; the disposable model currently scans all materialized
range anchors.

## Differential Test Contract

Each fixture or generated sequence runs against both:

1. the accepted positional/rewrite engine or its independent eager oracle;
2. the experimental anchor model.

Compare observable state after every successful command:

- canonical content by address;
- normalized formula text;
- resolved direct precedents and dependents;
- deleted and broken reference results;
- command failure and atomicity;
- old-version immutability and exact retained restoration.

The sequence matrix must vary:

- formula owner inside, outside, before, and after the edited region;
- target inside, outside, deleted by, moved by, and overwritten by the edit;
- blank and occupied targets;
- same-sheet and cross-sheet operations;
- absolute, relative, and mixed axes;
- overlapping and identical source/target ranges;
- coordinate reuse after deletion;
- ordered batches of more than one structural command.

Failures must report a reproducible seed and the first divergent formula
occurrence, owner address, binding state, target address, and command.

## Acceptance and Rejection Criteria

The anchor model is viable for direct-cell references only if:

- it matches every currently accepted direct-cell structural fixture;
- insert, delete, and move do not visit unrelated formula shapes or bindings;
- copy/fill transport only the newly created formula instances;
- blank targets and destination-only move overwrite work without eager grid
  materialization;
- normalized formula text and exact dependencies remain derivable without
  reparsing source;
- immutable retained versions and deterministic identity allocation remain
  straightforward;
- the representation does not make ordinary reads or writes depend on an
  unbounded structural transform chain;
- its total complexity is lower than the eager rewriting model, rather than
  merely hidden in a fragile spatial index.

Reject or substantially revise the model if any accepted direct-cell behavior
requires routinely rewriting all incident formula instances, if lazy blank-slot
identity cannot be made deterministic, or if formula reconstruction requires
retaining authored source as semantic authority.

Range-reference failure does not automatically reject point anchors. The final
decision may deliberately use stable point anchors and a different typed range
binding, but that hybrid must have one coherent printing and dependency model.

## Archived Verdict

The project retains the positional baseline for current production work.

The experiment showed that a point-plus-rectangle anchor hybrid can match the
tested semantics and eliminate formula-reference rewriting as a function of
reference volume. It did not show that this benefit outweighs the additional
canonical-model machinery: formula shape/instance separation, two stable target
identity families, allocators, versioned address and range maps, reverse and
interval indexes, tombstones, copy-specific binding creation, persistence, and
migration.

The existing positional model is simpler to implement and already satisfies the
accepted contracts. Anchor work should be reconsidered only if measured Phase 4
profiling shows reference rewriting to be a material bottleneck, or if future
reference kinds make the positional `operation × reference-kind` transform
matrix demonstrably harder to maintain than the archived identity model.

The North Star's positional-cell model remains normative. Production code must
not depend on this archive, and active planning documents should not load it by
default.
