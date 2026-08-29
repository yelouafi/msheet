# Decision 0029: Range-Move Vertical

Date: 2026-08-29

Status: accepted

## Context

Insertion and deletion transform one monotone coordinate lane. A range move is
different: it transfers one finite rectangle to another location, clears the
source, overwrites the destination, and may overlap itself or cross worksheets.
References to moved cells follow them, while references to overwritten
destination coordinates that were not in the source become invalid.

The initial semantic surface contains sparse literal and formula cells,
direct-cell formula references, contextual and explicit defined-name
references, direct-cell defined-name targets, and retained spill claims. Range
move must settle those participants without importing the current engine's
host-supplied transfer bundle or speculating about later range-reference and
feature-owner shapes.

## Decision

- `RangeMove` is the normalized positional value. It contains one non-empty
  half-open source `CellRange` and a same-shaped target `CellRange` derived from
  a target top-left `CellAddress`. Construction rejects a target extent outside
  the representable range domain.
- Same-sheet and cross-sheet moves use one command. Moving a range onto the
  identical range is a valid semantic no-op.
- Canonical cell projection is a full before-state transfer. The complete target
  rectangle is overwritten, including canonical target cells paired with blank
  canonical source positions. Source positions outside the target are cleared.
  Same-sheet overlap never reads an already written or cleared cell.
- Formula placement maps every address inside the source rectangle to the
  corresponding target address and leaves every other placement fixed. A valid
  direct-cell target follows when it is in the source, becomes a permanent
  deleted-cell target when it is in destination-only space, and otherwise stays
  fixed. Source membership wins under overlap.
- A formula cell inside the source moves to its corresponding target address. A
  formula in target-only space is overwritten and leaves canonical state. Every
  other formula keeps its placement. Each surviving formula placement and each
  valid direct-cell target transform independently from the same before-state,
  preserving absolute and relative axis modes and re-encoding relative offsets.
- A current-sheet cell reference remains current-sheet only when its transformed
  target remains on the transformed formula's sheet; otherwise it becomes an
  explicit stable-sheet reference. An originally explicit sheet reference
  remains explicit and follows a moved target to its target worksheet.
- When a formula moves across worksheets, a contextual defined-name reference
  is frozen to the definition visible from its old placement. A resolved lookup
  becomes an explicit `DefinedNameId`; an unresolved lookup becomes a durable
  unresolved lookup explicitly scoped to the old worksheet. This preserves old
  local meaning instead of allowing the destination worksheet to rebind it.
  Existing explicit and durable unresolved name references retain their
  identity and non-rebinding contracts.
- A direct-cell defined-name target inside the source follows the move. A target
  in destination-only space becomes `DeletedCell`; other targets stay fixed.
  Definition identity, spelling, and scope do not move.
- Derived spill children are not canonical cut payload. A source intersection
  containing children but not their anchor leaves the claim and children in
  place. If the source contains the anchor, its retained claim moves and keeps
  the complete child geometry relative to the new anchor, including children
  outside the source and target rectangles. Formula references and direct names
  still follow every selected source coordinate geometrically, including an
  ignored physical child.
- A stationary destination claim is removed when its canonical anchor is in the
  target, including when paired with a blank source position. A destination
  child invalidates its old claim only when actual canonical source content
  lands there; a blank source position over a derived child leaves the claim
  intact. Canonical content written onto a child then blocks the surviving
  anchor during rebuild. None of these partial spill intersections rejects the
  command. Moved claims preserve relative priority.
- Commands later in one ordered batch observe the post-move coordinate space,
  while the batch still performs one rebuild and publication.

## Consequences

- Same-sheet overlap, cross-sheet qualification, destination overwrite, and
  reference following are one atomic structural command rather than a clear
  followed by independent writes.
- Move is not implemented as delete plus copy: that composition would lose the
  before-state overlap contract and give references the wrong behavior.
- Canonical content transfer and semantic target transformation deliberately
  differ for spill children: a child is not copied physically, but a reference
  or name targeting its selected coordinate follows the source rectangle.
- Copy remains a separate vertical because it retains the source, does not
  retarget external references, and rebases copied formulas under different
  rules.
- The independent eager oracle reproduces canonical range transfer, source and
  destination target transformation, contextual-name freezing, and destination
  overwrite without calling production structural or formula services.

## Compatibility Evidence

The contract was checked on 2026-08-29 against Microsoft Excel desktop 16.111.3
using native cut and paste into disposable unsaved workbooks. The matrix covered
ordinary destination overwrite, same-sheet overlap, blank source positions,
cross-sheet moves, external formulas, direct defined names, source spill-child
selection, source-anchor selection, and partial and complete destination spill
overwrites. Formula references and defined names produced the same source-follow
and destination-`#REF!` outcomes.

## Rejected Alternatives

### Limit the initial command to same-sheet moves

Rejected because stable worksheet identities and the stored reference model can
express cross-sheet following directly, and postponing it would leave formula
sheet and contextual-name behavior unspecified.

### Clear the source and then paste the destination

Rejected because an overlapping move would read or erase intermediate state and
violate the one-before-coordinate-space invariant.

### Reject every destination spill intersection

Rejected because Excel accepts partial intersections. Canonical content landing
on a child blocks the anchor, while a blank payload slot leaves a derived child
alone.

### Copy selected spill children by value

Rejected because Excel does not treat derived children as physical cut payload.
This may differ from other spreadsheet applications and is therefore an
explicit compatibility choice.
