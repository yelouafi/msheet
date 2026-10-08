# Decision 0020: Whole-Row Insertion Vertical

Date: 2026-08-27

Status: accepted; formula-presentation provisions superseded by Decision 0021

## Context

Phase 2 begins the structural compiler before tables, validation, conditional
formatting, objects, and other future coordinate-owning features exist in
`engine-next`. The first slice must prove that current participants plan from
one before-coordinate space without creating a speculative participant registry
or generic feature-policy framework.

Whole-row insertion is the smallest complete vertical. It exercises physical
cell movement, formula placement and target rewriting, direct-cell defined
names, dynamic-array claim state, ordered batches, recalculation, publication,
and exact retained restoration without first requiring the durable removed-cell
reference representation needed by deletion.

## Decision

- `RowInsertion` is the normalized positional value for this slice. It contains
  a stable `SheetId`, zero-based start row, and non-zero `u32` count.
- A coordinate on another sheet or before the start row is unchanged. A
  coordinate at or after the start row moves down by the count. Mapping outside
  the `u32` coordinate domain is a typed preparation failure.
- `WorkbookCommand::InsertRows` remains an explicit command. This does not
  introduce a generic `shift(dx, dy)` command or a structural-feature registry.
- The workbook planner reads one immutable pre-insertion canonical candidate and
  retained spill-claim state. It produces final worksheet cell maps, final
  direct-name targets, transformed formulas, and final spill claims before
  mutating the owned draft.
- For each valid direct-cell formula reference, the old formula address and old
  referenced target are resolved and transformed independently. The reference
  is then re-encoded while preserving its original absolute or relative axis
  mode. Current-sheet and stable-sheet targeting remain unchanged.
- A relative reference whose old target is already outside the coordinate
  domain retains its encoded invalid meaning because no valid old target exists
  to transform.
- If formula IR is unchanged, the cell retains its presentation. If reference
  IR changes, deterministic full printing replaces the presentation. Partial
  structural token rewriting is not introduced by this slice.
- Direct-cell defined-name targets transform through the same row insertion.
  Definition identity, spelling, and scope do not change.
- A retained spill claim entirely before the boundary stays fixed; a complete
  claim at or after the boundary moves with its anchor and children. An
  insertion crossing a retained footprint is rejected as an indivisible-owner
  conflict. No spill child becomes canonical state.
- Ordered batches apply later commands in the post-insertion coordinate space
  while still performing one rebuild and publication for the batch.
- Future canonical features add their own explicit structural policies with
  their feature verticals. Their absence does not require placeholder policies
  or extension APIs now.

## Consequences

- Phase 2 has one concrete structural compiler path whose semantics are covered
  by focused contracts and an independently implemented eager oracle.
- Insertion may fail for authored cells, formula targets, relative offsets, or
  retained spill claims that cannot be represented after transformation.
  Failure discards the complete candidate and leaves the published version
  unchanged.
- A structurally changed formula may lose otherwise preservable lexical trivia
  because this slice deliberately chooses safe full printing. A future partial
  rewriter requires its own preservation decision and compatibility evidence.
- Row deletion follows as a separate vertical after settling the durable
  representation and printing of references whose target is removed.

## Rejected Alternatives

### Build a generic participant framework first

Rejected because only current participants can supply real policies. A registry
or trait hierarchy would speculate about future feature semantics and make the
first command depend on abstractions with one implementation.

### Mutate cells and then rewrite formulas and names from the draft

Rejected because participants would observe different coordinate spaces and
the result would depend on mutation order.

### Preserve every retained presentation after formula transformation

Rejected because retained reference tokens can contradict changed semantic IR.
Canonical formula meaning wins and deterministic printing is already the safe
fallback contract.

### Implement insertion and deletion together

Rejected for the first slice because deletion must represent a removed target
durably and prevent later same-coordinate content from silently repairing the
reference. Insertion does not require that unresolved semantic choice.
