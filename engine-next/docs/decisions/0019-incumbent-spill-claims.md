# Decision 0019: Incumbent Spill Claims

Date: 2026-08-27

Status: accepted

Supersedes: [Decision 0017](0017-atomic-spill-projection.md)

## Context

Decision 0017 made spill projection order-independent: every array involved in
a dynamic overlap failed, and commands rejected writes to published spill
children. Direct compatibility experiments against current Excel for Mac
showed different semantics.

When two otherwise-valid arrays overlap, the currently successful spill keeps
its cells and the later contender publishes `#SPILL!`. If the incumbent is
first blocked by canonical content, another array may claim the released cells.
Removing the canonical blocker does not let the former incumbent preempt the
new successful spill, even after a full recalculation. Removing the new
incumbent lets the still-present failed formula spill again.

Excel also accepts literal, scalar-formula, and array-formula input targeted at
a spill child. The input becomes ordinary canonical content, the old array is
blocked, and its former derived children disappear. Clearing an untouched spill
child is a no-op because the child has no canonical content to clear.

## Decision

- A calculation snapshot records the ordered anchors of its successful spill
  claims and classifies that order as retained calculation input for the next
  rebuild. Spill children and their values remain derived snapshot state.
- Candidate recalculation seeds projection with the base snapshot's still-live
  successful claims. Incumbents are attempted before unclaimed array anchors.
- An array succeeds only when its footprint fits the coordinate domain, has no
  non-anchor canonical content, and does not overlap an already accepted claim.
  A rejected array publishes scalar `#SPILL!` and no footprint.
- A formula or literal write to an incumbent's anchor or child invalidates that
  claim before candidate projection. A formula write becomes a new contender at
  the end of the candidate's ordered priority.
- Clearing an untouched spill child preserves the incumbent claim. Clearing an
  anchor invalidates its claim. If an earlier command in the same batch first
  materialized canonical content at that child, clearing it clears that content;
  the already-invalidated old claim is not restored during command staging.
- Ordered batch formula writes retain command order as their contender order.
  Array anchors with no retained or command-derived priority use stable address
  order as the deterministic import/initialization fallback.
- Initial construction and import without retained claim metadata pass an empty
  seed. The resulting successful address-ordered claims are captured in the new
  snapshot rather than relying on an ambient calculation schedule.
- Claim priority belongs to a successful spill, not permanently to a formula
  revision. Failed anchors remain eligible and can succeed after the incumbent
  or other obstruction disappears.

## Consequences

- Full recalculation remains deterministic for one canonical workbook plus its
  captured spill-claim seed, but canonical content alone no longer completely
  determines overlap winners.
- Retained workbook versions preserve exact spill arbitration through their
  immutable calculation snapshots. A future persistence format that promises
  exact Excel-compatible reopening must serialize successful claim order, or
  equivalent calculation-chain metadata, without materializing spill children.
  A format that omits the seed has deterministic empty-seed initialization but
  does not preserve exact incumbent precedence.
- Command handling accepts writes to spill children. Other operations that need
  structural preflight may still protect complete spill footprints separately.
- The initial formula evaluator can remain scalar-producing; focused projection
  tests inject arrays and verify incumbent lifecycle semantics.

## Rejected Alternatives

### Keep all conflicting arrays failed

Rejected because it contradicts observed Excel behavior and prevents a
previously successful spill from remaining visible when a later array overlaps.

### Give permanent priority to formula creation order

Rejected because the compatibility experiment showed that a blocked former
incumbent does not reclaim cells from a newer successful spill after its blocker
is removed.

### Persist spill children canonically

Rejected because children are still calculated projection. Only successful
claim precedence must survive between calculated states.
