# Decision 0030: Range-Copy Vertical

Date: 2026-08-29

Status: accepted

## Context

Range copy shares rectangular source-to-target geometry with range move, but it
retains the source, does not retarget external references or existing defined
names, and rebases copied formulas from their new placement. Derived spill
children are not canonical cells, and cross-sheet copies of contextual
worksheet-local names expose behavior that a headless command cannot leave to a
modal prompt.

The contract was established from the existing semantic model plus a repeatable
Excel desktop matrix rather than by composing clear and set-cell commands or by
copying the current engine's behavior.

## Decision

- `RangeCopy` is a distinct normalized positional value with one non-empty
  half-open source `CellRange` and a same-shaped target derived from a target
  top-left `CellAddress`. Target extent overflow rejects preparation.
- Source and target may overlap, cross worksheets, or be identical. An identical
  copy is a semantic no-op after validating that no irrelevant conflict choices
  were supplied.
- Canonical projection uses one complete before-state. The source remains. The
  complete canonical target is cleared, including target cells paired with
  absent source positions, then each canonical source cell is copied to its
  corresponding target. Destination writes win under same-sheet overlap.
- Existing formula cells outside the target and every existing direct-cell
  defined-name target remain unchanged. Copy never applies move's source-follow
  or destination-invalidating external-target transform.
- Copied formulas retain their stored cell-reference encodings and formula-local
  occurrence IDs. Relative axes therefore resolve from the new placement;
  absolute axes remain absolute. Current-sheet references use the target sheet,
  explicit sheet and defined-name identities remain explicit, and broken or
  deleted targets retain their durable meaning.
- A copied contextual name remains contextual. If a cross-sheet copied formula's
  lookup resolves to a source worksheet-local definition and the destination has
  no same-lookup local definition, preparation allocates one destination-local
  copy. A direct target on the source sheet keeps its coordinate and substitutes
  the destination sheet; an explicitly other-sheet or deleted target is retained.
- When the destination already owns the same local lookup, `CopyRange` requires
  one resolution keyed by the source `DefinedNameId`. `UseDestination` creates
  no definition and leaves the copied lookup unchanged. `RenameCopied` creates
  a workbook-scoped definition under the caller-supplied name, applies the same
  direct-target projection, and rewrites only copied contextual occurrences of
  the conflicting lookup.
- A missing resolution returns `RangeCopyNameConflict`. Duplicate or unused
  resolutions and a rename that collides with a destination-local or workbook
  lookup are typed failures. Failure discards the complete candidate and consumes
  no durable identity. Successful results report every source and copied name ID.
- A contextual lookup resolving only to a workbook definition, or currently
  resolving to nothing, creates no definition. Its copied occurrence remains a
  normal live contextual lookup at the destination placement.
- Derived spill children are not canonical copy payload. Selecting children
  without their anchor copies no child values and leaves the source claim intact.
  Selecting the anchor retains the source claim and makes the copied formula a
  new destination contender; rebuild derives its new footprint.
- A stationary destination claim is removed when its canonical anchor is in the
  target, including when paired with an absent source cell. A destination child
  invalidates its claim only when actual canonical copied content lands there;
  an absent source position over a child leaves the claim intact. These partial
  intersections do not reject the command.
- Later commands in one ordered batch observe the copied canonical destination,
  while the batch still performs one rebuild and publication.

## Consequences

- Copy and move share only geometry. Their physical source handling, external
  reference behavior, contextual-name rules, and spill-claim projection remain
  distinct implementations and contracts.
- Range copy can allocate stable defined-name identities even though it is
  primarily positional. Allocation occurs during preparation and is surfaced in
  the typed command result and ordinary change set.
- A host that receives `RangeCopyNameConflict` can present Excel-equivalent
  choices and retry with explicit policy. The kernel never blocks on UI or
  silently chooses one branch.
- The independent eager oracle reproduces canonical before-state copying,
  formula copy mapping, name planning and allocation, errors, and recalculation
  without calling production structural or formula-copy services.

## Compatibility Evidence

The contract was checked on 2026-08-29 against Microsoft Excel desktop 16.111.3
using native `copy range ... destination ...` in disposable unsaved workbooks.
The matrix covered ordinary overwrite, same-sheet overlap, absent source
positions, formula rebasing, external formulas and defined names, cross-sheet
copy, source spill children and anchors, and destination spill children and
anchors.

Excel automatically created a destination worksheet-local definition when a
copied contextual formula used a source-local name absent from the target. When
the target already had that lookup, Excel prompted: **Yes** used the destination
definition; **No** requested a new spelling, rewrote the copied formula, and
created a workbook-scoped definition targeting the destination sheet. The
headless policy models both branches explicitly.

## Rejected Alternatives

### Reuse range move and skip the source clear

Rejected because move rewrites external targets and freezes cross-sheet
contextual names, both of which are wrong for copy.

### Always use the destination definition on conflict

Rejected because it silently discards Excel's rename-copied branch and prevents
the host from preserving source-local meaning under a new name.

### Always clone or auto-rename a conflicting definition

Rejected because name generation would introduce an unstated normalization and
presentation policy, and Excel exposes the choice to the user.

### Treat spill children as copied scalar values

Rejected because Excel ignores derived children as physical copy payload. A
selected anchor instead creates a new formula and spill through recalculation.
