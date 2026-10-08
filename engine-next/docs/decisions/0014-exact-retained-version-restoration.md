# Decision 0014: Exact Retained-Version Restoration

Date: 2026-08-26

Status: accepted

## Context

Phase 1 requires undo and redo to restore an exact retained workbook version,
including its calculation snapshot and epoch. Replaying an inverse command or
recalculating would not reproduce volatile results and would make restoration
depend on feature-specific inverse logic.

Restoration also exposes an ABA hazard in the existing publication check. A
runtime can publish version V3, restore V2, and then restore V3. A transaction
prepared against the first publication of V3 must remain stale even though V3
is current again. Comparing only `WorkbookVersionId` cannot distinguish those
runtime states.

## Decision

The session or future host owns the undo/redo timeline. The workbook engine
exposes a separate sealed `PreparedRestoration` capability rather than encoding
restoration as a `WorkbookCommand`. Restoration is publication of an existing
immutable semantic graph, not a command that creates new workbook meaning.

Every `WorkbookVersion` records the `RuntimeId` that issued it. Restoration
preparation accepts only a retained version from the same runtime, derives a
deterministic change set from the currently published version to the target,
and seals the target together with the current publication guard. Publication
then installs the retained canonical workbook, calculation snapshot, epoch, and
dependency index as one exact unit. It performs no parsing, recalculation,
semantic ID allocation, or workbook-version allocation.

Each runtime also owns a monotonic `RuntimeRevision`. Every command publication,
including an explicit `Recalculate` command, and every restoration publication
advances that revision. Prepared transactions and restorations capture both
their base workbook version and base runtime revision, but freshness is decided
by the runtime revision. A workbook version identity may move backward or
forward during undo and redo; the runtime revision never moves backward. This
prevents stale prepared work from becoming publishable again after an undo/redo
ABA sequence.

Restoration does not rewind the high-water marks for workbook-version,
worksheet, or defined-name allocation. A new command after undo therefore
creates fresh identities rather than reusing identities that may remain visible
through retained redo or historical versions. This is a runtime-local
non-reuse rule and does not settle the later durable/imported ID-generation
strategy.

## Consequences

- Undo and redo reproduce exact calculated values and calculation epochs.
- Restoration cost is structural sharing plus deterministic change-set
  derivation; it does not include full recalculation.
- `WorkbookVersionId` identifies immutable workbook content but is not a
  publication-freshness counter.
- Foreign retained versions and stale restoration capabilities fail without
  observable runtime changes.
- Branching after undo cannot recycle version, sheet, or defined-name IDs.
- A future bounded-history policy can release retained handles without changing
  engine restoration semantics.

## Rejected alternatives

### Replay inverse commands

Rejected because inverse logic is feature-specific and cannot reproduce an
exact volatile calculation snapshot without retaining that snapshot anyway.

### Recalculate the retained canonical workbook

Rejected because recalculation may observe a different epoch and therefore does
not restore the exact published version.

### Use workbook version identity as the freshness token

Rejected because restoring a previously current version creates an ABA sequence
in which stale prepared work can have the same base version identity as the
current runtime.

### Rewind identity allocators with the restored version

Rejected because retained future versions may still contain those identities;
reuse would make stable identity ambiguous across runtime history.
