# Decision 0004: Initial Formula Presentation Preservation Scope

Date: 2026-08-24

Status: superseded by Decision 0021

## Context

Canonical formula IR is authoritative, while token spelling, trivia, quoting,
and localized names are cell-owned presentation. The exact preservation matrix
for rename, copy/fill, and structural rewrites is still open, but the initial
formula boundary needs a concrete no-op and mismatch policy.

Lossless syntax is produced together with semantic nodes by an authoring parser
or format adapter. Binding keeps the occurrence IDs and tree shape unchanged, so
valid correspondence can transfer without reparsing source. Direct canonical
input may have no such presentation.

## Decision

For the initial Phase 0 formula contract:

- a no-op binding may preserve every token and trivia slice exactly when the
  originating boundary has validated the syntax and structural correspondence
  covers every semantic node without out-of-bounds links;
- presentation is stored separately from `CanonicalFormula` and is excluded
  from canonical equality and sharing;
- direct canonical input without validated presentation receives deterministic
  full-printer output;
- missing, incomplete, stale, or structurally invalid correspondence triggers
  deterministic full printing; it never changes or rejects valid canonical
  meaning;
- the full printer emits complete node correspondence for its regenerated
  output;
- semantic rewrites do not patch source text as authority.

This decision does not define token preservation for identity rename, copy,
fill, row/column edits, range moves, or other structural rewrites. Those cases
remain explicit semantic-contract work before their commands are implemented.

## Consequences

- Whitespace-only presentation differences can coexist with identical canonical
  formulas.
- Formula binding can transfer correspondence because it preserves occurrence
  IDs and tree shape.
- A format or authoring boundary remains responsible for validating that token
  spellings correspond to the unbound semantic nodes it emits. The workbook
  never reparses retained presentation to establish formula meaning.
- A presentation mismatch cannot corrupt calculation semantics.
- Later partial rewriters need their own preservation matrix and tests.

## Rejected alternatives

### Settle every rewrite category now

Rejected because structural command semantics and compatibility evidence do not
yet exist in `engine-next`.

### Preserve arbitrary source strings without node correspondence

Rejected because rewrites could not distinguish unchanged trivia from affected
semantic tokens.

### Reject canonical formulas when presentation is invalid

Rejected because presentation is non-authoritative and deterministic printing
can recover it without changing workbook meaning.
