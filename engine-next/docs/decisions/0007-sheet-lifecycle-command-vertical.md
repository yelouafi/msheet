# Decision 0007: Sheet Lifecycle Command Vertical

Date: 2026-08-24

Status: accepted

## Context

The ownership spine could publish a sealed recalculation candidate, but it did
not yet prove that typed workbook intent could mutate canonical state through
the same boundary. Sheet lifecycle is the smallest useful vertical because a
sheet must survive presentation rename through stable identity and later cell
and formula commands require a concrete placement target.

Worksheet lookup normalization must also be deterministic. Performing implicit
locale-sensitive normalization inside the kernel would introduce an ambient
semantic input before that compatibility policy is settled.

## Decision

Canonical workbooks contain at least one ordered worksheet. Each worksheet has
a stable `SheetId` and a `SheetName` containing both authored display text and
an explicitly boundary-normalized lookup key. Commands target stable IDs, not
names.

The initial command boundary supports add, rename, delete, and ordered atomic
batches. Preparation applies a command to one private copy-on-write candidate.
Worksheet identity allocation is candidate-local until publication; failed or
stale preparation cannot consume an identity in the published runtime.

Deleting the only worksheet is invalid. Add and rename reject a lookup key
already owned by another worksheet. A rename may change display spelling while
retaining the same stable identity and lookup key.

Command results describe the intent that completed. Change sets are derived
from the base and final candidate rather than accumulated command events. They
therefore coalesce repeated renames and omit worksheets both added and removed
inside one batch. Changes are ordered as base-order deletions followed by
candidate-order additions and renames, then calculation-epoch change.

The testkit owns an independent eager worksheet oracle. Seeded command sequences
compare results, failures, final order, names, and identities against the
production command path.

## Consequences

- Rename changes worksheet presentation and lookup spelling without changing
  semantic identity.
- Invalid commands and failing batches have zero observable effect.
- A successful batch publishes one workbook version and one coalesced change
  set.
- Sheet-name normalization remains an explicit authoring or adapter boundary
  responsibility.
- The current constructor accepts one initial worksheet. General native loading
  of validated multi-sheet canonical state remains later format-boundary work.
- Cell storage, formulas, calculation graphs, and Wasm handles remain outside
  this vertical.

## Rejected alternatives

### Target sheets by name

Rejected because rename would change semantic identity and make references
dependent on presentation spelling.

### Normalize names from ambient locale

Rejected because identical commands could mean different things on different
hosts.

### Record command events directly as the change set

Rejected because intermediate batch edits are not published observable state
and repeated edits must coalesce to their final difference.

### Reserve identities before preparation succeeds

Rejected because failed commands would mutate runtime allocation state despite
publishing no workbook change.
