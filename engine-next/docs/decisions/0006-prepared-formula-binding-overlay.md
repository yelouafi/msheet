# Decision 0006: Prepared Formula as a Binding Overlay

Date: 2026-08-24

Status: superseded by Decision 0011

## Context

Canonical formulas deliberately retain contextual targets such as current-sheet
cell references and unqualified names. Calculation must resolve those targets
for one exact workbook version and formula placement. Missing targets also need
runtime-only symbol identities for dependency tracking.

One option is to bind the canonical formula into a third AST parameterized by
prepared targets. That would duplicate the complete expression tree for every
placement, blur the canonical source of truth, and make prepared optimization
look durable.

## Decision

A prepared formula is an immutable, rebuildable binding overlay over one shared
canonical formula value. It contains:

- shared immutable ownership of the canonical AST;
- one exact runtime/workbook read identity;
- one exact formula placement;
- deterministic entries mapping reference occurrence IDs to prepared targets;
- deterministic exact dependency descriptors derived from those bindings.

The overlay resolves current-sheet targets, relative coordinates, contextual
worksheet-first name lookup, explicit stable identities, and unresolved runtime
symbols. It never modifies or copies the canonical AST.

Prepared targets and dependencies are derived runtime data. They contain no
source tokens, command policy, dirty-graph patches, scheduler edges, evaluator
caches, or mutation authority. The initial implementation may evaluate the
canonical tree while consulting the overlay. A later bytecode or DAG program may
replace that execution representation without changing canonical meaning.

## Consequences

- One canonical formula can be prepared at multiple placements with different
  bindings while retaining identical semantic source.
- Whole-formula sharing remains useful instead of being defeated by a copied
  prepared AST per cell.
- Runtime/version identity and unresolved symbol IDs exist only in the prepared
  module, never in canonical formula types.
- Binding entries are keyed by formula-local occurrence IDs, which are not
  workbook or graph identities.
- Dependency descriptors are exact semantic references, not calculation
  scheduling edges. Conditional-branch scheduling policy remains open.
- Prepared state is dropped and rebuilt rather than serialized as authority.

## Rejected alternatives

### A third `AST<PreparedTarget>`

Rejected because it duplicates expression topology per placement and weakens
the canonical/derived boundary.

### Mutate contextual targets inside the canonical AST

Rejected because one canonical formula may be shared across placements and old
published versions must remain immutable.

### Put prepared bindings in formula presentation

Rejected because presentation is lexical, non-authoritative, and unrelated to
version-bound calculation lookup.
