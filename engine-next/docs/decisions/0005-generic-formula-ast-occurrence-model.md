# Decision 0005: Generic Formula AST and Occurrence Model

Date: 2026-08-24

Status: accepted; formula type-state terminology superseded by Decision 0012

## Context

The first formula implementation represented unbound and canonical formulas as
separate node enums inside a topologically ordered arena. Child node IDs formed
edges, and validation permitted one child to have multiple parents. Although
this was intended as a flat AST encoding, it exposed DAG semantics and duplicated
the complete expression shape across binding stages.

DAG sharing is not source meaning. Two textual occurrences need distinct nodes
for lossless presentation correspondence and semantic rewrites, even when their
subexpressions are equal. Internal sharing is a prepared-program optimization.

## Decision

Unbound and canonical formulas use one immutable, occurrence-preserving generic
AST shape parameterized by reference-target representation.

- `UnboundFormula` is the generic AST instantiated with unbound references.
- `CanonicalFormula` is the same AST instantiated with canonical references.
- Binding maps the reference parameter while preserving expression shape and
  formula-local occurrence IDs.
- Every child is exclusively owned by one parent. A semantic occurrence cannot
  have multiple parents.
- Formula-local node IDs identify occurrences for presentation correspondence;
  they are not workbook identities, graph identities, or sharing keys.
- Canonical formula equality compares the complete tree and semantic targets,
  not pointer identity or presentation.
- Whole immutable canonical formula values may be interned across cells.
- Prepared programs may later deduplicate equal subexpressions or use a DAG, but
  that representation is rebuildable and non-canonical.
- The calculation dependency graph remains a separate structure connecting
  cells, ranges, names, and other semantic owners. It is not the formula AST.

The initial Rust representation uses ordinary owned tree nodes. A later storage
representation may flatten the tree for measured reasons only if it continues
to enforce single-parent occurrence semantics and does not expose graph meaning.

## Consequences

- Unbound and canonical expression variants cannot drift independently.
- Binding cannot accidentally change formula topology.
- Repeated source occurrences retain distinct presentation correspondence.
- Canonical IR does not encode common-subexpression optimization.
- Tree validation focuses on unique, dense occurrence IDs rather than cycle,
  reachability, or topological-edge validation; ownership establishes the tree.

## Rejected alternatives

### Separate unbound and canonical node enums

Rejected because their expression structure is identical and duplication makes
binding-stage drift likely.

### Canonical formula DAG

Rejected because sharing source occurrences makes token correspondence and
semantic rewriting ambiguous. Optimization belongs to prepared runtime.

### Calculation dependency edges inside formula IR

Rejected because dependency scheduling is version- and placement-specific
derived runtime, not durable formula meaning.
