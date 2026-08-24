# Decision 0001: Canonical Formula IR Boundary

Date: 2026-08-24

Status: accepted

## Context

The workbook needs one authoritative representation for formula meaning. The
candidate boundaries were authored formula source, a source-oriented syntax
tree, a durable semantic representation, or the placement-specific executable
IR used by calculation.

Formula source and source syntax depend on formula language, separators,
dialect, spelling, and presentation names. Making either authoritative would
force canonical rebuilds and structural edits to reparse or rewrite text and
would weaken stable-ID rename semantics.

The prepared executable IR is also unsuitable. It contains bindings and derived
data for one workbook version and formula placement and may later include graph
identities, caches, compact programs, or other replaceable optimizations.

## Decision

The canonical workbook stores an immutable, serializable, versioned
`CanonicalFormula` as the authoritative formula value.

- Formula source is parsed outside the workbook using explicit language and
  dialect settings.
- Parsing produces a locale-neutral `UnboundFormula`.
- `SetCellFormulaCommand` accepts either an `UnboundFormula` or a direct
  `CanonicalFormula`; it never accepts localized source text or a prepared
  executable program.
- Transaction preparation runtime-validates both forms against the captured
  base workbook and target placement.
- Binding an unbound formula creates the candidate's `CanonicalFormula` using
  stable IDs for explicit targets, relative/absolute axes, contextual lookup
  nodes, and durable unresolved-symbol policy.
- Calculation prepares rebuildable, placement-specific programs, dependencies,
  and contextual bindings from canonical formulas.
- Authored source may be retained as optional presentation/provenance, but it is
  never reparsed to determine workbook meaning.

## Consequences

- Sheet, table, column, and defined-name renames can operate on identities and
  printers instead of authoritative formula text.
- Structural edits transform canonical formula nodes directly.
- Formula text entry requires an authoring facade or parser before dispatching a
  workbook command.
- Programmatic clients and native-format loaders can use a semantic API without
  converting formulas to text.
- The canonical formula schema requires explicit IR versioning, validation, and
  native-format migrations.
- Optional authored presentation needs an explicit regeneration, invalidation,
  or discard rule after semantic changes.
- Unsupported external formulas require a separate opaque-preservation policy;
  they cannot masquerade as validated canonical formulas.

## Rejected alternatives

### Authored source as canonical data

Rejected because language syntax and presentation names would become calculation
authority and structural operations would require reparsing or textual rewriting.

### Source-oriented AST as canonical data

Rejected because it retains language/presentation concerns and lacks bound
workbook identity semantics. It remains useful at authoring and format boundaries.

### Prepared executable IR as canonical data

Rejected because it is placement- and version-specific derived state. Persisting
it as authority would couple workbook meaning to graph layout, caching, evaluator
implementation, and optimization choices.
