# Decision 0001: Canonical Formula IR Boundary

Date: 2026-08-24

Status: accepted; command-input and prepared-runtime portions superseded by Decision 0011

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

The authoritative formula representation lives inside the Rust semantic kernel
chosen by
[`0002-rust-kernel-and-wasm-boundary.md`](0002-rust-kernel-and-wasm-boundary.md).
Its semantic requirements are independent of the Rust storage layout and Wasm
wire representation.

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
  nodes, and the unresolved-lookup policy recorded in
  [`0003-unresolved-formula-symbol-ownership.md`](0003-unresolved-formula-symbol-ownership.md).
- Calculation prepares rebuildable, placement-specific programs, dependencies,
  and contextual bindings from canonical formulas.
- Understood formulas retain a lossless token/syntax companion with trivia and
  correspondence to canonical formula nodes. It is never reparsed to determine
  workbook meaning.
- Semantic rewrites update canonical nodes first. A presentation rewriter
  preserves tokens and trivia for unchanged nodes and regenerates affected
  semantic tokens. A deterministic full printer is the fallback.
- Equivalent immutable canonical formulas may be interned across cells. Each
  cell still owns its placement and presentation, and prepared bindings,
  dependencies, and results remain placement-specific.
- Unbound and canonical formulas share one occurrence-preserving generic AST
  shape. Binding changes reference-target representation without introducing
  canonical node sharing; internal DAGs are prepared-runtime optimizations.
- JavaScript authoring and format adapters cross the Wasm boundary through
  validated unbound or canonical formula payloads. They never receive a mutable
  reference to stored canonical formula IR.

## Consequences

- Sheet, table, column, and defined-name renames can operate on identities and
  printers instead of authoritative formula text.
- Structural edits transform canonical formula nodes directly.
- Formula text entry requires an authoring facade or parser before dispatching a
  workbook command.
- Programmatic clients and native-format loaders can use a semantic API without
  converting formulas to text; deterministic printing supplies their initial
  presentation.
- The canonical formula schema requires explicit IR versioning, validation, and
  native-format migrations.
- Lossless presentation needs stable node correspondence and an explicit
  preservation matrix for rename, copy/fill, and structural rewrites.
- Untouched whitespace and lexical layout can survive a semantic rewrite while
  affected identifier spelling or casing is regenerated from current identities.
- Identity rename marks its linked identifier tokens as affected even when the
  canonical node retains the same stable ID.
- Presentation-only edits are durable document changes but can reuse equivalent
  prepared runtime and calculation results.
- Canonical and prepared sharing are unobservable optimizations, not durable
  formula identity; editing one cell cannot mutate another sharing cell.
- Rust sharing uses immutable ownership. Formula interning cannot expose
  interior mutation or make one cell's edit visible through another cell.
- Semantic IR always wins if presentation correspondence is stale or ambiguous.
- Unsupported external formulas require a separate opaque-preservation policy;
  they cannot masquerade as validated canonical formulas.

## Rejected alternatives

### Authored source as canonical data

Rejected because language syntax and presentation names would become calculation
authority and structural operations would require reparsing or textual rewriting.

### Source-oriented AST as canonical data

Rejected because it retains language/presentation concerns and lacks bound
workbook identity semantics. A lossless form remains useful at authoring and
format boundaries and as non-authoritative formula presentation.

### Prepared executable IR as canonical data

Rejected because it is placement- and version-specific derived state. Persisting
it as authority would couple workbook meaning to graph layout, caching, evaluator
implementation, and optimization choices.
