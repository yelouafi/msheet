# Formula and Calculation

Status: normative architecture detail

Read [`../../NORTH_STAR.md`](../../NORTH_STAR.md) first. This document owns the
formula pipeline and IR, presentation, sharing, function/coercion constraints,
dynamic references and arrays, full-rebuild oracle, and later graph rules.

## Formula Architecture

### Pipeline

At an authoring or format boundary, authored source and explicit formula-language
settings pass through the lexer and parser to produce lossless syntax, a locale-
neutral `ParsedFormula`, and node correspondence.

`SetCellFormula` carries that parsed meaning plus optional validated
presentation. While executing against the evolving private candidate, workbook
preparation uses the single active reference-kernel validator and formula-entry
resolver. It resolves explicit sheet names once into stable `SheetId` targets or
durable broken references, then stores a `Formula` in the target cell. Earlier
reference-free and progressively broader subset validators and resolver entry
points are not retained as parallel public paths.

For calculation, the rebuild iterates formula cells. It uses each cell's ordinary
`CellAddress` to resolve current-sheet and relative references plus contextual
defined names into a temporary occurrence table. The same table emits dependency
edges and supplies the single reference-kernel evaluator, then is discarded
after the snapshot is complete. Entry resolution and rebuild resolution remain
separate because the former creates durable formula meaning while the latter
binds placement-contextual dependencies for one candidate calculation.

The workbook kernel does not accept localized formula text as its semantic
mutation boundary and does not reparse source during rebuild or recalculation.
An optional headless authoring facade may compose parser, printer, and workbook
commands for convenience without moving language settings into canonical
workbook semantics.

The initial implementation evaluates the stored formula tree directly.
Bytecode or compact arenas are introduced only after measurement.

### Formula syntax

The syntax layer owns:

- source spans;
- original or canonical spelling according to the chosen round-trip contract;
- localized function names and separators;
- quoted sheet names;
- unknown or future syntax diagnostics;
- parser and printer behavior.

It may contain presentation names because it represents source text. It is
owned by the `msheet-next-formula` authoring and adapter APIs. Its validated lossless
form may be retained beside the stored formula, but it is never the
authoritative cell meaning.

### Authoring formula input

Parsing produces an immutable locale-neutral `ParsedFormula`. It has stable
operators and function identities and explicit relative/absolute reference
modes, but may still contain user-facing sheet, table, column, or name tokens
that require workbook context.

The parser also produces lossless token/trivia presentation with correspondence
to the parsed nodes. Entry resolution preserves that correspondence in the
stored formula. Input may omit presentation, in which case the deterministic
printer creates it.

A parsed formula is workbook command input. The ordered command resolves its
sheet names against the evolving candidate and target `CellAddress`. Successful
lookups become stable identities; missing lookups become `Broken`. Neither
calculation nor later validation performs name rebinding.

### Stored formula IR

The stored formula owns:

- stable sheet, table, table-column, and defined-name IDs for explicit targets;
- explicit current-sheet context;
- absolute indexes and relative offsets;
- resolved operator and function IDs;
- typed node kinds;
- explicit reference values;
- structural correspondence needed to reconcile lossless presentation without
  making lexical layout semantic.

Parsed and stored formulas use the same occurrence-preserving generic AST shape,
parameterized only by reference-target representation. Each source
occurrence has one exclusively owned tree node and a formula-local occurrence
ID for presentation correspondence. Stored AST nodes do not form a DAG and do
not contain calculation dependency edges. Entry resolution preserves tree shape
and occurrence IDs while replacing parsed sheet names with stable or broken
stored targets.

Each row and column axis is explicitly absolute or relative. A sheet reference
is explicitly current-sheet, a stable sheet identity, or broken. Explicit and
contextual defined-name references retain distinct binding semantics while both
resolve to concrete cell dependencies for this Phase 1 kernel.

An unqualified cell reference such as `A1` uses current-sheet semantics.
Copying or sharing its program on another sheet therefore preserves spreadsheet
meaning. An explicitly qualified reference such as `Revenue!A1` carries the
stable `SheetId`, so renaming the sheet does not rewrite program semantics.

Structural edits transform stored formula nodes directly. A lossless
presentation rewriter then updates affected semantic tokens while carrying
forward untouched tokens and trivia. A deterministic full printer is the
fallback when correspondence is unavailable or unsafe. Source text is never
patched as the authoritative operation.

### Formula sharing

Stored formulas are immutable values and may be hash-consed or interned so
equivalent whole formulas in many cells share one in-memory or storage
representation. Nodes within one stored AST remain distinct semantic
occurrences. Any later common-subexpression representation is rebuildable and
unobservable.
A fill such as `=A1+1`, `=A2+1`, and onward can therefore share the stored
relative formula while each cell supplies its own address.

Sharing does not give a formula durable object identity and is never observable
as aliasing. Each formula cell separately owns its address and lossless
presentation; its contextual bindings, dependencies, and calculated result are
address-specific. Editing one cell creates or selects another immutable
formula value and cannot mutate any other cell that shared the previous value.

Presentation is not part of formula equivalence. Cells with different whitespace
or token layout may share the same formula. Interning may be
enabled, disabled, rebuilt, or represented differently in persistence without
changing workbook meaning.

An interner, when used, owns only a draft-local pool keyed by structural stored
formula equality. It is seeded from the captured canonical version, may reuse
one immutable whole-formula allocation while commands evolve the private
candidate, and is discarded before sealing. Rebuilding or omitting that pool
must not change canonical formulas, cell-owned presentation, dependencies, or
calculated outputs.

The initial engine has no prepared-program identity or cache. Each full rebuild
walks stored formulas directly, resolves references from the containing
`CellAddress`, and discards those temporary bindings after evaluation. A later
compiled representation requires measurement and must remain unobservable.

Source-parser caches belong to the authoring boundary and cannot affect workbook
answers. They never enter formula identity or calculation semantics.

### Functions and coercion

Function metadata describes at least:

- stable function ID;
- accepted arity;
- argument evaluation policy;
- scalar/reference/array acceptance;
- coercion policy;
- broadcasting or aggregation mode;
- return category;
- volatility category;
- dependency/read policy.

Individual function implementations must not invent their own variants of
generic spreadsheet coercion.

The Phase 1 subset contains only zero-argument `RAND`. Formula evaluation
derives its value on demand from the explicit epoch seed and stable occurrence
key. Full rebuild performs no random-occurrence discovery or allocation pass;
ambient randomness, dependency scheduling, and unrelated formula occurrences
cannot affect the result. Broader function metadata and families remain Phase 3
work.

Reference-returning functions such as `OFFSET` and reference forms of `INDEX`
remain references until a consuming operation explicitly dereferences them.

### Dynamic and indirect references

Dynamic references require an explicit dependency policy:

- initial conservative invalidation by sheet or structure; or
- traced reads followed by a controlled dependency update phase.

Custom functions cannot read arbitrary workbook state invisibly. Reads must be
declared or traced. Async external-data functions remain outside the formula VM;
external results arrive through commands and trigger a new calculation.

### Dynamic arrays

Dynamic arrays are first-class:

- one formula anchor;
- one calculated array value;
- one derived spill footprint;
- ordinary canonical input may replace a published spill child and block its
  former anchor;
- structural edits preflight separately against the published footprint;
- changing the anchor removes or replaces the derived footprint atomically.

Full recalculation produces all anchor results before spill projection. A valid
array footprint includes its anchor and every row-major element, including a
one-cell array's one-cell footprint. Projection fails when the footprint exceeds
the coordinate domain or any non-anchor address has ordinary canonical cell
content. A blocked anchor publishes scalar `#SPILL!` with no footprint or spill
children.

Desired footprints are planned as one set and installed in captured claim
priority. Successful claims from the base snapshot are attempted before new or
previously failed contenders. The first accepted footprint keeps every claimed
address; each later overlapping anchor publishes `#SPILL!`. A canonical write
to an incumbent anchor or child invalidates that claim, while clearing an
untouched derived child is a no-op. Successful footprints, their visible scalar
elements, address-to-anchor ownership, and claim order publish together. See
[Decision 0019](../decisions/0019-incumbent-spill-claims.md).

The captured claim seed is an explicit calculation input, not an evaluation
schedule or hidden cache. Initial workbook construction and imports without
retained claim metadata supply an empty seed. After seeded contenders are
attempted, remaining array anchors use stable address order; the successful
projection order is captured in the resulting `CalculationSnapshot` for the
next rebuild. Exact persistence must preserve this seed as described in
[`boundaries-and-storage.md`](boundaries-and-storage.md).

## Calculation Model

### Oracle first

The first correct engine performs full program rebuild and full recalculation
after every semantic mutation. It prioritizes clarity and diagnostic power over
speed.

The core invariant for every later optimization is that optimized calculation
for a canonical workbook, epoch, and captured spill-claim seed produces exactly
the same observable result as rebuilding and recalculating everything with
those same three inputs.

No incremental algorithm is accepted without a rebuild comparison path.

### Initial calculation algorithm

The initial implementation:

1. captures the base snapshot's successful spill-claim seed and applies ordered
   command invalidations and new formula contenders;
2. iterates every stored formula from its ordinary `CellAddress`;
3. resolves current-sheet, stable-sheet, absolute, and relative targets into
   rebuild-local occurrence tables;
4. rebuilds the exact dependency index;
5. finds strongly connected components with a non-recursive algorithm;
6. evaluates in a deterministic order;
7. projects arrays in captured-seed order followed by stable address order and
   constructs the complete calculation snapshot;
8. validates spills and published value invariants;
9. returns either a valid snapshot or explicit command failure/diagnostics.

Cycle discovery uses strongly connected components from the first oracle
implementation. It is not deferred until incremental calculation. A cyclic SCC
returns an explicit cycle value while iterative calculation is disabled, and
unrelated acyclic components continue evaluating normally. Optional iterative
calculation within cyclic SCCs is a separate future semantic feature.

Whether dependency discovery is structural or branch-sensitive is also a
separate semantic decision. The engine must not accidentally inherit that
choice from the evaluator's control flow.

### Later incremental graph

Incremental calculation is a later optimization. When introduced, it must have:

- contiguous internal node IDs where measurements justify them;
- forward dependencies and reverse dependents with asserted inverse invariants;
- dirty reasons rather than one untyped dirty flag;
- range vertices or an equivalent range dependency representation that avoids
  one edge per cell for large ranges;
- reusable chained sub-ranges for associative aggregates over growing ranges;
- sparse indexes for full-row and full-column dependencies, avoiding a scan of
  every registered infinite range on every write;
- explicit volatile and structural dependency categories;
- deterministic scheduling;
- a threshold at which full rebuild is selected instead of incremental update;
- development/test differential validation against full rebuild.

The optimized calculation graph is not the semantic dependency API. Range
vertices, chaining, aggregation nodes, and other scheduling optimizations may
make its edges differ from the precedents a user or diagnostic tool expects.
Semantic precedent/dependent queries are derived from stored formula meaning and
address-based resolution, or from a separate exact index, and must document any
intentional expansion limits.

Every graph cache and auxiliary index declares its key, owning version,
invalidation events, rebuild path, and differential oracle. Result propagation
uses spreadsheet value equality, not host object identity.

Imported XLSX calculation chains are never used as the engine dependency graph.
