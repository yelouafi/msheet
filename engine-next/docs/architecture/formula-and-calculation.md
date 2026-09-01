# Formula and Calculation

Status: normative architecture detail

Read [`../../NORTH_STAR.md`](../../NORTH_STAR.md) first. This document owns the
formula pipeline and IR, deterministic printing, formula ownership,
function/coercion constraints, dynamic references and arrays, full-rebuild
oracle, and later graph rules.

## Formula Architecture

### Pipeline

At an authoring or format boundary, authored source and explicit formula-language
settings pass through a lexer and parser to produce a locale-neutral
`ParsedFormula`.

`SetCellFormula` carries only that parsed meaning. While executing against the
evolving private candidate, workbook preparation uses the single active
reference-kernel validator and formula-entry resolver. It resolves explicit
sheet names once into stable `SheetId` targets or durable broken references,
then stores a `Formula` in the target cell. Earlier reference-free and
progressively broader subset validators and resolver entry points are not
retained as parallel public paths.

For calculation, the rebuild iterates formula cells. It uses each cell's ordinary
`CellAddress` to resolve current-sheet and relative references plus contextual
defined names into a temporary occurrence table. The same table emits dependency
edges and supplies the single reference-kernel evaluator, then is discarded
after the snapshot is complete. Entry resolution and rebuild resolution remain
separate because the former creates durable formula meaning while the latter
binds placement-contextual dependencies for one candidate calculation.

The workbook kernel does not accept localized formula text as its semantic
mutation boundary and does not reparse source during rebuild or recalculation.
`CanonicalWorkbook::formula_text` derives deterministic text lazily from stored
meaning and the names in that exact workbook snapshot. An optional headless
authoring facade may compose parser, printer, and workbook commands for
convenience without moving language settings into canonical workbook semantics.

The initial implementation evaluates the stored formula tree directly.
Bytecode or compact arenas are introduced only after measurement.

### Formula source and printing

The syntax layer owns:

- source spans;
- original or canonical spelling according to the chosen round-trip contract;
- localized function names and separators;
- quoted sheet names;
- unknown or future syntax diagnostics;
- parser and printer behavior.

It may contain presentation names because it represents source text. It is
owned by authoring and adapter boundaries. The current canonical workbook does
not retain it.

The formula crate provides a deterministic full printer for stored `Formula`
meaning. Printing receives current display names explicitly and returns complete
normalized text. It is a pure read: generated text is not stored in canonical
cells or written back into a published version.

### Authoring formula input

Parsing produces an immutable locale-neutral `ParsedFormula`. It has stable
operators and function identities and explicit relative/absolute reference
modes, but may still contain user-facing sheet, table, column, or name tokens
that require workbook context.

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
- dense formula-local occurrence identities required by occurrence-sensitive
  semantics such as deterministic volatility.

Parsed and stored formulas use the same occurrence-preserving generic AST shape,
parameterized only by reference-target representation. Each semantic occurrence
has one exclusively owned tree node and a formula-local occurrence ID. Stored
AST nodes do not form a DAG and do not contain calculation dependency edges.
Entry resolution preserves tree shape and occurrence IDs while replacing parsed
sheet names with stable or broken stored targets.

Each row and column axis is explicitly absolute or relative. A sheet reference
is explicitly current-sheet, a stable sheet identity, or broken. Explicit and
contextual defined-name references retain distinct binding semantics while both
resolve to concrete cell dependencies for this Phase 1 kernel.

An unqualified cell reference such as `A1` uses current-sheet semantics.
Storing equivalent formula meaning on another sheet therefore preserves
spreadsheet meaning. An explicitly qualified reference such as `Revenue!A1` carries the
stable `SheetId`, so renaming the sheet does not rewrite program semantics.

Structural edits transform stored formula nodes directly. They do not rewrite
or regenerate formula text because text is derived only when requested.

`FormulaIrVersion::V1` distinguishes three direct-cell states:

- `Cell` retains absolute indexes or relative offsets. A relative coordinate
  that currently resolves outside the domain is raw placement-dependent invalid
  encoding and may resolve differently under formula-copy rebasing.
- `InvalidCell` is a payload-free durable marker created when a
  meaning-preserving structural edit relocates the formula owner while its raw
  direct-cell encoding is already invalid. It prevents the old offset from
  becoming valid at the new placement.
- `DeletedCell` is a payload-free durable marker for a once-valid target removed
  or invalidated by deletion or destination overwrite.

Both markers always resolve and print as `#REF!`, contribute no dependency,
remain unchanged by every later structural command, and never rebind. They are
distinct from one another, from broken sheet identity, and from unresolved-name
intent. V1 includes all three states. No native stored-formula serializer or
migration currently exists; the future native schema must encode the states
distinctly and any incompatible semantic change requires an explicit formula-IR
version and migration decision. See
[slice 0031](../slices.md#slice-0031).

V1 also stores one finite rectangular reference as a shared sheet target plus
two inclusive endpoint encodings. Each endpoint axis independently retains its
absolute index or relative offset. Rebuild resolution converts that durable
meaning into one normalized half-open `CellRange`; canonical formulas never
contain expanded cell addresses or captured values. `InvalidRange` and
`DeletedRange` are the corresponding permanent payload-free `#REF!` states.

The active range-consuming surface is deliberately narrow: a bounded,
single-sheet range may appear directly in `SUM`, `COUNT`, `COUNTA`, `MIN`,
`MAX`, and `AVERAGE`, as the first argument of reference-form `INDEX`, or as
the second argument of exact-mode `MATCH`.
`INDEX` accepts only a direct cell, range, or cell-valued name as its source;
computed arrays and multi-area sources remain unsupported. Full-row and
full-column references, unions, intersections, multi-area references, and
array lifting remain unsupported. The aggregates stream populated cells
through a read-only reference boundary without allocating a rectangular value
matrix. Evaluation retains whether each value was supplied directly or read
through a cell/range reference because spreadsheet coercion, error, and
inclusion rules depend on that origin.

The full-rebuild dependency index retains range descriptors separately from
direct-cell edges. Scheduling discovers only formula addresses contained by a
descriptor, so a million-row range does not create a million stored graph
edges. Diagnostic APIs expose retained range precedents and compute range
dependents by containment. This is a correct full-rebuild representation, not
the Phase 4 incremental range-vertex design.

Structural edits operate on resolved rectangle bounds and then re-encode the
original endpoint axis modes. Whole-row and whole-column edits expand, move,
shrink, or delete the rectangle. A bounded lane edit is accepted when its lane
is disjoint from or fully covers the referenced rectangle on the orthogonal
axis. A range move accepts a fully contained source reference, a fully
overwritten destination reference, or a disjoint reference. Any partial lane
or move intersection that would require a union of rectangles is rejected
atomically as `StructuralEditSplitsRangeReference`. Copy preserves endpoint
encodings so relative endpoints rebase naturally. See
[slice 0036](../slices.md#slice-0036).

For whole-row and whole-column insertion, the old formula address and each valid
old direct-cell target transform independently from the same before-state. The
transformed reference preserves each absolute or relative axis mode and is
re-encoded against the transformed formula placement. A raw invalid reference
keeps its encoding when the owner stays fixed and becomes `InvalidCell` when the
owner moves. Existing durable markers remain unchanged.

For whole-row and whole-column deletion, a surviving formula and every valid
direct-cell target again transform independently from the same before-state. A
removed target becomes a payload-free durable `DeletedCell` occurrence. That
occurrence always resolves and prints as `#REF!`, contributes no dependency,
remains unchanged by later structural edits, and never rebinds when a coordinate
is reused. For a raw invalid reference in a surviving formula, unchanged owner
placement preserves the encoding and relocated owner placement materializes
`InvalidCell`. Existing durable markers remain unchanged. See
[slice 0022](../slices.md#slice-0022).

For bounded downward cell insertion, formula placement and every valid old
direct-cell target project independently through the lane-aware transform.
Formula owners outside the lane still update references to moved targets, while
owners moved inside the lane re-encode relative axes to targets that stayed
fixed. Absolute and relative modes remain unchanged. Already-invalid relative
targets keep their raw encoding when the owner stays fixed and materialize as
`InvalidCell` when the owner moves; broken sheet targets and durable markers
retain their representations. See
[slice 0025](../slices.md#slice-0025).

For bounded rightward cell insertion, formula placement and every valid old
direct-cell target likewise project independently through the row-lane-aware
transform. Formula owners outside the lane still update references to moved
targets, while owners moved inside the lane re-encode relative axes to targets
that stayed fixed. The same raw-invalid and durable-marker policy applies. See
[slice 0026](../slices.md#slice-0026).

For bounded upward cell deletion, a formula whose placement is removed leaves
canonical state. Each valid direct-cell target removed by the bounded transform
becomes the same permanent `DeletedCell` occurrence used by whole-row and
whole-column deletion. Surviving placements and targets transform independently
and relative axes are re-encoded; owners outside the lane still observe moved
or deleted targets. In a surviving formula, a raw invalid reference remains raw
when its owner stays fixed and becomes `InvalidCell` when its owner moves;
existing durable markers remain unchanged. See
[slice 0027](../slices.md#slice-0027).

For bounded leftward cell deletion, the same deletion contract projects through
the row-lane-aware horizontal transform. Removed formula placements leave
canonical state, removed valid direct-cell targets become permanent
`DeletedCell` occurrences, and surviving placements and targets transform
independently with relative axes re-encoded. Formula owners outside the lane
still observe moved or deleted targets. The same surviving raw-invalid and
durable-marker policy applies. See
[slice 0028](../slices.md#slice-0028).

For range move, formula placement and every valid direct-cell target again
transform independently. Source targets follow to the corresponding destination
while destination-only targets become permanent `DeletedCell` occurrences.
Targets outside both ranges stay fixed, and source membership wins under
same-sheet overlap. Relative axes are re-encoded, current-sheet cell references
become explicit when placement and target land on different worksheets, and
originally explicit sheet references stay explicit. This geometric target rule
also applies to selected spill-child coordinates even though a derived child is
not itself canonical move payload. A raw invalid reference remains raw when the
formula owner stays fixed and materializes as `InvalidCell` when the owner moves;
existing durable markers remain unchanged.

When a formula owner moves across worksheets, contextual defined-name references
freeze to the definition resolved from the old placement. A currently missing
lookup becomes durable unresolved intent explicitly scoped to the old worksheet
rather than rebinding at the destination. See
[slice 0029](../slices.md#slice-0029).

For range copy, stored cell-reference encoding and formula-local occurrence IDs
are copied unchanged. Relative axes therefore rebase through the copied
formula's new placement, while absolute axes, explicit sheet identities,
explicit defined-name identities, broken references, and durable cell markers
retain their encoded meaning. In particular, a raw relative reference invalid
at the source may become valid at the copied placement, while an existing
`InvalidCell` or `DeletedCell` remains invalid. Copy never materializes a marker
by inspecting source resolution. External formulas are not rewritten.

A cross-sheet copied contextual name remains contextual. Workbook preparation
clones a referenced source worksheet-local definition into target worksheet
scope when that lookup is absent there. A same-lookup target-local conflict is
resolved explicitly either by using the destination definition or by creating a
caller-renamed workbook definition and rewriting only those copied contextual
occurrences. See [slice 0030](../slices.md#slice-0030).

### Formula ownership

Each canonical formula cell stores one ordinary owned immutable `Formula`
value. Formula equality compares complete semantic trees, never allocation or
pointer identity. Equivalent formulas remain separate values in the initial
engine, and each cell independently supplies its address, contextual bindings,
dependencies, calculated result, and lazily printed text.

The initial engine deliberately performs no formula interning, hash-consing, or
common-subexpression sharing. Those are later measured storage or prepared-
runtime optimizations. If introduced, they must remain rebuildable,
unobservable, and differentially equivalent to the owned-value reference model.
Nodes within one stored AST always remain distinct semantic occurrences.

The initial engine has no prepared-program identity or cache. Each full rebuild
walks stored formulas directly, resolves references from the containing
`CellAddress`, and discards those temporary bindings after evaluation. A later
compiled representation requires measurement and must remain unobservable.

Source-parser and derived-text caches belong outside canonical state and cannot
affect workbook answers. They never enter formula identity or calculation
semantics and must be keyed by the exact workbook version when names affect
printing.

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

The active dense registry contains stable metadata and implementation dispatch
for `RAND`, `ABS`, `SIGN`, `SQRT`, `ROUND`, `INT`, `TRUNC`, `MOD`, `POWER`,
`PI`, `EXP`, `LN`, `LOG10`, `LOG`, `SUM`, `COUNT`, `COUNTA`, `MIN`, `MAX`,
`AVERAGE`, `INDEX`, and `MATCH`.
Each stable function token maps to one entry, so support, canonical display
name, accepted arity, argument
evaluation, scalar/reference/array acceptance, coercion, result category,
volatility, declared workbook reads, and implementation cannot drift across
parallel registries. Scalar functions accept scalar arguments; the aggregate
family additionally accepts bounded references. Every current argument is
eager. Function implementations receive evaluated scalars or opaque reference
handles and can read referenced values only through the declared read-only
reference boundary. Registry entries and metadata remain borrowed during
dispatch. The active one- and two-argument scalar functions use inline coerced
argument storage, avoiding per-cell heap allocation; larger future scalar
arities retain an owned fallback rather than imposing a permanent arity limit.

The shared scalar numeric coercion accepts numbers directly, converts blank to
zero and Booleans to zero or one, propagates spreadsheet errors, and returns
`#VALUE!` for text. This text policy is narrower than Excel's complete
locale-sensitive conversion surface and remains explicit rather than reading
ambient locale. `SUM` likewise ignores direct text, including a numeric-looking
text literal that Excel would coerce, while retaining distinct direct-Boolean
and referenced-value rules. `COUNT`, `MIN`, and `MAX` also retain the same
explicit numeric-text divergence. `AVERAGE` ignores direct text rather than
attempting locale-sensitive translation, including invalid text for which Excel
would return an error. `ROUND` additionally truncates `num_digits` toward zero
and requires both documented argument positions. `TRUNC` accepts one or two
positions; its optional `num_digits` defaults to zero whether absent or
explicitly omitted, and a supplied value is truncated toward zero. `LOG`
likewise accepts one or two positions; an absent base defaults to ten, while an
explicitly omitted base behaves as zero and therefore returns `#NUM!`. Scalar
dispatch preserves that distinction. The exact base-ten path uses the same
primitive as `LOG10` so defaulted `LOG` and `LOG10` do not drift because of
generic-base rounding.

| Function | Arity | Semantics and compatibility status |
| --- | ---: | --- |
| `RAND` | 0 | Volatile scalar derived from explicit epoch and occurrence identity; no workbook reads. |
| `ABS` | 1 | Scalar absolute value; documented numeric examples aligned. |
| `SIGN` | 1 | Returns `-1`, `0`, or `1`; documented numeric examples aligned. |
| `SQRT` | 1 | Positive square root; negative input returns `#NUM!`; documented numeric examples aligned. |
| `ROUND` | 2 | Half away from zero with positive or negative digits; both Microsoft-documented arguments are required. The legacy engine's omitted-second-argument extension is intentionally not carried forward. |
| `INT` | 1 | Rounds toward negative infinity, including negative values. |
| `TRUNC` | 1–2 | Truncates toward zero; optional `num_digits` defaults to zero and may select digits to either side of the decimal point. |
| `MOD` | 2 | Computes `n - d*INT(n/d)`, retains the divisor's sign, and returns `#DIV/0!` for a zero divisor. |
| `POWER` | 2 | Raises a real scalar base to a real scalar exponent; zero to a negative exponent returns `#DIV/0!`, while other non-finite or non-real results return `#NUM!`. |
| `PI` | 0 | Returns the finite scalar mathematical constant π and performs no workbook reads. |
| `EXP` | 1 | Returns `e` raised to the supplied scalar; non-finite overflow returns `#NUM!`. |
| `LN` | 1 | Returns the natural logarithm for positive scalars; zero or negative input returns `#NUM!`. |
| `LOG10` | 1 | Returns the base-ten logarithm for positive scalars; zero or negative input returns `#NUM!`. |
| `LOG` | 1–2 | An absent base defaults to ten; an explicitly omitted base behaves as zero. The number and base must be positive, while base one returns `#DIV/0!`. |
| `SUM` | 0–255 | Streams direct scalars and bounded references; zero arguments returns zero. Direct Booleans count, direct text is ignored, referenced text/Booleans/blanks are ignored, and referenced errors propagate. |
| `COUNT` | 1–255 | Counts numbers and direct Booleans; referenced Booleans/text/blanks/errors and direct errors are ignored. Direct numeric text is an intentional no-text-coercion divergence. |
| `COUNTA` | 1–255 | Counts every nonblank value, including empty text, Booleans, and errors, through either direct or referenced origin. |
| `MIN` | 1–255 | Uses numbers plus direct Booleans; referenced text/Booleans/blanks are ignored, errors propagate, and no numeric candidates returns zero. Direct numeric text is an intentional divergence. |
| `MAX` | 1–255 | Uses numbers plus direct Booleans; referenced text/Booleans/blanks are ignored, errors propagate, and no numeric candidates returns zero. Direct numeric text is an intentional divergence. |
| `AVERAGE` | 1–255 | Averages numbers only across direct and referenced origins; Booleans/text/blanks are ignored, errors propagate, and no numeric candidates returns `#DIV/0!`. Invalid direct text is an intentional no-text-translation divergence. |
| `INDEX` | 2–3 | Reference form over one direct bounded cell/range source. One-dimensional two-argument selection is supported; for a two-dimensional source, two arguments select a whole row. Explicit zero selects a whole row, column, or source. Negative or out-of-bounds selectors return `#REF!`. Omitted required `row_num`, multi-area/reference-list sources, computed arrays, and top-level spilling are not yet supported. |
| `MATCH` | 3 | Exact mode over one direct cell or one-dimensional bounded range source. `match_type` must coerce to exactly zero under the engine's locale-neutral numeric policy; fractional values are not truncated. The first same-type nonblank match returns its one-based position; blank cells still count toward later positions, empty text remains distinct, and absence returns `#N/A`. Text lookup patterns are case-insensitive and locale-neutral, with `*` matching zero or more characters, `?` matching one character, and `~` escaping `*`, `?`, or `~`. Omitted/default and approximate modes, two-dimensional sources, computed arrays, and locale-sensitive comparison remain unsupported. Text `"0"` is an intentional no-text-coercion divergence. |

The compatibility fixtures are sourced from the repository's audited Microsoft
Support evidence for scalar math, including the documented `INT` negative-value
distinction, `TRUNC` optional default, `MOD` identity/sign/error rules, and
`POWER` examples, plus the audited exponential/logarithm and aggregate
contracts. A provisional 44-case real-Excel witness additionally covers the
implemented scalar and `SUM` surface. A second UI witness records that a
zero-argument workbook for the five new aggregates requires repair while the
otherwise identical one-argument control opens cleanly; together with the
documented 1–255 surface, their accepted arity is 1–255. A focused 25-case
Excel witness covers exact `MATCH` comparison and mode boundaries; it corrected
blank-candidate handling, rejected fractional truncation into exact mode, and
anchors the implemented wildcard and escape behavior.
Array
lifting is not claimed. General text-to-number conversion and arrays remain
explicitly unsupported; bounded single-sheet ranges are supported by the
reference-aware aggregate family, reference-form `INDEX`, and exact-mode
`MATCH`.

Formula evaluation derives `RAND` on demand from the explicit epoch seed and
stable occurrence key. Full rebuild performs no random-occurrence discovery or
allocation pass; ambient randomness, dependency scheduling, and unrelated
formula occurrences cannot affect the result.

Reference-form `INDEX` returns an opaque cell or bounded-range handle. A scalar
consumer or top-level one-cell result dereferences a cell; a reference-aware
aggregate consumes either a cell or range directly. A top-level multi-cell
result remains `#VALUE!` until array/spill semantics are selected. Future
reference-returning functions must preserve the same boundary.

Exact-mode `MATCH` consumes its lookup vector through the same reference-reader
boundary but returns a scalar position. It visits every logical position,
including absent sparse cells, without materializing a rectangular array.
Absent blank positions increment the returned position of a later match but are
not themselves exact-match candidates; empty text is a distinct candidate. A
text lookup pattern is compiled once per call, and candidate storage is reused
while a non-recursive matcher scans the vector.

### Structured table references

The first table-reference subset accepts an explicit complete data column
`Table[Column]` and a placement-contextual current-row cell `[@Column]`.
Formula entry resolves the table and column once to stable `TableId` and
`TableColumnId` values. Later table or column rename changes only deterministic
printed text; deletion does not allow same-spelling recreation to rebind the
stored formula.

Rebuild maps a complete column identity to the table's current header-excluding
data range and maps a current-row identity to one exact cell at the formula's
data-body row. From that boundary onward they are ordinary range/cell handles:
aggregates stream them, dependency queries retain the bounded range descriptor
or exact cell, and row-only table resize changes the resolved range without
rewriting formula IR. Header/total selectors, multi-column selectors, implicit
intersection outside the data body, computed columns, and localized structured
reference parsing remain unsupported.

A focused Excel witness confirms rename, row-resize, header normalization, and
convert-to-range behavior. `DeleteTable` leaves cells intact and rewrites bound
full-column references to final explicit absolute worksheet ranges. Bound
current-row references become explicit worksheet cells with a relative row and
absolute column, preserving row-relative meaning at each formula placement.
The rewrite preserves formula-node occurrence identities and affects only the
new immutable workbook version; retained versions keep structured references.
Header literal edits synchronously rename canonical column metadata, so printed
structured formulas follow the same stable column identity.

Whole-column insertion inside a table does not rewrite surviving structured
references: the table plan inserts fresh column identities while preserving the
old IDs. Whole-column deletion removes selected identities; a bound reference to
a removed column consequently prints and evaluates as `#REF!`, and allocator
monotonicity prevents later same-spelling columns from repairing it. Whole-row
edits change only table data geometry, so full-column ranges and current-row
cells are resolved again from the same stable identities after placement moves.

### Dynamic and indirect references

`INDEX` uses traced reads followed by a controlled full-rebuild dependency
update phase. The initial graph includes selector dependencies but excludes the
opaque source handle. Evaluation records only a selected cell or a selected
bounded range when a consumer reads it. Rebuild repeats deterministic SCC
scheduling and evaluation until those exact dependency sets stabilize. A
cyclic group retains the dynamic edges that exposed its cycle; failure to
stabilize within a formula-count-derived bound publishes `#CALC!` rather than
silently publishing values against a mismatched graph. This is a correctness
mechanism for the current full rebuild, not a Phase 4 incremental design.

`MATCH` has different dependency meaning: the complete one-dimensional lookup
range is a semantic input even after an early match, so its bounded range
descriptor is retained statically. In `INDEX(source, MATCH(...))`, this combines
the full lookup-vector dependency with the dynamically traced cell or range
selected from the opaque `INDEX` source.

Conditional/lazy functions still require an explicit decision on whether their
unselected branches are semantic dependencies. They must not inherit that
choice accidentally from evaluator control flow.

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
[slice 0019](../slices.md#slice-0019).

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
4. seeds statically knowable dependencies, including complete `MATCH` lookup
   ranges but excluding opaque `INDEX` sources;
5. finds strongly connected components with a non-recursive algorithm;
6. evaluates in a deterministic order while tracing exact consumed references,
   then repeats dependency rebuilding when those reads change;
7. projects arrays in captured-seed order followed by stable address order and
   constructs the complete calculation snapshot;
8. validates spills and published value invariants;
9. returns either a valid snapshot or explicit command failure/diagnostics.

Cycle discovery uses strongly connected components from the first oracle
implementation. It is not deferred until incremental calculation. A cyclic SCC
returns an explicit cycle value while iterative calculation is disabled, and
unrelated acyclic components continue evaluating normally. Optional iterative
calculation within cyclic SCCs is a separate future semantic feature.

Whether dependency discovery for future conditional branches is structural or
branch-sensitive remains a separate semantic decision. `INDEX` selection is
explicitly traced because its source is a returned reference, not an eagerly
read value; `MATCH` is intentionally structural across its full lookup vector.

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
