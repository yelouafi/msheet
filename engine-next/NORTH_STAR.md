# Engine Next North Star

Updated: 2026-08-24

Status: authoritative living specification for the successor headless workbook engine

Implementation state: architecture and semantic-contract definition; production implementation has not started

## Authority and Purpose

This document defines the target direction for `engine-next`, the successor to
the current `@msheet/workbook` engine. It is the north star for architecture,
semantic modeling, package ownership, implementation sequencing, and acceptance
criteria.

When a local implementation convenience conflicts with this document, the
implementation must change or this document must be amended through an explicit
decision. Architectural drift must not occur through incidental code changes.

The existing engine remains valuable as:

- a production baseline while the successor is incomplete;
- a source of compatibility evidence and regression fixtures;
- a source of algorithms that may be deliberately ported;
- a record of failure modes that the successor must remove structurally.

It is not the architectural foundation of `engine-next`.

Related documents remain important evidence:

- [`../docs/immutable-workbook-command-transaction-refactor.md`](../docs/immutable-workbook-command-transaction-refactor.md)
  establishes the immutable-version and command/transaction direction.
- [`../docs/workbook-architecture-risk-assessment.md`](../docs/workbook-architecture-risk-assessment.md)
  records concrete correctness risks in the current engine.
- [`../docs/structural-edit-hardening-handoff.md`](../docs/structural-edit-hardening-handoff.md)
  records the structural-edit work that exposed the broader architecture problem.
- [`../docs/hyperformula-engine-architecture.md`](../docs/hyperformula-engine-architecture.md)
  records source-level evidence from a mature mutable calculation engine and the
  costs and constraints of its choices.
- [`../docs/xlsx-compatibility.md`](../docs/xlsx-compatibility.md) defines XLSX as
  a lossy interchange format rather than the native engine model.
- [`../docs/formula-function-conformity-audit/`](../docs/formula-function-conformity-audit/)
  records compatibility evidence and known formula gaps.

This document refines those recommendations for a clean successor
implementation. In particular, it separates canonical workbook data from
observable calculated results, makes a durable semantic formula representation
rather than formula source the workbook authority, introduces selective stable
identity and contextual binding, requires deterministic calculation inputs, and
keeps persistence outside the headless transaction publisher.

## Executive Decision

`engine-next` will be built as a deterministic, versioned spreadsheet virtual
machine with immutable published workbook versions and atomic semantic commands.

It will be developed in a separate top-level `engine-next/` tree. During this
phase it is entirely headless:

- no React;
- no DOM or browser APIs;
- no Zustand;
- no session, renderer, interaction, or app integration;
- no browser or local persistence effects;
- no XLSX/OOXML dependency in the initial semantic kernel;
- no dependency on the current engine's production packages.

The public mental model is:

```ts
const before = engine.currentVersion();
const result = engine.execute(command);
const after = engine.currentVersion();

before !== after;
// Every branch reachable from `before` remains observably unchanged forever.
```

Internally, command preparation may use efficient mutable transients or
copy-on-write builders. Immutability is a publication and ownership guarantee,
not a requirement that all implementation code be purely functional.

## Goals

The successor engine must make the following properties structural rather than
conventional:

1. Spreadsheet semantics are explicit and versioned.
2. Published workbook versions are immutable.
3. Every mutation enters through a semantic command.
4. Every command plans against exactly one before-version.
5. Document data and its observable calculated results publish atomically.
6. Performance structures are derived, revision-bound, and rebuildable.
7. Formula references use stable identities for explicit targets and explicit
   contextual lookup semantics for unqualified sheet and name references;
   presentation spelling is never semantic identity.
8. Structural edits transform semantic references and feature definitions from
   one before-coordinate space.
9. Calculation is deterministic given explicit calculation inputs.
10. A slow, clear rebuild implementation acts as an oracle for every later
    optimization.
11. Undo and redo restore exact published versions.
12. File formats adapt to the engine model; the engine does not mirror OOXML.
13. Formula source and language settings remain authoring/adapter concerns;
    retained lexical layout lives in non-semantic lossless presentation, while
    canonical workbook formula meaning is versioned semantic data.

## Explicit Non-Goals for the Initial Engine

The initial `engine-next` work does not include:

- app, session, renderer, or interaction integration;
- matching the complete feature surface of the current engine;
- claiming complete Excel 365 compatibility;
- XLSX import/export or native `.msheet` migration implementation;
- PivotTables, charts, images, slicers, or browser workers;
- collaboration, CRDTs, or distributed transactions;
- async formulas or promises in the calculation graph;
- a public plugin mutation API;
- bytecode, WASM, or fine-grained worker parallelism;
- a production-optimized incremental dependency graph;
- committing to a tile, trie, or other cell-store representation before
  representative benchmarks exist;
- a universal serialized command log;
- assigning a stable identity to every cell.

These may become later scopes, but they must not distort the semantic foundation.

## Ubiquitous Language

Use these terms consistently in `engine-next`:

- `canonical workbook`: authored and durable spreadsheet meaning that cannot be
  reconstructed from other canonical data.
- `calculation snapshot`: immutable observable results calculated for one exact
  canonical workbook version and calculation epoch.
- `workbook version`: the immutable pair of canonical workbook and calculation
  snapshot exposed as one published semantic state.
- `prepared runtime`: rebuildable semantic runtime that must match a workbook
  version at publication, such as resolved programs and dependency indexes.
- `ephemeral runtime`: disposable caches, scratch buffers, listeners, and tasks
  that do not change spreadsheet answers.
- `command`: typed spreadsheet intent, such as setting a cell input, renaming a
  sheet, or inserting rows.
- `prepared transaction`: sealed engine-issued final data ready for atomic
  publication; it contains no unresolved spreadsheet policy.
- `change set`: plain data describing the observable difference between adjacent
  published versions.
- `formula syntax`: lossless source-oriented representation preserving tokens,
  trivia such as whitespace, spans, and language-specific spelling. It is not
  semantic authority, but may be retained as formula presentation.
- `unbound formula`: immutable locale-neutral input to a workbook command;
  language syntax is normalized, but presentation names may still require
  validation and binding against a base workbook version.
- `canonical formula`: durable, serializable, immutable formula IR stored in the
  canonical workbook, using stable IDs for explicit targets, contextual lookup
  nodes where spreadsheet scope requires them, explicit reference modes, and
  canonical function/operator identities.
- `formula presentation`: a lossless token/syntax companion associated with
  canonical formula nodes so untouched lexical layout can survive semantic
  rewrites; it never determines calculation meaning.
- `prepared formula program`: rebuildable executable representation of a
  canonical formula for one exact workbook version and formula placement.
- `formula placement`: the concrete anchor sheet and cell at which a canonical
  formula is prepared; contextual references are bound through this placement.
- `calculation epoch`: explicit timestamp, time-zone, randomness, and semantic
  environment shared by one calculation action.
- `oracle`: deliberately simple full-rebuild implementation used to validate
  optimized behavior.

Avoid the ambiguous word `action` for cross-layer APIs. Use `command` for
spreadsheet intent and `effect` for host-side work.

## Semantic Compatibility Contract

### Target

The engine will define a versioned msheet semantic contract, initially:

```ts
type SemanticsVersion = "msheet-formula-v1";
```

`msheet-formula-v1` uses contemporary Excel behavior as the normative oracle
for the functionality it claims to support. It does not mean “all Excel 365
semantics.” Unsupported behavior and intentional divergence must be explicit,
tested, and diagnosable.

The compatibility contract is frozen by repository tests and evidence. It does
not silently change when an external spreadsheet application changes.

### Workbook semantics

The canonical workbook records concrete semantic settings. Illustrative shape:

```ts
interface WorkbookSemantics {
  readonly version: SemanticsVersion;
  readonly dateSystem: "1900" | "1904";
  readonly locale: string;
  readonly dateOrder: "mdy" | "dmy" | "ymd";
  readonly calculationMode: "automatic" | "manual";
  readonly iterativeCalculation:
    | { readonly enabled: false }
    | {
        readonly enabled: true;
        readonly maxIterations: number;
        readonly maxDelta: number;
      };
}
```

The final fields are subject to semantic-contract work, but these principles are
settled:

- no unresolved `locale: undefined` in a published canonical workbook;
- no host-dependent `dateOrder: "browser"` in canonical semantics;
- `displayLanguage` is never workbook semantics;
- `locale` and `dateOrder` remain canonical only where they affect calculation,
  comparison, conversion, or number/date formatting semantics;
- formula function spelling, separators, and other source grammar settings are
  inputs to authoring/import parsers, not workbook calculation settings;
- literal input is parsed outside the workbook and enters commands as a typed
  value;
- formula presentation retains the lossless tokens, trivia, language, and
  dialect needed to preserve untouched authored layout without making it
  semantic authority;
- import adapters resolve format defaults before constructing a canonical
  workbook;
- semantic settings that affect calculation are versioned and durable;
- settings that affect only source parsing are external to canonical state.

### Deterministic calculation inputs

Volatile functions receive an explicit calculation epoch:

```ts
interface CalculationEpoch {
  readonly id: CalculationEpochId;
  readonly timestampMs: number;
  readonly timeZone: string;
  readonly randomSeed: RandomSeed;
  readonly semanticsVersion: SemanticsVersion;
}
```

Rules:

- all `NOW` and `TODAY` calls in one epoch observe the same timestamp and time
  zone;
- `RAND`, `RANDBETWEEN`, `RANDARRAY`, and future random functions consume an
  injected deterministic stream;
- production code does not call `Math.random()` directly;
- production semantic code does not obtain the current time directly;
- tests can reproduce any calculation from its canonical workbook and epoch;
- a recalculation command may deliberately create a new epoch;
- undo restores the old calculation snapshot and epoch rather than recalculating
  volatile formulas.

## State Model

### 1. Canonical workbook

The canonical workbook contains authored and durable meaning:

- workbook semantics and feature-version metadata;
- stable sheets and sheet order;
- typed literal inputs, canonical formulas, lossless non-authoritative formula
  presentation, and cell-owned durable metadata;
- row and column metadata;
- names and their scopes;
- tables and stable table-column identities;
- merges;
- conditional-format and validation definitions;
- filters and structural feature ranges;
- protection and print definitions;
- durable object and Pivot definitions when those features are introduced.

It does not contain authoritative formula results, source syntax as semantic
authority, prepared programs, dependency graphs, spill children, or calculation
schedules.

### 2. Calculation snapshot

The calculation snapshot contains user-observable results for one exact
canonical version and calculation epoch:

- calculated scalar and array values;
- formula errors;
- dynamic-array anchor results and spill footprints;
- visible generated results such as future Pivot output;
- explicit dirty/unavailable status in manual calculation mode, if supported.

Calculated results are derived, but they are not disposable while their version
is published or retained in history. They must be restored exactly by undo.

### 3. Prepared semantic runtime

Prepared semantic runtime is fully rebuildable but must match the published
version immediately:

- prepared formula programs and placement-specific contextual bindings;
- dependency and reverse-dependency structures;
- range dependency indexes;
- formula and feature owner indexes;
- calculation schedules;
- stable-ID lookup indexes;
- spill blocking indexes;
- other semantic indexes whose mismatch could produce a wrong answer.

Every such structure has an owning workbook version ID and a complete rebuild
path.

### 4. Ephemeral runtime

Ephemeral runtime does not define spreadsheet answers:

- parser and printer caches;
- search and display caches;
- availability memoization;
- scratch buffers;
- listeners;
- active tasks;
- telemetry.

It may be discarded at any time. Entries are version-keyed where stale reuse
could be harmful.

### 5. Host and session state

The following remain outside `engine-next`:

- active sheet and selection;
- editing and formula-assist state;
- clipboard state;
- undo/redo timeline ownership;
- DOM focus and browser clipboard;
- persistence status and save scheduling;
- app localization and `displayLanguage`.

The initial engine may expose exact version handles needed by a future session,
but it does not implement session behavior.

### Illustrative version contract

```ts
interface WorkbookVersion {
  readonly id: WorkbookVersionId;
  readonly canonical: CanonicalWorkbook;
  readonly calculation: CalculationSnapshot;
}

interface VersionRuntime {
  readonly versionId: WorkbookVersionId;
  readonly prepared: PreparedSemanticRuntime;
}
```

The canonical workbook and calculation snapshot are published together. A
runtime whose `versionId` does not match cannot be installed or queried.

## Value and Cell Algebra

The engine must not use JavaScript primitives plus `null`/`undefined` as the
complete spreadsheet value model.

Illustrative value types:

```ts
type ScalarValue =
  | { readonly tag: "blank" }
  | { readonly tag: "number"; readonly value: number }
  | { readonly tag: "text"; readonly value: string }
  | { readonly tag: "boolean"; readonly value: boolean }
  | { readonly tag: "error"; readonly code: SpreadsheetErrorCode };

type EvalValue =
  | ScalarValue
  | ArrayValue
  | ReferenceValue
  | MultiAreaReferenceValue;
```

`ArrayValue` and `ReferenceValue` are intentionally different kinds. An array is
a calculated value with fixed dimensions and elements. A reference is a lazy,
read-only view over one or more workbook areas in one exact candidate or
published version. Illustrative shape:

```ts
interface ReferenceValue {
  readonly tag: "reference";
  readonly runtimeIdentity: WorkbookRuntimeIdentity;
  readonly areas: readonly CellRange[];
}
```

The exact representation is open to measurement, but its semantics are not:

- dereferencing reads only the runtime identity carried by the reference;
- a reference created for one version cannot observe cells from another;
- consumers request scalar coercion, iteration, or explicit materialization;
- range aggregation does not require allocating a rectangular value matrix;
- full-row and full-column references remain sparse views rather than enormous
  materialized arrays;
- a published reference is immutable and cannot expose a mutable builder.

Required distinctions:

- an absent storage entry;
- an authored empty cell;
- a true blank scalar;
- an empty text literal;
- a formula whose result is empty text;
- a scalar passed directly to a function;
- a scalar obtained through a cell or range reference;
- an omitted function argument;
- an implementation lookup failure.

Rules:

- `undefined` is never a spreadsheet value;
- spreadsheet errors are values, not JavaScript exceptions;
- implementation defects are not converted silently into spreadsheet errors;
- `NaN`, positive infinity, and negative infinity are not valid published
  numeric values;
- dates and times are serial numbers governed by the workbook date system;
- percentage and currency are numeric values plus format or semantic metadata;
- JavaScript truthiness and implicit coercion do not define formula behavior;
- scalar coercion, reference coercion, comparison, broadcasting, implicit
  intersection, and error precedence are centralized semantic services.

### Canonical cell content

Canonical cell content is separate from calculated output. Illustrative shape:

```ts
interface CanonicalFormula {
  readonly semanticsVersion: SemanticsVersion;
  readonly irVersion: FormulaIrVersion;
  readonly root: CanonicalFormulaNode;
}

type CellContent =
  | { readonly kind: "empty" }
  | {
      readonly kind: "literal";
      readonly value: ScalarValue;
      readonly authoredText?: string;
    }
  | {
      readonly kind: "formula";
      readonly formula: CanonicalFormula;
      readonly presentation: LosslessFormulaSyntax;
    };
```

`CanonicalFormula` is the authoritative durable meaning. It contains no
process-local program IDs, graph node IDs, cache entries, evaluator objects,
closures, or placement-specific bindings. It is validated at command boundaries
and versioned independently enough to support explicit native-format migration.

`LosslessFormulaSyntax` retains lexical tokens and trivia and associates them
with canonical formula nodes. It is not an unrelated source string and is never
reparsed to determine calculation meaning. A semantic rewrite happens first;
the presentation rewriter then preserves token slices and trivia for unchanged
nodes and regenerates only affected tokens from current semantic identities and
printer rules. Identifier spelling or casing may therefore normalize while
surrounding whitespace remains intact.

Renaming an identity counts its associated identifier tokens as affected even
when the canonical formula node continues to carry the same stable ID. Conversely,
an edit that changes only whitespace or other trivia is a durable presentation
change but not a formula-semantic change; it may reuse the matching prepared
runtime and calculation snapshot while publishing the new presentation version.

If semantic and presentation structures cannot be reconciled, the canonical
formula wins and a deterministic full printer regenerates presentation. A
mismatch never changes calculation meaning or blocks a valid semantic command.

The exact preservation promise after each rewrite category remains semantic-
contract work. The dual semantic-plus-lossless-presentation architecture is
settled before the native format is designed. Preservation of authored literal
text remains a separate open choice.

## Identity and Address Model

### Stable identities

Stable opaque IDs are required for semantic entities that survive rename,
reorder, or movement:

```ts
type SheetId = Brand<string, "SheetId">;
type TableId = Brand<string, "TableId">;
type TableColumnId = Brand<string, "TableColumnId">;
type DefinedNameId = Brand<string, "DefinedNameId">;
type ObjectId = Brand<string, "ObjectId">;
type WorkbookVersionId = Brand<bigint, "WorkbookVersionId">;
type WorkbookRuntimeIdentity = Brand<symbol, "WorkbookRuntimeIdentity">;
type SheetSymbolId = Brand<string, "SheetSymbolId">; // prepared-runtime symbol
type NameBindingSymbolId = Brand<string, "NameBindingSymbolId">; // per placement
```

Additional feature IDs will be introduced only when identity must survive a
presentation or structural change.

Names are presentation and lookup keys. They are not semantic identity.

`DefinedNameId` identifies a particular definition. It does not identify every
formula use of the same spelling: an unqualified name can resolve to a
worksheet-scoped definition on one sheet and a workbook-scoped definition on
another.

Forward references to missing sheets or names receive explicit runtime symbol
identity as soon as programs are prepared. They are not represented as fake
cells, magic sheet coordinates, or ordinary definitions. Binding a later
definition updates the symbol binding and its dependencies without requiring a
source-text rewrite. Whether unresolved symbols are durable canonical records or
deterministically rebuilt prepared-runtime records remains an explicit open
decision.

### Cells remain positional

Cells do not receive durable IDs by default:

```ts
interface CellAddress {
  readonly sheetId: SheetId;
  readonly row: number;
  readonly column: number;
}
```

A cell is a slot in a sheet. Commands define how slot content and references
transform during insertion, deletion, copy, cut, move, sort, and fill.

Adding a stable identity to every cell would create ambiguous copy semantics and
permanent coordinate indirection without removing the need for spreadsheet
reference-transform rules.

### Ranges and coordinate conventions

Internally, ranges are normalized and half-open where practical:

```ts
interface CellRange {
  readonly sheetId: SheetId;
  readonly startRow: number;
  readonly endRowExclusive: number;
  readonly startColumn: number;
  readonly endColumnExclusive: number;
}
```

Public or adapter APIs may use inclusive ranges when required, but conversions
must occur at an owned boundary.

String keys such as `"Sheet1!A1"` or `"sheetId!row,col"` are not semantic
addresses. Compact numeric keys may be introduced internally after measurement,
but encode/decode ownership must remain centralized.

## Formula Architecture

### Pipeline

The formula pipeline is:

```text
authoring or format boundary
  authored source + formula-language settings
    -> lexer/parser
    -> lossless formula syntax
    -> locale-neutral UnboundFormula + presentation correspondence

programmatic or native semantic boundary
  CanonicalFormula
    -> runtime validation of IR/semantics versions and referenced identities

workbook command preparation
  FormulaCommandInput + captured base version + target placement
    -> validate canonical structure, functions, operators, and identities
    -> bind unbound explicit targets and unresolved symbols when needed
    -> immutable durable CanonicalFormula
    -> validated lossless presentation or deterministic regenerated presentation
    -> candidate canonical workbook

prepared runtime
  CanonicalFormula + exact workbook version + formula placement
    -> PreparedFormulaProgram
    -> contextual bindings and dependency extraction
    -> deterministic evaluation
    -> calculated value or array
```

The workbook kernel does not accept localized formula text as its semantic
mutation boundary and does not reparse source during rebuild or recalculation.
An optional headless authoring facade may compose parser, printer, and workbook
commands for convenience without moving language settings into canonical
workbook semantics.

Bytecode or compact arenas are later prepared-runtime optimizations. The first
implementation may evaluate the canonical formula tree directly through a thin
placement context.

### Formula syntax

The syntax layer owns:

- source spans;
- original or canonical spelling according to the chosen round-trip contract;
- localized function names and separators;
- quoted sheet names;
- unknown or future syntax diagnostics;
- parser and printer behavior.

It may contain presentation names because it represents source text. It is
owned by `@msheet-next/formula` authoring/adapter APIs. Its validated lossless
form may be retained beside the canonical formula, but it is never the
authoritative cell meaning.

### Unbound formula command input

Parsing produces an immutable locale-neutral `UnboundFormula`. It has canonical
operators and function identities and explicit relative/absolute reference
modes, but may still contain user-facing sheet, table, column, or name tokens
that require workbook context.

The parser also produces lossless token/trivia presentation with correspondence
to the unbound nodes. Binding transfers that correspondence to canonical nodes
where possible. Direct canonical input may omit presentation, in which case the
deterministic printer creates it.

An unbound formula is external input, not a trusted prepared program. During
command preparation the workbook validates its schema and semantics version,
resolves explicit targets against the captured base version, allocates durable
unresolved symbols according to policy, and creates the canonical formula.
Callers cannot forge stable IDs, dependency edges, placement bindings, or cache
instructions to bypass this step.

Programmatic clients and native-format loaders may instead provide a
`CanonicalFormula` directly. The workbook still validates its IR and semantics
versions, node invariants, function identities, stable-ID ownership, unresolved
symbol policy, and suitability for the target placement. Direct semantic input
skips language parsing; it does not skip transaction validation.

### Canonical formula IR

The canonical formula owns:

- stable sheet, table, table-column, and defined-name IDs for explicit targets;
- explicit contextual lookup nodes for current-sheet and scoped-name semantics;
- absolute indexes and relative offsets;
- resolved operator and function IDs;
- typed node kinds;
- explicit reference values;
- structural correspondence needed to reconcile lossless presentation without
  making lexical layout semantic.

Illustrative reference axes:

```ts
type AxisReference =
  | { readonly mode: "absolute"; readonly index: number }
  | { readonly mode: "relative"; readonly delta: number };

type SemanticSheetReference =
  | { readonly kind: "current" }
  | { readonly kind: "explicit"; readonly sheetId: SheetId }
  | { readonly kind: "unresolved"; readonly symbolId: SheetSymbolId };

interface SemanticCellReference {
  readonly sheet: SemanticSheetReference;
  readonly row: AxisReference;
  readonly column: AxisReference;
}

type SemanticNameReference =
  | { readonly kind: "unqualified"; readonly canonicalName: string }
  | { readonly kind: "resolved"; readonly definedNameId: DefinedNameId }
  | {
      readonly kind: "unresolved";
      readonly symbolId: NameBindingSymbolId;
      readonly scope:
        | { readonly kind: "workbook" }
        | { readonly kind: "worksheet"; readonly sheetId: SheetId };
    };
```

An unqualified cell reference such as `A1` uses `sheet.kind === "current"`.
Copying or sharing its program on another sheet therefore preserves spreadsheet
meaning. An explicitly qualified reference such as `Revenue!A1` carries the
stable `SheetId`, so renaming the sheet does not rewrite program semantics.

An unqualified name reference performs worksheet-scope lookup for the formula
placement first and workbook-scope lookup second. It is not permanently bound
to one `DefinedNameId` in a shareable program. A successfully resolved explicit
qualification may carry its `DefinedNameId`; a missing explicit target carries
an unresolved symbol. Prepared runtime records the resulting definition or
binding symbol and dependency for every unqualified formula placement.

Structural edits transform canonical formula nodes directly. A lossless
presentation rewriter then updates affected semantic tokens while carrying
forward untouched tokens and trivia. A deterministic full printer is the
fallback when correspondence is unavailable or unsafe. Source text is never
patched as the authoritative operation.

### Canonical and prepared sharing

Canonical formulas are immutable values and may be hash-consed or interned so
equivalent formulas in many cells share one in-memory or storage representation.
A fill such as `=A1+1`, `=A2+1`, and onward can therefore share the canonical
relative formula while each cell supplies its own placement.

Sharing does not give a formula durable object identity and is never observable
as aliasing. Each formula cell separately owns its placement and lossless
presentation; its contextual bindings, dependencies, and calculated result are
placement-specific. Editing one cell creates or selects another immutable
canonical value and cannot mutate any other cell that shared the previous value.

Presentation is not part of canonical-formula equivalence. Cells with different
whitespace or token layout may share the same canonical formula. Interning may be
enabled, disabled, rebuilt, or represented differently in persistence without
changing workbook meaning.

Prepared formula programs are immutable and may be interned. Filled formulas
with the same canonical relative shape should be able to share one program
across placements.

Program IDs are runtime identities, not durable semantic object IDs. Programs
are rebuildable from canonical formulas plus the exact semantic environment and
formula placement.

Program interning uses normalized canonical formula shape. Source-parser caches
belong to the authoring boundary and cannot affect workbook answers. At minimum,
a prepared-program cache key accounts for:

- relative and absolute reference modes and normalized offsets;
- canonical function and operator identities;
- canonical formula IR and semantics versions;
- function-registry version;
- formula-placement scope where contextual binding changes meaning;
- only workbook settings that affect binding or evaluation.

An authoring-parser cache instead keys source, grammar/dialect, formula-language
settings, and parser version. Those keys and entries never enter canonical
formula identity or prepared calculation semantics.

Dependency extraction and contextual binding occur per formula placement even
when the immutable program is shared. Cache entries are bounded or reclaimable,
have explicit invalidation rules, and never double as command history or an undo
heap.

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

- one canonical formula anchor;
- one calculated array value;
- one derived spill footprint;
- no ordinary canonical input in spill-child positions;
- writes and structural edits preflight against the published footprint;
- changing the anchor removes or replaces the derived footprint atomically.

## Calculation Model

### Oracle first

The first correct engine performs full program rebuild and full recalculation
after every semantic mutation. It prioritizes clarity and diagnostic power over
speed.

The core invariant for every later optimization is:

```text
optimized(canonical, epoch) == rebuildEverything(canonical, epoch)
```

No incremental algorithm is accepted without a rebuild comparison path.

### Initial calculation algorithm

The initial implementation:

1. validates every canonical formula and its IR/semantics versions;
2. prepares every program from canonical formula and placement;
3. derives dependencies;
4. finds strongly connected components with a non-recursive algorithm;
5. evaluates in a deterministic order;
6. constructs the complete calculation snapshot;
7. validates spills and published value invariants;
8. returns either a valid snapshot or explicit command failure/diagnostics.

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
Semantic precedent/dependent queries are derived from canonical formula IR and
placement bindings, or from a separate exact index, and must document any
intentional expansion limits.

Every graph cache and auxiliary index declares its key, owning version,
invalidation events, rebuild path, and differential oracle. Result propagation
uses spreadsheet value equality, not JavaScript object identity.

Imported XLSX calculation chains are never used as the engine dependency graph.

## Command and Transaction Model

### Commands

Commands are typed, plain semantic intent where practical:

```ts
type WorkbookCommand =
  | SetCellLiteralCommand
  | SetCellFormulaCommand
  | ClearCellCommand
  | AddSheetCommand
  | RenameSheetCommand
  | DeleteSheetCommand
  | StructuralEditCommand
  | BatchWorkbookCommand
  | RecalculateCommand;

type FormulaCommandInput =
  | { readonly kind: "unbound"; readonly formula: UnboundFormula }
  | { readonly kind: "canonical"; readonly formula: CanonicalFormula };
```

`SetCellFormulaCommand` carries `FormulaCommandInput`, not localized source text
and not a caller-authored prepared program. Formula-text convenience APIs parse
outside the workbook and dispatch the unbound variant with its lossless
presentation correspondence. Programmatic semantic clients and native loaders
may dispatch the canonical variant. Preparation runtime-validates either variant
and is the sole path that installs a `CanonicalFormula` and coherent presentation
in the candidate version.

Ergonomic methods may construct commands, but there is one implementation path.

Commands do not contain caller-supplied dirty roots, dependency patches, cache
instructions, or other incremental-correctness obligations.

`BatchWorkbookCommand` contains an ordered sequence of typed commands. Its
specified semantics match executing that sequence against one evolving
candidate, but it performs one calculation, one validation, and one publication
after all canonical edits are staged. No intermediate dirty candidate is
published. The public API does not expose an arbitrary callback that can mutate
engine internals while calculation is suspended.

### Preparation

Command preparation:

1. captures one immutable base version;
2. normalizes intent;
3. validates preconditions;
4. creates an owned mutable transient or copy-on-write builder;
5. applies canonical semantic changes;
6. rebuilds or updates the calculated snapshot and prepared runtime;
7. validates the complete candidate;
8. seals a prepared transaction.

Failure discards the candidate. It does not roll back published state because
published state was never mutated.

### Prepared transaction

Illustrative shape:

```ts
interface PreparedWorkbookTransaction {
  readonly baseRuntimeIdentity: WorkbookRuntimeIdentity;
  readonly baseVersionId: WorkbookVersionId;
  readonly nextVersion: WorkbookVersion;
  readonly nextRuntime: PreparedSemanticRuntime;
  readonly changeSet: WorkbookChangeSet;
}
```

The change set reports the final observable difference between the base and
candidate versions. Repeated writes to one cell are coalesced to one final
entry; range-level entries may replace covered per-cell entries when their
semantics are equivalent. Ordering and compaction rules are deterministic and
part of the public change-set contract.

Prepared transactions are engine-issued, process-local sealed capabilities.
They cannot be forged, serialized, reused, committed to a foreign runtime, or
committed after their base version becomes stale.

### Publication

The publisher:

1. verifies transaction ownership and base version;
2. performs a no-domain-failure pointer swap for version and matching runtime;
3. advances runtime revision;
4. emits one coherent change set/notification;
5. schedules only version-bound follow-up work.

The publisher does not:

- parse formula source, bind unbound formulas, or prepare formula programs;
- recalculate;
- resize tables;
- transform ranges;
- allocate semantic IDs;
- perform persistence I/O;
- invoke command-specific feature logic.

Listener failure does not undo a committed workbook version. Listener errors are
isolated and reported through an explicit host policy.

## Structural Edit Compiler

Structural edits are command-specific compilers built on the generic transaction
spine.

Distinct command kinds remain explicit:

- insert rows;
- delete rows;
- insert columns;
- delete columns;
- insert cells down;
- insert cells right;
- delete cells up;
- delete cells left;
- move range;
- copy range where copy semantics differ from move semantics.

They do not collapse into a generic `shift(dx, dy)` operation.

Pipeline:

```text
normalize command
  -> construct one coordinate transform
  -> preflight bounds and indivisible owners
  -> project stable identity-bearing structures
  -> apply explicit feature policies
  -> transform semantic formula/name references
  -> assemble detached canonical candidate
  -> calculate and validate candidate
  -> seal generic prepared transaction
```

Every participant reads the same before-version. Participants never derive
answers from partially mutated candidate state unless an explicit planning phase
publishes a typed projection for later participants.

Shared geometry does not imply one generic feature policy. Tables, formulas,
names, validations, conditional formats, merges, borders, objects, and future
Pivots retain explicit semantics.

### Future lazy transformation constraints

The initial oracle applies structural transformations eagerly while preparing a
detached candidate. A later optimized engine may retain a versioned persistent
transform chain, but only under these constraints:

- reading a published version never mutates that version or command history;
- every lazily transformed value is keyed by source version and transform
  version, and stale results cannot publish;
- compaction occurs during candidate preparation or explicit maintenance, not
  as a surprise side effect of an ordinary read;
- compaction has a measured memory and latency budget and a rebuild path;
- irreversible transformations do not rely on an unbounded parser cache to make
  undo possible;
- dynamic-array and other derived footprints are fully coherent at publication
  and are never repaired lazily by a reader.

Lazy transformation is therefore a measured representation optimization, not a
change to command semantics, immutability, or exact version restoration.

## History and Version Restoration

The future session owns the undo/redo timeline, but the engine provides exact,
opaque version restoration capabilities.

History behavior is conceptually:

```text
undo -> publish retained previous version and its exact calculation snapshot
redo -> publish retained next version and its exact calculation snapshot
```

Undo does not execute an approximate inverse command and does not recalculate
volatile formulas merely to reconstruct a previous view.

Initial history should retain bounded structurally shared versions. A patch or
command log is not required for the first engine.

## Persistence and File Formats

Persistence is a host effect outside the engine transaction publisher:

```text
engine publishes immutable version N
  -> returns version N and its change set
host persistence coordinator
  -> materializes/serializes that exact version
  -> tracks saving, saved, dirty, and failed status
```

The headless kernel does not pretend that an in-memory pointer swap and external
I/O form one atomic primitive.

The future native `.msheet` format will require a new versioned schema and
migration from the current combined `CellData` representation. Its durable
document will serialize versioned canonical formula IR rather than requiring
formula source to reconstruct workbook meaning. It also carries the lossless
token/syntax presentation associated with understood formulas and may carry an
explicitly labeled calculation snapshot/cache for fast reopening and exact
visible preservation. Presentation and cached results never become authoritative
over canonical inputs.

XLSX remains a lossy adapter. On import it parses SpreadsheetML formula text to
unbound formulas and submits semantic workbook commands; on export it prints
canonical formulas using adapter-owned language and format rules. It also maps
cached results and feature records to the engine's canonical/calculated model.
OOXML structures do not determine engine internals.

Preserving an unsupported imported formula as opaque source is a distinct
interoperability policy. An opaque formula, if introduced, is explicitly
uncalculable or cache-backed under documented rules and is never mislabeled as a
validated `CanonicalFormula`.

## Storage and Performance

The first implementation uses the clearest sparse representation that can prove
semantics. It does not pre-commit to a final persistent data structure.

Candidate optimized stores include:

- fixed-size spatial chunks or tiles;
- persistent hash maps/tries;
- versioned copy-on-write stores;
- adaptive sparse/dense tiles;
- another benchmark-proven design.

Storage policy may vary by sheet, region, or workload and may adapt as density
changes. A one-time dense-versus-sparse choice based only on initial contents is
not a durable semantic or performance contract.

Authoring-parser caches, canonical-formula interners, prepared-program interners,
range aggregate caches, criterion caches, lookup indexes, and calculation-value
caches are separate mechanisms.
Each has one owner and an explicit key, bound, version dependency, invalidation
rule, observability classification, and rebuild path. Enabling or disabling any
ephemeral optimization must not change spreadsheet answers.

Required performance contracts for the eventual production store:

- `currentVersion()` and ordinary read snapshots are O(1);
- a one-cell edit is not O(total populated cells);
- unchanged branches preserve identity across adjacent versions;
- sequential edits do not clone the complete workbook;
- rectangular writes and structural edits have measured budgets;
- export/materialization may be O(document size), ordinary edits may not;
- bounded history shares unchanged structure and has a measurable memory cap;
- calculation reads remain efficient on representative sparse and dense sheets.

Storage is selected only after benchmarks cover:

- single-cell writes;
- sequential typing;
- rectangular paste;
- sparse and dense range reads;
- row, column, and bounded-lane structural edits;
- full recalculation;
- later incremental recalculation;
- export materialization;
- retained-version memory.

## Repository and Package Layout

The successor lives under one top-level boundary:

```text
engine-next/
  NORTH_STAR.md
  README.md                         # optional short entry point later
  docs/
    semantic-contract.md
    architecture.md
    decisions/

  packages/
    semantics/
    formula/
    workbook/
    testkit/
```

Initial package names:

- `@msheet-next/semantics`
- `@msheet-next/formula`
- `@msheet-next/workbook`
- `@msheet-next/testkit` (private and test-only)

Dependency direction:

```text
@msheet-next/semantics
          ↓
@msheet-next/formula
          ↓
@msheet-next/workbook
          ↓
@msheet-next/testkit  (test use only)
```

`testkit` may drive public APIs and use explicitly exported diagnostic/oracle
hooks. Production packages never import `testkit`.

The workbook package exposes one explicit composition root that constructs the
semantic settings, function registry, formula binder/program services, workbook
stores, calculator, command preparer, validator, and publisher in a visible
dependency order. Source parsers and printers compose outside this kernel root.
Subsystems receive narrow dependencies through constructors or factories; there
is no ambient service locator or caller-assembled bag of semantic callbacks.

The root npm workspace may later add `engine-next/packages/*`. `engine-next` does
not create a second lockfile or nested package-manager universe unless a future
decision records a concrete reason.

### Why only four initial packages

Package boundaries should enforce ownership, not mirror every directory.

- `semantics` owns values, errors, identities, ranges, references, settings, and
  calculation epochs.
- `formula` owns formula syntax, parsing/printing APIs, unbound and canonical IR
  types, binding and program preparation services, evaluation, coercion,
  function definitions, and the initially migrated function set.
- `workbook` owns canonical state, storage, versions, commands, transactions,
  structural features, calculation snapshots, and the public headless facade.
- `testkit` owns the slow oracle, generators, differential harnesses, and shared
  test fixtures.

Formula function families remain modules inside `formula` initially. Separate
formula-pack packages are introduced only when the new value/function contract
is stable and independent packaging provides demonstrated value.

## Isolation Rules

Until an explicit cutover phase:

1. `engine-next` production code does not import current `@msheet/*` packages.
2. Current production packages do not import `@msheet-next/*`.
3. Existing fixtures may be copied or consumed only from test tooling.
4. Ported code records provenance in the commit or decision record and is
   adapted to new contracts rather than mechanically preserved.
5. No current `WorkbookDocument`, `CellData`, `WorkbookKernelContext`,
   `DocumentMutationOptions`, or recalc-plan type crosses into the new model.
6. No React, DOM, browser, Zustand, session, renderer, or app dependency exists
   below `engine-next`.
7. Production semantics do not read ambient time, randomness, locale, file
   system, network, or process environment.
8. Host effects enter through explicit validated inputs or commands.
9. Public JSON, import, and future plugin boundaries receive runtime validation;
   TypeScript types alone are not trusted.
10. New shortcuts that violate these rules require an explicit amendment to this
    document, not a temporary exception hidden in code.

## TypeScript and Runtime Safety

Initial packages should enable:

```json
{
  "strict": true,
  "noUncheckedIndexedAccess": true,
  "exactOptionalPropertyTypes": true,
  "noImplicitOverride": true,
  "noFallthroughCasesInSwitch": true,
  "useUnknownInCatchVariables": true,
  "noUncheckedSideEffectImports": true
}
```

Additional rules:

- semantic primitives and IDs are branded;
- published structures are recursively read-only at their API surface;
- mutable draft/build types are private and visibly distinct;
- tagged-union switches are exhaustive;
- `any` is forbidden in production semantic packages;
- unsafe casts are isolated and justified;
- test/development builds deep-freeze published versions where practical;
- JavaScript exceptions represent implementation or boundary failures, not
  normal spreadsheet errors;
- broad `catch` blocks may not silently convert engine defects into plausible
  workbook behavior.

## Testing Strategy

### Slow oracle

`@msheet-next/testkit` contains a deliberately simple reference implementation
that:

- uses straightforward sparse storage;
- rebuilds all formula programs;
- rebuilds all dependencies;
- recalculates every formula;
- applies structural edits directly and clearly;
- favors inspectability over performance.

The oracle is an architectural component, not temporary test scaffolding.

### Required differential properties

At minimum:

```text
incremental calculation == full rebuild
optimized storage == naive storage
command batch == specified equivalent command sequence
command + undo == exact original version
redo after undo == exact edited version
source parse -> unbound print -> parse preserves unbound formula semantics
canonical-formula serialize -> load preserves canonical formula IR
save -> load preserves canonical state
prepared program evaluation == direct canonical-tree evaluation
validated direct canonical input == equivalent parsed-and-bound input
canonical-formula interning enabled == canonical-formula interning disabled
lossless presentation change does not change canonical formula meaning
no-op bind preserves authored tokens and trivia
semantic rewrite preserves tokens and trivia outside affected nodes
full-printer fallback reparses to the rewritten canonical formula
presentation-only edit reuses equivalent formula meaning and calculation
resolved dependencies == dependencies rebuilt from canonical formula IR
semantic dependency API == dependencies implied by canonical formula and placement
shared program + different placement == independently prepared formula meaning
cached evaluation == evaluation with ephemeral caches disabled
published calculation snapshot belongs to published canonical version
stale async/versioned work cannot publish
```

Focused generated properties also cover:

- different formula-language spellings parse to the same unbound formula where
  the compatibility contract declares them equivalent;
- identifier tokens may normalize after semantic rename while unrelated lexical
  layout remains preserved;
- editing one cell cannot change another cell sharing its canonical formula;
- unqualified cell references use the formula placement's sheet;
- explicit sheet references survive rename through `SheetId`;
- worksheet-scoped names shadow workbook-scoped names only where applicable;
- unresolved sheet and name symbols bind without source-text rewrites;
- a reference value cannot read through a foreign runtime identity;
- cyclic SCCs produce cycle values without preventing unrelated evaluation;
- repeated writes in a batch produce one deterministic final change entry.

### Generated command sequences

Seeded generators should eventually cover:

- add, rename, reorder, and delete sheet;
- set typed literal and unbound or canonical formula;
- clear cell;
- define and rename name;
- insert/delete rows and columns;
- insert/delete bounded cell lanes;
- copy and move range;
- undo and redo;
- recalculate with a new epoch;
- serialize and reload canonical state.

Every failure prints the seed, minimized sequence, semantic version, and
calculation epoch.

### External compatibility evidence

Excel and LibreOffice fixtures validate claimed external behavior. The current
engine may be used as a differential source only for behavior already known to
be correct. Current behavior is never automatically the oracle.

## Delivery Phases

### Phase 0: Semantic constitution and scaffolding

Deliverables:

- initial `engine-next` package workspace;
- semantic target and compatibility policy;
- value, error, identity, range, and reference algebra;
- contextual current-sheet and scoped-name reference algebra;
- unbound-formula, canonical-formula, and prepared-program boundaries;
- canonical-formula sharing versus cell-owned placement and presentation;
- lossless token/trivia presentation ownership, node correspondence, rewrite,
  and full-printer fallback contracts;
- canonical/calculated/runtime state classification;
- calculation epoch and determinism contract;
- program-cache, graph-cache, and index lifetime contracts;
- command/result/error vocabulary;
- native-format migration questions recorded;
- failing architecture contract tests;
- initial slow-oracle design.

Exit criteria:

- no unresolved ambiguity about which state is canonical;
- selective identity policy is accepted;
- formula references have an identity-aware or explicitly contextual semantic
  representation;
- canonical workbook formula meaning does not depend on reparsing authored
  source;
- ambient time/randomness/locale cannot enter semantic code;
- package dependency and isolation checks exist;
- no production dependency on the current engine exists.

### Phase 1: Reference kernel vertical

Deliverables:

- canonical workbook and immutable version types;
- add/rename/delete sheet commands;
- set typed-literal, semantic formula-input, and clear-cell commands;
- a deliberately small canonical formula subset and optional authoring parser
  facade for its source syntax;
- lossless formula presentation preserved through no-op binding and regenerated
  for direct canonical input;
- full formula rebuild and full recalculation;
- non-recursive SCC cycle discovery with continued acyclic evaluation;
- typed batch commands with one calculation and coalesced change set;
- calculation snapshots and dynamic-array foundation;
- sealed prepare/publish transaction boundary;
- exact retained-version restoration;
- seeded command-sequence tests.

Exit criteria:

- old published versions remain unchanged;
- invalid commands have zero observable effects;
- calculated snapshots always match their canonical version and epoch;
- stable-ID rename behavior works without semantic name rebinding;
- unqualified current-sheet and scoped-name behavior passes placement tests;
- presentation-only layout differences leave canonical meaning and results
  unchanged;
- equivalent filled formulas may share canonical and prepared representations
  without sharing placement, presentation, dependencies, or results;
- volatile calculation is reproducible from the recorded epoch;
- the reference vertical passes the oracle properties.

### Phase 2: Structural compiler

Deliverables:

- normalized structural edit algebra;
- row and column insert/delete;
- bounded cell-lane insert/delete;
- range move and copy semantics;
- formula/name semantic-reference transformation;
- explicit policies for the initially supported structural features;
- structural metamorphic and undo properties.

Exit criteria:

- every participant plans from one before-version;
- commit performs no feature semantics;
- edit plus undo restores the exact original version;
- reference behavior passes generated and compatibility fixtures.

### Phase 3: Formula surface migration

Deliverables:

- stable function metadata and centralized coercion;
- migration of current function families in evidence-driven batches;
- reference-returning and dynamic-reference functions;
- formula conformity fixtures ported to the new contracts;
- explicit supported/divergent/unsupported matrix.

Exit criteria:

- migrated functions do not depend on legacy value or evaluator types;
- claimed Excel-compatible behavior has strict evidence;
- no function performs invisible workbook reads;
- formula errors and engine defects remain distinguishable.

### Phase 4: Measured optimization

Deliverables:

- representative performance and memory baselines;
- benchmarked persistent/COW cell storage;
- incremental dependency graph and dirty propagation;
- range vertices or equivalent representation, including measured chaining for
  growing associative ranges;
- an exact semantic dependency-query path separate from graph scheduling edges;
- version-sharing and bounded-history measurements;
- continuous differential validation against the oracle.

Exit criteria:

- optimized behavior equals full rebuild on generated suites;
- one-cell edits are not O(total populated cells);
- large range dependencies avoid pathological edge expansion;
- performance budgets are met without weakening semantic invariants.

### Phase 5: Feature expansion and cutover preparation

Possible scopes include tables, validation, conditional formatting, filters,
objects, Pivots, native format v2, XLSX bridge adaptation, and a compatibility
facade for future session integration.

Each feature migrates as a vertical semantic slice with canonical state,
commands, structural policies, calculation effects, oracle coverage, and format
mapping considered together.

Cutover is a separate decision. `engine-next` does not enter the app merely
because its simple grid features work.

## Cutover Gates

Before replacing the current engine:

- the new semantic contract is versioned and documented;
- native-document migration is implemented and reversible through backups or
  explicit export policy;
- the required product feature matrix is complete;
- current supported workbook fixtures load with explicit diagnostics;
- formula and structural compatibility suites pass;
- optimized/full-rebuild differential suites pass at scale;
- old-version immutability and exact undo contracts pass for every command
  family;
- async/versioned work cannot publish stale results;
- performance and memory budgets are met;
- session integration occurs through a narrow facade rather than importing
  internals;
- the current mutation architecture can be removed rather than maintained as a
  permanent second production path.

## Open Decisions

These questions are intentionally unresolved and must receive explicit decision
records before their answers become implementation dependencies:

1. Exact canonical representation for literal authored text versus normalized
   typed values.
2. Whether manual calculation mode belongs in `msheet-formula-v1` or a later
   semantics version.
3. Exact time-zone contract for date/time volatile functions and parsing.
4. ID generation strategy and whether imported durable IDs must be UUIDs,
   deterministic IDs, or validated opaque strings.
5. Exact lossless-presentation preservation matrix for no-op load/save, identity
   rename, copy/fill, and each structural rewrite category.
6. Initial dependency semantics for conditionally evaluated branches and the
   circular-reference contract beyond explicit cycle errors.
7. Canonical representation of row/column metadata and formatting ranges.
8. First benchmark candidates for persistent cell storage.
9. Native `.msheet` v2 treatment of calculated snapshots and cache validity.
10. Minimum feature surface required before session/app integration begins.
11. Whether unresolved sheet/name symbols are durable canonical records or
    deterministically rebuilt prepared-runtime records.
12. Opaque preservation policy for unsupported imported formulas and the status
    of their imported cached results.

An unresolved item may be prototyped, but a prototype does not silently settle
the decision.

## Settled Decision Log

### 2026-08-23: Separate successor tree

The successor engine lives under `engine-next/` and does not modify or depend on
the current engine during the foundational phase.

### 2026-08-23: Headless-only initial scope

Session, renderer, interaction, app, DOM, browser effects, and persistence are
outside the initial implementation.

### 2026-08-23: Versioned msheet semantics

Excel is a compatibility oracle for claimed supported behavior, not a blanket
promise of full Excel 365 implementation.

### 2026-08-23: Canonical/calculated separation

Canonical inputs and definitions are separate from observable calculation
snapshots. Both publish as one immutable workbook version.

### 2026-08-23: Selective stable identity

Sheets, tables, table columns, defined names, and similar semantic objects use
stable IDs. Cells remain positional slots identified by sheet ID and coordinates.

### 2026-08-24: Durable canonical formula IR and semantic command boundary

Decision record:
[`0001-canonical-formula-ir-boundary.md`](docs/decisions/0001-canonical-formula-ir-boundary.md).

Localized source text and formula-language settings belong to authoring and
format boundaries. The workbook accepts locale-neutral unbound formulas or
direct canonical formulas through semantic commands and stores validated,
immutable, serializable, versioned `CanonicalFormula` IR as authoritative cell
content. A lossless token/syntax companion preserves authored layout but cannot
determine calculation meaning.

Canonical formula IR uses stable IDs for explicit targets, contextual
current-sheet and scoped-name lookups where workbook semantics require them, and
explicit relative/absolute axes. `DefinedNameId` identifies a definition, not
every unqualified use of its spelling. Placement-specific bindings,
dependencies, graph identities, caches, and executable program details belong
to rebuildable prepared runtime rather than canonical data.

Semantic rewrites update canonical formula nodes first. The presentation
rewriter preserves tokens and trivia associated with unchanged nodes and
regenerates affected semantic tokens; a deterministic full printer is the
fallback. This permits whitespace preservation while identifier casing or
spelling changes after a semantic rewrite.

Equivalent canonical formulas may be interned across cells, but interning is an
unobservable optimization rather than durable formula identity. Placement,
lossless presentation, contextual bindings, dependencies, and calculated values
remain cell-specific, and editing one cell never mutates another cell sharing
the value.

### 2026-08-23: Calculation-kernel constraints from mature-engine evidence

The initial oracle uses non-recursive SCC cycle discovery, lazy version-bound
reference views, placement-specific dependency binding, typed batch commands,
and deterministic change coalescing. Later optimized graphs represent large
ranges without one edge per cell and remain distinct from the exact semantic
dependency-query contract. Caches and indexes are bounded or reclaimable,
version-aware, independently rebuildable, and never part of undo correctness.

Lazy structural transformations, if introduced after measurement, cannot mutate
published state during reads or defer spill-footprint coherence beyond
publication.

### 2026-08-23: Mutable preparation, immutable publication

Owned mutable transients are allowed during command preparation. Published
versions are immutable and preparation failure discards candidates rather than
rolling back live state.

### 2026-08-23: Oracle before optimization

The first engine fully rebuilds and recalculates. Incremental graphs, compact
storage, bytecode, and workers follow only with differential proof and benchmarks.

### 2026-08-23: Host-owned persistence

The headless transaction publisher performs no external persistence I/O.

### 2026-08-23: Four initial packages

The initial packages are `semantics`, `formula`, `workbook`, and test-only
`testkit`. Further splits require demonstrated ownership or distribution value.

## Living-Specification Process

This document is expected to evolve, but not casually.

For a settled architectural change:

1. state the problem and evidence;
2. list meaningful alternatives;
3. record the chosen decision and consequences under `engine-next/docs/decisions/`;
4. update the relevant normative section here;
5. update the settled decision log;
6. add or update an enforceable architecture or semantic test where possible.

Open implementation details may be refined without a decision record when they
do not alter ownership, semantics, public contracts, determinism, or migration
strategy.

The document should always distinguish:

- settled decisions;
- illustrative type names or shapes;
- open decisions;
- later optimizations;
- current implementation status.

## Restart Prompt

Use this prompt when beginning the implementation:

> Read `engine-next/NORTH_STAR.md` completely. Execute Phase 0 only: scaffold
> the isolated `@msheet-next/semantics`, `@msheet-next/formula`,
> `@msheet-next/workbook`, and private `@msheet-next/testkit` packages; specify
> and test the value, identity, reference, semantic-settings, calculation-epoch,
> state-classification, and command-result contracts. Do not import current
> production `@msheet/*` packages, do not implement app/session/renderer/file-I/O
> integration, do not choose an optimized cell store, and do not begin broad
> formula-function migration. Record unresolved semantic choices as explicit
> decisions rather than embedding assumptions in code.
