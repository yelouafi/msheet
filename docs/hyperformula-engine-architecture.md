# HyperFormula Engine Architecture

Updated: 2026-08-23

## Purpose

Reference notes on the internal architecture of
[`handsontable/hyperformula`](https://github.com/handsontable/hyperformula), read
from the source rather than the published guides. Scope is the headless
calculation engine only — parsing, dependency tracking, evaluation, structural
edits, names, sheets, undo. Nothing about Handsontable integration or UI.

The intent is comparative: msheet is moving toward an immutable workbook kernel
(see [`immutable-workbook-command-transaction-refactor.md`](./immutable-workbook-command-transaction-refactor.md)),
and HyperFormula is the most complete counter-example — a mature engine that
committed hard to mutation. Where a design choice has a cost, this document
names the cost.

Source read at the current default branch (`3.x` line, 2025 copyright headers).
Symbol references are `path:Symbol`; line numbers are deliberately omitted
because they drift.

---

## 1. Module map

| Path | Owns |
| --- | --- |
| `src/HyperFormula.ts` | Public API. ~4,800 lines, entirely synchronous. Every mutating method ends in `recomputeIfDependencyGraphNeedsIt()`. |
| `src/CrudOperations.ts` | Validation + undo-entry creation. Wraps `Operations`. |
| `src/Operations.ts` | Low-level edits against the graph. No validation, no undo. |
| `src/UndoRedo.ts` | Undo/redo stacks as a command log. |
| `src/parser/` | Chevrotain lexer + parser, AST types, AST cache, unparser. |
| `src/DependencyGraph/` | The single mutable state container: vertices, edges, four lookup maps. |
| `src/Evaluator.ts` | Orders and drives recalculation. |
| `src/interpreter/` | AST walker, `FunctionRegistry`, ~360 functions across 52 plugin classes. |
| `src/dependencyTransformers/` | One class per structural edit; rewrites ASTs and addresses. |
| `src/LazilyTransformingAstService.ts` | Version counter + append-only transformation queue. |
| `src/NamedExpressions.ts` | Named expression stores and their pseudo-sheet addressing. |
| `src/Lookup/` | `ColumnIndex` / `ColumnBinarySearch` — `VLOOKUP`/`MATCH` acceleration. |
| `src/Serialization.ts`, `src/Exporter.ts` | Internal values → public values; ASTs → text. |
| `src/BuildEngineFactory.ts` | Wiring. The clearest single file for reading dependency order. |

`BuildEngineFactory.buildEngine` constructs in this order: `Config` →
`NamedExpressions` → `FunctionRegistry` → `LazilyTransformingAstService` →
`DependencyGraph` → `ColumnSearchStrategy` → `ParserWithCaching` → helpers →
`Operations` → `UndoRedo` → `CrudOperations` → `Serialization` → `Interpreter`
→ `GraphBuilder` → `Evaluator`.

---

## 2. Value and type model

`src/interpreter/InterpreterValue.ts`:

```
InterpreterValue = InternalScalarValue | SimpleRangeValue
InternalScalarValue = ExtendedNumber | RawNoErrorScalarValue | CellError
RawNoErrorScalarValue = number | string | boolean | EmptyValue
```

- **`EmptyValue`** is a sentinel object, not `undefined`. `evaluateNullToZero`
  config decides whether a formula returning it surfaces as `0`.
- **`ExtendedNumber`** wraps a raw number with a subtype (`DateNumber`,
  `TimeNumber`, `DateTimeNumber`, `CurrencyNumber`, `PercentNumber`). Dates are serial numbers
  with a tag, so arithmetic is plain float arithmetic and formatting is a
  property of the value, not of the cell.
- **`CellError`** is an ordinary value. It propagates through operators, is
  cached on vertices, and is compared like anything else. Nothing throws during
  evaluation. Every binary operator has to handle it explicitly — the cost of
  the choice.
- **`SimpleRangeValue`** (`src/SimpleRangeValue.ts`) is a first-class 2-D block
  of values. It carries either materialized `data` or a lazy reference to a
  range in the graph, so `SUM(A1:A100000)` does not necessarily materialize an
  array.

---

## 3. Formula representation

### 3.1 AST

`src/parser/Ast.ts` — a tagged union, ~24 node types (`AstNodeType`). Plain
object literals, no classes, no visitors. `PLUS_OP`, `FUNCTION_CALL`,
`CELL_REFERENCE`, `CELL_RANGE`, `COLUMN_RANGE`, `ROW_RANGE`, `NAMED_EXPRESSION`,
`ARRAY`, `ERROR_WITH_RAW_INPUT`, etc.

ASTs are treated as **immutable**. Transformations produce new nodes; nothing is
edited in place. This is the one immutable island in the engine, and it exists
specifically to make sharing safe.

### 3.2 References are offsets, not addresses

Two distinct types:

| Type | Meaning | Where it lives |
| --- | --- | --- |
| `SimpleCellAddress` | `{ sheet, col, row }`, absolute | Graph, address mapping, public API |
| `parser/CellAddress` | offset from the formula's own cell + a `CellReferenceType` | Inside ASTs |

`CellReferenceType` is one of `RELATIVE`, `ABSOLUTE`, `ABSOLUTE_COL`,
`ABSOLUTE_ROW`. `CellAddress.toSimpleCellAddress(baseAddress)` resolves at
evaluation time:

```ts
// parser/CellAddress.ts
RELATIVE     → simpleCellAddress(sheet, base.col + this.col, base.row + this.row)
ABSOLUTE     → simpleCellAddress(sheet, this.col, this.row)
ABSOLUTE_COL → simpleCellAddress(sheet, this.col, base.row + this.row)
ABSOLUTE_ROW → simpleCellAddress(sheet, base.col + this.col, this.row)
```

Consequences:

- Copy-paste of a formula is structurally free — the same AST, a different base
  address.
- Two formulas with the same *shape* are the same object (see below).
- Sheet component is a **numeric id**, optional (`undefined` = same sheet as the
  formula). This is what makes sheet rename nearly free — §9.

### 3.3 Parser cache

`src/parser/ParserWithCaching.ts` + `src/parser/Cache.ts`.

The cache key is computed from the **token stream**, not the source text, with
every reference replaced by its offset hash:

```
CellAddress.hash(withSheet)  // parser/CellAddress.ts
  RELATIVE      → `#${row}R${col}`
  ABSOLUTE      → `#${row}A${col}`
  ABSOLUTE_COL  → `#${row}AC${col}`
  ABSOLUTE_ROW  → `#${row}AR${col}`
```

Function names are canonicalized through the i18n mapping before hashing, so
`=SUMA(A1:A3)` (pl) and `=SUM(A1:A3)` (en) share a cache entry.

```
B1: =A1+1  →  key "#0R-1+1"   ┐
D7: =C7+1  →  key "#0R-1+1"   ┘ same key, same Ast object
B1: =$A$1+1 → key "#0A0+1"      different key (absolute refs kill sharing)
```

A cache entry is `{ ast, relativeDependencies, hasVolatileFunction,
hasStructuralChangeFunction }`. Volatility and structural-dependence are
computed **once, at parse time**, by walking the AST for functions the registry
flags — see `Cache.doesContainFunctions`. They are then carried as booleans on
the vertex.

Note that `dependencies` are recollected per call (`collectDependencies`) rather
than taken from the cache entry, because they must be absolutized against the
caller's base address.

Entries are never evicted. `ParserWithCaching.rememberNewAst` re-registers ASTs
produced by transformations so they stay shared and so undo can find them by
hash (§11).

---

## 4. The dependency graph

`src/DependencyGraph/`. One mutable object graph, `DependencyGraph`, aggregating:

| Component | Question it answers in O(1) |
| --- | --- |
| `AddressMapping` | address → vertex |
| `Graph` | vertex → dependents; which vertices are dirty/volatile |
| `RangeMapping` | rectangle → `RangeVertex` |
| `SheetMapping` | sheet name ↔ sheet id |
| `ArrayMapping` | address → the array formula spilling over it |

### 4.1 Vertex types

| Class | Holds |
| --- | --- |
| `ValueCellVertex` | `{ parsedValue, rawValue }` — the literal, both as typed and as entered |
| `ScalarFormulaVertex` | `formula: Ast`, `cellAddress`, `version`, `cachedCellValue?` |
| `ArrayFormulaVertex` | same + an `ArrayValue` covering its spill rectangle |
| `RangeVertex` | an `AbsoluteCellRange` + two caches (§7) |
| `EmptyCellVertex` | shared singleton for referenced-but-blank cells |
| `ParsingErrorVertex` | preserves the raw text of an unparseable formula |

`ScalarFormulaVertex.getCellValue()` **throws** if the vertex has not been
computed. Reading state is only legal after evaluation has drained the dirty
set. This is a real sharp edge of the mutable design.

### 4.2 Edges

`Graph.addEdge(from, to)` is called as `addEdge(dependency, dependent)` in
`DependencyGraph.processCellDependencies` — **edges point precedent →
dependent**, i.e. in the direction recalculation flows. `adjacentNodes(v)`
therefore yields dependents, and that is what the public
`getCellDependents()` returns.

(The published guide `docs/guide/dependency-graph.md` describes the edge in the
opposite direction. The implementation is authoritative.)

Storage is deliberately primitive: `nodesSparseArray: Node[]` and
`edgesSparseArray: NodeId[][]`, both sparse, both allowed to contain holes for
removed nodes. Every read filters. Vertices carry their own `idInGraph`, set by
the graph.

### 4.3 Address mapping: two strategies

`AddressMapping` delegates per sheet to a strategy chosen at build time by
`ChooseAddressMapping`:

- `DenseStrategy` — `CellVertex[][]` indexed `[row][col]`.
- `SparseStrategy` — `Map<col, Map<row, CellVertex>>`.

`DenseSparseChooseBasedOnThreshold(threshold)` picks based on the measured fill
ratio of the initial data; `AlwaysDense` / `AlwaysSparse` override. Exposed as
the `chooseAddressMappingPolicy` config option.

Row/column insertion is implemented *inside* the strategy (`addRows`,
`removeColumns`, …) by splicing the underlying arrays or rekeying the maps.
This is the physical part of a structural edit — it happens eagerly. Only the
*formula rewriting* is deferred (§8).

### 4.4 Ranges as nodes

Every distinct rectangle referenced by any formula gets exactly one
`RangeVertex`, keyed in `RangeMapping` by serialized start/end. Cells in the
range point to it; it points at the formulas that use it. Two benefits: the
aggregate is computed once for N formulas, and invalidation is a single edge.

**The quadratic problem.** `Bn = SUM(A1:An)` for n = 1..100 is
1+2+…+100 = 5,050 edges; O(n²) in the data size.

**The fix** — `RangeMapping.findSmallerRange`:

```ts
// if A1:A4 is requested and A1:A3 already exists,
// return { smallerRangeVertex: A1:A3, restRange: A4:A4 }
```

`processCellDependencies` then adds one edge from the smaller range and edges
only for the cells in `restRange`. Edge count drops to O(n). If no smaller
range exists the vertex is marked `bruteForce = true` and wired to every cell;
if a smaller range appears *later*, the brute-force edges are removed and
replaced by the chain.

This works only because the aggregates people write over growing ranges are
associative — `NumericAggregationPlugin` explicitly looks for the smaller
range's cached value and folds the tail into it.

**Visible cost:** `getCellPrecedents()` on a large range returns *some* of the
contained cells and sub-ranges, not all of them. The public API documents this.
A graph optimized for recalculation is not the graph a user would draw.

### 4.5 Infinite ranges

`A:A` / `1:1` produce `AbsoluteColumnRange` / `AbsoluteRowRange` with an
infinite bound. Their vertices are registered in `Graph.infiniteRangeIds`, and
`DependencyGraph.correctInfiniteRangesDependency(address)` runs on **every**
cell write to wire a newly created cell into any infinite range that now
contains it. This is the price of supporting full-column references over a
sparse address space.

---

## 5. Evaluation

### 5.1 Two phases, always

Writing a cell computes nothing. `DependencyGraph.setFormulaToCell` /
`setValueToCell` mutate structure and call `graph.markNodeAsDirty(vertex)`.
Recalculation is a separate drain:

```ts
// HyperFormula.ts
private recomputeIfDependencyGraphNeedsIt(): ExportedChange[] {
  if (this._evaluationSuspended) return []
  const changes = this._crudOperations.getAndClearContentChanges()
  const verticesToRecomputeFrom = this.dependencyGraph.verticesToRecompute()
  this.dependencyGraph.clearDirtyVertices()
  this.compactLazyTransformationsIfNeeded()
  if (verticesToRecomputeFrom.length > 0) {
    changes.addAll(this.evaluator.partialRun(verticesToRecomputeFrom))
  }
  const exported = changes.exportChanges(this._exporter)
  if (!changes.isEmpty()) this._emitter.emit(Events.ValuesUpdated, exported)
  return exported
}
```

`verticesToRecompute()` = `dirty ∪ volatile`, deduplicated
(`Graph.processDirtyAndVolatileNodeIds`). `suspendEvaluation()` /
`resumeEvaluation()` — and `batch(fn)`, which wraps them — make the drain
happen once for many edits.

### 5.2 Ordering: seeded Tarjan

`src/DependencyGraph/TopSort.ts` is an **iterative** implementation of Tarjan's
SCC algorithm (explicit DFS + SCC stacks; recursion would blow the stack on a
deep chain). One pass returns `{ sorted, cycled }`.

Two entry points:

- `Evaluator.run()` — full build, seeds from all vertices.
- `Evaluator.partialRun(vertices)` — seeds from the dirty set only, so cost
  tracks the blast radius of the edit rather than sheet size.

Cycles are data, not exceptions: every vertex in a non-singleton SCC (or a
self-loop) gets `new CellError(ErrorType.CYCLE, undefined, vertex)` as its
value, and the rest of the sheet evaluates normally.

Cycle detection is **structural**, not value-based: `IF(cond, A1, B1)` depends
on both branches regardless of `cond`, so a circular reference in the untaken
branch still yields `#CYCLE!`. Listed in `known-limitations.md`.

### 5.3 Per-vertex step and short-circuit

```ts
// Evaluator.recomputeVertex
if (vertex instanceof FormulaVertex) {
  const currentValue = vertex.isComputed() ? vertex.getCellValue() : undefined
  const newCellValue = this.recomputeFormulaVertexValue(vertex)
  if (newCellValue !== currentValue) {
    changes.addChange(newCellValue, address)
    this.columnSearch.change(...)
    return true          // continue to dependents
  }
  return false           // prune: dependents are not visited
} else if (vertex instanceof RangeVertex) {
  vertex.clearCache()
  return true
}
```

The boolean return is the propagation gate. Note it is reference/`!==`
equality — `ExtendedNumber` wrappers are fresh objects, so numeric formulas
generally do not short-circuit; plain values and errors do.

`ArrayFormulaVertex` gets an extra guard: if the spill rectangle is occupied,
`setNoSpace()` returns `#SPILL!` instead of evaluating.

### 5.4 ContentChanges

`src/ContentChanges.ts` — a `Map` keyed by `addressKey(address)`, so a cell
changed twice inside a batch is reported once, and writing a
`SimpleRangeValue` deletes the per-cell entries it covers. Exported through
`Exporter` into `[{ address, newValue }]` and emitted as `Events.ValuesUpdated`.

---

## 6. The interpreter and function plugins

`src/interpreter/Interpreter.ts` is a straight `switch` over `AstNodeType`. No
compilation step, no closure building — the AST is walked on every evaluation.

Functions are plugin classes (`src/interpreter/plugin/`) extending
`FunctionPlugin`, each declaring `implementedFunctions` metadata:
argument types, coercion rules, optionality, repeat-last-arg, whether the
function is volatile, whether it depends on sheet structure, whether it takes
raw ranges. `runFunction()` reads that metadata to sanitize arguments, so
plugin bodies mostly receive already-coerced values.

`FunctionRegistry` is static-registry based, which is what makes the build
tree-shakeable (`HyperFormula.registerFunctionPlugin`). Custom functions use
exactly the same path as built-ins — there is no second-class extension API.

Two flags on the registry drive caching behaviour globally:

- `isFunctionVolatile` → `RAND`, `NOW`, `TODAY`, … The vertex joins a permanent
  volatile set merged into every recalculation.
- `isFunctionDependentOnSheetStructureChange` → `ROW`, `COLUMN`, `COLUMNS`, … 
  Dirty only when the sheet's shape changes.

---

## 7. Caching layers

Six independent mechanisms with different invalidation rules.

| Cache | Key → value | Invalidated when |
| --- | --- | --- |
| Parser AST cache | token hash → `{ ast, deps, volatile flags }` | Never |
| Vertex value | vertex → last `InterpreterValue` | That vertex recomputes |
| Range aggregates | `RangeVertex.functionCache`: `"SUM"` → value | Any member cell changes (`clearCache()` during topo walk) |
| Criterion cache | `RangeVertex.criterionFunctionCache`: cacheKey → (`"<=5"` → value) | Same, **plus** all `dependentCacheRanges` are cleared |
| Range chaining | `A1:A4` folds `A1:A3`'s cached value | Follows the graph edge automatically |
| Column index | value → sorted row ids, per column | Opt-in `useColumnIndex`; turns `VLOOKUP`/`MATCH` from a scan into a lookup |

`CriterionFunctionCompute` (`SUMIF`, `COUNTIF`, `AVERAGEIF`) is where chaining
pays off most: `findSmallerRangeForMany` finds the shorter condition/value
range pair, reuses its criterion map, and folds only the new rows in.

`ColumnIndex` entries carry their own `version` field and are transformed by the
same lazy mechanism as formula vertices — see `ColumnIndex.ensureRecentData`.
Wildcards and regex criteria fall back to `ColumnBinarySearch` even when the
index is on.

---

## 8. Structural edits

The hardest problem in the engine: inserting a row must shift every reference
below it, workbook-wide.

### 8.1 Transformers

`src/dependencyTransformers/` — one class per operation, all extending
`Transformer`:

| Transformer | `isIrreversible()` |
| --- | --- |
| `AddRowsTransformer`, `AddColumnsTransformer` | `false` |
| `RemoveRowsTransformer`, `RemoveColumnsTransformer` | `true` |
| `MoveCellsTransformer` | `true` |
| `RenameSheetTransformer` | `true` |
| `CleanOutOfScopeDependenciesTransformer` | `true` |
| `CombinedTransformer` | delegates |

Each implements `transformCellAddress`, `transformCellRange`,
`transformColumnRange`, `transformRowRange`, and `fixNodeAddress` — returning
either a new address, `false` (no change), or `ErrorType.REF`. The base class
walks the AST and rebuilds only the changed branches.

"Irreversible" means the transformation destroys information that cannot be
recovered by applying an inverse — e.g. a reference rewritten to `#REF!`. Undo
handles these specially (§11).

### 8.2 Lazy application

`src/LazilyTransformingAstService.ts`:

- A global counter: `version() = versionOffset + transformations.length`.
- `addTransformation(t)` appends and returns the new version. **That is all an
  insert-row costs at edit time**, on top of the physical address-mapping splice.
- Every `FormulaVertex` stores the version it was last brought up to date at.
- On any read of `getFormula()` or `getAddress()`:

```ts
public ensureRecentData(service: LazilyTransformingAstService) {
  if (this.version != service.version()) {
    const [newAst, newAddress, newVersion] =
      service.applyTransformations(this.formula, this.cellAddress, this.version)
    this.formula = newAst
    this.cellAddress = newAddress
    this.version = newVersion
  }
}
```

`applyTransformations` replays only the missing transformations, and for each
one that is irreversible it first records the pre-transformation AST hash into
`UndoRedo.oldData` (§11). The result is re-interned through
`parser.rememberNewAst` so sharing survives.

A vertex nobody ever reads is never transformed.

### 8.3 Compaction

The queue is append-only, so it leaks. `needsCompaction()` is checked on every
recalculation (`compactLazyTransformationsIfNeeded`): past
`maxPendingLazyTransformations` (config, default 50) the engine forces every
formula vertex and every column-index entry up to date, then `compact()`
advances `versionOffset` and empties the array; `UndoRedo.cleanupOrphanedOldData()`
follows. A deliberate latency spike traded for many cheap edits.

### 8.4 Exceptions to laziness

- **Array formulas transform eagerly.** `ArrayFormulaVertex.ensureRecentData` is
  a no-op; `Transformer.performEagerTransformations` walks
  `graph.arrayFormulaNodes()` immediately. The spill rectangle must stay
  physically consistent with the address mapping at all times.
- **Sheet merge transforms eagerly**, then also queues (§9.3).
- **Combined mode** — `beginCombinedMode(sheet)` / `commitCombinedMode()` folds
  a multi-step operation (`moveRows` = add rows + move cells + remove rows) into
  a single `CombinedTransformer`, so it consumes one version rather than three
  and is replayed atomically.

---

## 9. Sheets

`src/DependencyGraph/SheetMapping.ts`.

### 9.1 Identity

- Sheets have stable numeric ids (`lastSheetId`, monotonic).
- The canonical key is `sheetName.toLowerCase()` — names differing only in case
  are the same sheet.
- Two maps: `mappingFromCanonicalNameToId` and `allSheets: Map<id, Sheet>`,
  where `Sheet = { id, displayName, isPlaceholder }`.

### 9.2 Rename is (normally) free

ASTs store **numeric sheet ids**, never names. The `Unparser` resolves
id → display name at serialization time (`Unparser.unparseSheetName`). So
renaming a sheet is:

```ts
mappingFromCanonicalNameToId.delete(oldCanonical)
sheet.displayName = newDisplayName
_storeSheetInMappings(sheet)
```

No formula is touched, no vertex is dirtied, no version is consumed. Formulas
that displayed `Sheet1!A1` now display `Revenue!A1` with zero work. This is the
direct payoff of id-based addressing, and it is worth copying.

### 9.3 The exception: placeholder sheets

A formula may reference a sheet that does not exist yet. Instead of failing,
`SheetReferenceRegistrar.ensureSheetRegistered(name)` creates a **placeholder
sheet** — a real id, `isPlaceholder = true`, with a placeholder address-mapping
strategy. The reference gets a stable numeric id immediately, so the graph
never has to be rewritten when the sheet actually appears.

This creates one collision case. Renaming a real sheet to a name currently held
by a placeholder must **merge two ids into one**:

```ts
// Operations.renameSheet
const { previousDisplayName, mergedWithPlaceholderSheet } =
  this.sheetMapping.renameSheet(sheetId, newName)

if (mergedWithPlaceholderSheet !== undefined) {
  this.dependencyGraph.mergeSheets(sheetId, mergedWithPlaceholderSheet)
  const transformation = new RenameSheetTransformer(sheetId, mergedWithPlaceholderSheet)
  transformation.performEagerTransformations(this.dependencyGraph, this.parser)  // arrays
  version = this.lazilyTransformingAstService.addTransformation(transformation)  // the rest
}
```

`RenameSheetTransformer` rewrites `address.sheet === sheetBeingMerged` to
`sheetIdToKeep` throughout every AST. It is **irreversible** — the placeholder's
id is gone — so undo has to re-create the placeholder with its original id
(`addPlaceholderSheetWithId`) and restore formulas from `oldData`.

Renaming onto a name held by a *non*-placeholder sheet throws
`SheetNameAlreadyTakenError`.

### 9.4 Removal

`removeSheet` clears the sheet's vertices, then applies
`CleanOutOfScopeDependenciesTransformer(sheet)`, which rewrites any reference
that is now invalid to `ErrorType.REF` — `#REF!`. Also irreversible.

### 9.5 Limits

One instance = one workbook. Multiple workbooks are not supported, and
3D references (`Sheet1:Sheet3!A1`) are not implemented — a `CELL_RANGE` whose
two ends name different sheets evaluates to `#REF!`
(`Interpreter.rangeSpansOneSheet`).

---

## 10. Named expressions

`src/NamedExpressions.ts`. The design is worth studying because it reuses the
cell machinery wholesale instead of adding a parallel evaluation path.

### 10.1 A named expression *is* a cell

```ts
public static SHEET_FOR_WORKBOOK_EXPRESSIONS = -1
private nextAddress() {
  return simpleCellAddress(NamedExpressions.SHEET_FOR_WORKBOOK_EXPRESSIONS, 0, this.nextNamedExpressionRow++)
}
```

Every named expression is allocated an address in **pseudo-sheet `-1`**, column
0, next free row. Its formula is stored there as an ordinary vertex in the
ordinary dependency graph. Evaluation is then trivial:

```ts
// Interpreter, AstNodeType.NAMED_EXPRESSION
const ne = this.namedExpressions.nearestNamedExpression(ast.expressionName, state.formulaAddress.sheet)
return ne ? this.dependencyGraph.getCellValue(ne.address) : new CellError(ErrorType.NAME, ...)
```

Dependency tracking, dirty propagation, cycle detection, and caching all come
for free — a name is just another node. `AstNodeType.NAMED_EXPRESSION` stores
the *name*, and resolution happens per evaluation, which is what allows the same
AST to be shared across sheets with different scoped bindings.

### 10.2 Scoping

Two store types:

- `WorkbookStore` — global scope (`scope === undefined`).
- `WorksheetStore` — one per sheet id, local scope.

Lookup is `nearestNamedExpression(name, sheetId)`: worksheet store first,
workbook store as fallback. Both normalize names to lowercase, so names are
case-insensitive while `displayName` preserves the user's casing.

### 10.3 Forward references, again

`workbookNamedExpressionOrPlaceholder(name)` creates an entry with
`added = false` when a formula references a name that has not been defined. It
gets a real address and therefore a real graph node immediately; defining the
name later just flips `added = true` and fills in the expression. Same trick as
placeholder sheets: **allocate identity eagerly, content lazily**, so the graph
never needs restructuring.

`isNameAvailable` and `getAllNamedExpressions` filter on `added`, so
placeholders stay invisible to the API.

### 10.4 Naming rules

`isNameValid` follows OpenDocument:

- must start with a Unicode letter or `_`;
- may contain Unicode letters, digits, `_`, `.`;
- must not match `[A-Za-z]+[0-9]+` (an A1 reference);
- must not match `[rR][0-9]*[cC][0-9]*` (an R1C1 reference).

### 10.5 Limitations

- **No relative references in named expressions.** `doesContainRelativeReferences`
  exists precisely to reject them: since the expression lives at a synthetic
  address in sheet `-1`, a relative offset has no meaningful base.
  `changeNamedExpressionExpression` and friends validate against it.
- Named *ranges* behave differently depending on where in a formula they are
  used (documented in the guide's `named-expressions.md`) — a consequence of the
  cell-value indirection above: the name resolves to the *value* of its vertex,
  and a range-valued vertex is a `SimpleRangeValue`, not a live reference.
- Structural edits do not rewrite named expressions the way they rewrite cell
  formulas beyond the ordinary transformer pass over sheet `-1` vertices.

---

## 11. Undo / redo

`src/UndoRedo.ts`. Because state is mutable and nothing is snapshotted, undo is
a **command log**, not a state stack.

- One `UndoEntry` subclass per operation (`RemoveRowsUndoEntry`,
  `MoveCellsUndoEntry`, `RenameSheetUndoEntry`, `SetCellContentsUndoEntry`, …),
  each capturing the minimum data needed to reverse itself: overwritten
  clipboard cells, removed row contents, the previous display name, the
  transformation `version` in effect.
- `BatchUndoEntry` groups a `batch()` into one undoable step.
- `undoLimit` config bounds the stack (default 20); eviction triggers cleanup.

### 11.1 `oldData` — undoing irreversible transformations

The subtle part. When `applyTransformations` replays a transformation flagged
`isIrreversible()`, it first snapshots the *pre-transformation* AST:

```ts
if (transformation.isIrreversible()) {
  this.undoRedo.storeDataForVersion(v, address, this.parser.computeHashFromAst(ast))
  this.parser.rememberNewAst(ast)
}
```

`oldData: Map<version, [SimpleCellAddress, astHash][]>`. Undo restores a formula
by looking its hash back up in the parser cache — the cache doubles as the undo
heap, which is why entries are never evicted.

Three mechanisms keep `oldData` from growing without bound (documented in the
class JSDoc): eviction cleanup when undo entries fall off the stack, orphan
cleanup after compaction (compaction forces lazy application and can write
entries for already-evicted operations), and a short-circuit when
`undoLimit === 0`.

This is the concrete price of mutability. An immutable kernel gets undo for
free; here it is ~950 lines plus a lifetime-management problem.

---

## 12. Arrays and spilling

- `ArraySizePredictor` computes result dimensions **at parse time**, which is why
  `=SEQUENCE(A1)` is a `#VALUE!` error — the size cannot be resolved before
  evaluation. Listed in `known-limitations.md`.
- `ArrayFormulaVertex` occupies its whole rectangle in the address mapping;
  `ArrayMapping` maps every covered address back to the owning vertex.
- `DependencyGraph.isThereSpaceForArray` is checked on every recompute; failure
  yields `#SPILL!` via `setNoSpace()`.
- `ArrayValue` states: `NotComputedArray` → `CellArray` → `ErroredArray`.
- `useArrayArithmetic` config toggles implicit broadcasting of scalar operators
  over ranges.
- True *dynamic* arrays are listed as not supported; array size is static.

---

## 13. Tables / structured references

**Not supported.** `docs/guide/known-limitations.md` lists
`Structured references ("Tables")` among features the library does not offer,
alongside 3D references, constant arrays, dynamic arrays, asynchronous
functions, and relative named expressions. There is no table registry, no
`TABLE_REFERENCE` AST node, and no lexer token for `Table1[Column]` syntax —
grepping the source for structured-reference machinery returns nothing.

What implementing them on this architecture would require (analysis, not
observed behaviour):

1. **A table registry** analogous to `SheetMapping` — stable numeric table ids,
   canonical names, a rectangle, a header row, and per-column name → offset.
2. **A new AST node** (`TABLE_REFERENCE { tableId, columnId, part }`) storing
   the table by **id**, not name, so table rename is free exactly as sheet
   rename is. Resolution to an `AbsoluteCellRange` would happen where
   `CELL_RANGE` resolves today, in the interpreter and in `collectDependencies`.
3. **Range-vertex integration.** A structured reference resolves to a rectangle
   that grows as rows are appended. That means either creating a fresh
   `RangeVertex` per table size — losing the chaining optimization — or
   teaching `RangeMapping` that a table body range has a moving lower bound.
   The existing infinite-range machinery
   (`correctInfiniteRangesDependency`) is the closest precedent.
4. **A transformer** for table resize/insert/delete-column, participating in the
   version queue like the rest.
5. **Parser-cache hashing** for the new node type, ideally id-relative so two
   formulas referencing the same table column share an AST.

Note that HyperFormula's `OFFSET` handling is a useful precedent for the
alternative, cheaper approach: it is **resolved at parse time** — the parser
inspects the arguments and rewrites the expression into a plain cell reference
or range, which keeps the dependency graph exact at the cost of requiring
statically-known arguments. A table reference could be desugared the same way,
at the cost of needing re-parse on every table resize.

---

## 14. Configuration options that change architecture

Most of `ConfigParams` is locale and formatting. These four change behaviour of
the machinery described above:

| Option | Effect |
| --- | --- |
| `chooseAddressMappingPolicy` | Dense vs sparse cell storage per sheet (§4.3) |
| `maxPendingLazyTransformations` | Compaction threshold; trades edit latency against queue memory (§8.3) |
| `useColumnIndex` | Enables the `VLOOKUP`/`MATCH` value index (§7) |
| `undoLimit` | Stack bound (default 20); `0` disables `oldData` capture entirely (§11.1) |

Also worth knowing: `precisionRounding` (significant digits used to hide float
error), `evaluateNullToZero`, `useArrayArithmetic`, `useStats` (swaps
`Statistics` for `EmptyStatistics`, which is a no-op object rather than a
branch — the instrumentation is always in the hot path).

---

## 15. Sharp edges worth remembering

1. **Reading before recomputing throws.** `ScalarFormulaVertex.getCellValue()`
   raises if `cachedCellValue === undefined`. Internal callers must go through
   the evaluator; the public API always drains first.
2. **Reading an address can do work.** `getAddress()` / `getFormula()` trigger
   `ensureRecentData`, which can replay a long transformation queue and write
   into `UndoRedo.oldData`. Not side-effect free.
3. **Short-circuit uses `!==`.** Formulas returning boxed `ExtendedNumber`s
   generally do not prune their dependents.
4. **Precedent queries are approximate** for large ranges (§4.4).
5. **Cycle detection is structural**, so `IF` reports cycles in untaken
   branches (§5.2).
6. **`OFFSET` is a parse-time rewrite**, so its first argument must be a single
   cell reference and its offsets must be static.
7. **Placeholder ids are load-bearing.** Both sheets and named expressions
   allocate identity for things that do not exist yet. Removing that would mean
   restructuring the graph on definition.
8. **Everything is synchronous.** A large recalculation blocks its thread; the
   engine is designed to be put in a worker rather than to yield.

---

## 16. What transfers to msheet

Ranked by how much of the design they constrain — i.e. how expensive they are to
retrofit.

1. **Store references as offsets from the containing cell, and sheets as
   numeric ids.** This single decision gives free copy-paste, AST sharing, and
   free sheet rename. It is the hardest thing on this list to add later.
2. **Split "record the edit" from "recompute".** Batching, evaluation
   suspension, and change coalescing all fall out of it.
3. **Give ranges their own graph node, and chain them.** Without it, running
   totals and full-column references are quadratic and the engine has a hard
   ceiling.
4. **Use an SCC-aware sort.** Cycles are normal user input; they should produce
   `#CYCLE!` values, not exceptions, and the rest of the sheet must keep
   evaluating.
5. **Allocate identity eagerly for forward references** (undefined sheets,
   undefined names). Cheaper than restructuring the graph on definition, and it
   makes the resolution path uniform.
6. **Version anything you want to update lazily.** A counter plus a replayable
   operation log turns an O(n) bulk rewrite into O(1) now, O(1) per read later —
   at the cost of a compaction story you must design up front.
7. **Decide about immutability before writing the graph.** HyperFormula's
   `UndoRedo` — a command log, plus AST-hash snapshots keyed by transformation
   version, plus three cleanup mechanisms — is the bill for mutation. An
   immutable kernel does not send that bill, but pays in allocation per edit.
   That is the trade msheet is currently making in the opposite direction.

---

## Sources

Read directly from the repository: `src/DependencyGraph/` (`DependencyGraph.ts`,
`Graph.ts`, `TopSort.ts`, `RangeMapping.ts`, `RangeVertex.ts`, `FormulaVertex.ts`,
`SheetMapping.ts`, `SheetReferenceRegistrar.ts`, `AddressMapping/`),
`src/parser/` (`ParserWithCaching.ts`, `Cache.ts`, `CellAddress.ts`, `Ast.ts`,
`Unparser.ts`), `src/Evaluator.ts`, `src/LazilyTransformingAstService.ts`,
`src/dependencyTransformers/`, `src/NamedExpressions.ts`, `src/UndoRedo.ts`,
`src/Operations.ts`, `src/CrudOperations.ts`, `src/BuildEngineFactory.ts`,
`src/ContentChanges.ts`, `src/interpreter/`, plus `DEV_DOCS.md` and
`docs/guide/{dependency-graph,known-limitations,named-expressions}.md`.
