# Delivery Plan

Status: normative delivery and acceptance plan

Read [`../../NORTH_STAR.md`](../../NORTH_STAR.md) and
[`../../CURRENT_STATE.md`](../../CURRENT_STATE.md) first. This document owns
phase deliverables, exit criteria, cutover gates, and unresolved decisions.

## Delivery Phases

### Phase 0: Semantic constitution and scaffolding

Deliverables:

- initial `engine-next` Cargo workspace and four-crate boundary;
- compiler-enforced ownership contract for drafts, published versions, and
  prepared transactions;
- explicit prohibition of interior mutability in published semantic graphs;
- conceptual Wasm handle, validation, batching, and memory-exposure contract;
- semantic target and compatibility policy;
- value, error, identity, range, and reference algebra;
- contextual current-sheet and scoped-name reference algebra;
- parsed-formula and stored-formula boundaries;
- formula value ownership versus cell-owned address and placement context;
- semantic-only canonical formulas and deterministic on-demand printing;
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
- crate dependency and isolation checks exist;
- safe Rust and published-graph ownership rules are mechanically enforced;
- no production dependency on the current engine exists.

### Phase 1: Reference kernel vertical

Deliverables:

- canonical workbook and immutable version types;
- add/rename/delete sheet commands;
- set typed-literal, semantic formula-input, and clear-cell commands;
- define/rename/delete direct-cell names with workbook and worksheet scope;
- a deliberately small stored formula subset and optional authoring parser
  facade for its source syntax;
- deterministic formula text derived from stored meaning and one exact workbook
  snapshot;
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
- calculated snapshots always match their canonical version, epoch, and
  captured spill-claim seed;
- stable-ID rename behavior works without semantic name rebinding;
- unqualified current-sheet and scoped-name behavior passes placement tests;
- formula text is not stored canonical state and printing does not mutate a
  published version;
- equivalent filled formulas retain equal stored meaning while keeping
  address, placement-specific dependencies, and results independent;
- volatile calculation is reproducible from the recorded epoch;
- retaining a shared handle to any previous version prevents all later commands
  from changing its observable state;
- stale prepared transactions fail before publication;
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

- every participant transforms its own old value with the command's one fixed
  coordinate transform;
- commit performs no feature semantics;
- edit plus undo restores the exact original version;
- reference behavior passes generated and compatibility fixtures.

### Phase 3: Formula surface migration

Deliverables:

- stable function metadata and centralized coercion;
- migration of current function families in evidence-driven batches;
- finite single-area range arguments and the first sparse aggregate vertical;
- reference-returning and dynamic-reference functions;
- a bounded table-reference foundation that proves stable structured targets
  and structural-owner extension without selecting the complete table feature;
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
- native Rust and Wasm-boundary performance baselines for single commands,
  rectangular batches, structural edits, change sets, and viewport extraction;
- a prototype opaque-handle and bulk-read bridge that exposes no canonical
  memory;
- continuous differential validation against the oracle.

Exit criteria:

- optimized behavior equals full rebuild with the same explicit calculation
  inputs on generated suites;
- one-cell edits are not O(total populated cells);
- large range dependencies avoid pathological edge expansion;
- the Wasm boundary does not require per-cell calls or whole-workbook object
  materialization for ordinary rendering;
- performance budgets are met without weakening semantic invariants.

### Phase 5: Feature expansion and cutover preparation

Possible scopes include tables, validation, conditional formatting, filters,
objects, Pivots, native format v2, XLSX bridge adaptation, and a production Wasm
facade for session and renderer integration.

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
- session integration occurs through opaque handles, semantic commands, change
  sets, and coarse read models rather than importing internals;
- JavaScript cannot observe or mutate canonical Rust memory, and disposable
  output buffers cannot affect workbook answers;
- renderer integration avoids per-cell Wasm calls and passes representative
  browser performance budgets;
- the current mutation architecture can be removed rather than maintained as a
  permanent second production path.

## Open Questions

These questions are intentionally unresolved. Before an answer becomes an
implementation dependency, it must be settled in the owning normative document,
recorded in the slice history, and covered by enforceable tests where possible:

1. Exact canonical representation for literal authored text versus normalized
   typed values.
2. Whether manual calculation mode belongs in `msheet-formula-v1` or a later
   semantics version.
3. Exact time-zone contract for date/time volatile functions and parsing.
4. ID generation strategy and whether imported durable IDs must be UUIDs,
   deterministic IDs, or validated opaque strings.
5. Whether and where a future lossless authored-formula source companion should
   be retained, including its persistence, identity-rename, copy/fill, and
   structural-rewrite contracts.
6. Initial dependency semantics for conditionally evaluated branches and the
   circular-reference contract beyond explicit cycle errors.
7. Canonical representation of row/column metadata and formatting ranges.
8. First benchmark candidates for persistent cell storage.
9. Native `.msheet` v2 treatment of calculated snapshots and cache validity.
10. Minimum feature surface required before session/app integration begins.
11. Opaque preservation policy for unsupported imported formulas and the status
    of their imported cached results.
12. Concrete persistent collection and copy-on-write primitives for sparse and
    dense workbook storage.
13. Exact Wasm command and read-model encoding, including string interning and
    large-range transfer policy.
14. Version-handle retention, explicit release, generation reuse, and bounded
    host-history policy.
15. Whether disposable renderer output uses copied buffers or short-lived views
    over dedicated non-semantic Wasm memory.
16. Whether the production Wasm kernel initially runs on the browser main thread
    or behind a worker-oriented asynchronous host facade.

An unresolved item may be prototyped, but a prototype does not silently settle
the contract.
