# Decision 0010: Direct-Cell-Reference Dependency Vertical

Date: 2026-08-25

Status: accepted; unresolved-sheet behavior superseded by Decision 0012 and
the supported reference subset extended by Decision 0013

## Context

The reference-free formula vertical proved canonical formula storage,
presentation, arithmetic evaluation, atomic batches, and retained-version
isolation. The next slice must prove that canonical cell references can become
placement-specific reads and deterministic calculated results without making a
dependency graph authoritative or introducing incremental state.

## Decision

The supported formula subset now includes direct cell references alongside the
existing scalar, unary, and arithmetic nodes. Names, functions, ranges, range
operators, and dynamic references remain rejected at the formula command
boundary.

Canonical references retain current-sheet context or an explicit stable
`SheetId`, plus independently absolute or relative row and column axes. Binding
resolves explicit sheet names to stable identities when the formula enters
canonical state. Candidate-time preparation resolves every occurrence for its
formula placement. A stable sheet deleted after binding remains canonical and
prepares as a missing target; unresolved sheets and out-of-domain relative
coordinates also remain explicit prepared target states. Evaluation maps all
three cases to `#REF!`.

After the complete private candidate succeeds, the workbook rebuilds every
prepared formula. It derives sorted, coalesced direct-cell precedents and their
reverse dependents, then builds the formula-only scheduling graph. Strongly
connected components are discovered with iterative Kosaraju traversals; neither
graph walk uses call-stack recursion. Components are scheduled with a
deterministic precedent-first Kahn traversal keyed by cell address. Cyclic
components receive `#CIRCULAR!`; unrelated acyclic components continue to
evaluate.

Formula evaluation reads only already-calculated precedents in the candidate.
An existing but empty cell dereferences to blank. Literals are seeded before
formula scheduling. The complete calculation snapshot and matching prepared
runtime are constructed before the transaction is sealed and publish atomically
with canonical state.

The testkit oracle independently rebuilds prepared placements and direct
dependencies after each successful candidate, uses a deliberately simple eager
schedule, and compares canonical and calculated state. Focused differential
coverage includes chains, diamonds, current and cross-sheet reads, absolute and
relative axes, rename-stable identity, cycles, missing/deleted/invalid targets,
batch ordering, mixed clears and sheet lifecycle commands, dependency queries,
and retained versions.

## Consequences

- A published reference result is reproducible by rebuilding from canonical
  workbook meaning and its calculation epoch.
- Dependency indexes and schedules are derived runtime, rebuilt on every
  successful candidate, and never accepted from callers.
- Rename does not alter explicit reference meaning because canonical formulas
  carry `SheetId`, while deletion produces a calculated reference error without
  rewriting canonical formula IR.
- Full rebuild remains intentionally unoptimized. Incremental invalidation,
  compact graph identities, caches, and parallel scheduling require later
  differential proof.
- Ranges, names, functions, dynamic references, iterative calculation,
  structural row/column edits, parsing, spills, and Wasm remain outside this
  vertical.

## Rejected alternatives

### Recalculate formulas in worksheet storage order

Rejected because results would depend on incidental storage order and chains
could observe stale or unavailable precedents.

### Detect cycles only when recursive evaluation re-enters a formula

Rejected because call-stack depth would become a graph limit and cycle handling
would be coupled to evaluator control flow.

### Patch dependencies for changed cells

Rejected for this oracle slice. Rebuilding all placements and edges after every
candidate establishes the correctness baseline required before incremental
invalidation is considered.
