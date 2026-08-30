# Engine Next North Star

Updated: 2026-08-30

Status: authoritative master specification for the successor headless workbook
engine

Current delivery state: Phases 0, 1, and 2 complete; Phase 3 in progress. See
[`CURRENT_STATE.md`](CURRENT_STATE.md) for the mutable implementation handoff.

## Purpose and Authority

`engine-next` is the successor to the current `@msheet/workbook` engine. This
document owns its cross-cutting architecture, invariants, scope, and document
routing. Detailed semantics live in focused normative documents linked below.

The existing engine remains a production baseline, compatibility evidence,
algorithm source, and record of failure modes. It is not the architectural
foundation of `engine-next`.

Documentation has single ownership:

- this master owns cross-cutting invariants and boundaries;
- each architecture detail owns the subsystem named in its preamble;
- the delivery plan owns phase and cutover acceptance criteria;
- the slice history records concise rationale and delivery chronology but is
  never normative;
- the immutable decision archive preserves deeper historical rationale and
  rejected alternatives but never defines current behavior;
- `CURRENT_STATE.md` reports implementation progress and is descriptive, not
  normative;
- `DEFERRED_ISSUES.md` records accepted unresolved engineering findings.

If two normative documents conflict, treat that as documentation drift. Stop
and reconcile the owning documents explicitly rather than choosing whichever
text is convenient. Historical slice entries never resolve such a conflict.

## Executive Decision

`engine-next` is a deterministic, versioned spreadsheet virtual machine
implemented as a Rust semantic kernel. It publishes immutable workbook versions
through atomic semantic commands. A narrow WebAssembly bridge may later connect
the kernel to JavaScript session and renderer layers.

The initial work is entirely headless:

- no React, DOM, browser APIs, or Zustand;
- no session, renderer, interaction, or app integration;
- no persistence or file-format effects inside publication;
- no XLSX/OOXML dependency in the semantic kernel;
- no production dependency on the current engine packages.

A successful command prepares and publishes a new workbook version. Every
previously retained version continues to expose exactly the canonical data and
calculated results it exposed at publication.

Rust ownership is part of the correctness architecture. Published semantic
graphs expose shared immutable ownership only. Preparation uses exclusive draft
ownership or a narrowly owned copy-on-write primitive. Sealing consumes the
draft; publication consumes the prepared transaction. Published semantic graphs
contain no interior mutability.

The correctness oracle uses persistent immutable transformations, full
dependency rebuilding, and full recalculation from the same explicit
calculation inputs. Optimized storage, transients, and incremental calculation
require measurement, an explicit decision, and differential proof against the
oracle.

## Non-Negotiable Invariants

1. Spreadsheet semantics are explicit and versioned.
2. Published workbook versions are immutable.
3. Every mutation enters through a typed semantic command.
4. Every command derives its result from exactly one before-version.
5. Canonical data and observable calculated results publish atomically.
6. Performance structures are derived, revision-bound, and rebuildable.
7. Explicit formula targets use stable identities; current-sheet and unqualified
   name lookup remain explicitly contextual where spreadsheet semantics require
   it. Presentation spelling is never semantic identity.
8. Structural edits transform all semantic participants from one
   before-coordinate space.
9. Calculation is deterministic from canonical state plus explicit calculation
   inputs.
10. A slow full rebuild remains the oracle for later optimization.
11. Undo and redo restore exact retained versions and calculation snapshots.
12. File formats adapt to the engine model; the engine does not mirror OOXML.
13. Formula source and language settings remain authoring/adapter concerns.
    Durable formula meaning is semantic IR; formula text is derived
    deterministically on demand and is not canonical state.
14. Safe ordinary Rust cannot obtain mutable access to published semantic state
    or retain draft authority after publication.
15. JavaScript integration uses opaque validated handles and coarse read models;
    it never receives mutable access to canonical Rust storage.

## Initial Scope Boundaries

The initial semantic-kernel phases do not include:

- app, session, renderer, interaction, DOM, or browser integration;
- complete parity with the current engine or Excel 365;
- XLSX import/export or native `.msheet` migration implementation;
- tables, PivotTables, charts, images, slicers, or browser workers;
- collaboration, CRDTs, or distributed transactions;
- async formulas or promises in the calculation graph;
- public plugin mutation APIs;
- bytecode or fine-grained worker parallelism;
- a production-optimized incremental dependency graph or Wasm ABI;
- an unmeasured commitment to tile, trie, or other cell storage;
- a universal serialized command log;
- stable identity for every cell.

These may become later verticals, but they must not distort the semantic
foundation.

## Architectural Model

### Published state

One workbook version atomically owns:

- a canonical workbook containing authored and durable meaning;
- a calculation snapshot containing observable results for that exact canonical
  version and calculation epoch, plus successful spill-claim order retained as
  an explicit input to the next rebuild;
- retained derived indexes required by public queries, currently exact
  dependencies.

Ephemeral caches, scratch state, listeners, tasks, parser caches, and future
compiled programs are disposable and never define spreadsheet answers.

See [`docs/architecture/semantic-model.md`](docs/architecture/semantic-model.md)
for the complete state, value, identity, address, and compatibility contracts.

### Formula meaning and calculation

Authoring boundaries parse localized source into a locale-neutral
`ParsedFormula`. Formula commands resolve workbook-dependent explicit targets
once and store only durable versioned formula IR. Deterministic formula text is
printed lazily from one exact workbook snapshot; calculation never reparses
source to recover meaning.

Each rebuild receives the canonical workbook, calculation epoch, and captured
spill-claim seed as explicit calculation inputs. It resolves placement-specific
current-sheet, relative, and contextual name occurrences; derives exact
dependencies; discovers SCCs non-recursively; evaluates deterministically; and
publishes a complete matching snapshot.

See
[`docs/architecture/formula-and-calculation.md`](docs/architecture/formula-and-calculation.md).

### Commands and publication

Commands carry typed spreadsheet intent, not dirty roots, dependency patches,
cache instructions, or mutation callbacks. Ordered batches apply against one
evolving private candidate and perform one calculation, validation, change-set
derivation, and publication.

A prepared transaction is an engine-issued, runtime-local, sealed capability.
Publication verifies runtime and base version, then performs an atomic
installation without parsing, recalculation, semantic ID allocation, structural
policy, or persistence I/O.

See
[`docs/architecture/commands-and-history.md`](docs/architecture/commands-and-history.md).

### Host and format boundaries

Active selection, editing, clipboard, undo/redo timeline ownership, DOM focus,
persistence status, and app localization remain outside the kernel. Persistence
serializes an exact immutable version as a separate host effect. XLSX remains a
lossy adapter rather than a source of engine structure.

See
[`docs/architecture/boundaries-and-storage.md`](docs/architecture/boundaries-and-storage.md).

### Oracle and compatibility

The testkit owns a deliberately simple independent eager implementation.
Optimizations and migrated features must match the oracle on generated command
sequences and focused semantic fixtures. Excel and LibreOffice evidence validates
only behavior the versioned msheet contract explicitly claims.

When Excel behavior is uncertain, use the repeatable real-Excel compatibility
probe procedure—including the macOS AppleScript native cut/paste and range-copy
paths—rather than inferring behavior from file formats or the current engine.

See
[`docs/architecture/testing-and-oracle.md`](docs/architecture/testing-and-oracle.md).

## Crate Ownership

The initial workspace contains four crates:

- `msheet-next-semantics`: values, errors, identities, addresses, ranges,
  references, settings, and calculation epochs;
- `msheet-next-formula`: parsed/stored formula IR, deterministic printing,
  resolution, evaluation, coercion, function definitions, and migrated function
  families;
- `msheet-next-workbook`: canonical state, versions, commands, transactions,
  storage, structural features, calculation snapshots, and the headless facade;
- `msheet-next-testkit`: slow oracle, generators, fixtures, and differential
  support. Production crates never depend on it.

Dependencies flow `semantics <- formula <- workbook`; testkit may depend on the
public production APIs. A future Wasm bridge depends on workbook and is never a
semantic dependency. New crates require a demonstrated ownership, compilation,
or distribution boundary.

## Isolation and Safety Summary

- Production crates use safe Rust and forbid semantic interior mutability.
- No semantic crate reads ambient time, randomness, locale, filesystem, network,
  or process environment.
- Untrusted serialized or host inputs are validated at their owning boundary.
- Spreadsheet errors are explicit values; defects are not silently converted to
  spreadsheet errors.
- Published references are read-only and bound to one exact runtime/version
  identity.
- JavaScript receives opaque handles and disposable output buffers only, never
  canonical or calculated memory.
- Browser and persistence effects remain host-side.
- Current production packages and `engine-next` remain isolated until an
  explicit cutover phase.

Detailed enforcement rules live in
[`docs/architecture/boundaries-and-storage.md`](docs/architecture/boundaries-and-storage.md).

## Delivery and Current State

- [`CURRENT_STATE.md`](CURRENT_STATE.md): what is implemented, current gaps,
  verification, and recommended next work.
- [`docs/phases/delivery-plan.md`](docs/phases/delivery-plan.md): Phase 0–5
  deliverables, exit criteria, open decisions, and cutover gates.
- [`DEFERRED_ISSUES.md`](DEFERRED_ISSUES.md): accepted unresolved engineering
  findings.

Phase completion is determined only by the delivery plan's exit criteria, not by
the presence of a superficially usable feature subset.

## Progressive Disclosure Map

Always read this master and `CURRENT_STATE.md`. Then load only the documents
needed for the task:

| Task concern | Required detail |
| --- | --- |
| Values, settings, state classification, identities, cells, ranges | [`semantic-model.md`](docs/architecture/semantic-model.md) |
| Formula IR, printing, names, functions, references, arrays, calculation | [`formula-and-calculation.md`](docs/architecture/formula-and-calculation.md) |
| Commands, batches, structural edits, undo/redo restoration | [`commands-and-history.md`](docs/architecture/commands-and-history.md) |
| Storage, crates, persistence, formats, isolation, Rust/Wasm boundary | [`boundaries-and-storage.md`](docs/architecture/boundaries-and-storage.md) |
| Tests, oracle, generators, compatibility evidence | [`testing-and-oracle.md`](docs/architecture/testing-and-oracle.md) |
| Phase scope, exit review, cutover, open questions | [`delivery-plan.md`](docs/phases/delivery-plan.md) |
| Historical rationale and completed slice chronology | [`slices.md`](docs/slices.md) |
| Deep historical rationale or rejected alternatives | [`archived decisions`](docs/decisions/README.md) |

Related evidence from the current engine should be loaded only when the task
needs it:

- [`../docs/immutable-workbook-command-transaction-refactor.md`](../docs/immutable-workbook-command-transaction-refactor.md)
- [`../docs/workbook-architecture-risk-assessment.md`](../docs/workbook-architecture-risk-assessment.md)
- [`../docs/structural-edit-hardening-handoff.md`](../docs/structural-edit-hardening-handoff.md)
- [`../docs/hyperformula-engine-architecture.md`](../docs/hyperformula-engine-architecture.md)
- [`../docs/xlsx-compatibility.md`](../docs/xlsx-compatibility.md)
- [`../docs/formula-function-conformity-audit/`](../docs/formula-function-conformity-audit/)

## Living-Specification Process

For a settled architectural or semantic change:

1. state the problem and evidence;
2. list meaningful alternatives;
3. update the one normative document that owns the final contract;
4. append one concise outcome to the slice history, including material evidence
   and any prior behavior it changed;
5. update this master only when a cross-cutting invariant or route changed;
6. update `CURRENT_STATE.md` when implementation progress changed;
7. add or update enforceable architecture, semantic, or differential tests.

Do not duplicate the final contract in the historical log or this master.
Historical entries are append-only evidence: correct an earlier choice by
updating the normative owner and appending a new slice, never by making readers
resolve competing historical descriptions. Do not let current status leak into
normative detail documents.

Most slices do not need a new long-form decision record. Add one only when the
evidence, alternatives, or compatibility matrix cannot remain useful in the
concise slice entry. Once added, it is immutable, non-normative, and indexed in
the decision archive.

## Session Restart Contract

At the start of future AI coding work:

1. read this file completely;
2. read `CURRENT_STATE.md` completely;
3. use the progressive disclosure map to select relevant detail documents;
4. read the active phase criteria before proposing or implementing a slice;
5. consult the applicable slice-history entries only when historical rationale
   or compatibility evidence is needed;
6. consult an archived decision only when the slice entry lacks needed depth;
7. inspect `DEFERRED_ISSUES.md` when touching a referenced area;
8. run the checks required by `AGENTS.md` before handoff.

Do not load the complete slice history or every detail document by default. Do
not infer authority from document length or recency; follow the ownership map
above.
