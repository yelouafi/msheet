# Boundaries, Storage, and Integration

Status: normative architecture detail

Read [`../../NORTH_STAR.md`](../../NORTH_STAR.md) first. This document owns
persistence and file-format boundaries, storage policy, crate layout, isolation,
Rust ownership enforcement, and the future Wasm boundary.

## Persistence and File Formats

Persistence is a host effect outside the engine transaction publisher. The
engine returns an immutable version handle and its change set. A host persistence
coordinator materializes and serializes that exact version and separately tracks
saving, saved, dirty, and failed status.

The headless kernel does not pretend that in-memory publication and external I/O
form one atomic primitive.

The future native `.msheet` format will require a new versioned schema and
migration from the current combined `CellData` representation. Its durable
document will serialize versioned stored formula IR rather than requiring
formula source to reconstruct workbook meaning. The current canonical contract
does not retain understood formula source or generated formula text. A future
lossless-source milestone may extend the native schema explicitly without
making source authoritative. The format may carry an explicitly labeled
calculation snapshot/cache for fast reopening and exact visible preservation.
Exact semantic reopening also requires successful spill-
claim order, or equivalent calculation-chain metadata, because that order is an
explicit input to future spill arbitration even when current outputs are equal.
A format that omits it must initialize with the deterministic empty seed and
stable address-order fallback and cannot claim exact precedence preservation.
Source text and cached results never become authoritative over canonical inputs;
the spill-claim seed is retained calculation input rather than a cached result.

XLSX remains a lossy adapter. On import it parses SpreadsheetML formula text to
parsed formulas and submits semantic workbook commands; on export it prints
stored formulas using adapter-owned language and format rules. It also maps
cached results and feature records to the engine's canonical/calculated model.
OOXML structures do not determine engine internals.

Preserving an unsupported imported formula as opaque source is a distinct
interoperability policy. An opaque formula, if introduced, is explicitly
uncalculable or cache-backed under documented rules and is never mislabeled as a
validated `Formula`.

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

Authoring-parser caches, derived formula-text caches, any later compiled-formula
caches, range aggregate caches, criterion caches, lookup
indexes, and calculation-value caches are separate mechanisms.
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

## Repository and Crate Layout

The successor lives under one top-level Cargo workspace boundary. It contains
the North Star, routed architecture, and concise slice history plus initial `semantics`, `formula`,
`workbook`, and test-only `testkit` crates under `engine-next/crates/`. A
`wasm-bridge` crate is introduced only when the reference kernel is ready for
host-boundary prototyping; it is not part of the semantic dependency graph.

Initial crate names are `msheet-next-semantics`, `msheet-next-formula`,
`msheet-next-workbook`, and private test-only `msheet-next-testkit`.

The semantics crate has no dependency on the other engine crates. Formula
depends on semantics. Workbook depends on semantics and formula. Testkit may
drive their public APIs and explicitly exported diagnostic or oracle hooks, but
production crates never depend on testkit. The future Wasm bridge depends on the
workbook facade; no semantic crate depends on the bridge.

The semantic crates remain platform-neutral and compile from the same source for
native tests and WebAssembly. Wasm binding types, JavaScript values, linear-
memory transport layouts, and generated host bindings stay inside the bridge.

The workbook crate exposes one explicit composition root that constructs the
semantic settings, function registry, formula binder/program services, workbook
stores, calculator, command preparer, validator, and publisher in a visible
dependency order. Source parsers and printers compose outside this kernel root.
Subsystems receive narrow dependencies through constructors or factories; there
is no ambient service locator or caller-assembled bag of semantic callbacks.

The Cargo workspace owns one lockfile and one explicit toolchain policy. The root
npm workspace integrates only the generated Wasm package and TypeScript facade
when host integration begins; Rust crates never become npm packages merely to
mirror JavaScript project structure.

### Why only four initial crates

Crate boundaries should enforce ownership, not mirror every directory.

- `semantics` owns values, errors, identities, ranges, references, settings, and
  calculation epochs.
- `formula` owns formula syntax, parsing/printing APIs, parsed and stored formula
  types, entry resolution, evaluation, coercion,
  function definitions, and the initially migrated function set.
- `workbook` owns canonical state, storage, versions, commands, transactions,
  structural features, calculation snapshots, and the public headless facade.
- `testkit` owns the slow oracle, generators, differential harnesses, and shared
  test fixtures.

Formula function families remain modules inside `formula` initially. Separate
crates are introduced only when the new value/function contract is stable and
independent compilation or distribution provides demonstrated value.

## Isolation Rules

Until an explicit cutover phase:

1. `engine-next` production crates do not link current `@msheet/*` packages or
   depend on generated artifacts from them.
2. Current production packages do not import the Rust kernel or generated Wasm
   bridge until an explicit integration phase.
3. Existing fixtures may be copied or consumed only from test tooling.
4. Ported code records provenance in the commit or slice history and is
   adapted to new contracts rather than mechanically preserved.
5. No current `WorkbookDocument`, `CellData`, `WorkbookKernelContext`,
   `DocumentMutationOptions`, or recalc-plan type crosses into the new model.
6. No React, DOM, browser, Zustand, session, renderer, or app dependency exists
   in the semantic kernel crates. Browser-specific binding code is isolated to
   the future Wasm bridge.
7. Production semantics do not read ambient time, randomness, locale, file
   system, network, or process environment.
8. Host effects enter through explicit validated inputs or commands.
9. Serialized commands, import data, Wasm inputs, and future plugin boundaries
   receive runtime validation; neither Rust nor TypeScript static types validate
   untrusted boundary bytes by themselves.
10. New shortcuts that violate these rules require an explicit amendment to this
    document, not a temporary exception hidden in code.

## Rust Ownership and Boundary Safety

The Rust kernel uses ownership and type boundaries as enforceable architecture:

- published canonical workbooks, calculation snapshots, prepared programs, and
  semantic indexes expose shared immutable ownership only;
- types reachable from a published graph contain no semantic interior
  mutability through cells, locks, atomics, or equivalent escape hatches;
- reference counting may change ownership counts but cannot change spreadsheet
  meaning;
- owned drafts and published versions are distinct private types, and sealing or
  publication consumes the draft;
- feature code cannot obtain mutable access from a published version or decide
  locally whether a shared node is safe to mutate;
- copy-on-write, if used, belongs to a small storage abstraction that checks
  uniqueness before mutation and clones shared nodes automatically;
- safe Rust is mandatory in the initial production crates; introducing unsafe
  code requires a dedicated decision, a narrowly audited module, and tests that
  establish why a safe implementation is insufficient;
- exhaustive variants represent semantic states, and ordinary spreadsheet
  errors use explicit values rather than panics;
- panics indicate defects and may not cross the public kernel or Wasm boundary
  as plausible spreadsheet results;
- dependency and isolation checks are enforced by the Cargo workspace rather
  than reviewer convention.

The JavaScript/Wasm boundary follows additional rules:

- JavaScript receives opaque engine and version handles, never Rust references
  or views into canonical storage;
- handles include runtime and generation validation so stale, foreign, released,
  or forged handles fail explicitly;
- commands and small read models cross as validated semantic payloads;
- viewport reads, large change sets, paste data, and similar hot paths cross in
  coarse batches with compact values, indexes, flags, and interned strings;
- no renderer hot path performs one Wasm call per cell or property;
- zero-copy memory views may expose only disposable output or scratch buffers,
  never canonical, calculated, or prepared semantic storage;
- the bridge owns conversion and transport errors but no spreadsheet policy;
- native and Wasm builds execute the same semantic kernel and are differentially
  checked on representative command sequences;
- boundary performance and retained-handle memory are benchmarked before app
  integration.
