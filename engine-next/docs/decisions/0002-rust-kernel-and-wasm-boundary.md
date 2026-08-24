# Decision 0002: Rust Semantic Kernel and Wasm Boundary

Date: 2026-08-24

Status: accepted

## Context

The successor engine requires published workbook versions to remain observably
unchanged while later commands execute, calculated results to remain paired with
their exact canonical version, and stale prepared work to fail before
publication.

The current TypeScript architecture relies heavily on conventions around mutable
object graphs, callback capabilities, version tags, and defensive copying.
TypeScript read-only annotations are shallow compile-time descriptions and do not
prevent mutation through another alias. Runtime freezing and tests detect some
violations but do not establish exclusive ownership. Recreating private mutable
builders and copy-on-write rules independently across workbook features would
preserve the same broad class of aliasing and partial-mutation failures that
motivated the successor.

The future product remains a JavaScript application. Session, interaction,
renderer, React, browser clipboard, persistence coordination, and app chrome stay
outside the semantic kernel, so choosing Rust also requires an explicit browser
interop boundary.

## Decision

The authoritative `engine-next` semantic kernel is implemented as a Rust Cargo
workspace. Rust ownership and move semantics are part of the correctness model,
not only an implementation preference.

- Published canonical workbooks, calculation snapshots, formula programs, and
  semantic indexes use shared immutable ownership.
- Types reachable from a published semantic graph contain no semantic interior
  mutability. Reference-count bookkeeping is permitted because it cannot change
  workbook meaning.
- Command preparation reads one published base version through shared immutable
  access and produces a new candidate through persistent transformations or an
  exclusively owned draft.
- Draft, prepared-transaction, and published-version capabilities are distinct.
  Sealing and publication consume ownership so preparation code cannot continue
  using the candidate afterward.
- The initial oracle does not expose general mutable transients to feature code.
  A later transient or copy-on-write implementation must be confined to a small
  audited storage abstraction, justified by benchmarks, and recorded separately.
- Safe Rust is required in the initial production crates. Unsafe code requires a
  dedicated decision and a narrowly audited boundary.
- Version identities remain mandatory. Ownership prevents alias mutation;
  version validation separately prevents a transaction prepared from a stale or
  foreign base from publishing.
- Publication remains a centralized operation that validates runtime ownership
  and base version, then installs the matching canonical workbook, calculation
  snapshot, and prepared runtime together.

Browser integration uses a narrow WebAssembly bridge:

- The semantic crates remain platform-neutral and compile from the same source
  for native tests and WebAssembly. Binding-specific types remain in the bridge.
- JavaScript receives opaque engine and version handles rather than Rust object
  graphs or storage references.
- Handles are validated for runtime ownership, generation, release, and stale
  reuse at every boundary operation.
- JavaScript sends semantic commands and receives command results, change sets,
  diagnostics, and purpose-built read models.
- Hot paths use coarse bulk operations. Viewport extraction, range reads, paste
  data, and large change sets do not cross through one call or object per cell.
- Canonical, calculated, and prepared semantic memory is never exposed through a
  JavaScript typed-array view.
- Zero-copy views may be used only for dedicated disposable output buffers whose
  mutation cannot affect workbook answers.
- Strings and repeated metadata use measured batching and interning strategies
  rather than repeated fine-grained conversion.
- The bridge owns validation, transport representation, handle lifecycle, and
  boundary errors. It contains no spreadsheet policy.

The initial headless phases build and test the Rust kernel without app
integration. A representative Wasm bridge prototype and boundary benchmarks are
required before session or renderer cutover.

## Consequences

- Ordinary command and feature code cannot acquire mutable access to published
  semantic data without an explicit interior-mutability or unsafe escape hatch,
  both prohibited by the architecture.
- Retained old versions can share unchanged structure with new versions while
  remaining stable for exact reads and undo.
- Preparation failure drops an unpublished candidate; it does not roll back live
  state.
- The trusted ownership surface contracts to Rust's safe ownership model and any
  explicitly approved persistent or copy-on-write storage primitive.
- Rust does not prove spreadsheet semantics. Tests and centralized validation
  remain necessary for coordinate transforms, formula behavior, change sets,
  calculation/version pairing, and stale-publication policy.
- Rust and Wasm introduce a Cargo toolchain, generated bindings, cross-boundary
  diagnostics, explicit host-handle lifecycle, and separate Rust/Wasm debugging.
- Wasm performance depends on boundary shape. Coarse commands and packed read
  models are expected; mirroring the workbook as a nested JavaScript object graph
  is not supported.
- Copying or encoding strings and rich object graphs has a cost. Representative
  command, paste, structural-edit, change-set, and viewport benchmarks decide the
  final wire representation.
- The JavaScript session and renderer remain independently testable against a
  typed host facade and do not import Rust internals.
- Native Rust tests exercise the semantic kernel directly. Browser integration
  tests additionally exercise the generated Wasm facade and memory boundary.
- Differential suites confirm that native and Wasm builds publish the same
  semantic results for the same commands and calculation epochs.

## Rejected alternatives

### TypeScript kernel with read-only annotations and deep freezing

Rejected because read-only annotations do not prevent mutation through aliases,
deep freezing is incomplete or costly for many collection representations, and
ownership would remain a distributed convention across feature code.

### General mutable Rust object graph with version tags

Rejected because Rust permits interior mutability when explicitly requested.
Placing cells, locks, or equivalent mutable containers inside published graphs
would recreate shared-slot mutation despite using Rust and version IDs.

### Ad hoc mutable draft and copy-on-write implementations per feature

Rejected because each feature would need to reason correctly about aliasing,
sharing, sealing, and failure cleanup. Those policies belong in types and a
small storage substrate, not in spreadsheet behavior.

### Exposing canonical Wasm memory directly to JavaScript

Rejected because JavaScript typed-array views are writable and would bypass Rust
ownership. Any zero-copy host view must target disposable non-semantic output.

### Fine-grained object-oriented Wasm facade

Rejected because per-cell and per-property calls make boundary overhead part of
ordinary rendering and encourage JavaScript to reconstruct or retain engine
internals.

### Native-only Rust addon

Rejected as the product boundary because the application runs in browsers. A
native build may remain useful for tests, benchmarks, or tooling, but browser
integration targets WebAssembly.
