# Semantic Model

Status: normative architecture detail

Read [`../../NORTH_STAR.md`](../../NORTH_STAR.md) first. This document owns the
engine vocabulary, compatibility contract, canonical/calculated/runtime state
classification, value algebra, identities, addresses, and ranges.

## Ubiquitous Language

Use these terms consistently in `engine-next`:

- `canonical workbook`: authored and durable spreadsheet meaning that cannot be
  reconstructed from other canonical data.
- `calculation snapshot`: immutable observable results calculated for one exact
  canonical workbook version, calculation epoch, and captured spill-claim
  seed; it retains successful spill order as an explicit input to the next
  rebuild.
- `workbook version`: the immutable pair of canonical workbook and calculation
  snapshot exposed as one published semantic state.
- `derived index`: rebuildable data retained only when a current query needs it,
  such as the exact dependency index.
- `ephemeral runtime`: disposable caches, scratch buffers, listeners, and tasks
  that do not change spreadsheet answers.
- `command`: typed spreadsheet intent, such as setting a cell input, renaming a
  sheet, or inserting rows.
- `prepared transaction`: sealed engine-issued final data ready for atomic
  publication; it contains no unresolved spreadsheet policy.
- `change set`: plain data describing the observable difference between adjacent
  published versions.
- `formula source`: authoring- or adapter-owned text interpreted under explicit
  language settings before it reaches the workbook command boundary.
- `parsed formula`: immutable locale-neutral authoring output whose sheet names
  resolve when its formula command executes against the private candidate.
- `formula`: durable, serializable, immutable formula meaning stored in the
  canonical workbook, using stable IDs for explicit targets, contextual modes
  where spreadsheet scope requires them, and explicit reference axes.
- `formula text`: deterministic source derived on demand from stored formula
  meaning and the current names in one exact workbook snapshot; it is not
  canonical state.
- `formula address`: the ordinary `CellAddress` containing a formula; it is the
  anchor for current-sheet and relative reference resolution.
- `calculation epoch`: explicit timestamp, time-zone, randomness, and semantic
  environment shared by one calculation command.
- `oracle`: deliberately simple full-rebuild implementation used to validate
  optimized behavior.
- `owned draft`: unpublished candidate state for which one preparation path has
  exclusive mutation authority.
- `published graph`: canonical workbook, calculation snapshot, and derived
  semantic structures reachable from a published version. It permits structural
  sharing but no semantic interior mutation.
- `version handle`: opaque host-visible capability that identifies one retained
  Rust workbook version without exposing its storage.
- `Wasm bridge`: narrow adapter between JavaScript and the Rust kernel. It owns
  validation, handle translation, bulk transfer, and boundary diagnostics; it
  does not own spreadsheet semantics.

Avoid the ambiguous word `action` for cross-layer APIs. Use `command` for
spreadsheet intent and `effect` for host-side work.

## Semantic Compatibility Contract

### Target

The engine will define a versioned msheet semantic contract. Its initial version
is `msheet-formula-v1`, which uses contemporary Excel behavior as the normative oracle
for the functionality it claims to support. It does not mean “all Excel 365
semantics.” Unsupported behavior and intentional divergence must be explicit,
tested, and diagnosable.

The compatibility contract is frozen by repository tests and evidence. It does
not silently change when an external spreadsheet application changes.

### Workbook semantics

The canonical workbook records concrete semantic settings. These include the
semantic-contract version, date system, locale and date-order settings that
affect spreadsheet meaning, calculation mode, and any enabled iterative-
calculation limits.

The final fields are subject to semantic-contract work, but these principles are
settled:

- every published canonical workbook has a concrete locale;
- canonical date-order semantics never defer to the browser or host;
- `displayLanguage` is never workbook semantics;
- `locale` and `dateOrder` remain canonical only where they affect calculation,
  comparison, conversion, or number/date formatting semantics;
- formula function spelling, separators, and other source grammar settings are
  inputs to authoring/import parsers, not workbook calculation settings;
- literal input is parsed outside the workbook and enters commands as a typed
  value;
- authored formula source, lexical trivia, language, and dialect remain outside
  canonical workbook state in the current kernel;
- import adapters resolve format defaults before constructing a canonical
  workbook;
- semantic settings that affect calculation are versioned and durable;
- settings that affect only source parsing are external to canonical state.

### Deterministic calculation inputs

Volatile functions receive an explicit calculation epoch containing a stable
epoch identity, timestamp, time zone, deterministic random seed, and semantic-
contract version.

Every full rebuild receives exactly three semantic inputs: the canonical
workbook, the calculation epoch, and a captured spill-claim seed. The seed is
the ordered successful claim list from the base calculation snapshot after
candidate commands invalidate incumbents and append formula-write contenders.
It is not ambient scheduling state or canonical authored content. Identifying it
explicitly preserves the North Star invariant that calculation is deterministic
from canonical state plus explicit calculation inputs.

Rules:

- all `NOW` and `TODAY` calls in one epoch observe the same timestamp and time
  zone;
- `RAND`, `RANDBETWEEN`, `RANDARRAY`, and future random functions consume
  explicit deterministic random input;
- under `msheet-formula-v1`, a random value is derived lazily from the epoch
  seed, function domain, containing cell address, formula-local node identity,
  and draw index, so dependency scheduling and unrelated occurrences cannot
  change it;
- the exact `RAND` contract is fixed by
  [slice 0015](../slices.md#slice-0015) and its keyed
  generation refinement in
  [slice 0016](../slices.md#slice-0016);
- production semantic code does not obtain randomness from the host environment;
- production semantic code does not obtain the current time directly;
- tests can reproduce any calculation from its canonical workbook, epoch, and
  captured spill-claim seed;
- construction or import with no retained claim metadata uses the deterministic
  empty seed; successful unseeded array anchors are then attempted in stable
  address order, and the resulting successful order becomes the next captured
  seed;
- a recalculation command may deliberately create a new epoch;
- undo restores the old calculation snapshot and epoch rather than recalculating
  volatile formulas.

## State Model

### 1. Canonical workbook

The canonical workbook contains authored and durable meaning:

- workbook semantics and feature-version metadata;
- stable sheets and sheet order;
- typed literal inputs, formulas, and cell-owned durable metadata;
- row and column metadata;
- names and their scopes;
- tables and stable table-column identities;
- merges;
- conditional-format and validation definitions;
- filters and structural feature ranges;
- protection and print definitions;
- durable object and Pivot definitions when those features are introduced.

It does not contain authoritative formula results, source syntax as semantic
authority, prepared programs, dependency graphs, spill children, successful
spill-claim order, or calculation schedules.

The implemented table foundation stores a stable table identity, a
non-overlapping header-plus-data `CellRange`, a workbook-wide name, and stable
ordered column identities/names. The range currently has exactly one header row
and at least one data row. Each column name and corresponding literal header
cell are maintained as one command-level invariant. Totals rows,
computed-column definitions, filters, and styles are not yet canonical table
state.

Table rows remain positional. Table columns use stable identities because
structured formulas must follow surviving columns across worksheet-column
insertion and must not rebind after deletion. A whole-column insertion creates
new identities in positional order; deletion removes identities without reuse.

### 2. Calculation snapshot

The calculation snapshot contains user-observable results for one exact
canonical version, calculation epoch, and captured spill-claim seed:

- calculated scalar and array values;
- formula errors;
- dynamic-array anchor results and spill footprints;
- ordered successful spill claims, classified as retained calculation input for
  later rebuilds even when current values and footprints do not expose an order
  difference;
- visible generated results such as future Pivot output;
- explicit dirty/unavailable status in manual calculation mode, if supported.

Calculated results are derived, but they are not disposable while their version
is published or retained in history. They must be restored exactly by undo.

### 3. Derived indexes and rebuild scratch

The initial engine retains only indexes needed by a current public query, such
as exact precedents and dependents. Reference bindings, SCC components, and
evaluation schedules are local variables of one full rebuild and are discarded
after the calculation snapshot is complete.

Future indexes may be retained only for a demonstrated query or performance
need. Every retained index has a complete rebuild path and publishes atomically
with the version it describes.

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

### Version contract

A workbook version owns one version identity, one canonical workbook, and its
matching calculation snapshot. A retained version handle also records the
runtime that issued it. The canonical workbook, calculation snapshot, and any
retained derived index publish together.

The engine retains versions through shared immutable ownership. Holding a
version handle keeps that exact version alive; releasing the last owner permits
its storage to be reclaimed. Shared ownership does not grant mutation authority.

`WorkbookVersionId` identifies one immutable version but does not represent the
freshness of the runtime's current publication. A separate monotonic runtime
revision advances for commands, recalculations, undo, and redo, preventing
stale prepared work from becoming current after restoration returns to a
previously published version identity.

## Value and Cell Algebra

The engine uses an explicit spreadsheet value algebra rather than host-language
sentinels. Scalar values distinguish blank, number, text, boolean, and
spreadsheet error. Evaluation additionally distinguishes arrays, references,
and multi-area references.

`ArrayValue` and `ReferenceValue` are intentionally different kinds. An array is
a calculated value with fixed dimensions and elements. A reference is a lazy,
read-only view over one or more workbook areas in one exact candidate or
published version. Every reference carries the runtime identity it may read and
the workbook areas it denotes.

The exact representation is open to measurement, but its semantics are not:

- dereferencing reads only the runtime identity carried by the reference;
- a reference created for one version cannot observe cells from another;
- consumers request scalar coercion, iteration, or explicit materialization;
- range aggregation does not require allocating a rectangular value matrix;
- full-row and full-column references remain sparse views rather than enormous
  materialized arrays;
- a published reference is immutable and cannot expose draft mutation authority.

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

- a missing host value is never interpreted as a spreadsheet value;
- spreadsheet errors are values, not Rust panics or JavaScript exceptions;
- implementation defects are not converted silently into spreadsheet errors;
- `NaN`, positive infinity, and negative infinity are not valid published
  numeric values;
- dates and times are serial numbers governed by the workbook date system;
- percentage and currency are numeric values plus format or semantic metadata;
- host-language truthiness and implicit coercion do not define formula behavior;
- scalar coercion, reference coercion, comparison, broadcasting, implicit
  intersection, and error precedence are centralized semantic services.

### Canonical cell content

Canonical cell content is separate from calculated output. A cell is
canonically empty, a typed literal, or a formula containing durable formula
meaning. Every stored formula declares its semantic-contract and IR versions.

`Formula` is the authoritative durable formula meaning. It contains no
runtime-local program IDs, graph node IDs, cache entries, evaluator objects,
closures, or address-specific bindings. It is validated at command boundaries
and versioned independently enough to support explicit native-format migration.

Canonical formula cells do not retain authored source, tokens, trivia, or
generated text. `CanonicalWorkbook::formula_text` derives complete deterministic
text lazily from the stored `Formula` and that exact snapshot's current sheet,
defined-name, and function display names. Printing never mutates or caches into
the published graph.

Consequently, semantically equivalent authored spellings normalize immediately,
and sheet or defined-name renames require no formula-cell rewrite. A retained
old version prints through its retained old names, while a newer version prints
through its newer names. Lossless lexical preservation, if later required, is a
separate authoring/persistence milestone and must not make source authoritative
over formula IR.

## Identity and Address Model

### Stable identities

Stable opaque IDs are required for semantic entities that survive rename,
reorder, or movement. Distinct opaque identity types exist for sheets, tables,
table columns, defined names, workbook objects, workbook versions, and runtime
instances. Rust's type system prevents accidental interchange of these identity
categories.

Additional feature IDs will be introduced only when identity must survive a
rename or structural change.

Names are presentation and lookup keys. They are not semantic identity.

`DefinedNameId` identifies a particular definition. It does not identify every
formula use of the same spelling: an unqualified name can resolve to a
worksheet-scoped definition on one sheet and a workbook-scoped definition on
another.

Structural commands normally retain existing definition identities. Range copy
is the explicit exception that may allocate new identities: preserving a copied
worksheet-local contextual name can create a destination-local definition, and
the caller-selected rename conflict branch creates a workbook definition. The
command result reports the source-to-copy identity mapping.

An explicit sheet name resolves exactly once when a formula command executes.
A missing sheet becomes a durable broken reference. Calculation does not rebind
broken references when a later sheet reuses that name. Defined-name lookup
distinguishes explicit and contextual intent. Qualified names resolve once to a
stable `DefinedNameId` or durable unresolved intent and never rebind after
same-spelling creation. Unqualified names remain contextual: rebuild resolves
the formula worksheet's scope first and then workbook scope, so later definition
changes may deliberately change their target.

### Cells remain positional

Cells do not receive durable IDs by default. A cell address consists of a stable
sheet identity plus its row and column coordinates.

A cell is a slot in a sheet. Commands define how slot content and references
transform during insertion, deletion, copy, cut, move, sort, and fill.

When deletion removes a once-valid direct-cell formula or defined-name target,
canonical state retains a typed deleted-cell tombstone rather than an ordinary
coordinate or a generic broken marker. The payload-free tombstone is permanently
invalid for calculation and cannot rebind after coordinate reuse. Exact undo
restores the retained prior version rather than interpreting this tombstone as
an inverse operation. Lossless deletion provenance, if later required by an
adapter or diagnostic surface, remains separate from formula meaning.

Adding a stable identity to every cell would create ambiguous copy semantics and
permanent coordinate indirection without removing the need for spreadsheet
reference-transform rules.

### Ranges and coordinate conventions

Internally, ranges are normalized and half-open where practical. A range carries
a stable sheet identity and exclusive row and column bounds.

Public or adapter APIs may use inclusive ranges when required, but conversions
must occur at an owned boundary.

String keys such as `"Sheet1!A1"` or `"sheetId!row,col"` are not semantic
addresses. Compact numeric keys may be introduced internally after measurement,
but encode/decode ownership must remain centralized.
