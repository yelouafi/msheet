# Engine Next Current State

Updated: 2026-09-02

Status: Phases 0, 1, and 2 complete; Phase 3 in progress

This is the short mutable handoff for the successor engine. Read
[`NORTH_STAR.md`](NORTH_STAR.md) first for cross-cutting invariants, then use its
document map to load only the details relevant to the task.

## Implemented

- isolated four-crate Rust workspace with safe-Rust, dependency, native, and
  Wasm checks;
- core semantic value, identity, address, reference, settings, and epoch
  algebra;
- immutable canonical/calculated workbook versions with sealed prepare/publish
  ownership;
- typed sheet lifecycle, sparse typed-literal, formula, clear-cell, recalculation,
  and ordered batch commands;
- canonical occurrence-preserving formula IR with deterministic on-demand text;
- scalar arithmetic and direct-cell references with relative/absolute axes,
  exposed through one active reference-kernel validation/resolution/evaluation
  path;
- explicit sheet-name resolution to stable identity or durable broken targets;
- direct-cell defined names with stable explicit binding and live contextual
  worksheet-first lookup;
- zero-argument `RAND` with versioned lazy occurrence-keyed generation, no
  global discovery or allocation pass, epoch-seed reproducibility,
  deterministic text, and exact retained restoration;
- centralized stable function metadata covering arity, eager argument
  evaluation, scalar shape/coercion, return category, volatility, and declared
  workbook reads;
- the first Phase 3 scalar math family: `ABS`, `SIGN`, `SQRT`, and strict
  two-argument `ROUND`, including nested reference dependencies, deterministic
  printing, conformity fixtures, and independent eager-oracle coverage;
- scalar `INT`, optional-digits `TRUNC`, `MOD`, and `POWER`, including explicit
  optional-argument metadata, Excel-witnessed zero-to-negative-power
  `#DIV/0!`, domain/error fixtures, deterministic printing,
  and independent eager-oracle coverage;
- scalar `PI`, `EXP`, `LN`, `LOG10`, and optional-base `LOG`, including
  absent-base defaulting, distinct explicitly omitted-base behavior, domain
  errors, overflow handling, deterministic printing, and independent
  eager-oracle coverage;
- finite single-sheet bounded range references stored as endpoint geometry,
  rebuild-local normalized descriptors, sparse aggregate evaluation,
  range-aware cycle scheduling and diagnostics, and explicit structural
  transformation or typed split rejection;
- origin-sensitive `COUNT`, `COUNTA`, `MIN`, `MAX`, and `AVERAGE` evaluation
  through the same streaming reference reader as `SUM`, with documented arity,
  error/coercion contracts, deterministic printing, focused production tests,
  and an independently eager range oracle;
- bounded reference-form `INDEX` over one direct cell/range source, preserving
  cell/range handles until consumption, supporting cell, whole-row, whole-column,
  and whole-source selection, and retaining only exact selected dependencies;
- controlled traced-read dependency stabilization for dynamic `INDEX`
  selectors, including exact dependency replacement and false-cycle avoidance
  when the formula is inside an unselected part of its source range;
- bounded exact-mode `MATCH` over a direct cell or one-dimensional range,
  including case-insensitive `*` and `?` text wildcards with `~` escaping,
  while retaining the complete lookup vector as a semantic dependency;
- composed `INDEX`/`MATCH` contracts that retain the lookup value and full
  lookup range while dynamically replacing only the selected `INDEX` value
  dependency, plus an independent positional oracle;
- a minimal canonical table spine with stable table/column identities,
  create/rename/row-resize/delete commands, deterministic change reporting,
  explicit non-overlapping header-plus-data footprints, and synchronized
  literal header cells;
- bound `Table[Column]` and `[@Column]` references that survive rename, resolve
  through the existing cell/range reader and dependency index, follow row-only
  resize, and freeze to their final ordinary ranges/cells when table metadata
  is deleted;
- ordinary range copy/move to or from bounded table data cells, preserving all
  table metadata while retaining typed header and boundary-crossing rejection;
- full dependency rebuilding, exact direct-cell and range-descriptor dependency
  queries, deterministic topological evaluation, and non-recursive SCC cycle
  handling;
- matching sparse scalar and array-capable calculation snapshots, deterministic
  atomic spill footprints, incumbent spill claims, and coarse per-worksheet
  copy-on-write ownership for retained-version isolation;
- ordinary owned immutable formula values with placement-specific rebuild
  bindings;
- deterministic change coalescing and retained-version immutability;
- independent eager oracle coverage for implemented command and reference
  verticals;
- normalized whole-row insertion with direct draft transformation of sparse
  cells, direct-cell formulas and names, retained spill claims, ordered batches,
  and independent seeded oracle coverage;
- normalized whole-row deletion with permanent deleted-cell formula and
  defined-name markers, direct draft transformation, retained spill-claim
  policies, ordered batches, exact restoration, and independent seeded oracle
  coverage;
- normalized whole-column insertion with direct draft transformation of sparse
  cells, direct-cell formulas and names, retained spill claims, ordered batches,
  exact restoration, and independent seeded oracle coverage;
- normalized whole-column deletion with permanent deleted-cell formula and
  defined-name markers, direct draft transformation, retained spill-claim
  policies, ordered batches, exact restoration, and independent seeded oracle
  coverage;
- normalized bounded downward cell insertion with lane-aware sparse-cell,
  formula, direct-name, and retained spill-claim projection, ordered batches,
  exact restoration, and independent seeded oracle coverage;
- normalized bounded rightward cell insertion with the corresponding row-lane
  sparse-cell, formula, direct-name, and retained spill-claim projection,
  ordered batches, exact restoration, and independent seeded oracle coverage;
- normalized bounded upward cell deletion with permanent deleted-cell formula
  and defined-name markers, column-lane sparse-cell projection, anchor-owned
  spill removal, partial-footprint rejection, ordered batches, exact
  restoration, and independent seeded oracle coverage;
- normalized bounded leftward cell deletion with the corresponding row-lane
  sparse-cell, formula, direct-name, and retained spill-claim projection,
  permanent deleted-cell targets, ordered batches, exact restoration, and
  independent seeded oracle coverage;
- normalized same- and cross-sheet rectangular range move with before-state
  overlap, full canonical destination overwrite, source-following and
  destination-invalidating formula/name targets, contextual-name freezing,
  Excel-compatible anchor-owned spill handling, ordered batches, exact
  restoration, and independent seeded oracle coverage;
- normalized same- and cross-sheet rectangular range copy with source-retaining
  before-state overlap, full canonical destination overwrite, placement-rebased
  copied formulas, fixed external targets, Excel-compatible spill handling,
  automatic local-name cloning, explicit use-destination or rename-copied
  conflict branches, ordered batches, exact restoration, and independent seeded
  oracle coverage;
- semantic-only canonical formula cells and commands, with deterministic text
  derived lazily from each exact workbook snapshot.

## Phase 3 Status

In progress:

- function dispatch now derives support, canonical names, accepted arity, and
  execution constraints from one metadata registry;
- scalar numeric coercion is shared by arithmetic and migrated functions;
- `ABS`, `SIGN`, and `SQRT` implement the documented scalar numeric behavior;
- `ROUND` requires both documented arguments, truncates `num_digits` toward
  zero, and rounds halfway values away from zero;
- `INT` rounds toward negative infinity; `TRUNC` truncates toward zero with an
  optional zero-defaulted digit count; `MOD` follows the divisor-sign identity
  and zero-divisor error; `POWER` maps non-real and non-finite results to
  `#NUM!`, except zero to a negative exponent, which returns `#DIV/0!`;
- `PI`, `EXP`, `LN`, `LOG10`, and `LOG` cover the pure-scalar exponential and
  logarithm family; an absent `LOG` base defaults to ten, an explicitly omitted
  base returns `#NUM!`, and base one returns `#DIV/0!`;
- formula references nested in function arguments participate in dependency
  rebuilding and evaluation;
- bounded range arguments remain descriptors in canonical and dependency state;
  `SUM` accepts zero to 255 arguments, returns zero for no arguments, and
  streams populated cells without allocating a rectangular value matrix;
- `COUNT`, `COUNTA`, `MIN`, `MAX`, and `AVERAGE` accept one to 255 arguments and
  preserve direct-versus-referenced value origin while streaming the same
  bounded ranges; numeric-text translation remains an explicit locale-neutral
  divergence;
- `INDEX` is the first reference-returning vertical: it accepts a direct
  bounded source plus row and optional column selectors, returns opaque
  references to consumers, and traces only the selected cell/range into the
  rebuilt dependency index;
- `MATCH` implements the first bounded lookup selector: explicit exact mode
  scans a direct one-dimensional source, supports case-insensitive text
  wildcards, returns the first same-type nonblank position, and retains the
  full lookup range descriptor even after an early match;
- `INDEX` composed with `MATCH` keeps lookup dependencies structural while the
  selected value dependency stabilizes dynamically;
- tables prove the next reference class without adding a parallel evaluator:
  full data columns become bounded range descriptors and current-row selectors
  become exact cell dependencies;
- table headers are one command-level invariant: creation and metadata rename
  write literal header cells; direct literal edits update column metadata with
  Excel-compatible blank, duplicate, and scalar-text normalization; formula
  entry into a header is rejected atomically;
- table deletion leaves grid cells in place and rewrites bound full-column and
  current-row references to explicit final worksheet ranges/cells while retained
  versions preserve their original structured formulas;
- structural edits derive a detached before-state table plan: complete-owner
  translations remain supported, whole-row edits inside a data body expand or
  shrink its positional rows, and whole-column edits allocate or remove stable
  column identities with synchronized generated headers;
- data-body range copy/move uses ordinary cell and formula transfer semantics
  without changing table metadata; transfers touching a header or crossing a
  table boundary remain typed unsupported-table cases;
- edits crossing a header or complete table boundary, deletion of every data
  row or table column, and partial cell shifts inside a footprint remain typed
  unsupported-table cases;
- the independent eager oracle transforms bounded ranges across every structural
  command, with seeded mixed sequences comparing canonical content, calculation,
  and exact expanded dependency meaning;
- formula-heavy structural preparation and mixed scalar-function recalculation
  have reproducible release benchmarks.

A provisional 44-case Microsoft Excel 16.111.3 recalculation witness covers the
implemented scalar and `SUM` surface. It drove the three compatibility
corrections above. Numeric-text coercion remains intentionally narrower and the
witness remains provisional because Excel repaired the generated input before
calculation.

A focused 2026-08-31 Excel UI witness additionally rejected the combined
zero-argument forms for the five new aggregates while the one-argument control
opened cleanly. The committed arity evidence complements the Microsoft Support
syntax and is not used as a result oracle.

A focused 25-case Microsoft Excel 16.111.3 witness now covers exact `MATCH`
comparison and mode boundaries. It corrected blank handling—blank positions
count but never match—and established that fractional modes select approximate
behavior rather than truncating into exact mode. Strict types, skipped candidate
errors, propagated lookup errors, first-match selection, and case-insensitive
text aligned. The four wildcard and escape cases are now implemented;
two-dimensional sources and approximate/default modes remain deferred. Text
`"0"` mode coercion remains an intentional locale-neutral no-text-coercion
divergence.

A focused 25-case Microsoft Excel 16.111.3 table witness covers structured
reference boundaries, table/column rename, row-only resize, empty tables,
uniform translation, internal worksheet-row/column edits, partial cell shifts,
conversion to a range, and intersecting copy/move. The implemented stable-ID
rename/resize model and partial-cell rejection align. A focused Microsoft Excel
16.112.2 edge witness additionally covers blank, duplicate, and numeric header
normalization plus full-column and current-row conversion. Those header and
conversion contracts are now implemented and independently modeled. The four
recorded whole-row/whole-column internal edit cases are also implemented through
the table structural planner. The four recorded data-cell copy/move cases now
use ordinary value/formula transfer while leaving table metadata unchanged.

The first recorded baseline uses 10,000 formulas split evenly between the
edited worksheet and an unrelated worksheet. On the 2026-08-30 development
host, batch preparation took 67 ms and whole-row insertion preparation took 18
ms in the first run; a repeat measured 62 ms and 19 ms respectively. These are
observations, not performance budgets; Phase 4 still owns store selection and
optimization.

The focused evaluator baseline stores 10,000 formulas across sixteen scalar
function shapes, performs one warm-up rebuild, then measures five recalculation
preparations. On the same development host, the first final release run measured
12,280/12,831/13,144 microseconds minimum/median/maximum; an immediate repeat
measured 12,680/12,823/12,899 microseconds. Formula construction and the initial
47 ms and 63 ms batch preparations are outside the recalculation samples. These
remain observations rather than performance budgets.

The sparse-range baseline stores 10,000 values across a one-million-row range
and 1,000 `SUM` formulas, retaining 1,000 range descriptors rather than one
billion cell edges. Five warmed release recalculations measured
526,741/527,594/531,429 microseconds minimum/median/maximum; an immediate repeat
measured 526,601/527,853/531,945 microseconds. The result makes the current
full-rebuild sparse-map scan visible without selecting the later Phase 4 range
index.

Full-row/column and multi-area ranges, array lifting, criteria and remaining
aggregate families, lazy/conditional argument evaluation, additional
reference-returning functions, computed-array `INDEX`, omitted-row special
cases, approximate/default `MATCH`, locale-sensitive match comparison, and
dynamic-array result projection remain unimplemented. Full table semantics—
explicit table row/column commands, boundary-crossing structural edits, computed
columns, totals, filters, styles, and table-aware header or boundary-crossing
range move/copy—remain deferred.

## Phase 2 Status

Complete:

- whole-row and whole-column insertion and deletion are complete for every
  currently implemented positional participant;
- bounded downward and rightward cell insertion are complete;
- bounded upward and leftward cell deletion are complete;
- range move and range copy are complete;
- every Phase 2 delivery-plan criterion has passed its exit review.

The Phase 2 exit review passed on 2026-08-29 after independently assessing every
delivery-plan criterion. The review made already-invalid relative references
durable across meaning-preserving structural relocation, preserved retained
spill priority when moved and stationary footprints overlap before a batch
rebuild, recorded the resulting V1 formula-IR contract in
[`slice 0031`](docs/slices.md#slice-0031), added
copy and exact-restoration coverage for raw versus durable invalid references,
and completed the oracle source-independence guard for every structural command.
Two consecutive fresh assessments were clear and the complete verification
entrypoint passed.

## Phase 1 Status

Complete:

- canonical workbook and immutable version types;
- sheet, cell, formula, direct-cell defined-name, and batch command verticals;
- deterministic on-demand formula printing for the implemented semantic subset;
- full rebuild/recalculation and non-recursive cycle handling;
- sealed preparation/publication and stale-transaction rejection;
- exact runtime-local retained-version restoration with matching calculation
  snapshots, deterministic change sets, ABA-safe publication revisions, and
  allocator high-water preservation;
- retained old-version isolation;
- scoped-name placement, shadowing, and explicit non-rebinding contracts;
- volatile random calculation reproducible from the recorded epoch;
- array anchor results, visible spill cells, incumbent-first blocker and overlap
  handling, footprint and claim-order change reporting, accepted canonical
  spill-child writes, snapshot-seeded candidate preparation, deterministic
  empty-seed initialization, and exact claim-order restoration;
- equivalent formula meaning with placement and edit isolation plus
  independent-oracle coverage;
- seeded and focused differential oracle coverage.

The active Phase 1 formula subset deliberately remains scalar-producing. Spill
projection contracts use precomputed array results at the calculation-snapshot
boundary; array-producing functions and spill-aware dependency aliases belong
to later formula verticals.

The Phase 1 exit review passed on 2026-08-27 after independently assessing every
delivery-plan criterion. The review added differential coverage for exact
semantic dependency queries, rejected recursively nested batch commands through
a stack-safe typed boundary, corrected array-conflict planning when desired
footprints cover canonical formula anchors, and made the eager oracle continue
acyclic evaluation downstream of cyclic SCCs. Two consecutive fresh assessments
were clear and the complete verification entrypoint passed.

Functions and ranges remain broadly unimplemented. The completed `RAND`
vertical supplies the Phase 1 proof of volatile epoch reproducibility;
time-based volatile functions remain deferred pending the explicit time-zone
contract.

## Recommended Next Work

1. Resume function migration with approximate/default `MATCH`, preserving the
   complete lookup-vector dependency established by exact mode.
2. Keep the bounded table foundation closed unless a later feature vertical
   explicitly selects richer table semantics.
3. Keep Phase 4 range-vertex and sparse-index experiments behind the full
   rebuild/range-descriptor oracle instead of changing canonical formula IR.

## Verification

The latest complete `./scripts/check.sh` run passes formatting, dependency and
architecture audits, native and Wasm compilation, Clippy with warnings denied,
tests, documentation tests, and warning-denied documentation generation.

The source-size report emits informational review notices for cohesive modules.
They are not check failures.

## Known Deferred Engineering Issues

See [`DEFERRED_ISSUES.md`](DEFERRED_ISSUES.md) for accepted unresolved findings.
They must be revisited before accepting untrusted formula input or exposing the
affected behavior through a production host boundary.
