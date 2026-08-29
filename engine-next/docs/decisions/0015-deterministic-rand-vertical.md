# Decision 0015: Deterministic `RAND` Vertical

Date: 2026-08-26

Status: accepted

The global stream allocation and draw-order portions are superseded by
[Decision 0016](0016-occurrence-keyed-randomness.md). The function identity,
arity, result range, explicit epoch input, and no-ambient-randomness decisions
remain in force.

## Context

Phase 1 requires volatile calculation to be reproducible from the recorded
calculation epoch. The epoch already records a 256-bit random seed, and the
formula IR already carries stable function identities, but formula commands
reject every function and calculation consumes no epoch input.

The first volatile function must prove the whole formula, workbook, restoration,
and oracle path without beginning the broad Phase 3 function migration. Time
functions are unsuitable for this proof because their exact time-zone contract
remains an explicit open decision.

Random draws must also remain independent of dependency scheduling. Consuming a
mutable stream while formulas happen to evaluate would make a later scheduler
optimization capable of changing published answers.

## Decision

- Function token `1` is the stable `msheet-formula-v1` identity of `RAND`.
- The Phase 1 formula subset accepts `RAND()` with exactly zero arguments. Other
  functions and nonzero `RAND` arity remain typed command-preparation failures.
- `RAND` returns one finite number in the half-open interval `[0, 1)`.
- One calculation uses only the 256-bit random seed recorded in its epoch. It
  never reads ambient host randomness.
- Before dependency evaluation, full rebuild enumerates every stored `RAND`
  occurrence by ascending `CellAddress` and then ascending formula-local
  `FormulaNodeId`. It assigns one stream draw to every occurrence, including an
  occurrence in a formula that later calculates as a cycle error.
- The deterministic stream folds the seed's four little-endian 64-bit words,
  in order, into initial constant `0x6a09e667f3bcc909` using the SplitMix64
  finalizer. Each draw adds `0x9e3779b97f4a7c15`, applies the same finalizer,
  takes the high 53 bits, and divides by `2^53`.
- Evaluation receives only the preallocated value for its formula occurrence.
  Dependency order, command order that produced the same canonical workbook,
  native versus Wasm execution, and future parallel scheduling therefore cannot
  alter draw assignment.
- The testkit independently implements the specified stream and allocation
  order. Seeded command sequences include `RAND` formulas and explicit
  recalculation epochs.

## Consequences

- The same canonical workbook and random seed reproduce the same `RAND` values.
  Changing only timestamp, time zone, or epoch identity does not change them.
- Adding, removing, or moving an earlier `RAND` occurrence may shift later
  draws. That is an explicit stream contract, not stable random identity for a
  cell.
- Exact retained-version restoration restores the prior random results and
  epoch without consuming the stream again.
- The stream algorithm and draw order are versioned formula semantics. Changing
  either requires a new semantic contract or an explicit migration decision.
- `RANDBETWEEN`, `RANDARRAY`, `NOW`, `TODAY`, generic function metadata,
  coercion, and broad function families remain outside this slice.

## Rejected Alternatives

### Consume draws during dependency evaluation

Rejected because topological scheduling would become observable formula
semantics and later incremental or parallel evaluation could change answers.

### Derive each result independently from its cell address

Rejected because it would replace the specified injected stream with stable
per-address random identity and would prematurely settle move/copy behavior.

### Prove volatility with `NOW` or `TODAY`

Rejected because it would depend on the unresolved time-zone and date-serial
contract rather than closing the random-seed vertical independently.
