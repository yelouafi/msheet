# Decision 0016: Occurrence-Keyed Randomness

Date: 2026-08-26

Status: accepted

Supersedes: the global stream allocation and draw-order portions of
[Decision 0015](0015-deterministic-rand-vertical.md)

## Context

Decision 0015 proved the deterministic `RAND` vertical by preallocating one
draw for every stored occurrence in global cell-address and formula-node order.
That makes evaluation independent of dependency scheduling, but it adds a full
formula and AST walk before every rebuild, including workbooks without `RAND`.
It also makes an unrelated earlier occurrence shift all later results.

The public spreadsheet behavior does not require that global coupling. A host
can provide a fresh unpredictable epoch seed for every user-visible
recalculation while the semantic kernel remains exactly replayable for a given
canonical workbook and explicit epoch.

## Decision

- `RAND()` remains deterministic from canonical formula occurrence identity and
  the calculation epoch's 256-bit seed. Semantic code never reads ambient host
  randomness.
- A scalar `RAND` result is computed on demand when its formula occurrence is
  evaluated. Rebuild does not enumerate random occurrences and does not retain
  a random-value allocation map.
- The fixed key is the epoch seed, the `RAND` domain constant
  `0x52414e442d763100`, the containing sheet token, zero-based row and column,
  formula-local `FormulaNodeId`, and a `u64` draw index. Scalar `RAND` uses draw
  index zero; the component reserves independent lanes for future multi-draw or
  array-producing random functions.
- The seed's four little-endian 64-bit words are folded in order into initial
  state `0x6a09e667f3bcc909`. The keyed components are then folded in this order:
  domain constant, low and high 64-bit halves of the sheet token, packed
  `(row << 32) | column`, node identity as `u64`, and draw index.
- Every fold applies the SplitMix64 finalizer to `state XOR component`. The final
  state's high 53 bits are divided by `2^53`, producing one finite value in
  `[0, 1)`.
- The generator is a deterministic statistical mixer, not a cryptographic
  random-number generator. Hosts own fresh seed generation and any security
  requirements at their boundary.
- The eager testkit independently implements the keyed algorithm. Contracts
  verify exact vectors, replay, key separation, command-order independence, and
  isolation from unrelated random-occurrence edits.

## Consequences

- Random-specific rebuild cost is constant per evaluated occurrence and
  requires constant temporary memory. A workbook with no evaluated random
  functions pays no random discovery or allocation cost.
- Evaluation can be incremental, partial, lazy, parallel, or differently
  scheduled without changing a given occurrence's result.
- Adding or removing an unrelated `RAND` does not change existing occurrences.
  Moving or copying a formula to a different address changes its random key;
  changing formula structure may change its node identity.
- The same canonical formula occurrences and epoch reproduce the same random
  values. Complete snapshot reproduction additionally receives the captured
  spill-claim seed fixed by Decision 0019. A normal recalculation still produces
  fresh user-visible values when the host supplies a new random seed.
- Cyclic or otherwise unevaluated formulas need no allocated random value; their
  published error remains deterministic.
- Exact retained-version restoration continues to restore the prior calculation
  snapshot and epoch without recalculation.
- The keyed algorithm is versioned formula semantics. Changing the key,
  component order, mixer, or number conversion requires a new semantic contract
  or explicit migration decision.

## Rejected Alternatives

### Ambient nondeterministic randomness inside evaluation

Rejected because it prevents exact native/Wasm differential testing, replayable
failures, deterministic retries, and calculation from canonical state plus
explicit inputs.

### Retain the global preallocation stream

Rejected because its whole-workbook discovery pass and nonlocal draw shifting
make incremental, partial, and parallel calculation unnecessarily expensive.

### Mutable streams scoped per cell

Rejected because they still require allocation and make result identity depend
on local traversal order. A fixed occurrence and draw key states the required
identity directly.
