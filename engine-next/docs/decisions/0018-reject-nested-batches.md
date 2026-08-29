# Decision 0018: Reject Nested Batches at the Command Boundary

Date: 2026-08-27

Status: accepted

## Context

Phase 1 defines a batch as one ordered sequence evaluated against a private
candidate with one rebuild, validation, and publication. Allowing batches to
contain batches adds no atomicity: every nested level would still belong to the
same outer transaction. It would instead introduce an unnecessary recursive
command tree whose traversal and destruction could exhaust the call stack for
untrusted input.

The production engine and independent eager oracle must also agree at the
command boundary. If the oracle flattens or recursively executes input that the
engine rejects, differential tests can miss both semantic divergence and
stack-safety regressions.

## Decision

- A batch may contain only non-batch commands. Any nested batch makes the whole
  command invalid.
- Preparation rejects nesting with the typed `NestedBatch` error before any
  command is applied to a candidate.
- Rejected command trees are consumed iteratively so their destruction does not
  recurse through attacker-controlled nesting depth.
- The eager oracle enforces this rule independently and differential coverage
  verifies matching errors and zero effects.

The normative command behavior remains owned by
[`commands-and-history.md`](../architecture/commands-and-history.md).

## Consequences

- One batch level remains the only atomic grouping construct callers need.
- Nested input cannot create partial candidate effects or a recursive execution
  and destruction path.
- Command producers must flatten their own nested grouping before calling the
  engine.
- Adding meaningful nested transaction semantics later would require a new
  public contract and a replacement decision.

## Rejected Alternatives

### Recursively execute nested batches

Rejected because inner levels have no independent publication semantics and
make both execution and destruction depth-dependent.

### Silently flatten nested batches

Rejected because accepting malformed command shape hides producer errors and
requires every independent implementation to reproduce an implicit
normalization rule.

### Impose a maximum nesting depth

Rejected because any nonzero nesting limit preserves an unnecessary semantic
case and leaves callers coordinating around an arbitrary threshold.
