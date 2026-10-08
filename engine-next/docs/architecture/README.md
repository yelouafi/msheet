# Architecture Detail Map

Read [`../../NORTH_STAR.md`](../../NORTH_STAR.md) before any detail document.
Each document below owns one non-overlapping part of the normative design.

- [`semantic-model.md`](semantic-model.md): vocabulary, compatibility, state,
  values, cells, identities, addresses, and ranges.
- [`formula-and-calculation.md`](formula-and-calculation.md): formula IR,
  printing, functions/coercion constraints, references, arrays, dependency
  rebuilding, and later calculation optimization.
- [`commands-and-history.md`](commands-and-history.md): command preparation and
  publication, structural edit compilation, and exact version restoration.
- [`boundaries-and-storage.md`](boundaries-and-storage.md): persistence, formats,
  storage, crates, isolation, Rust ownership, and Wasm integration.
- [`testing-and-oracle.md`](testing-and-oracle.md): oracle responsibilities,
  differential properties, generated sequences, and compatibility evidence.

Completed design and implementation chronology lives in the concise
[`slice history`](../slices.md). It is useful for rationale and
evidence but is never required to reconstruct current behavior.
The immutable [`decision archive`](../decisions/README.md) is available only
when deeper historical reasoning or rejected alternatives are needed.

Details elaborate the master but must not duplicate or override its
cross-cutting invariants. A conflict is documentation drift and must be resolved
before implementation proceeds.
