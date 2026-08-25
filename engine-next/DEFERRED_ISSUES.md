# Deferred Engine Issues

This file records accepted engineering findings that are intentionally deferred.
They remain in scope for `engine-next` and must be revisited before accepting
untrusted formula input or exposing formula presentation through a production
host boundary.

## Formula presentation correspondence does not prove semantic agreement

Status: deferred on 2026-08-26

`LosslessFormulaSyntax` validates token presence and formula-node coverage, but
does not prove that token roles and spelling agree with the referenced semantic
nodes. The current contract delegates that proof to the originating parser or
adapter even though the public types can be constructed independently. A caller
can therefore pair semantic `1+2` meaning with retained `1*2` presentation.
Calculation remains canonical, but displayed or exported source can contradict
it.

Resolution requires either a formula-layer-issued validated formula/presentation
pair or semantic correspondence validation before retained syntax is preserved.
Regression coverage must include mismatched operator, literal, and reference
spellings and verify deterministic full-printer fallback.

Relevant implementation:

- `crates/formula/src/presentation.rs`
- `crates/formula/src/printer.rs`
- `crates/workbook/src/command.rs`

## Formula trees have no enforced depth limit

Status: deferred on 2026-08-26

Public formula constructors accept arbitrarily deep owned trees while node-ID
collection, mapping, validation, resolution, evaluation, reference inspection,
and printing use recursive traversal. A sufficiently deep valid tree can
overflow the Rust stack instead of producing a typed boundary error.

Resolution requires a documented maximum formula depth enforced when a formula
enters the formula layer, or iterative implementations for every reachable tree
walker. Tests must cover the accepted boundary and deterministic rejection just
beyond it.

Relevant implementation:

- `crates/formula/src/formula.rs`
- `crates/formula/src/direct_cell.rs`
- `crates/formula/src/resolution.rs`
- `crates/formula/src/printer.rs`
