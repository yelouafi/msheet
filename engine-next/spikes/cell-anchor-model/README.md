# Cell-Anchor Model Spike

This standalone, non-production crate executes the stable cell-slot anchor
hypothesis documented in
[`../../docs/spikes/stable-cell-slot-anchors.md`](../../docs/spikes/stable-cell-slot-anchors.md).
No production crate depends on it.

Run its independent checks from this directory:

```text
cargo fmt -- --check
cargo clippy --all-targets -- -D warnings
cargo test
RUSTDOCFLAGS="-D warnings" cargo doc --no-deps
```

The first pass models direct-cell formula occurrences only. It covers sparse
blank and occupied anchors, permanent tombstones, whole and bounded structural
projection, same- and cross-sheet range move, mixed-axis range copy, normalized
printing, retained invalid-relative copy intent, reverse incident-edge lookup,
and atomic candidate publication. A deterministic generated test compares all
implemented command classes against the production positional engine after
every step. That pass deliberately omits names, spills, evaluation,
persistence, and optimized spatial storage.

The second pass adds constant-size normalized rectangular range anchors. It
preserves authored endpoint orientation and mixed axis modes, implements
Excel-derived containment rules for structural moves and full-lane rules for
bounded edits, and transports copied formula bindings without expanding a
range into member-cell anchors. Focused Excel-matrix contracts and 512 generated
steps against an independent eager-coordinate oracle cover this subset. General
unions, intersections, whole-row/column syntax, and spill ranges remain omitted.
