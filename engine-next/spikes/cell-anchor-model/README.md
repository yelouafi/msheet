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
printing, reverse incident-edge lookup, and atomic failure. It deliberately
omits names, spills, range references, evaluation, persistence, and optimized
spatial storage.
