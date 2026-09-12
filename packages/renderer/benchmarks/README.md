# Renderer benchmarks

Run `bun packages/renderer/benchmarks/automatic-row-height.ts 50000` from the
repository root in an otherwise idle environment. This headless session probe
seeds 50,000 numeric inputs and 50,000 formulas before attaching automatic row
sizing. It compares the first candidate-index scan with the next edit using
retained immutable subtrees. It checks results, absent unnecessary row overrides,
one history entry per edit, and undo/redo. DOM measurement is deliberately an
error for these default numeric cells.

The 2026-09-12 observation records 144.32 ms of cold sizing work and 0.127 ms of
warm sizing work (147.36 ms and 1.19 ms for complete commands). These are individual
observations, not statistical bounds or browser responsiveness guarantees. The
JSON includes method, environment and source fingerprints. Wrapped-cell DOM
measurement and the browser release suite have separate validation.
