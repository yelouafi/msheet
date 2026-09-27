# Display benchmarks

Run `npm run bench:display-format -- --run` at the repository root, or the same
script from the app workspace. The launcher runs each owning package sequentially
with its current Node executable and forwards arguments to all three. It exits on
the first failing package. Each package also exposes `bench:display-format`.

The original nine workloads are preserved:

- Session: five fixed formatting cases, separate text/color wrappers, and the
  original 512-cell mixed viewport.
- Formula: compilation of the original pattern sequence. The sequence repeats
  after 12 patterns; its name now states that instead of claiming unique patterns.
- Renderer: the original 64-column overflow scan, active cell in column 10 and
  blocker in column 51, through the renderer's public API. The unused app wrapper
  is removed. The fixture retains its original read-model and callback behavior.

Setup and teardown check exact fixed displays, independent expected text/color
for every mixed viewport cell, all compiler section kinds/directives/raw text,
and the exact overflow rectangle (left 800, width 3280). Measured callbacks keep
consuming their outputs. Exceptions are recorded and rethrown at teardown so a
benchmark exception cannot be hidden by a successful Vitest process exit.

The baseline and migrated observations are in `display-format-2026-09-22.json`.
The APIs and data remain the same, but package isolation, setup checks and the
exception guard change measurement overhead. These samples are diagnostics, not
a latency gate or proof of a speedup. Production formatting and geometry code
are unchanged.
