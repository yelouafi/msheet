# msheet

### Headless engine (`apps/msheet/src/engine/`)

Self-contained module — every import resolves inside `apps/msheet/src/engine/`. No DOM, no React, no Zustand. Can run in Node, workers, or be extracted to a separate package.

Any change to engine logic (formulas, recalc, selection, editing, undo/redo, commands) must be validated with headless tests in `apps/msheet/src/engine/__tests__/`. These tests are the primary safety net — they run cover the full interaction surface: cell editing, formula ref insertion (click, drag, arrow keys), cross-sheet refs, clipboard, history, and formatting. If you add or modify an engine behavior, add a corresponding test case before considering it done.
