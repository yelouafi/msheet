# msheet

### Headless engine (`packages/engine/src/engine/`)

Self-contained module — every production import resolves inside `packages/engine/src/engine/`. No DOM, no React, no Zustand. Can run in Node, workers, and now lives as a standalone workspace package.

Any change to engine logic (formulas, recalc, selection, editing, undo/redo, commands) must be validated with headless tests in `packages/engine/src/engine/__tests__/`. These tests are the primary safety net — they cover the full interaction surface: cell editing, formula ref insertion (click, drag, arrow keys), cross-sheet refs, clipboard, history, and formatting. If you add or modify an engine behavior, add a corresponding test case before considering it done.
