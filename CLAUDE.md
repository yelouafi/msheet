# msheet

A spreadsheet app with a headless core and a React UI.

## Commands

- `npm run dev` — start Vite dev server
- `npm run build` — typecheck + production build
- `npm test` — run all tests (`vitest run`)

## Architecture

```
src/
  engine/          ← headless core (zero DOM/React/framework deps)
  store/           ← Zustand wrapper + React selectors + localStorage persistence
  ui/              ← React components
  App.tsx, main.tsx
```

### Headless engine (`src/engine/`)

Self-contained module — every import resolves inside `src/engine/`. No DOM, no React, no Zustand. Can run in Node, workers, or be extracted to a separate package.

**Public API** (exported from `src/engine/index.ts`):

- `SpreadsheetEngine` — the core class. Manages all state: sheets, cells, formulas, selection, editing, formula-ref insertion, undo/redo, clipboard. Accepts an optional `PersistenceAdapter` (or `null` for headless/test use).
- `commands` — namespace of framework-agnostic interaction functions: `navigate`, `clickCell`, `dragTo`, `enter`, `tab`, `typeChar`, `setEditText`, `escape`, `deleteCells`, shortcuts, etc. Each takes `(engine, ...args)`. These replace what Grid.tsx/CellEditor.tsx keyboard handlers do.
- Types: `SpreadsheetState`, `EngineOptions`, `PersistenceAdapter`, `PersistedState`, `Listener`.

**Internal structure:**

| Path | Purpose |
|------|---------|
| `core/types.ts` | `CellCoord`, `CellData`, `Worksheet`, `SelectionState`, etc. |
| `core/cell-address.ts` | `cellKey`, `coordToLabel`, `colToLetter`, etc. |
| `core/errors.ts` | `SpreadsheetError`, `ErrorType` |
| `config.ts` | Grid constants (`DEFAULT_ROWS`, `DEFAULT_COLS`, etc.) |
| `formula/` | Tokenizer → Parser → AST → Evaluator pipeline, dependency graph, built-in functions |
| `selection/selection-model.ts` | Range normalization, iteration, bounds |
| `recalc.ts` | `parseInput` (string → typed value or AST), `recalculate` (topological eval) |
| `history.ts` | Undo/redo via before/after sheet snapshots |
| `SpreadsheetEngine.ts` | State container + all mutation methods |
| `commands.ts` | High-level user commands (navigate, click, type, etc.) |

### React layer (`src/store/` + `src/ui/`)

- `store/spreadsheet-store.ts` — thin Zustand wrapper that delegates every action to a shared `SpreadsheetEngine` instance and syncs state via `engine.subscribe()`.
- `store/selectors.ts` — React hooks for cell data, selection edges, formula refs (uses `useRef` for memoization).
- `store/persistence.ts` — `localStorage` save/load (injected into the engine as a `PersistenceAdapter`).
- `ui/` — React components. `Grid.tsx` handles mouse/keyboard events and translates them to store actions. `CellEditor.tsx` and `FormulaBar.tsx` manage input focus and cursor sync.

### Key interaction: formula ref insertion

When editing a formula (editValue starts with "=") and the cursor is at a ref-insert point (after `=`, `+`, `(`, etc.):

1. **Click a cell** → `insertFormulaRef(coord)` — splices a ref label (e.g. "B2") into editValue at cursor
2. **Drag** → `extendFormulaRef(coord)` — replaces "B2" with "B2:C4"
3. **Arrow keys** → `moveFormulaRef(dRow, dCol, shift)` — moves or extends the ref
4. **Any non-Shift key or mouse release** → `finishFormulaRef()` — clears anchor state

All of this is engine-level state (`formulaRefAnchor`, `formulaRefCurrent`, `formulaRefInsertPos`, `formulaRefLength`). The UI just reads it.

## Testing

Tests live alongside the code they test (`__tests__/` directories).

- `src/engine/formula/__tests__/` — unit tests for tokenizer, parser, evaluator, dependency graph
- `src/engine/__tests__/headless.test.ts` — end-to-end tests for the headless engine and commands layer (cell editing, formula ref clicking/dragging/arrows, cross-sheet refs, undo/redo, copy/paste, selection, formatting, sheet management)

All 147 tests run in ~180ms with no browser or DOM. Use `npm test` to run.

## Style

- TypeScript strict mode with `noUnusedLocals` and `noUnusedParameters`
- Tailwind CSS v4 for UI styling
- No barrel re-exports outside `src/engine/index.ts` — import directly from source files
