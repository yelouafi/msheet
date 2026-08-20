# msheet

### Target architecture

The repo is split into headless packages plus a React app shell. Keep ownership clear:

- `packages/workbook`: durable workbook/document engine. Owns sheets, cells, formulas/recalc, tables, filters, formatting, conditional formats, named ranges, workbook settings, the canonical format-neutral `WorkbookDocument`, and custom colors. It is DOM-free, React-free, and unaware of external file formats.
- `packages/workbook-io`: generic byte-oriented import/export adapter contracts over `WorkbookDocument`. It contains no format implementation or browser effects.
- `packages/ooxml`: generic ZIP/XML/OPC infrastructure with no spreadsheet or workbook dependency.
- `packages/xlsx`: standalone SpreadsheetML/XLSX model, reader, writer, vendor corpus, and format-level external-consumer guarantees. It may depend only on the schema-neutral OOXML transport package—not core, formula-language, workbook, session, renderer, interaction, or the app.
- `packages/workbook-xlsx`: msheet-specific bridge between `XlsxWorkbook` and `WorkbookDocument`. It owns supported-feature mapping, intentional approximation/loss, compatibility diagnostics, and focused adapter integration tests—not the broad format corpus.
- `packages/msheet-format`: lossless native `.msheet` envelope, versioning, migrations, validation, and the native `WorkbookDocument` adapter.
- `packages/session`: semantic spreadsheet session on top of workbook. Owns active sheet, selection, editing state, formula assist, clipboard state/overlay visibility, undo/redo session history, reference highlights, spreadsheet commands, and app/renderer read models that describe spreadsheet meaning. It is the preferred home for behavior currently being derived by the app store.
- `packages/interaction`: headless input-intent controller. Converts semantic key/pointer/editor inputs into session commands and owns interaction state such as keyboard target and pointer mode. It does not know about DOM nodes or React events directly.
- `packages/renderer`: canvas grid runtime and view-model layer. Owns frame transactions, grid/window/scroll state, layout and hit testing, canvas drawing, drag previews, renderer-owned placement, and semantic overlay view models derived from session. React should render these view models mechanically rather than recomputing sheet geometry or spreadsheet meaning.
- `packages/formula*`, `packages/formula-language`, `packages/conditional-formatting`, `packages/grid-layout`, and `packages/core`: shared headless domain libraries used by workbook/session/renderer. Keep them focused and independently testable.
- `apps/msheet`: React, DOM, and app chrome. Owns mounting, panels, toolbar presentation, browser clipboard access, browser/local persistence, file-format adapter registration, file selection/download, import/export warning presentation, DOM focus, transient form state, and `displayLanguage`. Zustand is a subscription/snapshot bridge for React, not the source of spreadsheet behavior.

`SpreadsheetEngine` still exists, but it is the workbook engine. New app-facing spreadsheet behavior should usually be exposed through `SpreadsheetSession` instead of having app code reach into the engine and derive meaning itself.

### Boundary rules

- No DOM, React, browser APIs, or Zustand below `apps/msheet`.
- Workbook, session, interaction, and renderer must not import XLSX, OOXML, `.msheet`, or other storage-format packages.
- Format adapters may depend on workbook; workbook must never depend on an adapter. Standalone format packages such as `xlsx` must never depend on workbook.
- App code should not assemble renderer-specific models such as cell sources, table models, border keys, reference highlight arrays, overlay placements, or filter/table overlay view models.
- React may report DOM events and focus changes, but session/interaction/renderer should decide spreadsheet meaning.
- Browser-only effects stay app-side: clipboard read/write, DOM focus restoration, local UI persistence, and presentation labels.
- Prefer semantic command descriptors or session methods over callback bags that force React to know spreadsheet rules.
- Use package public APIs instead of importing deep internals unless a package already follows that local pattern.

### Session read models vs renderer view models

- Session read models answer "what is true in spreadsheet terms?" They can include selection, active table/cell, command availability, formula assist, filter menu options, conditional-format ranges/rules, toolbar state, and semantic command descriptors. They must not include pixels, DOM nodes, canvas state, or React callbacks.
- Renderer view models answer "where and how should this appear in the grid?" They can include viewport visibility, pane-aware placement, hit-test targets, overlay anchor rects, canvas/layout geometry, and visual grouping for DOM overlays. If scroll, frozen panes, hidden rows/columns, or layout changes the answer, it belongs in renderer.
- React/app answers "how does the browser element behave?" It owns DOM focus, refs, pointer capture mechanics, browser clipboard, transient form drafts, keyboard menu mechanics, and localized presentation labels.
- Anything that changes spreadsheet state should be a session method or semantic command descriptor dispatched back to session. View-model callbacks are only for DOM/runtime mechanics such as open, close, toggle, measure, focus, scroll, capture, or release.

### Ubiquitous language

Use these terms consistently:

- `read model`: a headless semantic snapshot for UI consumption. Prefer this for session-owned state such as toolbar availability, formula assist, filter menus, conditional-format panels, active table, and dialog data.
- `view model`: a renderer-owned presentation model. Use this when geometry, viewport visibility, pane placement, hit testing, or overlay anchoring is part of the answer.
- `command`: a spreadsheet mutation or semantic operation owned by session/workbook, such as merge cells, apply filter, sort table, update conditional-format rule, or set table total function.
- `command descriptor`: serializable/plain data that describes a command for React to dispatch back to session. Prefer this over callbacks when a renderer/session model exposes user-invokable spreadsheet behavior.
- `intent`: normalized input meaning handled by interaction, such as grid key, editor key, pointer down on cell, or drag movement.
- `handler` or `callback`: DOM/runtime mechanics only. Use for focus, refs, open/close/toggle, measuring, scrolling, pointer capture, browser clipboard, and transient drafts.
- `effect`: browser or host side effect that must stay app-side, such as reading the system clipboard, writing local storage, or restoring DOM focus.
- `store snapshot`: Zustand's React subscription mirror. It should reflect runtime/session/workbook state, not become an owner of spreadsheet behavior.
- `adapter` or `bridge`: boundary glue between layers. Keep these small, and replace them with explicit session/interaction/renderer APIs when they start carrying spreadsheet behavior.

Avoid using `action` for new cross-layer APIs because it is ambiguous. Prefer `command` for spreadsheet changes, `intent` for normalized input, and `handler` for DOM mechanics. Existing `actions` names in app host glue are legacy app-host wiring names; they may wrap command descriptor dispatch and host mechanics, but should not set the vocabulary for new architecture.

### Migration direction

When moving logic out of `apps/msheet/src/store`, choose the destination by responsibility:

- Spreadsheet state, command availability, selection/editing behavior, toolbar read models, dialog read models, conditional-format rule/range semantics -> `packages/session`.
- Key/pointer/editor intent handling -> `packages/interaction`.
- Grid drawing, hit testing, scroll/window state, overlay placement, and renderer output view models -> `packages/renderer`.
- Durable workbook mutation/calculation/persistence semantics -> `packages/workbook` or the relevant formula/domain package.
- DOM mechanics, browser clipboard, focus, transient input drafts, app chrome localization -> `apps/msheet`.

The desired flow is:

```text
React app
  -> reports user intent / DOM facts
  -> session + interaction own spreadsheet state and commands
  -> renderer derives frame and overlay view models from session
  -> React renders DOM/canvas hosts mechanically

File I/O is a separate host-owned flow:

```text
browser File/Blob
  -> app-selected workbook format adapter
  -> WorkbookDocument
  -> atomically replace the app runtime
```
```

### Validation

Match tests to the layer you changed:

- Workbook, formula, conditional-formatting, grid-layout, or core logic: add/update tests in that package and run its workspace test.
- Standalone OOXML/XLSX parsing or writing: add/update tests in `packages/ooxml` or `packages/xlsx` and run that workspace test.
- XLSX-to-workbook mapping: add/update `packages/workbook-xlsx/src/__tests__/` and run `npm --workspace @msheet/workbook-xlsx run test`.
- Native `.msheet` format/versioning: add/update `packages/msheet-format/src/__tests__/` and run `npm --workspace @msheet/msheet-format run test`.
- Session behavior or semantic read models: add/update `packages/session/src/__tests__/` and run `npm --workspace @msheet/session run test`.
- Interaction behavior: add/update `packages/interaction/src/__tests__/` and run `npm --workspace @msheet/interaction run test`.
- Renderer derivation, placement, hit testing, or frame/view-model work: add/update `packages/renderer/src/__tests__/` and run `npm --workspace @msheet/renderer run test`.
- App/React integration: add/update `apps/msheet/src/ui/__tests__/` or the repo-local webview tests as appropriate, then run the focused app test.

For broad or boundary-touching changes, also run `npm run check` and the relevant package builds. The boundary checker is part of the contract.

### Visual feedback

For local UI screenshots, visual feedback, or real-browser validation in this repo, prefer the repo-local `msheet-bun-webview` skill under `.codex/skills/msheet-bun-webview/` instead of MCP browser tooling. Use `Bun.WebView`, the product-domain suites under `apps/msheet/tests/webview/smoke-*.test.ts`, and the bundled capture helper for repo-local browser checks.

### Localization

Keep the three localization layers separate:

- `locale`: spreadsheet semantics and formatting (dates, numbers, separators)
- `functionLanguage`: formula vocabulary (`SUM` vs `SOMME`)
- `displayLanguage`: app chrome/UI strings

`displayLanguage` is a UI-level preference and should not be pushed down into session, workbook, formula packages, or workbook persistence.
