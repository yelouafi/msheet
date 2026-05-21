# Renderer / Session Handoff

Updated: 2026-05-21

## Why This Exists

We started the transactional canvas renderer because frozen panes exposed a deeper rendering ownership problem. Borders, headers, frozen cells, scrolled cells, and overlay UI were being coordinated across DOM scrolling, React, and canvas. That made visual artifacts likely: borders briefly leaking under frozen regions, blank reveals during scroll, and sticky areas drifting before settling.

The goal is a renderer that treats a frame as one transaction: derive the frame model, draw headers/cells/borders/overlays together, and own grid interactions as much as possible. React should become a host for DOM nodes and app chrome, not the place where spreadsheet rendering state is derived.

There were two connected migration tracks. Both are closed on the current
production path:

1. Renderer input handoff (closed): React passes the current session, interaction controller, runtime invalidation source, and renderer/runtime host objects; renderer/runtime derives frame input internally.
2. Renderer output/view-model migration (closed for the current production surface): renderer produces semantic UI/overlay view models for the production overlay set; React renders those view models mechanically and keeps only browser/DOM mechanics.

## Final Shape We Want

The ideal boundary is:

```text
React app
  -> owns DOM mounting, panels, toolbar, and unavoidable DOM focus events
  -> passes the current session, interaction controller, and renderer/runtime host objects

@msheet/renderer
  -> derives renderer input/model/view-models from session
  -> owns canvas rendering, frame transactions, scrolling, hit testing, and renderer output view models
  -> emits semantic DOM overlay view models where DOM is still required

@msheet/interaction
  -> owns normalized keyboard/pointer/editor intents and interaction state

@msheet/session
  -> owns semantic spreadsheet state
  -> exposes display settings, clipboard overlay state, and active reference highlights as session APIs
```

React should not assemble renderer-specific models such as table models, fill models, border keys, reference highlight arrays, or overlay placement data.

For DOM overlays, React should not decide business meaning or sheet-entity placement. The renderer should output view models such as "filter button at this sheet/header target with this placement and handlers" or "table total picker at this cell with these actions." React should only mount DOM for those view models, while still handling browser-only menu collision positioning where a real DOM measurement is required.

## Current Truth

We have removed the old app-side renderer store adapter path. The current app
call site is now the renderer runtime:

```ts
gridRuntime.bindSessionRuntime({
  session: gridRendererRuntime.session,
  interaction: gridRendererRuntime.interaction,
  invalidation: gridRendererRuntime.invalidation,
});
gridRuntime.updateSessionFrame({ paintCacheKey });
```

`packages/renderer/src/grid-renderer-session.ts` now derives these renderer models internally:

- border overlay keys
- cell render source via session cell-read/display APIs
- clipboard model
- fill model and spill anchor
- header selection model
- reference highlight model
- filter header sheet overlay input
- active-sheet table model
- in-cell editor overlay model, including formula assist read models
- session-owned formula assist model and key handling for the formula bar/editor

The app-side `gridRendererSession` proxy is gone. `apps/msheet/src/store/grid-renderer-runtime-binding.ts` now exposes the current runtime pieces as explicit inputs: a plain session, the interaction controller, and a runtime invalidation source. The old app-side cell-source factory/reader bridge is gone; `packages/renderer/src/grid-renderer-cell-source.ts` now builds the cell source from session cell-read/display APIs. Formula assist selection state and keyboard behavior are now session-owned, so the renderer boundary no longer reads autocomplete/signature indices from Zustand and React forwards formula assist key events instead of implementing navigation/apply rules itself. React no longer passes cell readers, cell-source factories, or formula assist overlay models into `createGridRendererInputFromSession(...)`.

So the current state is:

```text
React -> store runtime binding -> grid runtime -> renderer derives models
```

The grid runtime also subscribes to explicit runtime invalidation from the app
runtime handle. React no longer subscribes to the entire Zustand store just to
force a session-frame update to run; session/engine/interaction
changes refresh the runtime model directly, and React observes the renderer
output through `runtime.subscribeRendererModel(...)`.

The runtime now derives/syncs the `GridWindowModel` and calls
`createGridRendererInputFromSession(...)` internally. In production, the only
app-supplied session-frame input left is the renderer paint cache key:

```text
React -> paint cache key -> runtime/renderer derives session frame models
```

The `updateSessionFrame(...)` API still accepts direct chrome/layout/size
overrides for renderer tests and non-session callers, but app code no longer
passes those.

This closes the renderer input handoff for production app code: React no
longer assembles session-frame inputs, and `createGridRendererInputFromSession(...)`
is only called by renderer/runtime code and renderer tests.

The output/view-model migration is also closed for current production paths. Filter header buttons, the active filter menu read model, the table total-row picker, the in-cell editor overlay, resize previews, and the grid context menu now arrive as renderer/session-owned models. Filter menu commands, table total-row picker commands, editor commands, and context-menu commands are semantic descriptors dispatched mechanically by React. Grid context-menu sections/items are session-owned, context-menu open/close anchor state is runtime-owned, and grid context-menu actions execute through `session.executeGridContextMenuCommand(...)`. React/app still owns DOM menu rendering, focus, labels, keyboard handling, browser clipboard access, menu collision positioning, textareas, transient drafts, and non-overlay toolbar glue.

The latest bridge cleanup removed the remaining production broad bridge-hook
subscriptions to `useSpreadsheetStore(...)`. Sheet tabs, Go To, create-table,
and the conditional-format panel now subscribe through focused runtime-backed
external models. In production React code, the only `useSpreadsheetStore(...)`
selectors left are the intentional `runtimeId` read in `use-grid-controller.ts`
and the intentional `displayLanguage` read in `ui-i18n.ts`.

## Important Distinction

React inevitably owns DOM focus for DOM inputs. That does not mean React should compute renderer models.

Good pattern:

```text
React DOM event
  -> reports semantic interaction to session
  -> session derives semantic spreadsheet state
  -> renderer reads session and produces renderer models
```

Bad pattern:

```text
React DOM event
  -> React derives FormulaRef[] / overlay models / renderer models
  -> renderer paints what React assembled
```

For example, conditional-format input focus is DOM state. React should report "this conditional-format reference input is active with this value/target" to session. Session should compute active reference highlights. Renderer should ask session for active reference highlights.

## Near-Term Plan

1. Move display settings into `SpreadsheetSession`. Done.

The session API is:

```ts
session.getDisplaySettings()
```

It returns locale, function language, date order, decimal separator, and thousands separator from the engine/settings. Renderer/session derivation reads this directly from the session input.

2. Move clipboard overlay visibility out of Zustand. Done.

`clipboardOverlayVisible` means "paint the copy/cut source outline"; it is different from "clipboard payload exists." Copy/cut makes the overlay visible. Paste/undo/redo/dismiss hides it.

The semantic session field/API is:

```ts
clipboardOverlayVisible
session.dismissClipboardOverlay()
```

Renderer derives clipboard painting directly from session.

3. Replace conditional-format input refs with active reference highlights. Done.

We no longer pass or store `conditionalFormatInputRefs` as renderer data. Instead, React reports the active conditional-format reference editing source to session:

```ts
session.dispatchReferenceHighlightCommand({
  kind: "setReferenceHighlightSource",
  source: {
  kind: "conditionalFormat",
  target: "applyRange",
  ranges,
  },
});

session.dispatchReferenceHighlightCommand({
  kind: "setReferenceHighlightSource",
  source: {
  kind: "conditionalFormat",
  target: "formulaInput",
  input,
  },
});
```

And clears it on blur/unmount:

```ts
session.dispatchReferenceHighlightCommand({
  kind: "clearReferenceHighlightSource",
  sourceKind: "conditionalFormat",
});
```

Session exposes:

```ts
session.getActiveReferenceHighlights()
```

Renderer uses that one semantic API for both normal formula editing and conditional-format reference editing.

4. Remove the `gridRendererSession` facade. Done.

The old React-assembled renderer input path is gone, and the app-side proxy has
been deleted. `SpreadsheetRuntime` now has a stable `id` plus
`subscribeInvalidation(...)`; the grid runtime is recreated when the runtime id
changes.

```ts
gridRuntime.bindSessionRuntime({
  session,
  interaction,
  invalidation,
});
gridRuntime.updateSessionFrame({ paintCacheKey });
```

Renderer `GridRendererSession` now describes semantic session reads/commands
only. Pointer/key/focus dispatch lives on a separate interaction input, and
engine/session/interaction invalidation lives on a separate runtime invalidation
input.

5. Move filter header button sources into renderer/session. Done.

`createGridRendererInputFromSession(...)` no longer accepts `sheetOverlays` from React. The renderer asks session for semantic filter header models:

```ts
session.filters.getHeaderModels()
```

Then renderer filters those header columns to the current visible/frozen window and produces the filter button view models with placement. React still owns the DOM filter menu state, focus return, menu labels, and mechanical command dispatch wiring.

6. Move active filter menu read-model derivation into renderer/session. Done.

Renderer/session command handling stores the open menu source in session:

```ts
session.filters.setActiveHeaderMenuSource({ target, col });
```

Renderer reads that source back from session and asks session for the matching menu model:

```ts
const source = session.filters.getActiveHeaderMenuSource();
session.filters.getTargetHeaderMenuModel(source.target, source.col)
```

and exposes it on `sheetOverlayModel.filterHeader.menu` inside the renderer-owned filter-header overlay view model. React still owns menu DOM lifecycle: x/y positioning, focus return, keyboard handling, transient form draft, and localized presentation labels such as the blank-option label.

The menu model now also carries the condition-menu read helpers that used to be derived through React/store bridges:

- initial draft state
- default selected keys
- available condition operators with `needsValue` metadata
- default condition value operator
- criterion builder for the user's transient draft
- criterion equality helper for dirty/auto-apply behavior
- semantic command descriptors for sort/apply/clear filter actions

React still owns the transient form draft while the menu is open, but it no longer asks the app store to derive filter-menu business rules. The old `use-filter-header-condition-store-bridge` and filter-menu derived callback helper are gone.

7. Move filter-menu command side effects behind semantic descriptors. Done.

The session-produced menu model exposes `commands`:

```ts
menuModel.commands.sortAscending;
menuModel.commands.sortDescending;
menuModel.commands.clearFilter;
menuModel.commands.createSortByColorCommand(target, color);
menuModel.commands.createApplyCriterionCommand(criterion);
```

React dispatches these through the renderer/session command model:

```ts
dispatchHeaderMenuCommand(command);
```

The renderer/session bridge calls `session.filters.dispatchHeaderMenuCommand(command)`, so the clipboard-overlay side effect stays with session and the broad Zustand store no longer exposes filter menu commands. The old per-action filter menu bridges are gone. React still owns DOM menu lifecycle: open/close, focus return, keyboard handling, and transient input state.

8. Convert grid context-menu actions to semantic descriptors. Done.

The right-click grid menu no longer carries a callback for every spreadsheet action. The session-owned menu model now carries a semantic `sections` tree:

```ts
model.sections = [
  {
    kind: "clipboard",
    items: [
      { kind: "copy", command: { kind: "copy" }, enabled: true },
      { kind: "pasteSpecial", items: [...] },
    ],
  },
];
```

It also owns menu-specific command details such as `insertClipboardCells` shifting down for row/cell menus and right for column menus, plus the paste-special modes available for each menu kind.

The dispatcher now calls `session.executeGridContextMenuCommand(command)`. The app-side bridge only preserves browser clipboard side effects for copy/cut and paste-from-system-clipboard fallback, because session must stay DOM-free. React menu components no longer construct command descriptors, availability flags, or section visibility.

9. Move grid context-menu availability/read-model derivation into session. Done.

The app-side `grid-context-menu-model-derived` and `use-grid-context-menu-store-bridge` are gone. Runtime now refreshes the renderer model when context-menu state opens or closes, and renderer/session reads:

```ts
session.getGridContextMenuModel(kind)
```

Session owns the questions about selected whole rows/columns, adjacent hidden axes, clipboard mode, filter command availability, active table edit availability, which semantic menu sections should exist for `cell`, `row`, or `column` menus, and which commands belong to those menu items. The public model is now the semantic `sections` tree plus `clipboardMode`; the old availability booleans, visibility flags, and command bag are private derivation details.

10. Close the renderer input handoff. Done.

The remaining second-argument params to `createGridRendererInputFromSession(...)`
have been reviewed:

- `cells`: no longer passed as a React-side renderer input, and the app-specific cell-source adapter is gone. Renderer builds the cell source from session cell reads, session display helpers, and renderer-owned overflow clipping.
- `fillPreview`: no longer passed into `createGridRendererInputFromSession`; the grid runtime owns this drag preview state, creates the autofill drag controller, derives previews through `session.getAutofillPlan(...)`, and commits through `session.autofillSelectionTo(...)`.
- `freeze`: no longer passed separately into `createGridRendererInputFromSession`; renderer input now uses `gridWindow.renderTransaction.freeze`. The active-sheet freeze metrics are derived by renderer/session helpers when building the window-state input.
- `gridWindow`, `layout`, and invalidation: React no longer hosts the window hook, subscribes to the full store for grid invalidation, calls `createGridRendererInputFromSession(...)` directly, or attaches the viewport-size controller through a window-host bridge. It binds the session, interaction controller, and invalidation source through `gridRuntime.bindSessionRuntime(...)`, then refreshes frame-only inputs through `gridRuntime.updateSessionFrame(...)`. Renderer/runtime subscribes to the runtime invalidation source, derives the sheet size from `session.getGridSize()`, builds active-sheet layout metrics from the session document, then derives the window model, renderer input, scrollbar model, default grid chrome dimensions, default overscan, default virtual-scroll point host, and surface point resolver. Runtime attaches the viewport-size controller from its own root element and current window controller, so root attach/detach, window-model changes, and resize events stay renderer-owned. Runtime also performs the post-model session host sync, active-cell scroll-into-view, and repaint scheduling from the refresh path. Viewport changes and runtime invalidations refresh the renderer model inside runtime, and React reads the refreshed model through `runtime.subscribeRendererModel(...)`.
- `interaction system`: React no longer passes point models, interaction resolvers, selection, active-cell scroll state, keyboard/clipboard controllers, edit-focus state, semantic grid/editor focus actions, browser DOM editor-focus restoration callbacks, or prebuilt handler groups into the interaction assembly path. Runtime exposes point accessors for drag hooks, creates and keeps the root interaction system synced from the current renderer model/session, and owns root-element attachment through the runtime root ref callback. Runtime also owns body double-click target lookup and edit-state mutation through `session.doubleClickCell(...)`, body context-menu target derivation and selection preparation through `session.prepareBodyContextMenuSelection(...)`, cell pointer drag capture/lifecycle/final-target lookup plus pointer mutation through the interaction input, active-cell scroll-into-view through `session.getState().selection.activeCell`, keyboard shortcut dispatch through the interaction controller, copy/cut/paste event handling through session clipboard APIs, autofill drag preview/commit through session autofill APIs, table-resize drag preview/commit through `session.resizeTable(...)`, header hover/context/double-click/mouse-down hit testing, header selection-drag lifecycle, header selection mutations through session header APIs, header resize drag preview/target resolution/commit through `session.setColumnWidth(...)` and `session.setRowHeight(...)`, header autofit measurement/commit, automatic wrapped-row height recomputation, body-overlay fill-handle/table-resize hover and pointer-down handling, table-selection hover/pointer-down hit testing, table-selection range mutation through `session.selectTableRange(...)`, semantic focus through the interaction controller, browser active-element capture/restore for formula-reference drags, and the body/table/header cursor overrides. Formula-mode, edit state, selection, and hit geometry are read by the runtime from session/model state.
- `tableResizePreview`: no longer passed into `createGridRendererInputFromSession`; the grid runtime owns this drag preview state, creates the table-resize drag controller, and commits through `session.resizeTable(...)`.
- `resizePreview`: no longer owned by `useGridResize` or a dedicated React subscription. The grid runtime owns header resize drag preview state, converts it into `sheetOverlayModel.resizePreview`, and React renders the guide/badge from the normal sheet-overlay model.
- header autofit and auto-expanded rows: no longer owned by React hooks. Runtime resolves selected resize targets, measures cell text through a renderer measurement host, commits autofit sizes through session, and keeps the auto-expanded row base-height map internally.

With these checks, the renderer input migration is closed on the production
path. Future work should treat React-derived frame input as a regression unless
it is an explicit non-session renderer test or caller.

## Overlay/View-Model Contract

The output side has converged for the current production surface:

```text
renderer/session input
  -> renderer derives frame model
  -> renderer derives semantic overlay/UI view models
  -> React renders DOM overlays from renderer output
```

React should render DOM elements because browser inputs, buttons, menus, and focus still live in the DOM. But React should not decide where they belong, whether they should exist, or what spreadsheet entity they represent.

View models may carry semantic command descriptors created by session. React should own DOM mechanics.

Good:

```ts
{
  kind: "tableTotalPicker",
  commands: {
    createSetTotalCommand: (fn) => ({
      kind: "setTableColumnTotal",
      tableId,
      columnIndex,
      totalFunction: fn,
    }),
  },
}
```

React wiring should be mechanical:

```tsx
onChange={(fn) => dispatchTableTotalRowCommand(model.commands.createSetTotalCommand(fn))}
```

React should still handle DOM-only details such as refs, stopping propagation, menu keyboard navigation, and focus restoration.

Command descriptors avoid renderer view models closing over app objects while keeping React out of spreadsheet rules.

### Closed Production Areas

- `sheetOverlays` is no longer passed into `createGridRendererInputFromSession(...)`; the lower-level `createGridRendererInput(...)` still has a direct sheet-overlay input for non-session callers/tests, but that input now mirrors the renderer output shape with `cellEditor`, `filterHeader`, and `tableTotalRow` groups.
- Filter header overlay now arrives as one renderer-owned `sheetOverlayModel.filterHeader` view model: buttons, active menu anchor, menu read model, and command model. Renderer/session owns button placement, active menu source, and open/close/toggle command semantics. React still owns localized button labels, DOM menu rendering, menu collision positioning, refs, focus return, and hidden-menu cleanup.
- Table total picker trigger is renderer-produced from the table model. The trigger placement is renderer-owned, and its semantic `createSetTotalCommand` descriptor comes from session through the renderer-session input. React still owns the dropdown's open state, DOM menu positioning/collision behavior, labels, focus, and outside-click/Escape handling.
- In-cell editor grid placement/style and formula assist read models now arrive as `sheetOverlayModel.cellEditor`. Renderer/session owns visible editor source, merge bounds, effective cell style, sheet rect, frozen/scroll placement, text metrics, formula autocomplete/signature results, active assist indices, argument separator, formula reference text segments, and formula assist keyboard navigation/apply/dismiss behavior. The active autocomplete/signature indices live only in session state now; they are no longer mirrored into the Zustand app snapshot. React still owns the actual textarea, DOM focus, selection syncing, content measurement, autocomplete/signature DOM rendering, hover/click DOM events, key event forwarding, and edit value event wiring.
- Formula bar/editor formula assist now reads `session.getFormulaAssistModel()`, formula argument separators, and formula-bar display values through UI-local editor/model hooks (`spreadsheet-editor-actions.ts`, `use-formula-bar-model.ts`, and `use-cell-editor-model.ts`). React still owns formula-bar DOM focus, textarea selection sync, menu rendering, and display-language input, but formula assist no longer lives on the broad Zustand store API and React no longer derives autocomplete/signature results, active option indices, or assist keyboard behavior through app selectors/actions. The old `formula-editor-selectors.ts` file is gone, and the old store-side formula/editor bridge modules are gone.
- Formula-reference insertion is no longer exposed through the broad Zustand store API. Runtime/interaction call session directly for formula-mode checks, reference insertion/extension/movement, and finishing reference picks; the only remaining React-side formula-mode read is the narrow cell-editor blur helper.
- Editor key handling and core editor mutations are no longer exposed through the broad Zustand store API. Formula bar and in-cell editor DOM events forward through the UI-local editor command service, which dispatches session-owned `SpreadsheetEditorCommand` descriptors for start editing, edit value updates, editor selection sync, commit, formula-assist hover/apply/key handling, and double-click entry. React still owns DOM focus and browser selection synchronization.
- The broad editing action factory is gone. Formula-bar name-box display and create-table initial range labels now use UI-local focused models instead of being exposed as Zustand store helpers.
- Create-table dialog submit now dispatches a session-owned `SpreadsheetCreateTableCommand` descriptor through the focused create-table model, and the dialog reads its initial range through a focused runtime-backed subscription. The broad Zustand store no longer exposes `createTableFromReference(...)` for the dialog or test setup; React still owns dialog open/close, range draft text, header checkbox state, and error rendering.
- Formula-bar name-box display, reference/name navigation, and named-range creation now use a focused name-box model. The broad Zustand store no longer exposes `defineNamedRange(...)`.
- Go To dialog commands and named-range name sorting now use a focused Go To model with session-owned `SpreadsheetGoToCommand` descriptors and a focused runtime-backed subscription. The broad Zustand store no longer exposes `goTo(...)` or `goToSpecial(...)`; React still owns dialog open/close, text drafts, special-selection drafts, and error rendering. The formula-bar name box now dispatches `SpreadsheetNameBoxCommand`, so session owns the "navigate or define named range" decision while React only keeps the draft/invalid/focus behavior.
- Find/replace dialog operations now dispatch typed `SpreadsheetFindDialogCommand` descriptors. Session owns selection-changing find/replace behavior and clipboard overlay dismissal, while React keeps dialog mode, draft text, option controls, focus restoration, and result/error rendering.
- Find/Replace dialog commands now use a focused Find dialog model. The broad Zustand store no longer exposes `findAll(...)`, `findNext(...)`, `replaceMatch(...)`, `replaceNext(...)`, `replaceAll(...)`, or `selectFindMatch(...)`.
- Sheet-tab commands now use session-owned `SpreadsheetSheetTabCommand` descriptors through a focused sheet tabs model and a focused runtime-backed subscription. The broad Zustand store no longer exposes `addSheet(...)`, `removeSheet(...)`, `renameSheet(...)`, or `setActiveSheet(...)`; React still owns rename draft state and delete confirmation.
- Toolbar clear options, primary command, availability, and command descriptors are now session-owned through the toolbar actions read model. The UI toolbar hook dispatches `SpreadsheetToolbarClearCommand` descriptors and only adds focus return. The broad Zustand store no longer exposes `clearSelectedCells(...)`, `clearSelectedFormatting(...)`, or `clearSelectedAll(...)`.
- Toolbar merge/split primary state, menu options, availability, and command descriptors are now session-owned through the toolbar actions read model. The UI toolbar hook dispatches `SpreadsheetToolbarMergeCommand` descriptors and only adds focus return. The broad Zustand store no longer exposes `mergeSelectedCells(...)`, `mergeSelectedCellsHorizontally(...)`, `mergeSelectedCellsVertically(...)`, or `splitSelectedCells(...)`.
- Toolbar border commands now use session-owned `SpreadsheetToolbarBorderCommand` descriptors through the focused toolbar formatting model. The broad Zustand store no longer exposes `setNextBorderColor(...)`, `setNextBorderWidth(...)`, `setNextBorderLineStyle(...)`, or `applyBorderPreset(...)`; the toolbar formatting hook now subscribes through a focused runtime-backed toolbar model and only adds focus return for applying a border preset.
- Toolbar history commands now use a focused toolbar history model. The broad Zustand store no longer exposes `undo(...)` or `redo(...)`.
- Toolbar freeze-pane options and command descriptors are now session-owned through the toolbar actions read model. The UI toolbar hook dispatches `SpreadsheetToolbarFreezePaneCommand` descriptors and only adds focus return. The broad Zustand store no longer exposes `freezeTopRow(...)`, `freezeFirstColumn(...)`, `freezePanesAtActiveCell(...)`, or `unfreezePanes(...)`.
- Toolbar selected-cell formatting now uses a focused toolbar formatting model. Text-style, alignment, wrapping, font/color commits, and display-format command descriptors are session-owned through the toolbar formatting read model; the UI toolbar hook dispatches `SpreadsheetToolbarFormattingCommand` descriptors and only adds focus return. The broad Zustand store no longer exposes `formatSelectedCells(...)`; picker/modal drafts and custom-color remembering still stay in focused app-side toolbar glue where React owns the transient UI input.
- Toolbar action and formatting read models are now session-owned through `session.getToolbarActionsViewModel()` and `session.getToolbarFormattingViewModel()`. UI-local toolbar hooks add `displayLanguage`, because display language is UI chrome state, and wrap commands for DOM focus return. Browser clipboard mechanics live in the UI history/clipboard hook. The toolbar action, formatting, and history/clipboard hooks now use focused external model subscriptions instead of subscribing to the whole Zustand snapshot.
- Toolbar range-filter primary state, availability, and command descriptors are now session-owned through the toolbar actions read model. The UI toolbar hook dispatches `SpreadsheetToolbarFilterCommand` descriptors and only adds focus return. The broad Zustand store no longer exposes `canCreateRangeFilter(...)`, `createRangeFilterFromSelection(...)`, `canClearRangeFilters(...)`, or `clearRangeFilters(...)`.
- Toolbar copy/cut/paste and Paste Special now use UI-local browser clipboard glue plus session clipboard methods. The broad Zustand store no longer exposes copy/cut/paste, paste-special, or clipboard payload helper commands; toolbar and context-menu browser clipboard glue call session through focused UI hooks instead.
- Toolbar table commands now use a focused toolbar table model. Table style option state, availability, convert-to-range, rename, sort, remove-duplicates, and command descriptors are session-owned through the toolbar actions read model; the UI toolbar hook dispatches `SpreadsheetToolbarTableCommand` descriptors and only adds focus return. The broad Zustand store no longer exposes `renameTable(...)`, `removeTable(...)`, `removeTableDuplicates(...)`, `sortTableByColumns(...)`, `setTableTotalRow(...)`, or `setTableStyleOptions(...)`; React still owns table dialog/modal open state and form drafts.
- Cell, selection, table-structure, clipboard, editor, toolbar, sheet, dialog, and conditional-format test/setup helpers now live in `apps/msheet/src/test-utils/spreadsheet-test-commands.ts`, outside production architecture. Production grid resizing, selection, structure, and table-total paths flow through renderer/session APIs. Table resize and total-column mutation dispatch session-owned `SpreadsheetTableStructureCommand` descriptors, with React/app only adding focus return where needed. The broad Zustand store no longer exposes `setCellInput(...)`, date-order writes, named-range selection, active selection mutation, table resize, table total-column mutation, or `getActiveSheet(...)`/`getCellData(...)` helpers; it is now a read snapshot plus display-language mirror.
- Toolbar spreadsheet settings are folded into the UI-local toolbar actions hook. The broad Zustand store no longer exposes `setSettings(...)`.
- Display-language updates now use a focused UI display-language model. The broad Zustand store no longer exposes `setDisplayLanguage(...)`; it still mirrors `displayLanguage` read state for UI subscriptions, and display language remains outside session/engine persistence.
- Custom-color remembering is handled inside the toolbar formatting and conditional-format rule command UI hooks. The broad Zustand store no longer exposes `rememberCustomColor(...)`; custom-color palette reads now flow through focused runtime-backed toolbar and conditional-format panel view models.
- Conditional-format rule commands now use session-owned `SpreadsheetConditionalFormatRuleCommand` descriptors through UI-local conditional-format hooks. The broad Zustand store no longer exposes add/update/duplicate/delete/clear/move conditional-format rule commands. Conditional-format panel and selection read models are now session-owned through `session.getConditionalFormatPanelViewModel()` and `session.getConditionalFormatSelectionViewModel(...)`; the panel model uses a focused runtime-backed subscription. Conditional-format reference highlights use `SpreadsheetReferenceHighlightCommand` descriptors; React still owns panel DOM state, form drafts, focus, and reference input refs.
- Row/column structure setup helpers now live in test utilities. The broad Zustand store no longer exposes row/column resize, hide/show, insert/delete, or table row/column structure commands; production grid resizing and context-menu structure commands already flow through renderer/session descriptors.
- Grid key handling is no longer exposed through the broad Zustand store API. The renderer session adapter calls the interaction controller directly; the controller now owns the clipboard-overlay preservation rules for navigation keys.
- Grid focus return and editor double-click helpers are no longer exposed through the broad Zustand store API. React uses narrow focus/editor UI glue, while renderer/runtime already calls interaction/session directly for pointer capture, pointer movement, pointer release, focus, and double-click entry.
- Grid context-menu availability, semantic sections/items, and command execution are session-owned; React now maps that tree to labels/icons/DOM, while DOM positioning/open state and browser clipboard access still belong to React.
- The old non-overlay toolbar store bridge objects are gone. Spreadsheet toolbar command descriptors for editor/formula, history/clipboard, clear, filter, freeze, merge, border, formatting, settings, custom colors, and table controls are session-owned, and UI hooks add only host behavior such as focus return, browser clipboard access, display-language composition, and transient picker/modal state.
- Production app-side feature hooks now consume the current runtime through explicit binding modules instead of importing `engine`/`session`/`interaction` globals directly. Keep that boundary narrow: new spreadsheet behavior should still be expressed as session read models or command descriptors rather than app-side store models.
- Browser-owned placement/visibility decisions remain in React where they depend
  on actual DOM measurement, focus, outside-click handling, keyboard menu
  behavior, transient drafts, or browser clipboard APIs.

## Final Bridge Audit

Read this section as the intentional app-boundary inventory after the current
production migration, not as a list of open migration blockers. The remaining
app-side glue is legitimate only when it owns DOM, browser APIs, transient
drafts, display-language state, or the runtime composition boundary. New
spreadsheet behavior should still move through session/renderer read models and
command descriptors.

### Runtime and Store Spine

- `apps/msheet/src/store/spreadsheet-runtime.ts`: app composition root for the
  current workbook runtime. It creates the engine, session, interaction
  controller, persistence adapter, formula-pack hydration, runtime id, and
  invalidation subscription. Keep this app-side. Feature modules should consume
  focused runtime-backed models instead of importing mutable
  `engine`/`session`/`interaction` globals directly.
- `apps/msheet/src/store/spreadsheet-store.ts` and
  `apps/msheet/src/store/spreadsheet-store-types.ts`: Zustand snapshot bridge.
  This should remain a read mirror plus `displayLanguage`, not regain
  spreadsheet behavior.
- `apps/msheet/src/store/grid-renderer-runtime-binding.ts`,
  `apps/msheet/src/ui/use-grid-controller.ts`, and
  `apps/msheet/src/ui/use-grid-runtime.ts`: composition boundary between React
  hosts and renderer runtime. Keep this shape. It is the accepted place where
  React binds the current session, interaction controller, invalidation source,
  root element, canvas element, browser event targets, and paint cache key.
- `apps/msheet/src/ui/spreadsheet-ui-session.ts`: app-side type/export barrel
  over `@msheet/session`. It is not an ownership problem by itself. Splitting it
  can wait unless it starts hiding behavior or circular dependencies.

### Completed Host-Shell Cleanup

The old production store feature modules and `use-*-store-bridge` hooks have
been deleted. `apps/msheet/src/store` is now intentionally limited to:

- `spreadsheet-runtime.ts`, `spreadsheet-store.ts`, and
  `spreadsheet-store-types.ts` for runtime composition and snapshot mirroring
- `spreadsheet-session-runtime-binding.ts` and
  `grid-renderer-runtime-binding.ts` for explicit current-runtime bindings
- `persistence.ts`, `display-language-model.ts`,
  `display-language-persistence.ts`, and `grid-focus-model.ts` for host-side
  persistence, UI chrome state, and DOM focus glue

Production feature UI now talks to session/renderer through UI-local hooks such
as `use-toolbar-actions-model.ts`, `use-toolbar-formatting-model.ts`,
`use-toolbar-history-clipboard-model.ts`, `use-create-table-dialog-model.ts`,
`use-find-dialog-model.ts`, `use-go-to-dialog-model.ts`,
`use-sheet-tabs-model.ts`, `use-formula-bar-model.ts`,
`use-cell-editor-model.ts`, and the conditional-format `use-*-model.ts` hooks.
These hooks should stay thin: they may add host behavior such as browser
clipboard access, DOM focus return, display-language composition, and transient
draft wiring, but spreadsheet meaning should remain in session read models and
command descriptors.

### Command Descriptor Rule

Spreadsheet meaning should cross React boundaries as plain command descriptors.
React may create a descriptor from user input and dispatch it, but the target,
availability, validation, and mutation semantics belong in session/workbook, or
in renderer when geometry and hit testing are part of the answer.

Callbacks are allowed at the app boundary only for host/runtime mechanics:
open, close, toggle, focus, blur, measure, position, scroll, capture, release,
browser clipboard read/write, and transient draft updates. New session/renderer
models should prefer `commands` fields over `actions` for spreadsheet
mutations. The boundary checker catches the highest-risk regressions: direct
app-side settings/custom-color/history/clipboard/editor/reference-highlight
session mutations, `actions` fields in session/renderer model surfaces,
test-command imports from production code, and new production store files
outside the allowlist.

### Current Command Audit

Green descriptor crossings:

- Grid context menus, filter-header menus, table-total overlays, sheet tabs,
  create-table, find/go-to/name-box, toolbar formatting/border/clear/filter/
  freeze/merge/settings/table/history/clipboard, conditional-format rule
  commands, conditional-format reference highlights, and editor/formula commands.

Allowed host-side callbacks:

- Menu open/close/toggle, DOM focus restoration, DOM selection sync, overlay
  measurement/placement, pointer capture/release, browser clipboard reads and
  writes, display-language state, textareas, and transient dialog/form drafts.

Remaining reviewed direct session calls from app hooks are read-only semantic
queries or focused dispatch bridges: read models, formatting/parsing helpers,
formula display/assist reads, selection subscriptions, `copySelectionAsTSV()`
for browser clipboard export after a session copy/cut command, and
`dismissClipboardOverlay()` in host glue that changes UI chrome or forwards an
interaction-owned editor key.

Test/setup helpers that used to live as product-facing store modules now live in
`apps/msheet/src/test-utils/spreadsheet-test-commands.ts`. Production code must
not import that file. The boundary checker enforces both this test-util rule and
an allowlist for `apps/msheet/src/store`, so reintroducing `src/store/foo-model.ts`
or importing test commands into production should fail `npm run check`.

### Final Bridge Audit Status

The 2026-05-20 closeout audit reconfirmed the remaining app-side glue is
intentional:

- Production `useSpreadsheetStore(...)` subscriptions are limited to
  `runtimeId` in `use-grid-controller.ts` and `displayLanguage` in `ui-i18n.ts`.
- `apps/msheet/src/store` remains limited to runtime composition, explicit
  runtime bindings, persistence, display-language state, grid focus, and the
  Zustand snapshot mirror.
- Browser clipboard glue lives in app UI files such as `clipboard-commands.ts`,
  `use-toolbar-history-clipboard-model.ts`, `toolbar-history-clipboard-section.tsx`,
  and `use-grid-context-menu-actions.ts`. Session keeps clipboard semantics and
  payload state; renderer runtime handles event-shaped clipboard plumbing without
  browser clipboard APIs.
- DOM focus and textarea mechanics remain app/host behavior: `grid-focus-model.ts`,
  `use-grid-focus-return.ts`, `FormulaBar.tsx`, `CellEditor.tsx`,
  `use-formula-bar-selection-sync.ts`, and `use-cell-editor-selection-sync.ts`
  own focus calls, textarea refs, browser selections, and selection-range sync.
  Session receives selection offsets through command descriptors rather than DOM
  nodes.
- Menu positioning that depends on actual browser measurement stays app-side in
  `overlay-menu-position.ts`, `use-filter-header-menu-position.ts`,
  `use-grid-context-menu-position.ts`,
  `use-grid-context-menu-submenu-position.ts`, `use-floating-overlay-layout.ts`,
  `TableTotalRowOverlay.tsx`, and picker/dropdown helpers. Renderer supplies the
  sheet target and anchor model; React clamps and measures real DOM.
- Transient drafts remain app-side for open dialogs, filter menus, toolbar
  pickers/modals, table rename/sort/remove-duplicates panels, find/go-to
  dialogs, create-table range input, and conditional-format forms. Session
  supplies initial state, validation helpers, read models, and command
  descriptors where spreadsheet meaning is involved.
- `displayLanguage` remains UI chrome state in `display-language-model.ts`,
  `display-language-persistence.ts`, `ui-i18n.ts`, and UI composition hooks. It
  is not a session/workbook setting and is not persisted in workbook data.

### Keep App-Side

These are not good candidates for session/renderer migration because they own
host behavior. They can be renamed or slimmed, but their responsibility stays in
`apps/msheet`.

- Browser clipboard glue:
  `apps/msheet/src/ui/clipboard-commands.ts`,
  `apps/msheet/src/ui/use-toolbar-history-clipboard-model.ts`, and
  `apps/msheet/src/ui/use-grid-context-menu-actions.ts`. Session owns clipboard
  semantics; the app owns `navigator.clipboard` reads/writes and paste fallback.
- DOM focus glue:
  `grid-focus-model.ts` and `use-grid-focus-return.ts`. Interaction owns
  semantic focus; React still restores browser focus to actual elements.
- Display language and UI persistence:
  `display-language-model.ts`, `display-language-persistence.ts`, and
  `ui-i18n.ts`. `displayLanguage` remains app chrome state and stays out of
  session/workbook persistence.
- Editor and formula-bar DOM bridges:
  `spreadsheet-editor-actions.ts`, `use-cell-editor-model.ts`, and
  `use-formula-bar-model.ts`. Session/interaction own editing semantics; React
  owns textareas, DOM selection sync, focus, and display-language inputs.
- Conditional-format form and reference-input bridge:
  `conditional-format-session-bridge.ts`,
  `use-conditional-format-session-model.ts`, and the conditional-format rule
  form/draft files. The panel form drafts and reference input DOM state are
  app-side. The helper bundle should shrink only when the panel consumes a
  cleaner session service directly.
- Toolbar app glue:
  `use-toolbar-actions-model.ts`, `use-toolbar-formatting-model.ts`, and
  `use-toolbar-history-clipboard-model.ts`. Session already owns the command
  descriptors and read models. The app keeps settings modal drafts,
  display-language controls, color-picker memory, browser clipboard access, and
  focus return.

### Broad Store Subscriptions Still Visible

The production app no longer has broad bridge-hook subscriptions to
`useSpreadsheetStore`. The remaining production `useSpreadsheetStore` selectors
are intentional:

- `use-grid-controller.ts` reads `runtimeId` so the React host can recreate the
  renderer runtime when the workbook runtime is replaced.
- `ui-i18n.ts` reads `displayLanguage`, which is app chrome state and must stay
  outside session/workbook persistence.

The sheet-tabs, Go To, create-table, and conditional-format panel hooks now
subscribe through focused runtime-backed model subscriptions. Keep this shape
unless a feature change needs a more explicit session/renderer read model.
Avoid doing a general "inject runtime everywhere" cleanup; the closeout target
is keeping each boundary honest and small.

### Suggested Order

1. Keep the store allowlist and test-util import guard current in
   `scripts/check-package-boundaries.mjs`. Any new store file should be treated
   as an architecture decision, not incidental feature glue.
2. When adding spreadsheet behavior, start in session/workbook/renderer and
   expose a read model or command descriptor. UI hooks may compose host-only
   behavior, but should not become a second spreadsheet API.
3. Continue shrinking UI hooks only when the surrounding feature changes. The
   goal is not generic runtime injection; it is keeping each boundary honest and
   small.

### Target Overlay/View-Model Shape

The current overlay contract is intentionally grouped instead of flattened into
a generic overlay array:

```ts
sheetOverlayModel = {
  cellEditor,
  filterHeader,
  tableTotalRow,
  resizePreview,
}
contextMenu
```

This overlay contract is closed for the current production set. Renderable
overlay view models expose a stable `kind`, stable `id`, target identity where
there is a sheet entity target, renderer-owned placement/anchor data, and
semantic command descriptors where spreadsheet mutation is possible.

Examples:

```text
sheetOverlayModel.filterHeader.kind === "filter-header-overlay"
sheetOverlayModel.tableTotalRow.kind === "table-total-row-picker"
sheetOverlayModel.resizePreview.kind === "resize-preview"
contextMenu.kind === "grid-context-menu"
```

React should not recompute sheet coordinates, table membership, frozen pane placement, or action meaning.

### Future Overlay Contract

Future overlays must follow the closed production contract before React renders
them. Keep the DOM-overlay inventory current as new overlay families are added.

Current production inventory:

| Overlay or floating grid UI | Target identity and meaning | Placement and visibility | Spreadsheet command path | React-only mechanics |
| --- | --- | --- | --- | --- |
| Filter header buttons and menu | Session provides range/table filter targets, column labels, active criteria, sort state, filter menu data, and filter command descriptors. | Renderer derives visible buttons, pane-aware button rects, active menu anchor, and hidden/scrolled/frozen visibility. | React dispatches the session-owned filter command descriptors through the renderer command model. | Button DOM, localized labels, menu refs, focus return, outside-menu cleanup, keyboard navigation, and viewport collision positioning. |
| Table total row picker/dropdown | Session/workbook owns the active table, total row semantics, current total function, and set-total command descriptor. | Renderer derives whether the active cell is in a visible total row and computes the pane-aware picker rect. | React dispatches `setTableColumnTotal` descriptors from `model.commands`. | Dropdown open state, labels, refs, outside click/Escape handling, and DOM collision positioning. |
| In-cell editor | Session owns editing sheet/cell, merged bounds, edit value, formula assist state, reference text segments, and editor/formula command descriptors. | Renderer derives the editor source, cell bounds, text style, cell metrics, and frozen/scroll-aware editor rect. | Editor DOM events forward session-owned editor/formula commands through UI-local command glue. | Textarea ref, focus, browser selection sync, content measurement, resize-to-content, and key event forwarding. |
| Formula assist autocomplete and signature help | Session owns autocomplete/signature results, active indices, argument separators, and apply/hover/key semantics. | The assist belongs to the renderer-owned cell editor view model; popup collision is DOM measurement because it follows the live textarea size. | React forwards hover/select to session-owned formula command descriptors. | Portal rendering, menu scroll-to-active, live textarea measurement, display-language labels, and collision positioning. |
| Grid context menu | Renderer hit testing identifies cell/row/column targets; session owns selection preparation, semantic menu sections, availability, and command descriptors. | Runtime owns open/close state and viewport anchor point; React only clamps the menu to the browser viewport. | React dispatches session-owned context-menu command descriptors, adding browser clipboard glue where required. | Portal DOM, labels/icons, submenu keyboard/hover mechanics, outside click/Escape dismissal, and browser clipboard read/write. |
| Header resize preview | Session/workbook owns row/column size commits. | Runtime owns drag state; renderer publishes `sheetOverlayModel.resizePreview` with fixed guide/badge geometry. | Runtime commits through `session.setColumnWidth(...)` or `session.setRowHeight(...)`. | React renders the fixed guide and badge mechanically. |
| Fill handle and autofill preview | Session owns selection, spill anchor, autofill plan, and commit semantics. | Renderer owns fill handle hit geometry and canvas preview/selection overlay placement. | Runtime commits through session autofill APIs. | Browser pointer capture/release only. |
| Table resize handle and preview | Session/workbook owns table resize semantics. | Renderer owns active-table handle hit geometry and canvas preview placement. | Runtime commits through `session.resizeTable(...)`. | Browser pointer capture/release only. |
| Clipboard overlay | Session owns clipboard source, mode, and overlay visibility. | Renderer derives the canvas overlay frame and label across panes. | Clipboard commands are session-owned; browser clipboard read/write stays app-side. | Browser clipboard access and root keyboard event defaults. |
| Formula and conditional-format reference highlights | Session owns the active reference highlight source and turns formula/conditional-format inputs into semantic reference ranges. | Renderer derives dashed canvas highlight frames with pane-aware geometry and active-sheet visibility. | React uses `SpreadsheetReferenceHighlightCommand` descriptors to set/clear non-editor highlight sources. | Conditional-format form refs, focus, and transient input selection state. |
| Future quick/table buttons or sheet-entity menus | Session/workbook must own the target entity and command descriptors. | Renderer must introduce a grouped view model with target identity, visibility, and pane-aware placement before React renders it. | Prefer command descriptors under `commands`. | DOM refs, focus, keyboard menu behavior, collision positioning, and transient drafts only. |

For each new overlay, define the semantic renderer-owned view model first.

The closed contract for each new renderable overlay model is:

- stable `kind`
- stable `id`
- spreadsheet target identity, such as table id, column id, cell/range, filter target
- renderer-owned placement/size
- visibility state
- required host callbacks or command descriptors
- minimal display/menu data needed by React

Do not flatten the grouped sheet overlay model unless a future renderer feature
needs generic overlay ordering/composition enough to justify that churn.

Move overlay derivation into renderer vertical slices.

Prefer vertical slices where input and output move together. Example:

```text
table/session state
  -> renderer derives table total picker view model
  -> React renders picker from renderer output
```

Avoid moving only the output while the input still depends on a React-derived source; that causes circular-feeling progress.

Replace `sheetOverlays` input with renderer output. Done for `createGridRendererInputFromSession(...)`.

This milestone is complete on the session-backed path. The direct renderer input has also been normalized so its `sheetOverlays` input mirrors the renderer output groups.

Keep action handling normalized.

Prefer command descriptors where useful, so React dispatches a renderer/session command instead of owning spreadsheet meaning.

Current command descriptor meanings:

- set this table total function
- apply this filter/sort command
- run this grid context-menu command

Acceptable DOM/runtime callback meanings:

- open, close, or toggle this renderer overlay
- commit/cancel this renderer-owned interaction

Avoid callbacks that require React to:

- recompute table/filter/selection meaning
- recompute sheet-entity overlay placement
- inspect frozen/scrolled pane geometry
- know spreadsheet business rules beyond passing user intent through

Add tests per vertical slice.

Renderer tests should cover:

- model visibility
- target identity
- placement in frozen and scrolled panes
- hidden rows/columns
- table/filter edge cases

UI/webview tests should cover only integration risks, such as buttons appearing in the right place and invoking the intended command.

## Current Files To Know

- `packages/renderer/src/grid-renderer-session.ts`
  Renderer-owned derivation from session-shaped input.

- `apps/msheet/src/store/grid-renderer-runtime-binding.ts`
  Store-side boundary used by the grid runtime. It exposes the current session,
  interaction controller, and runtime invalidation source without a proxy.

- `packages/renderer/src/grid-runtime.ts`
  Runtime owner for root/canvas mounting, viewport-size attachment, session-to-renderer updates, viewport/scroll state, renderer-model refreshes, post-model host/focus/active-cell sync, interaction assembly, keyboard/clipboard root events, runtime-owned drag previews, and synchronous runtime model notification flushes after session invalidation.

- `apps/msheet/src/ui/use-grid-controller.ts`
  App boundary that passes the store runtime binding into runtime and renders the runtime output models. Root element attachment, viewport-size attachment, store-wide grid invalidation, sheet-size lookup, layout derivation, post-model sync, interaction handler creation, active-cell scroll sync, keyboard/clipboard handling, semantic grid/editor focus, browser editor-focus restoration, in-cell editor placement/style derivation, edit-focus sync, and root-system composition are renderer-owned.

- `packages/renderer/src/cell-editor-overlay-view-model.ts`
  Renderer-owned in-cell editor overlay model: visible editing source, target bounds, pane-aware rect, cell metrics, text style, formula assist results, active assist indices, argument separator, and reference text segments. React renders the textarea/menus and owns DOM-only measurement/focus.

- `apps/msheet/src/ui/use-conditional-format-reference-editing.ts`
  Current source of conditional-format reference editing DOM/focus events.

- `packages/session/src/SpreadsheetSession.ts`
  Best home for semantic APIs needed by renderer.

- `packages/renderer/src/filter-header-overlay-view-model.ts`
  Renderer-owned filter header overlay view model for the closed production path.

- `packages/renderer/src/table-total-row-overlay-view-model.ts`
  Renderer-owned table total picker view model for the closed production path.

## Validation Baseline

Final migration closeout uses this baseline:

```bash
npm run check
npm --workspace @msheet/session run build
npm --workspace @msheet/renderer run build
npm --workspace @msheet/app run build
npm --workspace @msheet/session run test
npm --workspace @msheet/renderer run test
npm --workspace @msheet/app run test
bun test apps/msheet/tests/webview/grid.test.ts
git diff --check
```

The closeout audit also uses targeted source checks when the ledger changes:

```bash
rg -n "createGridRendererInputFromSession\\(|bindSessionRuntime\\(|updateSessionFrame\\(|sheetOverlays|gridRendererSession" apps/msheet/src packages/renderer/src docs/renderer-session-handoff.md
```

Also search the docs/app/session/renderer sources for stale migration wording
before declaring the handoff closed.

For any session behavior changes, add or update session/headless tests. For renderer derivation changes, keep `packages/renderer/src/__tests__/grid-renderer-session.test.ts` and `packages/renderer/src/__tests__/grid-runtime.test.ts` covering the boundary. For visual grid risk, use the repo-local Bun WebView checks.

## Guardrails

- Do not reintroduce React-side renderer derivation under a friendlier name.
- Do not use DOM focus as a spreadsheet derivation source. Runtime may capture browser active-element state only for DOM focus restoration, such as returning focus to an editor input after formula-reference picking.
- Use semantic state names: "active reference highlights" is better than "conditional format input refs" at the renderer boundary.
- Treat renderer output view models as semantic contracts, not CSS positioning helpers.
- Let view models own semantic actions; let React own DOM mechanics.
- Prefer vertical slices that migrate related input and output together.
- Keep `displayLanguage` out of session/engine persistence; it is app chrome localization.
- Keep `locale`, `functionLanguage`, and number/date formatting settings separate.
