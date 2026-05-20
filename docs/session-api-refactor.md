I’d aim for **`SpreadsheetSession` as a semantic facade with feature facets**, not one giant class where every spreadsheet operation sits at the same level.

Not “final API” in the publishing sense, but the north star:

```ts
const session = createSpreadsheetSession({ workbook });

session.subscribe(listener);
session.getSnapshot();

session.selection.getModel();
session.selection.execute(command);

session.editor.getModel();
session.editor.execute(command);

session.toolbar.getActionsModel();
session.toolbar.getFormattingModel();
session.toolbar.execute(command);

session.filters.getHeaderModels(viewport);
session.filters.getMenuModel(source);
session.filters.execute(command);

session.conditionalFormats.getPanelModel();
session.conditionalFormats.execute(command);

session.tables.getActiveTableModel();
session.tables.execute(command);

session.sheets.getTabsModel();
session.sheets.execute(command);

session.clipboard.copy();
session.clipboard.pasteText(text);
session.clipboard.getOverlayModel();
```

The key shape: **facets own semantic spreadsheet workflows; `SpreadsheetSession` owns composition and shared state.**

**What Session Should Be**
`@msheet/session` should be the headless “spreadsheet application model” over workbook. It owns:

- active sheet
- selection
- editing state
- formula assist
- clipboard/session history
- semantic commands
- UI-facing read models
- command availability
- reference highlights
- active table/filter/conditional-format workflows

It should not own:

- pixels
- DOM focus
- browser clipboard APIs
- React state
- canvas runtime state
- menu collision positioning
- localization display strings

So: `workbook` answers “what document data exists?”; `session` answers “what does the user mean and what commands are currently valid?”

**The Ideal API Pattern**
Every feature facet should converge on this pattern:

```ts
type FeatureApi = {
  getModel(): FeatureReadModel;
  execute(command: FeatureCommand): FeatureCommandResult;
  dispatch(command: unknown): FeatureCommandResult;
};
```

Where:

- `getModel()` gives a semantic read model.
- `execute()` handles typed internal/consumer commands.
- `dispatch()` is useful at React/renderer boundaries where commands are plain descriptors.
- command results are explicit, not just `boolean`, when callers need reason codes.

**The Smell To Avoid**
The current [SpreadsheetSession.ts](/Users/yelouafi/cod/demos/msheet/packages/session/src/SpreadsheetSession.ts) is powerful, but the smell is that direct methods like `renameTable`, `clearSelectedAll`, `setFormulaAutocompleteIndex`, `goTo`, `pasteSpecial`, `freezeTopRow`, etc. all sit on the same surface.

Long term, I’d rather see:

```ts
session.tables.execute({ kind: "renameTable", tableId, name });
session.toolbar.execute({ kind: "clear", mode: "all" });
session.editor.execute({ kind: "setFormulaAutocompleteIndex", index });
session.goTo.execute({ kind: "goToReference", input });
```

The old direct methods can exist internally or during migration, but the “good shaped API” is faceted and command-oriented.

**My North Star**
`SpreadsheetSession` should become a small shell:

```ts
interface SpreadsheetSession {
  readonly workbook: WorkbookReader;
  readonly selection: SelectionSessionApi;
  readonly editor: EditorSessionApi;
  readonly clipboard: ClipboardSessionApi;
  readonly toolbar: ToolbarSessionApi;
  readonly filters: FilterSessionApi;
  readonly tables: TableSessionApi;
  readonly sheets: SheetSessionApi;
  readonly conditionalFormats: ConditionalFormatSessionApi;
  readonly find: FindSessionApi;
  readonly goTo: GoToSessionApi;
  readonly referenceHighlights: ReferenceHighlightSessionApi;

  getSnapshot(): SessionSnapshot;
  subscribe(listener: SessionListener): Unsubscribe;
  execute(command: SpreadsheetCommand): SpreadsheetCommandResult;
}
```

Still one session. But no longer one flat object with hundreds of public-looking methods.

**Current Migration Status**

Done:

- `conditionalFormats`: rule commands, panel/selection read models, range helpers, and command dispatch live in a session facet. Legacy `SpreadsheetSession` methods remain as compatibility wrappers during migration.
- `sheets`: sheet tab read model and add/remove/rename/activate commands live in a session facet exposed as `session.sheets`. The app sheet-tabs hook now consumes `session.sheets.getTabsModel()` and `session.sheets.dispatch(...)`.
- `clipboard`: copy/cut/paste/paste-special, clipboard payload, TSV serialization, and overlay read model live in a session facet exposed as `session.clipboard`. Legacy direct methods remain as wrappers for renderer/interaction compatibility.
- `toolbar`: action and formatting read models plus settings, custom color, history/clipboard, clear, filter, freeze-pane, merge, table, formatting, and border command dispatch are exposed through `session.toolbar`. Legacy direct methods remain as wrappers while lower-level toolbar implementation continues to be split.
- `referenceHighlights`: source state, command dispatch, and active highlight read model live in a session facet exposed as `session.referenceHighlights`. Legacy direct methods remain as wrappers for renderer compatibility.
- `goTo`: Go To dialog read model, Go To commands, Go To Special commands, recent targets, and name-box commit commands are exposed through `session.goTo`. Prefer `session.goTo.goTo("A1")` or `session.goTo.dispatch(...)`; the factory still returns a callable legacy wrapper for runtime compatibility.
- `find`: Find/replace query methods and Find dialog command dispatch are exposed through `session.find`. Legacy direct methods remain as wrappers for compatibility.
- `editor`: edit lifecycle commands, formula-assist state/read models, formula reference insertion, formula-bar display value, and editor command dispatch are exposed through `session.editor`. App editor/formula-bar actions and interaction intent handling now target the facet while direct session methods remain for compatibility.
- `filters`: range/table filter commands, filter-header read models, active header-menu source state, menu draft helpers, sort/filter criterion helpers, and toolbar filter command dispatch are exposed through `session.filters`. App test helpers and focused session tests now target the facet while direct methods remain for renderer and legacy compatibility.
- `tables`: Create Table dialog commands, create/resize/table-total commands, toolbar table commands, style options, duplicate removal, sorting, and active table row/column structural commands are exposed through `session.tables`. The Create Table dialog and app test helpers now target the facet while direct methods remain for renderer and legacy compatibility.
- `selection`: selection labels/read model, active-cell data, navigation, header/body/table selection commands, and autofill entry points are exposed through `session.selection`. App formula-bar name-box state, app test helpers, and interaction intent handling now target the facet while direct methods remain for renderer and legacy compatibility.

Next facets:

- Continue collapsing legacy direct methods behind the facets, with renderer protocol updates as a separate pass where geometry-facing compatibility still needs the flat methods.
