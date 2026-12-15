// @vitest-environment jsdom
// First opens of the lazily loaded workspace surfaces (workspace-surfaces.ts). The DOM setup file preloads them for
// every other test; each case here resets modules and holds the surface barrel behind a gate, so the workspace sees
// it unloaded: the slot shows its loading state first, then the surface, without remounting the grid.
import {act, cleanup, fireEvent, render, waitFor, within, type RenderResult} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import type {ComponentProps} from "react";

const viewport = {width: 800, height: 500, scrollLeft: 0, scrollTop: 0};
afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.doUnmock("../workspace-lazy-surfaces"); localStorage.clear();});

function mockCanvas() {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get: (target, key) => Reflect.get(target, key) ?? (() => {})});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
}

/** A fresh workspace module graph whose surface barrel loads only when `release` runs; the first `failures` loads fail. */
async function loadWorkspace({failures = 0} = {}) {
  vi.resetModules();
  let release!: () => void;
  const gate = new Promise<void>(done => {release = done;});
  const loads = {count: 0, failures};
  vi.doMock("../workspace-lazy-surfaces", async (importOriginal: () => Promise<unknown>) => {
    loads.count++;
    await gate;
    if (loads.failures > 0) {loads.failures--; throw new TypeError("Importing a module script failed.");}
    return importOriginal();
  });
  const [{WorkbookWorkspace}, {createWorkbookSession}, {WorkbookInteractionController}, helpers] = await Promise.all([
    import("../WorkbookWorkspace"), import("@msheet/session/runtime"), import("@msheet/interaction"), import("./workbook-toolbar-test-helpers")]);
  const session = createWorkbookSession({}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nJan\t10");
  act(() => {session.goTo("A1:B3");});
  const mount = (props: Partial<ComponentProps<typeof WorkbookWorkspace>> = {}) => render(<WorkbookWorkspace session={session}
    controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} onDisplayLanguageChange={() => {}}
    library={emptyLibrary} onNewWorkbook={() => {}} {...props} />);
  const dispose = async (view: RenderResult) => {await act(async () => {view.unmount(); controller.dispose(); session.dispose();});};
  return {session, controller, mount, dispose, release: async () => {await act(async () => {release();});}, loads, ...helpers};
}
type Loaded = Awaited<ReturnType<typeof loadWorkspace>>;

const emptyLibrary = {activeId: "active", list: async () => [], open: async () => {}, rename: async () => {}, duplicate: async () => {},
  remove: async () => {}, download: async () => {}, reloadSaved: async () => {}, saveAsNew: async () => {}};
const openFromFinder = (query: string, option: string) => {
  fireEvent.keyDown(document, {key: "/", altKey: true});
  const finder = within(document.body).getByRole("dialog", {name: "Command finder"});
  fireEvent.change(within(finder).getByTestId("command-finder-input"), {target: {value: query}});
  fireEvent.click(within(finder).getByRole("option", {name: new RegExp(option)}));
};
const pending = () => within(document.body).queryByTestId("lazy-surface-pending");
// Modal and full-screen loading states show their card after a short delay (input is swallowed from the start).
const findPending = () => within(document.body).findByTestId("lazy-surface-pending");
const FAILED_SETTINGS = "Couldn’t open Settings";

type SurfaceCase = [name: string, loading: string, open: (view: RenderResult, loaded: Loaded) => void, shown: (name: string) => Promise<HTMLElement>];
const findDialog = (name: string) => within(document.body).findByRole("dialog", {name});
const cases: SurfaceCase[] = [
  ["settings", "Loading Settings…", (view, {runAppMenuCommand}) => {runAppMenuCommand(view.container, "settings");}, () => findDialog("Global settings")],
  ["library", "Loading Workbooks…", (view, {runAppMenuCommand}) => {runAppMenuCommand(view.container, "file-workbooks");}, () => findDialog("Workbooks")],
  ["color themes", "Loading Workbook color themes…", () => openFromFinder("color themes", "Workbook color themes"), () => findDialog("Workbook color themes")],
  ["protection", "Loading Protect sheet…", (view, {runAppMenuCommand}) => {runAppMenuCommand(view.container, "protect-sheet");}, () => findDialog("Protect sheet · Sheet1")],
  ["note", "Loading Add note…", () => openFromFinder("add note", "Add note"), () => findDialog("Add note · A1")],
  ["remove duplicates", "Loading Remove duplicates…", (view, {runAppMenuCommand}) => {runAppMenuCommand(view.container, "remove-duplicates");}, () => findDialog("Remove duplicates")],
  ["text to columns", "Loading Text to columns…", (view, {runAppMenuCommand, session}) => {act(() => {session.goTo("A1:A3");}); runAppMenuCommand(view.container, "text-to-columns");}, () => findDialog("Text to columns")],
  ["create pivot", "Loading Create PivotTable…", (view, {runAppMenuCommand}) => {runAppMenuCommand(view.container, "insert-pivot-table");}, () => findDialog("Create PivotTable")],
  ["fill series", "Loading Fill series…", (view, {runAppMenuCommand}) => {runAppMenuCommand(view.container, "fill-series");}, () => findDialog("Fill series")],
  ["paste special", "Loading Paste special…", (view, {runAppMenuCommand, session}) => {act(() => {session.copySelection(); session.goTo("D4");}); runAppMenuCommand(view.container, "paste-special");}, () => findDialog("Paste special")],
  ["print preview", "Loading Print preview…", (view, {runAppMenuCommand}) => {runAppMenuCommand(view.container, "print");}, () => within(document.body).findByTestId("print-preview")],
];

it.each(cases)("shows the %s surface's loading state on first open, then the surface, in the same grid", async (_name, loading, open, shown) => {
  mockCanvas();
  const loaded = await loadWorkspace(), view = loaded.mount();
  try {
    const grid = view.getByTestId("workbook-grid");
    open(view, loaded);
    expect(within(document.body).getByTestId("lazy-surface-frame")).toBeTruthy();
    expect(pending()).toBeNull();
    const status = await findPending();
    expect([status.getAttribute("role"), status.getAttribute("aria-busy")]).toEqual(["status", "true"]);
    expect(status.textContent).toBe(loading);
    expect(within(document.body).queryAllByRole("dialog")).toHaveLength(0);
    expect(within(document.body).queryByTestId("print-preview")).toBeNull();
    await loaded.release();
    expect(await shown(loading)).toBeTruthy();
    await waitFor(() => expect(pending()).toBeNull());
    expect(view.getByTestId("workbook-grid")).toBe(grid);
    expect(loaded.loads.count).toBe(1);
  } finally {await loaded.dispose(view);}
});

const swallowCases = [
  ["settings", (view: RenderResult, {runAppMenuCommand}: Loaded) => {runAppMenuCommand(view.container, "settings");}, () => findDialog("Global settings")],
  ["print preview", (view: RenderResult) => {fireEvent.keyDown(view.getByTestId("workbook-grid"), {key: "p", ctrlKey: true});},
    () => within(document.body).findByTestId("print-preview")],
] as const;

it.each(swallowCases)("keeps input from the grid and workspace while %s loads, and Escape closes it before it mounts", async (_name, open, shown) => {
  mockCanvas();
  const onNewWorkbook = vi.fn(), pickFile = vi.spyOn(HTMLInputElement.prototype, "click").mockImplementation(() => {});
  const loaded = await loadWorkspace(), {session} = loaded;
  const view = loaded.mount({onNewWorkbook, onOpenFile: async () => {}});
  try {
    const grid = view.getByTestId("workbook-grid");
    act(() => {session.goTo("A1"); session.copySelection(); session.goTo("C1");});
    grid.focus();
    open(view, loaded);
    // Swallowed from the first moment, before the loading card shows.
    expect(within(document.body).getByTestId("lazy-surface-frame")).toBeTruthy();
    expect(pending()).toBeNull();
    const revision = session.snapshot().workbook.revision;
    // Each event is cancelled (the browser default too) and reaches no listener on the grid or the workspace.
    const reached: string[] = [];
    const record = (event: Event) => {reached.push(event.type);};
    const types = ["keydown", "keypress", "beforeinput", "paste", "cut", "drop"];
    for (const type of types) grid.addEventListener(type, record);
    const clipboardData = {getData: () => "pasted", setData: () => {}, types: ["text/plain"], items: [], files: []};
    expect([
      fireEvent.keyDown(grid, {key: "x"}), fireEvent.keyPress(grid, {key: "x", charCode: 120}),
      fireEvent.keyDown(grid, {key: "v", ctrlKey: true}), fireEvent.paste(grid, {clipboardData}), fireEvent.cut(grid, {clipboardData}),
      fireEvent.drop(grid, {dataTransfer: {files: [], types: [], getData: () => ""}}),
      grid.dispatchEvent(new InputEvent("beforeinput", {data: "x", inputType: "insertText", bubbles: true, cancelable: true})),
      fireEvent.keyDown(grid, {key: "n", ctrlKey: true}), fireEvent.keyDown(grid, {key: "o", ctrlKey: true}),
    ]).toEqual([false, false, false, false, false, false, false, false, false]);
    expect(reached).toEqual([]);
    await act(async () => {});
    expect(session.snapshot().editing).toBeNull();
    expect(session.snapshot().workbook.revision).toBe(revision);
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 2})).toBeUndefined();
    expect(onNewWorkbook).not.toHaveBeenCalled();
    expect(pickFile).not.toHaveBeenCalled();
    expect(document.activeElement).toBe(grid);
    expect((await findPending()).textContent).toMatch(/^Loading /);

    fireEvent.keyDown(grid, {key: "Escape"});
    expect(pending()).toBeNull();
    await loaded.release();
    await act(async () => {await new Promise(done => setTimeout(done, 400));});
    expect(within(document.body).queryAllByRole("dialog")).toHaveLength(0);
    expect(within(document.body).queryByTestId("print-preview")).toBeNull();
    expect(view.getByTestId("workbook-grid")).toBe(grid);
    // Closed: input reaches the grid again.
    expect(fireEvent.drop(grid, {dataTransfer: {files: [], types: [], getData: () => ""}})).toBe(true);
    expect(reached).toEqual(["drop"]);
    for (const type of types) grid.removeEventListener(type, record);

    // Loaded now: the next open mounts in the same render.
    open(view, loaded);
    expect(pending()).toBeNull();
    expect(await shown()).toBeTruthy();
  } finally {await loaded.dispose(view);}
});

const cancelCases = [
  ["settings", "modal", (view: RenderResult, {runAppMenuCommand}: Loaded) => {runAppMenuCommand(view.container, "settings");}],
  ["print preview", "fullscreen", (view: RenderResult, {runAppMenuCommand}: Loaded) => {runAppMenuCommand(view.container, "print");}],
] as const;

it.each(cancelCases)("closes %s from the Cancel button of its delayed loading state", async (name, kind, open) => {
  mockCanvas();
  const loaded = await loadWorkspace(), view = loaded.mount();
  try {
    const grid = view.getByTestId("workbook-grid");
    open(view, loaded);
    const frame = within(document.body).getByTestId("lazy-surface-frame");
    expect([frame.hasAttribute("data-visible"), within(frame).queryByRole("button")]).toEqual([false, null]);
    await waitFor(() => expect(frame.getAttribute("data-visible")).toBe("true"));
    const cancel = within(frame).getByTestId("lazy-surface-cancel");
    expect(cancel.textContent).toBe("CancelEsc");
    // A full-screen view loads in its own frame, titled like the view; a modal in a card.
    expect(within(frame).queryByRole("heading", {level: 2})?.textContent ?? null).toBe(kind === "fullscreen" ? "Print preview" : null);
    expect(within(frame).getByRole("status").textContent).toBe(name === "settings" ? "Loading Settings…" : "Loading Print preview…");
    cancel.focus();
    fireEvent.click(cancel);
    // Focus returns where closing the surface would put it, not to the page.
    expect(document.activeElement).toBe(grid);
    expect(within(document.body).queryByTestId("lazy-surface-frame")).toBeNull();
    await loaded.release();
    await act(async () => {await new Promise(done => setTimeout(done, 200));});
    expect(within(document.body).queryAllByRole("dialog")).toHaveLength(0);
    expect(within(document.body).queryByTestId("print-preview")).toBeNull();
    expect(view.getByTestId("workbook-grid")).toBe(grid);
    expect(fireEvent.drop(grid, {dataTransfer: {files: [], types: [], getData: () => ""}})).toBe(true);
  } finally {await loaded.dispose(view);}
});

it("still runs the swallowed shortcuts when no surface is loading", async () => {
  mockCanvas();
  const onNewWorkbook = vi.fn(), pickFile = vi.spyOn(HTMLInputElement.prototype, "click").mockImplementation(() => {});
  const loaded = await loadWorkspace(), view = loaded.mount({onNewWorkbook, onOpenFile: async () => {}});
  const session = () => loaded.session.snapshot();
  try {
    const grid = view.getByTestId("workbook-grid");
    grid.focus();
    fireEvent.keyDown(grid, {key: "o", ctrlKey: true});
    expect(pickFile).toHaveBeenCalledOnce();
    fireEvent.keyDown(grid, {key: "n", ctrlKey: true});
    await waitFor(() => expect(onNewWorkbook).toHaveBeenCalledOnce());
    fireEvent.keyDown(grid, {key: "x"});
    expect(session().editing).not.toBeNull();
  } finally {await loaded.dispose(view);}
});

it("shows a failed load with Retry and Close; Close returns focus to the grid and the next open loads again", async () => {
  mockCanvas();
  const loaded = await loadWorkspace({failures: 1}), view = loaded.mount();
  try {
    const grid = view.getByTestId("workbook-grid");
    loaded.runAppMenuCommand(view.container, "settings");
    expect((await findPending()).textContent).toBe("Loading Settings…");
    await loaded.release();
    const failed = await findDialog(FAILED_SETTINGS);
    expect(within(failed).getByRole("alert").textContent).toBe("Check your connection and try again.");
    expect(within(failed).getAllByRole("button").map(button => button.textContent)).toEqual(["Close", "Retry"]);
    await waitFor(() => expect(failed.contains(document.activeElement)).toBe(true));
    const close = within(failed).getByRole("button", {name: "Close"});
    close.focus();
    fireEvent.click(close);
    await waitFor(() => expect(within(document.body).queryAllByRole("dialog")).toHaveLength(0));
    await waitFor(() => expect(document.activeElement).toBe(grid));

    loaded.runAppMenuCommand(view.container, "settings");
    expect(await findDialog("Global settings")).toBeTruthy();
    expect(loaded.loads.count).toBe(2);
    expect(view.getByTestId("workbook-grid")).toBe(grid);
  } finally {await loaded.dispose(view);}
});

it("returns focus to the cell editor, keeping its draft, when a failed surface opened while editing closes", async () => {
  mockCanvas();
  const loaded = await loadWorkspace({failures: 1}), view = loaded.mount();
  try {
    const grid = view.getByTestId("workbook-grid");
    act(() => {loaded.session.goTo("C1");});
    grid.focus();
    fireEvent.keyDown(grid, {key: "d"});
    const editor = await within(view.container).findByLabelText("Cell editor") as HTMLTextAreaElement;
    expect(loaded.session.snapshot().editing).not.toBeNull();
    const revision = loaded.session.snapshot().workbook.revision;
    loaded.runAppMenuCommand(view.container, "settings");
    await loaded.release();
    const failed = await findDialog(FAILED_SETTINGS);
    await waitFor(() => expect(failed.contains(document.activeElement)).toBe(true));
    const close = within(failed).getByRole("button", {name: "Close"});
    close.focus();
    fireEvent.click(close);
    await waitFor(() => expect(within(document.body).queryAllByRole("dialog")).toHaveLength(0));
    await waitFor(() => expect(document.activeElement).toBe(editor));
    expect(editor.value).toBe("d");
    expect(loaded.session.snapshot().editing).not.toBeNull();
    expect(loaded.session.snapshot().workbook.revision).toBe(revision);
  } finally {await loaded.dispose(view);}
});

it("loads a failed surface again on Retry and mounts it in the same grid", async () => {
  mockCanvas();
  const loaded = await loadWorkspace({failures: 1}), view = loaded.mount();
  try {
    const grid = view.getByTestId("workbook-grid");
    loaded.runAppMenuCommand(view.container, "settings");
    await loaded.release();
    const failed = await findDialog(FAILED_SETTINGS);
    fireEvent.click(within(failed).getByRole("button", {name: "Retry"}));
    const settings = await findDialog("Global settings");
    await waitFor(() => expect(settings.contains(document.activeElement)).toBe(true));
    expect(within(document.body).queryByTestId("lazy-surface-error")).toBeNull();
    expect(loaded.loads.count).toBe(2);
    expect(view.getByTestId("workbook-grid")).toBe(grid);
  } finally {await loaded.dispose(view);}
});

// Where focus goes after closing does not depend on whether the surface had to load.
const focusCases = [
  ["the command finder", () => openFromFinder("add note", "Add note")],
  ["the context menu", async (view: RenderResult) => {
    fireEvent.contextMenu(view.getByTestId("workbook-grid"), {clientX: 60, clientY: 34});
    fireEvent.click(await within(document.body).findByTestId("workbook-context-note.add"));
  }],
] as const;

it.each(focusCases)("returns focus to the same place after Note from %s, loading or loaded", async (_name, open) => {
  mockCanvas();
  const loaded = await loadWorkspace(), view = loaded.mount();
  // Focus returns after the dialog unmounts; wait for it to settle on the grid (the eager dialog-focus tests do too).
  const closeNote = async () => {
    const note = await findDialog("Add note · A1");
    await waitFor(() => expect(note.contains(document.activeElement)).toBe(true));
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    await waitFor(() => expect(within(document.body).queryAllByRole("dialog")).toHaveLength(0));
    await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("workbook-grid")));
    return document.activeElement;
  };
  try {
    act(() => {loaded.session.goTo("A1");});
    await open(view);
    expect((await findPending()).textContent).toBe("Loading Add note…");
    await loaded.release();
    const afterLoading = await closeNote();
    await open(view);
    expect(pending()).toBeNull();
    const afterLoaded = await closeNote();
    expect(afterLoaded).toBe(afterLoading);
  } finally {await loaded.dispose(view);}
});

// Inspector panels load from the same chunk: each slot shows its pending frame inside the rail, then the panel.
const railPending = (view: RenderResult) => view.queryByTestId("inspector-rail") && within(view.getByTestId("inspector-rail")).queryByTestId("lazy-surface-pending");
async function seedPivots(session: Loaded["session"]) {
  const sheetId = "sheet-1", definition = {rowFieldIds: ["month"], columnFieldIds: [], filters: [],
    measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum" as const}]};
  await act(async () => {
    expect((await session.execute({kind: "pivot.create", name: "First", sheetId, anchor: {row: 5, col: 5}, definition,
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"}})).status).toBe("committed");
    expect((await session.execute({kind: "pivot.create", name: "Second", sheetId, anchor: {row: 20, col: 5}, definition,
      source: {kind: "existing", sourceId: "pivot-source-1"}})).status).toBe("committed");
    expect((await session.execute({kind: "slicer.create", definition: {sheetId, name: "Months", zIndex: 0,
      anchor: {cell: {row: 0, col: 10}, offsetX: 0, offsetY: 0, width: 200, height: 100},
      slicer: {sourceId: "pivot-source-1", fieldId: "month", pivotTableIds: ["pivot-1"], presentation: "list"}}})).status).toBe("committed");
  });
}
const at = (row: number, col: number) => ({activeCell: {row, col}, ranges: [{start: {row, col}, end: {row, col}}]});
const inRail = (view: RenderResult) => within(view.getByTestId("inspector-rail"));

type PanelCase = [name: string, loading: string, open: (view: RenderResult, loaded: Loaded) => Promise<void>, shown: (view: RenderResult) => Promise<HTMLElement>];
const panelCases: PanelCase[] = [
  ["conditional formatting", "Loading Conditional formatting…", async view => {fireEvent.click(view.getByTestId("workbook-conditional-format-open"));},
    view => inRail(view).findByRole("complementary", {name: "Conditional formatting"})],
  ["chart editor", "Loading Chart…", async (view, {runAppMenuCommand, session}) => {
    runAppMenuCommand(view.container, "insert-chart");
    await waitFor(() => expect(Object.keys(session.snapshot().workbook.document().sheetObjects)).toEqual(["object-1"]));},
    view => inRail(view).findByTestId("chart-editor-panel")],
  ["pivot field list", "Loading PivotTable fields…", async (_view, {session}) => {await seedPivots(session); act(() => {session.select("sheet-1", at(5, 5));});},
    view => inRail(view).findByTestId("workbook-pivot-panel")],
  ["slicer", "Loading Report connections…", async (_view, {session}) => {await seedPivots(session); act(() => {session.select("sheet-1", at(0, 0)); session.selectSheetObject("object-1");});},
    view => inRail(view).findByTestId("workbook-slicer-editor")],
  ["table design", "Loading Table design…", async (view, {session, runAppMenuCommand}) => {
    await act(async () => {expect((await session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 1}, name: "Sales"})).status).toBe("committed");});
    act(() => {session.goTo("A2");}); runAppMenuCommand(view.container, "table-options");},
    view => inRail(view).findByTestId("workbook-table-design-panel")],
];

it.each(panelCases)("shows the %s panel's loading frame in the rail on first open, then the panel, in the same grid", async (_name, loading, open, shown) => {
  mockCanvas();
  const loaded = await loadWorkspace(), view = loaded.mount();
  try {
    const grid = view.getByTestId("workbook-grid");
    await open(view, loaded);
    const status = railPending(view);
    expect([status?.getAttribute("role"), status?.getAttribute("aria-busy"), status?.textContent]).toEqual(["status", "true", loading]);
    expect(inRail(view).queryByRole("complementary")).toBeNull();
    await loaded.release();
    expect(await shown(view)).toBeTruthy();
    await waitFor(() => expect(railPending(view)).toBeNull());
    expect(view.getByTestId("workbook-grid")).toBe(grid);
    expect(loaded.loads.count).toBe(1);
  } finally {await loaded.dispose(view);}
});

it("closes the chart rail without an error when Insert chart is undone while the editor loads", async () => {
  mockCanvas();
  const loaded = await loadWorkspace(), {session} = loaded, view = loaded.mount();
  try {
    // Undo publishes a new revision number for the restored version; the version itself is the pre-insert document.
    const grid = view.getByTestId("workbook-grid"), before = JSON.stringify(session.snapshot().workbook.document());
    loaded.runAppMenuCommand(view.container, "insert-chart");
    await waitFor(() => expect(Object.keys(session.snapshot().workbook.document().sheetObjects)).toEqual(["object-1"]));
    expect(railPending(view)?.textContent).toBe("Loading Chart…");
    await act(async () => {await session.undo();});
    const undone = session.snapshot().workbook.revision;
    expect(JSON.stringify(session.snapshot().workbook.document())).toBe(before);
    // The rail closes at once, while the editor is still loading.
    await waitFor(() => expect(view.queryByTestId("inspector-rail")).toBeNull());
    await loaded.release();
    await waitFor(() => expect(view.queryByTestId("inspector-rail")).toBeNull());
    expect(within(document.body).queryByTestId("lazy-surface-error")).toBeNull();
    expect(JSON.stringify(session.snapshot().workbook.document())).toBe(before);
    expect(session.snapshot().workbook.revision).toBe(undone);
    expect([session.snapshot().history.undoDepth, session.snapshot().history.redoDepth]).toEqual([1, 1]);
    expect(view.getByTestId("workbook-grid")).toBe(grid);
  } finally {await loaded.dispose(view);}
});

it("opens the chart selected last while the editor loads", async () => {
  mockCanvas();
  const loaded = await loadWorkspace(), {session} = loaded, view = loaded.mount();
  try {
    const {createWorkbookChartInsertionViewModel} = await import("../spreadsheet-ui-renderer");
    for (const _round of [1, 2]) await act(async () => {
      session.goTo("A1:B3");
      const {command} = createWorkbookChartInsertionViewModel(session.snapshot());
      expect((await session.execute(command!)).status).toBe("committed");
    });
    expect(Object.keys(session.snapshot().workbook.document().sheetObjects)).toEqual(["object-1", "object-2"]);
    act(() => {session.selectSheetObject("object-1");});
    expect(railPending(view)?.textContent).toBe("Loading Chart…");
    act(() => {session.selectSheetObject("object-2");});
    await loaded.release();
    const panel = await inRail(view).findByTestId("chart-editor-panel");
    const names = Object.fromEntries(Object.entries(session.snapshot().workbook.document().sheetObjects).map(([id, object]) => [id, object.name]));
    expect(names["object-1"]).not.toBe(names["object-2"]);
    await waitFor(() => expect(within(panel).getByTestId("panel-target").textContent).toBe(`${names["object-2"]} · Sheet1`));
  } finally {await loaded.dispose(view);}
});

it("closes a loading chart rail whose chart was undone, even when the load then fails", async () => {
  mockCanvas();
  const loaded = await loadWorkspace({failures: 1}), {session} = loaded, view = loaded.mount();
  try {
    loaded.runAppMenuCommand(view.container, "insert-chart");
    await waitFor(() => expect(Object.keys(session.snapshot().workbook.document().sheetObjects)).toEqual(["object-1"]));
    expect(railPending(view)?.textContent).toBe("Loading Chart…");
    await act(async () => {await session.undo();});
    await waitFor(() => expect(view.queryByTestId("inspector-rail")).toBeNull());
    await loaded.release();
    await act(async () => {await new Promise(done => setTimeout(done, 50));});
    expect(view.queryByTestId("inspector-rail")).toBeNull();
    expect(within(document.body).queryByTestId("lazy-surface-error")).toBeNull();
  } finally {await loaded.dispose(view);}
});

it("loads again for another chart after the editor failed to load for the first one", async () => {
  mockCanvas();
  const loaded = await loadWorkspace({failures: 1}), {session} = loaded, view = loaded.mount();
  try {
    const {createWorkbookChartInsertionViewModel} = await import("../spreadsheet-ui-renderer");
    for (const _round of [1, 2]) await act(async () => {
      session.goTo("A1:B3");
      expect((await session.execute(createWorkbookChartInsertionViewModel(session.snapshot()).command!)).status).toBe("committed");
    });
    act(() => {session.selectSheetObject("object-1");});
    await loaded.release();
    expect(within(await inRail(view).findByTestId("lazy-surface-error")).getByRole("alert").textContent)
      .toBe("Chart could not be loaded. Check your connection and try again.");
    act(() => {session.selectSheetObject("object-2");});
    const panel = await inRail(view).findByTestId("chart-editor-panel");
    expect(inRail(view).queryByTestId("lazy-surface-error")).toBeNull();
    const name = session.snapshot().workbook.document().sheetObjects["object-2"]!.name;
    await waitFor(() => expect(within(panel).getByTestId("panel-target").textContent).toBe(`${name} · Sheet1`));
    expect(loaded.loads.count).toBe(2);
  } finally {await loaded.dispose(view);}
});

it("shows the PivotTable selected last while the field list loads", async () => {
  mockCanvas();
  const loaded = await loadWorkspace(), {session} = loaded, view = loaded.mount();
  try {
    await seedPivots(session);
    act(() => {session.select("sheet-1", at(5, 5));});
    expect(railPending(view)?.textContent).toBe("Loading PivotTable fields…");
    act(() => {session.select("sheet-1", at(20, 5));});
    await loaded.release();
    const panel = await inRail(view).findByTestId("workbook-pivot-panel");
    await waitFor(() => expect((within(panel).getByTestId("workbook-pivot-name") as HTMLInputElement).value).toBe("Second"));
    expect(session.snapshot().workbook.pivotReports().map(report => report.name)).toEqual(["First", "Second"]);
  } finally {await loaded.dispose(view);}
});

it("leaves focus in the same place after opening and closing a panel from the toolbar, loading or loaded", async () => {
  mockCanvas();
  const loaded = await loadWorkspace(), view = loaded.mount();
  const openAndClose = async (whileLoading: () => Promise<void>) => {
    const opener = view.getByTestId("workbook-conditional-format-open");
    opener.focus();
    fireEvent.click(opener);
    await whileLoading();
    const panel = await inRail(view).findByRole("complementary", {name: "Conditional formatting"});
    const afterOpen = document.activeElement;
    fireEvent.click(within(panel).getByRole("button", {name: "Close inspector"}));
    await waitFor(() => expect(view.queryByTestId("inspector-rail")).toBeNull());
    await act(async () => {});
    return [afterOpen, document.activeElement];
  };
  try {
    const first = await openAndClose(async () => {expect(railPending(view)?.textContent).toBe("Loading Conditional formatting…"); await loaded.release();});
    const again = await openAndClose(async () => {expect(railPending(view)).toBeNull();});
    expect(first).toEqual([view.getByTestId("workbook-grid"), view.getByTestId("workbook-grid")]);
    expect(again).toEqual(first);
  } finally {await loaded.dispose(view);}
});

// Conditional formatting works on the worksheet and selection when its command ran, not when its code finished loading.
const cfOpeners = [
  ["the toolbar", (view: RenderResult) => {fireEvent.click(view.getByTestId("workbook-conditional-format-open"));}],
  ["the Format menu", (view: RenderResult, {runAppMenuCommand}: Loaded) => {runAppMenuCommand(view.container, "conditional-formatting");}],
] as const;
async function cfOnSheet1(loaded: Loaded) {
  await act(async () => {expect((await loaded.session.createSheet("Other")).status).toBe("committed");});
  act(() => {loaded.session.activateSheet("sheet-1"); loaded.session.select("sheet-1", at(1, 1));});
}
async function saveRule(view: RenderResult) {
  const panel = await inRail(view).findByRole("complementary", {name: "Conditional formatting"});
  fireEvent.click(within(panel).getByRole("button", {name: "New rule"}));
  const applyRange = (within(panel).getByRole("textbox", {name: "Apply to range"}) as HTMLInputElement).value;
  fireEvent.change(within(panel).getByRole("textbox", {name: "Threshold"}), {target: {value: "5"}});
  fireEvent.click(within(panel).getByRole("button", {name: "Add rule"}));
  return {panel, applyRange};
}
const rulesOf = (loaded: Loaded, sheetId: string) => (loaded.session.snapshot().workbook.sheet(sheetId).conditionalFormats ?? []).map(rule => rule.ranges);

it.each(cfOpeners)("keeps the worksheet from when conditional formatting opened from %s, though another sheet is active once it loads", async (_name, open) => {
  mockCanvas();
  const loaded = await loadWorkspace(), view = loaded.mount();
  try {
    await cfOnSheet1(loaded);
    open(view, loaded);
    expect(railPending(view)?.textContent).toBe("Loading Conditional formatting…");
    act(() => {loaded.session.activateSheet("sheet-2"); loaded.session.select("sheet-2", at(4, 3));});
    await loaded.release();
    const {panel, applyRange} = await saveRule(view);
    expect(applyRange).toBe("B2");
    expect(within(panel).getByTestId("panel-target").textContent).toBe("Rules for Sheet1");
    await waitFor(() => expect(rulesOf(loaded, "sheet-1")).toEqual([[{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]]));
    expect(rulesOf(loaded, "sheet-2")).toEqual([]);
  } finally {await loaded.dispose(view);}
});

it.each(cfOpeners)("scopes the rule list to the captured selection when conditional formatting from %s loads on another sheet", async (_name, open) => {
  mockCanvas();
  const loaded = await loadWorkspace(), view = loaded.mount();
  try {
    await cfOnSheet1(loaded);
    open(view, loaded);
    act(() => {loaded.session.activateSheet("sheet-2"); loaded.session.select("sheet-2", at(4, 3));});
    await loaded.release();
    const panel = await inRail(view).findByRole("complementary", {name: "Conditional formatting"});
    fireEvent.change(within(panel).getByRole("combobox", {name: "Show formatting rules for"}), {target: {value: "selection"}});
    await waitFor(() => expect(within(panel).getByTestId("panel-target").textContent).toBe("Rules for B2 · Sheet1"));
  } finally {await loaded.dispose(view);}
});

it.each(cfOpeners)("applies to a cell clicked on the same sheet while conditional formatting from %s loads", async (_name, open) => {
  mockCanvas();
  const loaded = await loadWorkspace(), view = loaded.mount();
  try {
    await cfOnSheet1(loaded);
    open(view, loaded);
    act(() => {loaded.session.select("sheet-1", at(2, 2));});
    await loaded.release();
    const {applyRange} = await saveRule(view);
    expect(applyRange).toBe("C3");
    await waitFor(() => expect(rulesOf(loaded, "sheet-1")).toEqual([[{start: {row: 2, col: 2}, end: {row: 2, col: 2}}]]));
  } finally {await loaded.dispose(view);}
});

const cfLoss = cfOpeners.flatMap(([name, open]) => (["deleted", "hidden"] as const).map(how => [name, how, open] as const));
it.each(cfLoss)("closes the rail at once, with no error later, when the sheet conditional formatting opened on from %s is %s while it loads", async (_name, how, open) => {
  mockCanvas();
  const loaded = await loadWorkspace({failures: 1}), view = loaded.mount();
  try {
    await cfOnSheet1(loaded);
    open(view, loaded);
    expect(railPending(view)?.textContent).toBe("Loading Conditional formatting…");
    await act(async () => {expect((await loaded.session.execute(how === "deleted" ? {kind: "sheet.delete", sheetId: "sheet-1"}
      : {kind: "sheet.setVisibility", sheetId: "sheet-1", visibility: "hidden"})).status).toBe("committed");});
    // Before the module settles: the panel's target is gone, so its slot closes.
    await waitFor(() => expect(view.queryByTestId("inspector-rail")).toBeNull());
    await loaded.release();
    await act(async () => {await new Promise(done => setTimeout(done, 50));});
    await waitFor(() => expect(view.queryByTestId("inspector-rail")).toBeNull());
    expect(within(document.body).queryByTestId("lazy-surface-error")).toBeNull();
    expect(rulesOf(loaded, "sheet-2")).toEqual([]);
  } finally {await loaded.dispose(view);}
});

it("keeps the conditional formatting draft when its toolbar button is pressed again", async () => {
  mockCanvas();
  const loaded = await loadWorkspace(), view = loaded.mount();
  try {
    await cfOnSheet1(loaded);
    fireEvent.click(view.getByTestId("workbook-conditional-format-open"));
    await loaded.release();
    const panel = await inRail(view).findByRole("complementary", {name: "Conditional formatting"});
    fireEvent.click(within(panel).getByRole("button", {name: "New rule"}));
    fireEvent.change(within(panel).getByRole("textbox", {name: "Threshold"}), {target: {value: "42"}});
    act(() => {loaded.session.select("sheet-1", at(3, 3));});
    fireEvent.click(view.getByTestId("workbook-conditional-format-open"));
    await act(async () => {});
    expect((within(inRail(view).getByRole("complementary", {name: "Conditional formatting"})).getByRole("textbox", {name: "Threshold"}) as HTMLInputElement).value).toBe("42");
  } finally {await loaded.dispose(view);}
});
