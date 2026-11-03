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
  ["print preview", "Loading Print settings…", (view, {runAppMenuCommand}) => {runAppMenuCommand(view.container, "print");}, () => within(document.body).findByTestId("print-preview")],
];

it.each(cases)("shows the %s surface's loading state on first open, then the surface, in the same grid", async (_name, loading, open, shown) => {
  mockCanvas();
  const loaded = await loadWorkspace(), view = loaded.mount();
  try {
    const grid = view.getByTestId("workbook-grid");
    open(view, loaded);
    const status = within(document.body).getByTestId("lazy-surface-pending");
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
    expect(pending()?.textContent).toMatch(/^Loading /);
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
    expect(pending()?.textContent).toBe("Loading Settings…");
    await loaded.release();
    const failed = await findDialog("Settings");
    expect(within(failed).getByRole("alert").textContent).toBe("Settings could not be loaded. Check your connection and try again.");
    expect(within(failed).getAllByRole("button").map(button => button.textContent)).toEqual(["Retry", "Close"]);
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
    const failed = await findDialog("Settings");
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
    const failed = await findDialog("Settings");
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
    expect(pending()?.textContent).toBe("Loading Add note…");
    await loaded.release();
    const afterLoading = await closeNote();
    await open(view);
    expect(pending()).toBeNull();
    const afterLoaded = await closeNote();
    expect(afterLoaded).toBe(afterLoading);
  } finally {await loaded.dispose(view);}
});
