// @vitest-environment jsdom
import {appMenuItem, contextSubmenu, runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {act, cleanup, fireEvent, render, waitFor, within, type RenderResult} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Replacement workspace must not load the legacy store.");});
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
afterEach(() => {cleanup(); vi.restoreAllMocks();});

const viewport = {width: 800, height: 500, scrollLeft: 0, scrollTop: 0};
function mockCanvas() {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get: (target, key) => Reflect.get(target, key) ?? (() => {})});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
}
async function workbook({chart = false, pivot = false, slicer = false, chartTitle = "Original"} = {}) {
  const session = createWorkbookSession({}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  if (chart) await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {title: chartTitle}}});
  if (pivot) await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 12, col: 0},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"]},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  if (slicer) await session.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Months", zIndex: 0,
    anchor: {cell: {row: 0, col: 10}, offsetX: 0, offsetY: 0, width: 180, height: 160},
    slicer: {sourceId: "pivot-source-1", fieldId: "month", pivotTableIds: ["pivot-1"]}}});
  return {session, controller};
}
const selectCell = (session: WorkbookSession, row: number, col: number) =>
  act(() => {session.select("sheet-1", {activeCell: {row, col}, ranges: [{start: {row, col}, end: {row, col}}]});});
const selectObject = (session: WorkbookSession, id: string) => act(() => {session.selectSheetObject(id);});
/** Which inspector panel the rail shows; null when the rail is closed. */
function shownPanel(view: RenderResult) {
  if (!view.queryByTestId("inspector-rail")) return null;
  const kinds = [["conditionalFormat", "workbook-conditional-format-panel"], ["chart", "chart-editor-panel"],
    ["pivot", "workbook-pivot-panel"], ["slicer", "workbook-slicer-editor"]] as const;
  const shown = kinds.filter(([, id]) => view.queryByTestId(id)).map(([kind]) => kind);
  expect(shown).toHaveLength(1);
  return shown[0];
}
const closeInspector = (view: RenderResult) => fireEvent.click(within(view.getByTestId("inspector-rail")).getByRole("button", {name: "Close inspector"}));
// Accessible name from aria-label, or from the aria-labelledby title that kit ModalDialogs use.
const dialogNames = (view: RenderResult) => view.queryAllByRole("dialog").map(dialog => dialog.getAttribute("aria-label")
  ?? document.getElementById(dialog.getAttribute("aria-labelledby") ?? "")?.textContent ?? null).sort();
async function dispose(view: RenderResult, session: WorkbookSession, controller: WorkbookInteractionController) {
  await act(async () => {view.unmount(); controller.dispose(); session.dispose();});
}

it("opens an inspector from an object selection change only, not again after the user closes it", async () => {
  mockCanvas();
  const {session, controller} = await workbook({chart: true, pivot: true});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    expect(shownPanel(view)).toBeNull();
    await selectObject(session, "object-1");
    await waitFor(() => expect(shownPanel(view)).toBe("chart"));
    closeInspector(view);
    await waitFor(() => expect(shownPanel(view)).toBeNull());
    view.rerender(<WorkbookWorkspace session={session} controller={controller} displayLanguage="fr" viewport={viewport} onError={() => {}} />);
    view.rerender(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
    expect(shownPanel(view)).toBeNull();
    // Moving into the pivot report switches to the pivot panel.
    await selectCell(session, 12, 0);
    await waitFor(() => expect(shownPanel(view)).toBe("pivot"));
    closeInspector(view);
    await waitFor(() => expect(shownPanel(view)).toBeNull());
    // Moving within the same report, or re-rendering, keeps the closed panel closed.
    await selectCell(session, 13, 0);
    view.rerender(<WorkbookWorkspace session={session} controller={controller} displayLanguage="fr" viewport={viewport} onError={() => {}} />);
    expect(session.snapshot().selection.activeCell).toEqual({row: 13, col: 0});
    expect(shownPanel(view)).toBeNull();
  } finally {await dispose(view, session, controller);}
});

it("shows the slicer panel when a slicer and its pivot report are selected together", async () => {
  mockCanvas();
  const {session, controller} = await workbook({pivot: true, slicer: true});
  await selectCell(session, 12, 0);
  await selectObject(session, "object-1");
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    await waitFor(() => expect(shownPanel(view)).toBe("slicer"));
    // Deselecting the slicer while the pivot stays active switches to the pivot panel.
    await selectCell(session, 13, 0);
    await waitFor(() => expect(shownPanel(view)).toBe("pivot"));
  } finally {await dispose(view, session, controller);}
});

it("keeps the slicer panel when the PivotTable fields button is used, and shows the pivot after the slicer closes", async () => {
  mockCanvas();
  const {session, controller} = await workbook({pivot: true, slicer: true});
  await selectCell(session, 12, 0);
  await selectObject(session, "object-1");
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    await waitFor(() => expect(shownPanel(view)).toBe("slicer"));
    runAppMenuCommand(view.container, "pivot-field-list");
    expect(shownPanel(view)).toBe("slicer");
    closeInspector(view);
    await waitFor(() => expect(shownPanel(view)).toBe("pivot"));
  } finally {await dispose(view, session, controller);}
});

it("returns to the selected object's panel when conditional formatting closes", async () => {
  mockCanvas();
  const {session, controller} = await workbook({chart: true});
  await selectObject(session, "object-1");
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    await waitFor(() => expect(shownPanel(view)).toBe("chart"));
    fireEvent.click(view.getByRole("button", {name: "Conditional formatting"}));
    expect(shownPanel(view)).toBe("conditionalFormat");
    closeInspector(view);
    await waitFor(() => expect(shownPanel(view)).toBe("chart"));
  } finally {await dispose(view, session, controller);}
});

it("expands the inspector again when a different object's panel replaces a collapsed one", async () => {
  mockCanvas();
  const {session, controller} = await workbook({chart: true, pivot: true});
  await selectObject(session, "object-1");
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    await waitFor(() => expect(shownPanel(view)).toBe("chart"));
    fireEvent.click(view.getByRole("button", {name: "Collapse inspector"}));
    expect(view.getByRole("button", {name: "Expand inspector"})).toBeTruthy();
    // The new chart's panel armed a source pick; selections made while it picks never switch the inspector, so end it.
    expect(session.snapshot().referencePick).toMatchObject({targetId: "chart:object-1:source"});
    fireEvent.keyDown(document.body, {key: "Escape"});
    expect(session.snapshot().referencePick).toBeNull();
    await selectCell(session, 12, 0);
    await waitFor(() => expect(shownPanel(view)).toBe("pivot"));
    expect(view.getByRole("button", {name: "Collapse inspector"})).toBeTruthy();
    expect(view.queryByRole("button", {name: "Expand inspector"})).toBeNull();
  } finally {await dispose(view, session, controller);}
});

it("replaces Go to, Find and Fill Series with each other from the keyboard", async () => {
  mockCanvas();
  const {session, controller} = await workbook();
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  const grid = view.getByTestId("workbook-grid");
  try {
    fireEvent.keyDown(grid, {key: "g", ctrlKey: true});
    expect(dialogNames(view)).toEqual(["Go to"]);
    fireEvent.keyDown(grid, {key: "f", ctrlKey: true});
    expect(dialogNames(view)).toEqual(["Find"]);
    fireEvent.keyDown(grid, {key: "F5"});
    expect(dialogNames(view)).toEqual(["Go to"]);
    fireEvent.keyDown(grid, {key: "h", ctrlKey: true});
    expect(dialogNames(view)).toEqual(["Replace"]);
    fireEvent.keyDown(grid, {key: "f", ctrlKey: true});
    expect(dialogNames(view)).toEqual(["Find"]);
    fireEvent.keyDown(document, {key: "Escape"});
    expect(dialogNames(view)).toEqual([]);
    runAppMenuCommand(view.container, "fill-series");
    expect(dialogNames(view)).toEqual(["Fill series"]);
    fireEvent.keyDown(grid, {key: "f", ctrlKey: true});
    expect(dialogNames(view)).toEqual(["Find"]);
    fireEvent.keyDown(document, {key: "Escape"});
    runAppMenuCommand(view.container, "fill-series");
    fireEvent.keyDown(grid, {key: "g", ctrlKey: true});
    expect(dialogNames(view)).toEqual(["Go to"]);
  } finally {await dispose(view, session, controller);}
});

it("replaces Go to and Find from the menu and toolbar", async () => {
  mockCanvas();
  const {session, controller} = await workbook();
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    // A menu command settles before the next user action (the finder runs one command at a time).
    const menu = async (id: string) => {runAppMenuCommand(view.container, id); await act(async () => {});};
    await menu("go-to");
    expect(dialogNames(view)).toEqual(["Go to"]);
    runAppMenuCommand(view.container, "find"); await act(async () => {});
    expect(dialogNames(view)).toEqual(["Find"]);
    await menu("go-to");
    expect(dialogNames(view)).toEqual(["Go to"]);
    await menu("replace");
    expect(dialogNames(view)).toEqual(["Replace"]);
  } finally {await dispose(view, session, controller);}
});

it("opens the data validation panel beside Go to, Find, Fill Series and Settings", async () => {
  mockCanvas();
  const {session, controller} = await workbook();
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}}
    onDisplayLanguageChange={() => {}} />);
  const grid = view.getByTestId("workbook-grid");
  // A menu command settles before the next user action (the finder runs one command at a time).
  const validation = async () => {runAppMenuCommand(view.container, "data-validation"); await act(async () => {});};
  try {
    for (const [open, name] of [
      [() => fireEvent.keyDown(grid, {key: "g", ctrlKey: true}), "Go to"],
      [() => fireEvent.keyDown(grid, {key: "f", ctrlKey: true}), "Find"],
      [async () => {runAppMenuCommand(view.container, "fill-series"); await act(async () => {});}, "Fill series"],
      [async () => {runAppMenuCommand(view.container, "settings"); await act(async () => {});}, "Global settings"],
    ] as const) {
      await open();
      const opened = dialogNames(view);
      expect(opened).toEqual([name]);
      await validation();
      const panel = await view.findByRole("complementary", {name: "Data validation"});
      expect(dialogNames(view)).toEqual(opened);
      fireEvent.click(within(panel).getByRole("button", {name: "Cancel"}));
      await waitFor(() => expect(view.queryByRole("complementary", {name: "Data validation"})).toBeNull());
      expect(dialogNames(view)).toEqual(opened);
      fireEvent.keyDown(view.getByRole("dialog"), {key: "Escape"});
      await waitFor(() => expect(dialogNames(view)).toEqual([]));
    }
  } finally {await dispose(view, session, controller);}
});

it("keeps Find open next to a modal opened from the toolbar", async () => {
  mockCanvas();
  const {session, controller} = await workbook();
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    fireEvent.keyDown(view.getByTestId("workbook-grid"), {key: "f", ctrlKey: true});
    runAppMenuCommand(view.container, "create-table"); await act(async () => {});
    expect(dialogNames(view)).toEqual(["Create table", "Find"]);
  } finally {await dispose(view, session, controller);}
});

it("ignores workspace shortcuts while a guarded modal is open", async () => {
  mockCanvas();
  const {session, controller} = await workbook();
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    runAppMenuCommand(view.container, "protect-sheet");
    expect(view.getByTestId("protection-dialog")).toBeTruthy();
    fireEvent.keyDown(view.getByTestId("workbook-grid"), {key: "f", ctrlKey: true});
    fireEvent.keyDown(view.getByTestId("workbook-grid"), {key: "g", ctrlKey: true});
    expect(view.queryAllByRole("dialog")).toHaveLength(1);
    expect(view.getByTestId("protection-dialog")).toBeTruthy();
  } finally {await dispose(view, session, controller);}
});

it("shows the selected object's panel when conditional formatting closes, even after the user had closed it", async () => {
  mockCanvas();
  const {session, controller} = await workbook({pivot: true});
  await selectCell(session, 12, 0);
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    await waitFor(() => expect(shownPanel(view)).toBe("pivot"));
    closeInspector(view);
    await waitFor(() => expect(shownPanel(view)).toBeNull());
    fireEvent.click(view.getByRole("button", {name: "Conditional formatting"}));
    expect(shownPanel(view)).toBe("conditionalFormat");
    closeInspector(view);
    await waitFor(() => expect(shownPanel(view)).toBe("pivot"));
  } finally {await dispose(view, session, controller);}
});

it("closes the inspector rail when conditional formatting closes with no object selected", async () => {
  mockCanvas();
  const {session, controller} = await workbook({chart: true});
  await selectObject(session, "object-1");
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    await waitFor(() => expect(shownPanel(view)).toBe("chart"));
    fireEvent.click(view.getByRole("button", {name: "Conditional formatting"}));
    await selectCell(session, 0, 0);
    expect(session.snapshot().selectedSheetObjectId).toBeNull();
    expect(shownPanel(view)).toBe("conditionalFormat");
    closeInspector(view);
    await waitFor(() => expect(shownPanel(view)).toBeNull());
  } finally {await dispose(view, session, controller);}
});

it("does not open a second modal while one is open", async () => {
  mockCanvas();
  const {session, controller} = await workbook();
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    runAppMenuCommand(view.container, "create-table"); await act(async () => {});
    expect(dialogNames(view)).toEqual(["Create table"]);
    fireEvent.click(appMenuItem(view.container, "remove-duplicates")); await act(async () => {});
    runAppMenuCommand(view.container, "fill-series");
    expect(dialogNames(view)).toEqual(["Create table"]);
  } finally {await dispose(view, session, controller);}
});

it("opens a modal command run from the command finder", async () => {
  mockCanvas();
  const {session, controller} = await workbook();
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    fireEvent.click(view.getByTestId("workbook-command-finder-open"));
    const search = view.getByRole("combobox", {name: "Command finder"});
    fireEvent.change(search, {target: {value: "Create table"}}); fireEvent.keyDown(search, {key: "Enter"});
    expect(await view.findByRole("dialog", {name: "Create table"})).toBeTruthy();
    expect(dialogNames(view)).toEqual(["Create table"]);
  } finally {await dispose(view, session, controller);}
});

it("clears every open surface when the workspace switches to another session", async () => {
  mockCanvas();
  const first = await workbook({chart: true});
  await selectObject(first.session, "object-1");
  const second = await workbook();
  const render1 = (target: typeof first) => <WorkbookWorkspace session={target.session} controller={target.controller} displayLanguage="en" viewport={viewport} onError={() => {}} />;
  const view = render(render1(first));
  try {
    await waitFor(() => expect(shownPanel(view)).toBe("chart"));
    fireEvent.keyDown(view.getByTestId("workbook-grid"), {key: "f", ctrlKey: true});
    runAppMenuCommand(view.container, "create-table"); await act(async () => {});
    expect(dialogNames(view)).toEqual(["Create table", "Find"]);
    view.rerender(render1(second));
    expect(dialogNames(view)).toEqual([]);
    expect(shownPanel(view)).toBeNull();
    runAppMenuCommand(view.container, "print");
    expect(view.getByTestId("print-preview")).toBeTruthy();
    fireEvent.click(view.getByTestId("workbook-command-finder-open"));
    expect(view.getByRole("combobox", {name: "Command finder"})).toBeTruthy();
    view.rerender(render1(first));
    expect(view.queryByTestId("print-preview")).toBeNull();
    expect(view.queryByRole("combobox", {name: "Command finder"})).toBeNull();
    // The chart is still selected in the first session, so its panel opens as on a fresh mount.
    await waitFor(() => expect(shownPanel(view)).toBe("chart"));
  } finally {
    await act(async () => {view.unmount(); for (const {session, controller} of [first, second]) {controller.dispose(); session.dispose();}});
  }
});

it("opens the new session's own chart panel when both sessions select the same chart id", async () => {
  mockCanvas();
  const first = await workbook({chart: true, chartTitle: "First"}), second = await workbook({chart: true, chartTitle: "Second"});
  await selectObject(first.session, "object-1");
  await selectObject(second.session, "object-1");
  const mount = (target: typeof first) => <WorkbookWorkspace session={target.session} controller={target.controller} displayLanguage="en" viewport={viewport} onError={() => {}} />;
  const view = render(mount(first));
  try {
    await waitFor(() => expect((view.getByTestId("chart-editor-title-input") as HTMLInputElement).value).toBe("First"));
    fireEvent.click(view.getByRole("button", {name: "Collapse inspector"}));
    fireEvent.keyDown(view.getByTestId("workbook-grid"), {key: "f", ctrlKey: true});
    runAppMenuCommand(view.container, "create-table"); await act(async () => {});
    expect(dialogNames(view)).toEqual(["Create table", "Find"]);
    view.rerender(mount(second));
    await waitFor(() => expect((view.getByTestId("chart-editor-title-input") as HTMLInputElement).value).toBe("Second"));
    expect(shownPanel(view)).toBe("chart");
    expect(view.getByRole("button", {name: "Collapse inspector"})).toBeTruthy();
    expect(view.queryByRole("button", {name: "Expand inspector"})).toBeNull();
    expect(dialogNames(view)).toEqual([]);
  } finally {
    await act(async () => {view.unmount(); for (const {session, controller} of [first, second]) {controller.dispose(); session.dispose();}});
  }
});

it("opens Find and Replace from the grid while the named-range manager is picking, keeping its draft", async () => {
  mockCanvas();
  const {session, controller} = await workbook();
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    runAppMenuCommand(view.container, "named-range-manager");
    const manager = view.getByRole("dialog", {name: "Named range manager"});
    fireEvent.click(within(manager).getByTestId("named-range-new"));
    const name = within(manager).getByTestId("named-range-name") as HTMLInputElement;
    fireEvent.change(name, {target: {value: "Draft_Name"}});
    fireEvent.click(within(manager).getByTestId("named-range-reference-pick"));
    expect(within(manager).getByTestId("named-range-reference").getAttribute("data-picking")).toBe("true");
    const grid = view.getByTestId("workbook-grid");
    grid.focus();
    for (const [key, label] of [["f", "Find"], ["h", "Replace"]] as const) {
      fireEvent.keyDown(grid, {key, ctrlKey: true});
      expect(dialogNames(view)).toEqual([label, "Named range manager"].sort());
      expect(within(manager).getByTestId("named-range-reference").getAttribute("data-picking")).toBe("true");
    }
    // The picking layout hides the form; finishing the pick shows the draft unchanged.
    expect(name.isConnected).toBe(false);
    fireEvent.click(within(manager).getByTestId("named-range-reference-done"));
    await waitFor(() => expect(within(manager).getByTestId("named-range-reference").getAttribute("data-picking")).toBe("false"));
    expect((within(manager).getByTestId("named-range-name") as HTMLInputElement).value).toBe("Draft_Name");
    expect(dialogNames(view)).toEqual(["Named range manager", "Replace"]);
  } finally {await dispose(view, session, controller);}
});

const nextFrame = () => act(() => new Promise<void>(done => requestAnimationFrame(() => done())));
async function pickingManager(view: RenderResult) {
  runAppMenuCommand(view.container, "named-range-manager");
  const manager = view.getByRole("dialog", {name: "Named range manager"});
  fireEvent.click(within(manager).getByTestId("named-range-new"));
  fireEvent.change(within(manager).getByTestId("named-range-name"), {target: {value: "Draft_Name"}});
  fireEvent.click(within(manager).getByTestId("named-range-reference-pick"));
  expect(within(manager).getByTestId("named-range-reference").getAttribute("data-picking")).toBe("true");
  return manager;
}

it("ranks the named-range manager above a Find card opened while it was picking, once the pick ends", async () => {
  mockCanvas();
  const {session, controller} = await workbook();
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    const manager = await pickingManager(view);
    const grid = view.getByTestId("workbook-grid");
    grid.focus(); fireEvent.keyDown(grid, {key: "f", ctrlKey: true});
    fireEvent.change(view.getByTestId("find-query-input"), {target: {value: "Jan"}});
    fireEvent.click(within(manager).getByTestId("named-range-reference-done"));
    await waitFor(() => expect(within(manager).getByTestId("named-range-reference").getAttribute("data-picking")).toBe("false"));
    await nextFrame();
    const save = within(manager).getByTestId("named-range-save");
    save.focus();
    expect(fireEvent.keyDown(save, {key: "Tab"})).toBe(false);
    expect(manager.contains(document.activeElement)).toBe(true);
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    expect(dialogNames(view)).toEqual(["Find"]);
    expect((view.getByTestId("find-query-input") as HTMLInputElement).value).toBe("Jan");
  } finally {await dispose(view, session, controller);}
});

it("gives Escape to the command finder opened over an active pick, keeping the pick and its draft", async () => {
  mockCanvas();
  const {session, controller} = await workbook();
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    const manager = await pickingManager(view);
    const reference = () => (within(manager).getByTestId("named-range-reference") as HTMLInputElement).value;
    const before = reference();
    fireEvent.click(view.getByTestId("workbook-command-finder-open"));
    await nextFrame();
    const finderInput = view.getByTestId("command-finder-input");
    expect(document.activeElement).toBe(finderInput);
    fireEvent.keyDown(finderInput, {key: "Escape"});
    expect(dialogNames(view)).toEqual(["Named range manager"]);
    expect(within(manager).getByTestId("named-range-reference").getAttribute("data-picking")).toBe("true");
    expect(reference()).toBe(before);
    fireEvent.click(within(manager).getByTestId("named-range-reference-done"));
    expect((within(manager).getByTestId("named-range-name") as HTMLInputElement).value).toBe("Draft_Name");
  } finally {await dispose(view, session, controller);}
});

it("returns focus to the print preview's opener when a session switch closes it", async () => {
  mockCanvas();
  const first = await workbook(), second = await workbook();
  const props = {displayLanguage: "en" as const, viewport, onError: () => {}};
  const view = render(<WorkbookWorkspace session={first.session} controller={first.controller} {...props} />);
  try {
    // File > Print returns focus to the sheet before it opens, so the sheet is the preview's opener.
    const opener = view.getByTestId("workbook-grid");
    opener.focus(); runAppMenuCommand(view.container, "print");
    await nextFrame();
    expect(view.getByRole("dialog", {name: "Print preview"}).contains(document.activeElement)).toBe(true);
    view.rerender(<WorkbookWorkspace session={second.session} controller={second.controller} {...props} />);
    expect(view.queryByRole("dialog", {name: "Print preview"})).toBeNull();
    await nextFrame();
    expect(opener.isConnected).toBe(true);
    expect(document.activeElement).toBe(opener);
  } finally {
    await act(async () => {view.unmount(); for (const {session, controller} of [first, second]) {controller.dispose(); session.dispose();}});
  }
});

const openSheetMenuItem = (view: RenderResult, name: string) => {
  fireEvent.click(view.getByTestId("workbook-sheet-actions"));
  fireEvent.click(within(document.body).getByRole("menuitem", {name}));
};

it("keeps sheet-tab dialogs in the one modal slot", async () => {
  mockCanvas();
  const {session, controller} = await workbook();
  await act(async () => {await session.createSheet("Sheet2");});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    openSheetMenuItem(view, "Delete sheet");
    expect(dialogNames(view)).toEqual(["Delete sheet?"]);
    runAppMenuCommand(view.container, "create-table"); await act(async () => {});
    expect(dialogNames(view)).toEqual(["Delete sheet?"]);
    fireEvent.click(within(view.getByRole("dialog")).getByRole("button", {name: "Cancel"}));
    expect(dialogNames(view)).toEqual([]);
    runAppMenuCommand(view.container, "create-table"); await act(async () => {});
    openSheetMenuItem(view, "Move or copy…");
    openSheetMenuItem(view, "Tab color…");
    expect(dialogNames(view)).toEqual(["Create table"]);
    expect(session.snapshot().workbook.sheets).toHaveLength(2);
  } finally {await dispose(view, session, controller);}
});

it("keeps the menu merge confirmation in the one modal slot", async () => {
  mockCanvas();
  const {session, controller} = await workbook();
  act(() => {session.goTo("A1:B1");});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    runAppMenuCommand(view.container, "merge-all");
    expect(dialogNames(view)).toEqual(["Merge cells"]);
    runAppMenuCommand(view.container, "create-table"); await act(async () => {});
    expect(dialogNames(view)).toEqual(["Merge cells"]);
    fireEvent.keyDown(document, {key: "Escape"});
    expect(dialogNames(view)).toEqual([]);
    runAppMenuCommand(view.container, "create-table"); await act(async () => {});
    runAppMenuCommand(view.container, "merge-all");
    expect(dialogNames(view)).toEqual(["Create table"]);
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("Sales");
  } finally {await dispose(view, session, controller);}
});

const openMenuPasteSpecial = (view: RenderResult) => {runAppMenuCommand(view.container, "paste-special");};
async function openContextPasteSpecial(view: RenderResult) {
  fireEvent.contextMenu(view.getByTestId("workbook-grid"), {clientX: 60, clientY: 34});
  const menu = await within(document.body).findByRole("menu", {name: "Cell actions"});
  const submenu = contextSubmenu(menu, "Paste special");
  fireEvent.click(within(submenu).getByTestId("workbook-context-pasteSpecial.dialog"));
}

it.each([["Edit menu", openMenuPasteSpecial], ["context menu", openContextPasteSpecial]] as const)(
  "routes the %s Paste special through the one modal slot", async (_entry, openPasteSpecial) => {
    mockCanvas();
    const {session, controller} = await workbook();
    act(() => {session.goTo("A1:B1"); session.copySelection(); session.goTo("D4");});
    const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
    try {
      runAppMenuCommand(view.container, "create-table"); await act(async () => {});
      await openPasteSpecial(view);
      expect(dialogNames(view)).toEqual(["Create table"]);
      fireEvent.click(within(view.getByRole("dialog")).getByRole("button", {name: "Cancel"}));
      await openPasteSpecial(view);
      expect(dialogNames(view)).toEqual(["Paste special"]);
    } finally {await dispose(view, session, controller);}
  });

it.each([["Hyperlink", "workbook-context-hyperlink.insert", "Insert link"], ["Remove duplicates", "workbook-context-removeDuplicates", "Remove duplicates"],
  ["Note", "workbook-context-note.add", "Add note · A1"]] as const)(
  "routes the context-menu %s dialog through the one modal slot", async (_entry, testId, dialogName) => {
    mockCanvas();
    const {session, controller} = await workbook();
    const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
    const openFromGrid = async () => {
      fireEvent.contextMenu(view.getByTestId("workbook-grid"), {clientX: 60, clientY: 34});
      fireEvent.click(await within(document.body).findByTestId(testId));
    };
    try {
      runAppMenuCommand(view.container, "create-table"); await act(async () => {});
      await openFromGrid();
      expect(dialogNames(view)).toEqual(["Create table"]);
      fireEvent.click(within(view.getByRole("dialog")).getByRole("button", {name: "Cancel"}));
      await openFromGrid();
      expect(dialogNames(view)).toEqual([dialogName]);
      runAppMenuCommand(view.container, "create-table"); await act(async () => {});
      expect(dialogNames(view)).toEqual([dialogName]);
    } finally {await dispose(view, session, controller);}
  });

it("drops an open Paste special draft when the workspace switches to another session", async () => {
  mockCanvas();
  const first = await workbook(), second = await workbook();
  act(() => {first.session.goTo("A1:B1"); first.session.copySelection(); first.session.goTo("D4");});
  const render1 = (target: typeof first) => <WorkbookWorkspace session={target.session} controller={target.controller} displayLanguage="en" viewport={viewport} onError={() => {}} />;
  const view = render(render1(first));
  try {
    openMenuPasteSpecial(view);
    fireEvent.click(view.getByTestId("workbook-paste-transpose"));
    expect((view.getByTestId("workbook-paste-transpose") as HTMLInputElement).checked).toBe(true);
    view.rerender(render1(second));
    expect(dialogNames(view)).toEqual([]);
    view.rerender(render1(first));
    expect(dialogNames(view)).toEqual([]);
    openMenuPasteSpecial(view);
    expect((view.getByTestId("workbook-paste-transpose") as HTMLInputElement).checked).toBe(false);
  } finally {
    await act(async () => {view.unmount(); for (const {session, controller} of [first, second]) {controller.dispose(); session.dispose();}});
  }
});

it("clears an open sheet-tab dialog when the workspace switches to another session", async () => {
  mockCanvas();
  const first = await workbook(), second = await workbook();
  await act(async () => {await first.session.createSheet("Sheet2");});
  const render1 = (target: typeof first) => <WorkbookWorkspace session={target.session} controller={target.controller} displayLanguage="en" viewport={viewport} onError={() => {}} />;
  const view = render(render1(first));
  try {
    openSheetMenuItem(view, "Delete sheet");
    expect(dialogNames(view)).toEqual(["Delete sheet?"]);
    view.rerender(render1(second));
    expect(dialogNames(view)).toEqual([]);
    expect(first.session.snapshot().workbook.sheets).toHaveLength(2);
  } finally {
    await act(async () => {view.unmount(); for (const {session, controller} of [first, second]) {controller.dispose(); session.dispose();}});
  }
});

const csv = (name: string, text: string) => ({name, size: text.length, type: "", text: async () => text}) as File;
const chooseCsv = (view: RenderResult, file: File) => fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [file]}});

it("keeps the CSV/TSV import preview in the one modal slot", async () => {
  mockCanvas();
  const {session, controller} = await workbook();
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    chooseCsv(view, csv("people.csv", "Ada,Linus"));
    await waitFor(() => expect(dialogNames(view)).toEqual(["Import CSV/TSV"]));
    runAppMenuCommand(view.container, "create-table"); await act(async () => {});
    expect(dialogNames(view)).toEqual(["Import CSV/TSV"]);
    fireEvent.click(within(view.getByRole("dialog")).getByRole("button", {name: "Cancel"}));
    expect(dialogNames(view)).toEqual([]);
    runAppMenuCommand(view.container, "create-table"); await act(async () => {});
    expect(dialogNames(view)).toEqual(["Create table"]);
    chooseCsv(view, csv("later.csv", "1,2"));
    // The parsed file is dropped while another modal holds the slot; the import controls stay usable.
    await waitFor(() => expect((appMenuItem(view.container, "file-import-delimited") as HTMLButtonElement).disabled).toBe(false));
    expect(dialogNames(view)).toEqual(["Create table"]);
    expect(session.snapshot().workbook.sheets).toHaveLength(1);
  } finally {await dispose(view, session, controller);}
});

it("clears an open CSV/TSV import preview when the workspace switches to another session", async () => {
  mockCanvas();
  const first = await workbook(), second = await workbook();
  const render1 = (target: typeof first) => <WorkbookWorkspace session={target.session} controller={target.controller} displayLanguage="en" viewport={viewport} onError={() => {}} />;
  const view = render(render1(first));
  try {
    chooseCsv(view, csv("people.csv", "Ada,Linus"));
    await waitFor(() => expect(dialogNames(view)).toEqual(["Import CSV/TSV"]));
    view.rerender(render1(second));
    expect(dialogNames(view)).toEqual([]);
    expect((appMenuItem(view.container, "file-import-delimited") as HTMLButtonElement).disabled).toBe(false);
    expect(first.session.snapshot().workbook.sheets).toHaveLength(1);
    expect(second.session.snapshot().workbook.sheets).toHaveLength(1);
  } finally {
    await act(async () => {view.unmount(); for (const {session, controller} of [first, second]) {controller.dispose(); session.dispose();}});
  }
});

// A chart without a source opens its panel with the data range picking (auto-armed).
async function pickingChart(view: RenderResult, session: WorkbookSession) {
  await selectObject(session, "object-1");
  const panel = await view.findByTestId("chart-editor-panel");
  const source = () => within(panel).getByTestId("chart-editor-source-range-input") as HTMLInputElement;
  await waitFor(() => expect(source().getAttribute("data-picking")).toBe("true"));
  return {panel, source};
}
const selectD1E3 = (session: WorkbookSession) =>
  act(() => session.select("sheet-1", {activeCell: {row: 0, col: 3}, ranges: [{start: {row: 0, col: 3}, end: {row: 2, col: 4}}]}));

it("gives Escape to the command finder opened over an active chart pick, keeping the pick and live selection", async () => {
  mockCanvas();
  const {session, controller} = await workbook({chart: true});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    const {source} = await pickingChart(view, session);
    selectD1E3(session);
    expect(source().value).toBe("D1:E3");
    fireEvent.click(view.getByTestId("workbook-command-finder-open"));
    await nextFrame();
    fireEvent.keyDown(view.getByTestId("command-finder-input"), {key: "Escape"});
    expect(dialogNames(view)).toEqual([]);
    expect(source().getAttribute("data-picking")).toBe("true");
    expect(source().value).toBe("D1:E3");
    expect(session.snapshot()).toMatchObject({referencePick: {targetId: "chart:object-1:source"},
      selection: {ranges: [{start: {row: 0, col: 3}, end: {row: 2, col: 4}}]}});
  } finally {await dispose(view, session, controller);}
});

it("hands the grid's Escape and Enter to an active pick: the clipboard survives a cancel and no edit begins on commit", async () => {
  mockCanvas();
  const {session, controller} = await workbook({chart: true});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    act(() => {expect(session.copySelection().status).toBe("copied");});
    const clipboard = session.snapshot().clipboard;
    expect(clipboard).not.toBeNull();
    const {panel, source} = await pickingChart(view, session);
    const grid = view.getByTestId("workbook-grid");
    act(() => grid.focus());
    fireEvent.keyDown(grid, {key: "Escape"});
    expect(session.snapshot().referencePick).toBeNull();
    expect(session.snapshot().clipboard).toBe(clipboard);
    fireEvent.click(within(panel).getByTestId("chart-editor-source-pick"));
    selectD1E3(session);
    act(() => grid.focus());
    fireEvent.keyDown(grid, {key: "Enter"});
    expect(session.snapshot().referencePick).toBeNull();
    expect(session.snapshot().editing).toBeNull();
    await waitFor(() => expect(session.snapshot().workbook.object("object-1")).toMatchObject({chart: {source: {kind: "range",
      range: {start: {row: 0, col: 3}, end: {row: 2, col: 4}}}}}));
    expect(source().getAttribute("data-picking")).toBe("false");
  } finally {await dispose(view, session, controller);}
});
