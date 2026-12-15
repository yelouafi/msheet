// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {StrictMode} from "react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {runAppMenuCommand} from "./workbook-toolbar-test-helpers";

// The table design panel in the workspace: opened explicitly, bound to its table, under the dirty-draft rules
// (docs/ui-shell.md, "Apply semantics").
afterEach(() => {cleanup(); localStorage.clear(); vi.restoreAllMocks();});
const NOTICE = "The edited object no longer exists; your unsaved change was discarded.";

async function setup() {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get: (target, key) => Reflect.get(target, key) ?? (() => {})});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 40, cols: 18}, () => {});
  await session.pasteText("Region\tSales\nNorth\t10\nSouth\t20");
  expect((await session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 1}, name: "Sales"})).status).toBe("committed");
  const tableId = Object.keys(session.snapshot().workbook.tables)[0];
  session.goTo("H10");
  const controller = new WorkbookInteractionController(session, () => {});
  const view = render(<StrictMode><WorkbookWorkspace session={session} controller={controller} displayLanguage="en"
    viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} onError={() => {}} /></StrictMode>);
  const panel = () => view.queryByTestId("workbook-table-design-panel");
  const name = () => within(view.getByTestId("workbook-table-design-panel")).getByTestId("workbook-table-name") as HTMLInputElement;
  const open = async () => {act(() => session.goTo("A2")); runAppMenuCommand(view.container, "table-options"); await waitFor(() => expect(panel()).not.toBeNull());};
  const dispose = () => act(async () => {view.unmount(); controller.dispose(); session.dispose();});
  return {session, view, tableId, panel, name, open, dispose};
}

it("opens from Data > Table options, never from the selection entering a table", async () => {
  const {session, view, panel, open, dispose} = await setup();
  try {
    act(() => session.goTo("B3"));
    expect(panel()).toBeNull();
    expect(view.container.querySelector("[data-inspector-kind]")).toBeNull();
    await open();
    expect(within(panel()!).getByTestId("panel-target").textContent).toBe("Sales · Sheet1 · A1:B3");
    expect(view.container.querySelector("[data-inspector-kind]")?.getAttribute("data-inspector-kind")).toBe("table");
  } finally {await dispose();}
});

it("stays bound to its table when the selection moves away, and a live rename commits once and undoes exactly", async () => {
  const {session, view, tableId, panel, name, open, dispose} = await setup();
  try {
    await open();
    act(() => session.goTo("H10"));
    expect(within(panel()!).getByTestId("panel-target").textContent).toBe("Sales · Sheet1 · A1:B3");
    const before = session.snapshot();
    fireEvent.change(name(), {target: {value: "Revenue"}});
    fireEvent.keyDown(name(), {key: "Enter"});
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId].name).toBe("Revenue"));
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    // Ctrl+Z from the clean field runs workbook undo.
    fireEvent.keyDown(name(), {key: "z", ctrlKey: true});
    await waitFor(() => expect(session.snapshot().workbook.tables[tableId]).toEqual(before.workbook.tables[tableId]));
    await waitFor(() => expect(name().value).toBe("Sales"));
    expect(view.getByTestId("panel-target").textContent).toBe("Sales · Sheet1 · A1:B3");
  } finally {await dispose();}
});

it("commits a valid dirty name before switching to another panel", async () => {
  const {session, view, tableId, panel, name, open, dispose} = await setup();
  try {
    await open();
    const depth = session.snapshot().history.undoDepth;
    fireEvent.change(name(), {target: {value: "Revenue"}});
    runAppMenuCommand(view.container, "conditional-formatting");
    await waitFor(() => expect(view.getByTestId("workbook-conditional-format-panel")).toBeTruthy());
    expect(panel()).toBeNull();
    expect(session.snapshot().workbook.tables[tableId].name).toBe("Revenue");
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
  } finally {await dispose();}
});

it("blocks a switch while the name is invalid, and lets it proceed after Revert", async () => {
  const {session, view, tableId, panel, name, open, dispose} = await setup();
  try {
    await open();
    const document = session.snapshot().workbook.document();
    fireEvent.change(name(), {target: {value: "A1"}});
    runAppMenuCommand(view.container, "conditional-formatting");
    await waitFor(() => expect(view.getByTestId("panel-draft-blocked")).toBeTruthy());
    expect(name().value).toBe("A1");
    expect(view.queryByTestId("workbook-conditional-format-panel")).toBeNull();
    expect(session.snapshot().workbook.document()).toEqual(document);
    fireEvent.click(within(view.getByTestId("panel-draft-blocked")).getByRole("button", {name: "Revert"}));
    await waitFor(() => expect(view.getByTestId("workbook-conditional-format-panel")).toBeTruthy());
    expect(panel()).toBeNull();
    expect(session.snapshot().workbook.tables[tableId].name).toBe("Sales");
  } finally {await dispose();}
});

it("closes with a notice, dispatching nothing, when the table is converted while its name holds a draft", async () => {
  const {session, view, tableId, panel, name, open, dispose} = await setup();
  try {
    await open();
    fireEvent.change(name(), {target: {value: "Revenue"}});
    const convert = {kind: "table.convertToRange" as const, tableId, hiddenHeaderPolicy: "reveal" as const};
    await act(async () => {expect((await session.execute(convert)).status).toBe("committed");});
    await waitFor(() => expect(panel()).toBeNull());
    expect(view.getByTestId("inspector-notice").textContent).toBe(NOTICE);
    expect(session.snapshot().workbook.tables[tableId]).toBeUndefined();
    // Undo brings the table back without reopening the panel or applying the discarded name.
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.tables[tableId].name).toBe("Sales");
    expect(panel()).toBeNull();
  } finally {await dispose();}
});
