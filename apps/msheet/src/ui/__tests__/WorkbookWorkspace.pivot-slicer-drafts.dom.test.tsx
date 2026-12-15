// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {StrictMode} from "react";
import {afterEach, describe, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {openPivotValueSettings} from "./pivot-field-list-test-helpers";

// Live pivot and slicer panels under the workspace's dirty-draft rules (docs/ui-shell.md, "Apply semantics").
afterEach(() => {cleanup(); localStorage.clear(); vi.restoreAllMocks();});
const sheetId = "sheet-1";
const NOTICE = "The edited object no longer exists; your unsaved change was discarded.";
const cell = (row: number, col: number) => ({activeCell: {row, col}, ranges: [{start: {row, col}, end: {row, col}}]});

async function setup() {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get: (target, key) => Reflect.get(target, key) ?? (() => {})});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 40, cols: 18}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  const definition = {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum" as const}]};
  expect((await session.execute({kind: "pivot.create", name: "First", sheetId, anchor: {row: 5, col: 5}, definition,
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"}})).status).toBe("committed");
  expect((await session.execute({kind: "pivot.create", name: "Second", sheetId, anchor: {row: 20, col: 5}, definition,
    source: {kind: "existing", sourceId: "pivot-source-1"}})).status).toBe("committed");
  expect((await session.execute({kind: "slicer.create", definition: {sheetId, name: "Months", zIndex: 0,
    anchor: {cell: {row: 0, col: 10}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "month", pivotTableIds: ["pivot-1"], presentation: "list"}}})).status).toBe("committed");
  session.select(sheetId, cell(5, 5));
  const controller = new WorkbookInteractionController(session, () => {});
  const view = render(<StrictMode><WorkbookWorkspace session={session} controller={controller} displayLanguage="en"
    viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} onError={() => {}} /></StrictMode>);
  const pivotName = () => within(view.getByTestId("workbook-pivot-panel")).getByTestId("workbook-pivot-name") as HTMLInputElement;
  await waitFor(() => expect(pivotName().value).toBe("First"));
  const report = (id: string) => session.snapshot().workbook.pivotEditor(id)?.report;
  const depth = () => session.snapshot().history.undoDepth;
  const dispose = () => act(async () => {view.unmount(); controller.dispose(); session.dispose();});
  return {session, view, pivotName, report, depth, dispose};
}

describe("pivot panel drafts", () => {
  it("commits a dirty name to its own report before a rail switch shows the next report", async () => {
    const {session, view, pivotName, report, depth, dispose} = await setup();
    try {
      const before = depth();
      fireEvent.change(pivotName(), {target: {value: "Renamed"}});
      act(() => {session.select(sheetId, cell(20, 5));});
      await waitFor(() => expect(pivotName().value).toBe("Second"));
      expect(view.getByTestId("panel-target").textContent).toBe("Second · Source: Sheet1!A1:B3");
      expect([report("pivot-1")?.name, report("pivot-2")?.name]).toEqual(["Renamed", "Second"]);
      expect(depth()).toBe(before + 1);
    } finally {await dispose();}
  });

  it("commits a dirty value field caption from its popover before a rail switch", async () => {
    const {session, view, pivotName, report, depth, dispose} = await setup();
    try {
      const before = depth();
      openPivotValueSettings(view.container, "Sales");
      const caption = within(view.getByRole("dialog", {name: "Value field settings for Sales"})).getByRole("textbox", {name: "Custom name"});
      fireEvent.change(caption, {target: {value: "Revenue"}});
      act(() => {session.select(sheetId, cell(20, 5));});
      await waitFor(() => expect(pivotName().value).toBe("Second"));
      expect(report("pivot-1")?.definition.measures.map(measure => measure.caption)).toEqual(["Revenue"]);
      expect(depth()).toBe(before + 1);
    } finally {await dispose();}
  });

  it("blocks a switch while the name is invalid, and lets it proceed after Revert", async () => {
    const {session, view, pivotName, report, dispose} = await setup();
    try {
      const document = session.snapshot().workbook.document();
      fireEvent.change(pivotName(), {target: {value: ""}});
      act(() => {session.select(sheetId, cell(20, 5));});
      await waitFor(() => expect(view.getByTestId("panel-draft-blocked")).toBeTruthy());
      expect(pivotName().value).toBe("");
      expect(view.getByTestId("panel-target").textContent).toBe("First · Source: Sheet1!A1:B3");
      expect(session.snapshot().workbook.document()).toEqual(document);
      fireEvent.click(within(view.getByTestId("panel-draft-blocked")).getByRole("button", {name: "Revert"}));
      await waitFor(() => expect(pivotName().value).toBe("Second"));
      expect(report("pivot-1")?.name).toBe("First");
    } finally {await dispose();}
  });

  it("discards a draft with a notice when its report is deleted, dispatching nothing", async () => {
    const {session, view, pivotName, report, depth, dispose} = await setup();
    try {
      const before = depth();
      fireEvent.change(pivotName(), {target: {value: "Never saved"}});
      await act(async () => {expect((await session.execute({kind: "pivot.delete", pivotIds: ["pivot-1"]})).status).toBe("committed");});
      await waitFor(() => expect(view.queryByTestId("workbook-pivot-panel")).toBeNull());
      expect(view.getByTestId("inspector-notice").textContent).toBe(NOTICE);
      expect(depth()).toBe(before + 1);
      await act(async () => {await session.undo();});
      expect(report("pivot-1")?.name).toBe("First");
    } finally {await dispose();}
  });
});

describe("slicer panel drafts", () => {
  async function slicerPanel() {
    const context = await setup();
    // The active cell leaves the reports, so losing the slicer closes the rail instead of selecting a report panel.
    act(() => {context.session.select(sheetId, cell(0, 0)); context.session.selectSheetObject("object-1");});
    const name = () => within(context.view.getByTestId("workbook-slicer-editor")).getByTestId("workbook-slicer-name") as HTMLInputElement;
    await waitFor(() => expect(name().value).toBe("Months"));
    return {...context, name};
  }

  it("commits a dirty name when the panel is closed, then closes", async () => {
    const {session, view, name, depth, dispose} = await slicerPanel();
    try {
      const before = depth();
      fireEvent.change(name(), {target: {value: "Periods"}});
      fireEvent.click(view.getByRole("button", {name: "Close inspector"}));
      await waitFor(() => expect(view.queryByTestId("workbook-slicer-editor")).toBeNull());
      expect(session.snapshot().workbook.object("object-1")?.name).toBe("Periods");
      expect(depth()).toBe(before + 1);
    } finally {await dispose();}
  });

  it("discards a draft with a notice when the slicer is deleted, dispatching nothing", async () => {
    const {session, view, name, depth, dispose} = await slicerPanel();
    try {
      const before = depth();
      fireEvent.change(name(), {target: {value: "Never saved"}});
      await act(async () => {expect((await session.execute({kind: "slicer.delete", objectIds: ["object-1"]})).status).toBe("committed");});
      await waitFor(() => expect(view.queryByTestId("workbook-slicer-editor")).toBeNull());
      expect(view.getByTestId("inspector-notice").textContent).toBe(NOTICE);
      expect(depth()).toBe(before + 1);
      await act(async () => {await session.undo();});
      expect(session.snapshot().workbook.object("object-1")?.name).toBe("Months");
    } finally {await dispose();}
  });
});
