// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {StrictMode} from "react";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Replacement inspectors must not import the legacy store.");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
afterEach(() => {cleanup(); localStorage.clear(); vi.restoreAllMocks();});
it.each(["conditionalFormat", "chart", "pivot", "slicer"] as const)("collapses and expands the %s inspector without closing its editor", async kind => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get: (target, key) => Reflect.get(target, key) ?? (() => {})});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  if (kind === "chart") {
    await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {title: "Original"}}});
    session.selectSheetObject("object-1");
  }
  if (kind === "pivot" || kind === "slicer") {
    await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 5, col: 5},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"]},
      definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
    session.select("sheet-1", {activeCell: {row: 5, col: 5}, ranges: [{start: {row: 5, col: 5}, end: {row: 5, col: 5}}]});
    if (kind === "slicer") {
      await session.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Months", zIndex: 0,
        anchor: {cell: {row: 0, col: 10}, offsetX: 0, offsetY: 0, width: 180, height: 160},
        slicer: {sourceId: "pivot-source-1", fieldId: "month", pivotTableIds: ["pivot-1"]}}});
      session.selectSheetObject("object-1");
    }
  }
  const view = render(<StrictMode><WorkbookWorkspace session={session} controller={controller} displayLanguage="en"
    viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} onError={() => {}} /></StrictMode>);
  try {
    if (kind === "conditionalFormat") {fireEvent.click(view.getByRole("button", {name: "Conditional formatting"})); fireEvent.click(await view.findByRole("button", {name: "New rule"}));}
    const field = kind === "conditionalFormat" ? await view.findByRole("textbox", {name: "Threshold"})
      : await view.findByTestId(kind === "chart" ? "chart-editor-title-input" : kind === "pivot" ? "workbook-pivot-name" : "workbook-slicer-name");
    // A draft that has not been submitted must survive the collapse.
    fireEvent.change(field, {target: {value: kind === "conditionalFormat" ? "42" : "Draft"}});
    const before = session.snapshot().workbook.document(), selected = session.snapshot().selectedSheetObjectId;
    fireEvent.click(view.getByRole("button", {name: "Collapse inspector"}));
    expect(view.getByRole("button", {name: "Expand inspector"})).toBeTruthy();
    expect(view.queryByRole("button", {name: "Collapse inspector"})).toBeNull();
    expect(field.isConnected).toBe(true); expect(field.closest('[hidden]')).not.toBeNull();
    expect(document.activeElement).toBe(view.getByTestId("workbook-grid"));
    expect(session.snapshot().workbook.document()).toEqual(before); expect(session.snapshot().selectedSheetObjectId).toBe(selected);
    fireEvent.click(view.getByRole("button", {name: "Expand inspector"}));
    await waitFor(() => expect(view.getByRole("button", {name: "Collapse inspector"})).toBeTruthy());
    expect(field.closest('[hidden]')).toBeNull(); expect((field as HTMLInputElement).value).toBe(kind === "conditionalFormat" ? "42" : "Draft");
    expect(session.snapshot().workbook.document()).toEqual(before);
    await waitFor(() => expect(document.activeElement).toBe(view.getByRole("button", {name: "Collapse inspector"})));
    if (kind === "conditionalFormat") {
      view.rerender(<StrictMode><WorkbookWorkspace session={session} controller={controller} displayLanguage="fr"
        viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} onError={() => {}} /></StrictMode>);
      expect(view.getByRole("separator", {name: "Redimensionner l’inspecteur"})).toBeTruthy();
      fireEvent.click(view.getByRole("button", {name: "Réduire l’inspecteur"}));
      fireEvent.click(view.getByRole("button", {name: "Développer l’inspecteur"}));
      expect((field as HTMLInputElement).value).toBe("42"); expect(session.snapshot().workbook.document()).toEqual(before);
    }
  } finally {await act(async () => {view.unmount(); controller.dispose(); session.dispose();});}
  // No waits to fix: each case mounts the full workspace in StrictMode and re-renders it several times (the first case
  // also re-renders it in French), about 1.1 s of synchronous rendering alone, which exceeds 5 s on a loaded runner.
}, 20_000);
