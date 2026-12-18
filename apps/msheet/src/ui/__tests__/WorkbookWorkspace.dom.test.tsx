// @vitest-environment jsdom
import {appMenuItem, runAppMenuCommand} from "./workbook-toolbar-test-helpers";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Replacement workspace must not load the legacy store.");});
import {createWorkbookSession} from "@msheet/session";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {StrictMode} from "react";
afterEach(() => {cleanup(); vi.restoreAllMocks();});
it("edits a chart in the workspace and restores cross-sheet picking under StrictMode", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 12}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  await session.createSheet("Other"); await session.pasteText("Month\tValue\nApr\t99");
  session.select("sheet-1", {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 1}}]});
  await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {source: {kind: "range", sheetId: "sheet-1",
      orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}}}}});
  session.selectSheetObject("object-1");
  const onError = vi.fn(), view = render(<StrictMode><WorkbookWorkspace session={session} controller={controller}
    viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} onError={onError} /></StrictMode>);
  await waitFor(() => expect(view.getByTestId("chart-editor-panel")).toBeTruthy());
  const title = view.getByTestId("chart-editor-title-input");
  fireEvent.change(title, {target: {value: "Forecast"}}); fireEvent.blur(title);
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")).toMatchObject({chart: {title: "Forecast"}}));
  fireEvent.click(view.getByTestId("chart-editor-source-pick"));
  await act(async () => {session.select("sheet-2", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]});});
  expect(view.getByTestId("chart-editor-panel")).toBeTruthy();
  // A pick on another sheet than the chart's carries the sheet prefix.
  await waitFor(() => expect((view.getByTestId("chart-editor-source-range-input") as HTMLInputElement).value).toBe("Other!A1:B2"));
  fireEvent.click(view.getByTestId("chart-editor-source-pick"));
  await waitFor(() => expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selectedSheetObjectId: "object-1",
    selection: {activeCell: {row: 1, col: 1}}}));
  // The pick ends (restoring the selection) before the picked range's command settles.
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")).toMatchObject({chart: {source: {sheetId: "sheet-2"}}}));
  expect(session.snapshot().workbook.chartData("object-1")!.series[0].points[0].y.numericValue).toBe(99);
  fireEvent.click(within(view.getByTestId("chart-editor-panel")).getByRole("button", {name: "Close inspector"}));
  await waitFor(() => expect(view.queryByTestId("chart-editor-panel")).toBeNull());
  expect(session.snapshot().chartReference).toBeNull(); expect(onError).not.toHaveBeenCalled();
  await act(async () => {view.unmount(); controller.dispose(); session.dispose();});
});
it("runs fill controls, series submission and undo without a legacy store", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("1");
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 0}}]});
  const onError = vi.fn(), view = render(<WorkbookWorkspace session={session} controller={controller}
    viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}} displayLanguage="en" onError={onError} />);
  runAppMenuCommand(view.container, "fill-down");
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 3, col: 0})?.value).toEqual({kind: "number", value: 1}));
  expect(document.activeElement).toBe(view.getByTestId("workbook-grid"));
  await act(async () => {}); runAppMenuCommand(view.container, "fill-series");
  expect(view.getByRole("dialog")).toBeDefined();
  fireEvent.change(view.getByTestId("fill-series-step"), {target: {value: "2"}});
  fireEvent.submit(view.getByRole("dialog"));
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(session.snapshot().workbook.cell("sheet-1", {row: 3, col: 0})?.value).toEqual({kind: "number", value: 7});
  expect(document.activeElement).toBe(view.getByTestId("workbook-grid"));
  fireEvent.click(view.getByRole("button", {name: "Undo"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 3, col: 0})?.value).toEqual({kind: "number", value: 1}));
  expect(onError).not.toHaveBeenCalled();
  await act(async () => {view.unmount(); controller.dispose(); session.dispose();});
});
it("measures the actual grid host and disconnects observation on unmount", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  let size = {width: 600, height: 300};
  vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function(this: HTMLElement) {
    return this.dataset.testid === "workbook-grid-host" ? {...size, top: 0, left: 0, right: size.width, bottom: size.height, x: 0, y: 0, toJSON: () => ({})} : new DOMRect();
  });
  let resize!: () => void;
  const disconnect = vi.fn();
  vi.stubGlobal("ResizeObserver", class {
    private grid = false; constructor(private callback: () => void) {}
    observe(element: HTMLElement) {if (element.dataset.testid === "workbook-grid-host") {this.grid = true; resize = this.callback;}}
    disconnect() {if (this.grid) disconnect();}
  });
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  const view = render(<WorkbookWorkspace session={session} controller={controller} onError={() => {}} />);
  const canvas = view.container.querySelector("canvas")!;
  expect(canvas.style.width).toBe("600px"); expect(canvas.style.height).toBe("300px");
  size = {width: 320, height: 180}; act(() => resize());
  expect(canvas.style.width).toBe("320px"); expect(canvas.style.height).toBe("180px");
  view.unmount(); expect(disconnect).toHaveBeenCalledTimes(1); resize();
  controller.dispose(); session.dispose(); vi.unstubAllGlobals();
});
// docs/ui-shell.md "Shell layout": the identity header carries the save state; there is no separate status row.
it.each([
  ["saving", "Saving…"],
  ["saved", "Saved in this browser"],
  ["error", "Save failed"],
] as const)("shows the %s save state in the identity header", (persistenceState, text) => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  const view = render(<WorkbookWorkspace session={session} controller={controller} persistenceState={persistenceState}
    onError={() => {}} displayLanguage="en" viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}} />);
  const feedback = view.getByText(text);
  expect(view.getAllByText(text)).toHaveLength(1);
  expect(feedback.getAttribute("role")).toBe("status");
  expect(feedback.closest("header")).not.toBeNull();
  // The first status on the page is the save state (webview tests wait on it).
  expect(document.querySelector('[role="status"]')).toBe(feedback);
  expect(view.queryAllByTestId("workbook-message-area")).toHaveLength(persistenceState === "error" ? 1 : 0);
  view.unmount(); controller.dispose(); session.dispose();
});
it("keeps a save failure in the message area under the formula bar until a retry succeeds, with the edit committed", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
    allowBlank: true, invalidBehavior: "warn", condition: {kind: "list", source: {kind: "literal", values: ["A"]}}}});
  const onRetrySave = vi.fn();
  const props = {session, controller, onRetrySave, onError: () => {}, viewport: {width: 600, height: 300, scrollLeft: 0, scrollTop: 0}};
  const view = render(<WorkbookWorkspace {...props} persistenceState="saving" displayLanguage="en" />);
  await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "kept"}]});});
  view.rerender(<WorkbookWorkspace {...props} persistenceState="error" displayLanguage="en" />);
  const area = view.getByTestId("workbook-message-area");
  expect(area.dataset.tier).toBe("saveFailure");
  expect(within(within(area).getByRole("alert")).getByTestId("workbook-message-text").textContent).toBe("Changes could not be saved locally");
  expect(view.getByTestId("workbook-message-layer").contains(area)).toBe(true);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("kept");
  // A lower-priority notice arriving later queues behind the failure.
  await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "B"}]});});
  expect(session.snapshot().validationFeedback).not.toBeNull();
  expect(view.getByTestId("workbook-message-area").dataset.tier).toBe("saveFailure");
  expect(view.queryByTestId("workbook-validation-feedback")).toBeNull();
  expect(view.getByTestId("workbook-message-area-queued").textContent).toBe("+1 more");
  fireEvent.click(view.getByRole("button", {name: "Retry save"})); expect(onRetrySave).toHaveBeenCalledOnce();
  // A retry in progress has not succeeded yet: the failure stays (its Retry disabled) until the host confirms "saved".
  view.rerender(<WorkbookWorkspace {...props} persistenceState="saving" displayLanguage="en" />);
  expect((view.getByRole("button", {name: "Retry save"}) as HTMLButtonElement).disabled).toBe(true);
  expect(view.getByTestId("workbook-message-area").dataset.tier).toBe("saveFailure");
  expect(view.queryByTestId("workbook-validation-feedback")).toBeNull();
  view.rerender(<WorkbookWorkspace {...props} persistenceState="saved" displayLanguage="en" />);
  expect(view.queryByTestId("workbook-save-failure")).toBeNull();
  expect(view.getByTestId("workbook-message-area").dataset.tier).toBe("validation");
  expect(view.getByTestId("workbook-validation-feedback").textContent).toBe("This value is not in the allowed list: A");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("kept");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.input).toBe("B");
  view.rerender(<WorkbookWorkspace {...props} persistenceState="error" displayLanguage="fr" />);
  expect(view.getByRole("button", {name: "Réessayer l’enregistrement"})).toBeDefined();
  view.unmount(); controller.dispose(); session.dispose();
});
it("edits formulas in the formula bar without losing focus and navigates through the name box", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("=1+2");
  const view = render(<WorkbookWorkspace session={session} controller={controller} onError={() => {}} displayLanguage="en"
    viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}} />);
  const formula = view.getByRole("textbox", {name: "Formula bar"}) as HTMLTextAreaElement;
  expect(formula.value).toBe("=1+2");
  act(() => formula.focus()); expect(document.activeElement).toBe(formula);
  fireEvent.change(formula, {target: {value: "=4+5", selectionStart: 4, selectionEnd: 4}});
  expect(document.activeElement).toBe(formula);
  fireEvent.keyDown(formula, {key: "Enter"});
  await waitFor(() => expect(session.snapshot().editing).toBeNull());
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 9});
  expect(document.activeElement).toBe(view.getByTestId("workbook-grid"));
  const name = view.getByTestId("workbook-formula-bar").querySelector("input")!;
  act(() => name.focus()); fireEvent.change(name, {target: {value: "B2"}}); fireEvent.keyDown(name, {key: "Enter"});
  await waitFor(() => expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 1}));
  expect(formula.value).toBe("");
  act(() => formula.focus()); fireEvent.change(formula, {target: {value: "discard"}}); fireEvent.keyDown(formula, {key: "Escape"});
  await waitFor(() => expect(session.snapshot().editing).toBeNull()); expect(formula.value).toBe("");
  act(() => formula.focus()); fireEvent.compositionStart(formula);
  fireEvent.change(formula, {target: {value: "composition draft"}});
  act(() => session.cancelEdit()); fireEvent.compositionEnd(formula);
  expect(session.snapshot().editing).toBeNull(); expect(formula.value).toBe("");
  view.unmount(); controller.dispose(); session.dispose();
});
it("creates range filter headers through the toolbar and removes them with undo support", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("Name\tAmount\nA\t1\nB\t2");
  const view = render(<WorkbookWorkspace session={session} controller={controller} onError={() => {}} displayLanguage="en" viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}} />);
  runAppMenuCommand(view.container, "create-filter");
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").filters.default).toBeDefined());
  expect(view.container.querySelectorAll('button[data-testid^="workbook-table-filter-"]').length).toBe(2);
  fireEvent.click(view.getByTestId("workbook-table-filter-0"));
  await waitFor(() => expect(view.getByTestId("workbook-table-filter-menu")).toBeDefined());
  fireEvent.click(view.getByTestId("workbook-table-filter-auto-apply"));
  fireEvent.click(view.getByTestId("workbook-table-filter-value-0").querySelector("input")!);
  fireEvent.click(view.getByTestId("workbook-table-filter-apply"));
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({1: true}));
  expect(view.queryByTestId("workbook-table-filter-menu")).toBeNull();
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({});

  runAppMenuCommand(view.container, "clear-filter");
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").filters.default).toBeUndefined());
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.sheet("sheet-1").filters.default).toBeDefined();
  view.unmount(); controller.dispose(); session.dispose();
});

it("opens Find and Replace, replaces cells and returns grid focus without the legacy store", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("old");
  const view = render(<WorkbookWorkspace session={session} controller={controller} onError={() => {}} displayLanguage="en" viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}} />);
  fireEvent.keyDown(view.getByTestId("workbook-grid"), {key: "h", ctrlKey: true});
  fireEvent.change(view.getByTestId("find-query-input"), {target: {value: "old"}});
  fireEvent.change(view.getByTestId("find-replacement-input"), {target: {value: "new"}});
  fireEvent.click(view.getByRole("button", {name: "Replace all"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("new"));
  fireEvent.keyDown(document, {key: "Escape"});
  expect(view.queryByRole("dialog")).toBeNull();
  // The Find card, Go to and Go to special return focus on the frame after closing.
  await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("workbook-grid")));
  fireEvent.keyDown(view.getByTestId("workbook-grid"), {key: "f", metaKey: true});
  expect(view.getByTestId("find-query-input")).toBeTruthy();
  await act(async () => {view.unmount(); controller.dispose(); session.dispose();});
});

it("navigates with Go to and Go to special without loading the legacy store", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("42");
  const view = render(<WorkbookWorkspace session={session} controller={controller} onError={() => {}} displayLanguage="en" viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}} />);
  fireEvent.keyDown(view.getByTestId("workbook-grid"), {key: "g", ctrlKey: true});
  fireEvent.change(view.getByRole("textbox", {name: "Reference"}), {target: {value: "C4"}});
  fireEvent.click(view.getByRole("button", {name: "OK"}));
  expect(session.snapshot().selection.activeCell).toEqual({row: 3, col: 2});
  expect(view.queryByRole("dialog")).toBeNull();
  await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("workbook-grid")));
  await act(async () => {}); runAppMenuCommand(view.container, "go-to");
  fireEvent.click(view.getByRole("button", {name: "Special..."}));
  fireEvent.click(within(view.getByRole("dialog", {name: "Go to special"})).getByRole("button", {name: "OK"}));
  expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
  expect(view.queryByRole("dialog")).toBeNull();
  await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("workbook-grid")));
  await act(async () => {view.unmount(); controller.dispose(); session.dispose();});
});

it("opens workbook settings and restores grid focus after applying", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {}), controller = new WorkbookInteractionController(session, () => {}), language = vi.fn();
  const view = render(<WorkbookWorkspace session={session} controller={controller} onError={() => {}} displayLanguage="en" onDisplayLanguageChange={language} viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}} />);
  runAppMenuCommand(view.container, "settings");
  fireEvent.click(within(view.getByRole("dialog")).getByRole("button", {name: "Apply"}));
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(language).toHaveBeenCalledWith("en");
  // The kit ModalDialog returns focus on the frame after it closes.
  await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("workbook-grid")));
  await act(async () => {session.beginEdit("draft");});
  const before = session.snapshot().workbook.document();
  runAppMenuCommand(view.container, "settings");
  fireEvent.click(within(view.getByRole("dialog")).getByRole("button", {name: "Apply"}));
  await waitFor(() => expect(document.activeElement).toBe(view.getByRole("textbox", {name: "Cell editor"})));
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(session.snapshot().editing).toBeNull(); expect(session.snapshot().workbook.document()).toEqual(before);
  await act(async () => {view.unmount(); controller.dispose(); session.dispose();});
});
it("inserts a selected chart from the Insert menu with focus and duplicate-click protection", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  const onError = vi.fn(), view = render(<WorkbookWorkspace session={session} controller={controller}
    viewport={{width: 1000, height: 600, scrollLeft: 0, scrollTop: 0}} displayLanguage="en" onError={onError} />);
  const insert = () => fireEvent.click(appMenuItem(view.container, "insert-chart"));
  insert(); insert();
  await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("workbook-chart-object-1")));
  expect(session.snapshot().workbook.objects("sheet-1")).toHaveLength(1);
  expect(session.snapshot().selectedSheetObjectId).toBe("object-1");
  fireEvent.keyDown(document.activeElement!, {key: "Delete"});
  await waitFor(() => expect(view.queryByTestId("workbook-chart-object-1")).toBeNull());
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.input).toBe("10");
  fireEvent.click(view.getByRole("button", {name: "Undo"}));
  await waitFor(() => expect(view.getByTestId("workbook-chart-object-1")).toBeTruthy());
  expect(onError).not.toHaveBeenCalled(); view.unmount(); controller.dispose(); session.dispose();
});

it("opens the replacement command finder with Alt+/ and dispatches formatting and host dialogs", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {}), onError = vi.fn();
  const view = render(<WorkbookWorkspace session={session} controller={controller} viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}}
    displayLanguage="en" onError={onError} />);
  const grid = view.getByTestId("workbook-grid"); grid.focus();
  fireEvent.keyDown(grid, {key: "/", altKey: true});
  const search = within(await view.findByRole("dialog", {name: "Command finder"})).getByRole("combobox");
  fireEvent.change(search, {target: {value: "command finder"}});
  expect(within(view.getByRole("dialog", {name: "Command finder"})).getByRole("option").textContent).toContain("Alt+/");
  fireEvent.keyDown(search, {key: "Enter"});
  await waitFor(() => {
    const reopened = view.getByTestId("command-finder-input") as HTMLInputElement;
    expect(reopened.value).toBe("");
    expect(document.activeElement).toBe(reopened);
  });
  const reopenedSearch = view.getByTestId("command-finder-input");
  fireEvent.change(reopenedSearch, {target: {value: "format bold"}}); fireEvent.keyDown(reopenedSearch, {key: "Enter"});
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.bold).toBe(true));
  expect(document.activeElement).toBe(grid);
  fireEvent.click(view.getByTestId("workbook-command-finder-open"));
  const nextSearch = within(view.getByRole("dialog", {name: "Command finder"})).getByRole("combobox");
  fireEvent.change(nextSearch, {target: {value: "cell reference name"}}); fireEvent.keyDown(nextSearch, {key: "Enter"});
  expect(await view.findByRole("dialog", {name: "Go to"})).toBeTruthy();
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  fireEvent.keyDown(grid, {key: "p", ctrlKey: true, shiftKey: true});
  expect(view.getByTestId("workbook-formula-bar")).toBeTruthy();
  const lastSearch = within(view.getByRole("dialog", {name: "Command finder"})).getByRole("combobox");
  fireEvent.change(lastSearch, {target: {value: "view formula bar"}}); fireEvent.keyDown(lastSearch, {key: "Enter"});
  expect(view.queryByTestId("workbook-formula-bar")).toBeNull();
  for (const key of ["k", "t"]) {
    fireEvent.keyDown(grid, {key, ctrlKey: true});
    expect(await view.findByRole("dialog")).toBeTruthy();
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  }
  expect(onError).not.toHaveBeenCalled();
  view.unmount(); controller.dispose(); session.dispose();
});

it("keeps formula completion and reference-insert caret positions when React reports an old selection", async () => {
  localStorage.removeItem("msheet-ui-settings");
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "en", decimalSeparator: ","}});
  const view = render(<WorkbookWorkspace session={session} controller={controller} onError={() => {}} displayLanguage="en"
    viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}} />);
  const formula = view.getByRole("textbox", {name: "Formula bar"}) as HTMLTextAreaElement;
  act(() => formula.focus()); fireEvent.change(formula, {target: {value: "=SU", selectionStart: 3, selectionEnd: 3}});
  fireEvent.keyDown(formula, {key: "Enter"});
  expect(session.snapshot().editing).toMatchObject({input: "=SUM(", selectionStart: 5, selectionEnd: 5});
  expect(formula.selectionStart).toBe(5);
  expect(view.getByTestId("formula-signature-help").textContent).toBe("SUM(number1; [number2]; ...)");
  fireEvent.keyDown(formula, {key: "ArrowDown"});
  expect(session.snapshot().editing).toMatchObject({input: "=SUM(A2", selectionStart: 7});
  fireEvent.change(formula, {target: {value: "=SUM(A2;", selectionStart: 8, selectionEnd: 8}});
  fireEvent.keyDown(formula, {key: "ArrowRight"});
  expect(session.snapshot().editing).toMatchObject({input: "=SUM(A2;B1", selectionStart: 10});
  expect(document.activeElement).toBe(formula);
  view.unmount(); controller.dispose(); session.dispose();
});

it("returns to the active editor after page-view commands from menus and the finder", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 30, cols: 12}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("saved");
  const before = session.snapshot();
  const onError = vi.fn(), view = render(<WorkbookWorkspace session={session} controller={controller}
    viewport={{width: 800, height: 500, scrollLeft: 0, scrollTop: 0}} displayLanguage="en" onError={onError} />);
  const grid = view.getByTestId("workbook-grid"); grid.focus(); fireEvent.keyDown(grid, {key: "F2"});
  const editor = view.getByLabelText("Cell editor") as HTMLTextAreaElement;
  fireEvent.change(editor, {target: {value: "unsaved draft"}});
  const preserved = () => {
    expect(document.activeElement).toBe(editor); expect(editor.value).toBe("unsaved draft");
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().history).toEqual(before.history);
  };
  const viewMenu = view.container.querySelector<HTMLElement>('[aria-controls="app-menu-view"]')!;
  viewMenu.focus(); fireEvent.click(viewMenu);
  fireEvent.click(view.getByTestId("app-menu-submenu-view-view-mode"), {detail: 1});
  fireEvent.click(document.querySelector('[data-command-id="view-page-layout"]')!);
  await waitFor(preserved);
  fireEvent.click(view.getByTestId("workbook-command-finder-open"));
  const input = view.getByRole("combobox", {name: "Command finder"});
  fireEvent.change(input, {target: {value: "Page break preview"}}); fireEvent.keyDown(input, {key: "Enter"});
  await waitFor(preserved);
  // Normal from the View menu also keeps the draft; Escape then reaches the editor.
  viewMenu.focus(); fireEvent.click(viewMenu);
  fireEvent.click(view.getByTestId("app-menu-submenu-view-view-mode"), {detail: 1});
  fireEvent.click(document.querySelector('[data-command-id="view-normal"]')!);
  await waitFor(preserved);
  fireEvent.keyDown(editor, {key: "Escape"});
  await waitFor(() => expect(document.activeElement).toBe(grid));
  viewMenu.focus(); fireEvent.click(viewMenu);
  fireEvent.click(view.getByTestId("app-menu-submenu-view-view-mode"), {detail: 1});
  fireEvent.click(document.querySelector('[data-command-id="view-page-break-preview"]')!);
  await waitFor(() => expect(document.activeElement).toBe(grid));
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
  expect(onError).not.toHaveBeenCalled();
  await act(async () => {view.unmount(); controller.dispose(); session.dispose();});
});
