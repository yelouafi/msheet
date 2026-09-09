// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Replacement workspace must not load the legacy store.");});
import {createWorkbookSession} from "@msheet/session";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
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
  await waitFor(() => expect((view.getByTestId("chart-editor-source-range-input") as HTMLInputElement).value).toBe("A1:B2"));
  fireEvent.click(view.getByTestId("chart-editor-source-pick"));
  await waitFor(() => expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selectedSheetObjectId: "object-1",
    selection: {activeCell: {row: 1, col: 1}}}));
  expect(session.snapshot().workbook.object("object-1")).toMatchObject({chart: {source: {sheetId: "sheet-2"}}});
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
  fireEvent.click(view.getByRole("button", {name: "Fill down"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 3, col: 0})?.value).toEqual({kind: "number", value: 1}));
  expect(document.activeElement).toBe(view.getByTestId("workbook-grid"));
  fireEvent.click(view.getByRole("button", {name: "Fill series…"}));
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
  vi.stubGlobal("ResizeObserver", class {constructor(callback: () => void) {resize = callback;} observe() {} disconnect = disconnect;});
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  const view = render(<WorkbookWorkspace session={session} controller={controller} onError={() => {}} />);
  const canvas = view.container.querySelector("canvas")!;
  expect(canvas.style.width).toBe("600px"); expect(canvas.style.height).toBe("300px");
  size = {width: 320, height: 180}; act(() => resize());
  expect(canvas.style.width).toBe("320px"); expect(canvas.style.height).toBe("180px");
  view.unmount(); expect(disconnect).toHaveBeenCalledTimes(1); resize();
  controller.dispose(); session.dispose(); vi.unstubAllGlobals();
});
it("offers localized save recovery only after a persistence failure", () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  const onRetrySave = vi.fn();
  const props = {session, controller, onRetrySave, onError: () => {}, viewport: {width: 600, height: 300, scrollLeft: 0, scrollTop: 0}};
  const view = render(<WorkbookWorkspace {...props} persistenceState="error" displayLanguage="en" />);
  expect(view.getByRole("alert").textContent).toContain("Changes could not be saved locally");
  fireEvent.click(view.getByRole("button", {name: "Retry save"})); expect(onRetrySave).toHaveBeenCalledOnce();
  view.rerender(<WorkbookWorkspace {...props} persistenceState="saving" displayLanguage="en" />);
  expect(view.queryByRole("button", {name: "Retry save"})).toBeNull();
  expect(view.getByRole("status").textContent).toBe("Saving…");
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
  fireEvent.click(view.getByRole("button", {name: "Create filter"}));
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").filters.default).toBeDefined());
  expect(view.container.querySelectorAll('button[data-testid^="workbook-table-filter-"]').length).toBe(2);
  fireEvent.click(view.getByTestId("workbook-table-filter-0"));
  await waitFor(() => expect(view.getByTestId("workbook-table-filter-menu")).toBeDefined());
  fireEvent.click(view.getByTestId("workbook-table-filter-value-0").querySelector("input")!);
  fireEvent.click(view.getByTestId("workbook-table-filter-apply"));
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({1: true}));
  expect(view.queryByTestId("workbook-table-filter-menu")).toBeNull();
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.sheet("sheet-1").filteredRows).toEqual({});

  fireEvent.click(view.getByRole("button", {name: "Clear filter"}));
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
  fireEvent.click(view.getByRole("button", {name: "Replace All"}));
  await waitFor(() => expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("new"));
  fireEvent.keyDown(document, {key: "Escape"});
  expect(view.queryByRole("dialog")).toBeNull();
  expect(document.activeElement).toBe(view.getByTestId("workbook-grid"));
  fireEvent.keyDown(view.getByTestId("workbook-grid"), {key: "f", metaKey: true});
  expect(view.getByTestId("find-query-input")).toBeTruthy();
  await act(async () => {view.unmount(); controller.dispose(); session.dispose();});
});

it("navigates with Go To and Go To Special without loading the legacy store", async () => {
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
  expect(document.activeElement).toBe(view.getByTestId("workbook-grid"));
  fireEvent.click(view.getByRole("button", {name: "Go To"}));
  fireEvent.click(view.getByRole("button", {name: "Special..."}));
  fireEvent.click(within(view.getByRole("dialog", {name: "Go To Special"})).getByRole("button", {name: "OK"}));
  expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
  expect(view.queryByRole("dialog")).toBeNull();
  expect(document.activeElement).toBe(view.getByTestId("workbook-grid"));
  await act(async () => {view.unmount(); controller.dispose(); session.dispose();});
});

it("opens workbook settings and restores grid focus after applying", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {}), controller = new WorkbookInteractionController(session, () => {}), language = vi.fn();
  const view = render(<WorkbookWorkspace session={session} controller={controller} onError={() => {}} displayLanguage="en" onDisplayLanguageChange={language} viewport={{width: 600, height: 300, scrollLeft: 0, scrollTop: 0}} />);
  fireEvent.click(view.getByRole("button", {name: "Settings"}));
  fireEvent.click(within(view.getByRole("dialog")).getByRole("button", {name: "Apply"}));
  await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
  expect(language).toHaveBeenCalledWith("en");
  expect(document.activeElement).toBe(view.getByTestId("workbook-grid"));
  await act(async () => {view.unmount(); controller.dispose(); session.dispose();});
});
it("inserts a selected chart from the toolbar with focus and duplicate-click protection", async () => {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  const onError = vi.fn(), view = render(<WorkbookWorkspace session={session} controller={controller}
    viewport={{width: 1000, height: 600, scrollLeft: 0, scrollTop: 0}} displayLanguage="en" onError={onError} />);
  const button = view.getByRole("button", {name: "Insert chart"});
  fireEvent.click(button); fireEvent.click(button);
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
